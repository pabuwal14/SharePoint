public with sharing class SharePointUploadController {
    private static String getFolderIdForRecord(Id recordId) {
        if (recordId == null) return null;
        Schema.DescribeSObjectResult dsr = recordId.getSObjectType().getDescribe();
        if (!dsr.fields.getMap().containsKey('sharepoint_folder_id__c')) {
            return null;
        }
        String objName = dsr.getName();
        List<SObject> recs = Database.query(
            'SELECT Id, SharePoint_Folder_Id__c FROM ' + String.escapeSingleQuotes(objName) + ' WHERE Id = :recordId LIMIT 1'
        );
        return recs.isEmpty() ? null : (String) recs[0].get('SharePoint_Folder_Id__c');
    }

    @AuraEnabled
    public static String uploadFileDirect(Id opportunityId, String fileName, String base64Data) {
        return uploadFileToFolder(opportunityId, null, fileName, base64Data);
    }

    @AuraEnabled
    public static String uploadFileToFolder(Id opportunityId, String folderId, String fileName, String base64Data) {
        String targetFolderId = String.isNotBlank(folderId) ? folderId : getFolderIdForRecord(opportunityId);
        if (String.isBlank(targetFolderId)) {
            throw new AuraHandledException('SharePoint folder has not been created for this record yet.');
        }

        String token = SharePointService.getAccessToken();
        Blob fileBody = EncodingUtil.base64Decode(base64Data);
        SharePointService.uploadFile(token, targetFolderId, fileName, fileBody);
        return 'Uploaded ' + fileName + ' directly to SharePoint (0 bytes stored in Salesforce).';
    }

    @AuraEnabled
    public static List<Map<String, Object>> getFolderContents(Id opportunityId, String folderId) {
        String targetFolderId = String.isNotBlank(folderId) ? folderId : getFolderIdForRecord(opportunityId);
        if (String.isBlank(targetFolderId)) {
            return new List<Map<String, Object>>();
        }

        SharePoint_Config__c cfg = SharePointService.getConfig();
        String token = SharePointService.getAccessToken();

        HttpRequest req = new HttpRequest();
        req.setEndpoint('https://graph.microsoft.com/v1.0/sites/' + cfg.Site_Id__c + '/drive/items/' + targetFolderId + '/children');
        req.setMethod('GET');
        req.setHeader('Authorization', 'Bearer ' + token);
        HttpResponse res = new Http().send(req);

        if (res.getStatusCode() != 200) {
            throw new AuraHandledException('Unable to load SharePoint folder: ' + res.getStatusCode());
        }

        Map<String, Object> payload = (Map<String, Object>) JSON.deserializeUntyped(res.getBody());
        List<Object> items = (List<Object>) payload.get('value');
        List<Map<String, Object>> results = new List<Map<String, Object>>();
        if (items == null) return results;

        for (Object obj : items) {
            Map<String, Object> driveItem = (Map<String, Object>) obj;
            Boolean isFolder = driveItem.containsKey('folder');
            Integer childCount = 0;
            if (isFolder) {
                Map<String, Object> folderMeta = (Map<String, Object>) driveItem.get('folder');
                if (folderMeta != null && folderMeta.get('childCount') != null) {
                    childCount = Integer.valueOf(String.valueOf(folderMeta.get('childCount')));
                }
            }

            String lastModBy = 'SharePoint App';
            Map<String, Object> lastModUser = (Map<String, Object>) driveItem.get('lastModifiedBy');
            if (lastModUser != null && lastModUser.containsKey('user')) {
                Map<String, Object> u = (Map<String, Object>) lastModUser.get('user');
                if (u != null && String.isNotBlank((String) u.get('displayName'))) {
                    lastModBy = (String) u.get('displayName');
                }
            }

            results.add(new Map<String, Object>{
                'id'                   => (String) driveItem.get('id'),
                'name'                 => (String) driveItem.get('name'),
                'webUrl'               => (String) driveItem.get('webUrl'),
                'downloadUrl'          => (String) driveItem.get('@microsoft.graph.downloadUrl'),
                'isFolder'             => isFolder,
                'childCount'           => childCount,
                'lastModifiedBy'       => lastModBy,
                'lastModifiedDateTime' => (String) driveItem.get('lastModifiedDateTime')
            });
        }
        return results;
    }

    @AuraEnabled
    public static Map<String, String> createSubFolder(Id opportunityId, String parentFolderId, String folderName) {
        String targetParentId = String.isNotBlank(parentFolderId) ? parentFolderId : getFolderIdForRecord(opportunityId);
        if (String.isBlank(targetParentId)) {
            throw new AuraHandledException('SharePoint folder has not been created for this record yet.');
        }
        SharePoint_Config__c cfg = SharePointService.getConfig();
        String token = SharePointService.getAccessToken();
        HttpRequest req = new HttpRequest();
        req.setEndpoint('https://graph.microsoft.com/v1.0/sites/' + cfg.Site_Id__c + '/drive/items/' + targetParentId + '/children');
        req.setMethod('POST');
        req.setHeader('Authorization', 'Bearer ' + token);
        req.setHeader('Content-Type', 'application/json');
        req.setBody(JSON.serialize(new Map<String, Object>{
            'name' => folderName.trim(),
            'folder' => new Map<String, Object>(),
            '@microsoft.graph.conflictBehavior' => 'rename'
        }));
        HttpResponse res = new Http().send(req);
        if (res.getStatusCode() != 200 && res.getStatusCode() != 201) {
            throw new AuraHandledException('Create folder error: ' + res.getStatusCode());
        }
        Map<String, Object> body = (Map<String, Object>) JSON.deserializeUntyped(res.getBody());
        return new Map<String, String>{
            'id'  => (String) body.get('id'),
            'url' => (String) body.get('webUrl')
        };
    }

    @AuraEnabled
    public static String syncOpportunityFiles(Id opportunityId) {
        Opportunity opp = [
            SELECT Id, SharePoint_Folder_Id__c
            FROM Opportunity
            WHERE Id = :opportunityId
            LIMIT 1
        ];
        if (String.isBlank(opp.SharePoint_Folder_Id__c)) {
            throw new AuraHandledException('SharePoint folder has not been created for this Opportunity yet.');
        }

        SharePoint_Config__c cfg = SharePointService.getConfig();
        String token = SharePointService.getAccessToken();

        List<Map<String, Object>> allFiles = new List<Map<String, Object>>();
        collectFilesRecursively(cfg.Site_Id__c, token, opp.SharePoint_Folder_Id__c, allFiles, 0);

        if (allFiles.isEmpty()) {
            return 'No files found in this Opportunity\'s SharePoint folder.';
        }

        Map<String, SharePoint_Document__c> existingDocs = new Map<String, SharePoint_Document__c>();
        for (SharePoint_Document__c d : [
            SELECT Id, SharePoint_Item_Id__c, Status__c, Status_Changed_Date__c
            FROM SharePoint_Document__c
            WHERE Opportunity__c = :opp.Id
        ]) {
            existingDocs.put(d.SharePoint_Item_Id__c, d);
        }

        List<SharePoint_Document__c> toUpsert = new List<SharePoint_Document__c>();
        for (Map<String, Object> driveItem : allFiles) {

            String itemId = (String) driveItem.get('id');
            String statusVal = null;
            Map<String, Object> listItem = (Map<String, Object>) driveItem.get('listItem');
            if (listItem != null && listItem.containsKey('fields')) {
                Map<String, Object> fields = (Map<String, Object>) listItem.get('fields');
                if (fields != null && fields.containsKey('StatusFile')) {
                    statusVal = String.valueOf(fields.get('StatusFile'));
                }
            }

            SharePoint_Document__c prev = existingDocs.get(itemId);
            Datetime statusChanged = (prev != null) ? prev.Status_Changed_Date__c : System.now();
            if (prev != null && prev.Status__c != statusVal) {
                statusChanged = System.now();
            }

            String lastModStr = (String) driveItem.get('lastModifiedDateTime');
            Datetime lastModDt = String.isNotBlank(lastModStr)
                ? (Datetime) JSON.deserialize('"' + lastModStr + '"', Datetime.class)
                : null;

            String lastModBy = null;
            Map<String, Object> lmb = (Map<String, Object>) driveItem.get('lastModifiedBy');
            if (lmb != null) {
                Map<String, Object> usr = (Map<String, Object>) lmb.get('user');
                Map<String, Object> app = (Map<String, Object>) lmb.get('application');
                if (usr != null && usr.get('displayName') != null) {
                    lastModBy = (String) usr.get('displayName');
                } else if (app != null && app.get('displayName') != null) {
                    lastModBy = (String) app.get('displayName');
                }
            }

            String fileUrl = (String) driveItem.get('webUrl');
            if (String.isNotBlank(fileUrl) && fileUrl.length() > 255) {
                fileUrl = fileUrl.left(255);
            }

            toUpsert.add(new SharePoint_Document__c(
                SharePoint_Item_Id__c  = itemId,
                Opportunity__c         = opp.Id,
                File_Name__c           = (String) driveItem.get('name'),
                File_URL__c            = fileUrl,
                Status__c              = statusVal,
                Last_Modified_SP__c    = lastModDt,
                Last_Modified_By_SP__c = lastModBy,
                Status_Changed_Date__c = statusChanged
            ));
        }

        if (!toUpsert.isEmpty()) {
            upsert toUpsert SharePoint_Item_Id__c;
        }
        return 'Synced ' + toUpsert.size() + ' file(s) from SharePoint.';
    }

    private static void collectFilesRecursively(
        String siteId,
        String token,
        String folderId,
        List<Map<String, Object>> allFiles,
        Integer depth
    ) {
        if (depth > 5) return;
        HttpRequest req = new HttpRequest();
        req.setEndpoint('https://graph.microsoft.com/v1.0/sites/' + siteId + '/drive/items/' + folderId + '/children?$expand=listItem');
        req.setMethod('GET');
        req.setHeader('Authorization', 'Bearer ' + token);
        HttpResponse res = new Http().send(req);
        if (res.getStatusCode() != 200) {
            throw new AuraHandledException('SharePoint sync error: ' + res.getStatusCode() + ' ' + res.getBody());
        }
        Map<String, Object> payload = (Map<String, Object>) JSON.deserializeUntyped(res.getBody());
        List<Object> items = (List<Object>) payload.get('value');
        if (items == null) return;

        for (Object obj : items) {
            Map<String, Object> driveItem = (Map<String, Object>) obj;
            if (driveItem.containsKey('folder')) {
                collectFilesRecursively(siteId, token, (String) driveItem.get('id'), allFiles, depth + 1);
            } else if (driveItem.containsKey('file')) {
                allFiles.add(driveItem);
            }
        }
    }

    @AuraEnabled(cacheable=true)
    public static String getFolderUrl(Id opportunityId) {
        if (opportunityId == null) return null;
        Schema.DescribeSObjectResult dsr = opportunityId.getSObjectType().getDescribe();
        if (!dsr.fields.getMap().containsKey('sharepoint_folder_url__c')) {
            return null;
        }
        String objName = dsr.getName();
        List<SObject> recs = Database.query(
            'SELECT Id, SharePoint_Folder_URL__c FROM ' + String.escapeSingleQuotes(objName) + ' WHERE Id = :opportunityId LIMIT 1'
        );
        return recs.isEmpty() ? null : (String) recs[0].get('SharePoint_Folder_URL__c');
    }

    @AuraEnabled(cacheable=true)
    public static List<SharePoint_Document__c> getOpportunityDocuments(Id opportunityId) {
        return [
            SELECT Id, Name, File_Name__c, File_URL__c, Last_Modified_SP__c, Last_Modified_By_SP__c,
                   Days_In_Current_Status__c, SharePoint_Item_Id__c, Metadata__c, Status__c
            FROM SharePoint_Document__c
            WHERE Opportunity__c = :opportunityId
            ORDER BY Last_Modified_SP__c DESC NULLS LAST
        ];
    }
}