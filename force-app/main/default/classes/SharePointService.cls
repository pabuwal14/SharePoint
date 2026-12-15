public with sharing class SharePointService {
    public static SharePoint_Config__c getConfig() {
        SharePoint_Config__c cfg = SharePoint_Config__c.getOrgDefaults();
        if (cfg == null || String.isBlank(cfg.Tenant_Id__c) || String.isBlank(cfg.Client_Id__c) || String.isBlank(cfg.Client_Secret__c) || String.isBlank(cfg.Site_Id__c)) {
            throw new CalloutException('SharePoint_Config__c org defaults are not configured.');
        }
        return cfg;
    }

    public static String getAccessToken() {
        SharePoint_Config__c cfg = getConfig();
        HttpRequest req = new HttpRequest();
        req.setEndpoint('https://login.microsoftonline.com/' + cfg.Tenant_Id__c + '/oauth2/v2.0/token');
        req.setMethod('POST');
        req.setHeader('Content-Type', 'application/x-www-form-urlencoded');
        req.setBody(
            'client_id=' + EncodingUtil.urlEncode(cfg.Client_Id__c, 'UTF-8') +
            '&client_secret=' + EncodingUtil.urlEncode(cfg.Client_Secret__c, 'UTF-8') +
            '&scope=' + EncodingUtil.urlEncode('https://graph.microsoft.com/.default', 'UTF-8') +
            '&grant_type=client_credentials'
        );
        HttpResponse res = new Http().send(req);
        if (res.getStatusCode() != 200) {
            throw new CalloutException('Token error: ' + res.getStatusCode() + ' ' + res.getBody());
        }
        Map<String, Object> body = (Map<String, Object>) JSON.deserializeUntyped(res.getBody());
        return (String) body.get('access_token');
    }

    public static Map<String, String> createFolder(String accessToken, String folderName) {
        return createSubfolder(accessToken, null, folderName);
    }

    public static Map<String, String> createSubfolder(String accessToken, String parentFolderId, String folderName) {
        SharePoint_Config__c cfg = getConfig();
        String safeName = sanitizeName(folderName);
        String endpoint = String.isBlank(parentFolderId)
            ? 'https://graph.microsoft.com/v1.0/sites/' + cfg.Site_Id__c + '/drive/root/children'
            : 'https://graph.microsoft.com/v1.0/sites/' + cfg.Site_Id__c + '/drive/items/' + parentFolderId + '/children';
        HttpRequest req = new HttpRequest();
        req.setEndpoint(endpoint);
        req.setMethod('POST');
        req.setHeader('Authorization', 'Bearer ' + accessToken);
        req.setHeader('Content-Type', 'application/json');
        req.setBody(JSON.serialize(new Map<String, Object>{
            'name' => safeName,
            'folder' => new Map<String, Object>(),
            '@microsoft.graph.conflictBehavior' => 'rename'
        }));
        HttpResponse res = new Http().send(req);
        if (res.getStatusCode() != 200 && res.getStatusCode() != 201) {
            throw new CalloutException('Folder creation error: ' + res.getStatusCode() + ' ' + res.getBody());
        }
        Map<String, Object> body = (Map<String, Object>) JSON.deserializeUntyped(res.getBody());
        return new Map<String, String>{
            'id'  => (String) body.get('id'),
            'url' => (String) body.get('webUrl')
        };
    }

    public static void uploadFile(String accessToken, String folderId, String fileName, Blob fileBody) {
        SharePoint_Config__c cfg = getConfig();
        String targetName = resolveUniqueFileName(accessToken, cfg.Site_Id__c, folderId, sanitizeName(fileName));
        String safeFile = EncodingUtil.urlEncode(targetName, 'UTF-8').replace('+', '%20');
        HttpRequest req = new HttpRequest();
        req.setEndpoint('https://graph.microsoft.com/v1.0/sites/' + cfg.Site_Id__c + '/drive/items/' + folderId + ':/' + safeFile + ':/content');
        req.setMethod('PUT');
        req.setHeader('Authorization', 'Bearer ' + accessToken);
        req.setHeader('Content-Type', 'application/octet-stream');
        req.setBodyAsBlob(fileBody);
        HttpResponse res = new Http().send(req);
        if (res.getStatusCode() != 200 && res.getStatusCode() != 201) {
            throw new CalloutException('File upload error: ' + res.getStatusCode() + ' ' + res.getBody());
        }
    }

    /**
     * Checks if a file with the same name already exists in the folder.
     * If it does, appends a timestamp suffix so it saves as a separate file.
     */
    private static String resolveUniqueFileName(String accessToken, String siteId, String folderId, String cleanName) {
        String safeFile = EncodingUtil.urlEncode(cleanName, 'UTF-8').replace('+', '%20');
        HttpRequest checkReq = new HttpRequest();
        checkReq.setEndpoint('https://graph.microsoft.com/v1.0/sites/' + siteId + '/drive/items/' + folderId + ':/' + safeFile + '?$select=id');
        checkReq.setMethod('GET');
        checkReq.setHeader('Authorization', 'Bearer ' + accessToken);
        HttpResponse checkRes = new Http().send(checkReq);
        if (checkRes.getStatusCode() != 200) {
            return cleanName;
        }
        String stamp = Datetime.now().format('yyyyMMdd_HHmmss');
        Integer dotIdx = cleanName.lastIndexOf('.');
        if (dotIdx > 0) {
            return cleanName.substring(0, dotIdx) + '_' + stamp + cleanName.substring(dotIdx);
        }
        return cleanName + '_' + stamp;
    }

    /**
     * Moves an Opportunity folder into _Archive/Closed - Lost via Graph API PATCH.
     */
    public static String archiveFolder(String accessToken, String folderId) {
        SharePoint_Config__c cfg = getConfig();
        String archiveParentId = ensureArchiveFolder(accessToken, cfg.Site_Id__c);

        HttpRequest req = new HttpRequest();
        req.setEndpoint('https://graph.microsoft.com/v1.0/sites/' + cfg.Site_Id__c + '/drive/items/' + folderId);
        req.setMethod('PATCH');
        req.setHeader('Authorization', 'Bearer ' + accessToken);
        req.setHeader('Content-Type', 'application/json');
        req.setBody(JSON.serialize(new Map<String, Object>{
            'parentReference' => new Map<String, String>{ 'id' => archiveParentId }
        }));
        HttpResponse res = new Http().send(req);
        if (res.getStatusCode() != 200) {
            throw new CalloutException('Archive folder error: ' + res.getStatusCode() + ' ' + res.getBody());
        }
        Map<String, Object> body = (Map<String, Object>) JSON.deserializeUntyped(res.getBody());
        return (String) body.get('webUrl');
    }

    private static String ensureArchiveFolder(String accessToken, String siteId) {
        String archiveName = '_Archive_Closed_Lost';
        HttpRequest getReq = new HttpRequest();
        getReq.setEndpoint('https://graph.microsoft.com/v1.0/sites/' + siteId + '/drive/root:/' + archiveName + '?$select=id');
        getReq.setMethod('GET');
        getReq.setHeader('Authorization', 'Bearer ' + accessToken);
        HttpResponse getRes = new Http().send(getReq);
        if (getRes.getStatusCode() == 200) {
            Map<String, Object> existing = (Map<String, Object>) JSON.deserializeUntyped(getRes.getBody());
            return (String) existing.get('id');
        }

        HttpRequest createReq = new HttpRequest();
        createReq.setEndpoint('https://graph.microsoft.com/v1.0/sites/' + siteId + '/drive/root/children');
        createReq.setMethod('POST');
        createReq.setHeader('Authorization', 'Bearer ' + accessToken);
        createReq.setHeader('Content-Type', 'application/json');
        createReq.setBody(JSON.serialize(new Map<String, Object>{
            'name' => archiveName,
            'folder' => new Map<String, Object>(),
            '@microsoft.graph.conflictBehavior' => 'rename'
        }));
        HttpResponse createRes = new Http().send(createReq);
        if (createRes.getStatusCode() != 200 && createRes.getStatusCode() != 201) {
            throw new CalloutException('Create archive folder error: ' + createRes.getStatusCode() + ' ' + createRes.getBody());
        }
        Map<String, Object> created = (Map<String, Object>) JSON.deserializeUntyped(createRes.getBody());
        return (String) created.get('id');
    }

    public static void grantFolderAccess(String accessToken, String folderId, String userEmail) {
        if (String.isBlank(userEmail)) return;
        SharePoint_Config__c cfg = getConfig();
        HttpRequest req = new HttpRequest();
        req.setEndpoint('https://graph.microsoft.com/v1.0/sites/' + cfg.Site_Id__c + '/drive/items/' + folderId + '/invite');
        req.setMethod('POST');
        req.setHeader('Authorization', 'Bearer ' + accessToken);
        req.setHeader('Content-Type', 'application/json');
        req.setBody(JSON.serialize(new Map<String, Object>{
            'recipients' => new List<Object>{ new Map<String, String>{ 'email' => userEmail } },
            'roles' => new List<String>{ 'write' },
            'requireSignIn' => true,
            'sendInvitation' => false
        }));
        HttpResponse res = new Http().send(req);
        if (res.getStatusCode() != 200 && res.getStatusCode() != 201) {
            // Do not fail folder creation if Salesforce user email is not in M365 tenant
            System.debug(LoggingLevel.WARN, 'Grant access skipped: ' + res.getStatusCode() + ' ' + res.getBody());
        }
    }

    private static String sanitizeName(String name) {
        return name.replaceAll('[\\\\/:*?"<>|#%]', '_').trim();
    }
}