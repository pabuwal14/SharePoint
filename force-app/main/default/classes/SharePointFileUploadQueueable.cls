public class SharePointFileUploadQueueable implements Queueable, Database.AllowsCallouts {
    private Set<Id> contentDocumentIds;
    private Map<Id, Id> docToParentMap;
    private String workingUserName;

    public SharePointFileUploadQueueable(Set<Id> contentDocumentIds, Map<Id, Id> docToParentMap) {
        this(contentDocumentIds, docToParentMap, UserInfo.getName());
    }

    public SharePointFileUploadQueueable(Set<Id> contentDocumentIds, Map<Id, Id> docToParentMap, String workingUserName) {
        this.contentDocumentIds = contentDocumentIds;
        this.docToParentMap = docToParentMap;
        this.workingUserName = String.isNotBlank(workingUserName) ? workingUserName : UserInfo.getName();
    }

    public void execute(QueueableContext ctx) {
        // Group parent record IDs by SObject API name
        Map<String, Set<Id>> idsByObject = new Map<String, Set<Id>>();
        for (Id parentId : docToParentMap.values()) {
            String objName = parentId.getSObjectType().getDescribe().getName();
            if (!idsByObject.containsKey(objName)) {
                idsByObject.put(objName, new Set<Id>());
            }
            idsByObject.get(objName).add(parentId);
        }

        // Dynamically query SharePoint_Folder_Id__c on each configured object
        Map<Id, String> parentToFolderId = new Map<Id, String>();
        for (String objName : idsByObject.keySet()) {
            Set<Id> recIds = idsByObject.get(objName);
            String soql = 'SELECT Id, SharePoint_Folder_Id__c FROM ' + String.escapeSingleQuotes(objName) +
                          ' WHERE Id IN :recIds AND SharePoint_Folder_Id__c != null';
            for (SObject rec : Database.query(soql)) {
                parentToFolderId.put(rec.Id, (String) rec.get('SharePoint_Folder_Id__c'));
            }
        }
        if (parentToFolderId.isEmpty()) return;

        List<ContentVersion> versions = [
            SELECT ContentDocumentId, Title, FileExtension, VersionData
            FROM ContentVersion
            WHERE ContentDocumentId IN :contentDocumentIds AND IsLatest = true
        ];
        if (versions.isEmpty()) return;

        String token = SharePointService.getAccessToken();
        List<SharePoint_Document__c> docsToUpsert = new List<SharePoint_Document__c>();
        for (ContentVersion cv : versions) {
            Id parentId = docToParentMap.get(cv.ContentDocumentId);
            String folderId = parentToFolderId.get(parentId);
            if (String.isBlank(folderId)) continue;

            String fileName = String.isNotBlank(cv.FileExtension)
                ? cv.Title + '.' + cv.FileExtension
                : cv.Title;

            SharePointService.uploadFile(token, folderId, fileName, cv.VersionData);
        }
    }
}