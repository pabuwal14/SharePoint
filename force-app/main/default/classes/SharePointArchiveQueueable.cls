public with sharing class SharePointArchiveQueueable implements Queueable, Database.AllowsCallouts {
    private Set<Id> oppIds;

    public SharePointArchiveQueueable(Set<Id> oppIds) {
        this.oppIds = oppIds;
    }

    public void execute(QueueableContext ctx) {
        if (oppIds == null || oppIds.isEmpty()) return;

        List<Opportunity> opps = [
            SELECT Id, SharePoint_Folder_Id__c, SharePoint_Folder_URL__c
            FROM Opportunity
            WHERE Id IN :oppIds AND SharePoint_Folder_Id__c != null
        ];
        if (opps.isEmpty()) return;

        String token = SharePointService.getAccessToken();
        List<Opportunity> toUpdate = new List<Opportunity>();
        for (Opportunity opp : opps) {
            String newUrl = SharePointService.archiveFolder(token, opp.SharePoint_Folder_Id__c);
            if (String.isNotBlank(newUrl)) {
                toUpdate.add(new Opportunity(
                    Id = opp.Id,
                    SharePoint_Folder_URL__c = newUrl
                ));
            }
        }
        if (!toUpdate.isEmpty()) {
            update toUpdate;
        }
    }
}