trigger OpportunitySharePointTrigger on Opportunity (after insert, after update) {
    Set<Id> closedWonOppIds = new Set<Id>();
    Set<Id> closedLostOppIds = new Set<Id>();
    for (Opportunity opp : Trigger.new) {
        Boolean isNewlyClosedWon = Trigger.isInsert
            ? (opp.StageName == 'Closed Won')
            : (opp.StageName == 'Closed Won' && Trigger.oldMap.get(opp.Id).StageName != 'Closed Won');

        if (isNewlyClosedWon && opp.SharePoint_Folder_Id__c == null) {
            closedWonOppIds.add(opp.Id);
        }

        Boolean isNewlyClosedLost = Trigger.isInsert
            ? (opp.StageName == 'Closed Lost')
            : (opp.StageName == 'Closed Lost' && Trigger.oldMap.get(opp.Id).StageName != 'Closed Lost');

        if (isNewlyClosedLost && opp.SharePoint_Folder_Id__c != null) {
            closedLostOppIds.add(opp.Id);
        }
    }
    if (!closedWonOppIds.isEmpty()) {
        System.enqueueJob(new SharePointHierarchyQueueable(closedWonOppIds));
    }
    if (!closedLostOppIds.isEmpty()) {
        System.enqueueJob(new SharePointArchiveQueueable(closedLostOppIds));
    }
}