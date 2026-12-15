@isTest
private class SharePointIntegrationTest {

    private class MockGraphHttp implements HttpCalloutMock {
        public HTTPResponse respond(HTTPRequest req) {
            HttpResponse res = new HttpResponse();
            String endpoint = req.getEndpoint();
            String method = req.getMethod();
            res.setHeader('Content-Type', 'application/json');

            if (endpoint.contains('oauth2/v2.0/token')) {
                res.setStatusCode(200);
                res.setBody('{"access_token":"mock_token_123"}');
                return res;
            }
            if (method == 'GET' && endpoint.contains('?$select=id')) {
                // Simulate existing file for duplicate check, or archive folder
                res.setStatusCode(200);
                res.setBody('{"id":"item_existing_123"}');
                return res;
            }
            if (method == 'GET' && endpoint.contains('/children')) {
                res.setStatusCode(200);
                res.setBody('{"value":[' +
                    '{"id":"folder_1","name":"Contracts","webUrl":"https://sp.test/Contracts","folder":{"childCount":2},"lastModifiedDateTime":"2026-12-15T10:00:00Z","lastModifiedBy":{"user":{"displayName":"Shivam"}}},' +
                    '{"id":"file_1","name":"Proposal.docx","webUrl":"https://sp.test/Proposal.docx","@microsoft.graph.downloadUrl":"https://sp.test/dl/Proposal.docx","file":{},"lastModifiedDateTime":"2026-12-15T10:05:00Z","lastModifiedBy":{"user":{"displayName":"SharePoint App"}},"listItem":{"fields":{"StatusFile":"New"}}}' +
                ']}');
                return res;
            }
            if (method == 'POST' && endpoint.contains('/invite')) {
                res.setStatusCode(200);
                res.setBody('{"value":[]}');
                return res;
            }
            if (method == 'POST' && endpoint.contains('/children')) {
                res.setStatusCode(201);
                res.setBody('{"id":"new_folder_123","webUrl":"https://sp.test/NewFolder"}');
                return res;
            }
            if (method == 'PUT' && endpoint.contains(':/content')) {
                res.setStatusCode(201);
                res.setBody('{"id":"uploaded_file_123","webUrl":"https://sp.test/Uploaded.docx"}');
                return res;
            }
            if (method == 'PATCH') {
                res.setStatusCode(200);
                res.setBody('{"id":"folder_archived_123","webUrl":"https://sp.test/_Archive_Closed_Lost/Opp"}');
                return res;
            }
            res.setStatusCode(200);
            res.setBody('{}');
            return res;
        }
    }

    @testSetup
    static void setupData() {
        SharePoint_Config__c cfg = new SharePoint_Config__c(
            SetupOwnerId = UserInfo.getOrganizationId(),
            Tenant_Id__c = 'tenant-123',
            Client_Id__c = 'client-123',
            Client_Secret__c = 'secret-123',
            Site_Id__c = 'site-123'
        );
        insert cfg;

        Opportunity opp = new Opportunity(
            Name = 'Test SP Opp',
            StageName = 'Prospecting',
            CloseDate = Date.today().addDays(10),
            SharePoint_Folder_Id__c = 'root_folder_123',
            SharePoint_Folder_URL__c = 'https://sp.test/Test_SP_Opp'
        );
        insert opp;
    }

    @isTest
    static void testServiceMethods() {
        Test.setMock(HttpCalloutMock.class, new MockGraphHttp());
        Test.startTest();
        String token = SharePointService.getAccessToken();
        System.assertEquals('mock_token_123', token);

        Map<String, String> folder = SharePointService.createFolder(token, 'MyFolder');
        System.assertEquals('new_folder_123', folder.get('id'));

        SharePointService.uploadFile(token, 'root_folder_123', 'Contract.pdf', Blob.valueOf('hello'));
        SharePointService.grantFolderAccess(token, 'root_folder_123', 'user@test.com');
        String archivedUrl = SharePointService.archiveFolder(token, 'root_folder_123');
        System.assert(archivedUrl.contains('_Archive_Closed_Lost'));
        Test.stopTest();
    }

    @isTest
    static void testControllerMethods() {
        Test.setMock(HttpCalloutMock.class, new MockGraphHttp());
        Opportunity opp = [SELECT Id FROM Opportunity LIMIT 1];
        Contact c = new Contact(LastName = 'NoFolderField');
        insert c;

        Test.startTest();
        String uploadMsg = SharePointUploadController.uploadFileDirect(
            opp.Id, 'Test.docx', EncodingUtil.base64Encode(Blob.valueOf('data'))
        );
        System.assert(uploadMsg.contains('Uploaded'));

        List<Map<String, Object>> contents = SharePointUploadController.getFolderContents(opp.Id, null);
        System.assertEquals(2, contents.size());

        List<Map<String, Object>> contactContents = SharePointUploadController.getFolderContents(c.Id, null);
        System.assertEquals(0, contactContents.size());

        System.assertEquals('https://sp.test/Test_SP_Opp', SharePointUploadController.getFolderUrl(opp.Id));
        System.assertEquals(null, SharePointUploadController.getFolderUrl(c.Id));

        Map<String, String> sub = SharePointUploadController.createSubFolder(opp.Id, null, 'Sub1');
        System.assertEquals('new_folder_123', sub.get('id'));

        String syncMsg = SharePointUploadController.syncOpportunityFiles(opp.Id);
        System.assert(syncMsg.contains('Synced 1 file(s)'));

        List<SharePoint_Document__c> docs = SharePointUploadController.getOpportunityDocuments(opp.Id);
        System.assertEquals(1, docs.size());
        Test.stopTest();
    }

    @isTest
    static void testQueueablesAndTrigger() {
        Test.setMock(HttpCalloutMock.class, new MockGraphHttp());
        Opportunity opp = [SELECT Id, StageName FROM Opportunity LIMIT 1];

        ContentVersion cv = new ContentVersion(
            Title = 'NotesFile',
            PathOnClient = 'NotesFile.txt',
            VersionData = Blob.valueOf('file body')
        );
        insert cv;
        Id docId = [SELECT ContentDocumentId FROM ContentVersion WHERE Id = :cv.Id].ContentDocumentId;

        Test.startTest();
        insert new ContentDocumentLink(
            ContentDocumentId = docId,
            LinkedEntityId = opp.Id,
            ShareType = 'V'
        );
        opp.StageName = 'Closed Lost';
        update opp;
        Test.stopTest();

        Opportunity updated = [SELECT SharePoint_Folder_URL__c FROM Opportunity WHERE Id = :opp.Id];
        System.assert(updated.SharePoint_Folder_URL__c.contains('_Archive_Closed_Lost'));
    }
}