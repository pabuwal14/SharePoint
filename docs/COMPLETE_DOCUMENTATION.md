# Salesforce & SharePoint Integration — Complete Technical & Functional Documentation

## 1. Overview
A direct, native integration between **Salesforce CRM** and **Microsoft SharePoint Online** using the **Microsoft Graph API** (OAuth 2.0 Client Credentials). There are **zero recurring third-party, Power Automate, or AppExchange licensing fees**, and **0 bytes** of permanent file storage are consumed in Salesforce when using the custom LWC uploader.

---

## 2. Architecture & Components

### Apex Classes
| Class | Purpose |
| :--- | :--- |
| `SharePointService` | OAuth 2.0 token retrieval, folder creation, file upload with duplicate timestamp suffix (`resolveUniqueFileName`), and Closed-Lost folder archiving (`archiveFolder` via Graph `PATCH`). |
| `SharePointUploadController` | LWC backend (`getFolderContents`, `getFolderUrl`, `uploadFileToFolder`, `createSubFolder`, `syncOpportunityFiles`, `getOpportunityDocuments`). Dynamically resolves `SharePoint_Folder_Id__c` for any SObject. |
| `SharePointFileUploadQueueable` | Asynchronous upload handler for files attached via standard **Notes & Attachments**. |
| `SharePointArchiveQueueable` | Moves Opportunity folders into `_Archive_Closed_Lost` when `StageName` changes to `Closed Lost`. |

### Apex Triggers
- `OpportunitySharePointTrigger`:
  - On `Closed Won` (without folder): enqueues `SharePointHierarchyQueueable` to create the folder structure.
  - On `Closed Lost` (with folder): enqueues `SharePointArchiveQueueable` to move the folder to `_Archive_Closed_Lost`.

### Lightning Web Components (LWC)
- **`sharePointFilesList`**:
  - **Folder Browsing & Breadcrumbs:** Drill into subfolders inside Salesforce with instant client-side back navigation (`folderCache`).
  - **Search:** Live filter for files and folders.
  - **New Dropdown:** `Upload File` (0-byte direct upload to current folder) and `New Folder` (create subfolders).
  - **Drag & Drop:** Drop files directly onto the card to upload.
  - **Row Actions (`▼`):** `Open Folder`, `Open Salesforce Record`, `Download`, `Open in SharePoint`.
  - **Header Actions:** `Open Main Folder in SharePoint`, `Refresh` (syncs `SharePoint_Document__c` records + reloads folder).
  - **View All Modal:** Full-width table of all items with drill-down, breadcrumbs, and `SF Record` links.
- **`sharePointFileUploader`**: Standalone 0-byte upload component.

### Reports & Dashboards
- **Report:** `SharePoint Reports/SharePoint Documents by Status`
- **Dashboard:** `SharePoint Dashboards/SharePoint Documents Overview`

---

## 3. Key Features & Design Decisions

1. **Sales Uploads in Salesforce, Read-Only in SharePoint:**
   - Sales users have `Read` access in SharePoint, while Salesforce authenticates via the Azure App Registration (`Sites.ReadWrite.All`, `Files.ReadWrite.All`). Sales can upload from Salesforce without having write/delete access in SharePoint directly.
2. **Duplicate Filename Handling:**
   - Before uploading, `SharePointService.resolveUniqueFileName` checks if the file exists in the target folder. If it does, it appends `_yyyyMMdd_HHmmss` before the extension so it saves as a separate document.
3. **Closed - Lost Archiving:**
   - Automatically ensures `_Archive_Closed_Lost` exists in SharePoint and moves the Opportunity folder via Graph API `PATCH` (`parentReference`), updating `SharePoint_Folder_URL__c`.
4. **Generic SObject Support:**
   - `SharePointUploadController` inspects `recordId.getSObjectType().getDescribe()` safely and works on any object that has `SharePoint_Folder_Id__c` and `SharePoint_Folder_URL__c`.
