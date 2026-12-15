# Salesforce & SharePoint Integration — Step-by-Step Setup Guide

## 1. Microsoft Azure & SharePoint Setup (IndirectIT)

1. **Create SharePoint Site & Document Library:**
   - Site: `SF Data Repository`
   - Document Library: `Opportunities`
2. **Create Permission Level (`Contribute - No Delete`):**
   - Go to **Site Settings → Site permissions → Advanced permissions settings → Permission Levels**.
   - Click **Contribute** → **Copy Permission Level** → name it `Contribute - No Delete`.
   - Uncheck **Delete Items** and **Delete Versions** → **Create**.
3. **Configure Library Permissions:**
   - Open `Opportunities` library → **Library settings → Permissions for this document library → Stop Inheriting Permissions**.
   - Assign M365 Security Groups:
     - **Sales:** `Read`
     - **Project Management:** `Contribute - No Delete`
     - **Procurement / Accounting / Site Owners:** `Full Control`
4. **Azure App Registration (Microsoft Entra ID):**
   - Register an App in Entra ID.
   - Add **API Permissions → Microsoft Graph → Application permissions**:
     - `Sites.ReadWrite.All`
     - `Files.ReadWrite.All`
   - Grant **Admin Consent**.
   - Create a **Client Secret** (12 or 24 months) and record:
     - `Tenant ID`
     - `Client ID`
     - `Client Secret`
     - `Site ID` and `Drive ID`

---

## 2. Salesforce Deployment

Deploy the metadata from this repository to your target Salesforce org:

```bash
sf project deploy start -o <target-org-alias> -d force-app/main/default
```

### Included Components
- **Apex Classes:** `SharePointService`, `SharePointUploadController`, `SharePointFileUploadQueueable`, `SharePointArchiveQueueable`
- **Apex Trigger:** `OpportunitySharePointTrigger`
- **Lightning Web Components:** `sharePointFilesList`, `sharePointFileUploader`
- **Reports & Dashboards:** `SharePoint Reports/SharePoint Documents by Status`, `SharePoint Dashboards/SharePoint Documents Overview`

---

## 3. Salesforce Post-Deployment Configuration

1. **Remote Site Settings:**
   - `https://login.microsoftonline.com`
   - `https://graph.microsoft.com`
2. **Custom Setting (`SharePoint_Config__c`):**
   - Go to **Setup → Custom Settings → SharePoint Config → Manage → New**.
   - Populate `Tenant_Id__c`, `Client_Id__c`, `Client_Secret__c`, `Site_Id__c`, and `Drive_Id__c`.
3. **Custom Metadata (`SharePoint_Folder_Rule__mdt`):**
   - Go to **Setup → Custom Metadata Types → SharePoint Folder Rule → Manage Records**.
   - Configure folder rules per object (e.g., `Opportunity`, `SCMC__Sales_Order__c`).
4. **Add LWC to Lightning Record Page:**
   - Open any **Opportunity** (or any object with `SharePoint_Folder_Id__c`) → **⚙️ Edit Page**.
   - Drag **`SharePoint Files List`** onto the page → **Save** → **Activate**.

---

## 4. Using on Any Other Salesforce Object (Generic Setup)

1. Create `SharePoint_Folder_Id__c` (Text 255) and `SharePoint_Folder_URL__c` (URL 255) on the object.
2. Add a rule in `SharePoint_Folder_Rule__mdt` and a trigger/Flow to enqueue `SharePointHierarchyQueueable`.
3. Drag **`SharePoint Files List`** onto that object's Lightning Record Page.
