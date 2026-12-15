import { LightningElement, api, wire } from 'lwc';
import { refreshApex } from '@salesforce/apex';
import { NavigationMixin } from 'lightning/navigation';
import { ShowToastEvent } from 'lightning/platformShowToastEvent';
import getFolderContents from '@salesforce/apex/SharePointUploadController.getFolderContents';
import getFolderUrl from '@salesforce/apex/SharePointUploadController.getFolderUrl';
import getOpportunityDocuments from '@salesforce/apex/SharePointUploadController.getOpportunityDocuments';
import syncOpportunityFiles from '@salesforce/apex/SharePointUploadController.syncOpportunityFiles';
import uploadFileToFolder from '@salesforce/apex/SharePointUploadController.uploadFileToFolder';
import createSubFolder from '@salesforce/apex/SharePointUploadController.createSubFolder';

export default class SharePointFilesList extends NavigationMixin(LightningElement) {
    @api recordId;
    items = [];
    folderCache = {};
    wiredSfDocsResult;
    sfDocs = [];
    sfDocByItemId = {};
    rootFolderUrl = null;
    breadcrumbs = [{ index: 0, key: 'root', id: null, label: 'Opportunity Folder' }];
    currentFolderId = null;
    searchTerm = '';
    showUpload = false;
    showNewFolder = false;
    showViewAllModal = false;
    newFolderName = '';
    isBusy = false;

    @wire(getFolderUrl, { opportunityId: '$recordId' })
    wiredFolderUrl({ data }) {
        if (data) {
            this.rootFolderUrl = data;
        }
    }

    @wire(getOpportunityDocuments, { opportunityId: '$recordId' })
    wiredSfDocs(result) {
        this.wiredSfDocsResult = result;
        const { data } = result;
        if (data) {
            this.sfDocs = data;
            const map = {};
            data.forEach((d) => {
                if (d.SharePoint_Item_Id__c) {
                    map[d.SharePoint_Item_Id__c] = d.Id;
                }
            });
            this.sfDocByItemId = map;
            // Re-attach sfRecordId if items already loaded
            this.items = this.items.map((item) => ({
                ...item,
                sfRecordId: map[item.id] || null
            }));
        }
    }

    connectedCallback() {
        this.loadFolder(null);
    }

    get filteredItems() {
        if (!this.searchTerm) return this.items;
        const term = this.searchTerm.toLowerCase();
        return this.items.filter((i) => (i.name || '').toLowerCase().includes(term));
    }

    get itemCount() {
        return this.filteredItems ? this.filteredItems.length : 0;
    }

    get hasItems() {
        return this.filteredItems && this.filteredItems.length > 0;
    }

    get hasBreadcrumbs() {
        return this.breadcrumbs && this.breadcrumbs.length > 1;
    }

    get hasSfDocs() {
        return this.sfDocs && this.sfDocs.length > 0;
    }

    async loadFolder(folderId, forceRefresh = false) {
        const cacheKey = folderId || 'root';
        if (!forceRefresh && this.folderCache[cacheKey]) {
            this.items = this.folderCache[cacheKey];
            this.currentFolderId = folderId;
            this.isBusy = false;
            return;
        }
        this.isBusy = true;
        try {
            const data = await getFolderContents({
                opportunityId: this.recordId,
                folderId: folderId
            });
            const mapped = (data || []).map((d) => {
                const dt = d.lastModifiedDateTime
                    ? new Intl.DateTimeFormat('en-US', {
                          month: 'long',
                          day: 'numeric',
                          year: 'numeric'
                      }).format(new Date(d.lastModifiedDateTime))
                    : '';
                const subtitle = d.isFolder
                    ? `${d.lastModifiedBy} • ${d.childCount} item(s)`
                    : dt
                    ? `${d.lastModifiedBy} • ${dt}`
                    : d.lastModifiedBy;

                return {
                    id: d.id,
                    name: d.name,
                    webUrl: d.webUrl,
                    downloadUrl: d.downloadUrl,
                    isFolder: d.isFolder,
                    typeLabel: d.isFolder ? `Folder (${d.childCount} items)` : 'File',
                    modifiedBy: d.lastModifiedBy,
                    modifiedDate: dt,
                    sfRecordId: this.sfDocByItemId[d.id] || null,
                    iconName: d.isFolder ? 'doctype:folder' : this.resolveIcon(d.name),
                    subtitle
                };
            });
            mapped.sort((a, b) => {
                if (a.isFolder !== b.isFolder) return a.isFolder ? -1 : 1;
                return (a.name || '').localeCompare(b.name || '');
            });
            this.items = mapped;
            this.folderCache[cacheKey] = mapped;
            this.currentFolderId = folderId;
        } catch (e) {
            this.items = [];
            this.toast('SharePoint Error', e?.body?.message || e.message, 'error');
        } finally {
            this.isBusy = false;
        }
    }

    resolveIcon(fileName) {
        const lower = (fileName || '').toLowerCase();
        if (lower.endsWith('.doc') || lower.endsWith('.docx')) return 'doctype:word';
        if (lower.endsWith('.ppt') || lower.endsWith('.pptx')) return 'doctype:ppt';
        if (lower.endsWith('.xls') || lower.endsWith('.xlsx') || lower.endsWith('.csv')) return 'doctype:excel';
        if (lower.endsWith('.pdf')) return 'doctype:pdf';
        return 'doctype:unknown';
    }

    handleSearchChange(event) {
        this.searchTerm = event.target.value;
    }

    handleFolderClick(event) {
        this.openFolder(event.currentTarget.dataset.id, event.currentTarget.dataset.name);
    }

    openFolder(folderId, folderName) {
        const nextIdx = this.breadcrumbs.length;
        this.breadcrumbs = [
            ...this.breadcrumbs,
            { index: nextIdx, key: folderId, id: folderId, label: folderName }
        ];
        this.searchTerm = '';
        this.loadFolder(folderId);
    }

    handleBreadcrumbClick(event) {
        const idx = Number(event.currentTarget.dataset.index);
        const target = this.breadcrumbs[idx];
        this.breadcrumbs = this.breadcrumbs.slice(0, idx + 1);
        this.searchTerm = '';
        this.loadFolder(target.id);
    }

    handleOpenRootFolder() {
        if (this.rootFolderUrl) {
            window.open(this.rootFolderUrl, '_blank', 'noopener,noreferrer');
        }
    }

    async handleRefresh() {
        this.isBusy = true;
        try {
            await syncOpportunityFiles({ opportunityId: this.recordId });
            if (this.wiredSfDocsResult) {
                await refreshApex(this.wiredSfDocsResult);
            }
        } catch (e) {
            // Non-Opportunity records or missing folder: still refresh folder view
        }
        await this.loadFolder(this.currentFolderId, true);
    }

    handleNewMenuSelect(event) {
        const val = event.detail.value;
        if (val === 'upload') {
            this.showUpload = !this.showUpload;
            this.showNewFolder = false;
        } else if (val === 'newFolder') {
            this.showNewFolder = !this.showNewFolder;
            this.showUpload = false;
        }
    }

    handleFolderNameChange(event) {
        this.newFolderName = event.target.value;
    }

    handleCancelNewFolder() {
        this.showNewFolder = false;
        this.newFolderName = '';
    }

    async handleCreateFolder() {
        const name = (this.newFolderName || '').trim();
        if (!name) return;
        this.isBusy = true;
        try {
            await createSubFolder({
                opportunityId: this.recordId,
                parentFolderId: this.currentFolderId,
                folderName: name
            });
            this.showNewFolder = false;
            this.newFolderName = '';
            this.toast('Folder Created', `Created "${name}" in SharePoint.`, 'success');
            await this.loadFolder(this.currentFolderId, true);
        } catch (e) {
            this.toast('Create Folder Failed', e?.body?.message || e.message, 'error');
            this.isBusy = false;
        }
    }

    handleDragOver(event) {
        event.preventDefault();
    }

    handleDrop(event) {
        event.preventDefault();
        const file = event.dataTransfer?.files?.[0];
        if (file) {
            this.uploadFile(file);
        }
    }

    handleFileSelected(event) {
        const file = event.target.files[0];
        if (file) {
            this.uploadFile(file);
        }
    }

    uploadFile(file) {
        this.isBusy = true;
        const reader = new FileReader();
        reader.onload = async () => {
            try {
                const base64 = reader.result.split(',')[1];
                const msg = await uploadFileToFolder({
                    opportunityId: this.recordId,
                    folderId: this.currentFolderId,
                    fileName: file.name,
                    base64Data: base64
                });
                this.showUpload = false;
                this.toast('Upload Complete', msg, 'success');
                await this.loadFolder(this.currentFolderId, true);
            } catch (e) {
                this.toast('Upload Failed', e?.body?.message || e.message, 'error');
                this.isBusy = false;
            }
        };
        reader.readAsDataURL(file);
    }

    handleMenuSelect(event) {
        const action = event.detail.value;
        const ds = event.currentTarget.dataset;
        if (action === 'openFolder') {
            this.openFolder(ds.id, ds.name);
        } else if (action === 'openSf' && ds.sfid) {
            this.navigateToRecord(ds.sfid);
        } else if (action === 'download' && ds.download) {
            window.open(ds.download, '_blank', 'noopener,noreferrer');
        } else if (action === 'openSp' && ds.url) {
            window.open(ds.url, '_blank', 'noopener,noreferrer');
        }
    }

    handleOpenViewAll() {
        this.showViewAllModal = true;
    }

    handleCloseViewAll() {
        this.showViewAllModal = false;
    }

    handleOpenSfRecord(event) {
        const sfId = event.currentTarget.dataset.sfid;
        if (sfId) {
            this.showViewAllModal = false;
            this.navigateToRecord(sfId);
        }
    }

    navigateToRecord(recordId) {
        this[NavigationMixin.Navigate]({
            type: 'standard__recordPage',
            attributes: {
                recordId,
                actionName: 'view'
            }
        });
    }

    toast(title, message, variant) {
        this.dispatchEvent(new ShowToastEvent({ title, message, variant }));
    }
}