import { LightningElement, api } from 'lwc';
import { ShowToastEvent } from 'lightning/platformShowToastEvent';
import uploadFileDirect from '@salesforce/apex/SharePointUploadController.uploadFileDirect';

export default class SharePointFileUploader extends LightningElement {
    @api recordId;
    isUploading = false;
    statusMessage = '';

    handleFileChange(event) {
        const file = event.target.files[0];
        if (!file) return;

        this.isUploading = true;
        this.statusMessage = '';

        const reader = new FileReader();
        reader.onload = () => {
            const base64 = reader.result.split(',')[1];
            uploadFileDirect({
                opportunityId: this.recordId,
                fileName: file.name,
                base64Data: base64
            })
            .then((msg) => {
                this.statusMessage = msg;
                this.dispatchEvent(new ShowToastEvent({
                    title: 'Success',
                    message: msg,
                    variant: 'success'
                }));
            })
            .catch((err) => {
                const msg = err.body ? err.body.message : err.message;
                this.dispatchEvent(new ShowToastEvent({
                    title: 'Upload Failed',
                    message: msg,
                    variant: 'error'
                }));
            })
            .finally(() => {
                this.isUploading = false;
            });
        };
        reader.readAsDataURL(file);
    }
}