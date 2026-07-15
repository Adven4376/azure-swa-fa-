/**
 * Enterprise Product Issue Reporting Portal - Frontend Controller
 */

// Application configuration - resolves paths dynamically for local dev vs cloud SWA environments
const CONFIG = {
    API_ENDPOINT: (window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1')
        ? 'http://localhost:7071/api/issue/submit'
        : '/api/issue/submit', 
    FUNCTION_KEY: '' // Required only if deploying as a standalone, non-integrated Function App
};

// Application State
const state = {
    selectedFiles: []
};

// UI Elements
const elements = {
    form: document.getElementById('issueForm'),
    productTitle: document.getElementById('productTitle'),
    customerName: document.getElementById('customerName'),
    impactLevel: document.getElementById('impactLevel'),
    reporterName: document.getElementById('reporterName'),
    reporterEmail: document.getElementById('reporterEmail'),
    occurrenceTime: document.getElementById('occurrenceTime'),
    description: document.getElementById('description'),
    dropZone: document.getElementById('dropZone'),
    fileInput: document.getElementById('attachments'),
    filePreview: document.getElementById('filePreview'),
    submitBtn: document.getElementById('submitBtn'),
    loader: document.getElementById('loader'),
    toast: document.getElementById('toast'),
    toastClose: document.getElementById('toastClose')
};

// Allowed upload definitions
const FILE_LIMITS = {
    maxCount: 5,
    maxSizeBytes: 10 * 1024 * 1024, // 10MB
    allowedExtensions: ['.pdf', '.png', '.jpg', '.jpeg', '.docx', '.xlsx', '.zip']
};

/* ----------------------------------------------------
   INITIALIZATION & OUTLOOK ADD-IN INTEGRATION
---------------------------------------------------- */
document.addEventListener('DOMContentLoaded', () => {
    if (typeof Office !== 'undefined') {
        Office.onReady((info) => {
            setupEventListeners();
            setDefaultDateTime();
            if (info.host === Office.HostType.Outlook) {
                initializeOutlookContext();
            }
        });
    } else {
        setupEventListeners();
        setDefaultDateTime();
    }
});

/**
 * Detects the active Outlook mail item and populates the form inputs automatically.
 */
function initializeOutlookContext() {
    const item = Office.context.mailbox.item;
    if (!item) return;

    // 1. Populate Subject / Title
    if (item.subject) {
        elements.productTitle.value = item.subject;
        clearInputError(elements.productTitle, 'titleError');
    }

    // 2. Populate Reporter Info (from Sender)
    if (item.from) {
        if (item.from.displayName) {
            elements.reporterName.value = item.from.displayName;
            clearInputError(elements.reporterName, 'reporterNameError');
        }
        if (item.from.emailAddress) {
            elements.reporterEmail.value = item.from.emailAddress;
            clearInputError(elements.reporterEmail, 'reporterEmailError');
            
            // Infer Customer Name from email domain (e.g. user@acme.com -> Acme)
            const domainMatch = item.from.emailAddress.match(/@([^.]+)\./);
            if (domainMatch && domainMatch[1]) {
                const domain = domainMatch[1];
                const inferredCustomer = domain.charAt(0).toUpperCase() + domain.slice(1);
                elements.customerName.value = inferredCustomer;
                clearInputError(elements.customerName, 'customerError');
            }
        }
    }

    // 3. Populate Incident Time (dateTimeCreated of the email)
    if (item.dateTimeCreated) {
        try {
            const createdDate = new Date(item.dateTimeCreated);
            createdDate.setMinutes(createdDate.getMinutes() - createdDate.getTimezoneOffset());
            elements.occurrenceTime.value = createdDate.toISOString().slice(0, 16);
            clearInputError(elements.occurrenceTime, 'timeError');
        } catch (e) {
            console.error('Error parsing email datetime:', e);
        }
    }

    // 4. Asynchronously fetch email body for Description
    if (item.body) {
        item.body.getAsync(Office.CoercionType.Text, (result) => {
            if (result.status === Office.MailboxEnums.AsyncResultStatus.Succeeded) {
                elements.description.value = result.value.trim();
                clearInputError(elements.description, 'descriptionError');
            } else {
                console.warn('Failed to retrieve email body:', result.error);
            }
        });
    }

    // 5. Asynchronously fetch attachments
    fetchEmailAttachments(item);
}

/**
 * Asynchronously retrieves attachments from the active Outlook email,
 * converts them to JS File objects, and adds them to the state.
 */
function fetchEmailAttachments(item) {
    if (!item.attachments || item.attachments.length === 0) return;

    const fileAttachments = item.attachments.filter(
        att => att.attachmentType === Office.MailboxEnums.AttachmentType.File
    );

    if (fileAttachments.length === 0) return;

    showToast('Importing Attachments', `Importing ${fileAttachments.length} attachment(s) from email...`, 'success');

    let processedCount = 0;

    fileAttachments.forEach(att => {
        item.getAttachmentContentAsync(att.id, (result) => {
            processedCount++;
            
            if (result.status === Office.MailboxEnums.AsyncResultStatus.Succeeded) {
                try {
                    const base64Data = result.value.content;
                    const mimeType = att.contentType || getMimeTypeByExtension(att.name);
                    
                    const fileBlob = base64ToBlob(base64Data, mimeType);
                    const fileObj = new File([fileBlob], att.name, { type: mimeType });

                    addFiles([fileObj]);
                } catch (err) {
                    console.error(`Error processing attachment ${att.name}:`, err);
                    showFileError(`Failed to process attachment "${att.name}"`);
                }
            } else {
                console.error(`Failed to get attachment content for ${att.name}:`, result.error);
                showFileError(`Failed to download attachment "${att.name}" from Outlook.`);
            }

            if (processedCount === fileAttachments.length) {
                showToast('Import Complete', 'Email attachments imported successfully.', 'success');
            }
        });
    });
}

/**
 * Helper to convert Base64 string to a Blob
 */
function base64ToBlob(base64, contentType) {
    const byteCharacters = atob(base64);
    const byteArrays = [];
    
    for (let offset = 0; offset < byteCharacters.length; offset += 512) {
        const slice = byteCharacters.slice(offset, offset + 512);
        const byteNumbers = new Array(slice.length);
        for (let i = 0; i < slice.length; i++) {
            byteNumbers[i] = slice.charCodeAt(i);
        }
        const byteArray = new Uint8Array(byteNumbers);
        byteArrays.push(byteArray);
    }
    
    return new Blob(byteArrays, { type: contentType });
}

/**
 * Fallback MIME type mapping if not provided by Outlook
 */
function getMimeTypeByExtension(filename) {
    const ext = '.' + filename.split('.').pop().toLowerCase();
    const map = {
        '.pdf': 'application/pdf',
        '.png': 'image/png',
        '.jpg': 'image/jpeg',
        '.jpeg': 'image/jpeg',
        '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        '.zip': 'application/zip'
    };
    return map[ext] || 'application/octet-stream';
}

/* ----------------------------------------------------
   EVENT REGISTRATION
---------------------------------------------------- */
function setupEventListeners() {
    // Form Submission
    elements.form.addEventListener('submit', handleFormSubmit);

    // Drop Zone Click
    elements.dropZone.addEventListener('click', () => elements.fileInput.click());

    // File input change
    elements.fileInput.addEventListener('change', handleFileSelection);

    // Drag and Drop handlers
    ['dragenter', 'dragover'].forEach(eventName => {
        elements.dropZone.addEventListener(eventName, (e) => {
            e.preventDefault();
            elements.dropZone.classList.add('dragover');
        }, false);
    });

    ['dragleave', 'drop'].forEach(eventName => {
        elements.dropZone.addEventListener(eventName, (e) => {
            e.preventDefault();
            elements.dropZone.classList.remove('dragover');
        }, false);
    });

    elements.dropZone.addEventListener('drop', handleFileDrop, false);

    // Close Notification Toast
    elements.toastClose.addEventListener('click', hideToast);

    // Live validation listener for email field
    elements.reporterEmail.addEventListener('input', () => {
        validateEmailField(elements.reporterEmail);
    });
}

function setDefaultDateTime() {
    // Set occurrenceTime default to current local timezone ISO format
    const now = new Date();
    now.setMinutes(now.getMinutes() - now.getTimezoneOffset());
    elements.occurrenceTime.value = now.toISOString().slice(0, 16);
}

/* ----------------------------------------------------
   FILE UPLOAD LOGIC
---------------------------------------------------- */
function handleFileSelection(e) {
    addFiles(e.target.files);
    // Reset file input value to allow selecting same file again
    elements.fileInput.value = '';
}

function handleFileDrop(e) {
    const dt = e.dataTransfer;
    addFiles(dt.files);
}

function addFiles(filesList) {
    const errorSpan = document.getElementById('attachmentsError');
    errorSpan.textContent = '';
    errorSpan.classList.remove('active');

    if (state.selectedFiles.length + filesList.length > FILE_LIMITS.maxCount) {
        showFileError(`You can only upload a maximum of ${FILE_LIMITS.maxCount} files.`);
        return;
    }

    for (let file of filesList) {
        // Validate file extension
        const extension = '.' + file.name.split('.').pop().toLowerCase();
        if (!FILE_LIMITS.allowedExtensions.includes(extension)) {
            showFileError(`File type "${extension}" is not supported. Allowed: ${FILE_LIMITS.allowedExtensions.join(', ')}`);
            continue;
        }

        // Validate file size
        if (file.size > FILE_LIMITS.maxSizeBytes) {
            showFileError(`File "${file.name}" exceeds the 10MB size limit.`);
            continue;
        }

        // Prevent duplicate file adds
        const isDuplicate = state.selectedFiles.some(f => f.name === file.name && f.size === file.size);
        if (isDuplicate) {
            continue;
        }

        state.selectedFiles.push(file);
    }

    renderFilePreviews();
}

function removeFile(index) {
    state.selectedFiles.splice(index, 1);
    renderFilePreviews();
}

function renderFilePreviews() {
    elements.filePreview.innerHTML = '';
    
    state.selectedFiles.forEach((file, index) => {
        const previewItem = document.createElement('div');
        previewItem.className = 'preview-item';
        
        // Match icon based on extension type
        const extension = '.' + file.name.split('.').pop().toLowerCase();
        let iconClass = 'fa-file';
        if (['.png', '.jpg', '.jpeg'].includes(extension)) iconClass = 'fa-file-image';
        else if (extension === '.pdf') iconClass = 'fa-file-pdf';
        else if (['.docx', '.xlsx'].includes(extension)) iconClass = 'fa-file-word';
        else if (extension === '.zip') iconClass = 'fa-file-zipper';

        previewItem.innerHTML = `
            <div class="file-info">
                <i class="fa-solid ${iconClass} file-icon"></i>
                <span class="file-name" title="${file.name}">${file.name}</span>
                <span class="file-size">(${formatBytes(file.size)})</span>
            </div>
            <button type="button" class="remove-file-btn" onclick="removeFile(${index})" aria-label="Remove file">
                <i class="fa-solid fa-trash-can"></i>
            </button>
        `;
        
        elements.filePreview.appendChild(previewItem);
    });
}

function showFileError(message) {
    const errorSpan = document.getElementById('attachmentsError');
    errorSpan.textContent = message;
    errorSpan.classList.add('active');
}

function formatBytes(bytes, decimals = 2) {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const dm = decimals < 0 ? 0 : decimals;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(dm)) + ' ' + sizes[i];
}

/* ----------------------------------------------------
   CLIENT SIDE FORM VALIDATION
---------------------------------------------------- */
function handleFormSubmit(e) {
    e.preventDefault();
    
    if (validateForm()) {
        submitIssueData();
    }
}

function validateForm() {
    let isValid = true;

    // Validate Product Title
    if (elements.productTitle.value.trim().length < 5) {
        showInputError(elements.productTitle, 'titleError', 'Product Title must be at least 5 characters.');
        isValid = false;
    } else {
        clearInputError(elements.productTitle, 'titleError');
    }

    // Validate Customer Name
    if (elements.customerName.value.trim() === '') {
        showInputError(elements.customerName, 'customerError', 'Customer Name is required.');
        isValid = false;
    } else {
        clearInputError(elements.customerName, 'customerError');
    }

    // Validate Impact Level
    if (elements.impactLevel.value === '') {
        showInputError(elements.impactLevel, 'impactError', 'Please select an impact level.');
        isValid = false;
    } else {
        clearInputError(elements.impactLevel, 'impactError');
    }

    // Validate Reporter Name
    if (elements.reporterName.value.trim() === '') {
        showInputError(elements.reporterName, 'reporterNameError', 'Reporter Name is required.');
        isValid = false;
    } else {
        clearInputError(elements.reporterName, 'reporterNameError');
    }

    // Validate Reporter Email
    if (!validateEmailField(elements.reporterEmail)) {
        isValid = false;
    }

    // Validate Occurrence Time
    if (elements.occurrenceTime.value === '') {
        showInputError(elements.occurrenceTime, 'timeError', 'Incident Date and Time are required.');
        isValid = false;
    } else {
        clearInputError(elements.occurrenceTime, 'timeError');
    }

    // Validate Description
    if (elements.description.value.trim().length < 15) {
        showInputError(elements.description, 'descriptionError', 'Description must be at least 15 characters.');
        isValid = false;
    } else {
        clearInputError(elements.description, 'descriptionError');
    }

    return isValid;
}

function validateEmailField(inputElement) {
    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    if (inputElement.value.trim() === '') {
        showInputError(inputElement, 'reporterEmailError', 'Reporter Email is required.');
        return false;
    } else if (!emailRegex.test(inputElement.value.trim())) {
        showInputError(inputElement, 'reporterEmailError', 'Please enter a valid email address.');
        return false;
    } else {
        clearInputError(inputElement, 'reporterEmailError');
        return true;
    }
}

function showInputError(element, errorId, message) {
    element.classList.add('invalid');
    element.classList.remove('valid');
    const errorSpan = document.getElementById(errorId);
    errorSpan.textContent = message;
    errorSpan.classList.add('active');
}

function clearInputError(element, errorId) {
    element.classList.remove('invalid');
    element.classList.add('valid');
    const errorSpan = document.getElementById(errorId);
    errorSpan.textContent = '';
    errorSpan.classList.remove('active');
}

/* ----------------------------------------------------
   API INTERACTION
---------------------------------------------------- */
async function submitIssueData() {
    setLoadingState(true);
    
    // Create FormData mapping to the backend multipart receiver
    const formData = new FormData();
    formData.append('title', elements.productTitle.value.trim());
    formData.append('customerName', elements.customerName.value.trim());
    formData.append('impact', elements.impactLevel.value);
    formData.append('reporterName', elements.reporterName.value.trim());
    formData.append('reporterEmail', elements.reporterEmail.value.trim());
    formData.append('timeDate', new Date(elements.occurrenceTime.value).toISOString());
    formData.append('description', elements.description.value.trim());

    // Append attachments
    state.selectedFiles.forEach((file) => {
        formData.append('attachments', file, file.name);
    });

    try {
        const headers = {};
        // Add function key authorization header if configured
        if (CONFIG.FUNCTION_KEY) {
            headers['x-functions-key'] = CONFIG.FUNCTION_KEY;
        }

        const response = await fetch(CONFIG.API_ENDPOINT, {
            method: 'POST',
            headers: headers,
            body: formData
        });

        const data = await response.json();

        if (response.ok && data.success) {
            showToast('Success', 'Your issue report has been registered in SharePoint.', 'success');
            elements.form.reset();
            state.selectedFiles = [];
            renderFilePreviews();
            // Clear validation indicators
            const inputs = elements.form.querySelectorAll('input, select, textarea');
            inputs.forEach(input => input.classList.remove('valid', 'invalid'));
        } else {
            // Handle validation errors or safe exceptions returned by backend
            const errorMsg = data.errors ? `${data.message} ${data.errors.join(' ')}` : data.message;
            showToast('Submission Failed', errorMsg || 'Unable to submit report.', 'error');
        }
    } catch (error) {
        console.error('API submission network error:', error);
        showToast('Network Connection Error', 'Failed to connect to the backend gateway. Please check your connection.', 'error');
    } finally {
        setLoadingState(false);
    }
}

function setLoadingState(isLoading) {
    if (isLoading) {
        elements.loader.classList.add('active');
        elements.submitBtn.disabled = true;
    } else {
        elements.loader.classList.remove('active');
        elements.submitBtn.disabled = false;
    }
}

/* ----------------------------------------------------
   NOTIFICATION TOAST CONTROL
---------------------------------------------------- */
function showToast(title, message, type = 'success') {
    elements.toast.className = 'notification-toast'; // Reset class
    elements.toast.classList.add(`toast-${type}`);
    
    // Set appropriate icon
    const iconElement = elements.toast.querySelector('.toast-icon');
    if (type === 'success') {
        iconElement.className = 'fa-solid fa-circle-check toast-icon';
    } else {
        iconElement.className = 'fa-solid fa-circle-xmark toast-icon';
    }

    elements.toast.querySelector('.toast-title').textContent = title;
    elements.toast.querySelector('.toast-message').textContent = message;

    elements.toast.classList.add('active');

    // Auto-hide success toasts after 6 seconds
    if (type === 'success') {
        setTimeout(hideToast, 6000);
    }
}

function hideToast() {
    elements.toast.classList.remove('active');
}

// Bind removeFile globally for simplicity in template rendering
window.removeFile = removeFile;
