# Outlook Add-in Conversion Walkthrough

We have successfully integrated Office Add-in support into the **Product Issue Reporting Portal**. The application is now dual-compatible: it can run as a standard standalone website in any browser, or it can run inside Outlook as a taskpane side panel that automatically retrieves email properties and attachments.

---

## Changes Implemented

### 1. Embedded Office.js Script
We modified the HTML header in [index.html](file:///e:/aditya/azure%202.0/frontend/index.html) to dynamically load the Microsoft Office Javascript SDK from the official CDN:
```html
<!-- Office.js library for Outlook Integration -->
<script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js" type="text/javascript"></script>
```

### 2. Initialized Office Context & Extracted Email Metadata
In [app.js](file:///e:/aditya/azure%202.0/frontend/js/app.js), we wrapped the DOM content loaded handler with `Office.onReady()`. If the host is detected as Outlook, we execute `initializeOutlookContext()` to pull:
*   **Subject** (mapped to *Product Title*)
*   **Sender Details** (mapped to *Reporter Name* & *Reporter Email*)
*   **Inferred Organization** (derived from sender's email domain e.g. `@acme.com` -> `Acme` mapped to *Customer Name*)
*   **Email Body** (mapped to *Description*)
*   **Creation Time** (mapped to *Incident Date / Time*)

### 3. Integrated Automatic Attachment Import
In [app.js](file:///e:/aditya/azure%202.0/frontend/js/app.js), we added support for fetching email attachments. Using `item.getAttachmentContentAsync()`, we fetch the raw Base64 contents of each attachment, parse it into a Javascript binary Blob, wrap it in a standard `File` object, and automatically inject it into the drag-and-drop file preview state.

### 4. Manifest File Creation
We created a new file [manifest.xml](file:///e:/aditya/azure%202.0/frontend/manifest.xml) containing all registration and configuration guidelines needed to import this web app into Microsoft Outlook.

---

## Instructions for Testing & Deployment

### Step 1: Update Manifest Placeholders
Open the newly created [manifest.xml](file:///e:/aditya/azure%202.0/frontend/manifest.xml) and replace `<YOUR_STATIC_WEB_APP_URL>` (found in lines 20, 21, and 38) with your secure hosting URL:
*   **For Local Testing**: Host the frontend directory over HTTPS (e.g. `https://localhost:3000`) and set that as your domain.
*   **For Production**: Use the URL of your deployed Azure Static Web App (e.g. `https://salmon-sea-039.azurestaticapps.net`).

### Step 2: Sideload in Outlook
1. Log in to your Outlook account in a browser (e.g. Outlook Web).
2. Open any email message.
3. Click the **More actions** button (`...`) on the message header and choose **Get Add-ins** (or **Apps** > **Add apps**).
4. Select **My add-ins** in the left navigation panel.
5. Under **Custom add-ins**, click **Add a custom add-in** and choose **Add from file...**
6. Upload your updated [manifest.xml](file:///e:/aditya/azure%202.0/frontend/manifest.xml).
7. Select **Install** on the warning dialog.
8. The add-in is now registered! You will see the **Product Issue Portal** button on your message action bar. Click it to open the auto-populated reporting form!
