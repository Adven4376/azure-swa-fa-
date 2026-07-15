# Outlook Add-in Integration for Product Issue Portal

This plan details the steps required to transform the static web app frontend into an Outlook Add-in. The add-in will open as a side panel (taskpane) in Outlook when reading an email, automatically retrieve relevant email information (sender, subject, body, and attachments), and pre-fill the issue submission form.

## User Review Required

> [!IMPORTANT]
> **HTTPS Requirement**: Outlook Add-ins require all source URLs to be served over HTTPS. For local development and testing, you will need to host your frontend using HTTPS (e.g., using a self-signed certificate, `dev-certs`, or a tool like `ngrok` / `localtunnel` / `office-addin-dev-certs`).
>
> **Manifest Placeholder**: The generated `manifest.xml` will contain placeholder URLs (e.g., `https://<YOUR_STATIC_WEB_APP_URL>`). You must update these URLs with your deployed Azure Static Web App URL (or your local secure development URL) before side-loading the add-in in Outlook.

## Open Questions

> [!NOTE]
> 1. **Auto-Populating Customer Name**: Since Outlook emails do not have a standard "Customer Name" field, should we try to extract a domain from the sender's email address (e.g., `sender@company.com` -> `Company`) or simply leave it blank for manual input?
> 2. **Attachment Size Limit Check**: If the email contains attachments exceeding our 10MB limit or 5-file limit, should we silently skip those attachments or alert the user in the form? (We recommend alert notifications).

---

## Proposed Changes

### Frontend Component

#### [MODIFY] [index.html](file:///e:/aditya/azure%202.0/frontend/index.html)
- Include the Office.js SDK in the `<head>` section:
  ```html
  <script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js" type="text/javascript"></script>
  ```

#### [MODIFY] [app.js](file:///e:/aditya/azure%202.0/frontend/js/app.js)
- Wrap application initialization with `Office.onReady()`.
- Add an initialization function `initializeOutlookContext()` to detect if the app is running within Outlook:
  - If running in Outlook, pull email data:
    - **Product Title**: Pre-fill with email Subject.
    - **Reporter Name**: Pre-fill with sender's Display Name.
    - **Reporter Email**: Pre-fill with sender's Email Address.
    - **Description**: Asynchronously fetch email body text (`Office.context.mailbox.item.body.getAsync`) and set it in the textarea.
    - **Incident Time**: Pre-fill with email creation timestamp (`dateTimeCreated`).
    - **Attachments**: Asynchronously fetch attachment contents (`getAttachmentContentAsync`) for any file attachments, convert them from Base64 into standard JS `File` objects, and add them to our existing `selectedFiles` list so they appear in the UI preview and upload to SharePoint.
  - If not running in Outlook (standalone browser), fall back gracefully to empty form inputs.

#### [NEW] [manifest.xml](file:///e:/aditya/azure%202.0/frontend/manifest.xml)
- Create a standard Office Add-in XML manifest configuration.
- Set `xsi:type="MailApp"`.
- Set permissions to `ReadWriteMailbox` or `ReadItem` to allow extracting email details and attachments.
- Configure activation rules (`ItemIs` with `ItemType="Message"`) to show the add-in when viewing emails.
- Reference the taskpane URL to point to the Static Web App host location.

---

## Verification Plan

### Automated / Manual Verification
1. **Local Sandbox Verification**:
   - Serve the frontend over HTTPS (e.g., using `npx local-ssl-proxy --source 5501 --target 5500` or VS Code Live Server HTTPS option).
   - Side-load the `manifest.xml` file in Outlook (Web or Desktop app) by choosing "Add from file".
   - Open a message in Outlook, launch the add-in taskpane, and verify that the form automatically populates with the subject, body, sender details, and attachment list.
   - Click submit and verify the workflow completes successfully.
