# Code Reading Guide: Product Issue Portal & Outlook Add-in

This guide specifies the recommended order to read the project files to understand the end-to-end data flow, architecture, and Outlook Add-in integration.

---

## 1. The Client (Frontend Add-in)
Start with the frontend files to see how the user interface interacts with Outlook and packages data.

1.  **[frontend/index.html](file:///e:/aditya/azure%202.0/frontend/index.html)**
    *   *Role*: The form layout container. Note how the Office.js SDK script tag is embedded inside `<head>`.
2.  **[frontend/js/app.js](file:///e:/aditya/azure%202.0/frontend/js/app.js)**
    *   *Role*: App controller. Handles `Office.onReady` initialization, extracts email fields (Subject, Sender, Body, Attachments), formats attachments from base64, and submits a multi-part `FormData` POST request to the API.
3.  **[frontend/staticwebapp.config.json](file:///e:/aditya/azure%202.0/frontend/staticwebapp.config.json)**
    *   *Role*: Configuration for Azure Static Web Apps routing, fallback rules, and HTTP headers.
4.  **[frontend/manifest.xml](file:///e:/aditya/azure%202.0/frontend/manifest.xml)**
    *   *Role*: The Outlook Add-in registration file. Defines permissions, activation rules, and redirects Outlook to load your SWA taskpane page.

---

## 2. The API Ingestion & Pipeline
Move to the backend entry point to understand how requests are configured and intercepted.

5.  **[backend/Program.cs](file:///e:/aditya/azure%202.0/backend/Program.cs)**
    *   *Role*: Backend entry point. Registers configuration mappings, configures DI (Dependency Injection) services, and hooks up the worker middleware.
6.  **[backend/WorkerMiddleware/GlobalExceptionHandlingMiddleware.cs](file:///e:/aditya/azure%202.0/backend/WorkerMiddleware/GlobalExceptionHandlingMiddleware.cs)**
    *   *Role*: Global error interception. Catches unhandled code crashes and returns a safe JSON payload with a Correlation ID to the client.

---

## 3. The API Endpoint & DTOs
See where the multipart form data is received and how it is structured.

7.  **[backend/Functions/SubmitIssueFunction.cs](file:///e:/aditya/azure%202.0/backend/Functions/SubmitIssueFunction.cs)**
    *   *Role*: The main C# HttpTrigger endpoint. Parses multipart data streams, invokes verification services, and triggers SharePoint storage.
8.  **[backend/DTOs/IssueSubmissionDto.cs](file:///e:/aditya/azure%202.0/backend/DTOs/IssueSubmissionDto.cs)**
    *   *Role*: Data Transfer Object representing the issue submission payload and parsed attachments.
9.  **[backend/DTOs/SubmissionResponseDto.cs](file:///e:/aditya/azure%202.0/backend/DTOs/SubmissionResponseDto.cs)**
    *   *Role*: Data Transfer Object representing the API response model returned to the frontend.

---

## 4. Business Logic & Storage Services
See how validation, credential resolution, and SharePoint operations are executed.

10. **[backend/Services/ValidationService.cs](file:///e:/aditya/azure%202.0/backend/Services/ValidationService.cs)**
    *   *Role*: Server-side validation rules (checks sizes, file types, and validates MIME headers to block spoofing).
11. **[backend/Services/KeyVaultService.cs](file:///e:/aditya/azure%202.0/backend/Services/KeyVaultService.cs)**
    *   *Role*: Managed Identity secret retriever. Queries Azure Key Vault in production and falls back to local configurations during development.
12. **[backend/Services/SharePointService.cs](file:///e:/aditya/azure%202.0/backend/Services/SharePointService.cs)**
    *   *Role*: Microsoft Graph & SharePoint connection. Writes the issue data to the list, uploads attachments via REST API, and executes a rollback transaction if any file upload fails.
