# End-to-End Application Request Lifecycle Flow

This document details the precise sequence of events that occurs when a user submits an issue through the Product Issue Reporting Portal.

---

## 1. Visual Overview of Request Lifecycle

```mermaid
sequenceDiagram
    autonumber
    actor User as Client (index.html)
    participant JS as Frontend Controller (app.js)
    participant MW as Middleware (GlobalExceptionHandlingMiddleware.cs)
    participant API as HTTP Function (SubmitIssueFunction.cs)
    participant VAL as Validation (ValidationService.cs)
    participant KV_SERV as Key Vault Service (KeyVaultService.cs)
    participant SP_SERV as SharePoint Service (SharePointService.cs)
    participant KV as Azure Key Vault
    participant Entra as Microsoft Entra ID
    participant SP as SharePoint Online List

    User->>JS: Request Portal / Fill form
    JS-->>User: Render layout & apply styles (styles.css)
    User->>JS: Submit Form & attachments
    Note over JS: Run client-side checks (size, extension, required)
    JS->>MW: HTTP POST (multipart/form-data)
    
    rect rgb(30, 41, 59)
        note right of MW: Worker Middleware Execution
        MW->>API: Invoke next delegate
        API->>API: Parse Multipart to IssueSubmissionDto
        API->>VAL: Validate(dto)
        VAL-->>API: Return ValidationResult (IsValid)
    end

    API->>SP_SERV: CreateIssueItemAsync(dto)
    SP_SERV->>KV_SERV: GetSecretAsync("SharePointClientSecret")
    
    alt Local Dev Environment
        KV_SERV-->>SP_SERV: Return local fallback secret (local.settings.json)
    else Azure Cloud Environment
        KV_SERV->>KV: GetSecretAsync() using Managed Identity (DefaultAzureCredential)
        KV-->>KV_SERV: Return Secret
        KV_SERV-->>SP_SERV: Return Secret
    end

    SP_SERV->>Entra: OAuth Client Credentials exchange (Graph Scope)
    Entra-->>SP_SERV: Return Microsoft Graph Access Token
    
    SP_SERV->>SP: POST /items (Create List Item via Graph client)
    SP-->>SP_SERV: Return generated Item ID (e.g. #100)

    loop For each attachment file
        SP_SERV->>Entra: OAuth Client Credentials exchange (SharePoint Scope)
        Entra-->>SP_SERV: Return SharePoint REST Access Token
        SP_SERV->>SP: POST /AttachmentFiles/add (Upload file via REST HttpClient)
        alt Attachment Upload Fails
            SP_SERV->>SP: DELETE /items/100 (Compensating Delete)
            SP-->>SP_SERV: Confirm Deletion
            SP_SERV-->>API: Throw Exception
            API-->>MW: Bubble Exception Up
            MW-->>JS: HTTP 500 Safe response (with Correlation ID)
            JS-->>User: Display Toast Error
        end
    end

    SP_SERV-->>API: Return success (All Uploads Complete)
    API-->>MW: Return HttpResponseData (200 OK)
    MW-->>JS: Return HTTP 200 OK JSON (Success)
    JS-->>User: Display Success Toast & Reset Form
```

---

## 2. Detailed Phase Breakdown

### Phase 1: Client Application Bootstrapping
1. The user navigates to the portal URL hosted on **Azure Static Web Apps (SWA)**.
2. The browser downloads [index.html](file:///e:/aditya/azure%202.0/frontend/index.html) and applies the glassmorphic styles in [styles.css](file:///e:/aditya/azure%202.0/frontend/css/styles.css).
3. The JavaScript controller [app.js](file:///e:/aditya/azure%202.0/frontend/js/app.js) initializes, registers form submit listeners, and configures file drag-and-drop zone interactions.

### Phase 2: Client-Side Input Validation & Dispatch
4. The user completes the fields, drags and drops attachments, and clicks **Submit Report**.
5. `app.js` runs client-side checks:
   - Verifies required values (Title, Description, Impact, Customer Name, Reporter Name, Occurrence Time).
   - Validates email formatting against a regular expression.
   - Restricts file attachments to a maximum of **5 files**.
   - Validates file extensions against a whitelist (`.pdf`, `.png`, `.jpg`, `.jpeg`, `.docx`, `.xlsx`, `.zip`).
   - Verifies that no single file exceeds the **10MB size limit**.
6. If checks succeed, the script instantiates a `FormData` object and appends form fields and file blobs.
7. The browser submits an asynchronous `fetch()` `POST` request to the dynamically resolved endpoint (e.g., `/api/issue/submit` in production).

### Phase 3: Gateway Ingestion & Middleware Execution
8. **Azure Static Web App Router** proxies the request to the backend **Azure Function App** (.NET 8 Isolated Worker).
9. The [GlobalExceptionHandlingMiddleware](file:///e:/aditya/azure%202.0/backend/WorkerMiddleware/GlobalExceptionHandlingMiddleware.cs) catches the thread to capture any downstream errors.
10. The [SubmitIssueFunction](file:///e:/aditya/azure%202.0/backend/Functions/SubmitIssueFunction.cs) trigger intercepts the request and verifies the `Content-Type` is `multipart/form-data`.
11. The parser library (`HttpMultipartParser`) streams the request body to extract string values and convert file attachments into memory byte arrays, mapping them into the `IssueSubmissionDto`.

### Phase 4: Server-Side Security Policies Validation
12. The function invokes the [ValidationService](file:///e:/aditya/azure%202.0/backend/Services/ValidationService.cs) to re-verify inputs (to protect against API bypasses):
    - Confirms all text lengths, email formats, and required entries.
    - Re-evaluates file size limits (10MB) and whitelisted extensions.
    - Matches file extensions against expected **MIME types** to ensure file integrity (e.g., checking that a `.pdf` file is indeed an `application/pdf`).
13. If validation fails, it halts and returns an HTTP 400 Bad Request listing the validation errors.

### Phase 5: Managed Identity & Secret Exchange
14. The [KeyVaultService](file:///e:/aditya/azure%202.0/backend/Services/KeyVaultService.cs) resolves the secret client.
    - In production, it utilizes **Managed Identity** (`DefaultAzureCredential`) to query Azure Key Vault and fetch the client secret securely.
    - In development, it falls back to the configured fallback secret in `local.settings.json`.
15. The custom `KeyVaultGraphTokenCredential` wraps this secret to initialize the Graph API token flow.

### Phase 6: SharePoint Persistence & Rollback Strategy
16. The function calls [SharePointService](file:///e:/aditya/azure%202.0/backend/Services/SharePointService.cs) to persist the issue:
    - Requests a token for the Graph resource (`https://graph.microsoft.com/.default`) using the acquired client secret.
    - Creates a new list item containing the issue fields.
    - Receives the newly generated SharePoint item ID.
17. If attachments exist:
    - Requests a distinct OAuth token scoped to the **SharePoint REST API** (`https://{tenant-name}.sharepoint.com/.default`).
    - Sequentially posts file streams to the REST endpoint:
      `POST {SharePointUrl}/_api/web/lists(guid'{ListId}')/items({itemId})/AttachmentFiles/add(FileName='{fileName}')`
18. **Compensating Transaction (Rollback)**: If any attachment fails to upload (due to network drops, SharePoint timeouts, etc.), the catch block triggers:
    - Invokes `DeleteIssueItemAsync(itemId)` to send a `DELETE` request for the list item.
    - This deletes the incomplete item and any partially uploaded files, ensuring zero orphaned records remain.
    - Re-throws the exception to trigger the global exception middleware.

### Phase 7: Response Mapping & UI Completion
19. On success, the API returns a `200 OK` JSON response indicating completion.
20. On error, the middleware catches the failure, writes structured logs (with a stack trace) to Application Insights, and returns a safe `500 Internal Server Error` containing a unique **Correlation ID** for troubleshooting.
21. The client browser hides the loader, displays a toast notification (Success or Error), and resets the form on success.
