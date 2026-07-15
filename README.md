# 🚀 Enterprise Product Issue Reporting Portal & Outlook Add-in

Welcome! This guide is written in a detailed, step-by-step, "spoon-feeding" style. Even if you have never used Azure or Microsoft 365 administration before, this guide will help you run this project locally and deploy it successfully to the cloud.

---

## 📖 Table of Contents
1. [What is this Project? (Plain English)](#-what-is-this-project-plain-english)
2. [How the System Flows](#-how-the-system-flows)
3. [Software Prerequisites](#-software-prerequisites)
4. [Step 1: Code Replacements (What to Change inside the Code)](#-step-1-code-replacements-what-to-change-inside-the-code)
5. [Step 2: Run the Project Locally (Development)](#-step-2-run-the-project-locally-development)
6. [Step 3: Setup SharePoint (Your Database)](#-step-3-setup-sharepoint-your-database)
7. [Step 4: Setup Azure App Registration (The Security Gatekeeper)](#-step-4-setup-azure-app-registration-the-security-gatekeeper)
8. [Step 5: Setup Azure Key Vault (The Safe Box)](#-step-5-setup-azure-key-vault-the-safe-box)
9. [Step 6: Setup and Deploy the Azure Function App (Backend)](#-step-6-setup-and-deploy-the-azure-function-app-backend)
10. [Step 7: Setup and Deploy Azure Static Web App (Frontend)](#-step-7-setup-and-deploy-azure-static-web-app-frontend)
11. [Step 8: Sideload & Install in Outlook](#-step-8-sideload--install-in-outlook)

---

## 💡 What is this Project? (Plain English)
Imagine an employee receives an email in Outlook about a software crash or product bug. Instead of copy-pasting details into a spreadsheet or email thread:
1. They click a custom **Product Issue Portal** button inside Outlook.
2. A sidebar slides open inside Outlook (the **Add-in**).
3. The sidebar **automatically grabs** the email's Subject, Sender Name, Email, Creation Time, and Description text, pre-filling the form. It also pulls any files attached to the email!
4. The user verifies details, clicks **Submit**, and the app securely saves the report and all files into a **SharePoint List** for tracking.

---

## 🔗 How the System Flows
*   **The Frontend ([index.html](file:///e:/aditya/azure%202.0/frontend/index.html) & [app.js](file:///e:/aditya/azure%202.0/frontend/js/app.js))**: Runs inside Outlook using a library called `office.js`. When submitted, it wraps details into a bundle and sends it to the backend API.
*   **The Backend API (.NET 8 C# Function)**: Receives the data. To prevent hackers from making fake requests, it validates all inputs and files. It then logs in to SharePoint using an Azure AD credential and uploads everything.
*   **The Key Vault**: Securely holds the login secrets so they are never written directly in the code.

---

## 🛠 Software Prerequisites
To run this project on your computer, download and install the following:
1.  **[.NET 8.0 SDK](https://dotnet.microsoft.com/en-us/download/dotnet/8.0)** (Needed to run/build C# backend).
2.  **[Azure Functions Core Tools v4](https://learn.microsoft.com/en-us/azure/azure-functions/functions-run-local)** (Needed to run the API locally in your terminal).
3.  **[Node.js](https://nodejs.org/)** (Used to easily run local server helper tools).
4.  **[Visual Studio Code](https://code.visualstudio.com/)** or Visual Studio 2022.

---

## ✏️ Step 1: Code Replacements (What to Change inside the Code)

Before deploying or running, you need to replace some configurations.

### 1. Inside the Frontend Directory
Open **[frontend/manifest.xml](file:///e:/aditya/azure%202.0/frontend/manifest.xml)**:
Find the string `<YOUR_STATIC_WEB_APP_URL>` (located at lines 18, 19, and 36) and replace it with your hosted frontend URL (e.g., `https://my-portal.azurestaticapps.net` or `https://localhost:3000` for local HTTPS testing).

### 2. Inside the Backend Directory
Open **[backend/local.settings.json](file:///e:/aditya/azure%202.0/backend/local.settings.json)**:
This file holds configurations for local development. Replace the placeholders with your actual details (these will be created in Steps 3 & 4):
*   `KeyVaultName`: Name of your Key Vault (e.g., `kv-prod-issues`).
*   `SharePoint__TenantId`: Your Microsoft 365 Tenant ID.
*   `SharePoint__ClientId`: The ID of your registered app in Azure Active Directory.
*   `SharePoint__ClientSecret`: The client secret key generated for local development.
*   `SharePoint__SiteId`: The GUID identifying your SharePoint Site.
*   `SharePoint__ListId`: The GUID identifying your SharePoint List.
*   `SharePoint__SharePointUrl`: E.g., `https://yourcompany.sharepoint.com`

---

## 💻 Step 2: Run the Project Locally (Development)

To test the add-in locally, we must run the Backend API and host the Frontend securely (using HTTPS, which Outlook requires).

### 1. Start the Backend API
1. Open terminal in the directory [backend](file:///e:/aditya/azure%202.0/backend).
2. Restore package dependencies and build:
   ```powershell
   dotnet build
   ```
3. Start the local Azure Functions emulator:
   ```powershell
   func start
   ```
4. Keep this terminal window open. Your API will be listening on `http://localhost:7071`.

### 2. Run the Frontend securely (HTTPS)
Outlook requires all web components to be served over `HTTPS` to sideload.
1. Generate local testing certificates. Open a new terminal in the directory [frontend](file:///e:/aditya/azure%202.0/frontend) and run:
   ```powershell
   npx office-addin-dev-certs install
   ```
   *(This installs a trusted local development certificate on your machine).*
2. Serve the static files on a secure local port (e.g. `3000`):
   ```powershell
   npx http-server -p 3000 --ssl --cert ~/.office-addin-dev-certs/localhost.crt --key ~/.office-addin-dev-certs/localhost.key
   ```
3. Your frontend is now securely available at `https://localhost:3000`. You can test this URL in your web browser.

---

## 📋 Step 3: Setup SharePoint (Your Database)

SharePoint will act as the database where issues and files are recorded.

1. Go to your company's SharePoint page (e.g., `https://yourtenant.sharepoint.com`).
2. Go to the site where you want to store issues and create a new **Blank List** named `Product Issues`.
3. Add the following columns to the list (using the **+ Add column** button):
   *   `Description` (type: **Multiple lines of text**)
   *   `Impact` (type: **Single line of text** or **Choice**)
   *   `CustomerName` (type: **Single line of text**)
   *   `ReporterName` (type: **Single line of text**)
   *   `ReporterEmail` (type: **Single line of text**)
   *   `TimeDate` (type: **Date and time**)
   *   *Note: Standard SharePoint columns already include `Title` and `Attachments` by default. Do not recreate them.*

4. **Get SharePoint site ID and List ID**:
   To query these values, navigate to your list in the browser and look at the URL, or access `https://graph.microsoft.com/v1.0/sites/yourtenant.sharepoint.com:/sites/YourSiteName` to obtain the Site GUID and List GUID. Write these down.

---

## 🔑 Step 4: Setup Azure App Registration (The Security Gatekeeper)

We need to register an Application in Microsoft Entra ID (Azure AD) so our C# backend is authorized to read/write into SharePoint.

1. Go to the **[Azure Portal](https://portal.azure.com)**.
2. Search for **Microsoft Entra ID** (formerly Azure Active Directory).
3. On the left side navigation, click **App registrations** > **New registration**.
4. Set the following details:
   *   **Name**: `Product-Issue-Portal-API`
   *   **Supported account types**: Accounts in this organizational directory only (Single tenant).
   *   **Redirect URI**: Leave empty.
   *   Click **Register**.
5. Copy the **Application (client) ID** and **Directory (tenant) ID** from the page overview. Paste them into your `local.settings.json`.
6. Generate a password (Secret) for the app:
   *   Click **Certificates & secrets** > **Client secrets** > **New client secret**.
   *   Write a description (e.g., `Local Dev Secret`) and select **180 days**.
   *   Click **Add**.
   *   **IMPORTANT**: Copy the **Value** (not Secret ID) immediately. It will disappear forever once you refresh the page. Paste this value in your `local.settings.json` under `SharePoint__ClientSecret`.
7. Grant API Permissions:
   *   Click **API permissions** > **Add a permission** > **Microsoft Graph**.
   *   Choose **Application permissions** (not delegated).
   *   Search for and select **`Sites.ReadWrite.All`** (this allows the backend to write list items and attachments to SharePoint).
   *   Click **Add permissions**.
   *   Click the **Grant admin consent for [Your Tenant]** button. *(This must be done by a Global Administrator or Tenant Admin)*.

---

## 🔒 Step 5: Setup Azure Key Vault (The Safe Box)

Instead of hardcoding client secrets in our backend hosting configurations, we use Key Vault to keep them secure.

1. Go to the Azure Portal home page and search for **Key Vaults**.
2. Click **Create** and configure:
   *   **Resource Group**: Create a new one or select an existing one (e.g., `rg-product-issues`).
   *   **Key vault name**: Give it a unique name (e.g., `kv-prod-issues-portal`). Paste this name into your `local.settings.json` under `KeyVaultName`.
   *   **Pricing tier**: Standard.
   *   **Access configuration**: Recommend using **Azure role-based access control (Azure RBAC)**.
   *   Click **Review + create** > **Create**.
3. Once created, go to the Key Vault > **Secrets** (left menu) > **Generate/Import**.
   *   **Name**: `SharePointClientSecret` (MUST match the name expected by the C# backend code).
   *   **Secret value**: Paste the Client Secret Value you copied in Step 4.
   *   Click **Create**.

---

## ⚡ Step 6: Setup and Deploy the Azure Function App (Backend)

Now we create the compute resource in Azure to host our C# backend API.

1. In the Azure Portal, search for **Function App**.
2. Click **Create** > **Function App** and configure:
   *   **Hosting Option**: Consumption (Serverless).
   *   **Runtime stack**: **.NET**.
   *   **Version**: **8 (Isolated)**.
   *   **Region**: Select a region close to your office (e.g., East US).
   *   Click **Next** through tabs and click **Review + Create** > **Create**.
3. **Turn on Managed Identity**:
   *   Once the Function App is created, go to its page in the portal.
   *   On the left menu, scroll to **Settings** > **Identity**.
   *   Under **System assigned**, toggle Status to **On**. Click **Save** > **Yes**.
   *   Copy the **Object (principal) ID** shown.
4. **Grant access to Key Vault**:
   *   Go back to your **Key Vault** resource page.
   *   Select **Access control (IAM)** > **Add role assignment**.
   *   Select the role **Key Vault Secrets User** (allows reading secrets). Click **Next**.
   *   Assign access to: **Managed identity**.
   *   Click **+ Select members** and select your Function App from the list.
   *   Click **Review + assign**.
5. **Add Application Configurations**:
   *   Go back to your **Function App** page.
   *   On the left menu, select **Settings** > **Configuration** (or **Environment variables** depending on the portal interface).
   *   Add the following variables under App Settings:
       *   `KeyVaultName` = `YOUR_KEY_VAULT_NAME`
       *   `SharePoint__TenantId` = `YOUR_TENANT_ID_GUID`
       *   `SharePoint__ClientId` = `YOUR_APP_CLIENT_ID_GUID`
       *   `SharePoint__SiteId` = `YOUR_SITE_ID_GUID`
       *   `SharePoint__ListId` = `YOUR_LIST_ID_GUID`
       *   `SharePoint__SharePointUrl` = `https://yourtenant.sharepoint.com`
       *   *Note: Do NOT add `SharePoint__ClientSecret` here! The backend will fetch it directly from Key Vault securely using Managed Identity.*
   *   Click **Apply** / **Save**.
6. **Publish C# Code to Azure**:
   *   Open your backend project in Visual Studio or VS Code.
   *   If using VS Code, click the **Azure** icon on the sidebar, select **Workspace**, click the **Deploy...** button, and select **Deploy to Function App**. Follow the prompts to select your subscription and Function App.

---

## 🌐 Step 7: Setup and Deploy Azure Static Web App (Frontend)

Now, we host our static HTML/CSS/JS frontend files.

1. Search for **Static Web Apps** in the Azure Portal.
2. Click **Create** and configure:
   *   **Resource Group**: Select your resource group.
   *   **Name**: `product-issue-portal-frontend`
   *   **Plan type**: Free.
   *   **Deployment details**: Select **GitHub** (or **Other** if uploading manually. Selecting GitHub is highly recommended because it automatically creates a deployment pipeline).
   *   Authorize Azure to connect to your GitHub account and select the repository holding this workspace.
   *   **Build Presets**: Select **Custom**.
   *   **App location**: `/frontend`
   *   **Api location**: Leave empty (since we already deployed the backend separately, or select `/backend` if you want a single unified deployment).
   *   **Output location**: `/`
   *   Click **Review + create** > **Create**.
3. **Link SWA to the Backend API**:
   *   Once the Static Web App is deployed, go to its page in the portal.
   *   On the left menu, select **Settings** > **APIs**.
   *   Click **Link** and select your deployed C# Azure Function App. This binds `/api` route requests from your website straight to the backend functions, preventing CORS issues.
4. **Copy the Website URL**:
   *   Copy the URL generated for your Static Web App (e.g., `https://gray-sea-0abc12.azurestaticapps.net`).
   *   Replace the `<YOUR_STATIC_WEB_APP_URL>` placeholders in [manifest.xml](file:///e:/aditya/azure%202.0/frontend/manifest.xml) with this URL.

---

## 📬 Step 8: Sideload & Install in Outlook

1.  Log in to your corporate Microsoft 365 account at **[Outlook Web App](https://outlook.office.com)**.
2.  Open any email message.
3.  Click the **Apps** icon (or click the three dots `...` on the email message header) and select **Add apps** or **Get Add-ins**.
4.  In the store popup window, click **My add-ins** on the left menu.
5.  Scroll to the bottom under **Custom add-ins**, click **Add a custom add-in** > **Add from file...**
6.  Upload the updated [manifest.xml](file:///e:/aditya/azure%202.0/frontend/manifest.xml) from your local computer.
7.  Click **Install** / **Confirm** when prompted with the security warning.
8.  Close the store dialog. Now, open any email and click the custom **Product Issue Portal** action button. The taskpane sidebar will open and prefill the form automatically using the email's contents!
