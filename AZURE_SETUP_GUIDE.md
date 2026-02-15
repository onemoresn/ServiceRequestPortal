# Azure Configuration Setup Guide

## Overview
Your Service Request Portal now uses a secure backend API to manage configuration. This eliminates the security risk of storing sensitive IDs in browser localStorage and prevents the need for daily reconfiguration.

---

## Prerequisites

Before starting, ensure you have:
- **Azure Admin Access** to your organization's Azure Portal
- **SharePoint Admin Access** to create/manage lists
- **Node.js** installed (v14 or higher) - [Download here](https://nodejs.org/)
- **npm** (comes with Node.js)

---

## Step 1: Azure AD App Registration

### 1.1 Create or Update Your App Registration

1. Go to [Azure Portal](https://portal.azure.com)
2. Navigate to **Azure Active Directory** > **App registrations**
3. Either create a new app or select your existing **Service Request Portal** app
4. Note down the **Application (client) ID** and **Directory (tenant) ID** from the Overview page

### 1.2 Configure Authentication

1. In your app registration, go to **Authentication**
2. Click **Add a platform** > **Single-page application**
3. Add these Redirect URIs:
   - Development: `http://localhost:3000/html/index.html`
   - Production: `https://yourdomain.com/html/index.html`
4. Under **Implicit grant and hybrid flows**, enable:
   - ✅ **Access tokens** (for implicit flows)
   - ✅ **ID tokens** (for implicit flows)
5. Set **Allow public client flows** to **Yes**
6. Click **Save**

### 1.3 Configure API Permissions

1. Go to **API permissions**
2. Click **Add a permission**
3. Add these **Microsoft Graph** permissions (Delegated):
   - `Sites.ReadWrite.All` - Read and write items in all site collections
   - `User.Read.All` - Read all users' full profiles
   - `User.Read` - Sign in and read user profile
   - `Mail.Send` - Send mail as the signed-in user (for email notifications)
4. Add these **SharePoint** permissions (Delegated):
   - `AllSites.FullControl` - Have full control of all site collections
5. Click **Grant admin consent** for your organization

> **📧 New Feature:** Email notifications are now sent to users when they submit a service request. The `Mail.Send` permission enables this feature. See [EMAIL_NOTIFICATION_SETUP.md](EMAIL_NOTIFICATION_SETUP.md) for details.
   - ⚠️ This requires Global Administrator privileges

### 1.4 Supported Account Types

Choose based on your needs:
- **Single tenant**: Accounts in this organizational directory only (recommended for most organizations)
- **Multi-tenant**: Accounts in any organizational directory (if you need external access)

---

## Step 2: SharePoint Configuration

### 2.1 Get SharePoint Site ID

1. Go to your SharePoint site (e.g., `https://yourtenant.sharepoint.com/sites/YourSite`)
2. Open browser Developer Tools (F12)
3. Go to the **Console** tab
4. Run this command:
   ```javascript
   fetch('/_api/site/id').then(r => r.json()).then(d => console.log(d.value))
   ```
5. Copy the GUID that appears - this is your **Site ID**

### 2.2 Create Service Requests List

1. In your SharePoint site, create a new list called "Service Requests"
2. Add these columns:
   - **Title** (default - keep it)
   - **Category** (Single line of text)
   - **Task** (Single line of text)
   - **Description** (Multiple lines of text)
   - **Status** (Choice: New, In Progress, Completed, Cancelled)
   - **RequestedBy** (Single line of text)
   - **RequestedByEmail** (Single line of text)
3. Go to **List settings** > Look at the URL
4. The List ID is in the URL: `List=%7BGUID-HERE%7D`
   - Example: `%7B12345678-1234-1234-1234-123456789ABC%7D`
   - Remove `%7B` and `%7D` to get: `12345678-1234-1234-1234-123456789ABC`
5. Save this as your **Requests List ID**

### 2.3 Create Admin Users List

1. Create another list called "Admin Users"
2. Add these columns:
   - **Title** (Name of admin)
   - **Email** (Single line of text)
   - **Office** (Single line of text)
   - **Role** (Single line of text)
   - **Category** (Single line of text - which category they manage)
3. Get the **List ID** using the same method as above
4. Save this as your **Admin List ID**

---

## Step 3: Backend Server Setup

### 3.1 Install Node.js Dependencies

Open PowerShell in your project root directory and run:

```powershell
npm install
```

This will install:
- **express** - Web server framework
- **cors** - Cross-origin resource sharing
- **dotenv** - Environment variable management

### 3.2 Configure Environment Variables

1. Create a file named `.env` in your project root (copy from `.env.example`):
   ```powershell
   Copy-Item .env.example .env
   ```

2. Open `.env` and fill in your values:

```env
# Azure AD / MSAL Configuration
MSAL_CLIENT_ID=12345678-1234-1234-1234-123456789abc
MSAL_TENANT_ID=yourtenant.onmicrosoft.com

# SharePoint Configuration
SHAREPOINT_SITE_ID=12345678-1234-1234-1234-123456789abc
REQUESTS_LIST_ID=12345678-1234-1234-1234-123456789abc
ADMIN_LIST_ID=12345678-1234-1234-1234-123456789abc

# Server Configuration
PORT=3000
NODE_ENV=development

# CORS Configuration
ALLOWED_ORIGINS=http://localhost:3000,http://localhost:5500,http://127.0.0.1:5500
```

3. Replace all the placeholder GUIDs with your actual values from Steps 1 and 2

⚠️ **Important:** Once configured in `.env`, the application automatically loads this configuration from the backend API. Users do NOT need to enter these values in the application's Settings page - they will be displayed as read-only system information.

### 3.3 Start the Backend Server

```powershell
npm start
```

You should see:
```
✅ Configuration server running on http://localhost:3000
📁 Serving static files from: C:\Users\...\MASTER_ServiceRequestPortal
🔒 CORS allowed origins: http://localhost:3000, http://localhost:5500, ...

🌐 Access your application at: http://localhost:3000/html/index.html
```

### 3.4 Test Configuration Endpoint

Open a browser and go to:
```
http://localhost:3000/api/config
```

You should see a JSON response with your configuration (without sensitive values exposed):
```json
{
  "msalClientId": "your-client-id",
  "msalTenantId": "your-tenant-id",
  "sharepointSiteId": "your-site-id",
  "requestsListId": "your-list-id",
  "adminListId": "your-admin-list-id"
}
```

---

## Step 4: Update Azure Redirect URIs for Backend Server

Since you're now running the application through the backend server (port 3000 instead of Live Server port 5500), update your Azure App Registration:

1. Go back to **Azure Portal** > **App registrations** > Your App > **Authentication**
2. Update/Add redirect URIs:
   - `http://localhost:3000/html/index.html` ✅
3. Click **Save**

---

## Step 5: Access Your Application

1. Make sure your backend server is running: `npm start`
2. Open your browser and go to: `http://localhost:3000/html/index.html`
3. Test the application:
   - Click **Sign In** - You should be redirected to Microsoft login
   - After authentication, you should see your name
   - Submit a test service request
   - Check your SharePoint list to verify it was saved

---

## Security Benefits

✅ **No localStorage** - Sensitive IDs never stored in browser  
✅ **Backend API** - Configuration served securely from server  
✅ **Environment Variables** - Secrets managed via `.env` file  
✅ **CORS Protection** - Only allowed origins can access API  
✅ **Git Safe** - `.env` excluded via `.gitignore`  
✅ **One-time Setup** - No daily reconfiguration needed

---

## Troubleshooting

### Configuration Not Loading
- Check that `npm start` is running
- Verify `.env` file has correct values
- Check browser console for errors
- Test `http://localhost:3000/api/config` directly

### MSAL Authentication Errors
- Verify redirect URI matches exactly in Azure Portal
- Check that API permissions are granted
- Clear browser cache and cookies
- Try incognito/private browsing mode

### CORS Errors
- Ensure your origin is in `ALLOWED_ORIGINS` in `.env`
- Restart the server after changing `.env`

### SharePoint Access Denied
- Verify admin consent was granted for API permissions
- Check that user has access to SharePoint site
- Verify Site ID and List IDs are correct

---

## Production Deployment

### For Azure App Service:

1. Add Configuration in Azure Portal:
   - Go to **App Service** > **Configuration** > **Application settings**
   - Add each environment variable from `.env`
   - **DO NOT** upload `.env` file to Azure

2. Update `ALLOWED_ORIGINS`:
   ```
   ALLOWED_ORIGINS=https://yourdomain.com,https://www.yourdomain.com
   ```

3. Update Redirect URIs in Azure AD:
   ```
   https://yourdomain.com/html/index.html
   ```

### For Other Hosting:

- Set environment variables in your hosting platform
- Update CORS origins and redirect URIs accordingly
- Use HTTPS in production

---

## Support

If you encounter issues:
1. Check the browser console for error messages
2. Check the server terminal for backend errors
3. Verify all Azure configurations match this guide
4. Ensure `.env` values are correct GUIDs

---

## Next Steps

- [ ] Configure Azure AD App Registration
- [ ] Create SharePoint Lists
- [ ] Set up `.env` file
- [ ] Install dependencies: `npm install`
- [ ] Start server: `npm start`
- [ ] Test application at `http://localhost:3000/html/index.html`
- [ ] Verify authentication and SharePoint integration

🎉 **Configuration complete! No more daily reconfiguration needed.**
