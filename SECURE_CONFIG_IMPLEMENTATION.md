# 🔒 Secure Configuration Implementation

## What Changed?

Your Service Request Portal has been updated to use a **secure backend API** for configuration management instead of storing sensitive IDs in browser localStorage.

---

## 🎯 Benefits

✅ **Enhanced Security** - Sensitive configuration never stored in browser  
✅ **No Daily Reconfiguration** - Settings persist on the server  
✅ **Centralized Management** - Update configuration in one place (`.env` file)  
✅ **Git Safe** - Secrets excluded from version control  
✅ **Production Ready** - Easily deploy to Azure or other hosting platforms  

---

## 📦 New Files Created

### Backend Server
- **`server/server.js`** - Express.js server that serves configuration via API
- **`package.json`** - Node.js dependencies and scripts
- **`.env.example`** - Template for environment variables
- **`.gitignore`** - Ensures `.env` is never committed

### Frontend
- **`js/config.js`** - Fetches configuration from backend API securely

### Documentation
- **`AZURE_SETUP_GUIDE.md`** - Comprehensive setup instructions
- **`SECURE_CONFIG_IMPLEMENTATION.md`** - This file

---

## 🚀 Quick Start

### 1. Install Dependencies

```powershell
npm install
```

### 2. Configure Environment

```powershell
# Copy the example file
Copy-Item .env.example .env

# Edit .env with your actual values
notepad .env
```

Fill in your Azure and SharePoint values:
```env
MSAL_CLIENT_ID=your-client-id-here
MSAL_TENANT_ID=your-tenant-id-here
SHAREPOINT_SITE_ID=your-site-id-here
REQUESTS_LIST_ID=your-requests-list-id-here
ADMIN_LIST_ID=your-admin-list-id-here
```

### 3. Start the Server

```powershell
npm start
```

### 4. Access Your Application

Open your browser to: **http://localhost:3000/html/index.html**

---

## 📋 Azure Configuration Required

You need to configure Azure AD and SharePoint before the application will work. Follow the step-by-step guide in **`AZURE_SETUP_GUIDE.md`** for:

1. ✅ Azure AD App Registration setup
2. ✅ API Permissions configuration
3. ✅ SharePoint list creation
4. ✅ Getting Site and List IDs
5. ✅ Setting up environment variables

---

## 🔐 Security Architecture

### Before (Insecure)
```
Browser localStorage
├─ MSAL Client ID
├─ Tenant ID
├─ SharePoint Site ID
├─ List IDs
└─ [All visible to any JavaScript code]
```

### After (Secure)
```
Backend API (.env file)
├─ MSAL Client ID
├─ Tenant ID
├─ SharePoint Site ID
└─ List IDs
    ↓ 
API Endpoint: /api/config
    ↓
Frontend (config.js)
└─ [Only loads configuration from secure API]
```

---

## 🛠️ How It Works

### Configuration Flow

1. **Application starts** → `config.js` loads
2. **config.js** → Fetches from `http://localhost:3000/api/config`
3. **Backend API** → Reads from `.env` file
4. **Backend API** → Returns configuration as JSON
5. **Frontend** → Uses configuration for MSAL and SharePoint

### Code Changes

#### Old Way (Insecure)
```javascript
// Stored in localStorage - visible to all scripts
config.clientId = localStorage.getItem('msalClientId');
config.tenantId = localStorage.getItem('msalTenantId');
```

#### New Way (Secure)
```javascript
// Fetched from secure backend API
const apiConfig = await AppConfig.load();
config.clientId = apiConfig.msalClientId;
config.tenantId = apiConfig.msalTenantId;
```

---

## 🌐 Files Updated

### HTML Files
All HTML files now include `config.js`:
- ✅ `html/index.html`
- ✅ `html/dashboard.html`
- ✅ `html/requests.html`
- ✅ `html/settings.html`
- ✅ `html/admin-users.html`

### JavaScript Files
- ✅ `js/main.js` - Updated to use `AppConfig` instead of localStorage
- ✅ `js/config.js` - New secure configuration loader

---

## 📝 API Endpoints

### GET `/api/health`
Health check endpoint
```json
{ "status": "ok", "timestamp": "2026-02-10T..." }
```

### GET `/api/config`
Returns application configuration
```json
{
  "msalClientId": "...",
  "msalTenantId": "...",
  "sharepointSiteId": "...",
  "requestsListId": "...",
  "adminListId": "..."
}
```

### POST `/api/config/admin-list`
Updates admin list ID dynamically (admin only)
```json
{
  "adminListId": "new-list-id"
}
```

---

## 🐛 Troubleshooting

### Server won't start
```powershell
# Check if port 3000 is already in use
netstat -ano | findstr :3000

# Kill the process if needed
taskkill /PID <PID> /F

# Or change the port in .env
PORT=3001
```

### Configuration not loading
1. Verify server is running: `npm start`
2. Test API directly: `http://localhost:3000/api/config`
3. Check browser console for errors
4. Verify `.env` file has all required values

### CORS errors
Make sure you're accessing the application through the backend server:
- ✅ `http://localhost:3000/html/index.html`
- ❌ `http://localhost:5500/html/index.html` (old Live Server)

### MSAL authentication errors
1. Update Azure AD redirect URI to `http://localhost:3000/html/index.html`
2. Grant admin consent for API permissions
3. Clear browser cache and try again

---

## 🚀 Production Deployment

### Azure App Service

1. **Create App Service** in Azure Portal
2. **Add Application Settings** (same as `.env` values)
3. **Deploy your code** via GitHub Actions or Azure DevOps
4. **Update redirect URIs** in Azure AD to production URL
5. **Update ALLOWED_ORIGINS** to production domain

### Environment Variables in Azure
```
MSAL_CLIENT_ID=...
MSAL_TENANT_ID=...
SHAREPOINT_SITE_ID=...
REQUESTS_LIST_ID=...
ADMIN_LIST_ID=...
NODE_ENV=production
ALLOWED_ORIGINS=https://yourdomain.com
```

---

## 📚 Additional Resources

- [Azure Setup Guide](AZURE_SETUP_GUIDE.md) - Step-by-step Azure configuration
- [MSAL Documentation](https://docs.microsoft.com/en-us/azure/active-directory/develop/msal-overview)
- [Microsoft Graph API](https://docs.microsoft.com/en-us/graph/overview)
- [SharePoint REST API](https://docs.microsoft.com/en-us/sharepoint/dev/sp-add-ins/get-to-know-the-sharepoint-rest-service)

---

## 🎉 You're All Set!

Your application is now more secure and won't require daily reconfiguration. Configuration is managed centrally through environment variables on the backend server.

**Next Steps:**
1. Follow [AZURE_SETUP_GUIDE.md](AZURE_SETUP_GUIDE.md) to configure Azure
2. Set up your `.env` file with actual values
3. Run `npm start` to start the server
4. Access `http://localhost:3000/html/index.html`
5. Test authentication and SharePoint integration

---

**Questions or Issues?**  
Check the troubleshooting section or review the Azure Setup Guide for detailed instructions.
