# Service Request System

Static HTML pages using Tailwind CSS. Now supports optional Microsoft Entra ID (MSAL) sign-in and Microsoft Graph integration to use a SharePoint List as the data source.

## Features

- ✅ **User-friendly Request Submission** - Simple form for submitting service requests
- ✅ **Microsoft 365 Integration** - Authenticate with Microsoft Entra ID (Azure AD)
- ✅ **SharePoint Storage** - Requests saved to SharePoint Lists via Microsoft Graph
- ✅ **Admin Dashboard** - View, filter, and manage all service requests
- ✅ **User Management** - Manage admin users with dedicated interface
- ✅ **Email Notifications** - Automatic confirmation emails sent to users upon submission 📧 **NEW**
- ✅ **Multi-CDN Loading** - Reliable MSAL library loading with automatic fallbacks 🔄 **NEW**
- ✅ **Responsive Design** - Works on desktop and mobile devices
- ✅ **Offline Fallback** - LocalStorage backup when SharePoint is unavailable
- ✅ **Secure Configuration** - Backend API for secure credential management

## Quick Start (Local)

Open the `index.html` file in your browser:

```powershell
Start-Process "c:\Users\snmur\OneDrive\Desktop\TrainingWeb\WebTraining\index.html"
```

Or double-click `index.html` in Explorer.

## Configure MSAL + SharePoint (Optional)

1. Register a SPA app in Entra ID and note:
	- Client ID
	- Tenant ID (or use `common` for multi-tenant)
	- Redirect URIs (e.g., `http://localhost/index.html`, `http://localhost/admin.html`)
2. Create a SharePoint List (default name `Requests`) with columns:
	- Title (built-in)
	- Date (Single line of text or Date/Time)
	- Requested (Single line of text)
	- Assigned (Single line of text)
	- Status (Single line of text/Choice)
	- Description (Multiple lines of text)
	- Comment (Multiple lines of text) — optional
3. In `admin.html` and `index.html`, fill the `config` object:
	- `clientId`: Your Entra app client ID
	- `tenantId`: Your tenant ID (GUID)
	- `siteId`: SharePoint Site ID (from Graph)
	- `listId`: SharePoint List ID (from Graph)
	The `redirectUri` is set to `http://localhost:5500/` and cache uses `sessionStorage`.
4. Serve the site on port 5500 so the redirect matches.
	- Use VS Code Live Server or a simple local server.
	- Example (Node): `npx http-server -p 5500`.
5. Grant Graph API delegated permissions to the app:
	- `Sites.Read.All` and `Sites.ReadWrite.All` (admin consent)
	- `User.Read.All` - Read all users' profiles
	- `Mail.Send` - Send emails (for confirmation notifications) 📧
6. Sign in from `admin.html` using the "Sign In" button. Data will load from and save to the SharePoint List via Microsoft Graph. If MSAL/Graph are not configured or fail, the app falls back to localStorage.

> **📧 Email Notifications:** Users now receive automatic confirmation emails when they submit a service request. See [EMAIL_NOTIFICATION_SETUP.md](EMAIL_NOTIFICATION_SETUP.md) for setup instructions.

## Customize

- Edit the page title or hero in `index.html`.
- Change colors by updating Tailwind utility classes (e.g., `bg-blue-600`).
- Replace the Admin placeholder content in the `#section-admin`.

## Troubleshooting

### MSAL Library Not Loading
If you see an error message about the authentication library failing to load:
- **Check browser tracking prevention**: Disable tracking prevention for localhost
- **Try refreshing the page**: The app uses multiple CDN fallbacks
- **Check console**: Look for which CDN sources are being tried
- **See full guide**: [MSAL_LOADING_TROUBLESHOOTING.md](MSAL_LOADING_TROUBLESHOOTING.md)

The application automatically tries to load MSAL from:
1. Microsoft's official CDN (`alcdn.msauth.net`)
2. jsDelivr CDN (`cdn.jsdelivr.net`)
3. unpkg CDN (`unpkg.com`)
4. Local fallback (`js/vendor/msal-browser.min.js`)

### Other Issues
- **Email notifications not working**: See [EMAIL_NOTIFICATION_SETUP.md](EMAIL_NOTIFICATION_SETUP.md)
- **Azure AD configuration**: See [AZURE_SETUP_GUIDE.md](AZURE_SETUP_GUIDE.md)
- **Sign-out errors**: Check that redirect URIs are configured correctly

## Notes

- Tailwind is loaded via CDN for zero-build setup.
- Tabs switch between Userform and Admin.
- When MSAL is configured, requests are stored in SharePoint via Graph; otherwise they’re saved in localStorage.
