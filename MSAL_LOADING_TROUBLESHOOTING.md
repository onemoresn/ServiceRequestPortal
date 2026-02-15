# MSAL Library Loading - Troubleshooting Guide

## Overview
The Service Request Portal uses Microsoft's MSAL (Microsoft Authentication Library) to handle secure authentication with Azure AD. This library must load successfully before users can sign in.

## Multi-CDN Fallback System
To ensure maximum reliability, the application uses a **cascading CDN loader** that tries multiple sources in sequence:

1. **Primary CDN**: `alcdn.msauth.net` (Microsoft's official CDN)
2. **Fallback #1**: `cdn.jsdelivr.net` (jsDelivr CDN)
3. **Fallback #2**: `unpkg.com` (unpkg CDN)
4. **Fallback #3**: Local copy (`../js/vendor/msal-browser.min.js`)

The loader automatically tries each source in order until one succeeds.

## How It Works

### MSAL Loader Script (`js/msal-loader.js`)
- Attempts to load MSAL from multiple CDN sources
- Automatically falls back to next source if one fails
- Verifies that MSAL actually loaded (not just the script)
- Logs detailed information to console for troubleshooting

### Local Fallback
If all CDN sources fail (due to network issues, firewall, or browser security), the application will use a local copy of the MSAL library stored at:
```
js/vendor/msal-browser.min.js
```

## Common Issues & Solutions

### Issue 1: Browser Tracking Prevention Blocking MSAL
**Symptoms:**
- Console shows "Tracking Prevention blocked access" warnings
- MSAL fails to load from CDN sources
- Error message: "Authentication library failed to load"

**Solutions:**
1. **Disable Tracking Prevention** (Microsoft Edge):
   - Click the 🛡️ shield icon in the address bar
   - Select "Turn off Tracking prevention for this site"
   - Refresh the page

2. **Add Site to Exceptions**:
   - Edge Settings → Privacy, search, and services → Tracking prevention
   - Add `localhost` to exceptions

3. **Use InPrivate/Incognito Mode** (temporary):
   - Some tracking protections are disabled in private browsing

### Issue 2: Corporate Firewall Blocking CDN Access
**Symptoms:**
- Console shows `net::ERR_CONNECTION_RESET` or `net::ERR_NETWORK_CHANGED`
- All CDN sources fail to load
- Local fallback should work

**Solutions:**
1. The local fallback (`js/vendor/msal-browser.min.js`) should load automatically
2. If still failing, check browser console for specific errors
3. Contact IT to allow access to these CDNs:
   - `alcdn.msauth.net`
   - `cdn.jsdelivr.net`
   - `unpkg.com`

### Issue 3: CORS or Mixed Content Errors
**Symptoms:**
- Console shows CORS errors or mixed content warnings
- MSAL script loads but doesn't work

**Solutions:**
1. Ensure you're accessing the app via `http://localhost:3000` (not file://)
2. Make sure backend server is running (`node server/server.js`)
3. Check that redirect URIs in Azure AD match: `http://localhost:3000/html/index.html`

### Issue 4: Outdated Browser
**Symptoms:**
- Console shows JavaScript syntax errors
- `Promise` or `async/await` not supported

**Solutions:**
1. Update your browser to the latest version
2. Use a modern browser:
   - Microsoft Edge (Chromium) - Recommended
   - Google Chrome
   - Firefox

## Checking MSAL Load Status

### In Browser Console (F12):
```javascript
// Check if MSAL loaded
typeof msal !== 'undefined'  // Should return true

// Check which source was used
// Look for console message: "✅ MSAL loaded successfully from: [URL]"

// Check if loader completed
window.msalLoaderReady  // Should be a resolved Promise
```

### Expected Console Messages:
**Success:**
```
Attempting to load MSAL from: https://alcdn.msauth.net/...
✅ MSAL loaded successfully from: https://alcdn.msauth.net/...
```

**Fallback:**
```
Attempting to load MSAL from: https://alcdn.msauth.net/...
❌ Failed to load MSAL from: https://alcdn.msauth.net/...
Attempting to load MSAL from: https://cdn.jsdelivr.net/...
✅ MSAL loaded successfully from: https://cdn.jsdelivr.net/...
```

**All Sources Failed:**
```
Attempting to load MSAL from: https://alcdn.msauth.net/...
❌ Failed to load MSAL from: https://alcdn.msauth.net/...
Attempting to load MSAL from: https://cdn.jsdelivr.net/...
❌ Failed to load MSAL from: https://cdn.jsdelivr.net/...
Attempting to load MSAL from: https://unpkg.com/...
❌ Failed to load MSAL from: https://unpkg.com/...
Attempting to load MSAL from: ../js/vendor/msal-browser.min.js
✅ MSAL loaded successfully from: ../js/vendor/msal-browser.min.js
```

## Updating the Local MSAL Copy

If you need to update the local fallback to a newer version:

```powershell
# Download latest version
$version = "2.38.0"  # Update version as needed
Invoke-WebRequest -Uri "https://unpkg.com/@azure/msal-browser@$version/lib/msal-browser.min.js" `
                  -OutFile "js/vendor/msal-browser.min.js"
```

## Testing the MSAL Loader

1. Open the application in your browser
2. Open Developer Tools (F12) → Console tab
3. Look for MSAL loading messages
4. Verify successful load: `✅ MSAL loaded successfully from: [URL]`
5. Check for authentication button: Should show "Sign In" or user name

## Technical Details

### MSAL Version
- **Current Version**: 2.38.0
- **Library**: `@azure/msal-browser`
- **Documentation**: https://github.com/AzureAD/microsoft-authentication-library-for-js

### Files Modified
- **Loader Script**: `js/msal-loader.js` (new)
- **Local Copy**: `js/vendor/msal-browser.min.js` (new)
- **HTML Files**: All HTML files now reference `msal-loader.js`
- **JS Files**: All initialization functions now await `window.msalLoaderReady`

### Why Multiple CDNs?
- **Reliability**: If one CDN is down or blocked, others can still work
- **Global Access**: Different regions may have better access to different CDNs
- **Security**: Corporate firewalls may block certain CDNs but allow others
- **Offline Support**: Local fallback works when completely offline

## Support

If MSAL still fails to load after trying all solutions:
1. Check browser console for specific error messages
2. Verify network connectivity
3. Try a different browser
4. Check with IT department about firewall/proxy settings

For Azure AD configuration issues, see [AZURE_SETUP_GUIDE.md](AZURE_SETUP_GUIDE.md)
