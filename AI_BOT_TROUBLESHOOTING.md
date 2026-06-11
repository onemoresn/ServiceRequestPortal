# AI Bot Integration Troubleshooting Guide

## Current Issue: CORS Error

The AI bot is failing to connect due to **CORS (Cross-Origin Resource Sharing)** restrictions. This is a browser security feature that prevents web pages from making requests to different domains without proper authorization.

### What's Happening:
- ✅ MSAL authentication is working correctly
- ✅ User can sign in successfully  
- ❌ Bot API requests are blocked by CORS policy
- ❌ Browser prevents direct API calls to Power Platform

### Error Details:
```
Access to fetch at 'https://default23723fd3aa5548b7bdbbd770325fa7.00.environment.api.powerplatform.com/...' 
from origin 'http://your-domain' has been blocked by CORS policy
```

---

## Solutions

### Option 1: Use Copilot Studio Web Chat Control (Recommended)
The easiest and most supported way to integrate Copilot Studio bots.

**Steps:**
1. Open your bot in Copilot Studio
2. Go to **Channels** → **Demo website**
3. Copy the embed code
4. Replace the current bot implementation with the Web Chat embed

**Pros:**
- ✅ No CORS issues
- ✅ Officially supported
- ✅ Handles authentication automatically
- ✅ Regular updates from Microsoft

**Cons:**
- ⚠️ Less customizable UI (though styling is possible)

---

### Option 2: Set up Server-Side Proxy
Create a backend API endpoint that forwards requests to the bot.

**Steps:**
1. Update `server/server.js` to add a proxy endpoint:
```javascript
app.post('/api/bot/conversation', async (req, res) => {
  try {
    const token = req.headers.authorization;
    const response = await fetch(
      'https://default23723fd3aa5548b7bdbbd770325fa7.00.environment.api.powerplatform.com/copilotstudio/dataverse-backed/authenticated/bots/cr25e_c4e305d1-f904-4577-8c78-070a2104e7f4/conversations?api-version=2022-03-01-preview',
      {
        method: 'POST',
        headers: {
          'Authorization': token,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(req.body)
      }
    );
    const data = await response.json();
    res.json(data);
  } catch (error) {
    res.status(500).json({ error: error.message });
  }
});
```

2. Update the bot API calls in index.html to use your server:
```javascript
const BOT_API_BASE = '/api/bot';
```

**Pros:**
- ✅ Maintains custom UI
- ✅ Full control over requests
- ✅ Can add additional logic/logging

**Cons:**
- ⚠️ Requires backend deployment
- ⚠️ Additional maintenance

---

### Option 3: Configure Bot for Direct Line
If the bot needs to be accessed via API, use the Bot Framework Direct Line channel.

**Steps:**
1. In Copilot Studio, go to **Channels**
2. Add **Direct Line** channel
3. Copy the Direct Line secret
4. Update bot code to use Direct Line API:
```javascript
const DIRECT_LINE_SECRET = 'your-secret';
const response = await fetch('https://directline.botframework.com/v3/directline/conversations', {
  method: 'POST',
  headers: {
    'Authorization': `Bearer ${DIRECT_LINE_SECRET}`,
    'Content-Type': 'application/json'
  }
});
```

---

### Option 4: Check Power Platform Environment Settings
Verify CORS is enabled for your domain in Power Platform.

**Steps:**
1. Go to [Power Platform Admin Center](https://admin.powerplatform.microsoft.com/)
2. Select your environment
3. Go to **Settings** → **Resources** → **CORS**
4. Add your application domain to allowed origins

---

## Temporary Workaround for Testing

While implementing a permanent solution, you can temporarily test locally:

1. **Disable CORS in Browser (Chrome)**:
   ```
   chrome.exe --disable-web-security --user-data-dir="C:\temp-chrome"
   ```
   ⚠️ **WARNING**: Only use for development testing, never for production!

2. **Use a CORS proxy** (development only):
   ```javascript
   const BOT_API_BASE = 'https://cors-anywhere.herokuapp.com/https://default23723fd3aa5548b7bdbbd770325fa7...';
   ```
   ⚠️ **WARNING**: Not secure for production use!

---

## Recommended Next Steps

1. **Immediate:** Use **Copilot Studio Web Chat** (Option 1) for quickest deployment
2. **Long-term:** Implement **Server-Side Proxy** (Option 2) if custom UI is required
3. **Alternative:** Configure **Direct Line** (Option 3) if you need programmatic access

---

## Current Implementation Status

✅ **Completed:**
- AI bot icon UI
- Chat window interface  
- Single Sign-On integration with MSAL
- Token acquisition logic (with fallback to Graph API token)
- Message sending/receiving functionality
- Error handling and user feedback

⚠️ **Blocked by CORS:**
- API calls to Power Platform endpoint
- Bot conversation initialization
- Message polling

---

## Testing Authentication

To verify authentication is working:
1. Sign in to the application
2. Open browser DevTools (F12)
3. Run in console:
```javascript
window.msalInstance.getAllAccounts()
```
You should see your account details.

To test token acquisition:
```javascript
window.msalInstance.acquireTokenSilent({
  scopes: ['https://graph.microsoft.com/.default'],
  account: window.msalInstance.getAllAccounts()[0]
}).then(response => console.log('Token acquired:', response.accessToken))
```

---

## Support

For additional help:
- [Copilot Studio Documentation](https://learn.microsoft.com/en-us/microsoft-copilot-studio/)
- [Bot Framework Direct Line API](https://learn.microsoft.com/en-us/azure/bot-service/rest-api/bot-framework-rest-direct-line-3-0)
- [Power Platform CORS Settings](https://learn.microsoft.com/en-us/power-platform/admin/settings-cors)
