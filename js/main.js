// Main JavaScript for index.html

/* 
 * AZURE AD APP REGISTRATION CONFIGURATION REQUIRED:
 * 
 * 1. In Azure Portal > App Registrations > Your App > Authentication:
 *    Add these redirect URIs:
 *    - http://localhost:5500/html/index.html (for Live Server)
 *    - http://127.0.0.1:5500/html/index.html (for Live Server)
 *    - https://yourdomain.com/html/index.html (for production)
 *    - https://yourdomain.com/ (for production root)
 * 
 * 2. Platform configuration:
 *    - Platform type: Single-page application (SPA)
 *    - Enable "Access tokens" and "ID tokens"
 *    - Allow public client flows: Yes
 * 
 * 3. API Permissions required:
 *    - Microsoft Graph: Sites.ReadWrite.All (Application or Delegated)
 *    - Microsoft Graph: User.Read.All (Application or Delegated)
 *    - SharePoint: AllSites.FullControl (Delegated)
 * 
 * 4. Supported account types:
 *    - Accounts in this organizational directory only (single tenant)
 *    - OR Accounts in any organizational directory (multi-tenant)
 * 
 * 5. OPTIMIZATIONS TO MINIMIZE MFA/AUTHENTICATOR PROMPTS:
 *    - Uses stored login hints to recognize returning users
 *    - Configures MSAL to prefer existing authentication sessions  
 *    - Leverages session storage for better token persistence
 *    - Disables native broker to avoid Windows Hello/PIN prompts
 *    - Uses 'select_account' prompt to reuse existing sessions
 *    
 *    NOTE: Complete MFA bypass depends on your organization's Conditional Access policies.
 *    These optimizations will minimize prompts where organizationally allowed.
 */

// Configuration access functionality
const SETTINGS_PASSWORD = 'EDSR';

function initConfigurationAccess() {
  const configIcon = document.getElementById('config-icon');
  
  // Check if configuration button should be hidden
  const hideConfigButton = localStorage.getItem('hideConfigButton') === 'true';
  if (hideConfigButton) {
    if (configIcon) {
      configIcon.style.display = 'none';
    }
    return; // Don't initialize event handlers if button is hidden
  }
  
  const configModal = document.getElementById('config-modal-overlay');
  const configForm = document.getElementById('config-password-form');
  const configPassword = document.getElementById('config-password');
  const configError = document.getElementById('config-error-message');
  const configClose = document.getElementById('config-modal-close');
  const configCancel = document.getElementById('config-cancel');
  
  if (configIcon) {
    configIcon.addEventListener('click', () => {
      configModal.classList.remove('hidden');
      configPassword.value = '';
      configError.classList.add('hidden');
      configPassword.focus();
    });
  }
  
  // Close modal handlers
  if (configClose) {
    configClose.addEventListener('click', () => {
      configModal.classList.add('hidden');
    });
  }
  
  if (configCancel) {
    configCancel.addEventListener('click', () => {
      configModal.classList.add('hidden');
    });
  }
  
  // Password form submission
  if (configForm) {
    configForm.addEventListener('submit', (e) => {
      e.preventDefault();
      
      if (configPassword.value === SETTINGS_PASSWORD) {
        // Correct password - navigate to settings
        window.location.href = 'settings.html';
      } else {
        // Incorrect password - show error
        configError.classList.remove('hidden');
        configPassword.value = '';
        configPassword.focus();
      }
    });
  }
  
  // Close modal on escape key
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !configModal.classList.contains('hidden')) {
      configModal.classList.add('hidden');
    }
  });
  
  // Close modal on background click
  configModal?.addEventListener('click', (e) => {
    if (e.target === configModal) {
      configModal.classList.add('hidden');
    }
  });
}

// Configuration is now loaded from AppConfig (config.js)
// No longer using localStorage for sensitive data
const config = {
  clientId: '',
  tenantId: '',
  siteId: '',
  listId: '',
  adminListId: ''
};

// Load configuration from secure backend API
async function loadConfiguration() {
  try {
    const apiConfig = await AppConfig.load();
    config.clientId = apiConfig.msalClientId;
    config.tenantId = apiConfig.msalTenantId;
    config.siteId = apiConfig.sharepointSiteId;
    config.listId = apiConfig.requestsListId;
    config.adminListId = apiConfig.adminListId || '';
    
    console.log('✅ Configuration loaded securely from backend');
    return true;
  } catch (error) {
    console.error('❌ Failed to load configuration:', error);
    AppConfig.showConfigError(error);
    return false;
  }
}

// Function to validate if required configuration is present
async function isConfigurationValid() {
  return await AppConfig.isConfigured();
}

// Function to show/hide configuration error
async function updateConfigurationUI() {
  const configErrorAlert = document.getElementById('config-error-alert');
  const requestForm = document.getElementById('request-form');
  
  const isValid = await isConfigurationValid();
  
  if (!isValid) {
    // Show error message and disable form
    if (configErrorAlert) {
      configErrorAlert.classList.remove('hidden');
    }
    if (requestForm) {
      requestForm.style.opacity = '0.5';
      requestForm.style.pointerEvents = 'none';
    }
  } else {
    // Hide error message and enable form
    if (configErrorAlert) {
      configErrorAlert.classList.add('hidden');
    }
    if (requestForm) {
      requestForm.style.opacity = '1';
      requestForm.style.pointerEvents = 'auto';
    }
  }
}

// Validate config before initializing MSAL
const isGuid = (s) => /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(s);
const validTenants = new Set(['common','organizations','consumers']);
const isValidTenant = (t) => !!t && (validTenants.has(t) || isGuid(t) || /\.onmicrosoft\.com$/i.test(t));
const isValidClientId = (c) => isGuid(c);

// Build MSAL configuration only if config looks valid
const buildMsalConfig = () => {
  // Set static redirect URIs for development and production
  const getRedirectUri = () => {
    const currentOrigin = window.location.origin;
    const currentPath = window.location.pathname;
    
    // For local development - always use localhost format for Azure AD compatibility
    if (currentOrigin.includes('localhost') || currentOrigin.includes('127.0.0.1')) {
      // Convert 127.0.0.1 to localhost for Azure AD compatibility
      const port = window.location.port;
      const protocol = window.location.protocol;
      return `${protocol}//localhost:${port}/html/index.html`;
    }
    
    // For production or other environments
    return `${currentOrigin}${currentPath}`;
  };

  return {
    auth: {
      clientId: config.clientId,
      authority: `https://login.microsoftonline.com/${config.tenantId || 'common'}`,
      redirectUri: getRedirectUri(),
      postLogoutRedirectUri: getRedirectUri(),
      navigateToLoginRequestUrl: true,
      knownAuthorities: [`${config.tenantId || 'common'}.onmicrosoft.com`], // Trust the tenant
      cloudDiscoveryMetadata: "", // Disable cloud discovery for faster auth
      authorityMetadata: "" // Disable authority metadata lookup
    },
    cache: { 
      cacheLocation: 'sessionStorage', 
      storeAuthStateInCookie: false,
      secureCookies: false // Allow insecure cookies for local dev
    },
    system: {
      allowNativeBroker: false, // Disable WAM Broker
      disableNativeBroker: true, // Explicitly disable native broker
      allowRedirectInIframe: true, // Allow iframe redirects
      windowHashTimeout: 60000,
      iframeHashTimeout: 60000,
      loadFrameTimeout: 60000,
      tokenRenewalOffsetSeconds: 120, // Renew tokens 2 minutes early
      loggerOptions: {
        loggerCallback: (level, message, containsPii) => {
          if (containsPii) return;
          switch (level) {
            case msal.LogLevel.Error:
              console.error('MSAL Error:', message);
              break;
            case msal.LogLevel.Info:
              console.info('MSAL Info:', message);
              break;
            case msal.LogLevel.Warning:
              console.warn('MSAL Warning:', message);
              break;
          }
        },
        piiLoggingEnabled: false
      }
    }
  };
};

// Initialize MSAL after configuration is loaded
let msalInstance = null;

// Async initialization function
async function initializeMsal() {
  try {
    // Wait for MSAL loader to complete
    if (window.msalLoaderReady) {
      await window.msalLoaderReady;
    }
    
    // Check if MSAL library loaded successfully
    if (typeof msal === 'undefined') {
      console.error('❌ MSAL library failed to load from all sources.');
      showAuthError('Authentication library failed to load. Please check your internet connection and refresh the page.');
      return null;
    }
    
    await loadConfiguration();
    
    if (isValidClientId(config.clientId) && isValidTenant(config.tenantId)) {
      msalInstance = new msal.PublicClientApplication(buildMsalConfig());
      window.msalInstance = msalInstance;
      window.config = config;
      console.log('✅ MSAL initialized successfully');
      return msalInstance;
    } else {
      console.warn('MSAL initialization failed: invalid clientId or tenantId');
      return null;
    }
  } catch (error) {
    console.error('MSAL initialization error:', error);
    return null;
  }
}

// Make initialization function globally available
window.initializeMsal = initializeMsal;
const GRAPH_SCOPES = ['Sites.ReadWrite.All', 'User.Read.All', 'Mail.Send'];

// Error display function
function showAuthError(message) {
  // Create or update error display
  let errorDiv = document.getElementById('auth-error');
  if (!errorDiv) {
    errorDiv = document.createElement('div');
    errorDiv.id = 'auth-error';
    errorDiv.className = 'bg-red-100 border border-red-400 text-red-700 px-4 py-3 rounded mb-4 mx-4';
    
    // Insert after header
    const header = document.querySelector('header');
    if (header && header.nextSibling) {
      header.parentNode.insertBefore(errorDiv, header.nextSibling);
    } else {
      document.body.appendChild(errorDiv);
    }
  }
  
  errorDiv.innerHTML = `
    <div class="flex items-center">
      <svg class="w-5 h-5 mr-2 flex-shrink-0" fill="currentColor" viewBox="0 0 20 20">
        <path fill-rule="evenodd" d="M18 10a8 8 0 11-16 0 8 8 0 0116 0zm-7 4a1 1 0 11-2 0 1 1 0 012 0zm-1-9a1 1 0 00-1 1v4a1 1 0 102 0V6a1 1 0 00-1-1z" clip-rule="evenodd"></path>
      </svg>
      <div class="flex-1">
        <div class="font-medium">${message}</div>
        <div class="mt-2">
          <a href="auth-setup.html" class="text-red-600 hover:text-red-800 underline text-sm">
            View Authentication Setup Guide
          </a>
        </div>
      </div>
      <button onclick="this.parentElement.parentElement.remove()" class="ml-4 text-red-500 hover:text-red-700 flex-shrink-0">
        <svg class="w-4 h-4" fill="currentColor" viewBox="0 0 20 20">
          <path fill-rule="evenodd" d="M4.293 4.293a1 1 0 011.414 0L10 8.586l4.293-4.293a1 1 0 111.414 1.414L11.414 10l4.293 4.293a1 1 0 01-1.414 1.414L10 11.414l-4.293 4.293a1 1 0 01-1.414-1.414L8.586 10 4.293 5.707a1 1 0 010-1.414z" clip-rule="evenodd"></path>
        </svg>
      </button>
    </div>
  `;
  
  // Auto-hide after 15 seconds
  setTimeout(() => {
    if (errorDiv && errorDiv.parentNode) {
      errorDiv.remove();
    }
  }, 15000);
}

// Helper function to clear authentication cache (useful for testing)
function clearAuthCache() {
  console.log('Clearing authentication cache...');
  
  // Clear MSAL cache
  if (msalInstance) {
    msalInstance.clearCache();
  }
  
  // Clear stored login hints
  localStorage.removeItem('lastLoginHint');
  localStorage.removeItem('lastUserPrincipalName');
  
  // Clear session storage
  sessionStorage.clear();
  
  console.log('Authentication cache cleared. Page will reload.');
  window.location.reload();
}

// Make clearAuthCache available globally for debugging
window.clearAuthCache = clearAuthCache;

async function msalLogin() {
  if (!msalInstance) {
    console.error('MSAL not available: missing or invalid config');
    showAuthError('Authentication not configured properly. Please contact your administrator.');
    return false;
  }
  
  const accounts = msalInstance.getAllAccounts();
  if (accounts.length > 0) {
    console.log('User already signed in');
    return true;
  }

  try {
    console.log('No existing accounts, attempting login via redirect...');
    
    // Optimized login request to minimize MFA prompts
    const loginRequest = {
      scopes: GRAPH_SCOPES,
      prompt: 'select_account', // Allow account selection but try to avoid additional prompts
      loginHint: localStorage.getItem('lastLoginHint') || '', // Hint with last used account
      extraQueryParameters: {
        domain_hint: 'organizations', // Hint to use organizational accounts
        login_hint: localStorage.getItem('lastLoginHint') || '' // Pre-populate username
      },
      forceRefresh: false // Don't force refresh to leverage existing sessions
    };
    
    // Check if we have a stored login hint from previous successful login
    const lastUser = localStorage.getItem('lastUserPrincipalName');
    if (lastUser) {
      loginRequest.loginHint = lastUser;
      loginRequest.extraQueryParameters.login_hint = lastUser;
      console.log('Using stored login hint:', lastUser);
    }
    
    // Always use redirect for better reliability
    console.log('Starting optimized redirect login...');
    await msalInstance.loginRedirect(loginRequest);
    
    // This will not return anything as the page redirects
    return true;
    
  } catch (error) {
    console.error('Login failed:', error);
    
    let errorMessage = 'Login failed. ';
    
    // Handle specific error types
    if (error.errorCode === 'redirect_uri_mismatch') {
      errorMessage += 'The redirect URI is not configured in Azure AD. Please contact your administrator.';
    } else if (error.errorCode === 'invalid_client') {
      errorMessage += 'Invalid client configuration. Please contact your administrator.';
    } else if (error.errorCode === 'access_denied') {
      errorMessage += 'Access denied. Please try again or contact your administrator.';
    } else {
      errorMessage += 'Please try again or contact your administrator.';
    }
    
    showAuthError(errorMessage);
    return false;
  }
}
async function acquireToken() {
  if (!msalInstance) throw new Error('MSAL not available: missing or invalid config');
  const account = msalInstance.getAllAccounts()[0];
  if (!account) throw new Error('No account');
  
  try {
    console.log('Attempting to acquire token silently...');
    const response = await msalInstance.acquireTokenSilent({ 
      scopes: GRAPH_SCOPES, 
      account,
      forceRefresh: false
    });
    return response.accessToken;
  } catch (error) {
    console.warn('Silent token acquisition failed, attempting redirect:', error);
    
    // Use redirect instead of popup for token acquisition
    try {
      await msalInstance.acquireTokenRedirect({ 
        scopes: GRAPH_SCOPES,
        account,
        prompt: 'none' // Never prompt for user interaction
      });
      // This will redirect, so we won't reach this point
      return null;
    } catch (redirectError) {
      console.error('Token acquisition failed completely:', redirectError);
      throw new Error('Unable to acquire access token. Please sign in again.');
    }
  }
}
async function graphGet(url, token) { 
  const r = await fetch(url, { headers: { Authorization: `Bearer ${token}` } }); 
  if (!r.ok) {
    const errorText = await r.text();
    console.error('GraphGet failed:', r.status, errorText);
    throw new Error(`${r.status}: ${errorText}`);
  }
  return r.json(); 
}

async function graphPost(url, token, body) { 
  const r = await fetch(url, { 
    method: 'POST', 
    headers: { 
      Authorization: `Bearer ${token}`, 
      'Content-Type': 'application/json' 
    }, 
    body: JSON.stringify(body) 
  }); 
  if (!r.ok) {
    const errorText = await r.text();
    console.error('GraphPost failed:', r.status, errorText);
    throw new Error(`${r.status}: ${errorText}`);
  }
  return r.json(); 
}

// Send email notification using Microsoft Graph
async function sendEmailNotification(token, recipientEmail, recipientName, requestId, requestDate, requestSubject, requestCategory, requestTask) {
  try {
    // Get the application URL
    const appUrl = `${window.location.origin}/html/requests.html`;
    
    // Create the email body
    const emailBody = {
      message: {
        subject: `Service Request Confirmation \u2014 Request ${requestId}`,
        body: {
          contentType: 'HTML',
          content: `
            <html>
            <body style="font-family: Arial, sans-serif; color: #333; line-height: 1.6;">
              <div style="max-width: 600px; margin: 0 auto; padding: 20px; border: 1px solid #e0e0e0; border-radius: 8px;">
                <h2 style="color: #2563eb; margin-bottom: 20px;">Service Request Confirmation</h2>
                
                <p>Hello <strong>${recipientName}</strong>,</p>
                
                <p>Your service request has been successfully submitted. Below are the details for your reference:</p>
                
                <div style="background-color: #f5f5f5; padding: 15px; border-radius: 5px; margin: 20px 0;">
                  <ul style="list-style-type: none; padding: 0; margin: 0;">
                    <li style="padding: 8px 0;"><strong>Request ID:</strong> ${requestId}</li>
                    <li style="padding: 8px 0;"><strong>Title:</strong> ${requestSubject}</li>
                    <li style="padding: 8px 0;"><strong>Category:</strong> ${requestCategory}</li>
                    <li style="padding: 8px 0;"><strong>Task:</strong> ${requestTask}</li>
                    <li style="padding: 8px 0;"><strong>Date Submitted:</strong> ${requestDate}</li>
                    <li style="padding: 8px 0;"><strong>Requested By:</strong> ${recipientName}</li>
                  </ul>
                </div>
                
                <p>
                  <a href="${appUrl}" style="display: inline-block; padding: 10px 20px; background-color: #2563eb; color: white; text-decoration: none; border-radius: 5px; margin: 10px 0;">View Your Request</a>
                </p>
                
                <p>Our team will review your request shortly. You'll receive updates as it moves through the process.</p>
                
                <p style="margin-top: 30px; color: #666;">Thank you for reaching out \u2014 we're here to help.</p>
                
                <hr style="border: none; border-top: 1px solid #e0e0e0; margin: 30px 0;">
                <p style="font-size: 12px; color: #999;">This is an automated message from the Service Request System. Please do not reply to this email.</p>
              </div>
            </body>
            </html>
          `
        },
        toRecipients: [
          {
            emailAddress: {
              address: recipientEmail
            }
          }
        ]
      },
      saveToSentItems: false
    };
    
    // Send the email
    const response = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', {
      method: 'POST',
      headers: {
        'Authorization': `Bearer ${token}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify(emailBody)
    });
    
    if (response.ok) {
      console.log('\u2705 Email notification sent successfully to:', recipientEmail);
      return true;
    } else {
      const errorText = await response.text();
      console.warn('\u26a0\ufe0f Failed to send email notification:', response.status, errorText);
      return false;
    }
  } catch (error) {
    console.warn('\u26a0\ufe0f Email notification error:', error);
    return false;
  }
}

// Send admin notification email using Microsoft Graph
async function sendAdminNotificationEmail(token, adminEmail, adminName, requestId, requestDate, requestedBy, requestSubject, requestCategory, requestTask) {
  try {
    // Get the application URL
    const appUrl = `${window.location.origin}/html/requests.html`;
    
    // Create the email body
    const emailBody = {
      message: {
        subject: `New Service Request Requires Assignment \u2014 Request ${requestId}`,
        body: {
          contentType: 'HTML',
          content: `
            <html>
            <body style="font-family: Arial, sans-serif; color: #333; line-height: 1.6;">
              <div style="max-width: 600px; margin: 0 auto; padding: 20px; border: 1px solid #e0e0e0; border-radius: 8px;">
                <h2 style="color: #dc2626; margin-bottom: 20px;">New Service Request Requires Assignment</h2>
                
                <p>Hello Team,</p>
                
                <p>A new service request has been submitted and is ready for review and assignment to the appropriate subject-matter expert. Below are the request details:</p>
                
                <div style="background-color: #fef2f2; padding: 15px; border-radius: 5px; margin: 20px 0; border-left: 4px solid #dc2626;">
                  <ul style="list-style-type: none; padding: 0; margin: 0;">
                    <li style="padding: 8px 0;"><strong>Request ID:</strong> ${requestId}</li>
                    <li style="padding: 8px 0;"><strong>Title:</strong> ${requestSubject}</li>
                    <li style="padding: 8px 0;"><strong>Category:</strong> ${requestCategory}</li>
                    <li style="padding: 8px 0;"><strong>Task:</strong> ${requestTask}</li>
                    <li style="padding: 8px 0;"><strong>Date Submitted:</strong> ${requestDate}</li>
                    <li style="padding: 8px 0;"><strong>Requested By:</strong> ${requestedBy}</li>
                  </ul>
                </div>
                
                <p>
                  <a href="${appUrl}" style="display: inline-block; padding: 10px 20px; background-color: #dc2626; color: white; text-decoration: none; border-radius: 5px; margin: 10px 0;">View Request in Application</a>
                </p>
                
                <p>Please review the request and delegate it to the appropriate SME based on the category, task, or required expertise.</p>
                
                <p style="margin-top: 30px; color: #666;">Thank you for keeping our workflow moving smoothly.</p>
                
                <hr style="border: none; border-top: 1px solid #e0e0e0; margin: 30px 0;">
                <p style="font-size: 12px; color: #999;">This is an automated message from the Service Request System. Please do not reply to this email.</p>
              </div>
            </body>
            </html>
          `
        },
        toRecipients: [
          {
            emailAddress: {
              address: adminEmail
            }
          }
        ]
      },
      saveToSentItems: false
    };
    
    // Send the email
    const response = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', {
      method: 'POST',
      headers: {
        'Authorization': `Bearer ${token}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify(emailBody)
    });
    
    if (response.ok) {
      console.log('\u2705 Admin notification sent successfully to:', adminEmail);
      return true;
    } else {
      const errorText = await response.text();
      console.warn('\u26a0\ufe0f Failed to send admin notification:', response.status, errorText);
      return false;
    }
  } catch (error) {
    console.warn('\u26a0\ufe0f Admin notification error:', error);
    return false;
  }
}

// Find admin user by category
function findAdminByCategory(category) {
  if (!adminUsers || adminUsers.length === 0) {
    console.warn('No admin users loaded');
    return null;
  }
  
  // Find admin with matching category (case-insensitive)
  // Admin can have multiple categories separated by semicolons
  const admin = adminUsers.find(user => {
    if (!user.category) return false;
    
    // Split categories by semicolon and trim whitespace
    const adminCategories = user.category.split(';').map(c => c.trim().toLowerCase());
    return adminCategories.includes(category.toLowerCase());
  });
  
  if (admin) {
    console.log(`Found admin for category "${category}":`, admin.name, admin.email);
    return admin;
  } else {
    console.warn(`No admin found for category: ${category}`);
    return null;
  }
}

let graphCtx = { siteId: null, listId: null };
async function resolveSiteAndList(token) {
  graphCtx.siteId = config.siteId;
  graphCtx.listId = config.listId;
  if (!graphCtx.siteId || !graphCtx.listId) throw new Error('Missing siteId/listId in config');
  return graphCtx;
}
const tabUser = document.getElementById('tab-user');
const tabAdmin = document.getElementById('tab-admin');
const sectionUser = document.getElementById('section-user');
const sectionAdmin = document.getElementById('section-admin');
const form = document.getElementById('request-form');
const authBtn = document.getElementById('auth-btn');

// Task options based on category
const taskOptions = {
  'Procurement & Acquisitions': [
    'Develop a requisition',
    'Executing a micropurchase (under $15k)',
    'Executing a purchase order',
    'Executing an interagency agreement',
    'Acquisition planning',
    'Other'
  ],
  'Financial Management': [
    'Requesting an employee reimbursement',
    'Finding out if my POC has funds available',
    'Getting a contract package to CAM',
    'Requesting an allotment and suballotment',
    'Requesting funds during a Continuing Resolution',
    'Other'
  ],
  'Travel & Transportation': [
    'Submitting a travel authorization/voucher',
    'Invitational travel',
    'Requesting a travel card',
    'Finding my accounting string for travel',
    'Transit Benefits',
    'Other'
  ],
  'Human Resources & Staffing': [
    'Onboarding/Offboarding/Contractors',
    'Issuing special act awards for my staff',
    'Performance management',
    'My bi-weekly pay',
    'Leave',
    'Other benefits'
  ],
  'Budget & Payroll': [
    'Budget formulation',
    'Determining my office\'s payroll projection',
    'Other'
  ],
  'Administrative Support': [
    'Timekeeping',
    'IT Support',
    'Facilities/building/workspace support',
    'Other'
  ],
  'Other': ['TBD']
};

// Setup dependent dropdown functionality
document.addEventListener('DOMContentLoaded', async () => {
  console.log('DOM loaded, initializing all components...');
  console.log('Current URL:', window.location.href);
  
  // Initialize MSAL with secure configuration from backend
  await initializeMsal();
  
  // Update configuration UI based on loaded config
  await updateConfigurationUI();
  
  // Handle redirect result if returning from MSAL redirect
  if (msalInstance) {
    msalInstance.handleRedirectPromise()
      .then((response) => {
        if (response) {
          console.log('Redirect login successful:', response);
          
          // Store user info for future login hints to avoid MFA
          if (response.account) {
            localStorage.setItem('lastLoginHint', response.account.username);
            localStorage.setItem('lastUserPrincipalName', response.account.username);
            console.log('Stored login hint for future use:', response.account.username);
          }
          
          // Load admin users for email notifications
          if (config.adminListId) {
            loadAdminUsers().catch(err => console.warn('Failed to load admin users:', err));
          }
          
          updateAuthState();
        } else {
          console.log('No redirect response, checking existing accounts...');
          // Small delay to ensure everything is initialized
          setTimeout(() => {
            updateAuthState().catch(err => console.error('Auth state update failed:', err));
          }, 100);
        }
      })
      .catch((error) => {
        console.error('Redirect handling failed:', error);
        setTimeout(() => {
          updateAuthState().catch(err => console.error('Auth state update failed:', err));
        }, 100);
      });
  } else {
    // No MSAL instance, still initialize UI
    setTimeout(() => {
      updateAuthState().catch(err => console.error('Auth state update failed:', err));
    }, 100);
  }
  
  // 1. Setup dependent dropdown functionality
  const categorySelect = document.getElementById('category');
  const taskSelect = document.getElementById('task');
  
  if (categorySelect && taskSelect) {
    categorySelect.addEventListener('change', (e) => {
      const selectedCategory = e.target.value;
      taskSelect.innerHTML = '';
      
      if (selectedCategory) {
        const tasks = taskOptions[selectedCategory] || ['TBD'];
        taskSelect.innerHTML = '<option value="">Select a task...</option>';
        
        tasks.forEach(task => {
          const option = document.createElement('option');
          option.value = task;
          option.textContent = task;
          taskSelect.appendChild(option);
        });
        
        taskSelect.disabled = false;
      } else {
        taskSelect.innerHTML = '<option value="">Select a category first...</option>';
        taskSelect.disabled = true;
      }
    });
    
    // Initialize task dropdown as disabled
    taskSelect.disabled = true;
  }
  
  // 3. Initialize other components
  initializeAdminManagement();
  
  // 4. Load admin users for email notifications (background load)
  if (config.adminListId && msalInstance) {
    loadAdminUsers().catch(err => console.warn('Failed to load admin users:', err));
  }
  
  // 5. Initialize configuration access
  initConfigurationAccess();
  
  // 5. Initialize configuration UI
  updateConfigurationUI();
  
  // 6. Setup configuration access button in error message
  const configAccessBtn = document.getElementById('config-access-btn');
  if (configAccessBtn) {
    configAccessBtn.addEventListener('click', () => {
      // Show the configuration modal
      const configModal = document.getElementById('config-modal-overlay');
      if (configModal) {
        configModal.classList.remove('hidden');
        const configPassword = document.getElementById('config-password');
        if (configPassword) {
          configPassword.focus();
        }
      }
    });
  }
  
  // Listen for interface settings changes
  window.addEventListener('interfaceSettingsChanged', (event) => {
    // Re-initialize configuration access to apply visibility changes
    initConfigurationAccess();
  });
  
  // Listen for configuration changes from Settings page
  window.addEventListener('configurationChanged', (event) => {
    loadConfiguration();
    // Update UI based on new configuration
    updateConfigurationUI();
  });
});

// Function to get user's profile photo
async function getUserPhoto() {
  if (!msalInstance) return null;
  
  try {
    const token = await acquireToken();
    const response = await fetch('https://graph.microsoft.com/v1.0/me/photo/$value', {
      headers: {
        'Authorization': `Bearer ${token}`
      }
    });
    
    if (response.ok) {
      const blob = await response.blob();
      return URL.createObjectURL(blob);
    }
  } catch (error) {
    console.warn('Could not load user photo:', error);
  }
  
  return null;
}

// Authentication state management
async function updateAuthState() {
  console.log('Updating auth state...');
  console.log('MSAL instance available:', !!msalInstance);
  
  // Always get fresh reference to auth button
  const authBtn = document.getElementById('auth-btn');
  console.log('Auth button element:', authBtn);
  
  if (!authBtn) {
    console.error('Auth button not found in DOM!');
    return;
  }
  
  if (!msalInstance) {
    console.log('No MSAL instance - showing offline mode');
    authBtn.innerHTML = '<span>Configuration Required</span>';
    authBtn.disabled = true;
    authBtn.classList.remove('bg-green-600', 'hover:bg-green-700', 'cursor-pointer');
    authBtn.classList.add('bg-gray-600', 'cursor-not-allowed');
    
    // Error already shown by initializeMsal() if library failed to load
    return;
  }

  const accounts = msalInstance.getAllAccounts();
  const isSignedIn = accounts.length > 0;
  console.log('Accounts found:', accounts.length);
  console.log('Is signed in:', isSignedIn);
  
  if (isSignedIn) {
    const account = accounts[0];
    const userName = account.name || account.username;
    console.log('User signed in:', userName);
    
    // Get user photo
    const photoUrl = await getUserPhoto();
    console.log('Photo URL:', photoUrl ? 'Found' : 'Not found');
    
    // Create signed-in UI with photo and name
    const photoImg = photoUrl 
      ? `<img src="${photoUrl}" alt="${userName}" class="w-6 h-6 rounded-full mr-2" />` 
      : `<div class="w-6 h-6 rounded-full bg-blue-500 flex items-center justify-center text-white text-xs font-medium mr-2">${userName.charAt(0).toUpperCase()}</div>`;
    
    authBtn.innerHTML = `
      <div class="flex items-center">
        ${photoImg}
        <span class="text-sm truncate max-w-32">${userName}</span>
        <svg class="w-4 h-4 ml-2 text-white" fill="none" stroke="currentColor" viewBox="0 0 24 24">
          <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 9l-7 7-7-7"></path>
        </svg>
      </div>
    `;
    
    authBtn.classList.remove('bg-gray-900', 'hover:bg-black', 'bg-gray-600', 'cursor-not-allowed');
    authBtn.classList.add('bg-green-600', 'hover:bg-green-700', 'cursor-pointer');
    authBtn.disabled = false;
    authBtn.title = `Signed in as ${userName}. Click to sign out.`;
    
    authBtn.onclick = async (event) => {
      event.preventDefault();
      event.stopPropagation();
      console.log('User signing out...');
      try {
        // Use redirect logout instead of popup
        const logoutRequest = {
          account: accounts[0],
          postLogoutRedirectUri: window.location.origin + '/html/index.html'
        };
        
        await msalInstance.logoutRedirect(logoutRequest);
        // This will redirect, so updateAuthState won't be called
      } catch (error) {
        console.error('Logout failed:', error);
        // Fallback: clear the cache and refresh
        msalInstance.clearCache();
        window.location.reload();
      }
    };
  } else {
    console.log('User not signed in - showing sign in button');
    authBtn.innerHTML = '<span>Sign In</span>';
    authBtn.classList.remove('bg-green-600', 'hover:bg-green-700', 'bg-gray-600', 'cursor-not-allowed');
    authBtn.classList.add('bg-gray-900', 'hover:bg-black', 'cursor-pointer');
    authBtn.disabled = false;
    authBtn.title = 'Sign in to Microsoft 365';
    
    // Simple approach: set onclick directly
    authBtn.onclick = async function(event) {
      console.log('==== SIGN IN BUTTON CLICKED ====');
      console.log('Event type:', event.type);
      console.log('Button element:', this);
      
      // Prevent any default behavior
      event.preventDefault();
      event.stopPropagation();
      
      console.log('Starting MSAL login...');
      
      // Show loading state
      const originalText = this.innerHTML;
      this.innerHTML = '<span>Signing in...</span>';
      this.disabled = true;
      
      try {
        const success = await msalLogin();
        if (success) {
          console.log('Login completed successfully');
          
          // Load admin users for email notifications
          if (config.adminListId) {
            loadAdminUsers().catch(err => console.warn('Failed to load admin users:', err));
          }
          
          updateAuthState();
        } else {
          // Reset button on failure
          this.innerHTML = originalText;
          this.disabled = false;
        }
      } catch (err) {
        console.error('Login failed:', err);
        // Reset button on error
        this.innerHTML = originalText;
        this.disabled = false;
      }
      
      return false;
    };
    
    // Add keyboard accessibility for div-based button
    authBtn.onkeydown = function(event) {
      if (event.key === 'Enter' || event.key === ' ') {
        event.preventDefault();
        authBtn.onclick(event);
      }
    };
    
    console.log('Sign in button onclick handler set');
  }
}

// Initialize authentication state
// (moved to consolidated DOMContentLoaded)

function setActiveTab(name) {
  const isUser = name === 'user';
  tabUser.classList.toggle('bg-blue-600', isUser);
  tabUser.classList.toggle('text-white', isUser);
  tabUser.setAttribute('aria-selected', isUser ? 'true' : 'false');

  tabAdmin.classList.toggle('bg-blue-600', !isUser);
  tabAdmin.classList.toggle('text-white', !isUser);
  tabAdmin.classList.toggle('bg-white', isUser);
  tabAdmin.classList.toggle('text-gray-900', isUser);
  tabAdmin.setAttribute('aria-selected', isUser ? 'false' : 'true');

  sectionUser.classList.toggle('hidden', !isUser);
  sectionAdmin.classList.toggle('hidden', isUser);
}

tabUser.addEventListener('click', () => setActiveTab('user'));
// Navigate to the dedicated Admin page when clicking Admin
tabAdmin.addEventListener('click', () => { window.location.href = 'requests.html'; });

// Function to get next sequential ID (max 4 characters)
async function getNextSequentialId(token) {
  try {
    // Get all existing items to find the highest ID - use proper query syntax
    const response = await graphGet(
      `https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items?$expand=fields&$top=5000`,
      token
    );
    
    let maxId = 1000; // Start from 1001
    if (response.value && response.value.length > 0) {
      for (const item of response.value) {
        if (item.fields && item.fields['ID_x0023_']) {
          const idValue = item.fields['ID_x0023_'];
          const numericId = parseInt(idValue.toString().replace(/\D/g, ''), 10);
          if (!isNaN(numericId) && numericId > maxId) {
            maxId = numericId;
          }
        }
      }
    }
    
    const nextId = maxId + 1;
    // Ensure ID doesn't exceed 4 digits
    if (nextId > 9999) {
      throw new Error('Maximum ID limit reached (9999)');
    }
    
    return nextId.toString();
  } catch (error) {
    console.warn('Could not get sequential ID, using random:', error);
    console.error('Error details:', error.message || error);
    // Fallback to random 4-digit number if API fails
    return Math.floor(1000 + Math.random() * 9000).toString();
  }
}

async function saveRequest(req) {
  let savedToSharePoint = false;
  
  // Try Graph first
  if (msalInstance) {
    try {
      const logged = await msalLogin();
      if (logged) {
        const token = await acquireToken();
        await resolveSiteAndList(token);
        
        console.log('Authenticated successfully, preparing to save...');
        console.log('Site ID:', graphCtx.siteId);
        console.log('List ID:', graphCtx.listId);
        console.log('\n=== REQUIRED SHAREPOINT COLUMNS ===');
        console.log('Make sure your SharePoint list has these columns:');
        console.log('- Title (Single line of text) - REQUIRED');
        console.log('- Status (Single line of text or Choice)');
        console.log('- Description (Multiple lines of text)');
        console.log('- Date (Date and time)');
        console.log('- SubmittedBy (Single line of text)');
        console.log('- Category (Single line of text or Choice) - Optional');
        console.log('- Task (Single line of text or Choice) - Optional');
        console.log('- ID# (Single line of text) - Optional for custom IDs');
        console.log('===================================\n');
        
        // Generate sequential ID
        const nextId = await getNextSequentialId(token);
        console.log('Generated ID:', nextId);
        
        // Create the item with properly formatted fields
        // Only include fields that exist in the SharePoint list
        const itemData = {
          fields: {
            Title: req.subject,
            Status: req.status,
            Description: req.description,
            Date: req.date,
            SubmittedBy: req.requested
          }
        };
        
        // Add optional fields if they have values
        if (req.category) itemData.fields.Category = req.category;
        if (req.task) itemData.fields.Task = req.task;
        
        console.log('Posting to SharePoint with data:', JSON.stringify(itemData, null, 2));
        
        let created;
        try {
          // First attempt - try with ID# field
          const itemDataWithID = JSON.parse(JSON.stringify(itemData));
          itemDataWithID.fields['ID_x0023_'] = nextId.toString();
          
          created = await graphPost(
            `https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items`, 
            token, 
            itemDataWithID
          );
          console.log('Successfully saved with ID# field');
        } catch (postError) {
          // If post fails due to ID_x0023_ field, try without it
          if (postError.message && (postError.message.includes('ID_x0023_') || postError.message.includes('not recognized'))) {
            console.warn('ID# field not available in SharePoint, saving without custom ID...');
            created = await graphPost(
              `https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items`, 
              token, 
              itemData
            );
            console.log('Successfully saved without ID# field');
          } else {
            throw postError;
          }
        }
        // Set the ID with ID prefix to match display format
        if (created && created.id) {
          req.id = `ID${nextId}`;
          req.spItemId = created.id;
          savedToSharePoint = true;
        }
        console.log('Successfully saved to SharePoint:', created);
        
        // Send email notifications to user and admin
        try {
          const accounts = msalInstance.getAllAccounts();
          if (accounts.length > 0) {
            const userEmail = accounts[0].username; // This is typically the email
            const userName = accounts[0].name || req.requested;
            
            // Send confirmation email to user
            console.log('Sending confirmation email to user:', userEmail);
            await sendEmailNotification(
              token,
              userEmail,
              userName,
              req.id,
              req.date,
              req.subject,
              req.category || 'N/A',
              req.task || 'N/A'
            );
            
            // Send notification email to admin based on category
            if (req.category) {
              const admin = findAdminByCategory(req.category);
              if (admin && admin.email) {
                console.log('Sending admin notification to:', admin.email);
                await sendAdminNotificationEmail(
                  token,
                  admin.email,
                  admin.name || 'Admin',
                  req.id,
                  req.date,
                  userName,
                  req.subject,
                  req.category,
                  req.task || 'N/A'
                );
              } else {
                console.warn(`No admin email found for category: ${req.category}`);
              }
            }
          }
        } catch (emailError) {
          console.warn('Failed to send email notifications (non-critical):', emailError);
          // Don't fail the entire save operation if email fails
        }
        
        // Clear localStorage since SharePoint is now the source of truth
        // This prevents duplicates when viewing requests
        try {
          const key = 'srs_requests';
          const existing = JSON.parse(localStorage.getItem(key) || '[]');
          // Remove this item from localStorage if it exists
          const filtered = existing.filter(item => item.subject !== req.subject || item.date !== req.date);
          localStorage.setItem(key, JSON.stringify(filtered));
          console.log('Cleared from localStorage - SharePoint is source of truth');
          
          // Trigger a custom event to notify other pages that data has changed
          window.dispatchEvent(new CustomEvent('sharepointDataUpdated', { detail: { action: 'create', id: req.id } }));
        } catch (cacheErr) {
          console.warn('Failed to clear from localStorage:', cacheErr);
        }
        
        return true;
      }
    } catch (err) {
      console.warn('Graph save failed, falling back to localStorage');
      console.error('Detailed error:', err.message || err);
      console.error('Full error object:', err);
    }
  }
  
  // Fallback: localStorage only
  if (!savedToSharePoint) {
    try {
      const key = 'srs_requests';
      const existing = JSON.parse(localStorage.getItem(key) || '[]');
      
      // Generate a local ID if still 'TBD'
      if (req.id === 'TBD') {
        // Find max existing ID in localStorage
        let maxId = 1000;
        for (const item of existing) {
          if (item.id && item.id.startsWith('ID')) {
            const numericId = parseInt(item.id.substring(2), 10);
            if (!isNaN(numericId) && numericId > maxId) {
              maxId = numericId;
            }
          }
        }
        req.id = `ID${maxId + 1}`;
      }
      
      existing.push(req);
      localStorage.setItem(key, JSON.stringify(existing));
      console.log('Successfully saved to localStorage with ID:', req.id);
      return true;
    } catch (err) {
      console.error('Failed to save request', err);
      return false;
    }
  }
  
  return false;
}

form.addEventListener('submit', async (e) => {
  e.preventDefault();
  
  // First check if configuration is valid
  if (!isConfigurationValid()) {
    alert('Cannot submit request: SharePoint list configuration is incomplete.\n\nPlease contact your administrator to configure the system settings.');
    return;
  }
  
  const title = document.getElementById('title').value.trim();
  const category = document.getElementById('category').value.trim();
  const task = document.getElementById('task').value.trim();
  const desc = document.getElementById('desc').value.trim();
  if (!title) { alert('Please enter a title.'); return; }
  if (!category) { alert('Please select a category.'); return; }
  if (!task) { alert('Please select a task.'); return; }
  if (!desc) { alert('Please enter a description.'); return; }

  // Get user information
  let requestedBy = 'Anonymous User';
  if (msalInstance) {
    const accounts = msalInstance.getAllAccounts();
    if (accounts.length > 0) {
      requestedBy = accounts[0].name || accounts[0].username;
    }
  }

  const now = new Date();
  const formattedDate = `${(now.getMonth() + 1).toString().padStart(2, '0')}/${now.getDate().toString().padStart(2, '0')}/${now.getFullYear()}`;
  const req = {
    id: 'TBD', // Will be set by SharePoint
    date: formattedDate,
    subject: title,
    category: category,
    task: task,
    requested: requestedBy,
    assigned: '',
    status: 'New',
    description: desc
  };
  
  try {
    // Show loading state
    const submitButton = e.target.querySelector('button[type="submit"]');
    const originalText = submitButton.textContent;
    submitButton.textContent = 'Submitting...';
    submitButton.disabled = true;
    
    const success = await saveRequest(req);
    
    if (success) {
      alert('Request submitted successfully!\n\nID: ' + req.id + '\nTitle: ' + title + '\nCategory: ' + category + '\nTask: ' + task + '\nStatus: New\nDate: ' + new Date().toLocaleDateString() + '\n\nYour request has been saved to SharePoint.\nView it in the Requests page.');
      form.reset();
      // Reset dependent dropdown
      const taskSelect = document.getElementById('task');
      taskSelect.innerHTML = '<option value="">Select a category first...</option>';
      taskSelect.disabled = true;
    } else {
      throw new Error('Save operation failed');
    }
  } catch (error) {
    console.error('Failed to save request:', error);
    
    let errorMsg = 'Failed to submit request. Please try again.\n\n';
    
    if (error.message && error.message.includes('Field')) {
      errorMsg += 'Error: A required SharePoint column may be missing.\n';
      errorMsg += 'Check the browser console (F12) for required column details.\n\n';
      errorMsg += 'Technical details: ' + error.message;
    } else if (error.message && error.message.includes('400')) {
      errorMsg += 'SharePoint returned a Bad Request error.\n';
      errorMsg += 'Please verify your SharePoint list columns match the requirements.\n\n';
      errorMsg += 'Technical details: ' + error.message;
    } else {
      errorMsg += 'Error: ' + (error.message || error);
    }
    
    alert(errorMsg);
  } finally {
    // Restore button state
    const submitButton = e.target.querySelector('button[type="submit"]');
    submitButton.textContent = 'Submit';
    submitButton.disabled = false;
  }
});

// Initialize when page loads
// (moved to consolidated DOMContentLoaded)

// Admin User Management Functions
let adminUsers = [];
let adminGraphCtx = { siteId: null, listId: null };

function initializeAdminManagement() {
  const tabUser = document.getElementById('tab-user');
  const tabAdmin = document.getElementById('tab-admin');
  const sectionUser = document.getElementById('section-user');
  const sectionAdmin = document.getElementById('section-admin');
  
  if (!tabAdmin) return; // Only initialize if admin tab exists
  
  // Note: Admin tab now navigates to requests.html instead of switching tabs
  // Tab switching is only for user tab
  if (tabUser && sectionUser && sectionAdmin) {
    tabUser.addEventListener('click', () => {
      tabUser.setAttribute('aria-selected', 'true');
      tabAdmin.setAttribute('aria-selected', 'false');
      sectionUser.classList.remove('hidden');
      sectionAdmin.classList.add('hidden');
    });
  }
  
  // Admin List ID configuration
  const adminListIdInput = document.getElementById('admin-list-id');
  if (adminListIdInput) {
    adminListIdInput.value = config.adminListId;
    adminListIdInput.addEventListener('change', (e) => {
      config.adminListId = e.target.value;
      console.log('Admin List ID updated:', config.adminListId);
    });
  }
  
  // Modal functionality
  const addAdminBtn = document.getElementById('add-admin-btn');
  const adminModalOverlay = document.getElementById('admin-modal-overlay');
  const adminModalClose = document.getElementById('admin-modal-close');
  const adminCancel = document.getElementById('admin-cancel');
  const adminForm = document.getElementById('admin-user-form');
  
  if (!addAdminBtn) return;
  
  addAdminBtn.addEventListener('click', () => {
    adminModalOverlay.classList.remove('hidden');
  });
  
  adminModalClose.addEventListener('click', () => {
    adminModalOverlay.classList.add('hidden');
    adminForm.reset();
  });
  
  adminCancel.addEventListener('click', () => {
    adminModalOverlay.classList.add('hidden');
    adminForm.reset();
  });
  
  adminModalOverlay.addEventListener('click', (e) => {
    if (e.target === adminModalOverlay) {
      adminModalOverlay.classList.add('hidden');
      adminForm.reset();
    }
  });
  
  // Form submission
  adminForm.addEventListener('submit', async (e) => {
    e.preventDefault();
    await saveAdminUser();
  });
}

async function resolveAdminSiteAndList(token) {
  if (adminGraphCtx.siteId && adminGraphCtx.listId) return;
  
  adminGraphCtx.siteId = config.siteId;
  adminGraphCtx.listId = config.adminListId;
  
  if (!adminGraphCtx.siteId || !adminGraphCtx.listId) {
    throw new Error('Missing siteId/adminListId in config');
  }
  
  return adminGraphCtx;
}

async function loadAdminUsers() {
  const loadingDiv = document.getElementById('admin-loading');
  const tableDiv = document.getElementById('admin-users-table');
  const emptyDiv = document.getElementById('admin-empty-state');
  
  if (!loadingDiv) return;
  
  loadingDiv.classList.remove('hidden');
  tableDiv.classList.add('hidden');
  emptyDiv.classList.add('hidden');
  
  if (!config.adminListId) {
    loadingDiv.classList.add('hidden');
    emptyDiv.classList.remove('hidden');
    return;
  }
  
  try {
    if (!msalInstance) {
      throw new Error('Microsoft 365 authentication is required for admin user management');
    }
    
    const token = await acquireToken();
    await resolveAdminSiteAndList(token);
    
    const response = await fetch(`https://graph.microsoft.com/v1.0/sites/${adminGraphCtx.siteId}/lists/${adminGraphCtx.listId}/items?expand=fields`, {
      headers: { 'Authorization': `Bearer ${token}` }
    });
    
    if (!response.ok) throw new Error(`Failed to load admin users: ${response.status}`);
    
    const data = await response.json();
    adminUsers = data.value.map(item => ({
      id: item.id,
      name: item.fields.Title || '',
      email: item.fields.Email || '',
      office: item.fields.Office || '',
      role: item.fields.Role || '',
      category: item.fields.Category || ''
    }));
    
    console.log('Loaded admin users:', adminUsers);
  } catch (error) {
    console.error('Failed to load admin users from SharePoint:', error);
    adminUsers = [];
    
    // Show error message to user
    if (emptyDiv) {
      emptyDiv.innerHTML = `
        <div class="text-center py-8">
          <svg class="mx-auto h-12 w-12 text-red-400" stroke="currentColor" fill="none" viewBox="0 0 24 24">
            <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 8v4m0 4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z" />
          </svg>
          <h3 class="mt-2 text-sm font-medium text-gray-900">Unable to load admin users</h3>
          <p class="mt-1 text-sm text-gray-500">Please check your SharePoint configuration and try again.</p>
          <p class="mt-1 text-xs text-red-600">${error.message}</p>
        </div>
      `;
    }
  }
  
  loadingDiv.classList.add('hidden');
  
  if (adminUsers.length === 0) {
    emptyDiv.classList.remove('hidden');
  } else {
    renderAdminUsersTable();
    tableDiv.classList.remove('hidden');
  }
}

function renderAdminUsersTable() {
  const tbody = document.getElementById('admin-users-tbody');
  if (!tbody) return;
  
  tbody.innerHTML = '';
  
  adminUsers.forEach(user => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td class="px-6 py-4 whitespace-nowrap text-sm font-medium text-gray-900">${user.name}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${user.email}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${user.office}</td>
      <td class="px-6 py-4 whitespace-nowrap">
        <span class="inline-flex items-center rounded-full px-2 py-0.5 text-xs font-medium ${
          user.role === 'Admin' ? 'bg-blue-50 text-blue-700 ring-1 ring-inset ring-blue-200' :
          'bg-green-50 text-green-700 ring-1 ring-inset ring-green-200'
        }">${user.role}</span>
      </td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${user.category || ''}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm font-medium">
        <button onclick="deleteAdminUser('${user.id}')" class="text-red-600 hover:text-red-900">Delete</button>
      </td>
    `;
    tbody.appendChild(tr);
  });
}

async function saveAdminUser() {
  const name = document.getElementById('admin-name').value.trim();
  const email = document.getElementById('admin-email').value.trim();
  const office = document.getElementById('admin-office').value.trim();
  const role = document.getElementById('admin-role').value;
  
  // Get multiple selected categories
  const categorySelect = document.getElementById('admin-category');
  const selectedCategories = Array.from(categorySelect.selectedOptions).map(option => option.value);
  const category = selectedCategories.join('; ');
  
  if (selectedCategories.length === 0) {
    alert('Please select at least one category.');
    return;
  }
  
  const newUser = {
    id: Date.now().toString(), // Temporary ID
    name,
    email,
    office,
    role,
    category
  };
  
  try {
    if (!msalInstance) {
      throw new Error('Microsoft 365 authentication is required');
    }
    
    if (!config.adminListId) {
      throw new Error('Admin List ID must be configured before adding users');
    }
    
    const token = await acquireToken();
    await resolveAdminSiteAndList(token);
    
    const created = await graphPost(`https://graph.microsoft.com/v1.0/sites/${adminGraphCtx.siteId}/lists/${adminGraphCtx.listId}/items`, token, {
      fields: {
        Title: name,
        Email: email,
        Office: office,
        Role: role,
        Category: category
      }
    });
    
    newUser.id = created.id;
    console.log('Admin user saved to SharePoint:', created);
    
    adminUsers.push(newUser);
    
    // Close modal and refresh table
    document.getElementById('admin-modal-overlay').classList.add('hidden');
    document.getElementById('admin-user-form').reset();
    
    renderAdminUsersTable();
    document.getElementById('admin-users-table').classList.remove('hidden');
    document.getElementById('admin-empty-state').classList.add('hidden');
    
    alert('Admin user added successfully!');
    
  } catch (error) {
    console.error('Failed to save admin user:', error);
    alert('Failed to save admin user. Please try again.\n\nError: ' + error.message);
  }
}

async function deleteAdminUser(userId) {
  if (!confirm('Are you sure you want to delete this admin user?')) return;
  
  try {
    if (!msalInstance) {
      throw new Error('Microsoft 365 authentication is required');
    }
    
    if (!config.adminListId) {
      throw new Error('Admin List ID must be configured');
    }
    
    const token = await acquireToken();
    await resolveAdminSiteAndList(token);
    
    const response = await fetch(`https://graph.microsoft.com/v1.0/sites/${adminGraphCtx.siteId}/lists/${adminGraphCtx.listId}/items/${userId}`, {
      method: 'DELETE',
      headers: { 'Authorization': `Bearer ${token}` }
    });
    
    if (!response.ok) {
      throw new Error(`Failed to delete user: ${response.status}`);
    }
    
    console.log('Admin user deleted from SharePoint');
    
    adminUsers = adminUsers.filter(user => user.id !== userId);
    
    if (adminUsers.length === 0) {
      document.getElementById('admin-users-table').classList.add('hidden');
      document.getElementById('admin-empty-state').classList.remove('hidden');
    } else {
      renderAdminUsersTable();
    }
    
    alert('Admin user deleted successfully!');
    
  } catch (error) {
    console.error('Failed to delete admin user:', error);
    alert('Failed to delete admin user. Please try again.\n\nError: ' + error.message);
  }
}

// Make deleteAdminUser function globally available
window.deleteAdminUser = deleteAdminUser;