// Admin JavaScript for admin.html

const STORAGE_KEY = 'srs_requests';
const DELETED_KEY = 'srs_deleted_ids';

// HTML escape function to prevent XSS attacks
function escapeHtml(unsafe) {
  if (unsafe == null) return '';
  return String(unsafe)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

// Configuration is now loaded from AppConfig (backend API)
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
    console.log('✅ Configuration loaded');
    return true;
  } catch (error) {
    if (error.message !== 'Not configured') {
      console.error('❌ Failed to load configuration:', error);
    }
    return false;
  }
}

// Function to validate if required configuration is present
// Synchronous check using locally cached config values (populated by loadConfiguration)
function isConfigurationValid() {
  return !!(config.clientId && config.tenantId);
}

// Validate config values
const isGuid = (s) => /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(s);
const validTenants = new Set(['common','organizations','consumers']);
const isValidTenant = (t) => !!t && (validTenants.has(t) || isGuid(t) || /\.onmicrosoft\.com$/i.test(t));
const isValidClientId = (c) => isGuid(c);

// Initialize MSAL after configuration is loaded
let msalInstance = null;

// Build MSAL configuration
const buildMsalConfig = () => ({
  auth: {
    clientId: config.clientId,
    authority: `https://login.microsoftonline.com/${config.tenantId || 'common'}`,
    redirectUri: window.location.origin + '/html/index.html'
  },
  cache: { 
    cacheLocation: 'sessionStorage', 
    storeAuthStateInCookie: false 
  },
  system: {
    allowNativeBroker: false, // Disable WAM Broker
    windowHashTimeout: 9000,
    iframeHashTimeout: 9000,
    loadFrameTimeout: 9000
  }
});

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
      alert('Authentication library failed to load. Please refresh the page or check your internet connection.');
      return null;
    }
    
    await loadConfiguration();
    
    if (isValidClientId(config.clientId) && isValidTenant(config.tenantId)) {
      msalInstance = new msal.PublicClientApplication(buildMsalConfig());
      await msalInstance.initialize();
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

const GRAPH_SCOPES = ['Sites.Read.All', 'Sites.ReadWrite.All', 'User.Read.All', 'Mail.Send'];

// Guard to prevent concurrent MSAL interactions
let msalInteractionInProgress = false;

let graphCtx = { siteId: null, listId: null };
let REMOTE_ROWS = null; // set when Graph data loaded
let TIMELINE_FIELD_NAME = null; // Cache the actual internal field name for ResponseTimeline
const seedRows = [
  { id: 'ID1001', date: '2026-01-08', subject: 'Printer Setup', category: 'Administrative Support', task: 'IT Support', requested: 'Alice Johnson', assigned: 'Nick Torres', status: 'Closed', description: 'New printer needs to be configured in Room 204.', comment: '', timeline: [] },
  { id: 'ID1002', date: '2026-01-14', subject: 'Travel Authorization Request', category: 'Travel & Transportation', task: 'Submitting a travel authorization/voucher', requested: 'Bob Williams', assigned: 'Olivia Chen', status: 'In Progress', description: 'Travel auth needed for conference in Chicago, Feb 20–22.', comment: '', timeline: [] },
  { id: 'ID1003', date: '2026-01-22', subject: 'Laptop Replacement', category: 'Administrative Support', task: 'IT Support', requested: 'Carol Davis', assigned: 'Sam Patel', status: 'Open', description: 'Screen cracked, unable to work. Need urgent replacement.', comment: '', timeline: [] },
  { id: 'ID1004', date: '2026-02-03', subject: 'Q2 Budget Reallocation', category: 'Budget & Payroll', task: 'Budget formulation', requested: 'David Lee', assigned: 'Sam Patel', status: 'Open', description: 'Requesting $15k reallocation from training to equipment.', comment: '', timeline: [] },
  { id: 'ID1005', date: '2026-02-10', subject: 'New Employee Onboarding', category: 'Human Resources & Staffing', task: 'Onboarding/Offboarding/Contractors', requested: 'Emma Brown', assigned: 'Nick Torres', status: 'In Progress', description: 'New hire starting March 3. Need accounts, badge, and workstation.', comment: '', timeline: [] },
  { id: 'ID1006', date: '2026-02-18', subject: 'Interagency Agreement', category: 'Procurement & Acquisitions', task: 'Executing an interagency agreement', requested: 'Frank Harris', assigned: 'Olivia Chen', status: 'Closed', description: 'IAA with DOT for shared data services.', comment: 'Agreement executed and on file.', timeline: [] },
  { id: 'ID1007', date: '2026-03-01', subject: 'Employee Reimbursement', category: 'Financial Management', task: 'Requesting an employee reimbursement', requested: 'Grace Kim', assigned: 'Sam Patel', status: 'Open', description: 'Reimbursement for $320 office supplies purchased out-of-pocket.', comment: '', timeline: [] },
  { id: 'ID1008', date: '2026-03-07', subject: 'Transit Benefits Enrollment', category: 'Travel & Transportation', task: 'Transit Benefits', requested: 'Henry Scott', assigned: '', status: 'Open', description: 'New employee requesting transit benefit enrollment.', comment: '', timeline: [] },
  { id: 'ID1009', date: '2026-03-12', subject: 'Special Act Award Request', category: 'Human Resources & Staffing', task: 'Issuing special act awards for my staff', requested: 'Irene Walsh', assigned: 'Nick Torres', status: 'In Progress', description: 'Recognizing team for exceptional performance on Q1 deliverable.', comment: '', timeline: [] },
  { id: 'ID1010', date: '2026-03-20', subject: 'Micropurchase — Office Supplies', category: 'Procurement & Acquisitions', task: 'Executing a micropurchase (under $15k)', requested: 'James Park', assigned: 'Olivia Chen', status: 'Closed', description: 'Purchasing ergonomic chairs for 4 workstations, total $2,400.', comment: 'Purchase completed and delivered.', timeline: [] },
];

// Sorting state
let currentSortColumn = null;
let currentSortDirection = 'asc'; // 'asc' or 'desc'

// Sort comparison function
function compareValues(a, b, column, direction) {
  let valA = a[column] || '';
  let valB = b[column] || '';
  
  // Special handling for date column
  if (column === 'date') {
    valA = new Date(valA || '1900-01-01');
    valB = new Date(valB || '1900-01-01');
    return direction === 'asc' ? valA - valB : valB - valA;
  }
  
  // Special handling for ID column (extract numeric part)
  if (column === 'id') {
    const numA = parseInt(valA.replace(/\D/g, '')) || 0;
    const numB = parseInt(valB.replace(/\D/g, '')) || 0;
    return direction === 'asc' ? numA - numB : numB - numA;
  }
  
  // String comparison for other columns
  valA = String(valA).toLowerCase();
  valB = String(valB).toLowerCase();
  
  if (valA < valB) return direction === 'asc' ? -1 : 1;
  if (valA > valB) return direction === 'asc' ? 1 : -1;
  return 0;
}

// Apply sort to column
function setSortColumn(column) {
  if (currentSortColumn === column) {
    // Toggle direction if clicking same column
    currentSortDirection = currentSortDirection === 'asc' ? 'desc' : 'asc';
  } else {
    // New column: default to ascending
    currentSortColumn = column;
    currentSortDirection = 'asc';
  }
  updateSortIndicators();
  renderTable();
}

// Update sort indicator arrows in table headers
function updateSortIndicators() {
  const headers = document.querySelectorAll('th[data-column]');
  headers.forEach(header => {
    const column = header.dataset.column;
    const indicator = header.querySelector('.sort-indicator');
    if (!indicator) return;
    
    if (column === currentSortColumn) {
      indicator.textContent = currentSortDirection === 'asc' ? '▲' : '▼';
      indicator.style.opacity = '1';
    } else {
      indicator.textContent = '▲';
      indicator.style.opacity = '0.3';
    }
  });
}

function loadStoredRequests() {
  try {
    const stored = JSON.parse(localStorage.getItem(STORAGE_KEY) || '[]');
    return Array.isArray(stored) ? stored : [];
  } catch {
    return [];
  }
}

function saveStoredRequests(list) {
  try { localStorage.setItem(STORAGE_KEY, JSON.stringify(list)); } catch {}
}

function loadDeletedIds() {
  try {
    const ids = JSON.parse(localStorage.getItem(DELETED_KEY) || '[]');
    return Array.isArray(ids) ? ids : [];
  } catch {
    return [];
  }
}

function saveDeletedIds(list) {
  try { localStorage.setItem(DELETED_KEY, JSON.stringify(list)); } catch {}
}

function markDeleted(id) {
  const ids = loadDeletedIds();
  if (!ids.includes(id)) {
    ids.push(id);
    saveDeletedIds(ids);
  }
}

// MSAL / Graph helpers
async function msalLogin() {
  if (!msalInstance) {
    console.error('MSAL not available: missing or invalid config');
    return false;
  }
  
  // Prevent concurrent interactions
  if (msalInteractionInProgress) {
    console.warn('MSAL interaction already in progress, skipping login attempt');
    return false;
  }
  
  const accounts = msalInstance.getAllAccounts();
  if (accounts.length > 0) {
    console.log('User already signed in');
    return true;
  }

  try {
    console.log('No existing accounts, attempting login...');
    
    // Set interaction flag
    msalInteractionInProgress = true;
    
    // Try redirect first for better compatibility
    try {
      console.log('Trying redirect login...');
      await msalInstance.loginRedirect({ 
        scopes: GRAPH_SCOPES,
        prompt: 'select_account'
      });
      return true;
    } catch (redirectError) {
      console.warn('Redirect login failed, trying popup:', redirectError);
      
      // Fall back to popup if redirect fails
      console.log('Trying popup login...');
      await msalInstance.loginPopup({ 
        scopes: GRAPH_SCOPES,
        prompt: 'select_account'
      });
      console.log('Popup login successful');
      return true;
    }
  } catch (error) {
    console.error('Login failed:', error);
    if (error.errorCode !== 'user_cancelled') {
      alert('Login failed. Please refresh the page and try again.');
    }
    return false;
  } finally {
    // Clear interaction flag
    msalInteractionInProgress = false;
  }
}

async function acquireToken() {
  if (!msalInstance) throw new Error('MSAL not available: missing or invalid config');
  const account = msalInstance.getAllAccounts()[0];
  if (!account) throw new Error('No account');
  
  // Check if another interaction is in progress
  if (msalInteractionInProgress) {
    throw new Error('Another MSAL interaction is in progress');
  }
  
  try {
    const res = await msalInstance.acquireTokenSilent({ scopes: GRAPH_SCOPES, account });
    return res.accessToken;
  } catch (e) {
    // Only attempt popup if no other interaction is in progress
    if (msalInteractionInProgress) {
      throw new Error('Cannot acquire token: another interaction is in progress');
    }
    
    msalInteractionInProgress = true;
    try {
      const res = await msalInstance.acquireTokenPopup({ scopes: GRAPH_SCOPES });
      return res.accessToken;
    } finally {
      msalInteractionInProgress = false;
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
      'Authorization': `Bearer ${token}`, 
      'Content-Type': 'application/json' 
    }, 
    body: JSON.stringify(body) 
  });
  if (!r.ok) {
    const errorText = await r.text();
    console.error('GraphPost failed:', r.status, errorText);
    throw new Error(`${r.status}: ${errorText}`);
  }
  
  // Check if response has content before parsing JSON
  const contentType = r.headers.get('content-type');
  const contentLength = r.headers.get('content-length');
  
  // If no content or content-length is 0, return success without parsing
  if (contentLength === '0' || r.status === 202 || r.status === 204) {
    return { success: true };
  }
  
  // Only parse JSON if content-type indicates JSON
  if (contentType && contentType.includes('application/json')) {
    const text = await r.text();
    return text ? JSON.parse(text) : { success: true };
  }
  
  return { success: true };
}

async function graphPatch(url, token, body) {
  const r = await fetch(url, { 
    method: 'PATCH', 
    headers: { 
      'Authorization': `Bearer ${token}`, 
      'Content-Type': 'application/json' 
    }, 
    body: JSON.stringify(body) 
  });
  if (!r.ok) {
    const errorText = await r.text();
    console.error('GraphPatch failed:', r.status, errorText);
    throw new Error(`${r.status}: ${errorText}`);
  }
  return r.json();
}

async function graphDelete(url, token) {
  const r = await fetch(url, { method: 'DELETE', headers: { Authorization: `Bearer ${token}` } });
  if (!r.ok) {
    const errorText = await r.text();
    console.error('GraphDelete failed:', r.status, errorText);
    throw new Error(`${r.status}: ${errorText}`);
  }
  return true;
}

async function resolveSiteAndList(token) {
  graphCtx.siteId = config.siteId;
  graphCtx.listId = config.listId;
  if (!graphCtx.siteId || !graphCtx.listId) throw new Error('Missing siteId/listId in config');
  
  // Discover the internal field name for Response Timeline (only once)
  if (!TIMELINE_FIELD_NAME) {
    try {
      const columnsUrl = `https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/columns`;
      const columnsResult = await graphGet(columnsUrl, token);
      if (columnsResult.value) {
        const tlCol = columnsResult.value.find(c => 
          c.displayName === 'Response Timeline' || 
          c.displayName === 'ResponseTimeline' ||
          c.name === 'ResponseTimeline' ||
          c.name === 'Response_x0020_Timeline'
        );
        if (tlCol) {
          TIMELINE_FIELD_NAME = tlCol.name;
          console.log(`Discovered ResponseTimeline column:`, {
            name: tlCol.name,
            displayName: tlCol.displayName,
            readOnly: tlCol.readOnly,
            type: tlCol.text ? 'text' : tlCol.note ? 'note' : 'other',
            columnDetails: JSON.stringify(tlCol)
          });
        } else {
          console.warn('Response Timeline column not found. Available columns:', 
            columnsResult.value.map(c => `${c.displayName} (${c.name})`).join(', '));
        }
      }
    } catch (err) {
      console.warn('Could not discover list columns:', err.message);
    }
  }
  
  return graphCtx;
}

// Helper function to find user email by display name
async function findUserEmailByDisplayName(displayName, token) {
  if (!displayName || !displayName.trim()) {
    console.warn('No display name provided for email lookup');
    return null;
  }
  
  try {
    // Search for user by display name
    const searchUrl = `https://graph.microsoft.com/v1.0/users?$filter=displayName eq '${encodeURIComponent(displayName)}'&$select=mail,userPrincipalName`;
    const response = await graphGet(searchUrl, token);
    
    if (response.value && response.value.length > 0) {
      const user = response.value[0];
      return user.mail || user.userPrincipalName;
    }
    
    console.warn(`No email found for user: ${displayName}`);
    return null;
  } catch (error) {
    console.error('Error finding user email:', error);
    return null;
  }
}

// Send email notification to requestor
async function sendRequestorNotificationEmail(requestData, adminName, adminResponse, token) {
  try {
    const requestorEmail = await findUserEmailByDisplayName(requestData.requested, token);
    
    if (!requestorEmail) {
      console.warn('Could not find requestor email, skipping notification');
      return false;
    }
    
    const emailBody = {
      message: {
        subject: 'Service Request Assignment Update',
        body: {
          contentType: 'HTML',
          content: `
            <html>
              <body style="font-family: Arial, sans-serif; line-height: 1.6; color: #333;">
                <p>Hello,</p>
                
                <p>Thank you for your recent service request. Below is an update regarding its status:</p>
                
                <div style="background-color: #f5f5f5; padding: 15px; border-left: 4px solid #4A90E2; margin: 20px 0;">
                  <p style="margin: 5px 0;"><strong>ID#:</strong> ${escapeHtml(requestData.id)}</p>
                  <p style="margin: 5px 0;"><strong>Title:</strong> ${escapeHtml(requestData.subject)}</p>
                  <p style="margin: 5px 0;"><strong>Response By:</strong> ${escapeHtml(adminName)}</p>
                  <p style="margin: 5px 0;"><strong>Response:</strong> ${escapeHtml(adminResponse)}</p>
                </div>
                
                <div style="text-align: left; margin: 30px 0;">
                  <a href="${window.location.origin}/html/requests.html" style="display: inline-block; padding: 12px 24px; background-color: #4A90E2; color: #ffffff; text-decoration: none; border-radius: 5px; font-weight: 600; font-size: 14px;">View Request Details</a>
                </div>
                
                <p>Your request has been reviewed and is now being assigned to a specialist for further evaluation. They will examine the details and follow up with you shortly regarding next steps.</p>
                
                <p>We appreciate your patience and will continue to keep you informed as the process moves forward.</p>
                
                <p>Best regards,<br/>${escapeHtml(adminName)}</p>
              </body>
            </html>
          `
        },
        toRecipients: [
          {
            emailAddress: {
              address: requestorEmail
            }
          }
        ]
      },
      saveToSentItems: true
    };
    
    await graphPost('https://graph.microsoft.com/v1.0/me/sendMail', token, emailBody);
    console.log(`Email sent successfully to requestor: ${requestorEmail}`);
    return true;
    
  } catch (error) {
    console.error('Failed to send requestor notification email:', error);
    return false;
  }
}

// Send email notification to assignee
async function sendAssigneeNotificationEmail(requestData, assigneeName, adminResponse, token) {
  try {
    const assigneeEmail = await findUserEmailByDisplayName(assigneeName, token);
    
    if (!assigneeEmail) {
      console.warn('Could not find assignee email, skipping notification');
      return false;
    }
    
    // Build application link to the request details page
    const appLink = `${window.location.origin}/html/requests.html`;
    
    const emailBody = {
      message: {
        subject: `New Service Request Assigned to You — ${escapeHtml(requestData.id)}`,
        body: {
          contentType: 'HTML',
          content: `
            <html>
              <body style="font-family: Arial, sans-serif; line-height: 1.6; color: #333;">
                <p>Hi ${escapeHtml(assigneeName)},</p>
                
                <p>You've been assigned a new service request, and we appreciate your support in taking this one on. Here's a quick snapshot of what you'll be working with:</p>
                
                <div style="background-color: #f0f9ff; padding: 15px; border-left: 4px solid #22c55e; margin: 20px 0;">
                  <p style="margin: 5px 0;"><strong>Request ID:</strong> ${escapeHtml(requestData.id)}</p>
                  <p style="margin: 5px 0;"><strong>Submitted:</strong> ${escapeHtml(requestData.date)}</p>
                  <p style="margin: 5px 0;"><strong>Requested By:</strong> ${escapeHtml(requestData.requested)}</p>
                  <p style="margin: 5px 0;"><strong>Response:</strong> ${escapeHtml(adminResponse)}</p>
                </div>
                
                <div style="text-align: left; margin: 30px 0;">
                  <a href="${appLink}" style="display: inline-block; padding: 12px 24px; background-color: #4A90E2; color: #ffffff; text-decoration: none; border-radius: 5px; font-weight: 600; font-size: 14px;">View Request Details</a>
                </div>
                
                <p>When you get a chance, please review the details and begin the next steps as appropriate. If anything looks unclear or you need additional information, just let us know — we're always happy to help.</p>
                
                <p>Thanks for your attention and teamwork. It really keeps things moving smoothly.</p>
              </body>
            </html>
          `
        },
        toRecipients: [
          {
            emailAddress: {
              address: assigneeEmail
            }
          }
        ]
      },
      saveToSentItems: true
    };
    
    await graphPost('https://graph.microsoft.com/v1.0/me/sendMail', token, emailBody);
    console.log(`Email sent successfully to assignee: ${assigneeEmail}`);
    return true;
    
  } catch (error) {
    console.error('Failed to send assignee notification email:', error);
    return false;
  }
}

// Get user's manager email
async function getUserManagerEmail(userDisplayName, token) {
  if (!userDisplayName || !userDisplayName.trim()) {
    console.warn('No display name provided for manager lookup');
    return null;
  }
  
  try {
    // First, find the user by display name
    const userSearchUrl = `https://graph.microsoft.com/v1.0/users?$filter=displayName eq '${encodeURIComponent(userDisplayName)}'&$select=id`;
    const userResponse = await graphGet(userSearchUrl, token);
    
    if (userResponse.value && userResponse.value.length > 0) {
      const userId = userResponse.value[0].id;
      
      // Get the user's manager
      const managerUrl = `https://graph.microsoft.com/v1.0/users/${userId}/manager?$select=mail,userPrincipalName`;
      const managerResponse = await graphGet(managerUrl, token);
      
      if (managerResponse) {
        return managerResponse.mail || managerResponse.userPrincipalName;
      }
    }
    
    console.warn(`No manager found for user: ${userDisplayName}`);
    return null;
  } catch (error) {
    console.error('Error finding user manager:', error);
    return null;
  }
}

// Send completion notification email to requestor with CC to assignee and their manager
async function sendCompletionNotificationEmail(requestData, assigneeName, responseText, token) {
  try {
    const requestorEmail = await findUserEmailByDisplayName(requestData.requested, token);
    
    if (!requestorEmail) {
      console.warn('Could not find requestor email, skipping completion notification');
      return false;
    }
    
    // Get assignee and manager emails for CC
    const ccRecipients = [];
    
    if (assigneeName && assigneeName.trim()) {
      const assigneeEmail = await findUserEmailByDisplayName(assigneeName, token);
      if (assigneeEmail) {
        ccRecipients.push({
          emailAddress: {
            address: assigneeEmail
          }
        });
        
        // Get assignee's manager
        const managerEmail = await getUserManagerEmail(assigneeName, token);
        if (managerEmail) {
          ccRecipients.push({
            emailAddress: {
              address: managerEmail
            }
          });
        }
      }
    }
    
    const appLink = `${window.location.origin}/html/requests.html`;
    const completedDate = new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
    
    // Build response line if there's a response
    let responseLine = '';
    if (responseText && responseText.trim()) {
      responseLine = `<p style="margin: 5px 0;"><strong>Response:</strong> ${escapeHtml(responseText)}</p>`;
    }
    
    const emailBody = {
      message: {
        subject: `Your Service Request #${escapeHtml(requestData.id)} Is Complete`,
        body: {
          contentType: 'HTML',
          content: `
            <html>
              <body style="font-family: Arial, sans-serif; line-height: 1.6; color: #333;">
                <p>Hello ${escapeHtml(requestData.requested)},</p>
                
                <p>Good news — your service request has been completed.</p>
                
                <p>Here are the details for your reference:</p>
                
                <div style="background-color: #f0f9ff; padding: 15px; border-left: 4px solid #22c55e; margin: 20px 0;">
                  <p style="margin: 5px 0;"><strong>Request ID:</strong> ${escapeHtml(requestData.id)}</p>
                  <p style="margin: 5px 0;"><strong>Completed On:</strong> ${completedDate}</p>
                  <p style="margin: 5px 0;"><strong>Submitted By:</strong> ${escapeHtml(requestData.requested)}</p>
                  ${responseLine}
                </div>
                
                <div style="text-align: left; margin: 30px 0;">
                  <a href="${appLink}" style="display: inline-block; padding: 12px 24px; background-color: #4A90E2; color: #ffffff; text-decoration: none; border-radius: 5px; font-weight: 600; font-size: 14px;">View Request</a>
                </div>
                
                <p>If you have any questions or if something still needs attention, feel free to reach out. We're always here to help.</p>
                
                <p>Thank you for using our service request system.</p>
              </body>
            </html>
          `
        },
        toRecipients: [
          {
            emailAddress: {
              address: requestorEmail
            }
          }
        ],
        ccRecipients: ccRecipients
      },
      saveToSentItems: true
    };
    
    await graphPost('https://graph.microsoft.com/v1.0/me/sendMail', token, emailBody);
    console.log(`Completion email sent successfully to requestor: ${requestorEmail}`);
    if (ccRecipients.length > 0) {
      console.log(`CC'd ${ccRecipients.length} recipient(s)`);
    }
    return true;
    
  } catch (error) {
    console.error('Failed to send completion notification email:', error);
    return false;
  }
}

function mapItemToRow(item) {
  // Add safety checks to prevent null reference errors
  if (!item) {
    console.warn('mapItemToRow: item is null or undefined');
    return null;
  }
  
  const f = item.fields || {};
  
  // Parse timeline from Response Timeline field (JSON format)
  // Try multiple possible internal field names
  let timeline = [];
  const timelineRaw = f.ResponseTimeline || f.Response_x0020_Timeline || (TIMELINE_FIELD_NAME ? f[TIMELINE_FIELD_NAME] : null);
  if (timelineRaw) {
    try {
      timeline = JSON.parse(timelineRaw);
    } catch (e) {
      console.warn('Failed to parse response timeline:', e);
    }
  }
  
  return {
    spItemId: item.id || '',
    // Use SharePoint's built-in ID if custom ID# field doesn't exist
    id: f["ID_x0023_"] ? `ID${f["ID_x0023_"]}` : `ID${item.id || Math.floor(1000 + Math.random() * 9000)}`,
    date: f.Date || '',
    subject: f.Title || '',
    category: f.Category || '',
    task: f.Task || '',
    requested: f.SubmittedBy || f.Requested || '',
    assigned: f.AssignTo || f.Assigned || '',
    status: f.Status || '',
    description: f.Description || '',
    comment: f.Response || f.Comment || '',
    timeline: timeline
  };
}

async function loadRowsFromGraph() {
  // Don't attempt to load if configuration is invalid
  if (!isConfigurationValid()) {
    console.log('Configuration invalid - not attempting to load from SharePoint');
    REMOTE_ROWS = [];
    return REMOTE_ROWS;
  }
  
  if (!msalInstance) {
    console.log('MSAL not initialized');
    REMOTE_ROWS = [];
    return REMOTE_ROWS;
  }
  
  try {
    const token = await acquireToken();
    await resolveSiteAndList(token);
    const res = await graphGet(`https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items?$expand=fields`, token);
    const items = Array.isArray(res.value) ? res.value : [];
    console.log(`Loaded ${items.length} items from SharePoint`);
    REMOTE_ROWS = items.map(mapItemToRow).filter(row => row !== null); // Filter out null results
    console.log(`Processed ${REMOTE_ROWS.length} valid rows from SharePoint`);
    return REMOTE_ROWS;
  } catch (e) {
    console.warn('Graph load failed', e);
    REMOTE_ROWS = [];
    return REMOTE_ROWS;
  }
}

function upsertRequest(updated) {
  const list = loadStoredRequests();
  const idx = list.findIndex(r => r.id === updated.id);
  if (idx >= 0) list[idx] = { ...list[idx], ...updated };
  else list.push(updated);
  saveStoredRequests(list);
}

const tbody = document.getElementById('table-body');
const fRequested = document.getElementById('filter-requested');
const fAssigned = document.getElementById('filter-assigned');
const fStatus = document.getElementById('filter-status');

// Populate filter dropdowns with actual user data
function populateFilterDropdowns() {
  const allUsers = new Set();
  
  // Collect all unique users from both submitted by and assigned to fields
  for (const row of allRows()) {
    if (row.requested && row.requested.trim()) {
      allUsers.add(row.requested.trim());
    }
    if (row.assigned && row.assigned.trim()) {
      allUsers.add(row.assigned.trim());
    }
  }
  
  // Convert to sorted array
  const userList = Array.from(allUsers).sort();
  
  // Update Submitted By filter
  const currentRequestedValue = fRequested.value;
  fRequested.innerHTML = '<option value="">All</option>';
  userList.forEach(user => {
    const option = document.createElement('option');
    option.value = user;
    option.textContent = user;
    if (user === currentRequestedValue) option.selected = true;
    fRequested.appendChild(option);
  });
  
  // Update Assigned To filter with the same user list
  const currentAssignedValue = fAssigned.value;
  fAssigned.innerHTML = '<option value="">All</option>';
  userList.forEach(user => {
    const option = document.createElement('option');
    option.value = user;
    option.textContent = user;
    if (user === currentAssignedValue) option.selected = true;
    fAssigned.appendChild(option);
  });
}

function allRows() {
  // If demo mode is enabled, return demo seed rows
  if (localStorage.getItem('demoMode') === 'true') {
    return seedRows.map(r => ({ ...r }));
  }
  
  // If configuration is invalid, return only localStorage data
  if (!isConfigurationValid()) {
    console.log('Configuration invalid - returning localStorage data only');
    return loadStoredRequests();
  }
  
  // If we have remote data from SharePoint, use it as the source of truth
  if (Array.isArray(REMOTE_ROWS) && REMOTE_ROWS.length > 0) {
    console.log('Using SharePoint data:', REMOTE_ROWS.length, 'items');
    return REMOTE_ROWS;
  }
  
  // If no remote data loaded yet, use localStorage as temporary fallback
  console.log('No SharePoint data available yet - using localStorage temporarily');
  return loadStoredRequests();
}

function renderTable() {
  // Check configuration and show/hide warning (hidden when demo mode is active)
  const configWarning = document.getElementById('config-warning');
  const isDemo = localStorage.getItem('demoMode') === 'true';
  if (!isDemo && !isConfigurationValid()) {
    if (configWarning) configWarning.classList.remove('hidden');
  } else {
    if (configWarning) configWarning.classList.add('hidden');
  }
  
  // Update filter dropdowns with current data
  populateFilterDropdowns();
  
  const req = fRequested.value;
  const asg = fAssigned.value;
  const sts = fStatus.value;
  let filtered = allRows().filter(r =>
    (!req || r.requested === req) &&
    (!asg || r.assigned === asg) &&
    (!sts || r.status === sts)
  );
  
  // Apply sorting if a column is selected
  if (currentSortColumn) {
    filtered.sort((a, b) => compareValues(a, b, currentSortColumn, currentSortDirection));
  }
  
  tbody.innerHTML = '';
  if (filtered.length === 0) {
    const tr = document.createElement('tr');
    tr.innerHTML = `<td colspan="6" class="px-4 py-6 text-center text-sm text-gray-500">No results</td>`;
    tbody.appendChild(tr);
    return;
  }
  for (const r of filtered) {
    const tr = document.createElement('tr');
    tr.className = 'odd:bg-white even:bg-gray-50 cursor-pointer hover:bg-gray-100';
    tr.dataset.id = r.id;
    tr.innerHTML = `
      <td class="px-4 py-2 text-sm text-gray-900 border-t border-gray-200">${escapeHtml(r.id)}</td>
      <td class="px-4 py-2 text-sm text-gray-900 border-t border-gray-200">${escapeHtml(r.date)}</td>
      <td class="px-4 py-2 text-sm text-gray-900 border-t border-gray-200">${escapeHtml(r.subject)}</td>
      <td class="px-4 py-2 text-sm text-gray-900 border-t border-gray-200">${escapeHtml(r.requested)}</td>
      <td class="px-4 py-2 text-sm text-gray-900 border-t border-gray-200">${escapeHtml(r.assigned)}</td>
      <td class="px-4 py-2 text-sm border-t border-gray-200">
        <span class="inline-flex items-center rounded-full px-2 py-0.5 text-xs font-medium 
          ${r.status === 'New' ? 'bg-blue-50 text-blue-700 ring-1 ring-inset ring-blue-200' : ''}
          ${r.status === 'Pending' ? 'bg-amber-50 text-amber-700 ring-1 ring-inset ring-amber-200' : ''}
          ${r.status === 'Complete' ? 'bg-green-50 text-green-700 ring-1 ring-inset ring-green-200' : ''}
          ${r.status === 'Completed' ? 'bg-green-50 text-green-700 ring-1 ring-inset ring-green-200' : ''}
        ">${escapeHtml(r.status || '')}</span>
      </td>
    `;
    tbody.appendChild(tr);
  }
}

fRequested.addEventListener('change', renderTable);
fAssigned.addEventListener('change', renderTable);
fStatus.addEventListener('change', renderTable);

// Row click -> details modal
tbody.addEventListener('click', (e) => {
  const tr = e.target.closest('tr[data-id]');
  if (!tr) return;
  const id = tr.dataset.id;
  const row = allRows().find(r => r.id === id);
  if (row) openDetails(row);
});

// Initial render (attempt Graph, fallback to local)
async function initData() {
  try {
    // Check configuration first
    if (!isConfigurationValid()) {
      console.log('SharePoint configuration invalid - showing localStorage data');
      renderTable();
      return;
    }
    
    if (msalInstance) {
      // Check if user is already signed in
      const accounts = msalInstance.getAllAccounts();
      if (accounts.length > 0) {
        console.log('User already authenticated, loading data directly...');
        await loadRowsFromGraph();
      } else {
        // Only attempt login if not already signed in
        console.log('User not authenticated, attempting login...');
        const ok = await msalLogin();
        if (ok) {
          await loadRowsFromGraph();
        }
      }
    }
  } catch (e) { 
    console.warn('Graph init failed', e); 
  }
  renderTable();
  
  // Update auth state to set up proper button handlers
  await updateAuthState();
}

// Reload data when page becomes visible (user navigates back)
document.addEventListener('visibilitychange', async () => {
  if (!document.hidden && isConfigurationValid() && !msalInteractionInProgress) {
    console.log('Page became visible - auto-reloading data');
    try {
      await loadRowsFromGraph();
      renderTable();
    } catch (err) {
      console.error('Auto-reload failed:', err);
    }
  }
});

// Auto-refresh data every 30 seconds if page is visible
let autoRefreshInterval = setInterval(async () => {
  if (!document.hidden && isConfigurationValid() && !msalInteractionInProgress) {
    try {
      await loadRowsFromGraph();
      renderTable();
    } catch (err) {
      console.error('Auto-refresh failed:', err);
    }
  }
}, 30000); // 30 seconds

// Cleanup interval when page is unloaded
window.addEventListener('beforeunload', () => {
  if (autoRefreshInterval) {
    clearInterval(autoRefreshInterval);
  }
});

// Listen for storage changes (new items added from index page)
window.addEventListener('storage', async (e) => {
  if (e.key === STORAGE_KEY && !msalInteractionInProgress) {
    try {
      await loadRowsFromGraph();
      renderTable();
    } catch (err) {
      console.error('Reload after storage change failed:', err);
      // Fallback to rendering current data
      renderTable();
    }
  }
});

// Listen for custom SharePoint update events
window.addEventListener('sharepointDataUpdated', async (e) => {
  if (!msalInteractionInProgress) {
    try {
      await loadRowsFromGraph();
      renderTable();
    } catch (err) {
      console.error('Failed to reload after SharePoint update:', err);
    }
  }
});

// Note: initData() is now called in DOMContentLoaded after MSAL initialization

// Sidebar active: highlight icon and text on active item
(function enableActiveFillColor(){
  const sidebar = document.querySelector('aside nav');
  if (!sidebar) return;
  const items = Array.from(sidebar.querySelectorAll('a'));

  function setActive(el, active) {
    if (!el) return;
    const icon = el.querySelector('svg');
    const label = el.querySelector('span');
    if (active) {
      el.classList.add('text-white','bg-blue-600');
      el.classList.remove('text-gray-900','hover:bg-gray-100');
      if (icon) icon.classList.add('text-white');
      if (label) label.classList.add('text-white');
    } else {
      el.classList.remove('text-white','bg-blue-600');
      el.classList.add('text-gray-900','hover:bg-gray-100');
      if (icon) icon.classList.remove('text-white');
      if (label) label.classList.remove('text-white');
    }
  }

  function updateByPath() {
    const path = (location.pathname || '').toLowerCase();
    items.forEach(i => setActive(i, false));
    if (path.endsWith('index.html')) {
      const home = sidebar.querySelector('a[href="index.html"]');
      setActive(home, true);
    } else if (path.endsWith('admin.html') || path.endsWith('/admin')) {
      const admin = sidebar.querySelector('a[href="admin.html"]');
      setActive(admin, true);
    } else if (path.endsWith('dashboard.html')) {
      const dash = sidebar.querySelector('a[href="dashboard.html"]');
      setActive(dash, true);
    }
  }

  // Initial state
  updateByPath();
})();

// Details modal helpers
function qs(id) { return document.getElementById(id); }

// Function to render response timeline
function renderTimeline(timeline) {
  const timelineContainer = qs('response-timeline');
  
  if (!timeline || timeline.length === 0) {
    timelineContainer.innerHTML = '<div class="text-sm text-gray-500 italic">No responses yet</div>';
    return;
  }
  
  timelineContainer.innerHTML = timeline.map(entry => {
    const dateTime = new Date(entry.timestamp);
    const formattedDate = dateTime.toLocaleDateString('en-US');
    const formattedTime = dateTime.toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit' });
    
    return `
      <div class="border-l-2 border-blue-200 pl-4 pb-3 mb-3 last:mb-0">
        <div class="flex justify-between items-start mb-1">
          <span class="text-sm font-medium text-gray-900">${escapeHtml(entry.user)}</span>
          <span class="text-xs text-gray-500">${escapeHtml(formattedDate)} at ${escapeHtml(formattedTime)}</span>
        </div>
        <div class="text-sm text-gray-700 whitespace-pre-wrap">${escapeHtml(entry.response)}</div>
      </div>
    `;
  }).join('');
}

function openDetails(row) {
  qs('detail-id').textContent = row.id;
  qs('detail-date').textContent = row.date || '';
  qs('detail-subject').textContent = row.subject || '';
  qs('detail-category').textContent = row.category || 'N/A';
  qs('detail-task').textContent = row.task || 'N/A';
  qs('detail-requested').textContent = row.requested || '';
  qs('detail-status').textContent = row.status || '';
  qs('detail-desc').textContent = row.description || '';
  
  // Handle the autocomplete input for assigned user
  const assignedInput = qs('detail-assigned');
  assignedInput.value = row.assigned || '';
  if (userAutocomplete) {
    userAutocomplete.selectedUser = row.assigned ? { displayName: row.assigned } : null;
  }
  
  qs('detail-comment').value = '';
  
  // Render response timeline
  renderTimeline(row.timeline || []);

  qs('detail-save').onclick = async () => {
    const responseText = qs('detail-comment').value.trim();
    const assignedUser = userAutocomplete ? userAutocomplete.getValue() : qs('detail-assigned').value;
    
    // Get current user info
    let currentUser = 'Admin';
    if (msalInstance) {
      const accounts = msalInstance.getAllAccounts();
      if (accounts.length > 0) {
        currentUser = accounts[0].name || accounts[0].username;
      }
    }
    
    // Create new timeline entry if response is provided
    let updatedTimeline = [...(row.timeline || [])];
    if (responseText) {
      const newEntry = {
        timestamp: new Date().toISOString(),
        user: currentUser,
        response: responseText
      };
      updatedTimeline.push(newEntry);
    }
    
    const updated = {
      ...row,
      assigned: assignedUser,
      status: 'Pending', // Update status to Pending when saving
      timeline: updatedTimeline
    };
    
    if (row.spItemId && msalInstance) {
      try {
        const token = await acquireToken();
        await resolveSiteAndList(token);
        
        // Send email notification to requestor first if there's a response
        if (responseText) {
          try {
            await sendRequestorNotificationEmail(
              updated,
              currentUser,
              responseText,
              token
            );
            console.log('Email sent successfully to requestor');
          } catch (emailError) {
            console.error('Requestor email notification failed:', emailError);
            // Continue even if email fails
          }
        }
        
        // Send email notification to assignee if someone is being assigned
        if (updated.assigned && updated.assigned.trim() && responseText) {
          try {
            await sendAssigneeNotificationEmail(
              updated,
              updated.assigned,
              responseText,
              token
            );
            console.log('Email sent successfully to assignee');
          } catch (emailError) {
            console.error('Assignee email notification failed:', emailError);
            // Continue even if email fails
          }
        }
        
        // Now try to update SharePoint
        const updateFields = {};
        
        // AssignTo is a text field - use the display name directly
        if (updated.assigned && updated.assigned.trim()) {
          updateFields.AssignTo = updated.assigned.trim();
        }
        
        // Only update status if we're actually making a change
        if (responseText || (updated.assigned && updated.assigned.trim())) {
          updateFields.Status = 'Pending';
        }
        
        // Update Response field if there's a new response
        if (responseText) {
          updateFields.Response = responseText;
        }
        
        // Include ResponseTimeline in the main PATCH
        if (responseText && updatedTimeline.length > 0 && TIMELINE_FIELD_NAME) {
          updateFields[TIMELINE_FIELD_NAME] = JSON.stringify(updatedTimeline);
        }
        
        console.log('Updating SharePoint with fields:', updateFields);
        
        try {
          await graphPatch(`https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items/${row.spItemId}/fields`, token, updateFields);
          console.log('SharePoint update successful (with timeline)');
        } catch (patchError) {
          // If the combined update fails, retry without ResponseTimeline
          console.warn('PATCH with timeline failed, retrying without ResponseTimeline:', patchError.message);
          if (TIMELINE_FIELD_NAME) {
            delete updateFields[TIMELINE_FIELD_NAME];
          }
          await graphPatch(`https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items/${row.spItemId}/fields`, token, updateFields);
          console.log('SharePoint update successful (without timeline)');
        }
        
        // Refresh
        await loadRowsFromGraph();
      } catch (e) {
        console.error('Graph update failed:', e);
        console.warn('Falling back to local storage');
        upsertRequest(updated);
      }
    } else {
      upsertRequest(updated);
    }
    closeDetails();
    renderTable();
  };
  
  // Mark As Complete button functionality
  qs('detail-complete').onclick = async () => {
    const responseText = qs('detail-comment').value.trim();
    const assignedUser = userAutocomplete ? userAutocomplete.getValue() : qs('detail-assigned').value;
    
    console.log('Mark As Complete clicked - Response text:', responseText);
    
    // Get current user info
    let currentUser = 'Admin';
    if (msalInstance) {
      const accounts = msalInstance.getAllAccounts();
      if (accounts.length > 0) {
        currentUser = accounts[0].name || accounts[0].username;
      }
    }
    
    // Add response to timeline if provided
    let updatedTimeline = [...(row.timeline || [])];
    if (responseText) {
      const responseEntry = {
        timestamp: new Date().toISOString(),
        user: currentUser,
        response: responseText
      };
      updatedTimeline.push(responseEntry);
      console.log('Added response entry to timeline:', responseEntry);
    } else {
      console.log('No response text provided, skipping timeline entry');
    }
    
    console.log('Total timeline entries:', updatedTimeline.length);
    
    const updated = {
      ...row,
      assigned: assignedUser,
      status: 'Complete',
      timeline: updatedTimeline
    };
    
    if (row.spItemId && msalInstance) {
      try {
        const token = await acquireToken();
        await resolveSiteAndList(token);
        
        // Send completion notification email to requestor with CC to assignee and manager
        try {
          await sendCompletionNotificationEmail(
            updated,
            updated.assigned,
            responseText,
            token
          );
          console.log('Completion email sent successfully');
        } catch (emailError) {
          console.error('Completion email notification failed:', emailError);
          // Continue even if email fails
        }
        
        const updateFields = {
          AssignTo: updated.assigned,
          Status: 'Complete',
          Response: responseText || 'Request marked as complete.'
        };
        
        // Include ResponseTimeline
        if (TIMELINE_FIELD_NAME) {
          updateFields[TIMELINE_FIELD_NAME] = JSON.stringify(updatedTimeline);
        }
        
        try {
          await graphPatch(`https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items/${row.spItemId}/fields`, token, updateFields);
          console.log('Complete update successful (with timeline)');
        } catch (patchError) {
          // Retry without timeline if it fails
          console.warn('Complete PATCH with timeline failed, retrying without:', patchError.message);
          if (TIMELINE_FIELD_NAME) {
            delete updateFields[TIMELINE_FIELD_NAME];
          }
          await graphPatch(`https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items/${row.spItemId}/fields`, token, updateFields);
          console.log('Complete update successful (without timeline)');
        }
        
        // Refresh
        await loadRowsFromGraph();
      } catch (e) {
        console.warn('Graph update failed, falling back', e);
        upsertRequest(updated);
      }
    } else {
      upsertRequest(updated);
    }
    closeDetails();
    renderTable();
  };
  
  qs('detail-delete').onclick = async () => {
    const ok = confirm(`Delete request ${row.id}? This cannot be undone.`);
    if (!ok) return;
    if (row.spItemId && msalInstance) {
      try {
        const token = await acquireToken();
        await resolveSiteAndList(token);
        await graphDelete(`https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items/${row.spItemId}`, token);
        await loadRowsFromGraph();
      } catch (e) {
        console.warn('Graph delete failed, falling back', e);
        deleteRequestById(row.id);
      }
    } else {
      deleteRequestById(row.id);
    }
    closeDetails();
    renderTable();
  };
  qs('detail-cancel').onclick = closeDetails;
  qs('detail-overlay').classList.remove('hidden');
}

function closeDetails() {
  qs('detail-overlay').classList.add('hidden');
}

function deleteRequestById(id) {
  const original = loadStoredRequests();
  const foundInStored = original.some(r => r.id === id);
  const updated = original.filter(r => r.id !== id);
  saveStoredRequests(updated);
  if (!foundInStored) {
    markDeleted(id);
  }
}

// Office 365 User Autocomplete Class
class UserAutocomplete {
  constructor(inputElement) {
    this.input = inputElement;
    this.container = inputElement.parentElement;
    this.dropdown = this.container.querySelector('.autocomplete-dropdown');
    this.users = [];
    this.filteredUsers = [];
    this.selectedIndex = -1;
    this.debounceTimer = null;
    this.selectedUser = null;
    
    this.init();
  }

  init() {
    this.attachEventListeners();
  }

  attachEventListeners() {
    this.input.addEventListener('input', (e) => this.handleInput(e));
    this.input.addEventListener('keydown', (e) => this.handleKeydown(e));
    this.input.addEventListener('focus', (e) => this.handleFocus(e));
    document.addEventListener('click', (e) => this.handleDocumentClick(e));
  }

  handleInput(e) {
    const query = e.target.value.trim();
    
    // Reset selected user when typing
    this.selectedUser = null;
    
    if (query.length < 2) {
      this.hideDropdown();
      return;
    }

    // Debounce the search
    clearTimeout(this.debounceTimer);
    this.debounceTimer = setTimeout(() => {
      this.searchUsers(query);
    }, 300);
  }

  handleKeydown(e) {
    if (!this.dropdown.classList.contains('hidden')) {
      switch (e.key) {
        case 'ArrowDown':
          e.preventDefault();
          this.selectNext();
          break;
        case 'ArrowUp':
          e.preventDefault();
          this.selectPrevious();
          break;
        case 'Enter':
          e.preventDefault();
          this.selectUser();
          break;
        case 'Escape':
          this.hideDropdown();
          break;
      }
    }
  }

  handleFocus(e) {
    if (this.filteredUsers.length > 0) {
      this.showDropdown();
    }
  }

  handleDocumentClick(e) {
    if (!this.container.contains(e.target)) {
      this.hideDropdown();
    }
  }

  async searchUsers(query) {
    try {
      if (!msalInstance) {
        console.warn('MSAL not available for user search');
        this.showFallbackOptions(query);
        return;
      }

      const accounts = msalInstance.getAllAccounts();
      if (accounts.length === 0) {
        console.warn('No authenticated account for user search');
        this.showFallbackOptions(query);
        return;
      }

      const accessTokenRequest = {
        scopes: ['User.Read.All'],
        account: accounts[0]
      };

      const response = await msalInstance.acquireTokenSilent(accessTokenRequest);
      const accessToken = response.accessToken;

      const graphResponse = await fetch(
        `https://graph.microsoft.com/v1.0/users?$filter=startswith(displayName,'${query}') or startswith(givenName,'${query}') or startswith(surname,'${query}') or startswith(mail,'${query}')&$select=id,displayName,mail&$top=10`,
        {
          headers: {
            'Authorization': `Bearer ${accessToken}`,
            'Content-Type': 'application/json'
          }
        }
      );

      if (!graphResponse.ok) {
        throw new Error('Failed to fetch users');
      }

      const data = await graphResponse.json();
      this.filteredUsers = data.value;
      this.renderDropdown();
      this.showDropdown();

    } catch (error) {
      console.error('Error searching users:', error);
      this.showFallbackOptions(query);
    }
  }

  showFallbackOptions(query) {
    // Fallback to local options when Graph API is not available
    const fallbackUsers = [
      { id: 'nick', displayName: 'Nick', mail: 'nick@company.com' },
      { id: 'olivia', displayName: 'Olivia', mail: 'olivia@company.com' },
      { id: 'sam', displayName: 'Sam', mail: 'sam@company.com' }
    ];

    this.filteredUsers = fallbackUsers.filter(user => 
      user.displayName.toLowerCase().includes(query.toLowerCase()) ||
      user.mail.toLowerCase().includes(query.toLowerCase())
    );

    this.renderDropdown();
    this.showDropdown();
  }

  renderDropdown() {
    this.dropdown.innerHTML = '';
    this.selectedIndex = -1;

    if (this.filteredUsers.length === 0) {
      const noResults = document.createElement('div');
      noResults.className = 'autocomplete-item autocomplete-no-results';
      noResults.textContent = 'No users found';
      this.dropdown.appendChild(noResults);
      return;
    }

    this.filteredUsers.forEach((user, index) => {
      const item = document.createElement('div');
      item.className = 'autocomplete-item';
      item.innerHTML = `
        <div class="autocomplete-user-name">${user.displayName}</div>
        <div class="autocomplete-user-email">${user.mail}</div>
      `;
      
      item.addEventListener('click', () => {
        this.selectUser(index);
      });
      
      this.dropdown.appendChild(item);
    });
  }

  selectNext() {
    if (this.selectedIndex < this.filteredUsers.length - 1) {
      this.selectedIndex++;
      this.updateSelection();
    }
  }

  selectPrevious() {
    if (this.selectedIndex > 0) {
      this.selectedIndex--;
      this.updateSelection();
    }
  }

  updateSelection() {
    const items = this.dropdown.querySelectorAll('.autocomplete-item:not(.autocomplete-no-results)');
    items.forEach((item, index) => {
      item.classList.toggle('highlighted', index === this.selectedIndex);
    });
  }

  selectUser(index = this.selectedIndex) {
    if (index >= 0 && index < this.filteredUsers.length) {
      this.selectedUser = this.filteredUsers[index];
      this.input.value = this.selectedUser.displayName;
      this.input.dataset.userId = this.selectedUser.id;
      this.input.dataset.userEmail = this.selectedUser.mail;
      this.hideDropdown();
    }
  }

  getValue() {
    return this.selectedUser ? this.selectedUser.displayName : this.input.value;
  }

  showDropdown() {
    this.dropdown.classList.remove('hidden');
  }

  hideDropdown() {
    this.dropdown.classList.add('hidden');
    this.selectedIndex = -1;
  }
}

// Initialize autocomplete for assign-to field
let userAutocomplete = null;

// Enhanced detail modal opening to initialize autocomplete
function initializeAutocomplete() {
  try {
    const assignedInput = document.getElementById('detail-assigned');
    if (assignedInput && !userAutocomplete) {
      userAutocomplete = new UserAutocomplete(assignedInput);
    }
  } catch (error) {
    console.warn('Could not initialize autocomplete:', error);
    // This is not critical for page functionality, so we continue
  }
}

// Authentication state management
const authBtn = document.getElementById('auth-btn');

// Logo update functionality
function updateSidebarLogo() {
  const logo = document.getElementById('company-logo');
  const stored = localStorage.getItem('companyLogo');
  
  if (logo && stored) {
    logo.src = stored;
    logo.classList.remove('hidden');
  } else if (logo) {
    logo.classList.add('hidden');
  }
}

// Listen for logo changes
window.addEventListener('logoChanged', (event) => {
  try {
    updateSidebarLogo();
  } catch (error) {
    console.warn('Error updating logo:', error);
  }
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

async function updateAuthState() {
  console.log('=== updateAuthState called ===');
  
  try {
    const userProfile = document.getElementById('user-profile');
    const userPhoto = document.getElementById('user-photo');
    const userName = document.getElementById('user-name');
    const authBtn = document.getElementById('auth-btn'); // Get fresh reference
    
    console.log('Elements found:', { 
      userProfile: !!userProfile, 
      userPhoto: !!userPhoto, 
      userName: !!userName, 
      authBtn: !!authBtn 
    });
    
    if (!msalInstance) {
      console.log('No MSAL instance - showing offline mode');
      // Hide user profile and show offline auth button
      if (userProfile) {
        userProfile.classList.add('hidden');
        userProfile.classList.remove('flex');
      }
      if (authBtn) {
        authBtn.innerHTML = '<span>Sign In (Offline Mode)</span>';
        authBtn.disabled = true;
        authBtn.classList.remove('bg-green-600', 'hover:bg-green-700', 'bg-red-600', 'hover:bg-red-700');
        authBtn.classList.add('bg-gray-600', 'cursor-not-allowed');
      }
      return;
    }

    const accounts = msalInstance.getAllAccounts();
    const isSignedIn = accounts.length > 0;
    console.log('Authentication state:', { accountsFound: accounts.length, isSignedIn });
    
    if (isSignedIn) {
      const account = accounts[0];
      const userDisplayName = account.name || account.username || 'Unknown User';
      console.log('User signed in:', userDisplayName);
      
      // Update user profile area
      if (userProfile && userPhoto && userName) {
        console.log('Updating user profile UI...');
        // Show user profile
        userProfile.classList.remove('hidden');
        userProfile.classList.add('flex');
        
        // Set user photo - start with fallback
        const firstLetter = userDisplayName.charAt(0).toUpperCase() || 'U';
        userPhoto.innerHTML = `<div class="w-8 h-8 rounded-full bg-blue-500 flex items-center justify-center text-white text-sm font-medium">${firstLetter}</div>`;
        
        // Try to get user photo asynchronously
        try {
          const photoUrl = await getUserPhoto();
          if (photoUrl) {
            console.log('Photo URL obtained, updating image');
            userPhoto.innerHTML = `<img src="${photoUrl}" alt="${userDisplayName}" class="w-8 h-8 rounded-full object-cover" />`;
          }
        } catch (photoError) {
          console.warn('Failed to load user photo:', photoError);
        }
        
        // Set user name
        userName.textContent = userDisplayName;
        console.log('User profile updated successfully');
      } else {
        console.warn('Missing user profile elements!');
      }
      
      // Update auth button to be sign out button
      if (authBtn) {
        authBtn.innerHTML = `
          <div class="flex items-center gap-2">
            <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M17 16l4-4m0 0l-4-4m4 4H7m6 4v1a3 3 0 01-3 3H6a3 3 0 01-3-3V7a3 3 0 013-3h4a3 3 0 013 3v1"></path>
            </svg>
            <span>Sign Out</span>
          </div>
        `;
        
        authBtn.classList.remove('bg-gray-900', 'hover:bg-black', 'bg-gray-600', 'cursor-not-allowed');
        authBtn.classList.add('bg-red-600', 'hover:bg-red-700', 'cursor-pointer');
        authBtn.disabled = false;
        authBtn.title = `Sign out ${userDisplayName}`;
        
        authBtn.onclick = async () => {
          // Prevent concurrent interactions
          if (msalInteractionInProgress) {
            console.warn('Another MSAL operation is in progress');
            return;
          }
          
          try {
            console.log('Signing out user...');
            msalInteractionInProgress = true;
            
            // Use redirect for logout to avoid popup issues
            await msalInstance.logoutRedirect({
              postLogoutRedirectUri: window.location.origin + '/html/index.html'
            });
          } catch (error) {
            console.error('Logout failed:', error);
            msalInteractionInProgress = false;
            
            // Fallback: clear session and reload
            try {
              if (msalInstance) {
                msalInstance.clearCache();
              }
              sessionStorage.clear();
              // Don't clear all localStorage, just auth-related items
              sessionStorage.removeItem('msal.account.keys');
              sessionStorage.removeItem('msal.token.keys');
              location.reload();
            } catch (fallbackError) {
              console.error('Fallback logout also failed:', fallbackError);
              alert('Logout failed. Please close and reopen your browser.');
            }
          }
        };
      }
    } else {
      console.log('User not signed in - hiding profile');
      // Hide user profile and show sign in button
      if (userProfile) {
        userProfile.classList.remove('flex');
        userProfile.classList.add('hidden');
      }
      
      if (authBtn) {
        authBtn.innerHTML = '<span>Sign In</span>';
        authBtn.classList.remove('bg-green-600', 'hover:bg-green-700', 'bg-gray-600', 'cursor-not-allowed', 'bg-red-600', 'hover:bg-red-700');
        authBtn.classList.add('bg-gray-900', 'hover:bg-black', 'cursor-pointer');
        authBtn.disabled = false;
        authBtn.title = 'Sign in to Microsoft 365';
        authBtn.onclick = () => {
          // Prevent concurrent interactions
          if (msalInteractionInProgress) {
            console.warn('Another MSAL operation is in progress');
            return;
          }
          
          console.log('Sign in button clicked');
          msalLogin().then(() => {
            console.log('Login completed, updating auth state...');
            updateAuthState();
          }).catch(err => {
            console.error('Login failed:', err);
            if (err.errorCode !== 'user_cancelled') {
              alert('Login failed. Please try again or contact support.');
            }
          });
        };
      }
    }
    
    console.log('=== updateAuthState completed successfully ===');
    
  } catch (error) {
    console.error('Error in updateAuthState:', error);
    console.error('Stack trace:', error.stack);
  }
}

// Make function globally available for debugging
window.updateAuthState = updateAuthState;

// Initialize when page loads
document.addEventListener('DOMContentLoaded', async () => {
  console.log('DOM loaded, initializing requests page...');
  
  // Initialize sidebar logo
  updateSidebarLogo();

  // Render table immediately with whatever is available (demo data, localStorage, etc.)
  // so the page is responsive before the async MSAL/config init completes
  renderTable();

  try {
    // Initialize autocomplete if the element exists
    initializeAutocomplete();
  } catch (error) {
    console.warn('Autocomplete initialization failed (non-critical):', error);
  }
  
  // Initialize sort column header clicks
  document.querySelectorAll('th[data-column]').forEach(header => {
    header.addEventListener('click', () => {
      const column = header.dataset.column;
      setSortColumn(column);
    });
  });
  
  // Initialize MSAL with backend configuration
  await initializeMsal();
  
  // Handle redirect result if returning from MSAL redirect
  if (msalInstance) {
    try {
      const response = await msalInstance.handleRedirectPromise();
      console.log('MSAL redirect promise resolved');
      // Clear interaction flag when redirect completes
      msalInteractionInProgress = false;
      
      if (response) {
        // This is a login redirect - load data
        console.log('Redirect login successful:', response);
        await initData();
      } else {
        // Check if user is signed in (not a redirect, or logout redirect)
        const accounts = msalInstance.getAllAccounts();
        if (accounts.length > 0) {
          // User is signed in, load data normally
          console.log('User already signed in, loading data...');
          await initData();
        } else {
          // User not signed in (likely just logged out), just show UI
          console.log('No active session - showing sign in state');
          renderTable();
          await updateAuthState();
        }
      }
    } catch (error) {
      console.error('Redirect handling failed:', error);
      msalInteractionInProgress = false;
      // On error, just show current state
      renderTable();
      await updateAuthState();
    }
  } else {
    // No MSAL instance, still initialize UI
    console.warn('No MSAL instance available');
    renderTable();
    await updateAuthState();
  }
  
  // Listen for configuration changes from Settings page
  window.addEventListener('configurationChanged', async (event) => {
    if (msalInteractionInProgress) {
      console.warn('MSAL interaction in progress, skipping configuration reload');
      return;
    }
    console.log('Configuration changed, reloading data...', event.detail);
    await loadConfiguration();
    initData();
  });

  // Re-render immediately when demo mode is toggled from Settings (same tab)
  window.addEventListener('interfaceSettingsChanged', () => {
    renderTable();
  });

  // Re-render when demo mode is toggled from another tab
  window.addEventListener('storage', (e) => {
    if (e.key === 'demoMode') renderTable();
  });

  // Note: Redirect handling is done above, before configuration change listener
});