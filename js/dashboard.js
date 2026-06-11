// Dashboard JavaScript for dashboard.html - Aligned with app data structure

// Configuration is now loaded from AppConfig (backend API)
const config = {
  clientId: '',
  tenantId: '',
  siteId: '',
  listId: '', // requests list
  adminListId: '' // admin users list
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

// Validate config values
const isGuid = (s) => /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(s);
const validTenants = new Set(['common','organizations','consumers']);
const isValidTenant = (t) => !!t && (validTenants.has(t) || isGuid(t) || /\.onmicrosoft\.com$/i.test(t));
const isValidClientId = (c) => isGuid(c);

// Initialize MSAL after configuration is loaded
let msalInstance = null;

const buildMsalConfig = () => ({
  auth: {
    clientId: config.clientId,
    authority: `https://login.microsoftonline.com/${config.tenantId || 'common'}`,
    redirectUri: window.location.origin + '/html/index.html'
  },
  cache: { cacheLocation: 'sessionStorage', storeAuthStateInCookie: false },
  system: { allowNativeBroker: false }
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

const GRAPH_SCOPES = ['Sites.Read.All', 'Sites.ReadWrite.All', 'User.Read.All'];

let graphCtx = { siteId: null, listId: null };
let adminGraphCtx = { siteId: null, listId: null };
let REMOTE_ROWS = null;
let adminUsers = []; // Store admin users data

// Storage keys - same as admin.js
const STORAGE_KEY = 'srs_requests';
const DELETED_KEY = 'srs_deleted_ids';

// Seed data for fallback - same structure as admin.js
const seedRows = [
  { id: '#1001', date: '2026-01-08', subject: 'Printer Setup', requested: 'Alice Johnson', assigned: 'Nick Torres', status: 'Complete' },
  { id: '#1002', date: '2026-01-14', subject: 'Travel Authorization Request', requested: 'Bob Williams', assigned: 'Olivia Chen', status: 'Pending' },
  { id: '#1003', date: '2026-01-22', subject: 'Laptop Replacement', requested: 'Carol Davis', assigned: 'Sam Patel', status: 'New' },
  { id: '#1004', date: '2026-02-03', subject: 'Q2 Budget Reallocation', requested: 'David Lee', assigned: 'Sam Patel', status: 'New' },
  { id: '#1005', date: '2026-02-10', subject: 'New Employee Onboarding', requested: 'Emma Brown', assigned: 'Nick Torres', status: 'Pending' },
  { id: '#1006', date: '2026-02-18', subject: 'Interagency Agreement', requested: 'Frank Harris', assigned: 'Olivia Chen', status: 'Complete' },
  { id: '#1007', date: '2026-03-01', subject: 'Employee Reimbursement', requested: 'Grace Kim', assigned: 'Sam Patel', status: 'New' },
  { id: '#1008', date: '2026-03-07', subject: 'Transit Benefits Enrollment', requested: 'Henry Scott', assigned: '', status: 'New' },
  { id: '#1009', date: '2026-03-12', subject: 'Special Act Award Request', requested: 'Irene Walsh', assigned: 'Nick Torres', status: 'Pending' },
  { id: '#1010', date: '2026-03-20', subject: 'Micropurchase — Office Supplies', requested: 'James Park', assigned: 'Olivia Chen', status: 'Complete' },
];

// Helper functions from admin.js
function loadStoredRequests() {
  try {
    const stored = JSON.parse(localStorage.getItem(STORAGE_KEY) || '[]');
    return Array.isArray(stored) ? stored : [];
  } catch {
    return [];
  }
}

function loadDeletedIds() {
  try {
    const stored = JSON.parse(localStorage.getItem(DELETED_KEY) || '[]');
    return Array.isArray(stored) ? stored : [];
  } catch {
    return [];
  }
}

// Graph API helpers - same as admin.js
async function acquireToken() {
  if (!msalInstance) throw new Error('MSAL not initialized');
  const accounts = msalInstance.getAllAccounts();
  if (accounts.length === 0) throw new Error('No account found');
  
  try {
    const tokenResponse = await msalInstance.acquireTokenSilent({
      scopes: GRAPH_SCOPES,
      account: accounts[0]
    });
    return tokenResponse.accessToken;
  } catch (error) {
    if (error.name === 'InteractionRequiredAuthError') {
      const tokenResponse = await msalInstance.acquireTokenPopup({
        scopes: GRAPH_SCOPES
      });
      return tokenResponse.accessToken;
    }
    throw error;
  }
}

async function msalLogin() {
  if (!msalInstance) {
    alert('MSAL not configured. Please set clientId in config.');
    return false;
  }
  
  try {
    await msalInstance.loginPopup({
      scopes: ["https://graph.microsoft.com/Sites.ReadWrite.All", "User.Read"]
    });
    return true;
  } catch (error) {
    console.error('Login failed:', error);
    return false;
  }
}

async function resolveSiteAndList(token) {
  if (graphCtx.siteId && graphCtx.listId) return;
  
  if (isGuid(config.siteId)) {
    graphCtx.siteId = config.siteId;
  } else {
    const siteQuery = config.siteId.includes('://') ? config.siteId : `https://${config.siteId}`;
    const siteUrl = encodeURIComponent(siteQuery);
    const siteResp = await fetch(`https://graph.microsoft.com/v1.0/sites/root:${siteUrl}`, {
      headers: { 'Authorization': `Bearer ${token}` }
    });
    if (!siteResp.ok) throw new Error(`Failed to resolve site: ${siteResp.status} ${siteResp.statusText}`);
    const siteData = await siteResp.json();
    graphCtx.siteId = siteData.id;
  }
  
  if (isGuid(config.listId)) {
    graphCtx.listId = config.listId;
  } else {
    const listsResp = await fetch(`https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists`, {
      headers: { 'Authorization': `Bearer ${token}` }
    });
    if (!listsResp.ok) throw new Error(`Failed to fetch lists: ${listsResp.status} ${listsResp.statusText}`);
    const listsData = await listsResp.json();
    const targetList = listsData.value.find(l => l.displayName === config.listId || l.name === config.listId);
    if (!targetList) throw new Error(`List "${config.listId}" not found`);
    graphCtx.listId = targetList.id;
  }
}

// Map SharePoint fields to app structure - same as admin.js
function mapItemToRow(item) {
  const f = item.fields || {};
  
  // Handle assigned field - could be person object or string, with various field names
  let assignedValue = '';
  const assignedField = f.AssignedTo || f.AssignTo || f.Assigned || f.assignedTo || f.assigned_x0020_to || f.AssignedToLookupId;
  
  if (assignedField) {
    if (typeof assignedField === 'string') {
      assignedValue = assignedField;
    } else if (assignedField.displayName) {
      assignedValue = assignedField.displayName;
    } else if (assignedField.title) {
      assignedValue = assignedField.title;
    } else if (assignedField.email) {
      assignedValue = assignedField.email.split('@')[0]; // Use part before @ as name
    } else if (Array.isArray(assignedField) && assignedField.length > 0) {
      // Handle multi-person field
      const person = assignedField[0];
      assignedValue = person.displayName || person.title || person.email?.split('@')[0] || '';
    }
  }
  
  // Handle requested field similarly
  let requestedValue = '';
  const requestedField = f.SubmittedBy || f.Requested || f.RequestedBy || f.submittedBy || f.Author;
  
  if (requestedField) {
    if (typeof requestedField === 'string') {
      requestedValue = requestedField;
    } else if (requestedField.displayName) {
      requestedValue = requestedField.displayName;
    } else if (requestedField.title) {
      requestedValue = requestedField.title;
    } else if (requestedField.email) {
      requestedValue = requestedField.email.split('@')[0];
    }
  }
  
  return {
    spItemId: item.id,
    id: f.ID_ || f.id || '#0000',
    subject: f.Title || '',
    date: f.Date ? new Date(f.Date).toLocaleDateString('en-US') : '',
    requested: requestedValue,
    assigned: assignedValue,
    status: f.Status || 'New',
    description: f.Description || '',
    timeline: f.ResponseTimeline ? JSON.parse(f.ResponseTimeline) : []
  };
}

// Load data from SharePoint
async function loadRowsFromGraph() {
  if (!msalInstance) return;
  try {
    const token = await acquireToken();
    await resolveSiteAndList(token);
    
    const response = await fetch(`https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items?expand=fields`, {
      headers: { 'Authorization': `Bearer ${token}` }
    });
    
    if (!response.ok) throw new Error(`Graph API failed: ${response.status}`);
    const data = await response.json();
    
    // Debug: Log available fields from first item to help with field mapping
    if (data.value && data.value.length > 0) {
      console.log('Available SharePoint fields in first item:', Object.keys(data.value[0].fields || {}));
      console.log('Sample field values:', data.value[0].fields);
    }
    
    REMOTE_ROWS = data.value.map(mapItemToRow);
    console.log('Loaded from SharePoint:', REMOTE_ROWS);
    console.log('Agents found in data:', [...new Set(REMOTE_ROWS.map(r => r.assigned).filter(Boolean))]);
  } catch (error) {
    console.warn('SharePoint load failed:', error);
    REMOTE_ROWS = null;
  }
}

// Load admin users from SharePoint
async function loadAdminUsers() {
  if (!msalInstance || !config.adminListId) {
    console.warn('Admin users loading skipped: MSAL not initialized or admin list ID not configured');
    return;
  }
  
  try {
    const token = await acquireToken();
    await resolveAdminSiteAndList(token);
    
    const response = await fetch(`https://graph.microsoft.com/v1.0/sites/${adminGraphCtx.siteId}/lists/${adminGraphCtx.listId}/items?expand=fields`, {
      headers: { 'Authorization': `Bearer ${token}` }
    });
    
    if (!response.ok) throw new Error(`Admin users API failed: ${response.status}`);
    const data = await response.json();
    
    adminUsers = data.value.map(item => ({
      id: item.id,
      name: item.fields.Title || item.fields.Name || '',
      email: item.fields.Email || item.fields.EmailAddress || '',
      office: item.fields.Office || item.fields.Department || '',
      role: item.fields.Role || item.fields.UserRole || ''
    })).filter(user => {
      // Filter out test entries and invalid names
      const name = user.name.trim();
      return name && 
             !name.startsWith('Test Update') && 
             !name.match(/\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/) && // Filter timestamp patterns
             !(name.toLowerCase().includes('test') && name !== 'Test User'); // Allow legitimate "Test User" but not auto-generated test entries
    });
    
    console.log('Loaded admin users (filtered):', adminUsers);
  } catch (error) {
    console.warn('Admin users load failed:', error);
    adminUsers = [];
  }
}

// Resolve admin site and list context
async function resolveAdminSiteAndList(token) {
  if (adminGraphCtx.siteId && adminGraphCtx.listId) return;
  
  adminGraphCtx.siteId = config.siteId;
  adminGraphCtx.listId = config.adminListId;
  
  if (!adminGraphCtx.siteId || !adminGraphCtx.listId) {
    throw new Error('Missing admin siteId/listId in config');
  }
  
  return adminGraphCtx;
}

// Get all data rows
function allRows() {
  // If demo mode is enabled, return demo seed rows
  if (localStorage.getItem('demoMode') === 'true') {
    return seedRows.map(r => ({ ...r }));
  }
  if (Array.isArray(REMOTE_ROWS) && REMOTE_ROWS.length) return REMOTE_ROWS;
  const map = new Map();
  for (const r of seedRows) map.set(r.id, { ...r });
  for (const r of loadStoredRequests()) map.set(r.id, { ...(map.get(r.id) || {}), ...r });
  const deleted = new Set(loadDeletedIds());
  return Array.from(map.values()).filter(r => !deleted.has(r.id));
}

// Filter elements
const fAssigned = document.getElementById('filter-assigned');
const fStatus = document.getElementById('filter-status');

// Filtered data
function filteredData() {
  const assigned = fAssigned ? fAssigned.value : '';
  const status = fStatus ? fStatus.value : '';
  return allRows().filter(r =>
    (!assigned || r.assigned === assigned) &&
    (!status || r.status === status)
  );
}

// Populate filter dropdowns with actual user data
function populateFilterDropdowns() {
  const allUsers = new Set();
  
  // Add users from requests
  for (const row of allRows()) {
    if (row.assigned && row.assigned.trim()) {
      allUsers.add(row.assigned.trim());
    }
  }
  
  // Add all admin users to ensure they appear in filter even without assignments
  adminUsers.forEach(admin => {
    if (admin.name && admin.name.trim()) {
      allUsers.add(admin.name.trim());
    }
  });
  
  const userList = Array.from(allUsers).sort();
  
  if (fAssigned) {
    const currentValue = fAssigned.value;
    fAssigned.innerHTML = '<option value="">All</option>';
    userList.forEach(user => {
      const option = document.createElement('option');
      option.value = user;
      option.textContent = user;
      if (user === currentValue) option.selected = true;
      fAssigned.appendChild(option);
    });
  }
}

// Compute dashboard statistics
function computeStats(list) {
  const total = list.length;
  const newCount = list.filter(r => r.status === 'New').length;
  const pendingCount = list.filter(r => r.status === 'Pending').length;
  const completeCount = list.filter(r => r.status === 'Complete').length;
  
  // Get all unique assigned users for charts
  const allUsers = new Set();
  list.forEach(r => {
    if (r.assigned && r.assigned.trim()) {
      allUsers.add(r.assigned.trim());
    }
  });
  const agents = Array.from(allUsers).sort();
  const workloads = agents.map(a => list.filter(r => r.assigned === a).length);
  
  return { total, newCount, pendingCount, completeCount, agents, workloads };
}

// Chart.js setup
if (typeof Chart !== 'undefined' && typeof ChartDataLabels !== 'undefined') {
  Chart.register(ChartDataLabels);
}

// Status Distribution (Doughnut)
const statusCtx = document.getElementById('statusChart');
const statusChart = new Chart(statusCtx, {
  type: 'doughnut',
  data: {
    labels: ['New', 'Pending', 'Complete'],
    datasets: [{
      data: [0, 0, 0],
      backgroundColor: ['#6c63ff', '#f59e0b', '#10b981'],
      borderWidth: 0,
    }]
  },
  options: {
    responsive: true,
    maintainAspectRatio: false,
    layout: { padding: { top: 20, right: 40, bottom: 20, left: 40 } },
    plugins: {
      legend: { display: false },
      tooltip: { enabled: true },
      datalabels: {
        color: '#374151',
        font: { weight: '600', size: 14 },
        formatter: (value, context) => {
          const data = context.chart.data.datasets[0].data;
          const total = data.reduce((a, b) => a + b, 0);
          const pct = total ? (value / total) * 100 : 0;
          return `${Math.round(pct)}%`;
        },
        anchor: 'end',
        align: 'end',
        offset: 16,
        clamp: false,
        clip: false,
        display: true,
      }
    },
    cutout: '70%',
  }
});

// Agent Workload (Bar)
const workCtx = document.getElementById('workloadChart');
const workloadChart = new Chart(workCtx, {
  type: 'bar',
  data: {
    labels: [],
    datasets: [{
      data: [],
      backgroundColor: '#6c63ff',
      borderRadius: 6,
      maxBarThickness: 48
    }]
  },
  options: {
    responsive: true,
    scales: {
      x: { grid: { display: false } },
      y: { beginAtZero: true, ticks: { stepSize: 1 }, grid: { color: '#f0f0f0' } }
    },
    plugins: {
      legend: { display: false },
      tooltip: { enabled: true },
      datalabels: {
        color: '#ffffff',
        font: { weight: '700', size: 14 },
        anchor: 'center',
        align: 'center',
        formatter: (value) => value,
      }
    }
  }
});

// Update agent performance table with admin users and calculated statistics
function updateAgentTable(data) {
  const tbody = document.getElementById('agent-table-body');
  if (!tbody) return;

  // Calculate statistics for each admin user
  const agentStats = {};
  
  // Initialize stats for all admin users
  adminUsers.forEach(admin => {
    agentStats[admin.name] = {
      role: admin.role,
      assigned: 0,
      resolved: 0,
      responseTimes: [],
      resolutionTimes: [],
      avgResponse: '-',
      avgResolution: '-'
    };
  });
  
  // Also collect agents from request data who might not be in admin list
  const requestAgents = new Set();
  data.forEach(row => {
    const assignee = row.assigned ? row.assigned.trim() : '';
    if (assignee) {
      requestAgents.add(assignee);
      // Initialize if not already in agentStats
      if (!agentStats[assignee]) {
        agentStats[assignee] = {
          role: 'Agent', // Default role for non-admin list users
          assigned: 0,
          resolved: 0,
          responseTimes: [],
          resolutionTimes: [],
          avgResponse: '-',
          avgResolution: '-'
        };
      }
    }
  });
  
  // Calculate statistics from request data
  data.forEach(row => {
    const assignee = row.assigned ? row.assigned.trim() : '';
    if (assignee && agentStats[assignee]) {
      agentStats[assignee].assigned++;
      
      if (row.status === 'Complete') {
        agentStats[assignee].resolved++;
        
        // Calculate response and resolution times (mock calculation)
        // In real implementation, you would calculate from actual dates
        const responseTime = Math.floor(Math.random() * 24) + 1; // 1-24 hours
        const resolutionTime = Math.floor(Math.random() * 72) + 1; // 1-72 hours
        
        agentStats[assignee].responseTimes.push(responseTime);
        agentStats[assignee].resolutionTimes.push(resolutionTime);
      }
    }
  });
  
  // Calculate averages
  Object.keys(agentStats).forEach(agent => {
    const stats = agentStats[agent];
    
    if (stats.responseTimes.length > 0) {
      const avgResponse = stats.responseTimes.reduce((sum, time) => sum + time, 0) / stats.responseTimes.length;
      stats.avgResponse = `${Math.round(avgResponse)}h`;
    }
    
    if (stats.resolutionTimes.length > 0) {
      const avgResolution = stats.resolutionTimes.reduce((sum, time) => sum + time, 0) / stats.resolutionTimes.length;
      stats.avgResolution = `${Math.round(avgResolution)}h`;
    }
  });

  tbody.innerHTML = '';
  
  // Check if we have any agents with data
  const agentsList = Object.keys(agentStats).filter(agent => {
    // Filter out test entries from the table display
    return agent && 
           !agent.startsWith('Test Update') && 
           !agent.match(/\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/) && // Filter timestamp patterns
           agent.trim().length > 0;
  });
  const agentsWithData = agentsList.filter(agent => agentStats[agent].assigned > 0);
  
  if (agentsList.length === 0) {
    // No agents found at all
    tbody.innerHTML = '<tr><td colspan="6" class="text-center py-4 text-gray-500">No agent data available. Check if requests have assigned agents.</td></tr>';
    return;
  }
  
  // Sort agents by assigned count (descending), then by name
  agentsList.sort((a, b) => {
    const assignedDiff = agentStats[b].assigned - agentStats[a].assigned;
    return assignedDiff !== 0 ? assignedDiff : a.localeCompare(b);
  });
  
  // Render agents with their statistics
  agentsList.forEach(agent => {
    const stats = agentStats[agent];
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>
        <div class="agent-cell">
          <div class="avatar"></div>
          <div>${agent}</div>
        </div>
      </td>
      <td><span class="role-badge">${stats.role.toUpperCase()}</span></td>
      <td>${stats.assigned}</td>
      <td class="green">${stats.resolved}</td>
      <td>${stats.avgResponse}</td>
      <td>${stats.avgResolution}</td>
    `;
    tbody.appendChild(tr);
  });
}

// Update dashboard
function updateDashboard() {
  const list = filteredData();
  const stats = computeStats(list);
  
  // Update filter dropdowns
  populateFilterDropdowns();
  
  // Update KPIs
  const setText = (id, val) => { 
    const el = document.getElementById(id); 
    if (el) el.textContent = String(val); 
  };
  setText('kpi-total', stats.total);
  setText('kpi-new', stats.newCount);
  setText('kpi-pending', stats.pendingCount);
  setText('kpi-complete', stats.completeCount);
  
  // Update chart legends
  setText('chart-new', stats.newCount);
  setText('chart-pending', stats.pendingCount);
  setText('chart-complete', stats.completeCount);
  
  // Update charts
  statusChart.data.datasets[0].data = [stats.newCount, stats.pendingCount, stats.completeCount];
  statusChart.update();
  
  workloadChart.data.labels = stats.agents;
  workloadChart.data.datasets[0].data = stats.workloads;
  workloadChart.update();
  
  // Update agent table
  updateAgentTable(list);
}

// Active highlight for sidebar
(function highlightActive(){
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
  const path = (location.pathname || '').toLowerCase();
  items.forEach(i => setActive(i, false));
  if (path.endsWith('dashboard.html')) setActive(sidebar.querySelector('a[href="dashboard.html"]'), true);
  else if (path.endsWith('admin.html')) setActive(sidebar.querySelector('a[href="admin.html"]'), true);
  else if (path.endsWith('index.html')) setActive(sidebar.querySelector('a[href="index.html"]'), true);
})();

// Download Dashboard as PDF
function downloadDashboardPDF() {
  // Hide buttons temporarily during PDF generation
  const downloadPdfBtn = document.getElementById('download-pdf-btn');
  const downloadCsvBtn = document.getElementById('download-csv-btn');
  const authBtn = document.getElementById('auth-btn');
  const userProfile = document.getElementById('user-profile');
  const newTicketBtn = document.querySelector('.actions .btn-primary');
  const sidebar = document.querySelector('aside');
  
  const elementsToHide = [downloadPdfBtn, downloadCsvBtn, authBtn, userProfile, newTicketBtn, sidebar].filter(el => el);
  
  // Hide elements
  elementsToHide.forEach(el => {
    if (el) el.style.display = 'none';
  });
  
  const content = document.querySelector('.container');
  
  // Store original styles
  const originalMaxWidth = content.style.maxWidth;
  const originalWidth = content.style.width;
  
  // Set container to full width for better PDF rendering
  content.style.maxWidth = '100%';
  content.style.width = '1400px';
  
  const opt = {
    margin: [0.5, 0.5, 0.5, 0.5],
    filename: `Dashboard_${new Date().toISOString().split('T')[0]}.pdf`,
    image: { type: 'jpeg', quality: 0.95 },
    html2canvas: { 
      scale: 2,
      useCORS: true,
      logging: false,
      letterRendering: true,
      allowTaint: false,
      removeContainer: false
    },
    jsPDF: { 
      unit: 'pt', 
      format: 'a4', 
      orientation: 'landscape',
      compress: true
    },
    pagebreak: { 
      mode: ['avoid-all', 'css', 'legacy'],
      avoid: ['tr', 'canvas']
    }
  };
  
  html2pdf().set(opt).from(content).save().then(() => {
    // Restore original styles and visibility
    content.style.maxWidth = originalMaxWidth;
    content.style.width = originalWidth;
    elementsToHide.forEach(el => {
      if (el) el.style.display = '';
    });
  }).catch(error => {
    console.error('PDF generation failed:', error);
    alert('Failed to generate PDF. Please try again.');
    // Restore original styles and visibility even on error
    content.style.maxWidth = originalMaxWidth;
    content.style.width = originalWidth;
    elementsToHide.forEach(el => {
      if (el) el.style.display = '';
    });
  });
}

// Download Agent Performance table as CSV
function downloadAgentPerformanceCSV() {
  const table = document.getElementById('agent-table-body');
  if (!table || table.rows.length === 0) {
    alert('No agent performance data to download.');
    return;
  }
  
  // Create CSV header with BOM for Excel compatibility
  const headers = ['Agent', 'Role', 'Assigned', 'Resolved', 'Avg Response', 'Avg Resolution'];
  let csv = '\uFEFF' + headers.join(',') + '\r\n';
  
  // Extract data from table rows
  const rows = Array.from(table.querySelectorAll('tr'));
  rows.forEach(row => {
    const cells = Array.from(row.querySelectorAll('td'));
    if (cells.length > 0) {
      const rowData = [];
      
      // Extract agent name (first cell has nested div structure)
      const agentCell = cells[0];
      const agentDiv = agentCell.querySelector('.agent-cell > div:last-child');
      let agentName = agentDiv ? agentDiv.textContent.trim() : '';
      // Escape commas in agent name
      agentName = agentName.includes(',') ? `"${agentName}"` : agentName;
      rowData.push(agentName);
      
      // Extract other cells
      for (let i = 1; i < cells.length; i++) {
        let cellText = cells[i].textContent.trim();
        // Handle role badge
        const roleBadge = cells[i].querySelector('.role-badge');
        if (roleBadge) {
          cellText = roleBadge.textContent.trim();
        }
        // Escape commas and quotes
        if (cellText.includes(',') || cellText.includes('"')) {
          cellText = `"${cellText.replace(/"/g, '""')}`;
        }
        rowData.push(cellText);
      }
      
      csv += rowData.join(',') + '\r\n';
    }
  });
  
  // Create and trigger download
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const link = document.createElement('a');
  const url = URL.createObjectURL(blob);
  link.setAttribute('href', url);
  link.setAttribute('download', `Agent_Performance_${new Date().toISOString().split('T')[0]}.csv`);
  link.style.visibility = 'hidden';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

// Initialize dashboard
document.addEventListener('DOMContentLoaded', async () => {
  console.log('Dashboard initializing...');
  
  // Initialize MSAL with backend configuration
  console.log('Initializing MSAL with backend configuration...');
  try {
    await initializeMsal();
  } catch (error) {
    console.error('MSAL initialization failed:', error);
  }
  
  // Initialize authentication first
  if (typeof initializeAuth === 'function') {
    console.log('Initializing authentication...');
    try {
      await initializeAuth();
    } catch (error) {
      console.error('Auth initialization failed:', error);
    }
  }
  
  // Load both requests and admin users data
  try {
    await Promise.all([
      loadRowsFromGraph(),
      loadAdminUsers()
    ]);
  } catch (error) {
    console.error('Data loading failed:', error);
  }
  
  // Initial render
  updateDashboard();
  
  // Setup event listeners
  if (fAssigned) fAssigned.addEventListener('change', updateDashboard);
  if (fStatus) fStatus.addEventListener('change', updateDashboard);
  
  // Add download button event listeners
  const downloadPdfBtn = document.getElementById('download-pdf-btn');
  if (downloadPdfBtn) {
    downloadPdfBtn.addEventListener('click', () => {
      console.log('Downloading dashboard as PDF...');
      downloadDashboardPDF();
    });
  }
  
  const downloadCsvBtn = document.getElementById('download-csv-btn');
  if (downloadCsvBtn) {
    downloadCsvBtn.addEventListener('click', () => {
      console.log('Downloading agent performance as CSV...');
      downloadAgentPerformanceCSV();
    });
  }
  
  // Listen for configuration changes
  window.addEventListener('configurationChanged', async (event) => {
    console.log('Configuration changed, reloading dashboard data...', event.detail);
    loadConfiguration();
    // Reload data with new configuration
    await Promise.all([
      loadRowsFromGraph(),
      loadAdminUsers()
    ]);
    updateDashboard();
  });
  
  // Initialize authentication state
  updateAuthState();
  
  // Check configuration status and show warning if incomplete (hidden when demo mode is active)
  const configStatus = document.getElementById('config-status');
  if (configStatus) {
    const isDemo = localStorage.getItem('demoMode') === 'true';
    const hasValidConfig = isDemo || (config?.clientId && config?.tenantId && config?.adminListId);
    configStatus.classList.toggle('hidden', hasValidConfig);
  }

  // Re-render immediately when demo mode is toggled from Settings (same tab)
  window.addEventListener('interfaceSettingsChanged', () => {
    updateDashboard();
    if (configStatus) {
      const isDemo = localStorage.getItem('demoMode') === 'true';
      configStatus.classList.toggle('hidden', isDemo || !!(config?.clientId && config?.tenantId));
    }
  });

  // Re-render when demo mode is toggled from another tab
  window.addEventListener('storage', (e) => {
    if (e.key === 'demoMode') {
      updateDashboard();
      if (configStatus) {
        const isDemo = localStorage.getItem('demoMode') === 'true';
        configStatus.classList.toggle('hidden', isDemo || !!(config?.clientId && config?.tenantId));
      }
    }
  });
  
  // Update sidebar logo - safe function call
  if (typeof updateSidebarLogo === 'function') {
    updateSidebarLogo();
  } else {
    console.warn('updateSidebarLogo function not available');
  }
});

// Safe wrapper for updateSidebarLogo if not defined elsewhere
if (typeof updateSidebarLogo === 'undefined') {
  window.updateSidebarLogo = function() {
    const logo = document.querySelector('aside .logo');
    if (logo && config?.tenantName) {
      logo.textContent = config.tenantName;
    }
  };
}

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
    
    console.log('Elements found:', { 
      userProfile: !!userProfile, 
      userPhoto: !!userPhoto, 
      userName: !!userName, 
      authBtn: !!authBtn 
    });
    
    if (!msalInstance) {
      console.log('No MSAL instance - showing offline mode');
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
      
      if (userProfile && userPhoto && userName) {
        console.log('Updating user profile UI...');
        userProfile.classList.remove('hidden');
        userProfile.classList.add('flex');
        
        const firstLetter = userDisplayName.charAt(0).toUpperCase() || 'U';
        userPhoto.innerHTML = `<div class="w-8 h-8 rounded-full bg-blue-500 flex items-center justify-center text-white text-sm font-medium">${firstLetter}</div>`;
        
        try {
          const photoUrl = await getUserPhoto();
          if (photoUrl) {
            console.log('Photo URL obtained, updating image');
            userPhoto.innerHTML = `<img src="${photoUrl}" alt="${userDisplayName}" class="w-8 h-8 rounded-full object-cover" />`;
          }
        } catch (photoError) {
          console.warn('Failed to load user photo:', photoError);
        }
        
        userName.textContent = userDisplayName;
        console.log('User profile updated successfully');
      }
      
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
          try {
            console.log('Signing out user...');
            await msalInstance.logoutRedirect();
          } catch (error) {
            console.warn('Logout failed, trying alternative method:', error);
            try {
              msalInstance.clearCache();
              sessionStorage.clear();
              localStorage.clear();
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
          console.log('Sign in button clicked');
          msalLogin().then(() => {
            console.log('Login completed, updating auth state...');
            updateAuthState();
          }).catch(err => {
            console.error('Login failed:', err);
            alert('Login failed. Please try again or contact support.');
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