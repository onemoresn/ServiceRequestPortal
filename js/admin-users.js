// Admin Users Management JavaScript

// Configuration is now loaded from AppConfig (backend API)
const config = {
  clientId: '',
  tenantId: '',
  siteId: '',
  listId: '',
  adminListId: ''
};

// Global variables for user search
let searchTimeout = null;
let currentSearchQuery = '';
let selectedUser = null;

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
    allowNativeBroker: false,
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
const GRAPH_SCOPES = ['Sites.Read.All', 'Sites.ReadWrite.All', 'User.Read.All'];

// Global variables
let adminUsers = [];
let graphCtx = { siteId: null, listId: null };
let editingUserId = null; // Track which user is being edited
let isEditMode = false; // Track if we're in edit or add mode

// MSAL / Graph helpers
async function msalLogin() {
  if (!msalInstance) {
    console.error('MSAL not available: missing or invalid config');
    return false;
  }
  
  const accounts = msalInstance.getAllAccounts();
  if (accounts.length > 0) {
    console.log('User already signed in');
    return true;
  }

  try {
    // loginRedirect doesn't return a response, it redirects the page
    await msalInstance.loginRedirect({
      scopes: GRAPH_SCOPES
    });
    // This line won't be reached because of the redirect
    return true;
  } catch (error) {
    console.error('Login failed:', error);
    return false;
  }
}

async function acquireToken() {
  if (!msalInstance) throw new Error('MSAL not configured');
  
  const accounts = msalInstance.getAllAccounts();
  if (accounts.length === 0) {
    throw new Error('No authenticated account found. Please sign in first.');
  }

  try {
    const response = await msalInstance.acquireTokenSilent({
      scopes: GRAPH_SCOPES,
      account: accounts[0]
    });
    return response.accessToken;
  } catch (error) {
    if (error.name === 'InteractionRequiredAuthError') {
      // Acquire token interactively
      const response = await msalInstance.acquireTokenPopup({
        scopes: GRAPH_SCOPES
      });
      return response.accessToken;
    }
    throw error;
  }
}

// Search Office365 Users via Graph API
async function searchOffice365Users(query) {
  if (!query || query.length < 2) return [];
  
  try {
    const token = await acquireToken();
    
    // Search users endpoint with filter
    const searchUrl = `https://graph.microsoft.com/v1.0/users?$filter=startswith(displayName,'${encodeURIComponent(query)}') or startswith(mail,'${encodeURIComponent(query)}') or startswith(userPrincipalName,'${encodeURIComponent(query)}')&$select=id,displayName,mail,userPrincipalName,department,officeLocation&$top=10`;
    
    const response = await fetch(searchUrl, {
      headers: {
        'Authorization': `Bearer ${token}`,
        'Content-Type': 'application/json'
      }
    });
    
    if (!response.ok) {
      throw new Error(`Graph API search failed: ${response.status}`);
    }
    
    const data = await response.json();
    return data.value || [];
  } catch (error) {
    console.error('Office365 user search failed:', error);
    return [];
  }
}

// Initialize user search functionality
function initializeUserSearch() {
  const nameInput = document.getElementById('admin-name');
  const dropdown = document.getElementById('user-dropdown');
  const loadingIndicator = document.getElementById('search-loading');
  const selectedUserIdInput = document.getElementById('selected-user-id');
  const selectedUserEmailInput = document.getElementById('selected-user-email');
  
  if (!nameInput || !dropdown) return;
  
  // Handle input changes with debouncing
  nameInput.addEventListener('input', async (e) => {
    const query = e.target.value.trim();
    
    // Clear previous timeout
    if (searchTimeout) {
      clearTimeout(searchTimeout);
    }
    
    // Hide dropdown if query is too short
    if (query.length < 2) {
      dropdown.classList.add('hidden');
      selectedUser = null;
      selectedUserIdInput.value = '';
      selectedUserEmailInput.value = '';
      return;
    }
    
    // Show loading indicator
    loadingIndicator.classList.remove('hidden');
    
    // Debounce search
    searchTimeout = setTimeout(async () => {
      try {
        currentSearchQuery = query;
        const users = await searchOffice365Users(query);
        
        // Only update if this is still the current query
        if (currentSearchQuery === query) {
          displayUserResults(users);
        }
      } catch (error) {
        console.error('User search error:', error);
        dropdown.innerHTML = '<div class="px-4 py-2 text-red-600 text-sm">Search failed. Please try again.</div>';
        dropdown.classList.remove('hidden');
      } finally {
        loadingIndicator.classList.add('hidden');
      }
    }, 300); // 300ms debounce
  });
  
  // Handle focus to show dropdown if there are recent results
  nameInput.addEventListener('focus', () => {
    if (dropdown.children.length > 0 && nameInput.value.length >= 2) {
      dropdown.classList.remove('hidden');
    }
  });
  
  // Hide dropdown when clicking outside
  document.addEventListener('click', (e) => {
    if (!nameInput.contains(e.target) && !dropdown.contains(e.target)) {
      dropdown.classList.add('hidden');
    }
  });
}

// Display user search results in dropdown
function displayUserResults(users) {
  const dropdown = document.getElementById('user-dropdown');
  
  if (!users || users.length === 0) {
    dropdown.innerHTML = '<div class="px-4 py-2 text-gray-500 text-sm">No users found</div>';
    dropdown.classList.remove('hidden');
    return;
  }
  
  dropdown.innerHTML = users.map(user => {
    const displayName = escapeHtml(user.displayName || 'Unknown');
    const email = escapeHtml(user.mail || user.userPrincipalName || '');
    const department = escapeHtml(user.department || '');
    const office = escapeHtml(user.officeLocation || '');
    const userId = escapeHtml(user.id);
    const firstLetter = displayName.charAt(0).toUpperCase();
    
    return `
      <div class="user-option cursor-pointer px-4 py-2 hover:bg-blue-50 border-b border-gray-100 last:border-b-0" 
           data-user-id="${userId}"
           data-user-name="${displayName}"
           data-user-email="${email}"
           data-user-department="${department}"
           data-user-office="${office}">
        <div class="flex items-center">
          <div class="w-8 h-8 bg-blue-100 rounded-full flex items-center justify-center mr-3">
            <span class="text-blue-600 font-semibold text-sm">${firstLetter}</span>
          </div>
          <div class="flex-1 min-w-0">
            <p class="text-sm font-medium text-gray-900 truncate">${displayName}</p>
            <p class="text-xs text-gray-500 truncate">${email}</p>
            ${department || office ? `<p class="text-xs text-gray-400 truncate">${department}${department && office ? ' • ' : ''}${office}</p>` : ''}
          </div>
        </div>
      </div>
    `;
  }).join('');
  
  // Add click handlers for user selection
  dropdown.querySelectorAll('.user-option').forEach(option => {
    option.addEventListener('click', () => selectUser(option));
  });
  
  dropdown.classList.remove('hidden');
}

// Handle user selection
function selectUser(optionElement) {
  const userId = optionElement.getAttribute('data-user-id');
  const userName = optionElement.getAttribute('data-user-name');
  const userEmail = optionElement.getAttribute('data-user-email');
  const userDepartment = optionElement.getAttribute('data-user-department');
  const userOffice = optionElement.getAttribute('data-user-office');
  
  // Store selected user
  selectedUser = {
    id: userId,
    name: userName,
    email: userEmail,
    department: userDepartment,
    office: userOffice
  };
  
  // Update form fields
  document.getElementById('admin-name').value = userName;
  document.getElementById('selected-user-id').value = userId;
  document.getElementById('selected-user-email').value = userEmail;
  
  // Auto-populate email if it's empty
  const emailField = document.getElementById('admin-email');
  if (userEmail && !emailField.value) {
    emailField.value = userEmail;
  }
  
  // Auto-populate office if it's empty and we have office or department info
  const officeField = document.getElementById('admin-office');
  if (!officeField.value) {
    const officeInfo = userOffice || userDepartment || '';
    if (officeInfo) {
      officeField.value = officeInfo;
    }
  }
  
  // Hide dropdown
  document.getElementById('user-dropdown').classList.add('hidden');
}

// Graph API helper functions
async function graphGet(url, token) {
  const response = await fetch(url, {
    headers: { 'Authorization': `Bearer ${token}` }
  });
  
  if (!response.ok) {
    throw new Error(`Graph API request failed: ${response.status} ${response.statusText}`);
  }
  
  return await response.json();
}

async function graphPost(url, token, data) {
  const response = await fetch(url, {
    method: 'POST',
    headers: {
      'Authorization': `Bearer ${token}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify(data)
  });

  if (!response.ok) {
    throw new Error(`Graph API POST failed: ${response.status} ${response.statusText}`);
  }

  return await response.json();
}

// Helper function for PATCH requests
async function graphPatch(url, token, body) {
  const response = await fetch(url, {
    method: 'PATCH',
    headers: {
      'Authorization': `Bearer ${token}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify(body)
  });
  if (!response.ok) {
    const error = await response.text();
    throw new Error(`Graph PATCH failed: ${response.status} ${error}`);
  }
  return response.json();
}

// Admin Users Management
async function resolveAdminSiteAndList(token) {
  if (graphCtx.siteId && graphCtx.listId) return;
  
  graphCtx.siteId = config.siteId;
  graphCtx.listId = config.adminListId;
  
  if (!graphCtx.siteId || !graphCtx.listId) {
    throw new Error('Missing siteId/adminListId in config');
  }
}

async function loadAdminUsers() {
  const loadingDiv = document.getElementById('admin-loading');
  const tableDiv = document.getElementById('admin-users-table');
  const emptyDiv = document.getElementById('admin-empty-state');
  
  loadingDiv.classList.remove('hidden');
  tableDiv.classList.add('hidden');
  emptyDiv.classList.add('hidden');
  
  if (!config.adminListId) {
    console.warn('Admin List ID not configured');
    loadingDiv.classList.add('hidden');
    emptyDiv.classList.remove('hidden');
    if (emptyDiv) {
      emptyDiv.innerHTML = `
        <div class="text-center py-12">
          <svg xmlns="http://www.w3.org/2000/svg" class="h-12 w-12 mx-auto text-gray-400" fill="none" viewBox="0 0 24 24" stroke="currentColor">
            <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M10.325 4.317c.426-1.756 2.924-1.756 3.35 0a1.724 1.724 0 002.573 1.066c1.543-.94 3.31.826 2.37 2.37a1.724 1.724 0 001.065 2.572c1.756.426 1.756 2.924 0 3.35a1.724 1.724 0 00-1.066 2.573c.94 1.543-.826 3.31-2.37 2.37a1.724 1.724 0 00-2.572 1.065c-.426 1.756-2.924 1.756-3.35 0a1.724 1.724 0 00-2.573-1.066c-1.543.94-3.31-.826-2.37-2.37a1.724 1.724 0 00-1.065-2.572c-1.756-.426-1.756-2.924 0-3.35a1.724 1.724 0 001.066-2.573c-.94-1.543.826-3.31 2.37-2.37.996.608 2.296.07 2.572-1.065z"></path>
            <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M15 12a3 3 0 11-6 0 3 3 0 016 0z"></path>
          </svg>
          <h3 class="mt-4 text-sm font-medium text-gray-900">Admin List ID Required</h3>
          <p class="mt-1 text-sm text-gray-500">Please configure the Admin Users SharePoint List ID in the Configuration section above.</p>
        </div>
      `;
    }
    return;
  }
  
  console.log('Loading admin users from SharePoint List ID:', config.adminListId);
  
  try {
    if (!msalInstance) {
      throw new Error('Microsoft 365 authentication is required for admin user management');
    }
    
    const token = await acquireToken();
    await resolveAdminSiteAndList(token);
    
    console.log('Making request to:', `https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items?expand=fields`);
    
    const response = await fetch(`https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items?expand=fields`, {
      headers: { 'Authorization': `Bearer ${token}` }
    });
    
    if (!response.ok) throw new Error(`Failed to load admin users: ${response.status} ${response.statusText}`);
    
    const data = await response.json();
    console.log('Raw SharePoint data:', data);
    
    adminUsers = data.value.map(item => {
      console.log('Processing item:', item.fields);
      return {
        id: item.id,
        sharePointItemId: item.id, // Store SharePoint item ID for updates
        name: item.fields.Title || item.fields.Name || '',
        email: item.fields.Email || item.fields.EmailAddress || '',
        office: item.fields.Office || item.fields.Department || '',
        role: item.fields.Role || item.fields.UserRole || '',
        category: item.fields.Category || ''
      };
    });
    
    console.log('Loaded admin users:', adminUsers);
    
    // Clear any error messages
    if (emptyDiv) {
      emptyDiv.innerHTML = `
        <div class="text-center py-12">
          <svg xmlns="http://www.w3.org/2000/svg" class="h-12 w-12 mx-auto text-gray-400" fill="none" viewBox="0 0 24 24" stroke="currentColor">
            <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M17 20h5v-2a3 3 0 00-5.356-1.857M17 20H7m10 0v-2c0-.656-.126-1.283-.356-1.857M7 20H2v-2a3 3 0 015.356-1.857M7 20v-2c0-.656.126-1.283.356-1.857m0 0a5.002 5.002 0 019.288 0M15 7a3 3 0 11-6 0 3 3 0 016 0zm6 3a2 2 0 11-4 0 2 2 0 014 0zM7 10a2 2 0 11-4 0 2 2 0 014 0z" />
          </svg>
          <h3 class="mt-4 text-sm font-medium text-gray-900">No admin users found</h3>
          <p class="mt-1 text-sm text-gray-500">Get started by adding your first admin user.</p>
        </div>
      `;
    }
  } catch (error) {
    console.error('Failed to load admin users from SharePoint:', error);
    adminUsers = [];
    
    // Show error message to user
    if (emptyDiv) {
      emptyDiv.innerHTML = `
        <div class="text-center py-12">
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
    filterAdminUsers();
    tableDiv.classList.remove('hidden');
  }
}

function filterAdminUsers() {
  const roleFilter = document.getElementById('admin-role-filter');
  const selectedRole = roleFilter ? roleFilter.value : '';
  
  let filteredUsers = adminUsers;
  
  if (selectedRole) {
    filteredUsers = adminUsers.filter(user => user.role === selectedRole);
  }
  
  renderAdminUsersTable(filteredUsers);
}

function renderAdminUsersTable(usersToRender = adminUsers) {
  const tbody = document.getElementById('admin-users-tbody');
  if (!tbody) return;
  
  tbody.innerHTML = '';
  
  usersToRender.forEach(user => {
    const tr = document.createElement('tr');
    tr.className = 'hover:bg-gray-50 cursor-pointer transition-colors duration-200';
    tr.innerHTML = `
      <td class="px-6 py-4 whitespace-nowrap text-sm font-medium text-gray-900">${escapeHtml(user.name)}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${escapeHtml(user.email)}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${escapeHtml(user.office)}</td>
      <td class="px-6 py-4 whitespace-nowrap">
        <span class="inline-flex items-center rounded-full px-2 py-1 text-xs font-medium ${
          user.role === 'Admin' ? 'bg-blue-100 text-blue-800' :
          'bg-green-100 text-green-800'
        }">${escapeHtml(user.role)}</span>
      </td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${escapeHtml(user.category || '')}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm font-medium">
        <button onclick="deleteAdminUser('${escapeHtml(user.id)}'); event.stopPropagation();" class="text-red-600 hover:text-red-900 font-medium">Delete</button>
      </td>
    `;
    
    // Add click handler for the entire row (except action buttons)
    tr.addEventListener('click', (e) => {
      // Don't trigger row click if clicking on action buttons
      if (e.target.tagName === 'BUTTON') return;
      editAdminUser(user.id);
    });
    
    tbody.appendChild(tr);
  });
  
  // Show/hide table and empty state based on filtered results
  const tableDiv = document.getElementById('admin-users-table');
  const emptyDiv = document.getElementById('admin-empty-state');
  
  if (usersToRender.length === 0 && adminUsers.length > 0) {
    // Filtered but no results
    tableDiv.classList.add('hidden');
    emptyDiv.classList.remove('hidden');
    emptyDiv.innerHTML = `
      <div class="text-center py-12">
        <svg xmlns="http://www.w3.org/2000/svg" class="h-12 w-12 mx-auto text-gray-400" fill="none" viewBox="0 0 24 24" stroke="currentColor">
          <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M21 21l-6-6m2-5a7 7 0 11-14 0 7 7 0 0114 0z" />
        </svg>
        <h3 class="mt-4 text-sm font-medium text-gray-900">No admin users found</h3>
        <p class="mt-1 text-sm text-gray-500">No users match the current filter criteria.</p>
      </div>
    `;
  } else if (usersToRender.length === 0) {
    // No data at all
    tableDiv.classList.add('hidden');
    emptyDiv.classList.remove('hidden');
  } else {
    tableDiv.classList.remove('hidden');
    emptyDiv.classList.add('hidden');
  }
}

// Function to edit an admin user
function editAdminUser(userId) {
  const user = adminUsers.find(u => u.id === userId);
  if (!user) {
    console.error('User not found:', userId);
    return;
  }
  
  // Set edit mode
  isEditMode = true;
  editingUserId = userId;
  
  // Populate form with existing data
  document.getElementById('admin-name').value = user.name;
  document.getElementById('admin-email').value = user.email;
  document.getElementById('admin-office').value = user.office;
  document.getElementById('admin-role').value = user.role;
  
  // Handle multiple categories
  const categorySelect = document.getElementById('admin-category');
  const categories = user.category ? user.category.split('; ').map(c => c.trim()) : [];
  Array.from(categorySelect.options).forEach(option => {
    option.selected = categories.includes(option.value);
  });
  
  // Update form header and button text
  updateFormForEditMode();
  
  // Scroll to form
  document.getElementById('admin-user-form').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

// Function to switch form to add mode
function switchToAddMode() {
  isEditMode = false;
  editingUserId = null;
  selectedUser = null;
  
  // Clear form
  document.getElementById('admin-user-form').reset();
  document.getElementById('selected-user-id').value = '';
  document.getElementById('selected-user-email').value = '';
  
  // Hide dropdown
  document.getElementById('user-dropdown').classList.add('hidden');
  
  // Update form header and button text
  updateFormForAddMode();
}

// Function to update form UI for edit mode
function updateFormForEditMode() {
  const formHeader = document.querySelector('#admin-user-form').closest('.bg-white').querySelector('h3');
  const submitButton = document.querySelector('#admin-user-form button[type="submit"]');
  const clearButton = document.getElementById('admin-clear');
  
  if (formHeader) {
    formHeader.textContent = 'Edit Admin User';
  }
  if (submitButton) {
    submitButton.textContent = 'Update Admin User';
  }
  if (clearButton) {
    clearButton.textContent = 'Cancel Edit';
  }
}

// Function to update form UI for add mode
function updateFormForAddMode() {
  const formHeader = document.querySelector('#admin-user-form').closest('.bg-white').querySelector('h3');
  const submitButton = document.querySelector('#admin-user-form button[type="submit"]');
  const clearButton = document.getElementById('admin-clear');
  
  if (formHeader) {
    formHeader.textContent = 'Add Admin User';
  }
  if (submitButton) {
    submitButton.textContent = 'Save Admin User';
  }
  if (clearButton) {
    clearButton.textContent = 'Clear Form';
  }
}

async function saveAdminUser() {
  // Get selected user info
  const name = document.getElementById('admin-name').value.trim();
  const selectedUserId = document.getElementById('selected-user-id').value;
  const selectedUserEmail = document.getElementById('selected-user-email').value;
  
  // Use form values or selected user info
  const email = document.getElementById('admin-email').value.trim() || selectedUserEmail;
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
  
  try {
    if (!msalInstance) {
      throw new Error('Microsoft 365 authentication is required');
    }
    
    if (!config.adminListId) {
      throw new Error('Admin List ID must be configured before managing users');
    }
    
    // Validate that a user was selected from Office365 if not in edit mode
    if (!isEditMode && !selectedUserId) {
      alert('Please select a user from the Office 365 directory.');
      document.getElementById('admin-name').focus();
      return;
    }
    
    const token = await acquireToken();
    await resolveAdminSiteAndList(token);
    
    if (isEditMode && editingUserId) {
      // Update existing user
      const userIndex = adminUsers.findIndex(u => u.id === editingUserId);
      if (userIndex === -1) {
        throw new Error('User not found for editing');
      }
      
      const sharePointItemId = adminUsers[userIndex].sharePointItemId;
      if (sharePointItemId) {
        // Update in SharePoint
        await graphPatch(`https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items/${sharePointItemId}`, token, {
          fields: {
            Title: name,
            Email: email,
            Office: office,
            Role: role,
            Category: category
          }
        });
      }
      
      // Update local array
      adminUsers[userIndex] = {
        ...adminUsers[userIndex],
        name,
        email,
        office,
        role,
        category
      };
      
      alert('Admin user updated successfully!');
      
    } else {
      // Add new user
      const newUser = {
        id: Date.now().toString(),
        name,
        email,
        office,
        role,
        category
      };
      
      const created = await graphPost(`https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items`, token, {
        fields: {
          Title: name,
          Email: email,
          Office: office,
          Role: role,
          Category: category
        }
      });
      
      newUser.id = created.id;
      newUser.sharePointItemId = created.id;
      console.log('Admin user saved to SharePoint:', created);
      
      adminUsers.push(newUser);
      
      alert('Admin user added successfully!');
    }
    
    // Reset form and mode
    switchToAddMode();
    
    // Apply current filters to the updated list
    filterAdminUsers();
    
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
    
    const response = await fetch(`https://graph.microsoft.com/v1.0/sites/${graphCtx.siteId}/lists/${graphCtx.listId}/items/${userId}`, {
      method: 'DELETE',
      headers: { 'Authorization': `Bearer ${token}` }
    });
    
    if (!response.ok) {
      throw new Error(`Failed to delete user: ${response.status}`);
    }
    
    console.log('Admin user deleted from SharePoint');
    
    adminUsers = adminUsers.filter(user => user.id !== userId);
    
    // Apply current filters to the updated list
    filterAdminUsers();
    
    alert('Admin user deleted successfully!');
    
  } catch (error) {
    console.error('Failed to delete admin user:', error);
    alert('Failed to delete admin user. Please try again.\\n\\nError: ' + error.message);
  }
}

// Initialize page
document.addEventListener('DOMContentLoaded', async () => {
  console.log('DOM loaded, initializing admin-users page...');
  
  // Initialize MSAL with backend configuration
  await initializeMsal();
  
  // Handle redirect result if returning from MSAL redirect
  if (msalInstance) {
    msalInstance.handleRedirectPromise()
      .then((response) => {
        if (response) {
          console.log('Redirect login successful:', response);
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
  
  // Update sidebar logo
  const updateSidebarLogo = () => {
    const logo = document.getElementById('company-logo');
    const stored = localStorage.getItem('companyLogo');
    
    if (logo && stored) {
      logo.src = stored;
      logo.classList.remove('hidden');
    } else if (logo) {
      logo.classList.add('hidden');
    }
  };
  
  // Initialize logo
  updateSidebarLogo();
  
  // Listen for logo changes from settings
  window.addEventListener('logoChanged', (event) => {
    try {
      updateSidebarLogo();
    } catch (error) {
      console.warn('Error updating logo:', error);
    }
  });
  
  // Admin List ID configuration
  const adminListIdInput = document.getElementById('admin-list-id');
  if (adminListIdInput) {
    adminListIdInput.value = config.adminListId;
    adminListIdInput.addEventListener('change', (e) => {
      config.adminListId = e.target.value.trim();
      console.log('Admin List ID updated:', config.adminListId);
      
      // Reset the graph context so it gets updated with new list ID
      graphCtx = { siteId: null, listId: null };
      
      // Reload admin users if a valid ID was entered
      if (config.adminListId) {
        loadAdminUsers();
      }
    });
  }
  
  // Role filter functionality
  const roleFilter = document.getElementById('admin-role-filter');
  if (roleFilter) {
    roleFilter.addEventListener('change', () => {
      filterAdminUsers();
    });
  }
  
  // Form functionality
  const adminClear = document.getElementById('admin-clear');
  const adminForm = document.getElementById('admin-user-form');
  
  if (adminClear) {
    adminClear.addEventListener('click', () => {
      if (isEditMode) {
        // If in edit mode, cancel editing and switch to add mode
        switchToAddMode();
      } else {
        // If in add mode, just clear the form
        adminForm.reset();
      }
    });
  }
  
  // Form submission
  if (adminForm) {
    adminForm.addEventListener('submit', async (e) => {
      e.preventDefault();
      await saveAdminUser();
    });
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
    const authBtn = document.getElementById('auth-btn');
    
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
      
      // Load admin users after successful authentication
      if (config.adminListId) {
        console.log('User authenticated - loading admin users...');
        loadAdminUsers().catch(err => console.error('Failed to load admin users after auth:', err));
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
            // Use proper logout request format
            const logoutRequest = {
              account: msalInstance.getAllAccounts()[0],
              postLogoutRedirectUri: window.location.origin + '/html/index.html'
            };
            await msalInstance.logoutRedirect(logoutRequest);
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

// Make deleteAdminUser function globally available
window.deleteAdminUser = deleteAdminUser;

// Initialize user search when DOM is ready
if (document.readyState === 'loading') {
  document.addEventListener('DOMContentLoaded', () => {
    setTimeout(initializeUserSearch, 100);
  });
} else {
  initializeUserSearch();
}