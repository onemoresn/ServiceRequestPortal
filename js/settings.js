// Settings page functionality
// MSAL configuration is now loaded dynamically from backend API via AppConfig
const GRAPH_SCOPES = ['https://graph.microsoft.com/Sites.ReadWrite.All', 'https://graph.microsoft.com/User.Read'];

let msalInstance;
let currentLogo = null;

// Initialize MSAL with configuration from backend
async function initializeMSAL() {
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
    
    const msalConfig = await AppConfig.getMsalConfig();
    
    const fullConfig = {
      auth: msalConfig,
      cache: {
        cacheLocation: 'sessionStorage',
        storeAuthStateInCookie: false
      },
      system: {
        allowNativeBroker: false
      }
    };
    
    msalInstance = new msal.PublicClientApplication(fullConfig);
    await msalInstance.initialize();
    console.log('✅ MSAL initialized with backend configuration');
    return msalInstance;
  } catch (error) {
    console.error('Failed to initialize MSAL:', error);
    return null;
  }
}

// Settings management object
const Settings = {
  // Interface settings functionality
  interface: {
    init() {
      this.loadInterfaceSettings();
      
      const saveBtn = document.getElementById('save-interface');
      
      if (saveBtn) {
        saveBtn.addEventListener('click', () => {
          this.saveInterfaceSettings();
        });
      }
    },
    
    loadInterfaceSettings() {
      const hideConfigButton = document.getElementById('hide-config-button');
      
      if (hideConfigButton) {
        const isHidden = localStorage.getItem('hideConfigButton') === 'true';
        hideConfigButton.checked = isHidden;
      }
    },
    
    saveInterfaceSettings() {
      const hideConfigButton = document.getElementById('hide-config-button');
      
      if (hideConfigButton) {
        localStorage.setItem('hideConfigButton', hideConfigButton.checked.toString());
        
        // Broadcast change to other windows/tabs
        window.dispatchEvent(new CustomEvent('interfaceSettingsChanged', {
          detail: { hideConfigButton: hideConfigButton.checked }
        }));
        
        alert('Interface settings saved successfully! Please refresh the Home page to see changes.');
      }
    }
  },
  
  // Logo management functionality
  logo: {
    init() {
      const uploadBtn = document.getElementById('logo-upload-btn');
      const uploadInput = document.getElementById('logo-upload');
      const removeBtn = document.getElementById('remove-logo');
      const saveBtn = document.getElementById('save-logo');
      const preview = document.getElementById('logo-preview');
      
      if (!uploadBtn || !uploadInput || !removeBtn || !saveBtn || !preview) {
        console.warn('Some logo elements not found, skipping logo initialization');
        return;
      }
      
      uploadBtn.addEventListener('click', () => {
        uploadInput.click();
      });
      
      uploadInput.addEventListener('change', (e) => {
        this.handleFileUpload(e);
      });
      
      removeBtn.addEventListener('click', () => {
        this.removeLogo();
      });
      
      saveBtn.addEventListener('click', () => {
        this.saveChanges();
      });
      
      // Load existing logo
      this.loadCurrentLogo();
    },
    
    handleFileUpload(event) {
      const file = event.target.files[0];
      if (!file) return;
      
      // Validate file
      if (!file.type.startsWith('image/')) {
        alert('Please select a valid image file.');
        return;
      }
      
      if (file.size > 2 * 1024 * 1024) { // 2MB
        alert('File size must be less than 2MB.');
        return;
      }
      
      const reader = new FileReader();
      reader.onload = (e) => {
        currentLogo = e.target.result;
        this.updatePreview(currentLogo);
        this.updateButtonStates(true);
      };
      reader.readAsDataURL(file);
    },
    
    updatePreview(logoData) {
      const preview = document.getElementById('logo-preview');
      
      if (logoData) {
        preview.innerHTML = `<img src="${logoData}" alt="Company Logo" class="w-full h-full object-cover rounded-lg">`;
      } else {
        preview.innerHTML = `
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="currentColor" class="w-6 h-6 text-gray-400">
            <path fill-rule="evenodd" d="M1.5 6a2.25 2.25 0 0 1 2.25-2.25h16.5A2.25 2.25 0 0 1 22.5 6v12a2.25 2.25 0 0 1-2.25 2.25H3.75A2.25 2.25 0 0 1 1.5 18V6ZM3 16.06V18c0 .414.336.75.75.75h16.5A.75.75 0 0 0 21 18v-1.94l-2.69-2.689a1.5 1.5 0 0 0-2.12 0l-.88.879.97.97a.75.75 0 1 1-1.06 1.06l-5.16-5.159a1.5 1.5 0 0 0-2.12 0L3 16.061Zm10.125-7.81a1.125 1.125 0 1 1 2.25 0 1.125 1.125 0 0 1-2.25 0Z" clip-rule="evenodd"/>
          </svg>
        `;
      }
    },
    
    removeLogo() {
      currentLogo = null;
      this.updatePreview(null);
      this.updateButtonStates(true);
      const uploadInput = document.getElementById('logo-upload');
      if (uploadInput) {
        uploadInput.value = '';
      }
    },
    
    updateButtonStates(hasChanges) {
      const removeBtn = document.getElementById('remove-logo');
      const saveBtn = document.getElementById('save-logo');
      
      if (removeBtn) {
        removeBtn.disabled = !currentLogo;
      }
      if (saveBtn) {
        saveBtn.disabled = !hasChanges;
      }
    },
    
    saveChanges() {
      if (currentLogo !== null) {
        localStorage.setItem('companyLogo', currentLogo);
      } else {
        localStorage.removeItem('companyLogo');
      }
      
      // Broadcast logo change to all open pages
      window.dispatchEvent(new CustomEvent('logoChanged', { 
        detail: { logoData: currentLogo } 
      }));
      
      this.updateButtonStates(false);
      alert('Logo settings saved successfully!');
    },
    
    loadCurrentLogo() {
      const stored = localStorage.getItem('companyLogo');
      if (stored) {
        currentLogo = stored;
        this.updatePreview(stored);
        this.updateButtonStates(false);
      }
    }
  }
};

// Authentication functionality (shared across pages)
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
    await msalInstance.loginRedirect({
      scopes: GRAPH_SCOPES
    });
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
    if (error instanceof msal.InteractionRequiredAuthError) {
      await msalInstance.acquireTokenRedirect({
        scopes: GRAPH_SCOPES
      });
      throw new Error('Redirect initiated for token acquisition');
    }
    throw error;
  }
}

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
    
    if (!msalInstance) {
      console.log('MSAL not available');
      return;
    }

    const accounts = msalInstance.getAllAccounts();
    console.log('Accounts found:', accounts.length);

    if (accounts.length > 0) {
      const account = accounts[0];
      console.log('Account details:', account);
      
      // Update UI for signed in state
      if (userName) userName.textContent = account.name || account.username;
      if (userProfile) userProfile.classList.remove('hidden');
      if (userProfile) userProfile.classList.add('flex');
      if (authBtn) {
        authBtn.textContent = 'Sign Out';
        authBtn.setAttribute('data-action', 'sign-out');
      }

      // Load user photo
      const photoUrl = await getUserPhoto();
      if (photoUrl && userPhoto) {
        userPhoto.style.backgroundImage = `url(${photoUrl})`;
        userPhoto.style.backgroundSize = 'cover';
        userPhoto.style.backgroundPosition = 'center';
      } else if (userPhoto) {
        // Fallback to initials
        const initials = account.name 
          ? account.name.split(' ').map(n => n[0]).join('').toUpperCase()
          : account.username.charAt(0).toUpperCase();
        userPhoto.textContent = initials;
        userPhoto.style.backgroundColor = '#6B7280';
        userPhoto.style.color = '#FFFFFF';
        userPhoto.style.display = 'flex';
        userPhoto.style.alignItems = 'center';
        userPhoto.style.justifyContent = 'center';
        userPhoto.style.fontSize = '0.75rem';
        userPhoto.style.fontWeight = '600';
      }
    } else {
      console.log('No authenticated accounts');
      
      // Update UI for signed out state
      if (userProfile) userProfile.classList.add('hidden');
      if (userProfile) userProfile.classList.remove('flex');
      if (authBtn) {
        authBtn.textContent = 'Sign In';
        authBtn.setAttribute('data-action', 'sign-in');
      }
    }
  } catch (error) {
    console.error('Error updating auth state:', error);
  }
}

// Logo update functionality for other pages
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

// Page initialization
document.addEventListener('DOMContentLoaded', async () => {
  console.log('Settings page loading...');

  try {
    // Initialize MSAL with backend configuration
    await initializeMSAL();
    
    // Handle MSAL redirect
    if (msalInstance) {
      await msalInstance.handleRedirectPromise();
    }
    
    // Initialize settings controls (no system config display needed)
    Settings.interface.init();
    Settings.logo.init();
    
    // Initialize authentication state
    await updateAuthState();
    
    // Update sidebar logo
    updateSidebarLogo();
    
    // Set up auth button event listener
    const authBtn = document.getElementById('auth-btn');
    if (authBtn) {
      authBtn.addEventListener('click', async () => {
        const action = authBtn.getAttribute('data-action');
        if (action === 'sign-in') {
          await msalLogin();
        } else if (action === 'sign-out') {
          if (msalInstance) {
            const logoutRequest = {
              account: msalInstance.getAllAccounts()[0],
              postLogoutRedirectUri: window.location.origin + '/html/settings.html'
            };
            await msalInstance.logoutRedirect(logoutRequest);
          }
        }
      });
    }
    
    // Listen for logo changes from this or other pages
    window.addEventListener('logoChanged', (event) => {
      updateSidebarLogo();
    });
    
  } catch (error) {
    console.error('Failed to initialize settings page:', error);
  }
});

// Export for potential use by other scripts
window.Settings = Settings;