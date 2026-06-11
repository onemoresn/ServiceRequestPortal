// Secure Configuration Management
// Fetches configuration from backend API instead of localStorage

const AppConfig = {
  _config: null,
  _loading: null,
  _loadAttempts: 0,
  MAX_RETRIES: 3,

  // API endpoint - adjust based on your deployment
  API_BASE_URL: window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1'
    ? 'http://localhost:3000'
    : window.location.origin,

  /**
   * Load configuration from backend API
   * @returns {Promise<Object>} Configuration object
   */
  async load() {
    // Return cached config if already loaded
    if (this._config) {
      return this._config;
    }

    // Return existing load promise if already loading
    if (this._loading) {
      return this._loading;
    }

    // Check localStorage first
    const local = this._loadFromLocalStorage();
    if (local) {
      this._config = local;
      console.log('✅ Configuration loaded from localStorage');
      // Refresh from backend in the background only when a backend is likely present
      // (i.e. same origin, not a static file dev server on a different port)
      const sameOrigin = window.location.origin === this.API_BASE_URL;
      if (sameOrigin) {
        this._fetchConfig().then(remote => {
          this._config = remote;
          console.log('✅ Configuration refreshed from backend');
        }).catch(() => { /* backend unavailable — localStorage copy is fine */ });
      }
      return this._config;
    }

    // No config stored yet — user needs to configure the app in Settings
    throw new Error('Not configured');
  },

  /**
   * Internal method to fetch config with retry logic
   * @private
   */
  async _fetchConfig() {
    const maxRetries = this.MAX_RETRIES;
    let lastError;

    for (let attempt = 0; attempt < maxRetries; attempt++) {
      try {
        const response = await fetch(`${this.API_BASE_URL}/api/config`, {
          method: 'GET',
          headers: {
            'Content-Type': 'application/json'
          },
          credentials: 'same-origin',
          cache: 'no-cache'
        });

        if (!response.ok) {
          const errorData = await response.json().catch(() => ({}));
          throw new Error(errorData.message || `HTTP ${response.status}: ${response.statusText}`);
        }

        const config = await response.json();
        
        // Validate required fields
        if (!config.msalClientId || !config.msalTenantId || !config.sharepointSiteId || !config.requestsListId) {
          throw new Error('Configuration missing required fields');
        }

        return config;
      } catch (error) {
        lastError = error;
        console.warn(`Configuration load attempt ${attempt + 1}/${maxRetries} failed:`, error.message);
        
        // Wait before retrying (exponential backoff)
        if (attempt < maxRetries - 1) {
          await new Promise(resolve => setTimeout(resolve, Math.pow(2, attempt) * 1000));
        }
      }
    }

    // All retries failed
    throw new Error(`Failed to load configuration after ${maxRetries} attempts: ${lastError.message}`);
  },

  /**
   * Load configuration from localStorage (fallback when backend is unavailable)
   * @private
   */
  _loadFromLocalStorage() {
    try {
      const raw = localStorage.getItem('srp_msal_config');
      if (!raw) return null;
      const local = JSON.parse(raw);
      if (!local.clientId || !local.tenantId) return null;
      return {
        msalClientId:     local.clientId,
        msalTenantId:     local.tenantId,
        sharepointSiteId: local.sharepointSiteId || '',
        requestsListId:   local.requestsListId   || '',
        adminListId:      local.adminListId       || '',
      };
    } catch { return null; }
  },

  /**
   * Get a specific configuration value
   * @param {string} key - Configuration key to retrieve
   * @returns {Promise<any>} Configuration value
   */
  async get(key) {
    const config = await this.load();
    return config[key];
  },

  /**
   * Check if configuration is loaded and valid
   * @returns {Promise<boolean>} True if configuration is valid
   */
  async isConfigured() {
    try {
      const config = await this.load();
      return !!(
        config.msalClientId &&
        config.msalTenantId &&
        config.sharepointSiteId &&
        config.requestsListId
      );
    } catch (error) {
      console.error('Configuration check failed:', error);
      return false;
    }
  },

  /**
   * Get MSAL configuration object
   * @returns {Promise<Object>} MSAL configuration
   */
  async getMsalConfig() {
    const config = await this.load();
    
    // Determine redirect URI based on environment
    const getRedirectUri = () => {
      const currentOrigin = window.location.origin;
      
      // For local development - use localhost format for Azure AD compatibility
      if (currentOrigin.includes('localhost') || currentOrigin.includes('127.0.0.1')) {
        const port = window.location.port || '3000';
        const protocol = window.location.protocol;
        return `${protocol}//localhost:${port}/html/index.html`;
      }
      
      // For production - use root path
      // Azure AD redirect URIs should be registered as: https://yourdomain.com/
      return `${currentOrigin}/`;
    };

    return {
      clientId: config.msalClientId,
      authority: `https://login.microsoftonline.com/${config.msalTenantId}`,
      redirectUri: getRedirectUri(),
      postLogoutRedirectUri: getRedirectUri()
    };
  },

  /**
   * Get SharePoint configuration object
   * @returns {Promise<Object>} SharePoint configuration
   */
  async getSharePointConfig() {
    const config = await this.load();
    return {
      siteId: config.sharepointSiteId,
      requestsListId: config.requestsListId,
      adminListId: config.adminListId || ''
    };
  },

  /**
   * Update admin list ID (requires admin privileges on backend)
   * @param {string} adminListId - New admin list ID
   * @returns {Promise<boolean>} True if update successful
   */
  async updateAdminListId(adminListId) {
    try {
      const response = await fetch(`${this.API_BASE_URL}/api/config/admin-list`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json'
        },
        credentials: 'same-origin',
        body: JSON.stringify({ adminListId })
      });

      if (!response.ok) {
        const errorData = await response.json().catch(() => ({}));
        throw new Error(errorData.error || 'Failed to update admin list ID');
      }

      // Invalidate cache to force reload
      this._config = null;
      
      return true;
    } catch (error) {
      console.error('Failed to update admin list ID:', error);
      throw error;
    }
  },

  /**
   * Clear cached configuration (force reload on next access)
   */
  clearCache() {
    this._config = null;
    this._loading = null;
    console.log('Configuration cache cleared');
  },

  /**
   * Show user-friendly error message
   * @param {Error} error - Error object
   */
  showConfigError(error) {
    const errorMessage = document.getElementById('config-error-alert');
    if (errorMessage) {
      const errorText = errorMessage.querySelector('p');
      if (errorText) {
        errorText.textContent = `Configuration Error: ${error.message}. Please contact your administrator.`;
      }
      errorMessage.classList.remove('hidden');
    }
  },

  /**
   * Clean up old localStorage configuration values (migration from old system)
   */
  cleanupOldConfig() {
    const oldKeys = [
      'msalClientId',
      'msalTenantId',
      'sharepointSiteId',
      'sharepointRequestsListId',
      'sharepointAdminListId'
    ];
    
    let cleaned = false;
    oldKeys.forEach(key => {
      if (localStorage.getItem(key)) {
        localStorage.removeItem(key);
        cleaned = true;
      }
    });
    
    if (cleaned) {
      console.log('🧹 Cleaned up old localStorage configuration values');
    }
  }
};

// Clean up old configuration on load
AppConfig.cleanupOldConfig();

// Make AppConfig globally available
window.AppConfig = AppConfig;

// Pre-load configuration only if the user has already configured the app
if (AppConfig._loadFromLocalStorage()) {
  AppConfig.load().catch(() => { /* silent — not configured yet */ });
}
