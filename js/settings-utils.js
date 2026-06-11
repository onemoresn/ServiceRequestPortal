// Common settings and theme utilities for Service Request Portal
// This script should be loaded on all pages to handle dark mode and logo

(function() {
  'use strict';

  // Dark mode functionality
  const DarkMode = {
    init() {
      // Only initialize if DOM is available
      if (!document.documentElement || !document.body) {
        return;
      }
      
      // Apply dark mode immediately if it was previously enabled
      const isDarkMode = localStorage.getItem('darkMode') === 'true';
      if (isDarkMode) {
        this.enable();
      }
      
      // Listen for dark mode changes from settings page (same window)
      window.addEventListener('themeChanged', (e) => {
        if (e.detail.darkMode) {
          this.enable();
        } else {
          this.disable();
        }
      });
      
      // Listen for dark mode changes from other windows/tabs
      window.addEventListener('storage', (e) => {
        if (e.key === 'darkMode') {
          if (e.newValue === 'true') {
            this.enable();
          } else {
            this.disable();
          }
        }
      });
    },
    
    enable() {
      if (document.documentElement && document.body) {
        document.documentElement.classList.add('dark');
        document.body.classList.add('dark');
      }
    },
    
    disable() {
      if (document.documentElement && document.body) {
        document.documentElement.classList.remove('dark');
        document.body.classList.remove('dark');
      }
    }
  };

  // Config button visibility functionality
  const ConfigButton = {
    init() {
      this.applyVisibility();

      // React to changes saved from the settings page (same tab)
      window.addEventListener('interfaceSettingsChanged', () => {
        this.applyVisibility();
      });

      // React to changes saved from another tab
      window.addEventListener('storage', (e) => {
        if (e.key === 'hideConfigButton') {
          this.applyVisibility();
        }
      });
    },

    applyVisibility() {
      const btn = document.getElementById('config-btn');
      if (!btn) return;
      const isHidden = localStorage.getItem('hideConfigButton') === 'true';
      btn.classList.toggle('hidden', isHidden);
    }
  };

  // Logo functionality
  const Logo = {
    init() {
      // Apply logo immediately if one exists
      this.updateSidebarLogo();
      
      // Listen for logo changes from settings page
      window.addEventListener('storage', (e) => {
        if (e.key === 'companyLogo') {
          this.updateSidebarLogo();
        }
      });
      
      // Listen for logo changes from same page (settings page)
      window.addEventListener('logoChanged', () => {
        this.updateSidebarLogo();
      });
    },
    
    updateSidebarLogo() {
      try {
        const logo = document.getElementById('company-logo');
        const stored = localStorage.getItem('companyLogo');
        
        if (logo && stored) {
          logo.src = stored;
          logo.classList.remove('hidden');
        } else if (logo) {
          logo.classList.add('hidden');
        }
      } catch (error) {
        console.warn('Error updating sidebar logo:', error);
      }
    }
  };

  // Initialize when DOM is ready
  function initialize() {
    DarkMode.init();
    Logo.init();
    ConfigButton.init();
  }

  // Only initialize when DOM is ready - remove immediate call
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', initialize);
  } else {
    // DOM is already ready
    initialize();
  }

  // Export utilities to global scope for debugging
  window.SettingsUtils = {
    DarkMode,
    Logo,
    ConfigButton
  };

})();