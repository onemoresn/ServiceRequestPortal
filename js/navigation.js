// Shared navigation highlighting script
// This handles automatic highlighting of the current page in the sidebar navigation

/**
 * Initialize navigation highlighting based on current page
 */
function initializeNavigation() {
  // Wait for DOM to be ready
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', setupNavigation);
  } else {
    setupNavigation();
  }
}

function setupNavigation() {
  // Get current page filename
  const currentPage = window.location.pathname.split('/').pop() || 'index.html';
  
  // Navigation mapping
  const navMap = {
    'index.html': 'nav-home',
    'requests.html': 'nav-requests', 
    'admin-users.html': 'nav-admin-users',
    'dashboard.html': 'nav-dashboard',
    'settings.html': 'nav-settings'
  };

  // Remove active state from all navigation items
  const allNavItems = document.querySelectorAll('[data-nav-item]');
  allNavItems.forEach(item => {
    setInactiveState(item);
  });

  // Set active state for current page
  const activeNavId = navMap[currentPage];
  if (activeNavId) {
    const activeNavItem = document.getElementById(activeNavId);
    if (activeNavItem) {
      setActiveState(activeNavItem);
    }
  }

  console.log(`Navigation initialized for page: ${currentPage}`);
}

/**
 * Set navigation item to active state
 */
function setActiveState(navItem) {
  // Update link classes
  navItem.className = 'group flex items-center gap-3 px-3 py-2 text-sm font-medium rounded-md text-white bg-blue-600 hover:bg-blue-700';
  
  // Update icon color
  const icon = navItem.querySelector('svg');
  if (icon) {
    icon.className = 'h-5 w-5 text-white';
  }
  
  // Update aria-current for accessibility
  navItem.setAttribute('aria-current', 'page');
}

/**
 * Set navigation item to inactive state
 */
function setInactiveState(navItem) {
  // Update link classes
  navItem.className = 'group flex items-center gap-3 px-3 py-2 text-sm font-medium rounded-md text-gray-900 hover:bg-gray-100';
  
  // Update icon color
  const icon = navItem.querySelector('svg');
  if (icon) {
    icon.className = 'h-5 w-5 text-gray-500 group-hover:text-gray-700';
  }
  
  // Remove aria-current
  navItem.removeAttribute('aria-current');
}

/**
 * Highlight specific navigation item programmatically
 */
function highlightNavItem(navId) {
  // Remove active state from all items
  const allNavItems = document.querySelectorAll('[data-nav-item]');
  allNavItems.forEach(item => {
    setInactiveState(item);
  });
  
  // Set active state for specified item
  const targetItem = document.getElementById(navId);
  if (targetItem) {
    setActiveState(targetItem);
  }
}

// Initialize navigation when script loads
initializeNavigation();

// Make functions globally available
window.navigationUtils = {
  highlightNavItem,
  setupNavigation,
  setActiveState,
  setInactiveState
};