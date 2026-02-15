/**
 * MSAL Library Loader with Multiple CDN Fallbacks
 * Tries multiple CDN sources before falling back to local copy
 */

(function() {
  'use strict';
  
  const MSAL_VERSION = '2.38.0';
  const CDN_SOURCES = [
    `https://alcdn.msauth.net/browser/${MSAL_VERSION}/js/msal-browser.min.js`,
    `https://cdn.jsdelivr.net/npm/@azure/msal-browser@${MSAL_VERSION}/lib/msal-browser.min.js`,
    `https://unpkg.com/@azure/msal-browser@${MSAL_VERSION}/lib/msal-browser.min.js`,
    '../js/vendor/msal-browser.min.js' // Local fallback
  ];
  
  let currentIndex = 0;
  
  function loadScript(src) {
    return new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = src;
      script.async = false;
      
      script.onload = () => {
        // Check if MSAL actually loaded
        if (typeof msal !== 'undefined') {
          console.log(`✅ MSAL loaded successfully from: ${src}`);
          resolve();
        } else {
          console.warn(`⚠️ Script loaded but MSAL not available from: ${src}`);
          reject(new Error('MSAL not available'));
        }
      };
      
      script.onerror = () => {
        console.warn(`❌ Failed to load MSAL from: ${src}`);
        reject(new Error(`Failed to load: ${src}`));
      };
      
      document.head.appendChild(script);
    });
  }
  
  async function tryLoadMsal() {
    if (currentIndex >= CDN_SOURCES.length) {
      console.error('❌ All MSAL sources failed to load');
      return false;
    }
    
    const source = CDN_SOURCES[currentIndex];
    console.log(`Attempting to load MSAL from: ${source}`);
    
    try {
      await loadScript(source);
      return true;
    } catch (error) {
      currentIndex++;
      return await tryLoadMsal();
    }
  }
  
  // Start loading MSAL
  window.msalLoaderReady = tryLoadMsal();
  
})();
