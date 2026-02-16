// Secure Configuration Server
// This server provides configuration to the frontend securely

const express = require('express');
const cors = require('cors');
const path = require('path');
require('dotenv').config();

const app = express();
const PORT = process.env.PORT || 3000;

// CORS configuration - restrict to your domain in production
const corsOptions = {
  origin: process.env.ALLOWED_ORIGINS?.split(',') || ['http://localhost:5500', 'http://127.0.0.1:5500'],
  credentials: true,
  optionsSuccessStatus: 200
};

app.use(cors(corsOptions));
app.use(express.json());

// Serve static files from the project root
app.use(express.static(path.join(__dirname, '..')));

// Root route - redirect to index.html
app.get('/', (req, res) => {
  res.redirect('/html/index.html');
});

// Health check endpoint
app.get('/api/health', (req, res) => {
  res.json({ status: 'ok', timestamp: new Date().toISOString() });
});

// Secure configuration endpoint
// In production, add authentication middleware here
app.get('/api/config', (req, res) => {
  // TODO: Add authentication check here
  // Example: Verify user is authenticated via session or JWT
  
  // Validate required environment variables
  const requiredVars = ['MSAL_CLIENT_ID', 'MSAL_TENANT_ID', 'SHAREPOINT_SITE_ID', 'REQUESTS_LIST_ID'];
  const missing = requiredVars.filter(varName => !process.env[varName]);
  
  if (missing.length > 0) {
    console.error('Missing required environment variables:', missing);
    return res.status(500).json({ 
      error: 'Server configuration incomplete',
      message: 'The server is not properly configured. Contact your administrator.'
    });
  }

  // Return configuration
  res.json({
    msalClientId: process.env.MSAL_CLIENT_ID,
    msalTenantId: process.env.MSAL_TENANT_ID,
    sharepointSiteId: process.env.SHAREPOINT_SITE_ID,
    requestsListId: process.env.REQUESTS_LIST_ID,
    adminListId: process.env.ADMIN_LIST_ID || '' // Optional
  });
});

// Admin-only configuration update endpoint
// This allows admins to update the admin list ID dynamically
app.post('/api/config/admin-list', (req, res) => {
  // TODO: Add admin authentication check here
  // Verify user has admin permissions
  
  const { adminListId } = req.body;
  
  if (!adminListId) {
    return res.status(400).json({ error: 'Admin List ID is required' });
  }
  
  // In production, store this in a database or secure storage
  // For now, we'll just validate the format
  const guidRegex = /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i;
  if (!guidRegex.test(adminListId)) {
    return res.status(400).json({ error: 'Invalid List ID format' });
  }
  
  // Update environment variable (persists only during server runtime)
  process.env.ADMIN_LIST_ID = adminListId;
  
  res.json({ 
    success: true, 
    message: 'Admin List ID updated successfully',
    adminListId 
  });
});

// Error handling middleware
app.use((err, req, res, next) => {
  console.error('Server error:', err);
  res.status(500).json({ 
    error: 'Internal server error',
    message: 'An unexpected error occurred'
  });
});

// 404 handler
app.use((req, res) => {
  res.status(404).json({ error: 'Not found' });
});

// Start server
app.listen(PORT, () => {
  console.log(`✅ Configuration server running on http://localhost:${PORT}`);
  console.log(`📁 Serving static files from: ${path.join(__dirname, '..')}`);
  console.log(`🔒 CORS allowed origins: ${corsOptions.origin.join(', ')}`);
  console.log(`\n🌐 Access your application at: http://localhost:${PORT}/html/index.html`);
});
