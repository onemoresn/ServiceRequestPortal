# CI/CD Pipeline Setup Guide for Azure DevOps

This guide walks you through setting up an automated CI/CD pipeline to deploy the Service Request Portal to Azure App Service.

---

## Prerequisites

- ✅ Azure subscription
- ✅ Azure DevOps organization
- ✅ Code pushed to Azure Repos (completed)
- ✅ Node.js application (completed)

---

## Step 1: Create Azure App Service

### Option A: Via Azure Portal

1. **Navigate to Azure Portal**: https://portal.azure.com
2. **Create Resource** → Search for "App Service" → **Create**
3. **Configure Basic Settings:**
   - **Resource Group:** Create new or use existing (e.g., `rg-servicerequest-prod`)
   - **Name:** `service-request-portal` (must be globally unique)
   - **Publish:** Code
   - **Runtime stack:** Node 18 LTS
   - **Operating System:** Linux
   - **Region:** Choose closest to your users
   - **Pricing Plan:** Choose appropriate tier (B1 or higher recommended)
4. **Review + Create** → **Create**

### Option B: Via Azure CLI (PowerShell)

```powershell
# Login to Azure
az login

# Create resource group
az group create --name rg-servicerequest-prod --location eastus

# Create App Service Plan
az appservice plan create `
  --name plan-servicerequest `
  --resource-group rg-servicerequest-prod `
  --sku B1 `
  --is-linux

# Create Web App
az webapp create `
  --name service-request-portal `
  --resource-group rg-servicerequest-prod `
  --plan plan-servicerequest `
  --runtime "NODE:18-lts"
```

---

## Step 2: Configure App Service Environment Variables

Your app needs environment variables from `.env`. Set them in App Service:

### Via Azure Portal:

1. Go to your **App Service** → **Configuration** → **Application settings**
2. Click **+ New application setting** for each:
   - `MSAL_CLIENT_ID` = your Azure AD app client ID
   - `MSAL_TENANT_ID` = your tenant ID
   - `SHAREPOINT_SITE_ID` = your SharePoint site ID
   - `REQUESTS_LIST_ID` = your SharePoint list ID
   - `ADMIN_LIST_ID` = your admin list ID
   - `PORT` = 8080 (or 3000)
   - `NODE_ENV` = production
3. Click **Save**

### Via Azure CLI:

```powershell
az webapp config appsettings set `
  --name service-request-portal `
  --resource-group rg-servicerequest-prod `
  --settings `
    MSAL_CLIENT_ID="your-client-id" `
    MSAL_TENANT_ID="your-tenant-id" `
    SHAREPOINT_SITE_ID="your-site-id" `
    REQUESTS_LIST_ID="your-list-id" `
    ADMIN_LIST_ID="your-admin-list-id" `
    PORT="8080" `
    NODE_ENV="production"
```

---

## Step 3: Create Azure Service Connection in Azure DevOps

1. **Open Azure DevOps**: https://dev.azure.com/KaviTek
2. Navigate to **Project Settings** (bottom left) → **Service connections**
3. Click **+ New service connection**
4. Select **Azure Resource Manager** → **Next**
5. Choose **Service principal (automatic)** → **Next**
6. **Configure:**
   - **Scope level:** Subscription
   - **Subscription:** Select your Azure subscription
   - **Resource group:** Select `rg-servicerequest-prod`
   - **Service connection name:** `Azure-ServiceConnection`
   - ☑ **Grant access permission to all pipelines**
7. Click **Save**

---

## Step 4: Create Azure Pipeline

### Method 1: Using Azure DevOps UI (Recommended)

1. **Navigate to Pipelines** → **Create Pipeline**
2. **Where is your code?** → Select **Azure Repos Git**
3. **Select repository:** `TEST_ServiceRequest`
4. **Configure your pipeline:** Select **Existing Azure Pipelines YAML file**
5. **Select:** Branch: `master`, Path: `/azure-pipelines.yml`
6. **Review** the pipeline configuration
7. **Update variables** in the YAML if needed:
   ```yaml
   variables:
     azureSubscription: 'Azure-ServiceConnection'  # Match your service connection name
     webAppName: 'service-request-portal'          # Match your app name
   ```
8. Click **Save and run**

### Method 2: Manual Configuration

If you need to customize the pipeline further:

1. Go to **Pipelines** → **New Pipeline**
2. Select **Azure Repos Git**
3. Select your repository
4. Choose **Node.js Express Web App to Linux on Azure**
5. Select your subscription and web app name
6. Azure DevOps will generate a YAML file (replace it with our custom one)

---

## Step 5: Configure Pipeline Variables (Optional Secrets)

For sensitive values that shouldn't be in YAML:

1. **Pipelines** → Select your pipeline → **Edit**
2. Click **Variables** (top right)
3. **+ Add** new variables:
   - Name: `MSAL_CLIENT_ID`, Value: `your-client-id`, ☑ **Keep this value secret**
   - Name: `MSAL_TENANT_ID`, Value: `your-tenant-id`
   - etc.
4. **Save**

Reference in YAML:
```yaml
- task: AzureAppServiceSettings@1
  inputs:
    appSettings: |
      [
        {
          "name": "MSAL_CLIENT_ID",
          "value": "$(MSAL_CLIENT_ID)",
          "slotSetting": false
        }
      ]
```

---

## Step 6: Update Azure AD App Registration Redirect URI

**Important:** Update your Azure AD app to allow the new production URL:

1. **Azure Portal** → **Azure Active Directory** → **App registrations**
2. Select your app → **Authentication**
3. **Add platform** or edit existing → **Web**
4. **Redirect URIs:** Add:
   - `https://service-request-portal.azurewebsites.net/html/index.html`
   - `https://service-request-portal.azurewebsites.net/html/dashboard.html`
5. **Save**

---

## Step 7: Test the Pipeline

### Automatic Trigger:

1. Make any change to your code
2. Commit and push:
   ```powershell
   git add .
   git commit -m "Test CI/CD pipeline"
   git push
   ```
3. Pipeline will automatically trigger!

### Manual Trigger:

1. **Pipelines** → Select your pipeline
2. Click **Run pipeline**
3. Select branch (`master`) → **Run**

---

## Step 8: Monitor Deployment

1. **Pipelines** → **Runs** → Click on your run
2. Monitor stages:
   - ✅ **Build and Test** (installs dependencies, runs tests, creates artifact)
   - ✅ **Deploy to Azure** (deploys to App Service)
3. View logs by clicking on each task
4. Once complete, visit: `https://service-request-portal.azurewebsites.net`

---

## Pipeline Features

### ✅ What the Pipeline Does:

1. **Triggers automatically** on commits to `master` or `main` branch
2. **Installs Node.js** version 18.x
3. **Installs dependencies** (`npm install`)
4. **Runs tests** (`npm test`)
5. **Creates deployment package** (excludes node_modules, .git, .env)
6. **Publishes artifact** for deployment
7. **Deploys to Azure App Service** using Linux runtime
8. **Configures app settings** for Node.js

### 🔧 Customization Options:

#### Add Build Validation:
```yaml
- script: |
    npm run lint
    npm run build
  displayName: 'Lint and Build'
```

#### Add Multiple Environments:
```yaml
# Deploy to staging first
- stage: DeployStaging
  jobs:
    - deployment: DeployToStaging
      environment: 'staging'
      # ... deploy to staging app

# Deploy to production with approval
- stage: DeployProduction
  dependsOn: DeployStaging
  jobs:
    - deployment: DeployToProduction
      environment: 'production'  # Add approval gate here
```

#### Add Approval Gates:

1. **Pipelines** → **Environments**
2. Create or select **production** environment
3. **⋯ menu** → **Approvals and checks**
4. **+ Add** → **Approvals**
5. Add approvers (e.g., yourself)
6. **Create**

Now production deploys require manual approval!

---

## Troubleshooting

### Issue: "Service connection not found"

**Solution:** Update `azureSubscription` variable in `azure-pipelines.yml` to match your service connection name exactly.

### Issue: "App failed to start"

**Solution:** 
1. Check **Log stream** in Azure App Service
2. Verify `package.json` has correct start script
3. Verify environment variables are set
4. Check `PORT` is set correctly (Azure uses 8080 by default)

### Issue: "Authentication fails after deployment"

**Solution:**
1. Verify redirect URIs in Azure AD match production URL
2. Check MSAL configuration variables in App Service settings
3. Clear browser cache/cookies

### Issue: "Pipeline fails at npm install"

**Solution:**
1. Check `package-lock.json` is committed
2. Verify Node.js version compatibility
3. Check for platform-specific dependencies

---

## Monitoring and Maintenance

### View Application Logs:

```powershell
# Stream logs
az webapp log tail --name service-request-portal --resource-group rg-servicerequest-prod

# Download logs
az webapp log download --name service-request-portal --resource-group rg-servicerequest-prod
```

### Enable Application Insights (Recommended):

1. **App Service** → **Application Insights** → **Turn on**
2. Monitor:
   - Response times
   - Failed requests
   - Dependency calls (SharePoint API)
   - Custom events

---

## Next Steps

1. ✅ **Set up staging environment** for testing before production
2. ✅ **Configure custom domain** (e.g., `requests.kavitek.com`)
3. ✅ **Enable SSL certificate** (free with App Service)
4. ✅ **Set up monitoring alerts** in Azure Monitor
5. ✅ **Configure autoscaling** if needed
6. ✅ **Add deployment slots** for zero-downtime deployments

---

## Deployment Workflow

```
Developer makes changes
        ↓
Commit & Push to master
        ↓
Pipeline Triggered Automatically
        ↓
Build Stage (npm install, test)
        ↓
Create Artifact (zip package)
        ↓
Deploy Stage (approval if configured)
        ↓
Deploy to Azure App Service
        ↓
App Restarts Automatically
        ↓
Users Access Updated App
```

---

## Quick Reference Commands

```powershell
# Check pipeline status
az pipelines run list --organization https://dev.azure.com/KaviTek --project TEST_ServiceRequest

# Check web app status
az webapp show --name service-request-portal --resource-group rg-servicerequest-prod

# Restart web app
az webapp restart --name service-request-portal --resource-group rg-servicerequest-prod

# View deployment history
az webapp deployment list-publishing-profiles --name service-request-portal --resource-group rg-servicerequest-prod
```

---

## Security Best Practices

1. ✅ **Never commit `.env`** to repository (already in `.gitignore`)
2. ✅ **Store secrets** in Azure Key Vault and reference them
3. ✅ **Restrict App Service access** using Azure AD authentication
4. ✅ **Enable HTTPS only** in App Service settings
5. ✅ **Use managed identities** for Azure resource access
6. ✅ **Implement branch protection** in Azure Repos (require PR reviews)
7. ✅ **Regular security updates** (`npm audit fix`)

---

## Need Help?

- **Azure DevOps Documentation:** https://docs.microsoft.com/azure/devops/
- **Azure App Service Documentation:** https://docs.microsoft.com/azure/app-service/
- **Pipeline YAML Reference:** https://docs.microsoft.com/azure/devops/pipelines/yaml-schema

---

**Your CI/CD pipeline is ready! Every commit to master will now automatically deploy to Azure.** 🚀
