# Email Notification Setup Guide

## Overview
The Service Request Portal now sends automatic email notifications when service requests are submitted:
1. **User Confirmation Email** - Sent to the person who submitted the request
2. **Admin Assignment Email** - Sent to the appropriate admin based on the request category

## Email Features
When a user submits a service request, **two emails are sent automatically**:

### 1. User Confirmation Email
Sent to the person who submitted the request containing:
- Request ID
- Subject
- Category & Task
- Date Submitted
- Requester Name
- Direct link to view the request

### 2. Admin Assignment Email
Sent to the appropriate admin (based on category) containing:
- Request ID
- Subject  
- Category & Task
- Date Submitted
- Requester Name
- Direct link to review and assign the request

**Category-Based Routing:** The system automatically determines which admin to notify by matching the request category with the admin user's assigned category in the Admin User Management page.

## Azure AD Configuration Required

### 1. Add API Permission
To enable email notifications, you need to add the **Mail.Send** permission to your Azure AD App Registration:

1. Go to [Azure Portal](https://portal.azure.com)
2. Navigate to **Azure Active Directory** → **App Registrations**
3. Select your application
4. Click **API permissions** in the left menu
5. Click **+ Add a permission**
6. Select **Microsoft Graph**
7. Choose **Delegated permissions**
8. Search for and select **Mail.Send**
9. Click **Add permissions**
10. Click **✓ Grant admin consent for [Your Organization]** (if you're an admin)

### 2. Required Permissions Summary
Your app should now have these Microsoft Graph permissions:
- ✅ **Sites.ReadWrite.All** (for SharePoint access)
- ✅ **User.Read.All** (for user information)
- ✅ **Mail.Send** (for sending email notifications) ⬅️ **NEW**

### 3. User Consent
If admin consent is not granted:
- Users will be prompted to consent to the Mail.Send permission on first use
- They can grant consent individually when they submit their first request

## How It Works

1. **User submits a service request** through the web form
2. **Request is saved to SharePoint** with a unique ID
3. **Two email notifications are sent automatically**:
   - **User Confirmation Email** → Sent to the requester with a blue-themed email
   - **Admin Assignment Email** → Sent to the appropriate admin (matched by category) with a red-themed email
4. **Request appears in all relevant views** (Dashboard, Requests page, Admin Users page)

## Email Templates

### User Confirmation Email (Blue Theme)
```
Subject: Service Request Confirmation — Request #[ID]

Hello [Name],

Your service request has been successfully submitted. Below are the details for your reference:

• Request ID: [ID]
• Subject: [Subject]
• Category: [Category]
• Task: [Task]
• Date Submitted: [Date]
• Requested By: [Name]
• View Your Request: [Link]

Our team will review your request shortly. You'll receive updates as it moves through the process.

Thank you for reaching out — we're here to help.
```

### Admin Assignment Email (Red Theme)
```
Subject: New Service Request Assigned — Request #[ID]

Hello [Admin Name],

A new service request has been assigned to your category and requires your attention:

• Request ID: [ID]
• Subject: [Subject]
• Category: [Category]
• Task: [Task]
• Date Submitted: [Date]
• Requested By: [Name]
• Review Request: [Link]

Please review this request and assign it to the appropriate team member.
```

## Troubleshooting

### Email Not Sending
**Issue:** User or admin doesn't receive confirmation email

**Solutions:**
1. **Check Azure AD permissions** - Ensure Mail.Send permission is added and admin consent is granted
2. **Check user consent** - User must consent to the Mail.Send permission
3. **Check browser console** - Look for error messages (F12 → Console tab)
4. **Verify email address** - Emails are sent to Microsoft 365 email addresses
5. **Check Admin Users list** - For admin emails, verify the admin user's category matches the request category

### Admin Email Not Sending
**Issue:** Admin doesn't receive assignment notification

**Solutions:**
1. **Check Admin Users list in SharePoint** - Ensure admin user exists with correct email and category
2. **Verify category match** - Admin's category field must match the request category exactly (case-insensitive)
3. **Check browser console** - Look for errors mentioning "admin" or "findAdminByCategory"
4. **Verify admin email** - Ensure admin user has a valid email address in the Admin Users list

### Permission Errors
**Error:** "Insufficient privileges to complete the operation"

**Solution:**
- Admin consent for Mail.Send permission is required
- Ask your Azure AD administrator to grant consent in the Azure Portal

### Email Goes to Spam/Junk
**Issue:** Confirmation emails land in spam folder

**Solutions:**
1. Ask users to mark as "Not Spam"
2. Add sender to safe senders list
3. Check with IT admin about email filtering rules

## Testing

To test email notifications:
1. **Set up Admin User** - Navigate to Admin User Management and create an admin user with a category (e.g., "IT Support")
2. **Sign in to the Service Request Portal** as a regular user
3. **Submit a test service request** with a category that matches an admin user
4. **Check two email inboxes**:
   - **Your inbox** (requester) - Should receive blue-themed confirmation email
   - **Admin's inbox** - Admin user should receive red-themed assignment email
5. Both emails should arrive within 1-2 minutes

**Note:** Check spam/junk folders if emails don't appear in inbox.

## Notes

- ⚠️ **Non-Critical Feature:** If email sending fails, the request is still saved successfully
- 📧 **Sender:** Emails are sent from the user's own Microsoft 365 account (on behalf of themselves)
- � **Two Recipients:** Each request triggers two emails - one to the requester, one to the assigned admin
- 🎨 **Color Coding:** User emails use blue theme, admin emails use red theme for easy identification
- 🔄 **Category Matching:** Admin assignment is automatic based on category field in Admin Users list
- �🔒 **Privacy:** No email addresses are stored in the application
- ⏱️ **Delivery Time:** Emails typically arrive within 1-2 minutes

## Support

If you encounter issues:
1. Check the browser console for error messages (F12)
2. Verify Azure AD permissions are configured correctly
3. Ensure user has a valid Microsoft 365 email address
4. Contact your IT administrator for Azure AD permission assistance
