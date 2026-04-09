# SharePoint Modern Authentication - Sites.Selected Setup Guide

This guide explains how to configure an Azure AD (Entra ID) application to use the `Sites.Selected` permission model for SharePoint Online using CSOM and Certificate-based authentication.

## 1. Azure App Registration

1.  Go to the [Azure Portal](https://portal.azure.com) > **Microsoft Entra ID** > **App registrations**.
2.  Select your application or create a new **Web/API** registration.
3.  Go to **API permissions** > **Add a permission**.
4.  **Important:** 
    *   **Office 365 SharePoint Online** > **Application permissions** > `Sites.Selected` is **Mandatory** for the C# code to function.
    *   **Microsoft Graph** > **Application permissions** > `Sites.Selected` is **Optional** at runtime but is required while you are running the PowerShell commands to grant site access.
5.  Click **Grant admin consent for [Your Tenant]**.


## 2. Certificate Setup (Required for CSOM)

SharePoint CSOM does **not** support Client Secrets for `Sites.Selected`. You must use a certificate.

1.  **Generate a Self-Signed Certificate** (PowerShell):
    ```powershell
    $cert = New-SelfSignedCertificate -DnsName "SharepointAuth" -CertStoreLocation "cert:\CurrentUser\My" -NotAfter (Get-Date).AddYears(1)
    Export-Certificate -Cert $cert -FilePath "SharepointAuth.cer"
    ```
2.  **Upload to Azure**:
    *   In your App Registration, go to **Certificates & secrets** > **Certificates**.
    *   Upload the `SharepointAuth.cer` file.
3.  **Get Thumbprint**:
    *   Copy the **Thumbprint** of the uploaded certificate (you'll need this in `Program.cs`).

### Grant Permission to a Specific Site

By default, an app with `Sites.Selected` has access to **no sites**. You must explicitly grant access to the site(s) you want to manage.

**Prerequisites for Granting:**
*   You must be a **Site Collection Administrator** on the target SharePoint site.
*   You must connect to Microsoft Graph with the **`Sites.FullControl.All`** scope.

#### Option A: Using Microsoft Graph PowerShell (Recommended)
This uses the standard `Microsoft.Graph` module.

```powershell
# Connect with the required scope
Connect-MgGraph -Scopes "Sites.FullControl.All"

# 1. Get the formatted Site ID
$site = Get-MgSite -SiteId "[tenant].sharepoint.com:/sites/[site-name]"
$siteId = $site.Id

# 2. Grant permission
$params = @{
    roles = @("write")
    grantedToIdentities = @(
        @{
            application = @{
                id = "[YOUR_CLIENT_ID]"
                displayName = "[YOUR_APP_DISPLAY_NAME]"
            }
        }
    )
}

New-MgSitePermission -SiteId $siteId -BodyParameter $params
```

#### Option B: Using Graph Explorer (No PowerShell required)
1.  **Get the Site ID**:
    `GET https://graph.microsoft.com/v1.0/sites/[tenant].sharepoint.com:/sites/[site-name]`
2.  **Grant Permission**:
    `POST https://graph.microsoft.com/v1.0/sites/{site-id}/permissions`
    **Body**:
    ```json
    {
      "roles": ["write"],
      "grantedToIdentities": [
        {
          "application": {
            "id": "[YOUR_CLIENT_ID]",
            "displayName": "[YOUR_APP_DISPLAY_NAME]"
          }
        }
      ]
    }
    ```



## 4. Troubleshooting 401 Unauthorized

If you still receive a 401 error after completing the steps above:
*   **Sync Delay**: It can take up to 5-10 minutes for site permissions to propagate.
*   **Audience Mapping**: Ensure your code requests a token with the audience set to your SharePoint root URL (e.g., `https://[tenant].sharepoint.com`), not the Graph URL.

*   **App-Only Policy**: Some tenants block "App-Only" authentication. You may need to run:
    `Set-PnPTenant -DisableCustomAppAuthentication $false`
