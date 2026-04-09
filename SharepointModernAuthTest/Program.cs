using Microsoft.SharePoint.Client;
using SharepointModernAuthTest;
using System.Text;

// --- CONFIGURATION ---
// Replace these with your actual Entra ID (Azure AD) and SharePoint details
const string TenantId = "[YOUR_TENANT_ID]";
const string ClientId = "[YOUR_CLIENT_ID]";
const string CertificateThumbprint = "[YOUR_CERT_THUMBPRINT]";
const string SiteUrl = "https://[YOUR_TENANT].sharepoint.com/sites/[YOUR_SITE]";
const string TargetLibraryName = "[YOUR_LIBRARY_NAME]"; // e.g., "Documents" or "Shared Documents"
// ----------------------

Console.WriteLine("--- SharePoint Modern Auth Test ---");

try
{
    Console.WriteLine($"Authenticating for site: {SiteUrl}...");
    var authHelper = new SharepointAuthHelper();
    
    using (ClientContext context = await authHelper.GetContextAsync(SiteUrl, TenantId, ClientId, CertificateThumbprint))
    {

        // 1. Verify connection by getting web title
        Web web = context.Web;
        context.Load(web, w => w.Title);
        await context.ExecuteQueryAsync();
        Console.WriteLine($"Successfully connected to: {web.Title}");

        // 2. Prepare file content
        string fileName = $"TestUpload_{DateTime.Now:yyyyMMdd_HHmmss}.txt";
        string fileContent = $"Hello SharePoint! This file was uploaded via CSOM using Modern Auth (Certificate Based Auth) at {DateTime.Now}.";
        byte[] contentBytes = Encoding.UTF8.GetBytes(fileContent);

        Console.WriteLine($"Uploading file: {fileName} to library: {TargetLibraryName}...");

        // 3. Upload file to document library
        List library = web.Lists.GetByTitle(TargetLibraryName);
        context.Load(library, l => l.RootFolder);
        await context.ExecuteQueryAsync();

        var fileCreationInfo = new FileCreationInformation
        {
            ContentStream = new MemoryStream(contentBytes),
            Url = fileName,
            Overwrite = true
        };

        Microsoft.SharePoint.Client.File uploadedFile = library.RootFolder.Files.Add(fileCreationInfo);
        context.Load(uploadedFile, f => f.ServerRelativeUrl);
        await context.ExecuteQueryAsync();

        Console.WriteLine("Upload Successful!");
        Console.WriteLine($"File URL: {uploadedFile.ServerRelativeUrl}");
    }
}
catch (Exception ex)
{
    Console.ForegroundColor = ConsoleColor.Red;
    Console.WriteLine($"\nERROR: {ex.Message}");
    if (ex.InnerException != null)
    {
        Console.WriteLine($"Inner Error: {ex.InnerException.Message}");
    }
    Console.ResetColor();
}

Console.WriteLine("\nPress any key to exit...");
Console.ReadKey();
