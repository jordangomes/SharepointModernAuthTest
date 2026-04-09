using Microsoft.SharePoint.Client;
using Microsoft.Identity.Client;
using System;
using System.Collections.Concurrent;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using System.Threading.Tasks;

namespace SharepointModernAuthTest
{
    public class SharepointAuthHelper
    {
        private static readonly ConcurrentDictionary<string, (string Token, DateTimeOffset Expiry)> _tokenCache = new();

        /// <summary>
        /// Gets a SharePoint ClientContext authenticated via Certificate-based Client Credentials.
        /// </summary>
        public async Task<ClientContext> GetContextAsync(string siteUrl, string tenantId, string clientId, string certificateThumbprint)
        {
            var uri = new Uri(siteUrl);
            var context = new ClientContext(uri);

            // Fetch token or get from cache
            string accessToken = await GetAccessTokenAsync(tenantId, clientId, certificateThumbprint, uri.GetLeftPart(UriPartial.Authority));

            // Inject the token into every request
            context.ExecutingWebRequest += (sender, args) =>
            {
                args.WebRequestExecutor.RequestHeaders["Authorization"] = "Bearer " + accessToken;
                args.WebRequestExecutor.RequestHeaders["X-FORMS_BASED_AUTH_ACCEPTED"] = "f";
                args.WebRequestExecutor.RequestHeaders["User-Agent"] = "NONISV|JordanGomes|SharepointModernAuthTest/1.0";
            };


            return context;
        }

        public async Task<string> GetAccessTokenAsync(string tenantId, string clientId, string thumbprint, string resource)
        {
            string cacheKey = $"{tenantId}_{clientId}_{resource}_{thumbprint}";
            if (_tokenCache.TryGetValue(cacheKey, out var cached) && cached.Expiry > DateTimeOffset.UtcNow.AddMinutes(5))
            {
                return cached.Token;
            }

            // Load certificate from CurrentUser store
            var certificate = LoadCertificateByThumbprint(thumbprint);
            if (certificate == null)
            {
                throw new Exception($"Certificate with thumbprint {thumbprint} not found in CurrentUser My store.");
            }

            // MSAL Confidential Client using Certificate
            var app = ConfidentialClientApplicationBuilder.Create(clientId)
                .WithCertificate(certificate)
                .WithAuthority(new Uri($"https://login.microsoftonline.com/{tenantId}"))
                .Build();

            var scopes = new[] { $"{resource.TrimEnd('/')}/.default" };

            var result = await app.AcquireTokenForClient(scopes).ExecuteAsync();
            
            _tokenCache[cacheKey] = (result.AccessToken, result.ExpiresOn);

            return result.AccessToken;
        }

        private X509Certificate2? LoadCertificateByThumbprint(string thumbprint)
        {
            using (var store = new X509Store(StoreName.My, StoreLocation.CurrentUser))
            {
                store.Open(OpenFlags.ReadOnly);
                var certs = store.Certificates.Find(X509FindType.FindByThumbprint, thumbprint, false);
                return certs.Count > 0 ? certs[0] : null;
            }
        }
    }
}

