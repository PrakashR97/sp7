using System;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Microsoft.Identity.Client;

class Program
{
    static async Task Main()
    {
        string tenantId = "YOUR_TENANT_ID";
        string clientId = "YOUR_CLIENT_ID";

        var app = PublicClientApplicationBuilder
            .Create(clientId)
            .WithTenantId(tenantId)
            .Build();

        string[] scopes = { "Sites.Read.All" };

        // 🔐 Step 1: User Login (Device Code Flow)
        var authResult = await app.AcquireTokenWithDeviceCode(scopes, deviceCodeCallback =>
        {
            Console.WriteLine(deviceCodeCallback.Message);
            return Task.CompletedTask;
        }).ExecuteAsync();

        string accessToken = authResult.AccessToken;

        Console.WriteLine("\nAccess Token Acquired\n");

        // 🌐 Step 2: Call Graph API
        string graphEndpoint =
        "https://graph.microsoft.com/v1.0/sites/inspirewellness.sharepoint.com:/sites/FRNewConcepts:/lists/FR%20New%20Concept%20Request/items?$top=5&expand=fields";

        using HttpClient client = new HttpClient();

        client.DefaultRequestHeaders.Authorization =
            new AuthenticationHeaderValue("Bearer", accessToken);

        var response = await client.GetAsync(graphEndpoint);

        Console.WriteLine("Status: " + response.StatusCode);

        string result = await response.Content.ReadAsStringAsync();
        Console.WriteLine(result);
    }
}
