using System;
using System.Net.Http;
using System.Threading.Tasks;
using Microsoft.Graph;
using Microsoft.Identity.Client;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;

namespace CalendarToTodo.Functions;

public sealed class GraphClientFactory
{
    private readonly string _clientId, _clientSecret, _tenantId;
    private readonly ILogger<GraphClientFactory> _logger;
    private readonly string[] _scopes;

    public GraphClientFactory(IConfiguration config, ILogger<GraphClientFactory> logger)
    {
        _logger = logger;
        _clientId = config["Graph:ClientId"] ?? throw new ArgumentException("Graph:ClientId is required");
        _clientSecret = config["Graph:ClientSecret"] ?? throw new ArgumentException("Graph:ClientSecret is required");
        _tenantId = config["Graph:TenantId"] ?? throw new ArgumentException("Graph:TenantId is required");
        
        // For client credentials flow, we use the .default scope
        _scopes = new[] { "https://graph.microsoft.com/.default" };
        
        _logger.LogInformation("GraphClientFactory initialized with Client Credentials flow");
    }

    public async Task<GraphServiceClient> CreateAsync()
    {
        try
        {
            _logger.LogInformation("Creating Graph client using Client Credentials flow");
            
            // Use ConfidentialClientApplication for client credentials flow
            var app = ConfidentialClientApplicationBuilder
                .Create(_clientId)
                .WithClientSecret(_clientSecret)
                .WithAuthority($"https://login.microsoftonline.com/{_tenantId}")
                .Build();

            _logger.LogInformation($"Acquiring token for tenant: {_tenantId}");
            
            // Acquire token using client credentials (no user interaction required)
            var result = await app.AcquireTokenForClient(_scopes)
                .ExecuteAsync();

            _logger.LogInformation("Successfully acquired access token via Client Credentials");
            
            // Create HTTP client with bearer token
            var httpClient = new HttpClient();
            httpClient.DefaultRequestHeaders.Authorization = 
                new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", result.AccessToken);

            // Create Graph client with HTTP client
            var graphClient = new GraphServiceClient(httpClient);
            
            _logger.LogInformation("Graph client created successfully");
            return graphClient;
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to create GraphServiceClient with Client Credentials flow");
            throw;
        }
    }

}
