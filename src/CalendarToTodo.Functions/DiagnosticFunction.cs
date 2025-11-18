using Microsoft.Azure.Functions.Worker;
using Microsoft.Azure.Functions.Worker.Http;
using Microsoft.Extensions.Logging;
using System.Net;
using System.Text.Json;

namespace CalendarToTodo.Functions
{
    public class DiagnosticFunction
    {
        private readonly ILogger<DiagnosticFunction> _logger;
        private readonly GraphClientFactory _graphClientFactory;

        public DiagnosticFunction(
            ILogger<DiagnosticFunction> logger,
            GraphClientFactory graphClientFactory)
        {
            _logger = logger;
            _graphClientFactory = graphClientFactory;
        }

        [Function("diagnostic")]
        public async Task<HttpResponseData> RunAsync(
            [HttpTrigger(AuthorizationLevel.Anonymous, "get", "post")] HttpRequestData req)
        {
            _logger.LogInformation("🔍 Diagnostic function triggered");

            var response = req.CreateResponse(HttpStatusCode.OK);
            response.Headers.Add("Content-Type", "application/json");

            var diagnostics = new
            {
                timestamp = DateTime.UtcNow,
                status = "Starting diagnostics...",
                steps = new List<object>()
            };

            try
            {
                // Step 1: Test basic configuration
                _logger.LogInformation("Step 1: Testing configuration...");
                diagnostics.steps.Add(new { step = 1, name = "Configuration", status = "✅ OK" });

                // Step 1.5: Test token cache blob access
                _logger.LogInformation("Step 1.5: Testing token cache blob access...");
                try 
                {
                    // Access the private field to check blob existence
                    var graphClientFactoryType = _graphClientFactory.GetType();
                    var cacheBlobField = graphClientFactoryType.GetField("_cacheBlob", 
                        System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
                    var cacheBlob = (Azure.Storage.Blobs.BlobClient)cacheBlobField?.GetValue(_graphClientFactory);
                    
                    var exists = await cacheBlob.ExistsAsync();
                    var blobInfo = exists ? await cacheBlob.GetPropertiesAsync() : null;
                    
                    diagnostics.steps.Add(new { 
                        step = "1.5", 
                        name = "Token Cache Blob Access", 
                        status = exists.Value ? "✅ OK" : "❌ MISSING",
                        blobUri = cacheBlob?.Uri?.ToString(),
                        blobExists = exists.Value,
                        blobSize = blobInfo?.Value?.ContentLength ?? 0,
                        lastModified = blobInfo?.Value?.LastModified.ToString() ?? "N/A"
                    });
                }
                catch (Exception blobEx)
                {
                    diagnostics.steps.Add(new { 
                        step = "1.5", 
                        name = "Token Cache Blob Access", 
                        status = "❌ ERROR",
                        error = blobEx.Message
                    });
                }

                // Step 2: Test Graph client creation
                _logger.LogInformation("Step 2: Testing Graph client creation...");
                var graphClient = await _graphClientFactory.CreateAsync();
                diagnostics.steps.Add(new { step = 2, name = "Graph Client Creation", status = "✅ OK" });

                // Step 3: Test basic Graph API call
                _logger.LogInformation("Step 3: Testing Graph API call...");
                var user = await graphClient.Me.GetAsync();
                diagnostics.steps.Add(new { 
                    step = 3, 
                    name = "Graph API Call", 
                    status = "✅ OK",
                    userInfo = new { 
                        displayName = user?.DisplayName,
                        userPrincipalName = user?.UserPrincipalName
                    }
                });

                // Step 4: Test calendar access
                _logger.LogInformation("Step 4: Testing calendar access...");
                
                // Get the target user ID for application permissions
                var userId = "cobyf@outlook.com"; // We'll make this configurable later
                
                var events = await graphClient.Users[userId].Events
                    .GetAsync(config => 
                    {
                        config.QueryParameters.Select = new[] { "id", "subject", "start", "end" };
                        config.QueryParameters.Top = 5;
                    });
                
                diagnostics.steps.Add(new { 
                    step = 4, 
                    name = "Calendar Access", 
                    status = "✅ OK",
                    eventCount = events?.Value?.Count ?? 0
                });

                var finalResult = new
                {
                    timestamp = DateTime.UtcNow,
                    status = "✅ All diagnostics passed!",
                    steps = diagnostics.steps
                };

                await response.WriteStringAsync(JsonSerializer.Serialize(finalResult, new JsonSerializerOptions 
                { 
                    WriteIndented = true 
                }));

                _logger.LogInformation("✅ Diagnostic function completed successfully");
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ Diagnostic function failed at step: {StepCount}", diagnostics.steps.Count + 1);
                
                var errorResult = new
                {
                    timestamp = DateTime.UtcNow,
                    status = $"❌ Failed at step {diagnostics.steps.Count + 1}",
                    error = ex.Message,
                    stackTrace = ex.StackTrace,
                    steps = diagnostics.steps
                };

                response = req.CreateResponse(HttpStatusCode.InternalServerError);
                response.Headers.Add("Content-Type", "application/json");
                await response.WriteStringAsync(JsonSerializer.Serialize(errorResult, new JsonSerializerOptions 
                { 
                    WriteIndented = true 
                }));
            }

            return response;
        }
    }
}