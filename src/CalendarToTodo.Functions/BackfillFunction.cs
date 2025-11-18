using System.Net;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Azure.Functions.Worker.Http;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Configuration;
using Microsoft.Graph;
using Microsoft.Graph.Models;

namespace CalendarToTodo.Functions;

public class BackfillFunction
{
    private readonly ILogger<BackfillFunction> _logger;
    private readonly GraphClientFactory _factory;
    private readonly EventMapRepository _repo;
    private readonly ILoggerFactory _loggerFactory;
    private readonly IConfiguration _config;

    public BackfillFunction(ILogger<BackfillFunction> logger, GraphClientFactory factory, EventMapRepository repo, ILoggerFactory loggerFactory, IConfiguration config)
    {
        _logger = logger;
        _factory = factory;
        _repo = repo;
        _loggerFactory = loggerFactory;
        _config = config;
    }

    [Function("backfill")]
    public async Task<HttpResponseData> Run([HttpTrigger(AuthorizationLevel.Anonymous, "post", Route = "backfill")] HttpRequestData req)
    {
        try
        {
            _logger.LogInformation("Starting backfill process for existing calendar events...");
            
            var gc = await _factory.CreateAsync();
            var todoService = new ToDoService(gc, _repo, _loggerFactory.CreateLogger<ToDoService>(), _config);

            // Get the target user ID for application permissions
            var userId = _config["Graph:UserId"] ?? _config["Graph:TargetUser"] ?? 
                        throw new ArgumentException("Graph:UserId or Graph:TargetUser is required");

            // Get calendar events from the last 30 days to 1 year in the future
            var startTime = DateTime.UtcNow.AddDays(-30).ToString("yyyy-MM-ddTHH:mm:ss.fffK");
            var endTime = DateTime.UtcNow.AddYears(1).ToString("yyyy-MM-ddTHH:mm:ss.fffK");

            _logger.LogInformation("Fetching events from {StartTime} to {EndTime} for user {UserId}", startTime, endTime, userId);

            var events = await gc.Users[userId].Calendar.CalendarView.GetAsync(config =>
            {
                config.QueryParameters.StartDateTime = startTime;
                config.QueryParameters.EndDateTime = endTime;
                config.QueryParameters.Select = new[] { "id", "subject", "webLink", "start", "end", "isAllDay", "location", "body", "recurrence", "seriesMasterId", "type" };
                config.QueryParameters.Top = 1000; // Get up to 1000 events
            });

            if (events?.Value == null)
            {
                _logger.LogWarning("No events found in the specified date range");
                var emptyResponse = req.CreateResponse(HttpStatusCode.OK);
                await emptyResponse.WriteStringAsync("No events found to process");
                return emptyResponse;
            }

            var processedCount = 0;
            var skippedCount = 0;
            var errorCount = 0;

            foreach (var evt in events.Value)
            {
                try
                {
                    // Check if we already have a task for this event
                    var existingTaskId = await _repo.GetTaskIdAsync(evt.Id ?? string.Empty);
                    if (existingTaskId != null)
                    {
                        _logger.LogDebug("Task already exists for event {EventId}, skipping", evt.Id);
                        skippedCount++;
                        continue;
                    }

                    // Process the event using the same logic as the webhook
                    await todoService.EnsureTaskForEventAsync(evt);
                    processedCount++;

                    _logger.LogDebug("Processed event: {Subject} ({EventId})", evt.Subject, evt.Id);
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Failed to process event {EventId}: {Subject}", evt.Id, evt.Subject);
                    errorCount++;
                }
            }

            _logger.LogInformation("Backfill completed. Processed: {Processed}, Skipped: {Skipped}, Errors: {Errors}", 
                processedCount, skippedCount, errorCount);

            var response = req.CreateResponse(HttpStatusCode.OK);
            await response.WriteStringAsync($@"{{
    ""success"": true,
    ""message"": ""Backfill completed successfully"",
    ""summary"": {{
        ""totalEvents"": {events.Value.Count},
        ""processed"": {processedCount},
        ""skipped"": {skippedCount},
        ""errors"": {errorCount}
    }}
}}");

            response.Headers.Add("Content-Type", "application/json");
            return response;
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Backfill process failed");
            var errorResponse = req.CreateResponse(HttpStatusCode.InternalServerError);
            await errorResponse.WriteStringAsync($@"{{
    ""success"": false,
    ""error"": ""{ex.Message}""
}}");
            errorResponse.Headers.Add("Content-Type", "application/json");
            return errorResponse;
        }
    }
}