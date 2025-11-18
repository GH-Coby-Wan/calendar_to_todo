using System.Net;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Azure.Functions.Worker.Http;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Configuration;
using Microsoft.Graph;
using Microsoft.Graph.Models;

namespace CalendarToTodo.Functions;

public class ManualRefreshFunction
{
    private readonly ILogger<ManualRefreshFunction> _logger;
    private readonly GraphClientFactory _factory;
    private readonly EventMapRepository _repo;
    private readonly ILoggerFactory _loggerFactory;
    private readonly IConfiguration _config;

    public ManualRefreshFunction(ILogger<ManualRefreshFunction> logger, GraphClientFactory factory, EventMapRepository repo, ILoggerFactory loggerFactory, IConfiguration config)
    {
        _logger = logger;
        _factory = factory;
        _repo = repo;
        _loggerFactory = loggerFactory;
        _config = config;
    }

    [Function("manual-refresh")]
    public async Task<HttpResponseData> Run([HttpTrigger(AuthorizationLevel.Anonymous, "post", Route = "manual-refresh")] HttpRequestData req)
    {
        try
        {
            _logger.LogInformation("Starting manual refresh for calendar events...");
            
            var gc = await _factory.CreateAsync();
            var todoService = new ToDoService(gc, _repo, _loggerFactory.CreateLogger<ToDoService>(), _config);

            // Get the target user ID for application permissions
            var userId = _config["Graph:UserId"] ?? _config["Graph:TargetUser"] ?? 
                        throw new ArgumentException("Graph:UserId or Graph:TargetUser is required");

            // Start from 5 days ago to catch any events we might have missed
            // Go through the next 40 days to ensure we cover:
            // - Events in current month that we might have missed
            // - All events in next month 
            // - Events in first 5 days of month after next (that need prep tasks now)
            var startDate = DateTime.UtcNow.AddDays(-5);
            var endDate = DateTime.UtcNow.AddDays(40);

            _logger.LogInformation("Fetching events from {StartDate} to {EndDate} for user {UserId} (40-day window starting 5 days ago)", 
                startDate.ToString("yyyy-MM-dd"), endDate.ToString("yyyy-MM-dd"), userId);

            var events = await gc.Users[userId].Calendar.CalendarView.GetAsync(config =>
            {
                config.QueryParameters.StartDateTime = startDate.ToString("yyyy-MM-ddTHH:mm:ss.fffK");
                config.QueryParameters.EndDateTime = endDate.ToString("yyyy-MM-ddTHH:mm:ss.fffK");
                config.QueryParameters.Select = new[] { "id", "subject", "webLink", "start", "end", "isAllDay", "location", "body", "recurrence", "seriesMasterId", "type" };
                config.QueryParameters.Top = 1000;
            });

            if (events?.Value == null || !events.Value.Any())
            {
                _logger.LogInformation("No events found for manual refresh");
                var emptyResponse = req.CreateResponse(HttpStatusCode.OK);
                await emptyResponse.WriteStringAsync(@"{
    ""success"": true,
    ""message"": ""No events found to process"",
    ""summary"": {
        ""totalEvents"": 0,
        ""processed"": 0,
        ""skipped"": 0,
        ""errors"": 0
    }
}");
                emptyResponse.Headers.Add("Content-Type", "application/json");
                return emptyResponse;
            }

            var processedCount = 0;
            var skippedCount = 0;
            var errorCount = 0;

            foreach (var evt in events.Value)
            {
                try
                {
                    // Skip all-day events
                    if (evt.IsAllDay == true)
                    {
                        skippedCount++;
                        continue;
                    }

                    // For manual refresh, we process recurring events more liberally
                    // This allows you to refresh your task list as needed
                    await todoService.EnsureTaskForEventAsync(evt, skipRecurringEventFilters: true);
                    processedCount++;

                    _logger.LogDebug("Manual refresh processed: {Subject} ({EventId})", evt.Subject, evt.Id);
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Failed to process event {EventId} during manual refresh: {Subject}", evt.Id, evt.Subject);
                    errorCount++;
                }
            }

            _logger.LogInformation("Manual refresh completed. Total events: {Total}, Processed: {Processed}, Skipped: {Skipped}, Errors: {Errors}", 
                events.Value.Count, processedCount, skippedCount, errorCount);

            var response = req.CreateResponse(HttpStatusCode.OK);
            await response.WriteStringAsync($@"{{
    ""success"": true,
    ""message"": ""Manual refresh completed successfully"",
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
            _logger.LogError(ex, "Manual refresh failed");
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