using System.Net;
using System.Text.Json;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Azure.Functions.Worker.Http;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Configuration;
using Microsoft.Graph;
using Microsoft.Graph.Models;
using Microsoft.AspNetCore.WebUtilities;

namespace CalendarToTodo.Functions;

public class NotificationsFunction
{
    private readonly ILogger<NotificationsFunction> _logger;
    private readonly GraphClientFactory _factory;
    private readonly EventMapRepository _repo;
    private readonly ILoggerFactory _loggerFactory;
    private readonly IConfiguration _config;

    public NotificationsFunction(ILogger<NotificationsFunction> logger, GraphClientFactory factory, EventMapRepository repo, ILoggerFactory loggerFactory, IConfiguration config)
    { 
        _logger = logger;
        _factory = factory; 
        _repo = repo;
        _loggerFactory = loggerFactory;
        _config = config;
    }

    [Function("notifications")]
    public async Task<HttpResponseData> Run([HttpTrigger(AuthorizationLevel.Anonymous, "post", Route = "notifications")] HttpRequestData req)
    {
        try
        {
            // 1) Validation handshake for subscription setup
            var query = QueryHelpers.ParseQuery(req.Url.Query);
            if (query.TryGetValue("validationToken", out var validationToken) && !string.IsNullOrEmpty(validationToken))
            {
                _logger.LogInformation("Responding to webhook validation request");
                var resp = req.CreateResponse(HttpStatusCode.OK);
                resp.Headers.Add("Content-Type", "text/plain");
                await resp.WriteStringAsync(validationToken.ToString());
                return resp;
            }

            // 2) Process notification payload
            using var doc = await JsonDocument.ParseAsync(req.Body);
            if (!doc.RootElement.TryGetProperty("value", out var value) || value.ValueKind != JsonValueKind.Array)
            {
                _logger.LogWarning("Invalid notification payload - missing or invalid 'value' property");
                return req.CreateResponse(HttpStatusCode.BadRequest);
            }

            var gc = await _factory.CreateAsync();
            var todoService = new ToDoService(gc, _repo, _loggerFactory.CreateLogger<ToDoService>(), _config);

            var processedCount = 0;
            foreach (var notifElement in value.EnumerateArray())
            {
                try
                {
                    var notification = JsonSerializer.Deserialize<Notification>(notifElement.GetRawText());
                    if (notification?.ResourceData?.Id != null)
                    {
                        await ProcessNotificationAsync(gc, todoService, notification);
                        processedCount++;
                    }
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Failed to process individual notification");
                }
            }

            _logger.LogInformation("Processed {Count} notifications", processedCount);
            return req.CreateResponse(HttpStatusCode.Accepted);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to process notifications");
            var errorResponse = req.CreateResponse(HttpStatusCode.InternalServerError);
            await errorResponse.WriteStringAsync("Internal server error");
            return errorResponse;
        }
    }

    private async Task ProcessNotificationAsync(GraphServiceClient gc, ToDoService todoService, Notification notification)
    {
        var eventId = notification.ResourceData?.Id;
        if (string.IsNullOrEmpty(eventId))
        {
            _logger.LogWarning("Notification missing event ID");
            return;
        }

        var changeType = notification.ChangeType?.ToLowerInvariant();
        _logger.LogDebug("Processing {ChangeType} notification for event {EventId}", changeType, eventId);

        try
        {
            switch (changeType)
            {
                case "created":
                case "updated":
                    await HandleEventCreatedOrUpdatedAsync(gc, todoService, eventId);
                    break;
                case "deleted":
                    await HandleEventDeletedAsync(eventId);
                    break;
                default:
                    _logger.LogWarning("Unhandled change type: {ChangeType}", changeType);
                    break;
            }
        }
        catch (ServiceException ex) when (ex.ResponseStatusCode == 404)
        {
            _logger.LogWarning("Event {EventId} not found (404), may have been deleted", eventId);
            await HandleEventDeletedAsync(eventId);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to process {ChangeType} for event {EventId}", changeType, eventId);
            throw;
        }
    }

    private async Task HandleEventCreatedOrUpdatedAsync(GraphServiceClient gc, ToDoService todoService, string eventId)
    {
        try
        {
            // Get the target user ID for application permissions
            var userId = _config["Graph:UserId"] ?? _config["Graph:TargetUser"] ?? 
                        throw new ArgumentException("Graph:UserId or Graph:TargetUser is required");
            
            var evt = await gc.Users[userId].Events[eventId].GetAsync(config =>
            {
                config.QueryParameters.Select = new[] { "id", "subject", "webLink", "start", "end", "isAllDay", "location", "body", "recurrence", "seriesMasterId", "type" };
            });

            if (evt != null)
            {
                // Skip all-day events if desired
                if (evt.IsAllDay == true)
                {
                    _logger.LogDebug("Skipping all-day event {EventId}", eventId);
                    return;
                }

                await todoService.EnsureTaskForEventAsync(evt);
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to handle created/updated event {EventId}", eventId);
            throw;
        }
    }

    private async Task HandleEventDeletedAsync(string eventId)
    {
        try
        {
            // When an event is deleted, remove the mapping
            // The actual task deletion could be optional based on business requirements
            await _repo.DeleteMappingAsync(eventId);
            _logger.LogInformation("Removed mapping for deleted event {EventId}", eventId);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to handle deleted event {EventId}", eventId);
            throw;
        }
    }
}
