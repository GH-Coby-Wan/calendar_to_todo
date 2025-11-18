using System.Threading.Tasks;
using Azure;
using Azure.Data.Tables;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;

namespace CalendarToTodo.Functions;

public sealed class EventTaskEntity : ITableEntity
{
    public string PartitionKey { get; set; } = "Map";
    public string RowKey { get; set; } = default!; // eventId
    public string TaskId { get; set; } = default!;
    public string EventId { get; set; } = default!;
    public ETag ETag { get; set; }
    public DateTimeOffset? Timestamp { get; set; }
    public DateTime CreatedAt { get; set; } = DateTime.UtcNow;
    public DateTime? UpdatedAt { get; set; }
}

public sealed class EventMapRepository
{
    private readonly TableClient _table;
    private readonly ILogger<EventMapRepository> _logger;

    public EventMapRepository(IConfiguration cfg, ILogger<EventMapRepository> logger)
    {
        _logger = logger;
        var connectionString = cfg["AzureWebJobsStorage"] ?? throw new ArgumentException("AzureWebJobsStorage is required");
        var tableName = cfg["Storage:TableName"] ?? "EventTaskMap";
        
        _table = new TableClient(connectionString, tableName);
        _table.CreateIfNotExistsAsync().GetAwaiter().GetResult();
    }

    public async Task<string?> GetTaskIdAsync(string eventId)
    {
        try
        {
            var entity = await _table.GetEntityAsync<EventTaskEntity>("Map", eventId);
            return entity.Value.TaskId;
        }
        catch (RequestFailedException ex) when (ex.Status == 404)
        {
            _logger.LogDebug("No mapping found for event {EventId}", eventId);
            return null;
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to get task ID for event {EventId}", eventId);
            throw;
        }
    }

    public async Task UpsertAsync(string eventId, string taskId)
    {
        try
        {
            var entity = new EventTaskEntity 
            { 
                RowKey = eventId, 
                TaskId = taskId,
                EventId = eventId,
                UpdatedAt = DateTime.UtcNow
            };
            
            await _table.UpsertEntityAsync(entity, TableUpdateMode.Replace);
            _logger.LogDebug("Upserted mapping: Event {EventId} -> Task {TaskId}", eventId, taskId);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to upsert mapping for event {EventId} and task {TaskId}", eventId, taskId);
            throw;
        }
    }

    public async Task DeleteMappingAsync(string eventId)
    {
        try
        {
            await _table.DeleteEntityAsync("Map", eventId);
            _logger.LogDebug("Deleted mapping for event {EventId}", eventId);
        }
        catch (RequestFailedException ex) when (ex.Status == 404)
        {
            _logger.LogDebug("No mapping found to delete for event {EventId}", eventId);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to delete mapping for event {EventId}", eventId);
            throw;
        }
    }
}
