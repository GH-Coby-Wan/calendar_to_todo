using Microsoft.Graph;
using Microsoft.Graph.Models;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Configuration;

namespace CalendarToTodo.Functions;

public sealed class ToDoService
{
    private readonly GraphServiceClient _gc;
    private readonly EventMapRepository _repo;
    private readonly ILogger<ToDoService> _logger;
    private readonly string _userId;

    public ToDoService(GraphServiceClient gc, EventMapRepository repo, ILogger<ToDoService> logger, IConfiguration config)
    {
        _gc = gc;
        _repo = repo;
        _logger = logger;
        
        // Get the target user ID for application permissions
        _userId = config["Graph:UserId"] ?? config["Graph:TargetUser"] ?? 
                 throw new ArgumentException("Graph:UserId or Graph:TargetUser is required for application permissions");
        
        _logger.LogInformation($"ToDoService configured for user: {_userId}");
    }

    public async Task EnsureTaskForEventAsync(Event evt, bool skipRecurringEventFilters = false)
    {
        try
        {
            // Only act on events that have a start
            if (evt?.Start?.DateTime == null)
            {
                _logger.LogDebug("Skipping event {EventId} - no start time", evt?.Id);
                return;
            }

            // Handle recurring events intelligently to prevent task spam
            // Unless we're in monthly refresh mode where we want to process more events
            if (!skipRecurringEventFilters && ShouldSkipRecurringEvent(evt))
            {
                _logger.LogDebug("Skipping recurring event {EventId} - {Reason}", evt.Id, GetSkipReason(evt));
                return;
            }

            // Parse the event start time with proper time zone handling
            var startDateTime = ParseEventDateTime(evt.Start);
            if (!startDateTime.HasValue)
            {
                _logger.LogWarning("Could not parse start time for event {EventId}", evt.Id);
                return;
            }

            // Compute D-5 (5 days before event)
            var dueDateTime = startDateTime.Value.AddDays(-5);
            if (dueDateTime < DateTime.UtcNow.AddMinutes(-5))
            {
                _logger.LogDebug("Skipping event {EventId} - already within 5-day window", evt.Id);
                return;
            }

            // Get or create the task list
            var taskListId = await GetOrCreateTaskListAsync();
            if (string.IsNullOrEmpty(taskListId))
            {
                _logger.LogError("Failed to get or create task list for event {EventId}", evt.Id);
                return;
            }

            // Check if task already exists
            var existingTaskId = await _repo.GetTaskIdAsync(evt.Id ?? string.Empty);
            if (existingTaskId == null)
            {
                await CreateTaskAsync(evt, taskListId, dueDateTime);
            }
            else
            {
                await UpdateTaskAsync(evt, taskListId, existingTaskId, dueDateTime);
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to ensure task for event {EventId}", evt?.Id);
            throw;
        }
    }

    private async Task CreateTaskAsync(Event evt, string taskListId, DateTime dueDateTime)
    {
        try
        {
            var newTask = new TodoTask
            {
                Title = $"📅 Prepare for: {evt.Subject ?? "Untitled Event"}",
                Body = new ItemBody 
                { 
                    ContentType = BodyType.Text, 
                    Content = BuildTaskContent(evt) 
                },
                IsReminderOn = true,
                DueDateTime = new DateTimeTimeZone 
                { 
                    DateTime = dueDateTime.ToString("yyyy-MM-ddTHH:mm:ss.fffK"), 
                    TimeZone = "UTC" 
                },
                ReminderDateTime = new DateTimeTimeZone 
                { 
                    DateTime = dueDateTime.ToString("yyyy-MM-ddTHH:mm:ss.fffK"), 
                    TimeZone = "UTC" 
                },
                Status = Microsoft.Graph.Models.TaskStatus.NotStarted,
                Importance = Microsoft.Graph.Models.Importance.Normal
            };

            // Add linked resource if WebLink is available
            if (!string.IsNullOrEmpty(evt.WebLink))
            {
                newTask.LinkedResources = new List<LinkedResource>
                {
                    new LinkedResource 
                    { 
                        WebUrl = evt.WebLink, 
                        ApplicationName = "Outlook", 
                        DisplayName = "Open event in Outlook" 
                    }
                };
            }

            var createdTask = await _gc.Users[_userId].Todo.Lists[taskListId].Tasks.PostAsync(newTask);
            if (createdTask?.Id != null && !string.IsNullOrEmpty(evt.Id))
            {
                await _repo.UpsertAsync(evt.Id, createdTask.Id);
                _logger.LogInformation("Created task {TaskId} for event {EventId}", createdTask.Id, evt.Id);
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to create task for event {EventId}", evt.Id);
            throw;
        }
    }

    private async Task UpdateTaskAsync(Event evt, string taskListId, string taskId, DateTime dueDateTime)
    {
        try
        {
            // Update the task with new due date and content
            var updateTask = new TodoTask
            {
                Title = $"📅 Prepare for: {evt.Subject ?? "Untitled Event"}",
                Body = new ItemBody 
                { 
                    ContentType = BodyType.Text, 
                    Content = BuildTaskContent(evt) 
                },
                DueDateTime = new DateTimeTimeZone 
                { 
                    DateTime = dueDateTime.ToString("yyyy-MM-ddTHH:mm:ss.fffK"), 
                    TimeZone = "UTC" 
                },
                ReminderDateTime = new DateTimeTimeZone 
                { 
                    DateTime = dueDateTime.ToString("yyyy-MM-ddTHH:mm:ss.fffK"), 
                    TimeZone = "UTC" 
                }
            };

            await _gc.Users[_userId].Todo.Lists[taskListId].Tasks[taskId].PatchAsync(updateTask);
            _logger.LogInformation("Updated task {TaskId} for event {EventId}", taskId, evt.Id);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to update task {TaskId} for event {EventId}", taskId, evt.Id);
            throw;
        }
    }

    private async Task<string?> GetOrCreateTaskListAsync()
    {
        try
        {
            // First, try to find a list named "Calendar Tasks" 
            var lists = await _gc.Users[_userId].Todo.Lists.GetAsync();
            
            var calendarTaskList = lists?.Value?.FirstOrDefault(l => 
                string.Equals(l.DisplayName, "Calendar Tasks", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(l.DisplayName, "Calendar Preparation", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(l.DisplayName, "Event Reminders", StringComparison.OrdinalIgnoreCase));

            if (calendarTaskList != null)
            {
                _logger.LogDebug("Using existing calendar task list: {ListName} ({ListId})", calendarTaskList.DisplayName, calendarTaskList.Id);
                return calendarTaskList.Id;
            }

            // If not found, create a new dedicated list for calendar tasks
            var newList = new TodoTaskList
            {
                DisplayName = "Calendar Preparation"
            };

            var createdList = await _gc.Users[_userId].Todo.Lists.PostAsync(newList);
            _logger.LogInformation("Created new calendar task list: 'Calendar Preparation' ({ListId})", createdList?.Id);
            
            return createdList?.Id;
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to get or create calendar task list");
            return null;
        }
    }

    private DateTime? ParseEventDateTime(DateTimeTimeZone? eventDateTime)
    {
        if (eventDateTime?.DateTime == null) return null;

        try
        {
            var timeZone = eventDateTime.TimeZone ?? "UTC";
            
            // Parse the datetime string
            if (!DateTime.TryParse(eventDateTime.DateTime, out var parsedDateTime))
            {
                return null;
            }

            // Convert to UTC if not already
            if (!string.Equals(timeZone, "UTC", StringComparison.OrdinalIgnoreCase))
            {
                try
                {
                    var tz = TimeZoneInfo.FindSystemTimeZoneById(timeZone);
                    return TimeZoneInfo.ConvertTimeToUtc(parsedDateTime, tz);
                }
                catch (TimeZoneNotFoundException)
                {
                    _logger.LogWarning("Unknown timezone {TimeZone}, treating as UTC", timeZone);
                    return DateTime.SpecifyKind(parsedDateTime, DateTimeKind.Utc);
                }
            }

            return DateTime.SpecifyKind(parsedDateTime, DateTimeKind.Utc);
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Failed to parse event datetime {DateTime} with timezone {TimeZone}", 
                eventDateTime?.DateTime, eventDateTime?.TimeZone);
            return null;
        }
    }

    private string BuildTaskContent(Event evt)
    {
        var content = "";

        if (!string.IsNullOrEmpty(evt.WebLink))
        {
            content += $"Event link: {evt.WebLink}\n\n";
        }

        if (evt.Start?.DateTime != null)
        {
            var startTime = ParseEventDateTime(evt.Start);
            if (startTime.HasValue)
            {
                content += $"Event starts: {startTime.Value:yyyy-MM-dd HH:mm} UTC\n";
            }
        }

        if (evt.End?.DateTime != null)
        {
            var endTime = ParseEventDateTime(evt.End);
            if (endTime.HasValue)
            {
                content += $"Event ends: {endTime.Value:yyyy-MM-dd HH:mm} UTC\n";
            }
        }

        if (!string.IsNullOrEmpty(evt.Location?.DisplayName))
        {
            content += $"Location: {evt.Location.DisplayName}\n";
        }

        if (!string.IsNullOrEmpty(evt.Body?.Content))
        {
            content += $"\nEvent description:\n{evt.Body.Content}\n";
        }

        return content.Trim();
    }

    private bool ShouldSkipRecurringEvent(Event evt)
    {
        // If it's not a recurring event, process normally
        if (evt.Recurrence == null && string.IsNullOrEmpty(evt.SeriesMasterId))
        {
            return false;
        }

        // If this is an occurrence of a recurring series (has SeriesMasterId), skip it
        // We'll only process the series master event
        if (!string.IsNullOrEmpty(evt.SeriesMasterId))
        {
            return true;
        }

        // If this is a series master with infinite recurrence, apply filtering
        if (evt.Recurrence != null)
        {
            var pattern = evt.Recurrence.Pattern;
            var range = evt.Recurrence.Range;

            // Skip if it's an endless recurring pattern
            if (range?.Type == RecurrenceRangeType.NoEnd)
            {
                // Allow only certain types of recurring events and limit them
                return ShouldSkipInfiniteRecurringEvent(evt);
            }

            // For recurring events with an end date, check if they're too far in the future
            if (range?.Type == RecurrenceRangeType.EndDate && range.EndDate != null)
            {
                var endDate = DateTime.Parse(range.EndDate.ToString());
                var maxFutureDate = DateTime.UtcNow.AddMonths(12); // Only create tasks for events ending within 1 year
                
                if (endDate > maxFutureDate)
                {
                    _logger.LogDebug("Skipping long-term recurring event {EventId} ending {EndDate}", evt.Id, endDate);
                    return true;
                }
            }

            // For numbered occurrences, limit the number
            if (range?.Type == RecurrenceRangeType.Numbered && range.NumberOfOccurrences > 52) // More than 1 year of weekly events
            {
                _logger.LogDebug("Skipping high-occurrence recurring event {EventId} with {Count} occurrences", evt.Id, range.NumberOfOccurrences);
                return true;
            }
        }

        return false;
    }

    private bool ShouldSkipInfiniteRecurringEvent(Event evt)
    {
        var pattern = evt.Recurrence?.Pattern;
        if (pattern == null) return true;

        // Allow yearly events (birthdays, anniversaries) - but only create tasks for next few occurrences
        if (pattern.Type == RecurrencePatternType.AbsoluteYearly || pattern.Type == RecurrencePatternType.RelativeYearly)
        {
            return ShouldSkipBasedOnNextOccurrences(evt, 3); // Next 3 years
        }

        // Allow monthly events (bills, etc.) - but only create tasks for next several occurrences  
        if (pattern.Type == RecurrencePatternType.AbsoluteMonthly || pattern.Type == RecurrencePatternType.RelativeMonthly)
        {
            return ShouldSkipBasedOnNextOccurrences(evt, 12); // Next 12 months
        }

        // Skip daily recurring events entirely (too spammy)
        if (pattern.Type == RecurrencePatternType.Daily)
        {
            _logger.LogInformation("Skipping infinite daily recurring event {EventId} - {Subject}", evt.Id, evt.Subject);
            return true;
        }

        // Allow weekly events but limit them
        if (pattern.Type == RecurrencePatternType.Weekly)
        {
            return ShouldSkipBasedOnNextOccurrences(evt, 12); // Next 12 weeks
        }

        // Skip other patterns by default
        return true;
    }

    private bool ShouldSkipBasedOnNextOccurrences(Event evt, int maxOccurrences)
    {
        if (evt?.Start?.DateTime == null) return true;

        try
        {
            var startDateTime = ParseEventDateTime(evt.Start);
            if (!startDateTime.HasValue) return true;

            var occurrenceCount = 0;
            var currentDate = startDateTime.Value;
            var maxDate = DateTime.UtcNow.AddYears(2); // Don't look more than 2 years ahead

            var pattern = evt.Recurrence?.Pattern;
            if (pattern == null) return true;

            // Count how many future occurrences are within our processing window
            while (currentDate <= maxDate && occurrenceCount < maxOccurrences)
            {
                var dueDate = currentDate.AddDays(-5);
                if (dueDate >= DateTime.UtcNow)
                {
                    occurrenceCount++;
                }

                // Calculate next occurrence based on pattern
                switch (pattern.Type)
                {
                    case RecurrencePatternType.Daily:
                        currentDate = currentDate.AddDays(pattern.Interval ?? 1);
                        break;
                    case RecurrencePatternType.Weekly:
                        currentDate = currentDate.AddDays(7 * (pattern.Interval ?? 1));
                        break;
                    case RecurrencePatternType.AbsoluteMonthly:
                    case RecurrencePatternType.RelativeMonthly:
                        currentDate = currentDate.AddMonths(pattern.Interval ?? 1);
                        break;
                    case RecurrencePatternType.AbsoluteYearly:
                    case RecurrencePatternType.RelativeYearly:
                        currentDate = currentDate.AddYears(pattern.Interval ?? 1);
                        break;
                    default:
                        return true; // Skip unknown patterns
                }
            }

            // If we have more than our limit, skip this event
            return occurrenceCount >= maxOccurrences;
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error calculating occurrences for event {EventId}", evt.Id);
            return true; // Skip on error
        }
    }

    private string GetSkipReason(Event evt)
    {
        if (!string.IsNullOrEmpty(evt.SeriesMasterId))
            return "occurrence of recurring series";
        
        if (evt.Recurrence?.Range?.Type == RecurrenceRangeType.NoEnd)
            return "infinite recurring event";
        
        if (evt.Recurrence?.Pattern?.Type == RecurrencePatternType.Daily)
            return "daily recurring event";
        
        return "recurring event filtering applied";
    }
}
