using System.Text.Json.Serialization;

namespace CalendarToTodo.Functions;

// Microsoft Graph webhook notification models
public class NotificationCollection
{
    [JsonPropertyName("value")]
    public IEnumerable<Notification>? Value { get; set; }
}

public class Notification
{
    [JsonPropertyName("subscriptionId")]
    public string? SubscriptionId { get; set; }

    [JsonPropertyName("changeType")]
    public string? ChangeType { get; set; }

    [JsonPropertyName("clientState")]
    public string? ClientState { get; set; }

    [JsonPropertyName("subscriptionExpirationDateTime")]
    public DateTimeOffset? SubscriptionExpirationDateTime { get; set; }

    [JsonPropertyName("resource")]
    public string? Resource { get; set; }

    [JsonPropertyName("tenantId")]
    public string? TenantId { get; set; }

    [JsonPropertyName("resourceData")]
    public ResourceData? ResourceData { get; set; }

    [JsonPropertyName("encryptedContent")]
    public EncryptedContent? EncryptedContent { get; set; }
}

public class ResourceData
{
    [JsonPropertyName("@odata.type")]
    public string? ODataType { get; set; }

    [JsonPropertyName("@odata.id")]
    public string? ODataId { get; set; }

    [JsonPropertyName("@odata.etag")]
    public string? ODataEtag { get; set; }

    [JsonPropertyName("id")]
    public string? Id { get; set; }
}

public class EncryptedContent
{
    [JsonPropertyName("data")]
    public string? Data { get; set; }

    [JsonPropertyName("dataSignature")]
    public string? DataSignature { get; set; }

    [JsonPropertyName("dataKey")]
    public string? DataKey { get; set; }

    [JsonPropertyName("encryptionCertificateId")]
    public string? EncryptionCertificateId { get; set; }

    [JsonPropertyName("encryptionCertificateThumbprint")]
    public string? EncryptionCertificateThumbprint { get; set; }
}

// Application configuration models
public class AppConfiguration
{
    public string? ClientId { get; set; }
    public string? TenantId { get; set; }
    public string? ClientSecret { get; set; }
    public string? StorageConnectionString { get; set; }
    public string? TokenCacheContainer { get; set; } = "tokens";
    public string? EventMapTableName { get; set; } = "EventTaskMapping";
    public string? NotificationUrl { get; set; }
    public bool EnableDetailedLogging { get; set; } = false;
}

// Error handling models
public class ApiError
{
    public string? Code { get; set; }
    public string? Message { get; set; }
    public string? Target { get; set; }
    public Dictionary<string, object>? Details { get; set; }
    public ApiError? InnerError { get; set; }
}

public class ApiErrorResponse
{
    [JsonPropertyName("error")]
    public ApiError? Error { get; set; }
}

// Task synchronization models
public class TaskSyncResult
{
    public bool Success { get; set; }
    public string? TaskId { get; set; }
    public string? EventId { get; set; }
    public string? ErrorMessage { get; set; }
    public TaskSyncOperation Operation { get; set; }
    public DateTime ProcessedAt { get; set; } = DateTime.UtcNow;
}

public enum TaskSyncOperation
{
    Created,
    Updated,
    Deleted,
    Skipped
}

// Health check models
public class HealthCheckResult
{
    public string Service { get; set; } = string.Empty;
    public bool IsHealthy { get; set; }
    public string? Message { get; set; }
    public DateTime CheckedAt { get; set; } = DateTime.UtcNow;
    public TimeSpan ResponseTime { get; set; }
}

public class SystemHealthStatus
{
    public bool OverallHealth { get; set; }
    public DateTime CheckedAt { get; set; } = DateTime.UtcNow;
    public IList<HealthCheckResult> Services { get; set; } = new List<HealthCheckResult>();
}

// Subscription management models
public class SubscriptionInfo
{
    public string? Id { get; set; }
    public string? Resource { get; set; }
    public string? ChangeType { get; set; }
    public DateTimeOffset? ExpirationDateTime { get; set; }
    public string? NotificationUrl { get; set; }
    public string? ClientState { get; set; }
    public DateTime CreatedAt { get; set; }
    public bool IsExpiringSoon => ExpirationDateTime.HasValue && 
                                  ExpirationDateTime.Value.Subtract(DateTimeOffset.UtcNow).TotalHours <= 1;
}

public class SubscriptionRenewalResult
{
    public bool Success { get; set; }
    public string? SubscriptionId { get; set; }
    public string? ErrorMessage { get; set; }
    public DateTimeOffset? NewExpirationDateTime { get; set; }
    public SubscriptionAction Action { get; set; }
    public DateTime ProcessedAt { get; set; } = DateTime.UtcNow;
}

public enum SubscriptionAction
{
    Renewed,
    Created,
    Failed,
    Skipped
}