using Microsoft.Azure.Functions.Worker;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;
using Microsoft.Graph;
using Microsoft.Graph.Models;

namespace CalendarToTodo.Functions;

public class SubscriptionRenewalFunction
{
    private readonly ILogger<SubscriptionRenewalFunction> _logger;
    private readonly IConfiguration _config;
    private readonly GraphClientFactory _factory;

    public SubscriptionRenewalFunction(ILogger<SubscriptionRenewalFunction> logger, IConfiguration config, GraphClientFactory factory)
    { 
        _logger = logger;
        _config = config; 
        _factory = factory; 
    }

    [Function("subscription-renewal")]
    public async Task Run([TimerTrigger("0 0 */6 * * *")] TimerInfo timer)
    {
        try
        {
            _logger.LogInformation("Starting subscription renewal process");

            var gc = await _factory.CreateAsync();
            var resource = _config["Subscription:Resource"] ?? "/me/events";
            var changeType = _config["Subscription:ChangeType"] ?? "created,updated,deleted";
            var notificationUrl = _config["Subscription:NotificationUrl"];
            
            if (string.IsNullOrEmpty(notificationUrl))
            {
                _logger.LogError("Subscription:NotificationUrl is not configured");
                return;
            }

            var leadHours = int.TryParse(_config["Subscription:LeadTimeHours"], out var h) ? h : 24;

            // Find existing subscription to this resource + URL
            var subscriptions = await gc.Subscriptions.GetAsync();
            var existingSubscription = subscriptions?.Value?.FirstOrDefault(s => 
                s.Resource == resource && s.NotificationUrl == notificationUrl);

            var newExpiry = DateTimeOffset.UtcNow.AddHours(48); // Max for Outlook calendar resources

            if (existingSubscription == null)
            {
                await CreateNewSubscriptionAsync(gc, resource, changeType, notificationUrl, newExpiry);
            }
            else
            {
                await RenewSubscriptionIfNeededAsync(gc, existingSubscription, leadHours, newExpiry);
            }

            _logger.LogInformation("Subscription renewal process completed");
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed during subscription renewal");
            throw;
        }
    }

    private async Task CreateNewSubscriptionAsync(GraphServiceClient gc, string resource, string changeType, string notificationUrl, DateTimeOffset expiry)
    {
        try
        {
            var newSubscription = new Subscription
            {
                Resource = resource,
                ChangeType = changeType,
                NotificationUrl = notificationUrl,
                ExpirationDateTime = expiry,
                ClientState = Guid.NewGuid().ToString("N")
            };

            var createdSubscription = await gc.Subscriptions.PostAsync(newSubscription);
            _logger.LogInformation("Created new subscription {SubscriptionId} expiring at {Expiry}", 
                createdSubscription?.Id, expiry);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to create new subscription");
            throw;
        }
    }

    private async Task RenewSubscriptionIfNeededAsync(GraphServiceClient gc, Subscription subscription, int leadHours, DateTimeOffset newExpiry)
    {
        try
        {
            if (subscription.ExpirationDateTime <= DateTimeOffset.UtcNow.AddHours(leadHours))
            {
                var updateSubscription = new Subscription 
                { 
                    ExpirationDateTime = newExpiry 
                };

                await gc.Subscriptions[subscription.Id].PatchAsync(updateSubscription);
                _logger.LogInformation("Renewed subscription {SubscriptionId} to expire at {Expiry}", 
                    subscription.Id, newExpiry);
            }
            else
            {
                _logger.LogDebug("Subscription {SubscriptionId} does not need renewal yet (expires {Expiry})", 
                    subscription.Id, subscription.ExpirationDateTime);
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to renew subscription {SubscriptionId}", subscription.Id);
            throw;
        }
    }
}
