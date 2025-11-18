# Calendar to Todo Automation

An Azure Function application that automatically creates Microsoft To Do tasks from Outlook calendar events, scheduled 5 days before each event.

## Features

- **Automated Task Creation**: Creates preparation tasks 5 days before calendar events
- **Real-time Synchronization**: Uses Microsoft Graph webhooks for instant updates
- **Secure Authentication**: Uses Client Credentials flow for reliable server-side authentication
- **Error Resilience**: Comprehensive error handling and logging
- **Configurable**: Flexible configuration for different environments

## Architecture

### Components

**CalendarToTodo.Functions**: Azure Functions app with:
- `NotificationsFunction`: Handles Graph API webhooks
- `SubscriptionRenewalFunction`: Maintains webhook subscriptions
- `ManualRefreshFunction`: Manual calendar sync endpoint
- `BackfillFunction`: Historical event processing
- `MonthlyRefreshFunction`: Scheduled monthly sync
- `DiagnosticFunction`: Health check and authentication testing
- `GraphClientFactory`: Manages authenticated Graph API clients using Client Credentials
- `ToDoService`: Handles task creation/updates
- `EventMapRepository`: Maps events to tasks using Azure Table Storage

## Prerequisites

- Azure subscription
- Azure App Registration with application permissions
- Azure Storage Account
- Azure Function App

## Setup Instructions

### 1. Azure App Registration

Create an app registration in Azure AD with these **application permissions**:
- `Calendars.Read.All` (Application)
- `Tasks.ReadWrite.All` (Application)

**Important**: Grant admin consent for these permissions.

### 2. Configure Function Application

Update `src/CalendarToTodo.Functions/local.settings.json`:

```json
{
  "Values": {
    "AzureWebJobsStorage": "your-storage-connection-string",
    "Graph:ClientId": "your-client-id",
    "Graph:ClientSecret": "your-client-secret",
    "Graph:TenantId": "consumers",
    "Graph:UserId": "your-email@outlook.com",
    "Subscription:NotificationUrl": "https://your-function-app.azurewebsites.net/api/notifications"
  }
}
```

**Key Configuration Notes:**
- Use `"consumers"` for `TenantId` when targeting personal Microsoft accounts
- Set `Graph:UserId` to the specific user's email address
- The Client Secret is only needed for the Function App (server-side)

### 3. Deploy and Configure Azure Function

1. Deploy the Function App to Azure
2. Add the same configuration settings in the Function App Configuration in Azure Portal
3. Ensure the App Registration has admin consent granted for the application permissions

### 4. Set Up Webhook Subscription

The `SubscriptionRenewalFunction` runs every 6 hours to maintain the Graph API webhook subscription. It will automatically:

- Create initial subscription on first run
- Renew subscriptions before they expire
- Handle subscription failures gracefully

## How It Works

1. **Initial Setup**: Run bootstrap to authenticate and cache user token
2. **Webhook Registration**: Function automatically registers for calendar event notifications
3. **Event Processing**: When calendar events are created/updated:
   - Function receives webhook notification
   - Calculates task due date (event start - 5 days)
   - Creates/updates preparation task in Microsoft To Do
   - Maps event ID to task ID in Azure Table Storage

## Configuration

### Environment Variables

| Variable | Description | Required |
|----------|-------------|----------|
| `Graph:ClientId` | Azure AD App Registration Client ID | Yes |
| `Graph:ClientSecret` | Azure AD App Registration Client Secret | Yes |
| `Graph:TenantId` | Azure AD Tenant ID | Yes |
| `AzureWebJobsStorage` | Azure Storage Connection String | Yes |
| `Subscription:NotificationUrl` | Function webhook endpoint URL | Yes |
| `Storage:TokenCacheContainer` | Blob container for token cache | No (default: graph-token-cache) |
| `Storage:TableName` | Table name for event mapping | No (default: EventTaskMap) |

### Task Creation Logic

- Tasks are created 5 days before the event start time
- Only events with start times are processed (all-day events are skipped)
- Task title format: "Prep: [Event Subject]"
- Task includes event details and link to original calendar event
- Proper time zone handling ensures accurate scheduling

## Development

### Local Development

1. Install dependencies:
```bash
dotnet restore
```

2. Run locally:
```bash
cd src/CalendarToTodo.Functions
func start
```

### Building

```bash
dotnet build
```

### Testing

The webhook endpoint supports GET requests for validation and POST requests for notifications. Test the validation endpoint:

```
GET https://your-function.azurewebsites.net/api/notifications?validationToken=test
```

## Troubleshooting

### Common Issues

1. **Authentication Failures**: Ensure app registration permissions are granted and admin consent is provided
2. **Webhook Registration Fails**: Check notification URL is accessible and returns proper validation token
3. **Task Creation Fails**: Verify To Do permissions and task list exists
4. **Token Cache Issues**: Re-run bootstrap application to refresh token cache

### Logging

The application uses structured logging with Application Insights. Monitor these log categories:

- `CalendarToTodo.Functions.NotificationsFunction`
- `CalendarToTodo.Functions.SubscriptionRenewalFunction`
- `CalendarToTodo.Functions.ToDoService`

## Utility Tools

The `tools/` directory contains PowerShell scripts for common operations:

- `validate-config.ps1` - Validates your configuration settings
- `run-backfill.ps1` - Manually runs historical calendar event processing
- `run-monthly-refresh.ps1` - Manually triggers monthly calendar sync

## Documentation

Additional documentation is available in the `docs/` directory:

- `SESSION-SUMMARY.md` - Detailed implementation notes and troubleshooting guide

## Security Considerations

- Client secrets should be stored securely (Key Vault recommended)
- All Graph API calls use secure Client Credentials flow
- Webhook endpoints use function-level authorization
- Application permissions require admin consent

## License

This project is provided as-is for educational and development purposes.
