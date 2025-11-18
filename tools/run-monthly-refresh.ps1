# Monthly refresh script to process current and next month's calendar events
param(
    [string]$FunctionAppName = "calendar-todo-qjpcybgj",
    [switch]$WhatIf
)

$refreshUrl = "https://$FunctionAppName.azurewebsites.net/api/manual-refresh"

Write-Host "🗓️  Monthly Calendar Event Refresh Tool" -ForegroundColor Cyan
Write-Host "======================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "This will process all calendar events from 5 days ago through the next 40 days"
Write-Host "and create corresponding tasks (ensuring no early-month events are missed)."
Write-Host ""
Write-Host "Function App: $FunctionAppName" -ForegroundColor Yellow
Write-Host "Refresh URL: $refreshUrl" -ForegroundColor Yellow
Write-Host ""

if ($WhatIf) {
    Write-Host "⚠️  WHAT-IF MODE: No actual changes will be made" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "What would happen:"
    Write-Host "1. Fetch all calendar events from 5 days ago through next 40 days"
    Write-Host "2. Skip recurring event filtering (monthly cycle prevents spam)"
    Write-Host "3. Create/update tasks in 'Calendar Preparation' list for events needing 5-day reminders"
    Write-Host "4. Update existing tasks if events changed"
    Write-Host "5. Ensure no early-month events (like rent on 1st) are missed"
    Write-Host ""
    Write-Host "To run for real, use: .\run-monthly-refresh.ps1 -FunctionAppName $FunctionAppName"
    return
}

Write-Host "⚠️  This will refresh tasks for events from 5 days ago through the next 40 days." -ForegroundColor Yellow
Write-Host "Do you want to continue? (Y/N): " -NoNewline -ForegroundColor Yellow
$confirmation = Read-Host

if ($confirmation -ne 'Y' -and $confirmation -ne 'y') {
    Write-Host "❌ Monthly refresh cancelled by user" -ForegroundColor Red
    return
}

Write-Host ""
Write-Host "🗓️  Starting monthly refresh process..." -ForegroundColor Green

try {
    $response = Invoke-RestMethod -Uri $refreshUrl -Method Post -ContentType "application/json"
    
    Write-Host "✅ Monthly refresh completed successfully!" -ForegroundColor Green
    Write-Host ""
    Write-Host "📊 Summary:" -ForegroundColor Cyan
    Write-Host "   Total Events Found: $($response.summary.totalEvents)" -ForegroundColor White
    Write-Host "   Tasks Created/Updated: $($response.summary.processed)" -ForegroundColor Green
    Write-Host "   Skipped (All-day): $($response.summary.skipped)" -ForegroundColor Yellow
    Write-Host "   Errors: $($response.summary.errors)" -ForegroundColor Red
    Write-Host ""
    
    if ($response.summary.processed -gt 0) {
        Write-Host "🎯 Your 'Calendar Preparation' task list has been refreshed!" -ForegroundColor Green
        Write-Host "🔗 https://to-do.office.com/" -ForegroundColor Blue
        Write-Host ""
        Write-Host "💡 This includes recurring events that were previously limited." -ForegroundColor Cyan
    } else {
        Write-Host "ℹ️  No tasks created - you may not have events requiring preparation." -ForegroundColor Cyan
    }
    
    if ($response.summary.errors -gt 0) {
        Write-Host "⚠️  Some events had errors. Check the Azure Function logs for details." -ForegroundColor Yellow
    }
}
catch {
    Write-Host "❌ Monthly refresh failed: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host ""
    Write-Host "🔍 Troubleshooting:" -ForegroundColor Yellow
    Write-Host "1. Ensure the function app is running"
    Write-Host "2. Check that authentication tokens are valid"
    Write-Host "3. Verify network connectivity to Azure"
    Write-Host "4. Check Azure Function logs for detailed error information"
}

Write-Host ""
Write-Host "🏁 Monthly refresh process completed." -ForegroundColor Cyan
Write-Host ""
Write-Host "📝 Remember: This runs automatically on the 25th of each month at 6 AM UTC" -ForegroundColor Cyan
Write-Host "   (6 days before month-end to catch early-month events like rent)" -ForegroundColor Gray
Write-Host "   You only need to run this manually if you want to refresh mid-month" -ForegroundColor Gray