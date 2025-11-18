# Backfill script to process existing calendar events
param(
    [string]$FunctionAppName = "calendar-todo-qjpcybgj",
    [switch]$WhatIf
)

$backfillUrl = "https://$FunctionAppName.azurewebsites.net/api/backfill"

Write-Host "🔄 Calendar Event Backfill Tool" -ForegroundColor Cyan
Write-Host "================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "This will process all existing calendar events from the last 30 days"
Write-Host "to 1 year in the future and create corresponding tasks."
Write-Host ""
Write-Host "Function App: $FunctionAppName" -ForegroundColor Yellow
Write-Host "Backfill URL: $backfillUrl" -ForegroundColor Yellow
Write-Host ""

if ($WhatIf) {
    Write-Host "⚠️  WHAT-IF MODE: No actual changes will be made" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "What would happen:"
    Write-Host "1. Fetch all calendar events from last 30 days to next year"
    Write-Host "2. Apply smart recurring event filtering"
    Write-Host "3. Create tasks in 'Calendar Preparation' list for events needing 5-day reminders"
    Write-Host "4. Skip events that already have tasks"
    Write-Host ""
    Write-Host "To run for real, use: .\run-backfill.ps1 -FunctionAppName $FunctionAppName"
    return
}

Write-Host "⚠️  This will create tasks for existing calendar events." -ForegroundColor Yellow
Write-Host "Do you want to continue? (Y/N): " -NoNewline -ForegroundColor Yellow
$confirmation = Read-Host

if ($confirmation -ne 'Y' -and $confirmation -ne 'y') {
    Write-Host "❌ Backfill cancelled by user" -ForegroundColor Red
    return
}

Write-Host ""
Write-Host "🚀 Starting backfill process..." -ForegroundColor Green

try {
    $response = Invoke-RestMethod -Uri $backfillUrl -Method Post -ContentType "application/json"
    
    Write-Host "✅ Backfill completed successfully!" -ForegroundColor Green
    Write-Host ""
    Write-Host "📊 Summary:" -ForegroundColor Cyan
    Write-Host "   Total Events Found: $($response.summary.totalEvents)" -ForegroundColor White
    Write-Host "   Tasks Created: $($response.summary.processed)" -ForegroundColor Green
    Write-Host "   Already Existed: $($response.summary.skipped)" -ForegroundColor Yellow
    Write-Host "   Errors: $($response.summary.errors)" -ForegroundColor Red
    Write-Host ""
    
    if ($response.summary.processed -gt 0) {
        Write-Host "🎯 Check your 'Calendar Preparation' task list in Microsoft To Do!" -ForegroundColor Green
    }
    
    if ($response.summary.errors -gt 0) {
        Write-Host "⚠️  Some events had errors. Check the Azure Function logs for details." -ForegroundColor Yellow
    }
}
catch {
    Write-Host "❌ Backfill failed: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host ""
    Write-Host "🔍 Troubleshooting:" -ForegroundColor Yellow
    Write-Host "1. Ensure the function app is running"
    Write-Host "2. Check that authentication tokens are valid"
    Write-Host "3. Verify network connectivity to Azure"
    Write-Host "4. Check Azure Function logs for detailed error information"
}

Write-Host ""
Write-Host "🏁 Backfill process completed." -ForegroundColor Cyan