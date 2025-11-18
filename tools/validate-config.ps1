# Configuration Validation Script
# Run this to check if your settings are ready

param(
    [switch]$ShowValues
)

Write-Host "`n🔍 Configuration Validation" -ForegroundColor Blue
Write-Host "============================`n" -ForegroundColor Blue

# Check Functions config
$functionsConfig = "src\CalendarToTodo.Functions\local.settings.json"

function Test-ConfigValue {
    param($Value, $Name, $Required = $true)
    
    if ([string]::IsNullOrEmpty($Value) -or $Value.StartsWith("YOUR_") -or $Value.Contains("<")) {
        if ($Required) {
            Write-Host "❌ $Name - NOT CONFIGURED" -ForegroundColor Red
            return $false
        } else {
            Write-Host "⚠️  $Name - Optional (not set)" -ForegroundColor Yellow
            return $true
        }
    } else {
        if ($ShowValues) {
            Write-Host "✅ $Name - $Value" -ForegroundColor Green
        } else {
            Write-Host "✅ $Name - Configured" -ForegroundColor Green
        }
        return $true
    }
}

# Test Functions Configuration
Write-Host "📋 Functions Configuration:" -ForegroundColor Cyan
if (Test-Path $functionsConfig) {
    $functions = Get-Content $functionsConfig | ConvertFrom-Json
    $allGood = $true
    
    $allGood = (Test-ConfigValue $functions.Values.'Graph:ClientId' "Graph:ClientId") -and $allGood
    $allGood = (Test-ConfigValue $functions.Values.'Graph:ClientSecret' "Graph:ClientSecret") -and $allGood
    $allGood = (Test-ConfigValue $functions.Values.'Graph:TenantId' "Graph:TenantId") -and $allGood
    $allGood = (Test-ConfigValue $functions.Values.'Graph:UserId' "Graph:UserId") -and $allGood
    $allGood = (Test-ConfigValue $functions.Values.'AzureWebJobsStorage' "AzureWebJobsStorage") -and $allGood
    $allGood = (Test-ConfigValue $functions.Values.'Subscription:NotificationUrl' "NotificationUrl") -and $allGood
} else {
    Write-Host "❌ Functions config file not found" -ForegroundColor Red
    $allGood = $false
}

Write-Host ""

# Note: Bootstrap project removed - using Client Credentials flow
Write-Host "ℹ️  Bootstrap configuration no longer needed (Client Credentials flow)" -ForegroundColor Yellow

Write-Host ""

# Note: Local storage no longer used
Write-Host "ℹ️  Local Storage (Azurite) no longer used - removed" -ForegroundColor Yellow
try {
    $response = Invoke-WebRequest -Uri "http://127.0.0.1:10000" -TimeoutSec 2 -ErrorAction SilentlyContinue
    Write-Host "✅ Azurite Blob Service - Running" -ForegroundColor Green
} catch {
    Write-Host "❌ Azurite Blob Service - Not running" -ForegroundColor Red
    Write-Host "   Run: .\start-storage-emulator.ps1" -ForegroundColor Yellow
    $allGood = $false
}

Write-Host ""

# Summary
if ($allGood) {
    Write-Host "🎉 Configuration Status: READY!" -ForegroundColor Green
    Write-Host "✅ You can now proceed to Step 2 (Azure App Registration)" -ForegroundColor Green
} else {
    Write-Host "⚠️  Configuration Status: NEEDS ATTENTION" -ForegroundColor Yellow
    Write-Host "📝 Please complete the missing configurations above" -ForegroundColor Yellow
}

Write-Host "`n💡 Usage:" -ForegroundColor Magenta
Write-Host "   .\validate-config.ps1           - Check configuration" -ForegroundColor White
Write-Host "   .\validate-config.ps1 -ShowValues - Show actual values" -ForegroundColor White