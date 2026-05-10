#Requires -Modules PnP.PowerShell
<#
.SYNOPSIS
    Seeds ChecklistTemplates and SystemsRegistry lists from CSV files.
    Run AFTER provision.ps1.

.PARAMETER SiteUrl
    Full URL of the IT-Ops SharePoint site.

.PARAMETER TemplatesPath
    Path to the templates folder containing CSV files.
    Defaults to the templates/ subfolder relative to this script.

.EXAMPLE
    .\seed-templates.ps1 `
        -SiteUrl "https://contoso.sharepoint.com/sites/IT-Ops" `
        -TemplatesPath ".\templates"
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SiteUrl,
    [string]$TemplatesPath = (Join-Path $PSScriptRoot "templates")
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Write-Step([string]$msg) { Write-Host "`n==> $msg" -ForegroundColor Cyan }
function Write-Done([string]$msg) { Write-Host "    [OK] $msg" -ForegroundColor Green }
function Write-Warn([string]$msg) { Write-Host "    [!]  $msg" -ForegroundColor Yellow }

Write-Step "Connecting to $SiteUrl"
Connect-PnPOnline -Url $SiteUrl -Interactive
Write-Done "Connected"

# ---------------------------------------------------------------------------
# Helper: upsert a ChecklistTemplates item by Title + Process_Type + User_Type
# ---------------------------------------------------------------------------
function Upsert-ChecklistTemplate([PSCustomObject]$row) {
    $existing = Get-PnPListItem -List "ChecklistTemplates" `
        -Query "<View><Query><Where><And><Eq><FieldRef Name='Title'/><Value Type='Text'>$($row.Title)</Value></Eq><Eq><FieldRef Name='Process_Type'/><Value Type='Choice'>$($row.Process_Type)</Value></Eq></And></Where></Query></View>" `
        -ErrorAction SilentlyContinue

    $values = @{
        Title              = $row.Title
        User_Type          = ($row.User_Type -split ',').Trim()
        Process_Type       = $row.Process_Type
        Phase              = $row.Phase
        Category           = $row.Category
        System_Name        = $row.System_Name
        Assigned_Team      = $row.Assigned_Team
        SLA_Days           = [int]$row.SLA_Days
        Is_Required        = ($row.Is_Required -eq "TRUE")
        Requires_Approval  = ($row.Requires_Approval -eq "TRUE")
        Approval_Roles     = if ($row.Approval_Roles) { ($row.Approval_Roles -split ',').Trim() } else { @() }
        Min_Approvers      = if ($row.Min_Approvers) { [int]$row.Min_Approvers } else { 0 }
        Sequence           = [int]$row.Sequence
        Description        = $row.Description
        Automation_Endpoint = $row.Automation_Endpoint
    }

    if ($existing) {
        Set-PnPListItem -List "ChecklistTemplates" -Identity $existing.Id -Values $values | Out-Null
        Write-Host "    Updated: $($row.Title)" -ForegroundColor DarkGray
    } else {
        Add-PnPListItem -List "ChecklistTemplates" -Values $values | Out-Null
        Write-Host "    Added:   $($row.Title)" -ForegroundColor DarkGray
    }
}

# ---------------------------------------------------------------------------
# Load all checklist CSV files
# ---------------------------------------------------------------------------
$csvFiles = @(
    "checklist-standard-fte.csv",
    "checklist-standard-contractor.csv",
    "checklist-it-admin.csv",
    "checklist-cybersecurity.csv",
    "checklist-biz-system-admin.csv"
)

foreach ($file in $csvFiles) {
    $path = Join-Path $TemplatesPath $file
    if (-not (Test-Path $path)) {
        Write-Warn "CSV not found, skipping: $path"
        continue
    }
    Write-Step "Loading $file"
    $rows = Import-Csv -Path $path
    $count = 0
    foreach ($row in $rows) {
        Upsert-ChecklistTemplate $row
        $count++
    }
    Write-Done "Loaded $count items from $file"
}

# ---------------------------------------------------------------------------
# Load SystemsRegistry seed
# ---------------------------------------------------------------------------
Write-Step "Loading systems-registry-seed.csv"
$sysPath = Join-Path $TemplatesPath "systems-registry-seed.csv"
if (-not (Test-Path $sysPath)) {
    Write-Warn "systems-registry-seed.csv not found at $sysPath — skipping SystemsRegistry seed."
} else {
    $sysRows = Import-Csv -Path $sysPath
    $sysCount = 0
    foreach ($sys in $sysRows) {
        $existing = Get-PnPListItem -List "SystemsRegistry" `
            -Query "<View><Query><Where><Eq><FieldRef Name='Title'/><Value Type='Text'>$($sys.Title)</Value></Eq></Where></Query></View>" `
            -ErrorAction SilentlyContinue

        $values = @{
            Title                      = $sys.Title
            Department                 = $sys.Department
            Admin_Team                 = $sys.Admin_Team
            Standard_Users_Get_Access  = ($sys.Standard_Users_Get_Access -eq "TRUE")
            Notes                      = $sys.Notes
        }

        if ($existing) {
            Set-PnPListItem -List "SystemsRegistry" -Identity $existing.Id -Values $values | Out-Null
            Write-Host "    Updated: $($sys.Title)" -ForegroundColor DarkGray
        } else {
            Add-PnPListItem -List "SystemsRegistry" -Values $values | Out-Null
            Write-Host "    Added:   $($sys.Title)" -ForegroundColor DarkGray
        }
        $sysCount++
    }
    Write-Done "Loaded $sysCount systems into SystemsRegistry"
    Write-Host ""
    Write-Host "  IMPORTANT: Application_Owner and Application_Owner_Backup columns require" -ForegroundColor Yellow
    Write-Host "  Person fields which cannot be set from CSV (no UPN available at seed time)." -ForegroundColor Yellow
    Write-Host "  After seeding, populate these fields in the SystemsRegistry list manually" -ForegroundColor Yellow
    Write-Host "  or via a separate script using Set-PnPListItem with user lookup values." -ForegroundColor Yellow
    Write-Host "  Flow 07 will alert IT Manager for any system with a missing Application_Owner." -ForegroundColor Yellow
}

# ---------------------------------------------------------------------------
# Summary
# ---------------------------------------------------------------------------
$totalTemplates = (Get-PnPListItem -List "ChecklistTemplates" -PageSize 5000).Count
$totalSystems   = (Get-PnPListItem -List "SystemsRegistry"    -PageSize 5000).Count

Write-Host "`n" + ("=" * 60) -ForegroundColor Green
Write-Host "Seeding complete." -ForegroundColor Green
Write-Host "  ChecklistTemplates: $totalTemplates items" -ForegroundColor Green
Write-Host "  SystemsRegistry:    $totalSystems systems" -ForegroundColor Green
Write-Host ""
Write-Host "Next: populate Application_Owner fields in SystemsRegistry, then import Power Automate flows."
