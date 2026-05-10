#Requires -Modules ExchangeOnlineManagement
<#
.SYNOPSIS
    Configures Microsoft Purview retention labels and policies to enforce
    7-year immutable retention on the ImmutableAuditLog SharePoint list.

    Items in ImmutableAuditLog are auto-declared as records on creation:
    they cannot be edited or deleted for the retention duration.

.PARAMETER TenantAdminEmail
    Global Admin or Compliance Admin UPN used to authenticate.

.EXAMPLE
    .\retention-policy.ps1 -TenantAdminEmail "admin@contoso.com"

.NOTES
    Requires: Exchange Online Management module (Connect-IPPSSession for Security & Compliance)
    Permissions: Compliance Administrator or higher
    Run AFTER provision.ps1 has created the SharePoint site and lists.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$TenantAdminEmail,
    [string]$SharePointSiteUrl = "https://contoso.sharepoint.com/sites/IT-Ops",
    [int]$RetentionYears = 7,
    [string]$LabelName = "ComplianceRecord-ITOps",
    [string]$PolicyName = "ITOps-AuditLog-Retention"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Write-Step([string]$msg) { Write-Host "`n==> $msg" -ForegroundColor Cyan }
function Write-Done([string]$msg) { Write-Host "    [OK] $msg" -ForegroundColor Green }

# ---------------------------------------------------------------------------
# 1. Connect to Security & Compliance
# ---------------------------------------------------------------------------
Write-Step "Connecting to Security & Compliance Center"
Connect-IPPSSession -UserPrincipalName $TenantAdminEmail
Write-Done "Connected"

# ---------------------------------------------------------------------------
# 2. Create retention label
# ---------------------------------------------------------------------------
Write-Step "Creating retention label: $LabelName"

$existingLabel = Get-ComplianceTag -Identity $LabelName -ErrorAction SilentlyContinue
if (-not $existingLabel) {
    New-ComplianceTag `
        -Name $LabelName `
        -Comment "7-year immutable retention for IT Ops onboarding/offboarding audit log. Items declared as records on creation." `
        -RetentionAction Keep `
        -RetentionDuration ([int]($RetentionYears * 365)) `
        -RetentionType CreationAgeInDays `
        -IsRecordLabel $true `
        -Regulatory $false

    Write-Done "Label '$LabelName' created (Keep $RetentionYears years, record-locked)"
} else {
    Write-Done "Label '$LabelName' already exists — skipping creation"
}

# ---------------------------------------------------------------------------
# 3. Create auto-apply retention policy targeting the SharePoint list
# ---------------------------------------------------------------------------
Write-Step "Creating auto-apply label policy: $PolicyName"

$existingPolicy = Get-RetentionCompliancePolicy -Identity $PolicyName -ErrorAction SilentlyContinue
if (-not $existingPolicy) {
    New-RetentionCompliancePolicy `
        -Name $PolicyName `
        -SharePointLocation $SharePointSiteUrl `
        -Comment "Auto-applies ComplianceRecord label to IT-Ops site ImmutableAuditLog list"

    New-RetentionComplianceRule `
        -Name "$PolicyName-Rule" `
        -Policy $PolicyName `
        -ApplyComplianceTag $LabelName `
        -ContentMatchQuery "path:$SharePointSiteUrl/Lists/ImmutableAuditLog"

    Write-Done "Policy '$PolicyName' created targeting: $SharePointSiteUrl/Lists/ImmutableAuditLog"
} else {
    Write-Done "Policy '$PolicyName' already exists — skipping creation"
}

# ---------------------------------------------------------------------------
# 4. Enable audit log export to Azure Storage (optional but recommended)
# ---------------------------------------------------------------------------
Write-Step "Checking Unified Audit Log status"
$auditStatus = Get-AdminAuditLogConfig
if (-not $auditStatus.UnifiedAuditLogIngestionEnabled) {
    Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled $true
    Write-Done "Unified Audit Log enabled"
} else {
    Write-Done "Unified Audit Log already enabled"
}

# ---------------------------------------------------------------------------
# 5. Summary and next steps
# ---------------------------------------------------------------------------
Write-Host "`n" + ("=" * 60) -ForegroundColor Green
Write-Host "Purview configuration complete." -ForegroundColor Green
Write-Host ""
Write-Host "Label: $LabelName" -ForegroundColor Green
Write-Host "  - Retention: $RetentionYears years from creation date"
Write-Host "  - Type: Record (items locked — cannot be edited or deleted)"
Write-Host "  - Action after retention: Keep for review (no auto-delete)"
Write-Host ""
Write-Host "Policy: $PolicyName" -ForegroundColor Green
Write-Host "  - Scope: $SharePointSiteUrl/Lists/ImmutableAuditLog"
Write-Host "  - Auto-applies label to all new items in the list"
Write-Host ""
Write-Host "Next steps:" -ForegroundColor Yellow
Write-Host "  1. Allow 1-24 hours for auto-apply policy to propagate."
Write-Host "  2. Verify in Purview Compliance portal > Information Protection > Labels."
Write-Host "  3. Test: create an item in ImmutableAuditLog and confirm label is applied."
Write-Host "  4. Attempt to delete the labelled item — should be blocked."
Write-Host "  5. For audit export to Azure Storage: configure Content Search export or"
Write-Host "     use eDiscovery export from the Compliance portal."
Write-Host ""
Write-Host "IMPORTANT: The Power Automate service principal must be granted" -ForegroundColor Yellow
Write-Host "Add-only permissions on ImmutableAuditLog (not Edit/Delete)." -ForegroundColor Yellow
Write-Host "Records declared via Purview will block all modifications regardless," -ForegroundColor Yellow
Write-Host "but the list permission is a second layer of defence." -ForegroundColor Yellow
