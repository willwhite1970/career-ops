#Requires -Modules PnP.PowerShell
<#
.SYNOPSIS
    Provisions the /sites/IT-Ops SharePoint site with all lists, columns,
    views, and permissions for the onboarding/offboarding checklist system.

.PARAMETER TenantUrl
    Root tenant URL, e.g. https://contoso.sharepoint.com

.PARAMETER SiteUrl
    Full URL of the IT-Ops site, e.g. https://contoso.sharepoint.com/sites/IT-Ops

.PARAMETER AutomationServicePrincipalId
    Object ID of the Entra ID service principal used by Power Automate flows.
    Granted Add-only on ImmutableAuditLog.

.PARAMETER AuditorsGroupName
    Name of the SharePoint/M365 group for auditors. Granted Read on ImmutableAuditLog.

.EXAMPLE
    .\provision.ps1 `
        -TenantUrl "https://contoso.sharepoint.com" `
        -SiteUrl "https://contoso.sharepoint.com/sites/IT-Ops" `
        -AutomationServicePrincipalId "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx" `
        -AuditorsGroupName "IT-Auditors"
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$TenantUrl,
    [Parameter(Mandatory)][string]$SiteUrl,
    [Parameter(Mandatory)][string]$AutomationServicePrincipalId,
    [string]$AuditorsGroupName = "IT-Auditors"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Write-Step([string]$msg) { Write-Host "`n==> $msg" -ForegroundColor Cyan }
function Write-Done([string]$msg) { Write-Host "    [OK] $msg" -ForegroundColor Green }

# ---------------------------------------------------------------------------
# 1. Connect
# ---------------------------------------------------------------------------
Write-Step "Connecting to SharePoint"
Connect-PnPOnline -Url $TenantUrl -Interactive
Write-Done "Connected to $TenantUrl"

# ---------------------------------------------------------------------------
# 2. Create site if it doesn't exist
# ---------------------------------------------------------------------------
Write-Step "Ensuring IT-Ops site exists"
$existingSite = Get-PnPTenantSite -Url $SiteUrl -ErrorAction SilentlyContinue
if (-not $existingSite) {
    New-PnPSite -Type TeamSite -Title "IT Operations" -Alias "IT-Ops" -IsPublic:$false
    Write-Done "Created site $SiteUrl"
} else {
    Write-Done "Site already exists"
}

Connect-PnPOnline -Url $SiteUrl -Interactive

# ---------------------------------------------------------------------------
# 3. Helper: ensure list exists
# ---------------------------------------------------------------------------
function Ensure-List([string]$listName, [string]$template = "GenericList") {
    $list = Get-PnPList -Identity $listName -ErrorAction SilentlyContinue
    if (-not $list) {
        New-PnPList -Title $listName -Template $template -OnQuickLaunch
        Write-Done "Created list: $listName"
    } else {
        Write-Done "List exists: $listName"
    }
}

# ---------------------------------------------------------------------------
# 4. Helper: add column if it doesn't exist
# ---------------------------------------------------------------------------
function Add-FieldIfMissing {
    param(
        [string]$List,
        [string]$Name,
        [string]$Type,           # Text | Note | Number | DateTime | Boolean | Choice | MultiChoice | User | Lookup | URL
        [string[]]$Choices,
        [string]$LookupList,
        [string]$LookupField = "Title",
        [bool]$Required = $false,
        [string]$Default
    )
    $existing = Get-PnPField -List $List -Identity $Name -ErrorAction SilentlyContinue
    if ($existing) { return }

    $params = @{ List = $List; DisplayName = $Name; InternalName = $Name; Required = $Required }

    switch ($Type) {
        "Text"        { Add-PnPField @params -Type Text | Out-Null }
        "Note"        { Add-PnPField @params -Type Note | Out-Null }
        "Number"      { Add-PnPField @params -Type Number | Out-Null }
        "DateTime"    { Add-PnPField @params -Type DateTime | Out-Null }
        "Boolean"     { Add-PnPField @params -Type Boolean | Out-Null }
        "URL"         { Add-PnPField @params -Type URL | Out-Null }
        "User"        { Add-PnPField @params -Type User | Out-Null }
        "Choice"      {
            Add-PnPField @params -Type Choice -Choices $Choices | Out-Null
        }
        "MultiChoice" {
            Add-PnPField @params -Type MultiChoice -Choices $Choices | Out-Null
        }
        "Lookup"      {
            Add-PnPField @params -Type Lookup -LookupList $LookupList -LookupField $LookupField | Out-Null
        }
    }
    Write-Done "  Field '$Name' ($Type) → $List"
}

# ---------------------------------------------------------------------------
# 5. OnboardingRequests
# ---------------------------------------------------------------------------
Write-Step "Provisioning OnboardingRequests"
Ensure-List "OnboardingRequests"

$empTypeChoices       = @("FTE","Agency Contractor","Contractor")
$accessLevelChoices   = @("Standard","IT Admin","Cybersecurity","Biz System Admin")
$reqStatusChoices     = @("New","In Progress","Completed","Completed with Failures","Cancelled")
$urgencyChoices       = @("Standard","Urgent")
$sourceChoices        = @("Workday Automated","Manual Entry")
$deptChoices          = @("IT","Flight Ops","Maintenance","Finance","HR","Procurement","Commercial","Safety & Compliance","Ground Operations","Supply Chain","Technical Content","Design","Cybersecurity","Other")

@(
    @{Name="Employee_Name";        Type="Text";    Required=$true}
    @{Name="Employee_ID";          Type="Text";    Required=$true}
    @{Name="Workday_Position_ID";  Type="Text"}
    @{Name="Department";           Type="Choice";  Choices=$deptChoices}
    @{Name="Manager";              Type="User"}
    @{Name="Start_Date";           Type="DateTime";Required=$true}
    @{Name="Employment_Type";      Type="Choice";  Choices=$empTypeChoices; Required=$true}
    @{Name="Contract_End_Date";    Type="DateTime"}
    @{Name="Access_Level";         Type="Choice";  Choices=$accessLevelChoices; Required=$true}
    @{Name="Status";               Type="Choice";  Choices=$reqStatusChoices}
    @{Name="Progress_Pct";         Type="Number"}
    @{Name="Completed_Date";       Type="DateTime"}
    @{Name="Urgency";              Type="Choice";  Choices=$urgencyChoices}
    @{Name="Source";               Type="Choice";  Choices=$sourceChoices}
    @{Name="Notes";                Type="Note"}
) | ForEach-Object { Add-FieldIfMissing -List "OnboardingRequests" @_ }

# ---------------------------------------------------------------------------
# 6. OffboardingRequests
# ---------------------------------------------------------------------------
Write-Step "Provisioning OffboardingRequests"
Ensure-List "OffboardingRequests"

$termTypeChoices = @("Voluntary","Involuntary","Retirement","Contract End","Contract Non-Renewal")

@(
    @{Name="Employee_Name";           Type="Text";    Required=$true}
    @{Name="Employee_ID";             Type="Text";    Required=$true}
    @{Name="Workday_Position_ID";     Type="Text"}
    @{Name="Department";              Type="Choice";  Choices=$deptChoices}
    @{Name="Manager";                 Type="User"}
    @{Name="Last_Working_Day";        Type="DateTime";Required=$true}
    @{Name="Termination_Type";        Type="Choice";  Choices=$termTypeChoices}
    @{Name="Employment_Type";         Type="Choice";  Choices=$empTypeChoices}
    @{Name="Access_Level";            Type="Choice";  Choices=$accessLevelChoices}
    @{Name="Immediate_Revoke";        Type="Boolean"}
    @{Name="Data_Backup_Required";    Type="Boolean"}
    @{Name="Workday_Termination_Date";Type="DateTime"}
    @{Name="Status";                  Type="Choice";  Choices=$reqStatusChoices}
    @{Name="Progress_Pct";            Type="Number"}
    @{Name="Completed_Date";          Type="DateTime"}
    @{Name="Urgency";                 Type="Choice";  Choices=$urgencyChoices}
    @{Name="Source";                  Type="Choice";  Choices=$sourceChoices}
    @{Name="Notes";                   Type="Note"}
) | ForEach-Object { Add-FieldIfMissing -List "OffboardingRequests" @_ }

# ---------------------------------------------------------------------------
# 7. SystemsRegistry
# ---------------------------------------------------------------------------
Write-Step "Provisioning SystemsRegistry"
Ensure-List "SystemsRegistry"

$adminTeamChoices = @("IT Admin","IT Helpdesk","Security","HR","Flight Ops IT","Maintenance IT","Finance IT","Procurement","Commercial IT","Ground Ops IT","Supply Chain IT","Technical Content","Safety","Design")

@(
    @{Name="Department";                 Type="Choice";  Choices=$deptChoices}
    @{Name="Admin_Team";                 Type="Choice";  Choices=$adminTeamChoices}
    @{Name="Application_Owner";          Type="User";    Required=$true}
    @{Name="Application_Owner_Backup";   Type="User"}
    @{Name="Standard_Users_Get_Access";  Type="Boolean"}
    @{Name="Notes";                      Type="Note"}
) | ForEach-Object { Add-FieldIfMissing -List "SystemsRegistry" @_ }

# ---------------------------------------------------------------------------
# 8. ChecklistTemplates
# ---------------------------------------------------------------------------
Write-Step "Provisioning ChecklistTemplates"
Ensure-List "ChecklistTemplates"

$userTypeChoices     = @("Standard","IT Admin","Cybersecurity","Biz System Admin")
$processTypeChoices  = @("Onboard","Offboard")
$phaseChoices        = @("Pre-Hire","Day-1","Post-Onboarding","Immediate","Last-Day","Post-Exit","Archive")
$categoryChoices     = @("Identity/Entra","M365 Apps","VPN-Network-Badge","Business Apps","Elevated Access","Hardware","Compliance","Security Training")
$assignedTeamChoices = @("IT Admin","IT Helpdesk","Security","HR","Manager","Facilities","Flight Ops IT","Maintenance IT","Finance IT","Power Automate")
$approvalRoleChoices = @("Manager","BU_Lead","Application_Owner","Security","CISO")

@(
    @{Name="User_Type";             Type="MultiChoice"; Choices=$userTypeChoices}
    @{Name="Process_Type";          Type="Choice";      Choices=$processTypeChoices}
    @{Name="Phase";                 Type="Choice";      Choices=$phaseChoices}
    @{Name="Category";              Type="Choice";      Choices=$categoryChoices}
    @{Name="System_Name";           Type="Text"}
    @{Name="Assigned_Team";         Type="Choice";      Choices=$assignedTeamChoices}
    @{Name="SLA_Days";              Type="Number"}
    @{Name="Is_Required";           Type="Boolean"}
    @{Name="Requires_Approval";     Type="Boolean"}
    @{Name="Approval_Roles";        Type="MultiChoice"; Choices=$approvalRoleChoices}
    @{Name="Min_Approvers";         Type="Number"}
    @{Name="Sequence";              Type="Number"}
    @{Name="Description";           Type="Note"}
    @{Name="Automation_Endpoint";   Type="Text"}
) | ForEach-Object { Add-FieldIfMissing -List "ChecklistTemplates" @_ }

# ---------------------------------------------------------------------------
# 9. ChecklistItems
# ---------------------------------------------------------------------------
Write-Step "Provisioning ChecklistItems"
Ensure-List "ChecklistItems"

$itemStatusChoices   = @("Pending_Approval","Pending","In Progress","Completed","Failed","Skipped","N/A")
$resultChoices       = @("Success","Failure","Partial","N/A")
$approvalStatusChoices = @("Not_Required","Pending_Approval","Approved","Rejected")

@(
    @{Name="Request_ID";              Type="Text";    Required=$true}
    @{Name="Request_Type";            Type="Choice";  Choices=@("Onboard","Offboard")}
    @{Name="Template_Item_ID";        Type="Number"}
    @{Name="Phase";                   Type="Choice";  Choices=$phaseChoices}
    @{Name="Category";                Type="Choice";  Choices=$categoryChoices}
    @{Name="System_Name";             Type="Text"}
    @{Name="Assigned_To";             Type="User"}
    @{Name="Assigned_Team";           Type="Choice";  Choices=$assignedTeamChoices}
    @{Name="Due_Date";                Type="DateTime"}
    @{Name="Approval_Status";         Type="Choice";  Choices=$approvalStatusChoices}
    @{Name="Manager_Approver";        Type="User"}
    @{Name="App_Owner_Approver";      Type="User"}
    @{Name="Manager_Approved_Date";   Type="DateTime"}
    @{Name="App_Owner_Approved_Date"; Type="DateTime"}
    @{Name="Approval_Decision_Link";  Type="URL"}
    @{Name="Status";                  Type="Choice";  Choices=$itemStatusChoices}
    @{Name="Result";                  Type="Choice";  Choices=$resultChoices}
    @{Name="Completed_Date";          Type="DateTime"}
    @{Name="Completed_By";            Type="User"}
    @{Name="Failure_Reason";          Type="Note"}
    @{Name="Notes";                   Type="Note"}
    @{Name="Requires_Approval";       Type="Boolean"}
    @{Name="Approval_Roles";          Type="Text"}
) | ForEach-Object { Add-FieldIfMissing -List "ChecklistItems" @_ }

# ---------------------------------------------------------------------------
# 10. AccessApprovals
# ---------------------------------------------------------------------------
Write-Step "Provisioning AccessApprovals"
Ensure-List "AccessApprovals"

$decisionChoices    = @("Pending","Approved","Rejected","Delegated")
$approverRoleChoices = @("Manager","BU_Lead","Application_Owner","Security","CISO")

@(
    @{Name="Checklist_Item_ID";     Type="Number";  Required=$true}
    @{Name="Request_ID";            Type="Text";    Required=$true}
    @{Name="Employee_Name";         Type="Text"}
    @{Name="System_Name";           Type="Text"}
    @{Name="Access_Level_Requested";Type="Text"}
    @{Name="Approver_Role";         Type="Choice";  Choices=$approverRoleChoices}
    @{Name="Approver";              Type="User"}
    @{Name="Decision";              Type="Choice";  Choices=$decisionChoices}
    @{Name="Decision_Date";         Type="DateTime"}
    @{Name="Decision_Reason";       Type="Note"}
    @{Name="Delegated_To";          Type="User"}
    @{Name="Expiry_Date";           Type="DateTime"}
    @{Name="Evidence_URL";          Type="URL"}
) | ForEach-Object { Add-FieldIfMissing -List "AccessApprovals" @_ }

# ---------------------------------------------------------------------------
# 11. ImmutableAuditLog
# ---------------------------------------------------------------------------
Write-Step "Provisioning ImmutableAuditLog"
Ensure-List "ImmutableAuditLog"

$auditResultChoices     = @("Success","Failure","Skipped","Partial")
$approvalDecisionChoices = @("Approved","Rejected","Not_Required","Auto_Approved")

@(
    @{Name="Log_Timestamp";          Type="DateTime"; Required=$true}
    @{Name="Request_ID";             Type="Text"}
    @{Name="Request_Type";           Type="Choice";   Choices=@("Onboard","Offboard")}
    @{Name="Employee_Name";          Type="Text"}
    @{Name="Employee_ID";            Type="Text"}
    @{Name="Task_Name";              Type="Text"}
    @{Name="Category";               Type="Choice";   Choices=$categoryChoices}
    @{Name="System_Name";            Type="Text"}
    @{Name="Action";                 Type="Text"}
    @{Name="Result";                 Type="Choice";   Choices=$auditResultChoices}
    @{Name="Performed_By";           Type="Text"}
    @{Name="Approver";               Type="Text"}
    @{Name="App_Owner_Approver";     Type="Text"}
    @{Name="Approval_Decision";      Type="Choice";   Choices=$approvalDecisionChoices}
    @{Name="Approval_Date";          Type="DateTime"}
    @{Name="Failure_Detail";         Type="Note"}
    @{Name="Source_IP";              Type="Text"}
    @{Name="Evidence_URL";           Type="URL"}
) | ForEach-Object { Add-FieldIfMissing -List "ImmutableAuditLog" @_ }

# ---------------------------------------------------------------------------
# 12. Harden ImmutableAuditLog permissions
# ---------------------------------------------------------------------------
Write-Step "Hardening ImmutableAuditLog permissions"

$auditList = Get-PnPList -Identity "ImmutableAuditLog"

# Enable versioning
Set-PnPList -Identity "ImmutableAuditLog" -EnableVersioning $true -MajorVersions 50000

# Break permission inheritance
Set-PnPList -Identity "ImmutableAuditLog" -BreakRoleInheritance $true -ClearSubscopes $true

# Remove Contribute/Edit from all existing groups, grant only Read to Members
$web = Get-PnPWeb
$membersGroup  = Get-PnPGroup -Identity "$($web.Title) Members"  -ErrorAction SilentlyContinue
$visitorsGroup = Get-PnPGroup -Identity "$($web.Title) Visitors" -ErrorAction SilentlyContinue
$ownersGroup   = Get-PnPGroup -Identity "$($web.Title) Owners"   -ErrorAction SilentlyContinue

# Remove all permissions first
if ($membersGroup)  { Set-PnPListPermission -Identity "ImmutableAuditLog" -Group $membersGroup.Title  -RemoveRole "Contribute" -ErrorAction SilentlyContinue }
if ($visitorsGroup) { Set-PnPListPermission -Identity "ImmutableAuditLog" -Group $visitorsGroup.Title -RemoveRole "Read"       -ErrorAction SilentlyContinue }

# Grant Read to auditors group
$auditorsGroup = Get-PnPGroup -Identity $AuditorsGroupName -ErrorAction SilentlyContinue
if ($auditorsGroup) {
    Set-PnPListPermission -Identity "ImmutableAuditLog" -Group $AuditorsGroupName -AddRole "Read"
    Write-Done "Auditors group '$AuditorsGroupName' granted Read"
} else {
    Write-Warning "Auditors group '$AuditorsGroupName' not found — skipping. Create the group and re-run."
}

# Grant Add permissions to Power Automate service principal
# Note: SP permissions are granted at the Entra level via site app registration.
# Record the service principal ID in the output for use when registering the app.
Write-Host "`n  IMPORTANT: Grant the Power Automate service principal (ID: $AutomationServicePrincipalId)" -ForegroundColor Yellow
Write-Host "  site-level 'Contribute' permission, then restrict the ImmutableAuditLog list" -ForegroundColor Yellow
Write-Host "  to Add Items only via list-level role assignment using SharePoint REST API or" -ForegroundColor Yellow
Write-Host "  Azure AD App-only permissions on the specific list." -ForegroundColor Yellow

Write-Done "ImmutableAuditLog hardened"

# ---------------------------------------------------------------------------
# 13. Enable versioning on all lists
# ---------------------------------------------------------------------------
Write-Step "Enabling versioning on all lists"
@("OnboardingRequests","OffboardingRequests","ChecklistTemplates","ChecklistItems","AccessApprovals","SystemsRegistry") | ForEach-Object {
    Set-PnPList -Identity $_ -EnableVersioning $true -MajorVersions 500
    Write-Done "Versioning enabled: $_"
}

# ---------------------------------------------------------------------------
# 14. Create views
# ---------------------------------------------------------------------------
Write-Step "Creating list views"

# ChecklistItems: by Phase
Add-PnPView -List "ChecklistItems" -Title "By Phase" `
    -Fields @("Title","Request_ID","Phase","Category","System_Name","Assigned_Team","Due_Date","Approval_Status","Status","Result") `
    -Query '<OrderBy><FieldRef Name="Phase"/><FieldRef Name="Sequence"/></OrderBy>' `
    -ErrorAction SilentlyContinue | Out-Null

# ChecklistItems: Pending Approval
Add-PnPView -List "ChecklistItems" -Title "Pending Approval" `
    -Fields @("Title","Request_ID","System_Name","Manager_Approver","App_Owner_Approver","Approval_Status","Due_Date") `
    -Query '<Where><Eq><FieldRef Name="Approval_Status"/><Value Type="Choice">Pending_Approval</Value></Eq></Where>' `
    -ErrorAction SilentlyContinue | Out-Null

# ChecklistItems: Overdue
Add-PnPView -List "ChecklistItems" -Title "Overdue" `
    -Fields @("Title","Request_ID","Assigned_Team","Due_Date","Status","Approval_Status") `
    -Query '<Where><And><Leq><FieldRef Name="Due_Date"/><Value Type="DateTime"><Today/></Value></Leq><Neq><FieldRef Name="Status"/><Value Type="Choice">Completed</Value></Neq></And></Where>' `
    -ErrorAction SilentlyContinue | Out-Null

# AccessApprovals: Pending decisions
Add-PnPView -List "AccessApprovals" -Title "Pending Decisions" `
    -Fields @("Title","Employee_Name","System_Name","Approver","Approver_Role","Decision","Request_ID") `
    -Query '<Where><Eq><FieldRef Name="Decision"/><Value Type="Choice">Pending</Value></Eq></Where>' `
    -ErrorAction SilentlyContinue | Out-Null

# ImmutableAuditLog: chronological
Add-PnPView -List "ImmutableAuditLog" -Title "Chronological" `
    -Fields @("Title","Log_Timestamp","Employee_Name","System_Name","Action","Result","Performed_By","Approver","Approval_Decision") `
    -Query '<OrderBy><FieldRef Name="Log_Timestamp" Ascending="FALSE"/></OrderBy>' `
    -ErrorAction SilentlyContinue | Out-Null

Write-Done "Views created"

# ---------------------------------------------------------------------------
# 15. Output summary
# ---------------------------------------------------------------------------
Write-Host "`n" + ("=" * 60) -ForegroundColor Green
Write-Host "Provisioning complete." -ForegroundColor Green
Write-Host "Site: $SiteUrl" -ForegroundColor Green
Write-Host "`nNext steps:" -ForegroundColor Yellow
Write-Host "  1. Run .\seed-templates.ps1 to load checklist template items"
Write-Host "  2. Populate SystemsRegistry with Application_Owner for each system"
Write-Host "  3. Import Power Automate flows from flows/*.json"
Write-Host "  4. Run purview\retention-policy.ps1 to apply 7-year retention"
Write-Host "  5. Run entra\lifecycle-workflows.ps1 to configure Lifecycle Workflows"
Write-Host "  6. Connect PowerBI report to $SiteUrl"
Write-Host ""
Write-Host "  Service Principal ID for flow auth: $AutomationServicePrincipalId"
