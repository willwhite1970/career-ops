#Requires -Modules Microsoft.Graph.Beta.IdentityGovernance, Microsoft.Graph.Users
<#
.SYNOPSIS
    Configures Entra ID Lifecycle Workflows for joiner and leaver scenarios.
    Creates four workflows aligned to the SharePoint checklist phases.

    Workflows:
    1. Joiner – Pre-hire (Day -5): Generate TAP, send manager notification
    2. Joiner – Day 0: Enable account, assign M365 apps
    3. Leaver – Immediate: Disable account, revoke sessions, remove group memberships
    4. Leaver – Post-exit (Day +30): Remove licenses, schedule account deletion

    Each workflow calls back to Power Automate (via Logic App extension) to
    auto-complete corresponding ChecklistItems in SharePoint.

.PARAMETER TenantId
    Entra ID tenant ID (GUID).

.PARAMETER LogicAppCallbackUrl
    HTTPS URL of the Logic App / Power Automate HTTP trigger that receives
    lifecycle workflow completion events and marks ChecklistItems as Completed.

.EXAMPLE
    .\lifecycle-workflows.ps1 `
        -TenantId "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx" `
        -LogicAppCallbackUrl "https://prod-xx.westeurope.logic.azure.com/workflows/..."
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$TenantId,
    [string]$LogicAppCallbackUrl = "https://REPLACE-WITH-LOGIC-APP-URL",
    [string]$M365GroupIdDepartmentPrefix = "dept-"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Write-Step([string]$msg) { Write-Host "`n==> $msg" -ForegroundColor Cyan }
function Write-Done([string]$msg) { Write-Host "    [OK] $msg" -ForegroundColor Green }

# ---------------------------------------------------------------------------
# 1. Connect to Microsoft Graph
# ---------------------------------------------------------------------------
Write-Step "Connecting to Microsoft Graph (IdentityGovernance scope)"
Connect-MgGraph -TenantId $TenantId -Scopes @(
    "LifecycleWorkflows.ReadWrite.All",
    "User.ReadWrite.All",
    "Group.ReadWrite.All",
    "Directory.ReadWrite.All"
)
Write-Done "Connected"

# ---------------------------------------------------------------------------
# 2. Helper: create or update a workflow
# ---------------------------------------------------------------------------
function Ensure-LifecycleWorkflow {
    param(
        [string]$DisplayName,
        [string]$Description,
        [string]$Category,          # joiner | leaver
        [hashtable]$ExecutionConditions,
        [array]$Tasks
    )

    $existing = Get-MgBetaIdentityGovernanceLifecycleWorkflow -Filter "displayName eq '$DisplayName'" -ErrorAction SilentlyContinue
    $body = @{
        displayName         = $DisplayName
        description         = $Description
        category            = $Category
        isEnabled           = $true
        isSchedulingEnabled = $true
        executionConditions = $ExecutionConditions
        tasks               = $Tasks
    }

    if ($existing) {
        Update-MgBetaIdentityGovernanceLifecycleWorkflow -WorkflowId $existing.Id -BodyParameter $body
        Write-Done "Updated workflow: $DisplayName"
        return $existing.Id
    } else {
        $created = New-MgBetaIdentityGovernanceLifecycleWorkflow -BodyParameter $body
        Write-Done "Created workflow: $DisplayName (ID: $($created.Id))"
        return $created.Id
    }
}

# ---------------------------------------------------------------------------
# 3. Workflow 1: Joiner Pre-hire (Day -5)
# ---------------------------------------------------------------------------
Write-Step "Configuring Workflow 1: Joiner Pre-hire"

$prehireWorkflow = Ensure-LifecycleWorkflow `
    -DisplayName "ITOps – Joiner Pre-hire (Day -5)" `
    -Description "Runs 5 days before employeeHireDate. Generates TAP, notifies manager. Auto-completes Pre-Hire ChecklistItems." `
    -Category "joiner" `
    -ExecutionConditions @{
        "@odata.type"     = "#microsoft.graph.identityGovernance.triggerAndScopeBasedConditions"
        scope = @{
            "@odata.type" = "#microsoft.graph.identityGovernance.ruleBasedSubjectSet"
            rule          = "department ne null"
        }
        trigger = @{
            "@odata.type"          = "#microsoft.graph.identityGovernance.timeBased AttributeTrigger"
            timeBasedAttribute     = "employeeHireDate"
            offsetInDays           = -5
        }
    } `
    -Tasks @(
        @{
            category    = @("joiner")
            continueOnError = $false
            description = "Generate Temporary Access Pass for new hire"
            displayName = "Generate TAP"
            executionSequence = 1
            isEnabled   = $true
            taskDefinitionId = "1b555e50-7f65-41d5-b514-5894a026d10d"
            arguments   = @(
                @{ name = "tapLifetimeMinutes"; value = "480" },
                @{ name = "tapIsUsableOnce"; value = "true" }
            )
        },
        @{
            category    = @("joiner")
            continueOnError = $true
            description = "Send welcome email to manager"
            displayName = "Send onboarding email to manager"
            executionSequence = 2
            isEnabled   = $true
            taskDefinitionId = "aedce263-9925-4745-ad15-a0af7b8ae7c6"
            arguments   = @()
        },
        @{
            category    = @("joiner")
            continueOnError = $true
            description = "Notify Power Automate of pre-hire completion for checklist auto-complete"
            displayName = "Callback – Mark Pre-hire ChecklistItems complete"
            executionSequence = 3
            isEnabled   = $true
            taskDefinitionId = "d79d1fbb-6e36-4890-88f4-897e23533cf6",
            "_taskDefinitionNote": "Custom extension task. Replace with your Logic App/Power Automate HTTP extension ID after registering it in Entra ID Lifecycle Workflow extensions.",
            arguments   = @(
                @{ name = "url"; value = $LogicAppCallbackUrl },
                @{ name = "phase"; value = "Pre-Hire" }
            )
        }
    )

# ---------------------------------------------------------------------------
# 4. Workflow 2: Joiner Day 0
# ---------------------------------------------------------------------------
Write-Step "Configuring Workflow 2: Joiner Day 0"

$day0Workflow = Ensure-LifecycleWorkflow `
    -DisplayName "ITOps – Joiner Day 0 (Account Enable)" `
    -Description "Runs on employeeHireDate. Enables account, assigns M365 groups. Auto-completes Day-1 identity ChecklistItems." `
    -Category "joiner" `
    -ExecutionConditions @{
        "@odata.type" = "#microsoft.graph.identityGovernance.triggerAndScopeBasedConditions"
        scope = @{
            "@odata.type" = "#microsoft.graph.identityGovernance.ruleBasedSubjectSet"
            rule          = "department ne null"
        }
        trigger = @{
            "@odata.type"      = "#microsoft.graph.identityGovernance.timeBasedAttributeTrigger"
            timeBasedAttribute = "employeeHireDate"
            offsetInDays       = 0
        }
    } `
    -Tasks @(
        @{
            category         = @("joiner")
            continueOnError  = $false
            description      = "Enable the new hire's Entra ID account"
            displayName      = "Enable user account"
            executionSequence = 1
            isEnabled        = $true
            taskDefinitionId = "6fc52c9d-398b-4305-9763-15f42c1676fc"
            arguments        = @()
        },
        @{
            category         = @("joiner")
            continueOnError  = $true
            description      = "Add user to All Company Teams group"
            displayName      = "Add to All Company group"
            executionSequence = 2
            isEnabled        = $true
            taskDefinitionId = "22085229-5809-45e8-97fd-270d28d66910"
            arguments        = @(
                @{ name = "groupID"; value = "REPLACE-WITH-ALL-COMPANY-GROUP-ID" }
            )
        },
        @{
            category         = @("joiner")
            continueOnError  = $true
            description      = "Callback – Mark Day-1 identity ChecklistItems complete"
            displayName      = "Callback – Day-1 auto-complete"
            executionSequence = 3
            isEnabled        = $true
            taskDefinitionId = "d79d1fbb-6e36-4890-88f4-897e23533cf6"
            arguments        = @(
                @{ name = "url"; value = $LogicAppCallbackUrl },
                @{ name = "phase"; value = "Day-1" }
            )
        }
    )

# ---------------------------------------------------------------------------
# 5. Workflow 3: Leaver – Immediate disable
# ---------------------------------------------------------------------------
Write-Step "Configuring Workflow 3: Leaver – Immediate"

$leaverWorkflow = Ensure-LifecycleWorkflow `
    -DisplayName "ITOps – Leaver Immediate (Disable + Revoke)" `
    -Description "Runs on employeeLeaveDateTime. Disables account, revokes sessions, removes group memberships, notifies IT. Auto-completes Last-Day ChecklistItems." `
    -Category "leaver" `
    -ExecutionConditions @{
        "@odata.type" = "#microsoft.graph.identityGovernance.triggerAndScopeBasedConditions"
        scope = @{
            "@odata.type" = "#microsoft.graph.identityGovernance.ruleBasedSubjectSet"
            rule          = "department ne null"
        }
        trigger = @{
            "@odata.type"      = "#microsoft.graph.identityGovernance.timeBasedAttributeTrigger"
            timeBasedAttribute = "employeeLeaveDateTime"
            offsetInDays       = 0
        }
    } `
    -Tasks @(
        @{
            category         = @("leaver")
            continueOnError  = $false
            description      = "Disable the leaver's Entra ID account"
            displayName      = "Disable user account"
            executionSequence = 1
            isEnabled        = $true
            taskDefinitionId = "1dfdfcc7-52fa-4c2e-bf3a-e3919cc12950"
            arguments        = @()
        },
        @{
            category         = @("leaver")
            continueOnError  = $true
            description      = "Revoke all active sessions and refresh tokens"
            displayName      = "Revoke all sessions"
            executionSequence = 2
            isEnabled        = $true
            taskDefinitionId = "b553aa31-222e-4bfe-bcd8-f7bfaeba86ec"
            arguments        = @()
        },
        @{
            category         = @("leaver")
            continueOnError  = $true
            description      = "Remove from all M365 group and Teams memberships"
            displayName      = "Remove all group memberships"
            executionSequence = 3
            isEnabled        = $true
            taskDefinitionId = "b3a31406-2a15-4c9a-b25b-a658fa5f07fc"
            arguments        = @()
        },
        @{
            category         = @("leaver")
            continueOnError  = $true
            description      = "Send manager notification of account deactivation"
            displayName      = "Notify manager of offboarding"
            executionSequence = 4
            isEnabled        = $true
            taskDefinitionId = "aedce263-9925-4745-ad15-a0af7b8ae7c6"
            arguments        = @()
        },
        @{
            category         = @("leaver")
            continueOnError  = $true
            description      = "Callback – Mark Last-Day ChecklistItems complete"
            displayName      = "Callback – Last-Day auto-complete"
            executionSequence = 5
            isEnabled        = $true
            taskDefinitionId = "d79d1fbb-6e36-4890-88f4-897e23533cf6"
            arguments        = @(
                @{ name = "url"; value = $LogicAppCallbackUrl },
                @{ name = "phase"; value = "Last-Day" }
            )
        }
    )

# ---------------------------------------------------------------------------
# 6. Workflow 4: Leaver – Post-exit (Day +30)
# ---------------------------------------------------------------------------
Write-Step "Configuring Workflow 4: Leaver Post-exit (Day +30)"

$postExitWorkflow = Ensure-LifecycleWorkflow `
    -DisplayName "ITOps – Leaver Post-exit (Day +30 Cleanup)" `
    -Description "Runs 30 days after employeeLeaveDateTime. Removes licenses. Auto-completes Post-Exit and Archive ChecklistItems." `
    -Category "leaver" `
    -ExecutionConditions @{
        "@odata.type" = "#microsoft.graph.identityGovernance.triggerAndScopeBasedConditions"
        scope = @{
            "@odata.type" = "#microsoft.graph.identityGovernance.ruleBasedSubjectSet"
            rule          = "department ne null"
        }
        trigger = @{
            "@odata.type"      = "#microsoft.graph.identityGovernance.timeBasedAttributeTrigger"
            timeBasedAttribute = "employeeLeaveDateTime"
            offsetInDays       = 30
        }
    } `
    -Tasks @(
        @{
            category         = @("leaver")
            continueOnError  = $true
            description      = "Remove all M365 licenses from former employee account"
            displayName      = "Remove all licenses"
            executionSequence = 1
            isEnabled        = $true
            taskDefinitionId = "8fa97d28-3e52-4985-b3a9-a1126f9b8b4e"
            arguments        = @()
        },
        @{
            category         = @("leaver")
            continueOnError  = $true
            description      = "Delete the user's account (soft delete – recoverable for 30 days)"
            displayName      = "Delete user account"
            executionSequence = 2
            isEnabled        = $true
            taskDefinitionId = "8d18588d-9ad3-4c0f-99d0-ec215f0e3dff"
            "_warningNote"   = "Hard-delete happens after 30 additional days in Entra Deleted Users. Adjust timing here for Contractor accounts (30 days) vs FTE (90 days).",
            arguments        = @()
        },
        @{
            category         = @("leaver")
            continueOnError  = $true
            description      = "Callback – Mark Post-Exit and Archive ChecklistItems complete"
            displayName      = "Callback – Post-exit auto-complete"
            executionSequence = 3
            isEnabled        = $true
            taskDefinitionId = "d79d1fbb-6e36-4890-88f4-897e23533cf6"
            arguments        = @(
                @{ name = "url"; value = $LogicAppCallbackUrl },
                @{ name = "phase"; value = "Post-Exit" }
            )
        }
    )

# ---------------------------------------------------------------------------
# 7. Summary
# ---------------------------------------------------------------------------
Write-Host "`n" + ("=" * 60) -ForegroundColor Green
Write-Host "Lifecycle Workflows configured." -ForegroundColor Green
Write-Host ""
Write-Host "Workflows created/updated:" -ForegroundColor Green
Write-Host "  1. ITOps – Joiner Pre-hire (Day -5)"
Write-Host "  2. ITOps – Joiner Day 0 (Account Enable)"
Write-Host "  3. ITOps – Leaver Immediate (Disable + Revoke)"
Write-Host "  4. ITOps – Leaver Post-exit (Day +30 Cleanup)"
Write-Host ""
Write-Host "Next steps:" -ForegroundColor Yellow
Write-Host "  1. Register a custom extension (Logic App / Power Automate HTTP trigger) in"
Write-Host "     Entra ID > Identity Governance > Lifecycle Workflows > Custom extensions."
Write-Host "  2. Replace the taskDefinitionId 'd79d1fbb...' with your registered extension ID."
Write-Host "  3. Update the REPLACE-WITH-ALL-COMPANY-GROUP-ID placeholder in Workflow 2."
Write-Host "  4. Test with a test user account: set employeeHireDate to today-5 days and"
Write-Host "     verify TAP is generated and manager receives notification."
Write-Host "  5. Verify callbacks reach Power Automate and ChecklistItems are auto-completed."
Write-Host "  6. For Contractor accounts: Entra account expiry (accountExpires) is set by"
Write-Host "     Workday Inbound Provisioning — the Leaver workflow is also triggered."
Disconnect-MgGraph
