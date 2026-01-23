<#
.SYNOPSIS
    Create Outlook rules to organize emails into folders.

.DESCRIPTION
    This script creates Outlook inbox rules based on subject line patterns.
    Rules can be defined inline or loaded from a JSON configuration file.

    Changes from v9:
    - Removed duplicate entries in subject patterns
    - Added JSON configuration file support
    - Added Outlook running validation
    - Better error handling and logging
    - Multiple rule support

.PARAMETER ConfigFile
    Path to JSON configuration file. If not specified, uses inline rules.

.PARAMETER Force
    Recreate rules even if they already exist.

.EXAMPLE
    .\Create-Outlook-Rules_v10.ps1
    Creates rules using inline configuration.

.EXAMPLE
    .\Create-Outlook-Rules_v10.ps1 -ConfigFile "rules.json"
    Creates rules from JSON configuration file.

.EXAMPLE
    .\Create-Outlook-Rules_v10.ps1 -Force
    Recreates all rules, deleting existing ones first.
#>

param(
    [string]$ConfigFile,
    [switch]$Force
)

# Outlook constants
$OL_FOLDER_INBOX = 6
$OL_RULE_RECEIVE = 0

# Default rules configuration (used if no ConfigFile specified)
$DefaultRules = @(
    @{
        Name = "To 1_important - EoD_Freshdesk_Mirus"
        Folder = "1_important"
        SubjectContains = @(
            "EoD Filter - Action Required"
            "[New Ticket]"
            "Ticket Assigned"
            "Summary Net Sales"
        )
        ExecutionOrder = 1
    }
)

function Write-Log {
    param([string]$Message, [string]$Level = "INFO")
    $timestamp = Get-Date -Format "HH:mm:ss"
    switch ($Level) {
        "ERROR" { Write-Host "[$timestamp] [ERROR] $Message" -ForegroundColor Red }
        "WARN"  { Write-Host "[$timestamp] [WARN]  $Message" -ForegroundColor Yellow }
        "SUCCESS" { Write-Host "[$timestamp] [OK]    $Message" -ForegroundColor Green }
        default { Write-Host "[$timestamp] [INFO]  $Message" -ForegroundColor Cyan }
    }
}

function Test-OutlookRunning {
    <#
    .SYNOPSIS
        Check if Outlook is running and accessible.
    #>
    try {
        $outlook = Get-Process "OUTLOOK" -ErrorAction SilentlyContinue
        if (-not $outlook) {
            return $false
        }
        return $true
    }
    catch {
        return $false
    }
}

function Remove-RuleIfExists {
    param($Rules, [string]$RuleName)
    try {
        for ($i = $Rules.Count; $i -ge 1; $i--) {
            $r = $Rules.Item($i)
            if ($r.Name -eq $RuleName) {
                Write-Log "Removing existing rule: $RuleName"
                $r.Delete()
            }
        }
    }
    catch {
        Write-Log "Error removing rule '$RuleName': $($_.Exception.Message)" "WARN"
    }
}

function Get-OrCreateInboxSubfolder {
    param($Session, [int]$InboxId, [string]$Name)
    $inbox = $Session.GetDefaultFolder($InboxId)
    foreach ($f in $inbox.Folders) {
        if ($f.Name -eq $Name) {
            Write-Log "Using existing folder: $Name"
            return $f
        }
    }
    Write-Log "Creating folder: $Name"
    return $inbox.Folders.Add($Name)
}

function Set-SubjectText {
    param($SubjectCondition, [string[]]$Strings)
    # Remove duplicates from the list
    $uniqueStrings = $Strings | Select-Object -Unique
    if ($uniqueStrings.Count -ne $Strings.Count) {
        Write-Log "Removed $($Strings.Count - $uniqueStrings.Count) duplicate subject patterns" "WARN"
    }

    if ($SubjectCondition.PSObject.Properties.Name -contains 'Text') {
        $SubjectCondition.Text = $uniqueStrings
    }
    elseif ($SubjectCondition.PSObject.Properties.Name -contains 'Words') {
        $SubjectCondition.Words = $uniqueStrings
    }
    else {
        throw "Neither Text nor Words exists on Subject condition."
    }
}

function Load-RulesConfig {
    param([string]$Path)

    if (-not (Test-Path $Path)) {
        throw "Configuration file not found: $Path"
    }

    try {
        $config = Get-Content $Path -Raw | ConvertFrom-Json

        # Convert to hashtable array format
        $rules = @()
        foreach ($rule in $config.Rules) {
            $rules += @{
                Name = $rule.Name
                Folder = $rule.Folder
                SubjectContains = @($rule.SubjectContains)
                ExecutionOrder = if ($rule.ExecutionOrder) { $rule.ExecutionOrder } else { $null }
            }
        }
        return $rules
    }
    catch {
        throw "Failed to parse configuration file: $($_.Exception.Message)"
    }
}

function Create-OutlookRule {
    param(
        $Rules,
        $Session,
        [hashtable]$RuleConfig
    )

    $ruleName = $RuleConfig.Name
    $folderName = $RuleConfig.Folder
    $subjectPatterns = $RuleConfig.SubjectContains
    $executionOrder = $RuleConfig.ExecutionOrder

    Write-Log "Creating rule: $ruleName"

    # Get or create target folder
    $folder = Get-OrCreateInboxSubfolder $Session $OL_FOLDER_INBOX $folderName

    # Create the rule
    $rule = $Rules.Create($ruleName, $OL_RULE_RECEIVE)

    # Configure subject condition
    $subject = $rule.Conditions.Subject
    $subject.Enabled = $true
    Set-SubjectText $subject $subjectPatterns

    # Configure move action
    $rule.Actions.MoveToFolder.Enabled = $true
    $rule.Actions.MoveToFolder.Folder = $folder
    $rule.Enabled = $true

    # Save rules
    $Rules.Save()

    # Set execution order if specified
    if ($executionOrder) {
        try {
            # Reload rules to get updated reference
            $store = $Session.DefaultStore
            $updatedRules = $store.GetRules()
            $updatedRules.Item($ruleName).ExecutionOrder = $executionOrder
            $updatedRules.Save()
            Write-Log "Set execution order: $executionOrder"
        }
        catch {
            Write-Log "Could not set execution order: $($_.Exception.Message)" "WARN"
        }
    }

    Write-Log "Rule created successfully: $ruleName" "SUCCESS"
    Write-Log "  Folder: $folderName"
    Write-Log "  Patterns: $($subjectPatterns.Count) subject triggers"
}

# ============================================================================
# MAIN SCRIPT
# ============================================================================

Write-Host ""
Write-Host "Outlook Rules Creator v10" -ForegroundColor White
Write-Host "=========================" -ForegroundColor White
Write-Host ""

# Check if Outlook is running
if (-not (Test-OutlookRunning)) {
    Write-Log "Outlook does not appear to be running." "WARN"
    Write-Log "Please start Outlook and ensure it's connected to your mailbox."
    $response = Read-Host "Continue anyway? (Y/N)"
    if ($response -ne 'Y') {
        Write-Log "Aborted."
        exit 1
    }
}

# Load rules configuration
if ($ConfigFile) {
    Write-Log "Loading configuration from: $ConfigFile"
    try {
        $rulesConfig = Load-RulesConfig $ConfigFile
        Write-Log "Loaded $($rulesConfig.Count) rule(s) from configuration"
    }
    catch {
        Write-Log $_.Exception.Message "ERROR"
        exit 1
    }
}
else {
    Write-Log "Using default inline configuration"
    $rulesConfig = $DefaultRules
}

# Initialize Outlook
Write-Log "Connecting to Outlook..."
try {
    $outlook = New-Object -ComObject Outlook.Application
    $session = $outlook.Session
}
catch {
    Write-Log "Failed to create Outlook COM object: $($_.Exception.Message)" "ERROR"
    exit 1
}

# Check if Outlook is online
try {
    $store = $session.DefaultStore
    $rules = $store.GetRules()
    Write-Log "Connected to: $($store.DisplayName)"
}
catch {
    Write-Log "Outlook appears OFFLINE. Disable Work Offline, close Outlook, then rerun." "ERROR"
    exit 1
}

# Process each rule
foreach ($ruleConfig in $rulesConfig) {
    Write-Host ""

    # Remove existing rule if Force or if we're recreating
    if ($Force) {
        Remove-RuleIfExists $rules $ruleConfig.Name
        # Reload rules after deletion
        $rules = $store.GetRules()
    }
    else {
        # Check if rule already exists
        $exists = $false
        for ($i = 1; $i -le $rules.Count; $i++) {
            if ($rules.Item($i).Name -eq $ruleConfig.Name) {
                $exists = $true
                break
            }
        }
        if ($exists) {
            Write-Log "Rule already exists: $($ruleConfig.Name). Use -Force to recreate." "WARN"
            continue
        }
    }

    try {
        Create-OutlookRule -Rules $rules -Session $session -RuleConfig $ruleConfig
        # Reload rules for next iteration
        $rules = $store.GetRules()
    }
    catch {
        Write-Log "Failed to create rule '$($ruleConfig.Name)': $($_.Exception.Message)" "ERROR"
    }
}

Write-Host ""
Write-Log "Done. Test by sending a mail with one of the trigger phrases in the subject." "SUCCESS"

<#
EXAMPLE JSON CONFIGURATION FILE (rules.json):

{
    "Rules": [
        {
            "Name": "To 1_important - EoD_Freshdesk_Mirus",
            "Folder": "1_important",
            "SubjectContains": [
                "EoD Filter - Action Required",
                "[New Ticket]",
                "Ticket Assigned",
                "Summary Net Sales"
            ],
            "ExecutionOrder": 1
        },
        {
            "Name": "To 2_newsletters",
            "Folder": "2_newsletters",
            "SubjectContains": [
                "Newsletter",
                "Weekly Digest",
                "Monthly Update"
            ],
            "ExecutionOrder": 2
        }
    ]
}

#>
