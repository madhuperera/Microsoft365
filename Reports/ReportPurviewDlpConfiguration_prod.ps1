#Requires -Modules ExchangeOnlineManagement

<#
.SYNOPSIS
    Exports Microsoft Purview DLP configuration for review and As-Built documentation.

.DESCRIPTION
    Connects to Security & Compliance PowerShell (Connect-IPPSSession) and exports every
    DLP policy and rule, plus the tenant-wide Endpoint DLP settings and, optionally, the
    retention policies and rules.

    Results are written as:
    - an interactive HTML report (policies, rules, search, sort and filter)
    - a CSV with one line per rule, holding the settings that matter for review
    - JSON files holding every property of every policy and rule, for detailed review
      and as the evidence source for As-Built documentation

    The export holds configuration only: policy and rule settings, group names and admin
    account names. It does not hold matched content or user data.

.PARAMETER PolicyNameFilter
    Wildcard filter on DLP policy name. Defaults to * (all policies, including the
    Microsoft default policies).

.PARAMETER IncludeRetention
    Also exports retention policies and rules, including the Teams, Copilot and call log
    policies (Get-AppRetentionCompliancePolicy).

.PARAMETER ReportPath
    Folder or file path for the output. If a folder is given, timestamped file names are
    generated inside it. If a file path is given, it is used for the CSV and the other
    files are named after it. Defaults to the current directory (where the script is
    called from), never the folder the script is stored in.

.EXAMPLE
    .\ReportPurviewDlpConfiguration_prod.ps1

.EXAMPLE
    .\ReportPurviewDlpConfiguration_prod.ps1 -PolicyNameFilter 'DLP-*' -IncludeRetention

.EXAMPLE
    .\ReportPurviewDlpConfiguration_prod.ps1 -ReportPath 'C:\Reports'

.NOTES
    Cmdlet reference: Microsoft Learn "Get-DlpCompliancePolicy" and "Get-DlpComplianceRule"
    (https://learn.microsoft.com/powershell/module/exchangepowershell/get-dlpcompliancerule).
    Read-only: the script only runs Get-* / Connect-* cmdlets.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$PolicyNameFilter = '*',

    [Parameter(Mandatory = $false)]
    [switch]$IncludeRetention,

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$ReportPath
)

$ErrorActionPreference = 'Stop'

if (-not (Get-Module -Name ExchangeOnlineManagement -ListAvailable))
{
    throw 'ExchangeOnlineManagement module is not installed. Install it using: Install-Module ExchangeOnlineManagement -Scope CurrentUser'
}

$S_JsonDepth = 12
$S_Errors = [System.Collections.Generic.List[string]]::new()

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

# Return a property as review-friendly text. Missing or empty properties return ''.
function Get-PropertyText
{
    param(
        $InputObject,
        [string]$Name
    )

    if ($null -eq $InputObject) { return '' }
    $F_Property = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $F_Property -or $null -eq $F_Property.Value) { return '' }

    $F_Value = $F_Property.Value
    if ($F_Value -is [datetime]) { return $F_Value.ToString('yyyy-MM-dd HH:mm:ss') }
    if ($F_Value -is [string] -or $F_Value -is [bool] -or $F_Value -is [int] -or $F_Value -is [datetime] -or $F_Value -is [enum])
    {
        return [string]$F_Value
    }

    # Lists of plain values (NotifyUser, GenerateAlert) read better joined than as JSON.
    if ($F_Value -is [System.Collections.IEnumerable] -and $F_Value -isnot [System.Collections.IDictionary])
    {
        $F_Items = @($F_Value)
        if ($F_Items.Count -eq 0) { return '' }
        if (@($F_Items | Where-Object { $_ -isnot [string] -and $_ -isnot [valuetype] }).Count -eq 0)
        {
            return ($F_Items -join ', ')
        }
    }

    try
    {
        return ($F_Value | ConvertTo-Json -Depth $S_JsonDepth -Compress)
    }
    catch
    {
        return [string]$F_Value
    }
}

# Walk any nested condition structure and collect the sensitive information types in it.
function Get-SitEntries
{
    param(
        $Node,
        [string]$Prefix = ''
    )

    if ($null -eq $Node -or $Node -is [string] -or $Node -is [valuetype]) { return }

    if ($Node -is [System.Collections.IDictionary])
    {
        $Node = [PSCustomObject]$Node
    }

    if ($Node -is [System.Collections.IEnumerable])
    {
        foreach ($F_Item in $Node) { Get-SitEntries -Node $F_Item -Prefix $Prefix }
        return
    }

    $F_Names = @($Node.PSObject.Properties | ForEach-Object { $_.Name })
    $F_HasChildren = @($F_Names | Where-Object { $_ -in @('groups', 'sensitivetypes', 'SubConditions', 'Value') }).Count -gt 0

    if (-not $F_HasChildren -and $F_Names -contains 'name')
    {
        $F_Min = if ($F_Names -contains 'mincount') { "$($Node.mincount)" } else { '1' }
        $F_Max = if ($F_Names -contains 'maxcount') { "$($Node.maxcount)" } else { '-1' }
        if ($F_Max -eq '-1' -or [string]::IsNullOrWhiteSpace($F_Max)) { $F_Max = 'Any' }
        $F_Conf = if ($F_Names -contains 'minconfidence') { " conf $($Node.minconfidence)+" } elseif ($F_Names -contains 'confidencelevel') { " conf $($Node.confidencelevel)" } else { '' }
        "$Prefix$($Node.name) [$F_Min to $F_Max$F_Conf]"
        return
    }

    # Label what the flat list would otherwise hide: exceptions (NOT) and named groups.
    $F_ChildPrefix = $Prefix
    if ($F_Names -contains 'SubConditions' -and $F_Names -contains 'Operator' -and "$($Node.Operator)" -eq 'Not')
    {
        $F_ChildPrefix = "${Prefix}EXCEPT "
    }
    elseif ($F_Names -contains 'sensitivetypes' -and $F_Names -contains 'name')
    {
        $F_GroupOperator = if ("$($Node.operator)" -eq 'And') { 'all of' } else { 'any of' }
        $F_ChildPrefix = "$Prefix($($Node.name), $F_GroupOperator) "
    }

    foreach ($F_Property in $Node.PSObject.Properties)
    {
        Get-SitEntries -Node $F_Property.Value -Prefix $F_ChildPrefix
    }
}

# Summarise the conditions of one rule: SITs with counts, and the sharing scope.
function Get-RuleConditionSummary
{
    param($Rule)

    $F_Sits = @()
    $F_Scope = Get-PropertyText -InputObject $Rule -Name 'AccessScope'
    $F_Advanced = Get-PropertyText -InputObject $Rule -Name 'AdvancedRule'

    try
    {
        if ($F_Advanced)
        {
            $F_Sits = @(Get-SitEntries -Node ($F_Advanced | ConvertFrom-Json))
            if ($F_Advanced -match '"ConditionName"\s*:\s*"AccessScope"\s*,\s*"Value"\s*:\s*"(\w+)"') { $F_Scope = $Matches[1] }
        }
        else
        {
            $F_Property = $Rule.PSObject.Properties['ContentContainsSensitiveInformation']
            if ($F_Property -and $F_Property.Value) { $F_Sits = @(Get-SitEntries -Node $F_Property.Value) }
        }
    }
    catch
    {
        $F_Sits = @('(could not parse; see JSON export)')
    }

    [PSCustomObject]@{
        Sits  = (@($F_Sits | Select-Object -Unique) -join '; ')
        Scope = $F_Scope
    }
}

# Write objects to a JSON file with every property.
function Export-JsonFile
{
    param(
        $Data,
        [string]$Path
    )

    @($Data) | Select-Object -Property * | ConvertTo-Json -Depth $S_JsonDepth | Out-File -FilePath $Path -Encoding UTF8
}

# Run one export section. A failure is recorded and the remaining sections still run.
function Invoke-ExportSection
{
    param(
        [string]$SectionName,
        [scriptblock]$Action
    )

    try
    {
        & $Action
    }
    catch
    {
        $S_Errors.Add("${SectionName}: $($_.Exception.Message)")
        Write-Warning "  $SectionName failed: $($_.Exception.Message)"
    }
}

function Format-Text
{
    param([string]$Value)

    if ([string]::IsNullOrWhiteSpace($Value)) { return '<span class="muted">-</span>' }
    [System.Net.WebUtility]::HtmlEncode($Value)
}

function Format-ModeBadge
{
    param([string]$Mode)

    $F_Cls = switch -Regex ($Mode)
    {
        '^Enable$' { 'on' }
        '^Test'    { 'test' }
        default    { 'off' }
    }
    $F_Text = switch -Regex ($Mode)
    {
        '^Enable$'                   { 'On' }
        '^TestWithNotifications$'    { 'Test (with tips)' }
        '^TestWithoutNotifications$' { 'Test' }
        default                      { $Mode }
    }
    "<span class=`"badge badge-$F_Cls`">$([System.Net.WebUtility]::HtmlEncode($F_Text))</span>"
}

# ---------------------------------------------------------------------------
# Connect to Security & Compliance PowerShell
# ---------------------------------------------------------------------------
$S_IppsSession = Get-ConnectionInformation -ErrorAction SilentlyContinue |
    Where-Object { $_.State -eq 'Connected' -and $_.ConnectionUri -match 'compliance|protection' } |
    Select-Object -First 1
if ($S_IppsSession)
{
    Write-Host 'Existing Security & Compliance session detected:' -ForegroundColor Yellow
    Write-Host "  Account   : $($S_IppsSession.UserPrincipalName)" -ForegroundColor Yellow
    Write-Host "  TenantId  : $($S_IppsSession.TenantID)" -ForegroundColor Yellow
    Write-Host ''
    $S_Choice = Read-Host 'Use existing Security & Compliance session? [Y] Yes  [N] Disconnect and reconnect  (Default: Y)'
    if ($S_Choice -eq 'N')
    {
        Disconnect-ExchangeOnline -Confirm:$false
        Connect-IPPSSession -ShowBanner:$false
    }
}
else
{
    Write-Host 'Connecting to Security & Compliance PowerShell (Connect-IPPSSession)...' -ForegroundColor Cyan
    Connect-IPPSSession -ShowBanner:$false
}

# --- Tenant info ---
$S_TenantDisplayName = $null
$S_TenantId = $null
$S_Account = $null
try
{
    $S_ConnInfo = Get-ConnectionInformation -ErrorAction SilentlyContinue |
        Where-Object { $_.State -eq 'Connected' -and $_.ConnectionUri -match 'compliance|protection' } |
        Select-Object -First 1
    if ($S_ConnInfo)
    {
        $S_TenantDisplayName = $S_ConnInfo.Organization
        $S_TenantId = $S_ConnInfo.TenantID
        $S_Account = $S_ConnInfo.UserPrincipalName
    }
}
catch { }
if (-not $S_TenantDisplayName) { $S_TenantDisplayName = 'Microsoft Purview' }
if (-not $S_TenantId) { $S_TenantId = 'Unknown' }
if (-not $S_Account) { $S_Account = 'Unknown' }

# ---------------------------------------------------------------------------
# File paths
# ---------------------------------------------------------------------------
if (-not $ReportPath) { $ReportPath = (Get-Location).Path }

$S_Timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$S_FileBase  = "ReportPurviewDlpConfiguration_$S_Timestamp"

if (Test-Path -LiteralPath $ReportPath -PathType Container)
{
    $S_ReportFolder = $ReportPath
}
else
{
    # A file path: the CSV takes this name and the other files are named after it.
    $S_ReportFolder = Split-Path -Parent $ReportPath
    if (-not $S_ReportFolder) { $S_ReportFolder = (Get-Location).Path }
    $S_FileBase = [System.IO.Path]::GetFileNameWithoutExtension($ReportPath)
}

if (-not (Test-Path -LiteralPath $S_ReportFolder))
{
    New-Item -ItemType Directory -Path $S_ReportFolder -Force | Out-Null
}

$S_HtmlFile      = Join-Path $S_ReportFolder "$S_FileBase.html"
$S_CsvFile       = Join-Path $S_ReportFolder "$S_FileBase.csv"
$S_PoliciesFile  = Join-Path $S_ReportFolder "${S_FileBase}_Policies.json"
$S_RulesFile     = Join-Path $S_ReportFolder "${S_FileBase}_Rules.json"
$S_EndpointFile  = Join-Path $S_ReportFolder "${S_FileBase}_EndpointSettings.json"
$S_RetentionFile = Join-Path $S_ReportFolder "${S_FileBase}_Retention.json"
$S_ManifestFile  = Join-Path $S_ReportFolder "${S_FileBase}_Manifest.json"

# ---------------------------------------------------------------------------
# Retrieve DLP policies and rules
# ---------------------------------------------------------------------------
$S_Policies = @()
$S_Rules = @()
$S_RetentionPolicies = @()

Write-Host ''
Write-Host "Retrieving DLP policies (filter: $PolicyNameFilter)..." -ForegroundColor Cyan
Invoke-ExportSection -SectionName 'DLP policies' -Action {
    # -DistributionDetail is only reliable when a policy is named, so list first, then read each one.
    $S_PolicyList = @(Get-DlpCompliancePolicy | Where-Object { $_.Name -like $PolicyNameFilter } | Sort-Object Priority)
    $script:S_Policies = @(foreach ($S_ListedPolicy in $S_PolicyList)
    {
        try
        {
            Get-DlpCompliancePolicy -Identity $S_ListedPolicy.Name -DistributionDetail -ErrorAction Stop
        }
        catch
        {
            $S_ListedPolicy
        }
    })
    Export-JsonFile -Data $script:S_Policies -Path $S_PoliciesFile
    Write-Host "  DLP policies       : $($script:S_Policies.Count)" -ForegroundColor Green
}

# --- Tenant name fallback ---
# Get-ConnectionInformation does not return an organisation name for Security & Compliance
# sessions, so take the tenant domain from a policy, then from the signed-in account.
if ($S_TenantDisplayName -eq 'Microsoft Purview')
{
    $S_Dn = "$(@($S_Policies | Select-Object -First 1).DistinguishedName)"
    if ($S_Dn -match 'CN=Configuration,CN=([^,]+),') { $S_TenantDisplayName = $Matches[1] }
    elseif ($S_Account -match '@(.+)$') { $S_TenantDisplayName = $Matches[1] }
}
Write-Host "  Tenant             : $S_TenantDisplayName ($S_TenantId)" -ForegroundColor Green

Write-Host 'Retrieving DLP rules...' -ForegroundColor Cyan
Invoke-ExportSection -SectionName 'DLP rules' -Action {
    $S_RuleList = [System.Collections.Generic.List[object]]::new()
    $S_Counter = 0
    foreach ($S_Policy in $script:S_Policies)
    {
        $S_Counter++
        Write-Host "[$S_Counter/$($script:S_Policies.Count)] $($S_Policy.Name)..." -ForegroundColor Gray
        foreach ($S_Rule in @(Get-DlpComplianceRule -Policy $S_Policy.Name))
        {
            $S_RuleList.Add($S_Rule)
        }
    }
    $script:S_Rules = @($S_RuleList)
    Export-JsonFile -Data $script:S_Rules -Path $S_RulesFile
    Write-Host "  DLP rules          : $($script:S_Rules.Count)" -ForegroundColor Green
}

Write-Host 'Retrieving Endpoint DLP settings...' -ForegroundColor Cyan
Invoke-ExportSection -SectionName 'Endpoint DLP settings' -Action {
    Export-JsonFile -Data (Get-PolicyConfig) -Path $S_EndpointFile
    Write-Host '  Endpoint settings  : exported' -ForegroundColor Green
}

if ($IncludeRetention)
{
    Write-Host 'Retrieving retention policies...' -ForegroundColor Cyan
    Invoke-ExportSection -SectionName 'Retention policies' -Action {
        $S_Ret    = @(Get-RetentionCompliancePolicy -DistributionDetail)
        $S_AppRet = @(Get-AppRetentionCompliancePolicy -DistributionDetail)
        $S_Retention = [ordered]@{
            RetentionPolicies    = @($S_Ret | Select-Object -Property *)
            RetentionRules       = @(Get-RetentionComplianceRule | Select-Object -Property *)
            AppRetentionPolicies = @($S_AppRet | Select-Object -Property *)
            AppRetentionRules    = @(Get-AppRetentionComplianceRule | Select-Object -Property *)
        }
        $S_Retention | ConvertTo-Json -Depth $S_JsonDepth | Out-File -FilePath $S_RetentionFile -Encoding UTF8

        $S_RetLines = [System.Collections.Generic.List[PSCustomObject]]::new()
        foreach ($S_Pol in $S_Ret)
        {
            $S_RetLines.Add([PSCustomObject]@{ Name = "$($S_Pol.Name)"; Type = 'Retention policy'; Workload = "$($S_Pol.Workload)"; Enabled = "$($S_Pol.Enabled)"; Distribution = "$($S_Pol.DistributionStatus)" })
        }
        foreach ($S_Pol in $S_AppRet)
        {
            $S_RetLines.Add([PSCustomObject]@{ Name = "$($S_Pol.Name)"; Type = 'App retention policy'; Workload = (@($S_Pol.Applications) -join ', '); Enabled = "$($S_Pol.Enabled)"; Distribution = "$($S_Pol.DistributionStatus)" })
        }
        $script:S_RetentionPolicies = @($S_RetLines | Sort-Object Name)
        Write-Host "  Retention policies : $($script:S_RetentionPolicies.Count)" -ForegroundColor Green
    }
}

# ---------------------------------------------------------------------------
# Build report data (one line per rule)
# ---------------------------------------------------------------------------
$S_PolicyLookup = @{}
foreach ($S_Policy in $S_Policies) { $S_PolicyLookup["$($S_Policy.Name)"] = $S_Policy }

$S_Report = [System.Collections.Generic.List[PSCustomObject]]::new()
foreach ($S_Rule in $S_Rules)
{
    try
    {
        $S_ParentName = Get-PropertyText -InputObject $S_Rule -Name 'ParentPolicyName'
        $S_Parent = $S_PolicyLookup[$S_ParentName]
        $S_Cond = Get-RuleConditionSummary -Rule $S_Rule

        $S_Report.Add([PSCustomObject]@{
            Policy                       = $S_ParentName
            PolicyMode                   = Get-PropertyText -InputObject $S_Parent -Name 'Mode'
            PolicyPriority               = Get-PropertyText -InputObject $S_Parent -Name 'Priority'
            PolicyWorkload               = Get-PropertyText -InputObject $S_Parent -Name 'Workload'
            Rule                         = Get-PropertyText -InputObject $S_Rule -Name 'Name'
            Comment                      = Get-PropertyText -InputObject $S_Rule -Name 'Comment'
            Disabled                     = Get-PropertyText -InputObject $S_Rule -Name 'Disabled'
            RulePriority                 = Get-PropertyText -InputObject $S_Rule -Name 'Priority'
            SensitiveInfoTypes           = $S_Cond.Sits
            AccessScope                  = $S_Cond.Scope
            ExceptIfSensitiveInfo        = Get-PropertyText -InputObject $S_Rule -Name 'ExceptIfContentContainsSensitiveInformation'
            BlockAccess                  = Get-PropertyText -InputObject $S_Rule -Name 'BlockAccess'
            BlockAccessScope             = Get-PropertyText -InputObject $S_Rule -Name 'BlockAccessScope'
            RestrictAccess               = Get-PropertyText -InputObject $S_Rule -Name 'RestrictAccess'
            EndpointDlpRestrictions      = Get-PropertyText -InputObject $S_Rule -Name 'EndpointDlpRestrictions'
            NotifyUser                   = Get-PropertyText -InputObject $S_Rule -Name 'NotifyUser'
            NotifyUserType               = Get-PropertyText -InputObject $S_Rule -Name 'NotifyUserType'
            NotifyEmailIncludeAttachment = Get-PropertyText -InputObject $S_Rule -Name 'NotifyEmailExchangeIncludeAttachment'
            NotifyAllowOverride          = Get-PropertyText -InputObject $S_Rule -Name 'NotifyAllowOverride'
            NotifyOverrideRequirements   = Get-PropertyText -InputObject $S_Rule -Name 'NotifyOverrideRequirements'
            ReportSeverityLevel          = Get-PropertyText -InputObject $S_Rule -Name 'ReportSeverityLevel'
            GenerateAlert                = Get-PropertyText -InputObject $S_Rule -Name 'GenerateAlert'
            AlertProperties              = Get-PropertyText -InputObject $S_Rule -Name 'AlertProperties'
            GenerateIncidentReport       = Get-PropertyText -InputObject $S_Rule -Name 'GenerateIncidentReport'
            StopPolicyProcessing         = Get-PropertyText -InputObject $S_Rule -Name 'StopPolicyProcessing'
            AdvancedRule                 = Get-PropertyText -InputObject $S_Rule -Name 'AdvancedRule'
            WhenChanged                  = Get-PropertyText -InputObject $S_Rule -Name 'WhenChanged'
            Error                        = $null
        })
    }
    catch
    {
        Write-Warning "  Could not process rule $($S_Rule.Name): $($_.Exception.Message)"
        $S_Report.Add([PSCustomObject]@{
            Policy                       = "$($S_Rule.ParentPolicyName)"
            PolicyMode                   = ''
            PolicyPriority               = ''
            PolicyWorkload               = ''
            Rule                         = "$($S_Rule.Name)"
            Comment                      = ''
            Disabled                     = ''
            RulePriority                 = ''
            SensitiveInfoTypes           = ''
            AccessScope                  = ''
            ExceptIfSensitiveInfo        = ''
            BlockAccess                  = ''
            BlockAccessScope             = ''
            RestrictAccess               = ''
            EndpointDlpRestrictions      = ''
            NotifyUser                   = ''
            NotifyUserType               = ''
            NotifyEmailIncludeAttachment = ''
            NotifyAllowOverride          = ''
            NotifyOverrideRequirements   = ''
            ReportSeverityLevel          = ''
            GenerateAlert                = ''
            AlertProperties              = ''
            GenerateIncidentReport       = ''
            StopPolicyProcessing         = ''
            AdvancedRule                 = ''
            WhenChanged                  = ''
            Error                        = $_.Exception.Message
        })
    }
}

# ---------------------------------------------------------------------------
# Stats
# ---------------------------------------------------------------------------
$S_PolicyCount = $S_Policies.Count
$S_RuleCount   = $S_Rules.Count
$S_OnCount     = @($S_Policies | Where-Object { "$($_.Mode)" -eq 'Enable' }).Count
$S_TestCount   = @($S_Policies | Where-Object { "$($_.Mode)" -like 'Test*' }).Count
$S_OffCount    = $S_PolicyCount - $S_OnCount - $S_TestCount
# DistributionSyncStatus is the value the portal shows as "Policy sync status".
# DistributionStatus stays at Pending even for policies that synced long ago.
$S_DistIncompleteCount = @($S_Policies | Where-Object {
    $S_SyncState = if ("$($_.DistributionSyncStatus)") { "$($_.DistributionSyncStatus)" } else { "$($_.DistributionStatus)" }
    $S_SyncState -and $S_SyncState -ne 'Success'
}).Count
$S_ErrorCount  = $S_Errors.Count + @($S_Report | Where-Object { $_.Error }).Count

# ---------------------------------------------------------------------------
# CSV and manifest export
# ---------------------------------------------------------------------------
$S_Report | Sort-Object PolicyPriority, Policy, RulePriority |
    Export-Csv -Path $S_CsvFile -NoTypeInformation -Encoding UTF8

[ordered]@{
    ExportedAt        = (Get-Date).ToString('o')
    ExportedBy        = $S_Account
    Tenant            = $S_TenantDisplayName
    TenantId          = "$S_TenantId"
    PolicyNameFilter  = $PolicyNameFilter
    DlpPolicyCount    = $S_PolicyCount
    DlpRuleCount      = $S_RuleCount
    RetentionIncluded = [bool]$IncludeRetention
    RetentionPolicies = $S_RetentionPolicies.Count
    Errors            = @($S_Errors)
} | ConvertTo-Json -Depth 5 | Out-File -FilePath $S_ManifestFile -Encoding UTF8

# ---------------------------------------------------------------------------
# HTML report
# ---------------------------------------------------------------------------
$S_ReportDate = Get-Date -Format 'dd MMM yyyy HH:mm'

$S_RuleCountByPolicy = @{}
foreach ($S_Line in $S_Report) { $S_RuleCountByPolicy[$S_Line.Policy] = 1 + [int]$S_RuleCountByPolicy[$S_Line.Policy] }

$S_PolicyRows = ($S_Policies | ForEach-Object {
    $S_Mode = "$($_.Mode)"
    $S_Dist = if ("$($_.DistributionSyncStatus)") { "$($_.DistributionSyncStatus)" } else { "$($_.DistributionStatus)" }
    $S_DistBadge = if (-not $S_Dist) { '<span class="muted">-</span>' }
        elseif ($S_Dist -eq 'Success') { '<span class="badge badge-on">Complete</span>' }
        else { "<span class=`"badge badge-test`">$([System.Net.WebUtility]::HtmlEncode($S_Dist))</span>" }
    $S_NameCell    = Format-Text -Value "$($_.Name)"
    $S_ModeCell    = Format-ModeBadge -Mode $S_Mode
    $S_WorkCell    = Format-Text -Value "$($_.Workload)"
    $S_ChangedCell = Format-Text -Value (Get-PropertyText -InputObject $_ -Name 'WhenChanged')
    $S_CommentCell = Format-Text -Value "$($_.Comment)"
    $S_RuleTotal   = [int]$S_RuleCountByPolicy["$($_.Name)"]
    "<tr data-mode=`"$([System.Net.WebUtility]::HtmlEncode($S_Mode))`"><td>$($_.Priority)</td><td>$S_NameCell</td><td>$S_ModeCell</td><td>$S_WorkCell</td><td>$S_DistBadge</td><td>$S_RuleTotal</td><td>$S_ChangedCell</td><td class=`"wrap`">$S_CommentCell</td></tr>"
}) -join "`n"

$S_RuleRows = ($S_Report | Sort-Object PolicyPriority, Policy, RulePriority | ForEach-Object {
    $S_PolCell  = Format-Text -Value $_.Policy
    $S_RuleCell = Format-Text -Value $_.Rule
    if ($_.Error)
    {
        $S_ErrCell = Format-Text -Value $_.Error
        "<tr><td>$S_PolCell</td><td>$S_RuleCell</td><td colspan=`"8`"><span class=`"badge badge-off`">Error</span> $S_ErrCell</td></tr>"
    }
    else
    {
        $S_Action = if ($_.BlockAccess -eq 'True') { "Block ($($_.BlockAccessScope))" }
            elseif ($_.EndpointDlpRestrictions) { 'Device restrictions' }
            elseif ($_.RestrictAccess -match '"setting":"(\w+)"') { "Restrict access ($($Matches[1]))" }
            elseif ($_.RestrictAccess) { 'Restrict access' }
            else { 'Audit only' }
        $S_Alert    = if ($_.GenerateAlert -or $_.AlertProperties) { 'On' } else { 'Off' }
        if ($_.GenerateIncidentReport) { $S_Alert = "$S_Alert, incident report to $([System.Net.WebUtility]::HtmlEncode($_.GenerateIncidentReport))" }
        $S_Disabled = if ($_.Disabled -eq 'True') { ' <span class="badge badge-off">Disabled</span>' } else { '' }
        $S_SitCell    = Format-Text -Value $_.SensitiveInfoTypes
        $S_ScopeCell  = Format-Text -Value $_.AccessScope
        $S_ActionCell = Format-Text -Value $S_Action
        $S_NotifyCell = Format-Text -Value $_.NotifyUser
        $S_Override   = "$($_.NotifyAllowOverride)"
        if ($S_Override -and $_.NotifyOverrideRequirements -eq 'WithAcknowledgement') { $S_Override = "$S_Override, with acknowledgement (Exchange)" }
        $S_OvrCell    = Format-Text -Value $S_Override
        $S_SevCell    = Format-Text -Value $_.ReportSeverityLevel
        $S_StopCell   = Format-Text -Value $_.StopPolicyProcessing
        "<tr><td>$S_PolCell</td><td>$S_RuleCell$S_Disabled</td><td class=`"wrap`">$S_SitCell</td><td>$S_ScopeCell</td><td>$S_ActionCell</td><td>$S_NotifyCell</td><td>$S_OvrCell</td><td>$S_SevCell</td><td>$S_Alert</td><td>$S_StopCell</td></tr>"
    }
}) -join "`n"

if (-not $S_PolicyRows) { $S_PolicyRows = '<tr><td colspan="8" class="muted">No DLP policies found.</td></tr>' }
if (-not $S_RuleRows)   { $S_RuleRows   = '<tr><td colspan="10" class="muted">No DLP rules found.</td></tr>' }

$S_RetentionSection = ''
if ($IncludeRetention)
{
    $S_RetRows = ($S_RetentionPolicies | ForEach-Object {
        $S_RetName = Format-Text -Value $_.Name
        $S_RetType = Format-Text -Value $_.Type
        $S_RetWork = Format-Text -Value $_.Workload
        $S_RetEnabled = Format-Text -Value $_.Enabled
        $S_RetDist = Format-Text -Value $_.Distribution
        "<tr><td>$S_RetName</td><td>$S_RetType</td><td class=`"wrap`">$S_RetWork</td><td>$S_RetEnabled</td><td>$S_RetDist</td></tr>"
    }) -join "`n"
    if (-not $S_RetRows) { $S_RetRows = '<tr><td colspan="5" class="muted">No retention policies found.</td></tr>' }
    $S_RetentionSection = @"
<div class="table-section">
  <h2>Retention policies</h2>
  <p class="muted" style="margin-bottom:12px;">Retention settings (duration and action) are held on the rules. See the Retention JSON export for the full detail.</p>
  <table id="retTable">
    <thead><tr>
      <th onclick="sortTable('retTable', 0)">Policy &#x25B2;&#x25BC;</th>
      <th onclick="sortTable('retTable', 1)">Type &#x25B2;&#x25BC;</th>
      <th>Workload / applications</th>
      <th>Enabled</th>
      <th onclick="sortTable('retTable', 4)">Distribution &#x25B2;&#x25BC;</th>
    </tr></thead>
    <tbody>
$S_RetRows
    </tbody>
  </table>
</div>
"@
}

$S_ErrorBanner = if ($S_ErrorCount -gt 0)
{
    "<div class=`"notice notice-warn`"><strong>Export incomplete:</strong> $S_ErrorCount section(s) or rule(s) could not be exported. $([System.Net.WebUtility]::HtmlEncode(($S_Errors -join ' | ')))</div>"
}
else { '' }

$S_Html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Purview DLP Configuration Report</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.7/dist/chart.umd.min.js"></script>
<style>
  * { margin: 0; padding: 0; box-sizing: border-box; }
  body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: #f0f2f5; color: #333; padding: 30px; }
  .header { background: linear-gradient(135deg, #1a1a2e, #16213e); color: #fff; padding: 30px 40px; border-radius: 12px; margin-bottom: 30px; }
  .header h1 { font-size: 1.6em; margin-bottom: 6px; }
  .header p { font-size: 0.9em; opacity: 0.8; }
  .section-title { font-size: 1.15em; font-weight: 600; color: #1a1a2e; margin-bottom: 16px; padding-bottom: 8px; border-bottom: 2px solid #e0e0e0; }
  .notice { background:#fff3cd;border:1px solid #ffc107;border-radius:8px;padding:12px 20px;margin-bottom:20px;color:#856404;font-size:0.9em; }
  .notice-warn { background:#f8d7da;border-color:#f5c2c7;color:#721c24; }
  .summary-cards { display: flex; gap: 20px; margin-bottom: 30px; flex-wrap: wrap; }
  .card { background: #fff; border-radius: 10px; padding: 24px 30px; flex: 1; min-width: 140px; box-shadow: 0 2px 8px rgba(0,0,0,0.06); }
  .card .label { font-size: 0.85em; color: #777; text-transform: uppercase; letter-spacing: 0.5px; }
  .card .value { font-size: 2em; font-weight: 700; margin-top: 6px; }
  .charts-row { display: flex; gap: 20px; margin-bottom: 30px; flex-wrap: wrap; }
  .chart-section { background: #fff; border-radius: 10px; padding: 30px; box-shadow: 0 2px 8px rgba(0,0,0,0.06); flex: 1; min-width: 300px; }
  .chart-section h2 { font-size: 1.1em; margin-bottom: 20px; color: #1a1a2e; }
  .chart-container { max-width: 320px; margin: 0 auto; }
  .table-section { background: #fff; border-radius: 10px; padding: 30px; box-shadow: 0 2px 8px rgba(0,0,0,0.06); margin-bottom: 30px; overflow-x: auto; }
  .table-section h2 { font-size: 1.1em; margin-bottom: 16px; color: #1a1a2e; }
  .table-controls { display: flex; gap: 14px; margin-bottom: 16px; flex-wrap: wrap; align-items: center; }
  .table-controls input[type="text"] { padding: 8px 14px; border: 1px solid #ddd; border-radius: 6px; font-size: 0.88em; min-width: 240px; }
  .table-controls select { padding: 8px 12px; border: 1px solid #ddd; border-radius: 6px; font-size: 0.88em; background: #fff; }
  .table-controls .count-label { font-size: 0.85em; color: #777; margin-left: auto; }
  table { width: 100%; border-collapse: collapse; font-size: 0.84em; }
  th { background: #1a1a2e; color: #fff; padding: 12px 14px; text-align: left; cursor: pointer; user-select: none; white-space: nowrap; }
  th:hover { background: #2c3e50; }
  td { padding: 10px 14px; border-bottom: 1px solid #eee; vertical-align: top; }
  tr:hover td { background: #f8f9fa; }
  tr.hidden-row { display: none; }
  .wrap { max-width: 460px; white-space: normal; color: #444; }
  .muted { color: #aaa; }
  .badge { padding: 3px 10px; border-radius: 12px; font-size: 0.8em; font-weight: 600; display: inline-block; margin: 1px 0; }
  .badge-on   { background: #d4edda; color: #155724; }
  .badge-test { background: #fff3cd; color: #856404; }
  .badge-off  { background: #e2e3e5; color: #495057; }
  .footer { text-align: center; font-size: 0.8em; color: #999; margin-top: 20px; }
</style>
</head>
<body>

<div class="header">
  <h1>Purview DLP Configuration Report</h1>
  <p>Tenant: $([System.Net.WebUtility]::HtmlEncode($S_TenantDisplayName)) ($S_TenantId) &nbsp;|&nbsp; Generated: $S_ReportDate &nbsp;|&nbsp; Filter: $([System.Net.WebUtility]::HtmlEncode($PolicyNameFilter))</p>
</div>

$S_ErrorBanner

<div class="section-title">Overview</div>
<div class="summary-cards">
  <div class="card"><div class="label">DLP Policies</div><div class="value" style="color:#1a1a2e;">$S_PolicyCount</div></div>
  <div class="card"><div class="label">DLP Rules</div><div class="value" style="color:#1a1a2e;">$S_RuleCount</div></div>
  <div class="card"><div class="label">On</div><div class="value" style="color:#27ae60;">$S_OnCount</div></div>
  <div class="card"><div class="label">Test Mode</div><div class="value" style="color:#e67e22;">$S_TestCount</div></div>
  <div class="card"><div class="label">Off</div><div class="value" style="color:#6c757d;">$S_OffCount</div></div>
  <div class="card"><div class="label">Sync Incomplete</div><div class="value" style="color:$(if ($S_DistIncompleteCount -gt 0) { '#e67e22' } else { '#27ae60' });">$S_DistIncompleteCount</div></div>
</div>

<div class="charts-row">
  <div class="chart-section">
    <h2>Policies by Mode</h2>
    <div class="chart-container"><canvas id="modeChart"></canvas></div>
  </div>
</div>

<div class="table-section">
  <h2>View 1 &mdash; DLP policies</h2>
  <div class="table-controls">
    <input type="text" id="polSearch" placeholder="Search policy..." onkeyup="filterRows('polSearch', 'polBody', 'polCount', 'policies', 'modeFilter')" />
    <select id="modeFilter" onchange="filterRows('polSearch', 'polBody', 'polCount', 'policies', 'modeFilter')">
      <option value="all">All modes</option>
      <option value="Enable">On</option>
      <option value="TestWithNotifications">Test (with tips)</option>
      <option value="TestWithoutNotifications">Test</option>
      <option value="Disable">Off</option>
    </select>
    <span class="count-label" id="polCount">$S_PolicyCount policies</span>
  </div>
  <table id="polTable">
    <thead><tr>
      <th onclick="sortTable('polTable', 0)">Priority &#x25B2;&#x25BC;</th>
      <th onclick="sortTable('polTable', 1)">Policy &#x25B2;&#x25BC;</th>
      <th onclick="sortTable('polTable', 2)">Mode &#x25B2;&#x25BC;</th>
      <th onclick="sortTable('polTable', 3)">Workload &#x25B2;&#x25BC;</th>
      <th onclick="sortTable('polTable', 4)">Sync status &#x25B2;&#x25BC;</th>
      <th onclick="sortTable('polTable', 5)">Rules &#x25B2;&#x25BC;</th>
      <th onclick="sortTable('polTable', 6)">Last changed &#x25B2;&#x25BC;</th>
      <th>Description</th>
    </tr></thead>
    <tbody id="polBody">
$S_PolicyRows
    </tbody>
  </table>
</div>

<div class="table-section">
  <h2>View 2 &mdash; DLP rules</h2>
  <div class="table-controls">
    <input type="text" id="ruleSearch" placeholder="Search policy / rule / information type..." onkeyup="filterRows('ruleSearch', 'ruleBody', 'ruleCount', 'rules', null)" />
    <span class="count-label" id="ruleCount">$S_RuleCount rules</span>
  </div>
  <table id="ruleTable">
    <thead><tr>
      <th onclick="sortTable('ruleTable', 0)">Policy &#x25B2;&#x25BC;</th>
      <th onclick="sortTable('ruleTable', 1)">Rule &#x25B2;&#x25BC;</th>
      <th>Sensitive information types [count]</th>
      <th onclick="sortTable('ruleTable', 3)">Shared with &#x25B2;&#x25BC;</th>
      <th onclick="sortTable('ruleTable', 4)">Action &#x25B2;&#x25BC;</th>
      <th>Notify user</th>
      <th>Override</th>
      <th onclick="sortTable('ruleTable', 7)">Severity &#x25B2;&#x25BC;</th>
      <th onclick="sortTable('ruleTable', 8)">Admin alert &#x25B2;&#x25BC;</th>
      <th>Stop processing</th>
    </tr></thead>
    <tbody id="ruleBody">
$S_RuleRows
    </tbody>
  </table>
</div>

$S_RetentionSection

<div class="footer">Generated by ReportPurviewDlpConfiguration.ps1 &nbsp;|&nbsp; $S_ReportDate</div>

<script>
(function() {
  var ctx = document.getElementById('modeChart').getContext('2d');
  new Chart(ctx, {
    type: 'doughnut',
    data: {
      labels: ['On', 'Test mode', 'Off'],
      datasets: [{ data: [$S_OnCount, $S_TestCount, $S_OffCount], backgroundColor: ['#27ae60', '#e67e22', '#bbb'], borderWidth: 2, borderColor: '#fff' }]
    },
    options: { plugins: { legend: { position: 'bottom' } }, cutout: '60%' }
  });
})();

function filterRows(searchId, bodyId, countId, noun, modeId) {
  var search = document.getElementById(searchId).value.toLowerCase();
  var mode = modeId ? document.getElementById(modeId).value : 'all';
  var rows = document.querySelectorAll('#' + bodyId + ' tr');
  var visible = 0;
  rows.forEach(function(r) {
    var matchSearch = !search || r.textContent.toLowerCase().indexOf(search) > -1;
    var matchMode = mode === 'all' || (r.getAttribute('data-mode') || '') === mode;
    if (matchSearch && matchMode) { r.classList.remove('hidden-row'); visible++; }
    else { r.classList.add('hidden-row'); }
  });
  document.getElementById(countId).textContent = 'Showing ' + visible + ' of ' + rows.length + ' ' + noun;
}

var sortDir = {};
function sortTable(tableId, col) {
  var tbody = document.getElementById(tableId).querySelector('tbody');
  var rows = Array.from(tbody.querySelectorAll('tr'));
  var key = tableId + '-' + col;
  var dir = sortDir[key] === 'asc' ? 'desc' : 'asc';
  sortDir[key] = dir;
  rows.sort(function(a, b) {
    var ta = a.cells[col] ? a.cells[col].textContent.trim() : '';
    var tb = b.cells[col] ? b.cells[col].textContent.trim() : '';
    var na = parseFloat(ta); var nb = parseFloat(tb);
    if (!isNaN(na) && !isNaN(nb)) { return dir === 'asc' ? na - nb : nb - na; }
    return dir === 'asc' ? ta.localeCompare(tb) : tb.localeCompare(ta);
  });
  rows.forEach(function(r) { tbody.appendChild(r); });
}
</script>
</body>
</html>
"@

$S_Html | Out-File -FilePath $S_HtmlFile -Encoding UTF8

# ---------------------------------------------------------------------------
# Summary
# ---------------------------------------------------------------------------
Write-Host ''
Write-Host 'Export complete.' -ForegroundColor Green
Write-Host "  HTML      : $S_HtmlFile"
Write-Host "  CSV       : $S_CsvFile"
Write-Host "  Policies  : $S_PoliciesFile"
Write-Host "  Rules     : $S_RulesFile"
Write-Host "  Endpoint  : $S_EndpointFile"
if ($IncludeRetention) { Write-Host "  Retention : $S_RetentionFile" }
Write-Host "  Manifest  : $S_ManifestFile"
Write-Host ''
Write-Host 'Summary:' -ForegroundColor Cyan
Write-Host "  DLP policies       : $S_PolicyCount"
Write-Host "  DLP rules          : $S_RuleCount"
Write-Host "  On                 : $S_OnCount"
Write-Host "  Test mode          : $S_TestCount" -ForegroundColor $(if ($S_TestCount -gt 0) { 'Yellow' } else { 'White' })
Write-Host "  Off                : $S_OffCount"
if ($IncludeRetention) { Write-Host "  Retention policies : $($S_RetentionPolicies.Count)" }
if ($S_ErrorCount -gt 0) { Write-Host "  Errors             : $S_ErrorCount" -ForegroundColor Yellow }
