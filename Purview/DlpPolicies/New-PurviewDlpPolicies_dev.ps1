#Requires -Modules ExchangeOnlineManagement

<#
.SYNOPSIS
    Creates the standard Microsoft Purview DLP policy set, in test (simulation) mode by default,
    and can overwrite existing policies with the design.

.DESCRIPTION
    Builds a recommended baseline of DLP policies and rules, defined in this script:
    one Microsoft 365 policy (Exchange, SharePoint, OneDrive, Teams) and one device policy
    (-DEV-) per data category, plus a Copilot prompt policy.

    -Region is required and selects which data categories are built: GL (credentials and
    payment cards), NZ, AU or US. -License is also required and says what the tenant's
    licence supports. Neither has a default, so the script never guesses what to build:
    E5 builds everything; BusinessPremium leaves Teams out of the Microsoft 365 policies
    and skips the device policies.

    Every rule that blocks sharing or a device activity allows the user to override with a
    business justification. The one exception is the Copilot prompt policy, which has no
    override. The US policies use the strictest pattern in this script: a policy tip when
    shared internally, and a block with override from a single match when shared externally.

    Safe by default:
    - Every policy is created in test mode unless -Mode Enable is given.
    - A policy that already exists is skipped, together with its rules, unless -Overwrite is given.
    - Supports -WhatIf.
    - After connecting, the tenant and account are shown and the run stops unless you
      confirm it is the right tenant. The default answer is No. This is asked whether the
      session is new or was already open. It is not asked under -WhatIf, which changes nothing.
    - All sensitive information type names are checked against the tenant before anything is created.

    Overwrite mode (-Overwrite):
    - Each existing policy and rule is compared with the design first. Only what differs is
      changed (with Set-DlpComplianceRule); the rest is listed as Unchanged. Group names and
      the order of sensitive information types are ignored in the comparison.
    - A rule missing from the policy is created.
    - The cmdlets' own confirmation prompts are suppressed. Use -WhatIf to see what would change.
    - Nothing is removed. A rule that is not in the design is left unchanged and listed as Left.
    - Policy locations are not changed.
    - The mode (on, test) of an existing policy is only changed when -Mode is given explicitly.
    - Before the first change, the existing policies and rules are saved to a _Before.json file.

    Settings that Microsoft does not document are not guessed. They are copied from objects
    that already exist in the tenant:
    - Alert and user notification settings come from a rule built in the portal (-ReferenceRule).
    - The Copilot location and action come from the Microsoft default Copilot DLP policy
      (-CopilotReferencePolicy).

    Device policy activity names (EndpointDlpRestrictions), including PasteToBrowser and the
    Warn value (block with override), are accepted by the service. Check one device rule in the
    portal the first time the Devices set is built in a tenant.

.PARAMETER PolicySet
    M365 (default), Devices, Copilot or All.

.PARAMETER Region
    Required. Data categories to build: GL (credentials, payment cards and the Copilot
    prompt policy), NZ, AU, US. Give one or more, for example -Region GL, US.

.PARAMETER License
    Required. E5 or BusinessPremium. Use E5 for Microsoft 365 E5, or for any tenant with
    the Microsoft Purview Suite add-on. BusinessPremium builds only what Microsoft 365
    Business Premium includes: the Microsoft 365 policies cover Exchange, SharePoint and
    OneDrive without Teams, and the device (Endpoint DLP) policies are skipped. The Copilot
    prompt policy is built for both.

.PARAMETER Mode
    TestWithoutNotifications (default), TestWithNotifications (simulation with policy tips) or
    Enable (on, enforcing). Applies to policies this run creates. With -Overwrite it is also
    applied to existing policies in scope, but only when -Mode is given explicitly. Enable asks
    for confirmation.

.PARAMETER Overwrite
    Reset existing policies in scope to the design instead of skipping them.

.PARAMETER ReferenceRule
    Name of a portal-built rule with "Send an alert to admins" on and user notifications on.
    Its alert and notification settings are copied to the new rules.

.PARAMETER CopilotReferencePolicy
    Name of the Microsoft default Copilot DLP policy.

.PARAMETER ReportPath
    Folder or file path for the change log (HTML, CSV and JSON). If a folder is given,
    timestamped file names are generated inside it. If a file path is given, it is used
    for the CSV and the other files are named after it. Defaults to the current directory
    (where the script is called from), never the folder the script is stored in.

.EXAMPLE
    .\New-PurviewDlpPolicies_dev.ps1 -Region GL, NZ -License E5 -WhatIf

.EXAMPLE
    .\New-PurviewDlpPolicies_dev.ps1 -PolicySet M365 -Region GL, NZ -License E5

.EXAMPLE
    .\New-PurviewDlpPolicies_dev.ps1 -PolicySet Devices -Region GL, AU -License E5 -ReportPath 'C:\Reports'

.EXAMPLE
    .\New-PurviewDlpPolicies_dev.ps1 -PolicySet All -Region GL, NZ -License E5 -Overwrite -WhatIf
    Shows what an overwrite would change. Nothing is changed.

.EXAMPLE
    .\New-PurviewDlpPolicies_dev.ps1 -PolicySet All -Region GL, NZ -License E5 -Overwrite
    Resets descriptions and rules of existing policies to the design. On and test states stay as they are.

.EXAMPLE
    .\New-PurviewDlpPolicies_dev.ps1 -PolicySet M365 -Region GL, NZ -License E5 -Overwrite -Mode Enable
    Resets the GL and NZ Microsoft 365 policies to the design and turns them on.

.EXAMPLE
    .\New-PurviewDlpPolicies_dev.ps1 -PolicySet All -Region GL, US -License BusinessPremium -WhatIf
    Shows what would be built for a United States tenant on Microsoft 365 Business Premium.

.NOTES
    Cmdlet reference: Microsoft Learn "New-DlpCompliancePolicy" and "New-DlpComplianceRule"
    (https://learn.microsoft.com/powershell/module/exchangepowershell/new-dlpcompliancerule).
    Makes changes: creates DLP policies and rules, in test mode unless -Mode Enable is given.
    Modifies existing policies and rules only with -Overwrite. Never removes a policy or rule.
    Requires the Compliance Administrator role.
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $false)]
    [ValidateSet('M365', 'Devices', 'Copilot', 'All')]
    [string]$PolicySet = 'M365',

    [Parameter(Mandatory = $true)]
    [ValidateSet('GL', 'NZ', 'AU', 'US')]
    [string[]]$Region,

    [Parameter(Mandatory = $true)]
    [ValidateSet('E5', 'BusinessPremium')]
    [string]$License,

    [Parameter(Mandatory = $false)]
    [ValidateSet('TestWithoutNotifications', 'TestWithNotifications', 'Enable')]
    [string]$Mode = 'TestWithoutNotifications',

    [Parameter(Mandatory = $false)]
    [switch]$Overwrite,

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$ReferenceRule = 'DLP-GL-Credentials-01-R1-M365-Internal',

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$CopilotReferencePolicy = 'Default DLP policy - Protect sensitive M365 Copilot interactions',

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$ReportPath
)

$ErrorActionPreference = 'Stop'

if (-not (Get-Module -Name ExchangeOnlineManagement -ListAvailable))
{
    throw 'ExchangeOnlineManagement module is not installed. Install it using: Install-Module ExchangeOnlineManagement -Scope CurrentUser'
}

# ---------------------------------------------------------------------------
# Script-level data
# ---------------------------------------------------------------------------

# Confidence a match must reach, unless a type is listed in $S_SitConfidenceLevel below.
# The service takes High, Medium or Low. The older numeric minconfidence and maxconfidence
# values are deprecated and raise a warning on every rule.
$S_DefaultConfidenceLevel = 'High'

# The file name this copy was run as (_dev, _prod or a frozen _vN), recorded in the change log.
$S_ScriptName = if ($MyInvocation.MyCommand.Name) { $MyInvocation.MyCommand.Name } else { 'New-PurviewDlpPolicies' }

# Why the Copilot reference could not be used. Set by Get-CopilotReference.
$S_CopilotReferenceIssue = ''

# Business Premium does not include DLP for Teams chat and channel messages or Endpoint DLP.
$S_IsBusinessPremium = ($License -eq 'BusinessPremium')
$S_Results = [System.Collections.Generic.List[object]]::new()

# The mode of an existing policy is only changed when -Mode was typed on the command line.
$S_ModeSpecified = $PSBoundParameters.ContainsKey('Mode')

# Policy and rule descriptions.
$S_Descriptions =
@{
    "DLP-GL-Credentials-01" = "Detects credentials (passwords, access keys, tokens, client secrets and connection strings) in Exchange email, SharePoint, OneDrive and Teams. Blocks sharing with people outside the organisation from a single match, with override and business justification. Shows a policy tip when credentials are shared internally. Alerts are raised in Defender XDR."
    "DLP-GL-Credentials-01-R1-M365-Internal" = "Warns users who share a credential inside the organisation."
    "DLP-GL-Credentials-01-R2-M365-External" = "Blocks credentials shared outside the organisation."
    "DLP-GL-PaymentCard-01" = "Detects credit and debit card numbers in Exchange email, SharePoint, OneDrive and Teams. Blocks sharing with people outside the organisation from a single match, with override and business justification. Shows a policy tip when card numbers are shared internally. Alerts are raised in Defender XDR."
    "DLP-GL-PaymentCard-01-R1-M365-Internal" = "Warns users who share a card number inside the organisation."
    "DLP-GL-PaymentCard-01-R2-M365-External" = "Blocks card numbers shared outside the organisation."
    "DLP-NZ-Financial-01" = "Detects New Zealand bank account numbers, IRD numbers and IBANs in Exchange email, SharePoint, OneDrive and Teams. Bank account numbers on their own are audited only. A policy tip is shown when small numbers of IRD numbers or IBANs, or a bank account with an IRD number, are shared externally. Ten or more are blocked externally, with override and business justification."
    "DLP-NZ-Financial-01-R1-M365-BankAccountOnly" = "Records NZ bank account numbers shared externally without a tax number, without telling the user. Bank account numbers appear on every supplier invoice."
    "DLP-NZ-Financial-01-R2-M365-LowVolume" = "Warns users who share a small number of NZ tax identifiers or IBANs, or a bank account together with a tax identifier, outside the organisation."
    "DLP-NZ-Financial-01-R3-M365-HighVolume" = "Blocks bulk NZ financial identifiers shared outside the organisation."
    "DLP-NZ-Personal-01" = "Detects New Zealand driver licence numbers, NHI numbers and social welfare numbers in Exchange email, SharePoint, OneDrive and Teams. Shows a policy tip when one to nine are shared externally. Ten or more are blocked externally, with override and business justification."
    "DLP-NZ-Personal-01-R1-M365-LowVolume" = "Warns users who share a small number of NZ personal identifiers outside the organisation."
    "DLP-NZ-Personal-01-R2-M365-HighVolume" = "Blocks bulk NZ personal identifiers shared outside the organisation."
    "DLP-AU-Financial-01" = "Detects Australian bank account numbers and tax file numbers in Exchange email, SharePoint, OneDrive and Teams. Bank account numbers on their own are audited only. A policy tip is shown when small numbers of tax file numbers, or a bank account with a tax file number, are shared externally. Ten or more are blocked externally, with override and business justification."
    "DLP-AU-Financial-01-R1-M365-BankAccountOnly" = "Records AU bank account numbers shared externally without a tax number, without telling the user. Bank account numbers appear on every supplier invoice."
    "DLP-AU-Financial-01-R2-M365-LowVolume" = "Warns users who share a small number of AU tax identifiers, or a bank account together with a tax identifier, outside the organisation."
    "DLP-AU-Financial-01-R3-M365-HighVolume" = "Blocks bulk AU financial identifiers shared outside the organisation."
    "DLP-AU-Personal-01" = "Detects Australian driver's licence numbers, passport numbers and Medicare numbers in Exchange email, SharePoint, OneDrive and Teams. Shows a policy tip when one to nine are shared externally. Ten or more are blocked externally, with override and business justification."
    "DLP-AU-Personal-01-R1-M365-LowVolume" = "Warns users who share a small number of AU personal identifiers outside the organisation."
    "DLP-AU-Personal-01-R2-M365-HighVolume" = "Blocks bulk AU personal identifiers shared outside the organisation."
    "DLP-GL-Credentials-DEV-01" = "Detects credentials (passwords, access keys, tokens, client secrets and connection strings) in files on managed devices. Upload to restricted cloud services is blocked with override once service domains are configured. Pasting into browsers, USB, network share, print, clipboard, Bluetooth and Remote Desktop are audited. Alerts are raised in Defender XDR."
    "DLP-GL-Credentials-DEV-01-R1-Devices" = "Restricts credentials leaving managed devices from a single match."
    "DLP-GL-PaymentCard-DEV-01" = "Detects credit and debit card numbers in files on managed devices. From a single match, copying to USB, network shares, Bluetooth and Remote Desktop is blocked with override; upload to restricted cloud services is blocked with override once service domains are configured; pasting into browsers, print and clipboard are audited. Alerts are raised in Defender XDR."
    "DLP-GL-PaymentCard-DEV-01-R1-Devices" = "Restricts payment card numbers leaving managed devices from a single match."
    "DLP-NZ-Financial-DEV-01" = "Detects New Zealand bank account numbers, IRD numbers and IBANs in files on managed devices. One to nine matches are audited. Ten or more: copying to USB, network shares, Bluetooth and Remote Desktop is blocked with override; upload to restricted cloud services is blocked with override once service domains are configured; pasting into browsers, print and clipboard are audited. Alerts are raised in Defender XDR."
    "DLP-NZ-Financial-DEV-01-R1-Devices-LowVolume" = "Audits small numbers of NZ financial identifiers leaving managed devices."
    "DLP-NZ-Financial-DEV-01-R2-Devices-HighVolume" = "Restricts bulk NZ financial identifiers leaving managed devices."
    "DLP-NZ-Personal-DEV-01" = "Detects New Zealand driver licence numbers, NHI numbers and social welfare numbers in files on managed devices. One to nine matches are audited. Ten or more: copying to USB, network shares, Bluetooth and Remote Desktop is blocked with override; upload to restricted cloud services is blocked with override once service domains are configured; pasting into browsers, print and clipboard are audited. Alerts are raised in Defender XDR."
    "DLP-NZ-Personal-DEV-01-R1-Devices-LowVolume" = "Audits small numbers of NZ personal identifiers leaving managed devices."
    "DLP-NZ-Personal-DEV-01-R2-Devices-HighVolume" = "Restricts bulk NZ personal identifiers leaving managed devices."
    "DLP-AU-Financial-DEV-01" = "Detects Australian bank account numbers and tax file numbers in files on managed devices. One to nine matches are audited. Ten or more: copying to USB, network shares, Bluetooth and Remote Desktop is blocked with override; upload to restricted cloud services is blocked with override once service domains are configured; pasting into browsers, print and clipboard are audited. Alerts are raised in Defender XDR."
    "DLP-AU-Financial-DEV-01-R1-Devices-LowVolume" = "Audits small numbers of AU financial identifiers leaving managed devices."
    "DLP-AU-Financial-DEV-01-R2-Devices-HighVolume" = "Restricts bulk AU financial identifiers leaving managed devices."
    "DLP-AU-Personal-DEV-01" = "Detects Australian driver's licence numbers, passport numbers and Medicare numbers in files on managed devices. One to nine matches are audited. Ten or more: copying to USB, network shares, Bluetooth and Remote Desktop is blocked with override; upload to restricted cloud services is blocked with override once service domains are configured; pasting into browsers, print and clipboard are audited. Alerts are raised in Defender XDR."
    "DLP-AU-Personal-DEV-01-R1-Devices-LowVolume" = "Audits small numbers of AU personal identifiers leaving managed devices."
    "DLP-AU-Personal-DEV-01-R2-Devices-HighVolume" = "Restricts bulk AU personal identifiers leaving managed devices."
    "DLP-US-Financial-01" = "Detects United States bank account numbers, ABA routing numbers and individual taxpayer identification numbers (ITIN) in Exchange email, SharePoint, OneDrive and Teams. Blocks sharing with people outside the organisation from a single match, with override and business justification. Shows a policy tip when they are shared internally. Alerts are raised in Defender XDR."
    "DLP-US-Financial-01-R1-M365-Internal" = "Warns users who share a US financial identifier inside the organisation."
    "DLP-US-Financial-01-R2-M365-External" = "Blocks US financial identifiers shared outside the organisation."
    "DLP-US-Personal-01" = "Detects United States Social Security numbers, driver's license numbers and passport numbers in Exchange email, SharePoint, OneDrive and Teams. Blocks sharing with people outside the organisation from a single match, with override and business justification. Shows a policy tip when they are shared internally. Alerts are raised in Defender XDR."
    "DLP-US-Personal-01-R1-M365-Internal" = "Warns users who share a US personal identifier inside the organisation."
    "DLP-US-Personal-01-R2-M365-External" = "Blocks US personal identifiers shared outside the organisation."
    "DLP-US-Financial-DEV-01" = "Detects United States bank account numbers, ABA routing numbers and individual taxpayer identification numbers (ITIN) in files on managed devices. From a single match, copying to USB, network shares, Bluetooth and Remote Desktop is blocked with override; upload to restricted cloud services is blocked with override once service domains are configured; pasting into browsers, print and clipboard are audited. Alerts are raised in Defender XDR."
    "DLP-US-Financial-DEV-01-R1-Devices" = "Restricts US financial identifiers leaving managed devices from a single match."
    "DLP-US-Personal-DEV-01" = "Detects United States Social Security numbers, driver's license numbers and passport numbers in files on managed devices. From a single match, copying to USB, network shares, Bluetooth and Remote Desktop is blocked with override; upload to restricted cloud services is blocked with override once service domains are configured; pasting into browsers, print and clipboard are audited. Alerts are raised in Defender XDR."
    "DLP-US-Personal-DEV-01-R1-Devices" = "Restricts US personal identifiers leaving managed devices from a single match."
    "DLP-CPL-Prompts-01" = "Extends the Microsoft default Copilot DLP policy. Blocks Microsoft 365 Copilot, Copilot Chat and Copilot Cowork from processing prompts that contain credentials, EU debit card numbers or New Zealand driver licence numbers, which the default policy does not cover. Alerts are raised in Defender XDR."
    "DLP-CPL-Prompts-01-R1-BlockSensitivePrompts" = "Blocks Copilot from responding to prompts that contain sensitive identifiers. A blocked prompt is also not used for internal or web search."
}

$S_Sit =
@{
    Credentials  = 'All Credential Types'
    CreditCard   = 'Credit Card Number'
    DebitCard    = 'EU Debit Card Number'
    Iban         = 'International Banking Account Number (IBAN)'
    NzBank       = 'New Zealand Bank Account Number'
    NzTax        = 'New Zealand Inland Revenue Number'
    NzLicence    = 'New Zealand Driver License Number'
    NzHealth     = 'New Zealand Ministry of Health Number'
    NzWelfare    = 'New Zealand Social Welfare Number'
    AuBank       = 'Australia Bank Account Number'
    AuTax        = 'Australia Tax File Number'
    AuLicence    = "Australia Driver's License Number"
    AuPassport   = 'Australia Passport Number'
    AuMedicare   = 'Australia Medical Account Number'
    UsSsn        = 'U.S. Social Security Number (SSN)'
    UsItin       = 'U.S. Individual Taxpayer Identification Number (ITIN)'
    UsBank       = 'U.S. Bank Account Number'
    UsRouting    = 'ABA Routing Number'
    UsLicence    = "U.S. Driver's License Number"
    UsPassport   = 'U.S. / U.K. Passport Number'
}

# Confidence level per type, where the default of High would miss real matches.
# A level also matches every level above it: Low matches Low, Medium and High.
# Values follow the Microsoft Learn definition of each type.
$S_SitConfidenceLevel =
@{
    # Social Security numbers issued since 2011 are only detected at low confidence.
    # Low covers both the older and the newer format.
    'U.S. Social Security Number (SSN)'                     = 'Low'
    # High confidence finds formatted ITINs only. Medium also finds unformatted ones with a keyword.
    'U.S. Individual Taxpayer Identification Number (ITIN)' = 'Medium'
    # These types have no high confidence pattern at all.
    'U.S. Bank Account Number'                              = 'Medium'
    'ABA Routing Number'                                    = 'Medium'
    "U.S. Driver's License Number"                          = 'Medium'
    # High confidence also needs "date of issue" or "date of expiry" nearby.
    'U.S. / U.K. Passport Number'                           = 'Medium'
}

# Device activity sets. Audit = audit only, Warn = block with override, Block = block.
$S_DeviceAuditAll =
@(
    @{ Setting = 'CloudEgress'; Value = 'Audit' },
    @{ Setting = 'PasteToBrowser'; Value = 'Audit' },
    @{ Setting = 'CopyPaste'; Value = 'Audit' },
    @{ Setting = 'RemovableMedia'; Value = 'Audit' },
    @{ Setting = 'NetworkShare'; Value = 'Audit' },
    @{ Setting = 'Print'; Value = 'Audit' },
    @{ Setting = 'UnallowedBluetoothTransferApps'; Value = 'Audit' },
    @{ Setting = 'RemoteDesktopServices'; Value = 'Audit' }
)

$S_DeviceRestrict =
@(
    @{ Setting = 'CloudEgress'; Value = 'Warn' },
    @{ Setting = 'PasteToBrowser'; Value = 'Audit' },
    @{ Setting = 'CopyPaste'; Value = 'Audit' },
    @{ Setting = 'RemovableMedia'; Value = 'Warn' },
    @{ Setting = 'NetworkShare'; Value = 'Warn' },
    @{ Setting = 'Print'; Value = 'Audit' },
    @{ Setting = 'UnallowedBluetoothTransferApps'; Value = 'Warn' },
    @{ Setting = 'RemoteDesktopServices'; Value = 'Warn' }
)

$S_DeviceUploadOnly =
@(
    @{ Setting = 'CloudEgress'; Value = 'Warn' },
    @{ Setting = 'PasteToBrowser'; Value = 'Audit' },
    @{ Setting = 'CopyPaste'; Value = 'Audit' },
    @{ Setting = 'RemovableMedia'; Value = 'Audit' },
    @{ Setting = 'NetworkShare'; Value = 'Audit' },
    @{ Setting = 'Print'; Value = 'Audit' },
    @{ Setting = 'UnallowedBluetoothTransferApps'; Value = 'Audit' },
    @{ Setting = 'RemoteDesktopServices'; Value = 'Audit' }
)

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

# Returns the description of a policy or rule. For Business Premium the wording is
# adjusted: Teams is not a location, and DLP alerts are worked in the Microsoft Purview
# portal because investigating them in Defender XDR needs an E5 licence.
function Get-DesignDescription
{
    param(
        [string]$Name
    )

    $F_Text = "$($S_Descriptions[$Name])"

    if ($S_IsBusinessPremium)
    {
        $F_Text = $F_Text.Replace('in Exchange email, SharePoint, OneDrive and Teams', 'in Exchange email, SharePoint and OneDrive')
        $F_Text = $F_Text.Replace('Alerts are raised in Defender XDR.', 'Alerts are raised in the Microsoft Purview portal.')
    }

    return $F_Text
}

function ConvertTo-PlainHashtable
{
    param(
        $InputObject
    )

    if ($null -eq $InputObject)
    {
        return $null
    }

    if ($InputObject -is [string])
    {
        try
        {
            $InputObject = $InputObject | ConvertFrom-Json
        }
        catch
        {
            return $null
        }
    }

    $F_Table = @{}

    if ($InputObject -is [System.Collections.IDictionary])
    {
        foreach ($F_Key in $InputObject.Keys)
        {
            $F_Table[[string]$F_Key] = $InputObject[$F_Key]
        }
    }
    else
    {
        foreach ($F_Property in $InputObject.PSObject.Properties)
        {
            $F_Table[$F_Property.Name] = $F_Property.Value
        }
    }

    return $F_Table
}

function Get-PropertyValue
{
    param(
        $Object,
        [string]$Name
    )

    if ($null -eq $Object)
    {
        return $null
    }

    $F_Property = $Object.PSObject.Properties[$Name]

    if ($null -eq $F_Property)
    {
        return $null
    }

    return $F_Property.Value
}

function New-SitEntry
{
    param(
        [string]$Name,
        [int]$MinCount,
        [int]$MaxCount
    )

    $F_ConfidenceLevel = if ($S_SitConfidenceLevel.ContainsKey($Name)) { $S_SitConfidenceLevel[$Name] } else { $S_DefaultConfidenceLevel }

    return @{
        name          = $Name
        confidencelevel = $F_ConfidenceLevel
        mincount      = $MinCount
        maxcount      = $MaxCount
    }
}

function New-SitGroup
{
    param(
        [string]$GroupName,
        [string]$Operator,
        [string[]]$SitNames,
        [int]$MinCount,
        [int]$MaxCount
    )

    $F_Entries =
    @(
        foreach ($F_SitName in $SitNames)
        {
            New-SitEntry -Name $F_SitName -MinCount $MinCount -MaxCount $MaxCount
        }
    )

    return @{
        operator       = $Operator
        name           = $GroupName
        sensitivetypes = $F_Entries
    }
}

function New-SitCondition
{
    param(
        [string]$Operator,
        [hashtable[]]$Groups
    )

    return @{
        operator = $Operator
        groups   = $Groups
    }
}

function New-RuleDefinition
{
    param(
        [string]$Policy,
        [string]$Suffix,
        [hashtable]$Condition,
        [hashtable]$Except = $null,
        [string]$AccessScope = '',
        [bool]$BlockExternal = $false,
        [bool]$NotifyUser = $false,
        [bool]$AllowOverride = $false,
        [string]$Severity = 'Low',
        [bool]$Alert = $false,
        [hashtable[]]$Endpoint = $null
    )

    return @{
        Name          = "$Policy-$Suffix"
        Condition     = $Condition
        Except        = $Except
        AccessScope   = $AccessScope
        BlockExternal = $BlockExternal
        NotifyUser    = $NotifyUser
        AllowOverride = $AllowOverride
        Severity      = $Severity
        Alert         = $Alert
        Endpoint      = $Endpoint
    }
}

function Get-SingleMatchM365Rules
{
    # Credentials and payment cards: tip internally, block externally from one match.
    param(
        [string]$Policy,
        [string]$GroupName,
        [string[]]$SitNames,
        [string]$InternalSeverity,
        [bool]$InternalAlert
    )

    $F_Group = New-SitGroup -GroupName $GroupName -Operator 'Or' -SitNames $SitNames -MinCount 1 -MaxCount -1
    $F_Condition = New-SitCondition -Operator 'And' -Groups @($F_Group)

    return @(
        (New-RuleDefinition -Policy $Policy -Suffix 'R1-M365-Internal' -Condition $F_Condition -AccessScope 'InOrganization' -NotifyUser $true -Severity $InternalSeverity -Alert $InternalAlert),
        (New-RuleDefinition -Policy $Policy -Suffix 'R2-M365-External' -Condition $F_Condition -AccessScope 'NotInOrganization' -BlockExternal $true -NotifyUser $true -AllowOverride $true -Severity 'High' -Alert $true)
    )
}

function Get-FinancialM365Rules
{
    param(
        [string]$Policy,
        [string]$Bank,
        [string]$Tax,
        [string]$Extra = ''
    )

    $F_LowSits = @($Tax)
    $F_AllSits = @($Bank, $Tax)
    $F_LowGroupName = 'Tax number'

    if (-not [string]::IsNullOrWhiteSpace($Extra))
    {
        $F_LowSits += $Extra
        $F_AllSits += $Extra
        $F_LowGroupName = 'Tax or IBAN'
    }

    # R1: bank account 1 to 9, without a tax number. Audit only, silent.
    $F_BankOnly = New-SitCondition -Operator 'And' -Groups @(
        (New-SitGroup -GroupName 'Bank account' -Operator 'Or' -SitNames @($Bank) -MinCount 1 -MaxCount 9)
    )
    $F_NotTax = New-SitCondition -Operator 'And' -Groups @(
        (New-SitGroup -GroupName 'Not tax number' -Operator 'Or' -SitNames @($Tax) -MinCount 1 -MaxCount -1)
    )

    # R2: (tax or IBAN, 1 to 9) OR (bank AND tax together). Policy tip.
    $F_Low = New-SitCondition -Operator 'Or' -Groups @(
        (New-SitGroup -GroupName $F_LowGroupName -Operator 'Or' -SitNames $F_LowSits -MinCount 1 -MaxCount 9),
        (New-SitGroup -GroupName 'Bank and tax together' -Operator 'And' -SitNames @($Bank, $Tax) -MinCount 1 -MaxCount -1)
    )

    # R3: any of them, 10 or more. Block external with override.
    $F_High = New-SitCondition -Operator 'And' -Groups @(
        (New-SitGroup -GroupName 'High volume' -Operator 'Or' -SitNames $F_AllSits -MinCount 10 -MaxCount -1)
    )

    return @(
        (New-RuleDefinition -Policy $Policy -Suffix 'R1-M365-BankAccountOnly' -Condition $F_BankOnly -Except $F_NotTax -AccessScope 'NotInOrganization'),
        (New-RuleDefinition -Policy $Policy -Suffix 'R2-M365-LowVolume' -Condition $F_Low -AccessScope 'NotInOrganization' -NotifyUser $true),
        (New-RuleDefinition -Policy $Policy -Suffix 'R3-M365-HighVolume' -Condition $F_High -AccessScope 'NotInOrganization' -BlockExternal $true -NotifyUser $true -AllowOverride $true -Severity 'High' -Alert $true)
    )
}

function Get-PersonalM365Rules
{
    param(
        [string]$Policy,
        [string[]]$SitNames
    )

    $F_Low = New-SitCondition -Operator 'And' -Groups @(
        (New-SitGroup -GroupName 'Personal identifiers' -Operator 'Or' -SitNames $SitNames -MinCount 1 -MaxCount 9)
    )
    $F_High = New-SitCondition -Operator 'And' -Groups @(
        (New-SitGroup -GroupName 'Personal identifiers' -Operator 'Or' -SitNames $SitNames -MinCount 10 -MaxCount -1)
    )

    return @(
        (New-RuleDefinition -Policy $Policy -Suffix 'R1-M365-LowVolume' -Condition $F_Low -AccessScope 'NotInOrganization' -NotifyUser $true),
        (New-RuleDefinition -Policy $Policy -Suffix 'R2-M365-HighVolume' -Condition $F_High -AccessScope 'NotInOrganization' -BlockExternal $true -NotifyUser $true -AllowOverride $true -Severity 'High' -Alert $true)
    )
}

function Get-DeviceVolumeRules
{
    param(
        [string]$Policy,
        [string]$GroupName,
        [string[]]$SitNames
    )

    $F_Low = New-SitCondition -Operator 'And' -Groups @(
        (New-SitGroup -GroupName $GroupName -Operator 'Or' -SitNames $SitNames -MinCount 1 -MaxCount 9)
    )
    $F_High = New-SitCondition -Operator 'And' -Groups @(
        (New-SitGroup -GroupName $GroupName -Operator 'Or' -SitNames $SitNames -MinCount 10 -MaxCount -1)
    )

    return @(
        (New-RuleDefinition -Policy $Policy -Suffix 'R1-Devices-LowVolume' -Condition $F_Low -Endpoint $S_DeviceAuditAll),
        (New-RuleDefinition -Policy $Policy -Suffix 'R2-Devices-HighVolume' -Condition $F_High -Endpoint $S_DeviceRestrict -NotifyUser $true -Severity 'High' -Alert $true)
    )
}

function Get-DeviceSingleMatchRules
{
    param(
        [string]$Policy,
        [string]$GroupName,
        [string[]]$SitNames,
        [hashtable[]]$Endpoint
    )

    $F_Condition = New-SitCondition -Operator 'And' -Groups @(
        (New-SitGroup -GroupName $GroupName -Operator 'Or' -SitNames $SitNames -MinCount 1 -MaxCount -1)
    )

    return @(
        (New-RuleDefinition -Policy $Policy -Suffix 'R1-Devices' -Condition $F_Condition -Endpoint $Endpoint -NotifyUser $true -Severity 'High' -Alert $true)
    )
}

function Get-PolicyDefinitions
{
    $F_NzPersonal = @($S_Sit.NzLicence, $S_Sit.NzHealth, $S_Sit.NzWelfare)
    $F_AuPersonal = @($S_Sit.AuLicence, $S_Sit.AuPassport, $S_Sit.AuMedicare)
    $F_Cards = @($S_Sit.CreditCard, $S_Sit.DebitCard)
    $F_UsFinancial = @($S_Sit.UsBank, $S_Sit.UsRouting, $S_Sit.UsItin)
    $F_UsPersonal = @($S_Sit.UsSsn, $S_Sit.UsLicence, $S_Sit.UsPassport)
    # Only the types the Microsoft default Copilot DLP policy does not already cover.
    # At the time of writing the default policy already includes credit cards, IBAN and
    # the other New Zealand and Australian identifiers. Microsoft can change the default
    # policy, so compare this list with the default policy in the tenant before relying on it.
    $F_Copilot = @($S_Sit.NzLicence, $S_Sit.DebitCard, $S_Sit.Credentials)

    return @(
        # Microsoft 365 policies
        @{ Name = 'DLP-GL-Credentials-01'; Set = 'M365'; Region = 'GL'
           Rules = @(Get-SingleMatchM365Rules -Policy 'DLP-GL-Credentials-01' -GroupName 'Credentials' -SitNames @($S_Sit.Credentials) -InternalSeverity 'Medium' -InternalAlert $true) },
        @{ Name = 'DLP-GL-PaymentCard-01'; Set = 'M365'; Region = 'GL'
           Rules = @(Get-SingleMatchM365Rules -Policy 'DLP-GL-PaymentCard-01' -GroupName 'Payment cards' -SitNames $F_Cards -InternalSeverity 'Low' -InternalAlert $false) },
        @{ Name = 'DLP-NZ-Financial-01'; Set = 'M365'; Region = 'NZ'
           Rules = @(Get-FinancialM365Rules -Policy 'DLP-NZ-Financial-01' -Bank $S_Sit.NzBank -Tax $S_Sit.NzTax -Extra $S_Sit.Iban) },
        @{ Name = 'DLP-NZ-Personal-01'; Set = 'M365'; Region = 'NZ'
           Rules = @(Get-PersonalM365Rules -Policy 'DLP-NZ-Personal-01' -SitNames $F_NzPersonal) },
        @{ Name = 'DLP-AU-Financial-01'; Set = 'M365'; Region = 'AU'
           Rules = @(Get-FinancialM365Rules -Policy 'DLP-AU-Financial-01' -Bank $S_Sit.AuBank -Tax $S_Sit.AuTax) },
        @{ Name = 'DLP-AU-Personal-01'; Set = 'M365'; Region = 'AU'
           Rules = @(Get-PersonalM365Rules -Policy 'DLP-AU-Personal-01' -SitNames $F_AuPersonal) },
        # United States: the strictest pattern, a tip internally and a block with override externally from one match.
        @{ Name = 'DLP-US-Financial-01'; Set = 'M365'; Region = 'US'
           Rules = @(Get-SingleMatchM365Rules -Policy 'DLP-US-Financial-01' -GroupName 'US financial identifiers' -SitNames $F_UsFinancial -InternalSeverity 'Low' -InternalAlert $false) },
        @{ Name = 'DLP-US-Personal-01'; Set = 'M365'; Region = 'US'
           Rules = @(Get-SingleMatchM365Rules -Policy 'DLP-US-Personal-01' -GroupName 'US personal identifiers' -SitNames $F_UsPersonal -InternalSeverity 'Low' -InternalAlert $false) },

        # Device policies
        @{ Name = 'DLP-GL-Credentials-DEV-01'; Set = 'Devices'; Region = 'GL'
           Rules = @(Get-DeviceSingleMatchRules -Policy 'DLP-GL-Credentials-DEV-01' -GroupName 'Credentials' -SitNames @($S_Sit.Credentials) -Endpoint $S_DeviceUploadOnly) },
        @{ Name = 'DLP-GL-PaymentCard-DEV-01'; Set = 'Devices'; Region = 'GL'
           Rules = @(Get-DeviceSingleMatchRules -Policy 'DLP-GL-PaymentCard-DEV-01' -GroupName 'Payment card numbers' -SitNames $F_Cards -Endpoint $S_DeviceRestrict) },
        @{ Name = 'DLP-NZ-Financial-DEV-01'; Set = 'Devices'; Region = 'NZ'
           Rules = @(Get-DeviceVolumeRules -Policy 'DLP-NZ-Financial-DEV-01' -GroupName 'NZ financial identifiers' -SitNames @($S_Sit.NzBank, $S_Sit.NzTax, $S_Sit.Iban)) },
        @{ Name = 'DLP-NZ-Personal-DEV-01'; Set = 'Devices'; Region = 'NZ'
           Rules = @(Get-DeviceVolumeRules -Policy 'DLP-NZ-Personal-DEV-01' -GroupName 'NZ personal identifiers' -SitNames $F_NzPersonal) },
        @{ Name = 'DLP-AU-Financial-DEV-01'; Set = 'Devices'; Region = 'AU'
           Rules = @(Get-DeviceVolumeRules -Policy 'DLP-AU-Financial-DEV-01' -GroupName 'AU financial identifiers' -SitNames @($S_Sit.AuBank, $S_Sit.AuTax)) },
        @{ Name = 'DLP-AU-Personal-DEV-01'; Set = 'Devices'; Region = 'AU'
           Rules = @(Get-DeviceVolumeRules -Policy 'DLP-AU-Personal-DEV-01' -GroupName 'AU personal identifiers' -SitNames $F_AuPersonal) },
        @{ Name = 'DLP-US-Financial-DEV-01'; Set = 'Devices'; Region = 'US'
           Rules = @(Get-DeviceSingleMatchRules -Policy 'DLP-US-Financial-DEV-01' -GroupName 'US financial identifiers' -SitNames $F_UsFinancial -Endpoint $S_DeviceRestrict) },
        @{ Name = 'DLP-US-Personal-DEV-01'; Set = 'Devices'; Region = 'US'
           Rules = @(Get-DeviceSingleMatchRules -Policy 'DLP-US-Personal-DEV-01' -GroupName 'US personal identifiers' -SitNames $F_UsPersonal -Endpoint $S_DeviceRestrict) },

        # Copilot policy. Location and action are copied from the Microsoft default Copilot policy.
        @{ Name = 'DLP-CPL-Prompts-01'; Set = 'Copilot'; Region = 'GL'
           Rules = @(
               (New-RuleDefinition -Policy 'DLP-CPL-Prompts-01' -Suffix 'R1-BlockSensitivePrompts' -Severity 'Medium' -Alert $true -Condition (
                   New-SitCondition -Operator 'And' -Groups @(
                       (New-SitGroup -GroupName 'Sensitive identifiers' -Operator 'Or' -SitNames $F_Copilot -MinCount 1 -MaxCount -1)
                   )
               ))
           ) }
    )
}

function Test-SensitiveInfoTypes
{
    # Stops the run if a SIT name used by the selected policies does not exist in the tenant.
    param(
        [hashtable[]]$Definitions
    )

    $F_Needed =
    @(
        foreach ($F_Definition in $Definitions)
        {
            foreach ($F_RuleDefinition in $F_Definition.Rules)
            {
                foreach ($F_Condition in @($F_RuleDefinition.Condition, $F_RuleDefinition.Except))
                {
                    if ($null -eq $F_Condition) { continue }
                    foreach ($F_Group in $F_Condition.groups)
                    {
                        foreach ($F_Entry in $F_Group.sensitivetypes) { $F_Entry.name }
                    }
                }
            }
        }
    ) | Sort-Object -Unique
    $F_Needed = @($F_Needed)

    $F_TenantSits = @(Get-DlpSensitiveInformationType | Select-Object -ExpandProperty Name)
    $F_Missing = @($F_Needed | Where-Object { $F_TenantSits -notcontains $_ })

    if ($F_Missing.Count -gt 0)
    {
        throw "These sensitive information type names were not found in the tenant. Correct them in `$S_Sit and run again: $($F_Missing -join '; ')"
    }

    return $F_Needed.Count
}

function Get-ReferenceSettings
{
    # Copies alert and user notification settings from a rule built in the portal.
    param(
        [string]$RuleName
    )

    $F_Settings =
    @{
        Found           = $false
        GenerateAlert   = $null
        AlertProperties = $null
        NotifyUser      = $null
    }

    $F_Rule = Get-DlpComplianceRule -Identity $RuleName -ErrorAction SilentlyContinue

    if ($null -eq $F_Rule)
    {
        # Standard values, as stored by the service for a portal-built rule with
        # "Send an alert to admins" on (every match) and user notifications on.
        Write-Host "  Reference rule '$RuleName' not found. Using the standard alert and notification values." -ForegroundColor Yellow
        $F_Settings.GenerateAlert = @('true')
        $F_Settings.AlertProperties = @{ AggregationType = 'None' }
        $F_Settings.NotifyUser = @('LastModifier')
        return $F_Settings
    }

    $F_Settings.Found = $true

    $F_GenerateAlert = @(Get-PropertyValue -Object $F_Rule -Name 'GenerateAlert') | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }
    if (@($F_GenerateAlert).Count -gt 0)
    {
        $F_Settings.GenerateAlert = @($F_GenerateAlert | ForEach-Object { [string]$_ })
    }

    $F_Settings.AlertProperties = ConvertTo-PlainHashtable -InputObject (Get-PropertyValue -Object $F_Rule -Name 'AlertProperties')

    $F_NotifyUser = @(Get-PropertyValue -Object $F_Rule -Name 'NotifyUser') | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }
    if (@($F_NotifyUser).Count -gt 0)
    {
        $F_Settings.NotifyUser = @($F_NotifyUser | ForEach-Object { [string]$_ })
    }

    if ($null -eq $F_Settings.GenerateAlert -and $null -eq $F_Settings.AlertProperties)
    {
        Write-Warning "Reference rule '$RuleName' has no alert settings. Rules will be created without admin alerts."
    }

    return $F_Settings
}

function Get-CopilotReference
{
    param(
        [string]$PolicyName
    )

    $F_Policy = Get-DlpCompliancePolicy -Identity $PolicyName -ErrorAction SilentlyContinue

    if ($null -eq $F_Policy)
    {
        $script:S_CopilotReferenceIssue = "The Copilot reference policy '$PolicyName' was not found in this tenant. Microsoft may not have created it here, or it may have been renamed or deleted; if it has another name, pass it with -CopilotReferencePolicy."
        return $null
    }

    $F_Rule = @(Get-DlpComplianceRule -Policy $PolicyName) | Select-Object -First 1

    if ($null -eq $F_Rule)
    {
        $script:S_CopilotReferenceIssue = "The Copilot reference policy '$PolicyName' exists but has no rule to copy the action from."
        return $null
    }

    $F_RestrictAccess =
    @(
        foreach ($F_Item in @(Get-PropertyValue -Object $F_Rule -Name 'RestrictAccess'))
        {
            $F_Converted = ConvertTo-PlainHashtable -InputObject $F_Item
            if ($null -ne $F_Converted -and $F_Converted.Count -gt 0)
            {
                $F_Converted
            }
        }
    )

    $F_Locations = Get-PropertyValue -Object $F_Policy -Name 'Locations'

    # The stored location carries read-only display fields. Rebuild it with only the
    # fields a new policy needs; fall back to the stored text if it cannot be parsed.
    try
    {
        $F_CleanLocations = @(
            foreach ($F_Location in @([string]$F_Locations | ConvertFrom-Json))
            {
                [ordered]@{
                    Workload       = $F_Location.Workload
                    Location       = $F_Location.Location
                    LocationSource = $F_Location.LocationSource
                    LocationType   = $F_Location.LocationType
                    Inclusions     = @(
                        foreach ($F_Inclusion in @($F_Location.Inclusions))
                        {
                            [ordered]@{ Type = $F_Inclusion.Type; Identity = $F_Inclusion.Identity }
                        }
                    )
                }
            }
        )
        if ($F_CleanLocations.Count -gt 0)
        {
            $F_Locations = ConvertTo-Json -InputObject $F_CleanLocations -Depth 6 -Compress
        }
    }
    catch { }
    $F_Planes = @(Get-PropertyValue -Object $F_Policy -Name 'EnforcementPlanes') | ForEach-Object { [string]$_ }

    if ([string]::IsNullOrWhiteSpace([string]$F_Locations) -or $F_RestrictAccess.Count -eq 0)
    {
        $script:S_CopilotReferenceIssue = "The Copilot reference policy '$PolicyName' exists but its location or its rule action (RestrictAccess) could not be read."
        return $null
    }

    return @{
        Locations         = [string]$F_Locations
        EnforcementPlanes = @($F_Planes)
        RestrictAccess    = $F_RestrictAccess
    }
}

# One-line, plain-language summary of a rule in the design: what triggers it and what it does.
# Used by -WhatIf so the preview shows the design, not only a rule count.
function Get-RuleSummaryText
{
    param(
        [hashtable]$Definition,
        [hashtable]$RuleDefinition
    )

    $F_GroupTexts =
    @(
        foreach ($F_Group in $RuleDefinition.Condition.groups)
        {
            $F_Entries =
            @(
                foreach ($F_Entry in $F_Group.sensitivetypes)
                {
                    $F_Max = if ($F_Entry.maxcount -eq -1) { 'any' } else { "$($F_Entry.maxcount)" }
                    "$($F_Entry.name) (count $($F_Entry.mincount) to $F_Max, confidence $($F_Entry.confidencelevel) or higher)"
                }
            )
            $F_Joiner = if ($F_Group.operator -eq 'And') { ' AND ' } else { ' OR ' }
            if ($F_Entries.Count -gt 1) { "[$($F_Entries -join $F_Joiner)]" } else { "$($F_Entries -join '')" }
        }
    )
    $F_TopJoiner = if ($RuleDefinition.Condition.operator -eq 'Or') { ' OR ' } else { ' AND ' }
    $F_Parts = [System.Collections.Generic.List[string]]::new()
    $F_Parts.Add("Detects: $($F_GroupTexts -join $F_TopJoiner).")

    if ($null -ne $RuleDefinition.Except)
    {
        $F_ExceptNames = @(foreach ($F_Group in $RuleDefinition.Except.groups) { foreach ($F_Entry in $F_Group.sensitivetypes) { $F_Entry.name } })
        $F_Parts.Add("Except when it also contains: $($F_ExceptNames -join ', ').")
    }

    switch ($RuleDefinition.AccessScope)
    {
        'InOrganization'    { $F_Parts.Add('Shared: inside the organisation.') }
        'NotInOrganization' { $F_Parts.Add('Shared: outside the organisation.') }
    }

    if ($Definition.Set -eq 'Copilot')
    {
        $F_Parts.Add('Action: Copilot does not process the prompt. No override.')
    }
    elseif ($null -ne $RuleDefinition.Endpoint)
    {
        $F_Restricted = @($RuleDefinition.Endpoint | Where-Object { $_.Value -ne 'Audit' } | ForEach-Object { $_.Setting })
        if ($F_Restricted.Count -gt 0)
        {
            $F_Parts.Add("Action: block with override on $($F_Restricted -join ', '); audit the other device activities.")
        }
        else
        {
            $F_Parts.Add('Action: audit all device activities.')
        }
    }
    elseif ($RuleDefinition.BlockExternal)
    {
        $F_Parts.Add('Action: block, override with business justification.')
    }
    elseif ($RuleDefinition.NotifyUser)
    {
        $F_Parts.Add('Action: policy tip only, not blocked.')
    }
    else
    {
        $F_Parts.Add('Action: audit only, user is not told.')
    }

    $F_AlertText = if ($RuleDefinition.Alert) { 'on' } else { 'off' }
    $F_Parts.Add("Severity: $($RuleDefinition.Severity). Admin alert: $F_AlertText.")

    return ($F_Parts -join ' ')
}

function Add-Result
{
    param(
        [string]$Type,
        [string]$Name,
        [string]$Outcome,
        [string]$Detail = '',
        # Shorter text for the console table. The change log files always carry -Detail.
        [AllowNull()]
        [string]$ConsoleDetail = $null,
        # Rows with the same group are shown as one line in the console table.
        [string]$ConsoleGroup = ''
    )

    $S_Results.Add([pscustomobject]@{
        Type          = $Type
        Name          = $Name
        Outcome       = $Outcome
        Detail        = $Detail
        ConsoleDetail = if ($PSBoundParameters.ContainsKey('ConsoleDetail')) { "$ConsoleDetail" } else { $Detail }
        ConsoleGroup  = $ConsoleGroup
    })
}

# True when the design gives a rule no action at all: it only records matches.
function Test-AuditOnlyRule
{
    param(
        [hashtable]$Definition,
        [hashtable]$RuleDefinition
    )

    return (
        $Definition.Set -ne 'Copilot' -and
        $null -eq $RuleDefinition.Endpoint -and
        -not $RuleDefinition.BlockExternal -and
        -not $RuleDefinition.NotifyUser -and
        -not $RuleDefinition.Alert
    )
}

# Handles the warnings the service returned when a rule was created. The "contains no
# actions" warning is expected for a rule the design makes audit-only, so it is dropped
# for those rules only. Every other warning is shown and added to the rule's notes.
function Add-RuleWarnings
{
    param(
        [object[]]$Warnings,
        [bool]$AuditOnly,
        [System.Collections.Generic.List[string]]$Notes
    )

    foreach ($F_Warning in @($Warnings))
    {
        $F_Text = "$F_Warning".Trim()
        if (-not $F_Text) { continue }
        if ($AuditOnly -and $F_Text -match 'contains no actions') { continue }

        Write-Warning $F_Text
        $Notes.Add("Service warning: $F_Text")
    }
}

# True when a value read from the tenant holds something (not null, empty or an empty list).
function Test-HasValue
{
    param($Value)

    return (@($Value | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }).Count -gt 0)
}

# Builds the rule settings from the design. Shared by New-DlpComplianceRule and Set-DlpComplianceRule,
# so a created rule and an overwritten rule end up the same.
function Get-RuleParameters
{
    param(
        [hashtable]$Definition,
        [hashtable]$RuleDefinition,
        [hashtable]$Reference,
        [hashtable]$CopilotReference
    )

    $F_RuleParams =
    @{
        Comment                             = (Get-DesignDescription -Name $RuleDefinition.Name)
        ContentContainsSensitiveInformation = $RuleDefinition.Condition
        ReportSeverityLevel                 = $RuleDefinition.Severity
        StopPolicyProcessing                = $false
    }
    $F_Notes = [System.Collections.Generic.List[string]]::new()

    if ($null -ne $RuleDefinition.Except)
    {
        $F_RuleParams.ExceptIfContentContainsSensitiveInformation = $RuleDefinition.Except
    }

    if (-not [string]::IsNullOrWhiteSpace($RuleDefinition.AccessScope))
    {
        $F_RuleParams.AccessScope = $RuleDefinition.AccessScope
    }

    if ($RuleDefinition.BlockExternal)
    {
        $F_RuleParams.BlockAccess = $true
        $F_RuleParams.BlockAccessScope = 'PerUser'
    }

    if ($null -ne $RuleDefinition.Endpoint)
    {
        $F_RuleParams.EndpointDlpRestrictions = $RuleDefinition.Endpoint
    }

    if ($Definition.Set -eq 'Copilot')
    {
        $F_RuleParams.RestrictAccess = $CopilotReference.RestrictAccess
    }
    elseif ($RuleDefinition.NotifyUser)
    {
        if ($null -ne $Reference.NotifyUser)
        {
            $F_RuleParams.NotifyUser = $Reference.NotifyUser
        }
        else
        {
            $F_RuleParams.NotifyUser = @('LastModifier')
        }

        if ($Definition.Set -eq 'M365')
        {
            # "Attach matching email message to the notification" stays off.
            $F_RuleParams.NotifyEmailExchangeIncludeAttachment = $false
        }
    }

    if ($RuleDefinition.AllowOverride)
    {
        $F_RuleParams.NotifyAllowOverride = 'WithJustification'
    }

    if ($RuleDefinition.Alert)
    {
        if ($null -ne $Reference.GenerateAlert)
        {
            $F_RuleParams.GenerateAlert = $Reference.GenerateAlert
        }
        if ($null -ne $Reference.AlertProperties)
        {
            $F_RuleParams.AlertProperties = $Reference.AlertProperties
        }
        if ($null -eq $Reference.GenerateAlert -and $null -eq $Reference.AlertProperties)
        {
            $F_Notes.Add("Admin alert NOT set. Turn on 'Send an alert to admins' in the portal.")
        }
    }

    return @{
        Params = $F_RuleParams
        Notes  = $F_Notes
    }
}

# Confidence level of one sensitive information type entry, from either form the service
# may hold: the current confidencelevel, or the older numeric minconfidence. The numeric
# mapping is Microsoft's own: 76 to 100 is High, 66 to 75 is Medium, 65 or less is Low.
# A rule created with the older form therefore compares equal to the same design sent as a level.
function Get-EntryConfidenceLevel
{
    param($Entry)

    $F_Level = "$($Entry.confidencelevel)".Trim()
    if ($F_Level) { return $F_Level.ToLower() }

    $F_Min = "$($Entry.minconfidence)".Trim()
    if (-not $F_Min) { return '' }

    $F_Number = 0
    if (-not [int]::TryParse($F_Min, [ref]$F_Number)) { return $F_Min.ToLower() }
    if ($F_Number -ge 76) { return 'high' }
    if ($F_Number -ge 66) { return 'medium' }
    return 'low'
}

# Signature of one group of sensitive information types, independent of order, group name and letter case.
function Get-SitGroupSignature
{
    param(
        [string]$Operator,
        [object[]]$Entries
    )

    $F_Parts = @(
        foreach ($F_Entry in $Entries)
        {
            $F_Min = "$($F_Entry.mincount)"
            if ([string]::IsNullOrWhiteSpace($F_Min)) { $F_Min = '1' }
            $F_Max = "$($F_Entry.maxcount)"
            if ([string]::IsNullOrWhiteSpace($F_Max)) { $F_Max = '-1' }
            "$("$($F_Entry.name)".ToLower())|$F_Min|$F_Max|$(Get-EntryConfidenceLevel -Entry $F_Entry)"
        }
    ) | Sort-Object
    $F_Parts = @($F_Parts)

    $F_GroupOperator = if ($F_Parts.Count -gt 1 -and $Operator -eq 'And') { 'all' } else { 'any' }
    return "$F_GroupOperator($($F_Parts -join '; '))"
}

# Signature of a "content contains" condition. Accepts the stored value list of a rule
# (plain list of types, or groups) and the design condition after a JSON round trip.
function Get-SitSignature
{
    param($Items)

    $F_Items = @($Items | Where-Object { $null -ne $_ })
    if ($F_Items.Count -eq 0) { return '' }

    $F_Groups = [System.Collections.Generic.List[string]]::new()
    $F_Flat = [System.Collections.Generic.List[object]]::new()
    $F_TopOperator = 'or'

    foreach ($F_Item in $F_Items)
    {
        if ($F_Item.PSObject.Properties['groups'])
        {
            if ($F_Item.operator) { $F_TopOperator = "$($F_Item.operator)".ToLower() }
            foreach ($F_Group in @($F_Item.groups))
            {
                $F_Groups.Add((Get-SitGroupSignature -Operator "$($F_Group.operator)" -Entries @($F_Group.sensitivetypes)))
            }
        }
        else
        {
            $F_Flat.Add($F_Item)
        }
    }

    if ($F_Flat.Count -gt 0)
    {
        $F_Groups.Add((Get-SitGroupSignature -Operator 'Or' -Entries $F_Flat.ToArray()))
    }

    $F_Sorted = @($F_Groups | Sort-Object)
    if ($F_Sorted.Count -le 1) { return "$($F_Sorted -join '')" }
    return "${F_TopOperator}: $($F_Sorted -join ' + ')"
}

# Sorted "setting=value" text for device activities and the Copilot action.
function Get-SettingListText
{
    param($Items)

    $F_Parts = @(
        foreach ($F_Item in @($Items | Where-Object { $null -ne $_ }))
        {
            $F_Setting = "$($F_Item.setting)"
            if ($F_Setting) { "$F_Setting=$($F_Item.value)" }
        }
    ) | Sort-Object

    return (@($F_Parts) -join '; ')
}

# Sorted, comma separated text of a list value. Empty when there is nothing in it.
function Get-ListText
{
    param($Value)

    $F_Parts = @(
        foreach ($F_Item in @($Value))
        {
            foreach ($F_Part in "$F_Item".Split(','))
            {
                if (-not [string]::IsNullOrWhiteSpace($F_Part)) { $F_Part.Trim() }
            }
        }
    ) | Sort-Object

    return (@($F_Parts) -join ', ')
}

# The settings of a rule as the design wants them, as comparable text.
# A value of $null means the design has no opinion and the setting is not compared.
function Get-DesignRuleState
{
    param(
        [hashtable]$RuleDefinition,
        [hashtable]$RuleParams
    )

    $F_Condition = $RuleDefinition.Condition | ConvertTo-Json -Depth 10 | ConvertFrom-Json
    $F_Except = if ($null -ne $RuleDefinition.Except) { $RuleDefinition.Except | ConvertTo-Json -Depth 10 | ConvertFrom-Json } else { $null }

    $F_Alert = 'Off'
    if ($RuleParams.ContainsKey('GenerateAlert'))
    {
        $F_Alert = "On/$($RuleParams.AlertProperties.AggregationType)"
    }

    return [ordered]@{
        Description         = "$($RuleParams.Comment)"
        SensitiveInfo       = Get-SitSignature -Items @($F_Condition)
        Exception           = Get-SitSignature -Items @($F_Except)
        SharedWith          = "$($RuleDefinition.AccessScope)"
        Block               = if ($RuleDefinition.BlockExternal) { 'True/PerUser' } else { 'False' }
        NotifyUser          = if ($RuleParams.ContainsKey('NotifyUser')) { Get-ListText -Value $RuleParams.NotifyUser } else { '' }
        AttachEmail         = if ($RuleParams.ContainsKey('NotifyEmailExchangeIncludeAttachment')) { 'False' } else { $null }
        Override            = if ($RuleDefinition.AllowOverride) { 'WithJustification' } else { '' }
        OverrideRequirement = 'None'
        Severity            = "$($RuleDefinition.Severity)"
        Alert               = $F_Alert
        DeviceActivities    = Get-SettingListText -Items $RuleParams.EndpointDlpRestrictions
        CopilotAction       = Get-SettingListText -Items $RuleParams.RestrictAccess
        Disabled            = 'False'
        StopProcessing      = 'False'
    }
}

# The same settings as they are stored on an existing rule.
function Get-ExistingRuleState
{
    param($Rule)

    # Round trip through JSON so every value has the plain shape the export files show.
    $F_Rule = $Rule | Select-Object -Property * | ConvertTo-Json -Depth 20 | ConvertFrom-Json

    $F_SensitiveInfo = ''
    $F_Exception = ''
    $F_SharedWith = "$($F_Rule.AccessScope)"

    if (-not [string]::IsNullOrWhiteSpace("$($F_Rule.AdvancedRule)"))
    {
        $F_Advanced = "$($F_Rule.AdvancedRule)" | ConvertFrom-Json
        foreach ($F_Sub in @($F_Advanced.Condition.SubConditions))
        {
            if ("$($F_Sub.ConditionName)" -eq 'ContentContainsSensitiveInformation')
            {
                $F_SensitiveInfo = Get-SitSignature -Items @($F_Sub.Value)
            }
            elseif ("$($F_Sub.ConditionName)" -eq 'AccessScope')
            {
                $F_SharedWith = "$($F_Sub.Value)"
            }
            elseif ("$($F_Sub.Operator)" -eq 'Not')
            {
                # NOT > OR > content contains
                foreach ($F_Inner in @($F_Sub.SubConditions))
                {
                    $F_Candidates = if ($F_Inner.PSObject.Properties['SubConditions']) { @($F_Inner.SubConditions) } else { @($F_Inner) }
                    foreach ($F_Candidate in $F_Candidates)
                    {
                        if ("$($F_Candidate.ConditionName)" -eq 'ContentContainsSensitiveInformation')
                        {
                            $F_Exception = Get-SitSignature -Items @($F_Candidate.Value)
                        }
                    }
                }
            }
        }
    }
    else
    {
        $F_SensitiveInfo = Get-SitSignature -Items @($F_Rule.ContentContainsSensitiveInformation)
        $F_Exception = Get-SitSignature -Items @($F_Rule.ExceptIfContentContainsSensitiveInformation)
    }

    $F_Requirement = "$($F_Rule.NotifyOverrideRequirements)"
    if ([string]::IsNullOrWhiteSpace($F_Requirement)) { $F_Requirement = 'None' }

    $F_Alert = 'Off'
    if (Test-HasValue -Value $F_Rule.GenerateAlert)
    {
        $F_Alert = "On/$($F_Rule.AlertProperties.AggregationType)"
    }

    return [ordered]@{
        Description         = "$($F_Rule.Comment)"
        SensitiveInfo       = $F_SensitiveInfo
        Exception           = $F_Exception
        SharedWith          = $F_SharedWith
        Block               = if ("$($F_Rule.BlockAccess)" -eq 'True') { "True/$($F_Rule.BlockAccessScope)" } else { 'False' }
        NotifyUser          = Get-ListText -Value $F_Rule.NotifyUser
        AttachEmail         = "$($F_Rule.NotifyEmailExchangeIncludeAttachment)"
        Override            = Get-ListText -Value $F_Rule.NotifyAllowOverride
        OverrideRequirement = $F_Requirement
        Severity            = "$($F_Rule.ReportSeverityLevel)"
        Alert               = $F_Alert
        DeviceActivities    = Get-SettingListText -Items $F_Rule.EndpointDlpRestrictions
        CopilotAction       = Get-SettingListText -Items $F_Rule.RestrictAccess
        Disabled            = "$($F_Rule.Disabled)"
        StopProcessing      = "$($F_Rule.StopPolicyProcessing)"
    }
}

# Names of the settings where an existing rule differs from the design.
# If the comparison itself fails, the rule is treated as different so it is brought back to the design.
function Get-RuleDifferences
{
    param(
        [hashtable]$RuleDefinition,
        [hashtable]$RuleParams,
        $ExistingRule
    )

    try
    {
        $F_Design = Get-DesignRuleState -RuleDefinition $RuleDefinition -RuleParams $RuleParams
        $F_Existing = Get-ExistingRuleState -Rule $ExistingRule

        return @(
            foreach ($F_Key in $F_Design.Keys)
            {
                if ($null -ne $F_Design[$F_Key] -and "$($F_Design[$F_Key])" -ne "$($F_Existing[$F_Key])") { $F_Key }
            }
        )
    }
    catch
    {
        return @("could not compare ($($_.Exception.Message))")
    }
}

# Overwrite mode: brings an existing policy and its rules back to the design.
# Only what differs from the design is changed. Uses Set- cmdlets only: nothing is removed,
# and rules that are not in the design are left alone.
function Update-PolicyFromDefinition
{
    param(
        [hashtable]$Definition,
        $ExistingPolicy,
        [hashtable]$Reference,
        [hashtable]$CopilotReference
    )

    $F_Name = $Definition.Name
    $F_Apply = -not $WhatIfPreference

    if ($Definition.Set -eq 'Copilot' -and $null -eq $CopilotReference)
    {
        Add-Result -Type 'Policy' -Name $F_Name -Outcome 'Skipped' -Detail "$S_CopilotReferenceIssue Policy left unchanged."
        return
    }

    # --- Policy: description, and mode only when -Mode was given ---
    $F_WasMode = "$(Get-PropertyValue -Object $ExistingPolicy -Name 'Mode')"
    $F_PolicyParams = @{ Identity = $F_Name }
    $F_PolicyChanges = [System.Collections.Generic.List[string]]::new()

    if ("$(Get-PropertyValue -Object $ExistingPolicy -Name 'Comment')" -cne (Get-DesignDescription -Name $F_Name))
    {
        $F_PolicyParams.Comment = Get-DesignDescription -Name $F_Name
        $F_PolicyChanges.Add('Description')
    }
    if ($S_ModeSpecified -and $F_WasMode -ne $Mode)
    {
        $F_PolicyParams.Mode = $Mode
        $F_PolicyChanges.Add("Mode $F_WasMode to $Mode")
    }

    if ($F_PolicyChanges.Count -eq 0)
    {
        Add-Result -Type 'Policy' -Name $F_Name -Outcome 'Unchanged' -Detail "Matches the design. Mode $F_WasMode."
    }
    elseif (-not $F_Apply)
    {
        Add-Result -Type 'Policy' -Name $F_Name -Outcome 'WhatIf' -Detail "Would change: $($F_PolicyChanges -join ', ')."
    }
    else
    {
        try
        {
            Set-DlpCompliancePolicy @F_PolicyParams -Confirm:$false | Out-Null
            Add-Result -Type 'Policy' -Name $F_Name -Outcome 'Updated' -Detail "Changed: $($F_PolicyChanges -join ', ')."
        }
        catch
        {
            Add-Result -Type 'Policy' -Name $F_Name -Outcome 'Failed' -Detail "Policy and rules not changed. $($_.Exception.Message)"
            return
        }
    }

    # --- Rules ---
    $F_ExistingRules = @{}
    foreach ($F_ExistingRule in @(Get-DlpComplianceRule -Policy $F_Name))
    {
        $F_ExistingRules["$($F_ExistingRule.Name)"] = $F_ExistingRule
    }
    $F_DesignNames = @($Definition.Rules | ForEach-Object { $_.Name })

    foreach ($F_RuleDefinition in $Definition.Rules)
    {
        $F_RuleName = $F_RuleDefinition.Name
        $F_Built = Get-RuleParameters -Definition $Definition -RuleDefinition $F_RuleDefinition -Reference $Reference -CopilotReference $CopilotReference
        $F_RuleParams = $F_Built.Params
        $F_Notes = $F_Built.Notes

        if (-not $F_ExistingRules.ContainsKey($F_RuleName))
        {
            if (-not $F_Apply)
            {
                Add-Result -Type 'Rule' -Name $F_RuleName -Outcome 'WhatIf' -Detail "Missing from the existing policy. Would be created. $(Get-RuleSummaryText -Definition $Definition -RuleDefinition $F_RuleDefinition)" -ConsoleDetail 'Missing from the existing policy. Would be created.'
                continue
            }
            try
            {
                $F_RuleWarnings = @()
                New-DlpComplianceRule -Name $F_RuleName -Policy $F_Name @F_RuleParams -WarningAction SilentlyContinue -WarningVariable F_RuleWarnings | Out-Null
                Add-RuleWarnings -Warnings $F_RuleWarnings -AuditOnly (Test-AuditOnlyRule -Definition $Definition -RuleDefinition $F_RuleDefinition) -Notes $F_Notes
                $F_Notes.Insert(0, 'Was missing from the existing policy.')
                $F_ConsoleText = $F_Notes -join ' '
                $F_Notes.Insert(1, (Get-RuleSummaryText -Definition $Definition -RuleDefinition $F_RuleDefinition))
                Add-Result -Type 'Rule' -Name $F_RuleName -Outcome 'Created' -Detail ($F_Notes -join ' ') -ConsoleDetail $F_ConsoleText
            }
            catch
            {
                Add-Result -Type 'Rule' -Name $F_RuleName -Outcome 'Failed' -Detail $_.Exception.Message
            }
            continue
        }

        $F_Existing = $F_ExistingRules[$F_RuleName]
        $F_Differences = @(Get-RuleDifferences -RuleDefinition $F_RuleDefinition -RuleParams $F_RuleParams -ExistingRule $F_Existing)

        if ($F_Differences.Count -eq 0)
        {
            Add-Result -Type 'Rule' -Name $F_RuleName -Outcome 'Unchanged' -Detail 'Matches the design.'
            continue
        }

        $F_DifferenceText = $F_Differences -join ', '

        if (-not $F_Apply)
        {
            Add-Result -Type 'Rule' -Name $F_RuleName -Outcome 'WhatIf' -Detail "Would change: $F_DifferenceText."
            continue
        }

        # Settings the design switches off are only sent when the existing rule has them on.
        if (-not $F_RuleDefinition.BlockExternal -and "$(Get-PropertyValue -Object $F_Existing -Name 'BlockAccess')" -eq 'True')
        {
            $F_RuleParams.BlockAccess = $false
        }
        if ("$(Get-PropertyValue -Object $F_Existing -Name 'NotifyOverrideRequirements')" -eq 'WithAcknowledgement')
        {
            $F_RuleParams.NotifyOverrideRequirements = 'None'
        }
        if ("$(Get-PropertyValue -Object $F_Existing -Name 'Disabled')" -eq 'True')
        {
            $F_RuleParams.Disabled = $false
        }

        try
        {
            Set-DlpComplianceRule -Identity $F_RuleName @F_RuleParams -Confirm:$false | Out-Null
        }
        catch
        {
            Add-Result -Type 'Rule' -Name $F_RuleName -Outcome 'Failed' -Detail "Rule not changed (differs in: $F_DifferenceText). $($_.Exception.Message)"
            continue
        }

        # Second pass: clear settings the existing rule has and the design does not.
        # Kept separate so a refused clear does not undo the update above.
        $F_Clear = @{}
        if (-not $F_RuleDefinition.NotifyUser -and (Test-HasValue -Value (Get-PropertyValue -Object $F_Existing -Name 'NotifyUser')))
        {
            $F_Clear.NotifyUser = $null
        }
        if (-not $F_RuleDefinition.AllowOverride -and (Test-HasValue -Value (Get-PropertyValue -Object $F_Existing -Name 'NotifyAllowOverride')))
        {
            $F_Clear.NotifyAllowOverride = $null
        }
        if (-not $F_RuleDefinition.Alert -and (Test-HasValue -Value (Get-PropertyValue -Object $F_Existing -Name 'GenerateAlert')))
        {
            $F_Clear.GenerateAlert = $null
        }
        if ($null -eq $F_RuleDefinition.Except -and (Test-HasValue -Value (Get-PropertyValue -Object $F_Existing -Name 'ExceptIfContentContainsSensitiveInformation')))
        {
            $F_Clear.ExceptIfContentContainsSensitiveInformation = $null
        }

        if ($F_Clear.Count -gt 0)
        {
            $F_ClearNames = (@($F_Clear.Keys) | Sort-Object) -join ', '
            try
            {
                Set-DlpComplianceRule -Identity $F_RuleName @F_Clear -Confirm:$false | Out-Null
                $F_Notes.Add("Cleared: $F_ClearNames.")
            }
            catch
            {
                $F_Notes.Add("Could NOT clear: $F_ClearNames. Remove in the portal. $($_.Exception.Message)")
            }
        }

        $F_Notes.Insert(0, "Changed: $F_DifferenceText.")
        Add-Result -Type 'Rule' -Name $F_RuleName -Outcome 'Updated' -Detail ($F_Notes -join ' ')
    }

    foreach ($F_ExistingName in @($F_ExistingRules.Keys | Sort-Object))
    {
        if ($F_DesignNames -notcontains $F_ExistingName)
        {
            Add-Result -Type 'Rule' -Name $F_ExistingName -Outcome 'Left' -Detail 'Not in the design. Left unchanged.'
        }
    }
}

# Creates one policy and its rules, or hands an existing policy to overwrite mode.
function New-PolicyFromDefinition
{
    param(
        [hashtable]$Definition,
        [hashtable]$Reference,
        [hashtable]$CopilotReference
    )

    $F_Name = $Definition.Name

    if ($S_IsBusinessPremium -and $Definition.Set -eq 'Devices')
    {
        Add-Result -Type 'Policy' -Name $F_Name -Outcome 'Skipped' -Detail 'Not built: Endpoint DLP is not included in Microsoft 365 Business Premium. It needs Microsoft 365 E5 or the Microsoft Purview Suite add-on (-License E5).' -ConsoleGroup 'DeviceLicence'
        return
    }

    $F_ExistingPolicy = Get-DlpCompliancePolicy -Identity $F_Name -ErrorAction SilentlyContinue

    if ($F_ExistingPolicy)
    {
        if ($Overwrite)
        {
            Update-PolicyFromDefinition -Definition $Definition -ExistingPolicy $F_ExistingPolicy -Reference $Reference -CopilotReference $CopilotReference
        }
        else
        {
            Add-Result -Type 'Policy' -Name $F_Name -Outcome 'Skipped' -Detail 'Already exists. Policy and rules left unchanged. Use -Overwrite to reset it to the design.'
        }
        return
    }

    $F_PolicyParams =
    @{
        Name    = $F_Name
        Comment = (Get-DesignDescription -Name $F_Name)
        Mode    = $Mode
    }

    switch ($Definition.Set)
    {
        'M365'
        {
            $F_PolicyParams.ExchangeLocation = 'All'
            $F_PolicyParams.SharePointLocation = 'All'
            $F_PolicyParams.OneDriveLocation = 'All'
            if (-not $S_IsBusinessPremium)
            {
                # DLP for Teams chat and channel messages is not included in Business Premium.
                $F_PolicyParams.TeamsLocation = 'All'
            }
        }
        'Devices'
        {
            $F_PolicyParams.EndpointDlpLocation = 'All'
        }
        'Copilot'
        {
            if ($null -eq $CopilotReference)
            {
                Add-Result -Type 'Policy' -Name $F_Name -Outcome 'Skipped' -Detail "$S_CopilotReferenceIssue Build this policy in the portal."
                return
            }

            $F_PolicyParams.Locations = $CopilotReference.Locations
            if ($CopilotReference.EnforcementPlanes.Count -gt 0)
            {
                $F_PolicyParams.EnforcementPlanes = $CopilotReference.EnforcementPlanes
            }
        }
    }

    $F_LocationText = switch ($Definition.Set)
    {
        'M365'    { if ($S_IsBusinessPremium) { 'Exchange, SharePoint, OneDrive' } else { 'Exchange, SharePoint, OneDrive, Teams' } }
        'Devices' { 'Devices' }
        'Copilot' { 'Microsoft 365 Copilot' }
    }

    if (-not $PSCmdlet.ShouldProcess($F_Name, "Create DLP policy in mode $Mode"))
    {
        Add-Result -Type 'Policy' -Name $F_Name -Outcome 'WhatIf' -Detail "Would be created in mode $Mode with $($Definition.Rules.Count) rule(s). Locations: $F_LocationText."
        foreach ($F_RuleDefinition in $Definition.Rules)
        {
            Add-Result -Type 'Rule' -Name $F_RuleDefinition.Name -Outcome 'WhatIf' -Detail "Would be created. $(Get-RuleSummaryText -Definition $Definition -RuleDefinition $F_RuleDefinition)" -ConsoleDetail 'Would be created.'
        }
        return
    }

    try
    {
        New-DlpCompliancePolicy @F_PolicyParams | Out-Null
        Add-Result -Type 'Policy' -Name $F_Name -Outcome 'Created' -Detail "Created in mode $Mode. Locations: $F_LocationText."
    }
    catch
    {
        Add-Result -Type 'Policy' -Name $F_Name -Outcome 'Failed' -Detail $_.Exception.Message
        return
    }

    foreach ($F_RuleDefinition in $Definition.Rules)
    {
        $F_Built = Get-RuleParameters -Definition $Definition -RuleDefinition $F_RuleDefinition -Reference $Reference -CopilotReference $CopilotReference
        $F_RuleParams = $F_Built.Params
        $F_Notes = $F_Built.Notes

        try
        {
            $F_RuleWarnings = @()
            New-DlpComplianceRule -Name $F_RuleDefinition.Name -Policy $F_Name @F_RuleParams -WarningAction SilentlyContinue -WarningVariable F_RuleWarnings | Out-Null
            Add-RuleWarnings -Warnings $F_RuleWarnings -AuditOnly (Test-AuditOnlyRule -Definition $Definition -RuleDefinition $F_RuleDefinition) -Notes $F_Notes
            $F_ConsoleText = $F_Notes -join ' '
            $F_Notes.Insert(0, (Get-RuleSummaryText -Definition $Definition -RuleDefinition $F_RuleDefinition))
            Add-Result -Type 'Rule' -Name $F_RuleDefinition.Name -Outcome 'Created' -Detail ($F_Notes -join ' ') -ConsoleDetail $F_ConsoleText
        }
        catch
        {
            Add-Result -Type 'Rule' -Name $F_RuleDefinition.Name -Outcome 'Failed' -Detail $_.Exception.Message
        }
    }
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
# --- Tenant name fallback ---
# Get-ConnectionInformation does not return an organisation name for Security & Compliance
# sessions, so take the tenant domain from an existing policy, then from the signed-in account.
$S_TenantNameSource = if ($S_TenantDisplayName) { 'reported by the session' } else { '' }
if (-not $S_TenantDisplayName)
{
    try
    {
        $S_Dn = "$(@(Get-DlpCompliancePolicy -ErrorAction Stop | Select-Object -First 1).DistinguishedName)"
        if ($S_Dn -match 'CN=Configuration,CN=([^,]+),')
        {
            $S_TenantDisplayName = $Matches[1]
            $S_TenantNameSource = "the tenant's own domain, read from an existing DLP policy"
        }
    }
    catch { }
}
if (-not $S_TenantDisplayName -and $S_ConnInfo -and "$($S_ConnInfo.UserPrincipalName)" -match '@(.+)$')
{
    $S_TenantDisplayName = $Matches[1]
    $S_TenantNameSource = 'the domain of the signed-in account'
}
if (-not $S_TenantDisplayName)
{
    $S_TenantDisplayName = 'Microsoft Purview'
    $S_TenantNameSource = 'tenant name not available; check the TenantId'
}
if (-not $S_TenantId) { $S_TenantId = 'Unknown' }
if (-not $S_Account) { $S_Account = 'Unknown' }

Write-Host ''
Write-Host 'Target tenant:' -ForegroundColor Cyan
Write-Host "  Tenant    : $S_TenantDisplayName ($S_TenantNameSource)" -ForegroundColor Cyan
Write-Host "  TenantId  : $S_TenantId" -ForegroundColor Cyan
Write-Host "  Account   : $S_Account" -ForegroundColor Cyan
if ("$S_Account" -match '@(.+)$' -and $Matches[1] -ne $S_TenantDisplayName -and $S_TenantDisplayName -ne 'Microsoft Purview')
{
    # Not an error: a tenant can hold several domains. Said out loud so it is not mistaken for the wrong tenant.
    Write-Host "  Note      : the account's domain is not the tenant domain shown above. That is normal when a" -ForegroundColor Yellow
    Write-Host '              tenant has more than one domain. The TenantId is what identifies the tenant.' -ForegroundColor Yellow
}
Write-Host "Policy set: $PolicySet  |  Regions: $($Region -join ', ')  |  License: $License  |  Mode: $Mode  |  Overwrite: $([bool]$Overwrite)" -ForegroundColor Cyan
if ($S_IsBusinessPremium)
{
    Write-Host 'Business Premium: Microsoft 365 policies are built without Teams, and device policies are skipped.' -ForegroundColor Yellow
}

# ---------------------------------------------------------------------------
# Confirm the tenant before anything is created or changed
# ---------------------------------------------------------------------------
# Asked on every run that can make changes, whether the session is new or was already open.
# The default is No, so an empty answer (including a non-interactive host) stops the run.
if (-not $WhatIfPreference)
{
    Write-Host ''
    $S_TenantAnswer = "$(Read-Host 'Create or change DLP policies in THIS tenant? [Y] Yes  [N] No  (Default: N)')".Trim()
    if ($S_TenantAnswer -notin @('Y', 'Yes'))
    {
        Write-Host 'Stopped. Nothing was changed.' -ForegroundColor Yellow
        return
    }
}

if ($Overwrite)
{
    $S_OverwriteModeText = if ($S_ModeSpecified) { "and set to mode $Mode" } else { 'with their on or test state left as it is' }
    Write-Warning "Overwrite is on: existing policies in scope are reset to the design (description and rules) $S_OverwriteModeText."
}

if ($Mode -eq 'Enable' -and -not $WhatIfPreference)
{
    $S_EnableText = if ($Overwrite) { 'Policies created by this run, and existing policies in scope, are turned ON and start enforcing.' } else { 'Policies created by this run are turned ON and start enforcing. Existing policies are skipped.' }
    Write-Warning "Mode is Enable. $S_EnableText"
    $S_Confirm = Read-Host 'Type YES to continue'
    if ($S_Confirm -cne 'YES')
    {
        Write-Host 'Stopped. Nothing was changed.' -ForegroundColor Yellow
        return
    }
}

# --- File paths (needed before the first change for the overwrite backup) ---
if (-not $ReportPath) { $ReportPath = (Get-Location).Path }

$S_Timestamp  = Get-Date -Format 'yyyyMMdd_HHmmss'
$S_FileBase   = if ($WhatIfPreference) { "New-PurviewDlpPolicies_WHATIF_$S_Timestamp" } else { "New-PurviewDlpPolicies_$S_Timestamp" }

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
    New-Item -ItemType Directory -Path $S_ReportFolder -Force -WhatIf:$false | Out-Null
}

$S_CsvFile    = Join-Path $S_ReportFolder "$S_FileBase.csv"
$S_HtmlFile   = Join-Path $S_ReportFolder "$S_FileBase.html"
$S_JsonFile   = Join-Path $S_ReportFolder "$S_FileBase.json"
$S_BeforeFile = Join-Path $S_ReportFolder "${S_FileBase}_Before.json"

# ---------------------------------------------------------------------------
# Validate before creating anything
# ---------------------------------------------------------------------------
$S_Definitions = @(Get-PolicyDefinitions | Where-Object { ($PolicySet -eq 'All' -or $_.Set -eq $PolicySet) -and ($Region -contains $_.Region) })

if ($S_Definitions.Count -eq 0)
{
    Write-Warning "No policies match -PolicySet $PolicySet and -Region $($Region -join ', ')."
    return
}

Write-Host 'Checking sensitive information type names against the tenant...' -ForegroundColor Cyan
$S_CheckedSitCount = Test-SensitiveInfoTypes -Definitions $S_Definitions
Write-Host "  All $S_CheckedSitCount names found" -ForegroundColor Green

$S_MissingDescriptions = @(
    foreach ($S_Definition in $S_Definitions)
    {
        if (-not $S_Descriptions.ContainsKey($S_Definition.Name)) { $S_Definition.Name }
        foreach ($S_RuleDefinition in $S_Definition.Rules)
        {
            if (-not $S_Descriptions.ContainsKey($S_RuleDefinition.Name)) { $S_RuleDefinition.Name }
        }
    }
)
if ($S_MissingDescriptions.Count -gt 0)
{
    throw "No description found for: $($S_MissingDescriptions -join '; ')"
}

Write-Host 'Reading reference settings from existing tenant objects...' -ForegroundColor Cyan
$S_Reference = Get-ReferenceSettings -RuleName $ReferenceRule
if ($S_Reference.Found) { Write-Host "  Reference rule     : $ReferenceRule" -ForegroundColor Green }

$S_CopilotReference = $null
if (@($S_Definitions | Where-Object { $_.Set -eq 'Copilot' }).Count -gt 0)
{
    $S_CopilotReference = Get-CopilotReference -PolicyName $CopilotReferencePolicy
    if ($S_CopilotReference) { Write-Host "  Copilot reference  : $CopilotReferencePolicy" -ForegroundColor Green }
}

# ---------------------------------------------------------------------------
# Overwrite backup: save what exists before the first change
# ---------------------------------------------------------------------------
$S_BeforeSaved = $false
if ($Overwrite -and -not $WhatIfPreference)
{
    Write-Host 'Saving existing policies and rules before overwrite...' -ForegroundColor Cyan
    $S_Before = @(
        foreach ($S_Definition in $S_Definitions)
        {
            $S_ExistingPolicy = Get-DlpCompliancePolicy -Identity $S_Definition.Name -ErrorAction SilentlyContinue
            if ($S_ExistingPolicy)
            {
                [pscustomobject]@{
                    Policy = $S_ExistingPolicy
                    Rules  = @(Get-DlpComplianceRule -Policy $S_Definition.Name)
                }
            }
        }
    )
    if ($S_Before.Count -gt 0)
    {
        $S_Before | ConvertTo-Json -Depth 20 | Out-File -FilePath $S_BeforeFile -Encoding UTF8
        $S_BeforeSaved = $true
        Write-Host "  Saved $($S_Before.Count) existing policies to $S_BeforeFile" -ForegroundColor Green
    }
}

# ---------------------------------------------------------------------------
# Create or overwrite policies and rules
# ---------------------------------------------------------------------------
Write-Host ''
Write-Host "Processing $($S_Definitions.Count) policies..." -ForegroundColor Cyan
$S_Counter = 0
foreach ($S_Definition in $S_Definitions)
{
    $S_Counter++
    Write-Host "[$S_Counter/$($S_Definitions.Count)] $($S_Definition.Name)..." -ForegroundColor Gray
    New-PolicyFromDefinition -Definition $S_Definition -Reference $S_Reference -CopilotReference $S_CopilotReference
}

# ---------------------------------------------------------------------------
# Stats
# ---------------------------------------------------------------------------
$S_CreatedPolicies = @($S_Results | Where-Object { $_.Type -eq 'Policy' -and $_.Outcome -eq 'Created' }).Count
$S_CreatedRules    = @($S_Results | Where-Object { $_.Type -eq 'Rule' -and $_.Outcome -eq 'Created' }).Count
$S_UpdatedPolicies = @($S_Results | Where-Object { $_.Type -eq 'Policy' -and $_.Outcome -eq 'Updated' }).Count
$S_UpdatedRules    = @($S_Results | Where-Object { $_.Type -eq 'Rule' -and $_.Outcome -eq 'Updated' }).Count
$S_LeftCount       = @($S_Results | Where-Object { $_.Outcome -eq 'Left' }).Count
$S_UnchangedCount  = @($S_Results | Where-Object { $_.Outcome -eq 'Unchanged' }).Count
$S_SkippedCount    = @($S_Results | Where-Object { $_.Outcome -eq 'Skipped' }).Count
$S_WhatIfCount     = @($S_Results | Where-Object { $_.Outcome -eq 'WhatIf' }).Count
$S_FailedCount     = @($S_Results | Where-Object { $_.Outcome -eq 'Failed' }).Count

# ---------------------------------------------------------------------------
# CSV change log
# ---------------------------------------------------------------------------
# The change log is written even under -WhatIf, so the planned changes can be reviewed.
$S_Results |
    Select-Object @{ Name = 'Tenant'; Expression = { $S_TenantDisplayName } }, @{ Name = 'TenantId'; Expression = { "$S_TenantId" } }, @{ Name = 'License'; Expression = { $License } }, @{ Name = 'Mode'; Expression = { $Mode } }, @{ Name = 'Overwrite'; Expression = { [bool]$Overwrite } }, Type, Name, Outcome, Detail |
    Export-Csv -Path $S_CsvFile -NoTypeInformation -Encoding UTF8 -WhatIf:$false

# ---------------------------------------------------------------------------
# JSON change log
# ---------------------------------------------------------------------------
[ordered]@{
    GeneratedAt = (Get-Date).ToString('o')
    Script      = $S_ScriptName
    RunBy       = $S_Account
    Tenant      = $S_TenantDisplayName
    TenantId    = "$S_TenantId"
    PolicySet   = $PolicySet
    Region      = @($Region)
    License     = $License
    Mode        = $Mode
    Overwrite   = [bool]$Overwrite
    WhatIf      = [bool]$WhatIfPreference
    Summary     = [ordered]@{
        PoliciesCreated = $S_CreatedPolicies
        RulesCreated    = $S_CreatedRules
        PoliciesUpdated = $S_UpdatedPolicies
        RulesUpdated    = $S_UpdatedRules
        Unchanged       = $S_UnchangedCount
        Left            = $S_LeftCount
        Skipped         = $S_SkippedCount
        WhatIf          = $S_WhatIfCount
        Failed          = $S_FailedCount
    }
    Results     = @($S_Results | Select-Object Type, Name, Outcome, Detail)
} | ConvertTo-Json -Depth 6 | Out-File -FilePath $S_JsonFile -Encoding UTF8 -WhatIf:$false

# ---------------------------------------------------------------------------
# HTML change log
# ---------------------------------------------------------------------------
$S_ReportDate = Get-Date -Format 'dd MMM yyyy HH:mm'

$S_ResultRows = ($S_Results | ForEach-Object {
    $S_BadgeClass = switch ("$($_.Outcome)")
    {
        'Created'   { 'on' }
        'Updated'   { 'on' }
        'Unchanged' { 'off' }
        'Failed'    { 'fail' }
        default     { 'test' }
    }
    $S_OutcomeText = [System.Net.WebUtility]::HtmlEncode("$($_.Outcome)")
    $S_DetailText  = if ([string]::IsNullOrWhiteSpace("$($_.Detail)")) { '<span class="muted">-</span>' } else { [System.Net.WebUtility]::HtmlEncode("$($_.Detail)") }
    "<tr data-outcome=`"$S_OutcomeText`"><td>$([System.Net.WebUtility]::HtmlEncode("$($_.Type)"))</td><td>$([System.Net.WebUtility]::HtmlEncode("$($_.Name)"))</td><td><span class=`"badge badge-$S_BadgeClass`">$S_OutcomeText</span></td><td class=`"wrap`">$S_DetailText</td></tr>"
}) -join "`n"
if (-not $S_ResultRows) { $S_ResultRows = '<tr><td colspan="4" class="muted">Nothing was processed.</td></tr>' }

$S_OutcomeOptions = (@($S_Results | ForEach-Object { "$($_.Outcome)" } | Sort-Object -Unique) | ForEach-Object {
    $S_OptionText = [System.Net.WebUtility]::HtmlEncode($_)
    "<option value=`"$S_OptionText`">$S_OptionText</option>"
}) -join "`n      "

$S_Banners = [System.Collections.Generic.List[string]]::new()
if ($WhatIfPreference)
{
    $S_Banners.Add('<div class="notice"><strong>Preview only (-WhatIf).</strong> Nothing was created or changed. The rows below show what a real run would do.</div>')
}
elseif ($Mode -eq 'Enable')
{
    $S_Banners.Add('<div class="notice"><strong>Mode is Enable.</strong> Policies created by this run are on and enforcing.</div>')
}
else
{
    $S_Banners.Add("<div class=`"notice`"><strong>Test mode.</strong> Policies created by this run are in mode $([System.Net.WebUtility]::HtmlEncode($Mode)) and are not enforced.</div>")
}
if ($S_FailedCount -gt 0)
{
    $S_Banners.Add("<div class=`"notice notice-warn`"><strong>$S_FailedCount item(s) failed.</strong> Filter the table by outcome Failed and read the detail column.</div>")
}
$S_BannerHtml = $S_Banners -join "`n"

$S_Html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Purview DLP Policy Change Log</title>
<style>
  * { margin: 0; padding: 0; box-sizing: border-box; }
  body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: #f0f2f5; color: #333; padding: 30px; }
  .header { background: linear-gradient(135deg, #1a1a2e, #16213e); color: #fff; padding: 30px 40px; border-radius: 12px; margin-bottom: 30px; }
  .header h1 { font-size: 1.6em; margin-bottom: 6px; }
  .header p { font-size: 0.9em; opacity: 0.8; line-height: 1.6; }
  .section-title { font-size: 1.15em; font-weight: 600; color: #1a1a2e; margin-bottom: 16px; padding-bottom: 8px; border-bottom: 2px solid #e0e0e0; }
  .notice { background:#fff3cd;border:1px solid #ffc107;border-radius:8px;padding:12px 20px;margin-bottom:20px;color:#856404;font-size:0.9em; }
  .notice-warn { background:#f8d7da;border-color:#f5c2c7;color:#721c24; }
  .summary-cards { display: flex; gap: 20px; margin-bottom: 30px; flex-wrap: wrap; }
  .card { background: #fff; border-radius: 10px; padding: 24px 30px; flex: 1; min-width: 140px; box-shadow: 0 2px 8px rgba(0,0,0,0.06); }
  .card .label { font-size: 0.85em; color: #777; text-transform: uppercase; letter-spacing: 0.5px; }
  .card .value { font-size: 2em; font-weight: 700; margin-top: 6px; }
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
  .wrap { max-width: 620px; white-space: normal; color: #444; }
  .muted { color: #aaa; }
  .badge { padding: 3px 10px; border-radius: 12px; font-size: 0.8em; font-weight: 600; display: inline-block; margin: 1px 0; }
  .badge-on   { background: #d4edda; color: #155724; }
  .badge-test { background: #fff3cd; color: #856404; }
  .badge-off  { background: #e2e3e5; color: #495057; }
  .badge-fail { background: #f8d7da; color: #721c24; }
  .footer { text-align: center; font-size: 0.8em; color: #999; margin-top: 20px; }
</style>
</head>
<body>

<div class="header">
  <h1>Purview DLP Policy Change Log</h1>
  <p>
    Tenant: $([System.Net.WebUtility]::HtmlEncode($S_TenantDisplayName)) ($([System.Net.WebUtility]::HtmlEncode("$S_TenantId"))) &nbsp;|&nbsp; Generated: $S_ReportDate &nbsp;|&nbsp; Run by: $([System.Net.WebUtility]::HtmlEncode($S_Account))<br>
    Policy set: $([System.Net.WebUtility]::HtmlEncode($PolicySet)) &nbsp;|&nbsp; Regions: $([System.Net.WebUtility]::HtmlEncode(($Region -join ', '))) &nbsp;|&nbsp; License: $([System.Net.WebUtility]::HtmlEncode($License)) &nbsp;|&nbsp; Mode: $([System.Net.WebUtility]::HtmlEncode($Mode)) &nbsp;|&nbsp; Overwrite: $([bool]$Overwrite) &nbsp;|&nbsp; WhatIf: $([bool]$WhatIfPreference)
  </p>
</div>

$S_BannerHtml

<div class="section-title">Overview</div>
<div class="summary-cards">
  <div class="card"><div class="label">Policies Created</div><div class="value" style="color:#27ae60;">$S_CreatedPolicies</div></div>
  <div class="card"><div class="label">Rules Created</div><div class="value" style="color:#27ae60;">$S_CreatedRules</div></div>
  <div class="card"><div class="label">Updated</div><div class="value" style="color:#1a1a2e;">$($S_UpdatedPolicies + $S_UpdatedRules)</div></div>
  <div class="card"><div class="label">Unchanged</div><div class="value" style="color:#6c757d;">$S_UnchangedCount</div></div>
  <div class="card"><div class="label">Skipped / Left</div><div class="value" style="color:#e67e22;">$($S_SkippedCount + $S_LeftCount)</div></div>
  <div class="card"><div class="label">WhatIf</div><div class="value" style="color:#e67e22;">$S_WhatIfCount</div></div>
  <div class="card"><div class="label">Failed</div><div class="value" style="color:$(if ($S_FailedCount -gt 0) { '#c0392b' } else { '#27ae60' });">$S_FailedCount</div></div>
</div>

<div class="table-section">
  <h2>Policies and rules processed</h2>
  <div class="table-controls">
    <input type="text" id="resSearch" placeholder="Search policy / rule / detail..." onkeyup="filterRows()" />
    <select id="outcomeFilter" onchange="filterRows()">
      <option value="all">All outcomes</option>
      $S_OutcomeOptions
    </select>
    <span class="count-label" id="resCount">$($S_Results.Count) items</span>
  </div>
  <table id="resTable">
    <thead><tr>
      <th onclick="sortTable(0)">Type &#x25B2;&#x25BC;</th>
      <th onclick="sortTable(1)">Name &#x25B2;&#x25BC;</th>
      <th onclick="sortTable(2)">Outcome &#x25B2;&#x25BC;</th>
      <th>Detail</th>
    </tr></thead>
    <tbody id="resBody">
$S_ResultRows
    </tbody>
  </table>
</div>

<div class="footer">Generated by $([System.Net.WebUtility]::HtmlEncode($S_ScriptName)) &nbsp;|&nbsp; $S_ReportDate</div>

<script>
function filterRows() {
  var search = document.getElementById('resSearch').value.toLowerCase();
  var outcome = document.getElementById('outcomeFilter').value;
  var rows = document.querySelectorAll('#resBody tr');
  var visible = 0;
  rows.forEach(function(r) {
    var matchSearch = !search || r.textContent.toLowerCase().indexOf(search) > -1;
    var matchOutcome = outcome === 'all' || (r.getAttribute('data-outcome') || '') === outcome;
    if (matchSearch && matchOutcome) { r.classList.remove('hidden-row'); visible++; }
    else { r.classList.add('hidden-row'); }
  });
  document.getElementById('resCount').textContent = 'Showing ' + visible + ' of ' + rows.length + ' items';
}

var sortDir = {};
function sortTable(col) {
  var tbody = document.getElementById('resBody');
  var rows = Array.from(tbody.querySelectorAll('tr'));
  var dir = sortDir[col] === 'asc' ? 'desc' : 'asc';
  sortDir[col] = dir;
  rows.sort(function(a, b) {
    var ta = a.cells[col] ? a.cells[col].textContent.trim() : '';
    var tb = b.cells[col] ? b.cells[col].textContent.trim() : '';
    return dir === 'asc' ? ta.localeCompare(tb) : tb.localeCompare(ta);
  });
  rows.forEach(function(r) { tbody.appendChild(r); });
}
</script>
</body>
</html>
"@

$S_Html | Out-File -FilePath $S_HtmlFile -Encoding UTF8 -WhatIf:$false

# ---------------------------------------------------------------------------
# Summary
# ---------------------------------------------------------------------------
# The console table stays short: rule descriptions are left to the change log files, and
# rows that share a console group (the skipped device policies) are shown as one line.
$S_ShownGroups = @{}
$S_ConsoleRows = @(
    foreach ($S_Result in $S_Results)
    {
        if ($S_Result.ConsoleGroup)
        {
            if ($S_ShownGroups.ContainsKey($S_Result.ConsoleGroup)) { continue }
            $S_ShownGroups[$S_Result.ConsoleGroup] = $true
            $S_GroupCount = @($S_Results | Where-Object { $_.ConsoleGroup -eq $S_Result.ConsoleGroup }).Count
            [pscustomobject]@{
                Type    = $S_Result.Type
                Name    = if ($S_GroupCount -gt 1) { "$S_GroupCount device policies (-DEV-)" } else { $S_Result.Name }
                Outcome = $S_Result.Outcome
                Detail  = $S_Result.Detail
            }
            continue
        }

        [pscustomobject]@{
            Type    = $S_Result.Type
            Name    = $S_Result.Name
            Outcome = $S_Result.Outcome
            Detail  = $S_Result.ConsoleDetail
        }
    }
)
$S_ConsoleRows | Format-Table -AutoSize -Wrap
Write-Host 'What each rule detects and does is in the HTML, CSV and JSON change log.' -ForegroundColor DarkGray
Write-Host ''

Write-Host 'Run complete.' -ForegroundColor Green
Write-Host "  HTML : $S_HtmlFile"
Write-Host "  CSV  : $S_CsvFile"
Write-Host "  JSON : $S_JsonFile"
if ($S_BeforeSaved) { Write-Host "  Before overwrite : $S_BeforeFile" }
Write-Host ''
Write-Host 'Summary:' -ForegroundColor Cyan
Write-Host "  Policies created   : $S_CreatedPolicies"
Write-Host "  Rules created      : $S_CreatedRules"
if ($Overwrite)
{
    Write-Host "  Policies updated   : $S_UpdatedPolicies"
    Write-Host "  Rules updated      : $S_UpdatedRules"
    Write-Host "  Unchanged          : $S_UnchangedCount (already match the design)"
    if ($S_LeftCount -gt 0) { Write-Host "  Rules left alone   : $S_LeftCount (not in the design)" -ForegroundColor Yellow }
}
Write-Host "  Skipped            : $S_SkippedCount"
if ($S_WhatIfCount -gt 0) { Write-Host "  WhatIf (not made)  : $S_WhatIfCount" -ForegroundColor Yellow }
if ($S_FailedCount -gt 0) { Write-Host "  Failed             : $S_FailedCount" -ForegroundColor Yellow }
Write-Host ''
if ($WhatIfPreference)
{
    Write-Host 'WhatIf: nothing was changed.' -ForegroundColor Cyan
}
elseif ($Mode -eq 'Enable')
{
    Write-Host 'Policies created by this run are ON and enforcing.' -ForegroundColor Yellow
    if ($Overwrite) { Write-Host 'Existing policies in scope were also set to ON.' -ForegroundColor Yellow }
}
else
{
    Write-Host "Policies created by this run are in mode $Mode and are not enforced." -ForegroundColor Cyan
    if ($Overwrite -and -not $S_ModeSpecified) { Write-Host 'Existing policies kept their on or test state.' -ForegroundColor Cyan }
    elseif ($Overwrite) { Write-Host "Existing policies in scope were set to mode $Mode." -ForegroundColor Yellow }
}
Write-Host 'Next: run ReportPurviewDlpConfiguration_prod.ps1 and review the export.'
