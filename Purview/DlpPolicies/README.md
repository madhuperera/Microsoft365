# Purview DLP policies

`New-PurviewDlpPolicies` creates a recommended baseline of Microsoft Purview Data Loss Prevention (DLP) policies and rules. The design is defined in the script itself, so every tenant it runs against gets the same policy names, rules and descriptions.

> **Provided as-is, without warranty.** This script writes to the tenant. Read it, run it with `-WhatIf` first, and confirm the target tenant before making changes.

## Contents

- [Production and development copies](#production-and-development-copies)
- [Quick start](#quick-start)
- [How the policies are organised](#how-the-policies-are-organised)
- [Regions](#regions)
- [What each policy does](#what-each-policy-does)
- [Sensitive information types and confidence](#sensitive-information-types-and-confidence)
- [Licence: E5 or Business Premium](#licence-e5-or-business-premium)
- [Parameters](#parameters)
- [Safety](#safety)
- [Overwrite mode](#overwrite-mode)
- [Settings copied from the tenant](#settings-copied-from-the-tenant)
- [Output files](#output-files)
- [Requirements](#requirements)
- [Known limits](#known-limits)
- [Promoting dev to prod](#promoting-dev-to-prod)

## Production and development copies

| File | Use |
|------|-----|
| [`New-PurviewDlpPolicies_prod.ps1`](New-PurviewDlpPolicies_prod.ps1) | The released script, validated on a Microsoft 365 E5 tenant. Use this one for real work. |
| [`New-PurviewDlpPolicies_dev.ps1`](New-PurviewDlpPolicies_dev.ps1) | The working copy where new features are built and tested. Do not use it against a production tenant. |

The two copies currently differ. Sections below are marked **(dev only)** where they describe something the production script does not have yet.

| | `_prod` | `_dev` |
|---|---|---|
| `-Region` | Optional. Defaults to `GL`, `NZ`, `AU` | Required. No default |
| Regions available | `GL`, `NZ`, `AU` | `GL`, `NZ`, `AU`, `US` |
| `-License` switch | Not available; always builds for E5 | Required. `E5` or `BusinessPremium` |
| Policies in total | 13 | 17 |
| Tested against a tenant | Yes, Microsoft 365 E5 | Partly. On an E5 developer tenant: the `M365` set for `GL` and `US` was created, and overwrite mode reported it unchanged. The rest is tested against stubbed cmdlets only |

The [changelog](New-PurviewDlpPolicies-CHANGELOG.md) lists the dev-only changes and what must be checked in a tenant before they are promoted.

## Quick start

```powershell
# 1. Preview. Nothing is changed, and the change log is still written.
.\New-PurviewDlpPolicies_prod.ps1 -PolicySet All -Region GL, NZ -WhatIf

# 2. Create the Microsoft 365 policies for global and New Zealand categories, in test mode
.\New-PurviewDlpPolicies_prod.ps1 -PolicySet M365 -Region GL, NZ

# 3. Review what now exists in the tenant
..\..\Reports\ReportPurviewDlpConfiguration_prod.ps1
```

Development copy examples **(dev only)**:

```powershell
# United States tenant on Microsoft 365 E5
.\New-PurviewDlpPolicies_dev.ps1 -PolicySet All -Region GL, US -License E5 -WhatIf

# United States tenant on Microsoft 365 Business Premium
.\New-PurviewDlpPolicies_dev.ps1 -PolicySet All -Region GL, US -License BusinessPremium -WhatIf
```

Policies are created in test mode. Review the matches in the Purview portal, tune if needed, then turn them on with `-Overwrite -Mode Enable` or in the portal.

## How the policies are organised

Two switches decide what is built. A policy is created only when it matches both.

| Switch | Chooses | Values |
|--------|---------|--------|
| `-PolicySet` | Where the policy applies | `M365`, `Devices`, `Copilot`, `All` |
| `-Region` | Which data categories | `GL`, `NZ`, `AU`, and `US` (dev only) |

Policy sets:

| Policy set | Location | Needs |
|------------|----------|-------|
| `M365` | Exchange email, SharePoint, OneDrive, Teams chat and channel messages | See [licence](#licence-e5-or-business-premium) for Teams |
| `Devices` | Managed Windows and macOS devices (Endpoint DLP) | Devices onboarded to Purview; E5 or the Purview Suite add-on |
| `Copilot` | Prompts typed into Microsoft 365 Copilot, Copilot Chat and Copilot Cowork | The Microsoft default Copilot DLP policy in the tenant |

Naming:

| Object | Pattern | Example |
|--------|---------|---------|
| Microsoft 365 policy | `DLP-<Region>-<Category>-01` | `DLP-NZ-Financial-01` |
| Device policy | `DLP-<Region>-<Category>-DEV-01` | `DLP-NZ-Financial-DEV-01` |
| Copilot policy | `DLP-CPL-Prompts-01` | |
| Rule | `<Policy>-R<n>-<Purpose>` | `DLP-NZ-Financial-01-R3-M365-HighVolume` |

No organisation name appears in any policy name, rule name or description.

## Regions

`GL` means global: data that is sensitive in every country. Run it alongside a country region in most tenants, for example `-Region GL, NZ`.

| Region | Policies (Microsoft 365 and device) | What they detect |
|--------|-------------------------------------|------------------|
| `GL` | `DLP-GL-Credentials-01`, `DLP-GL-Credentials-DEV-01` | Passwords, access keys, tokens, client secrets, connection strings |
| `GL` | `DLP-GL-PaymentCard-01`, `DLP-GL-PaymentCard-DEV-01` | Credit card and EU debit card numbers |
| `GL` | `DLP-CPL-Prompts-01` (the `Copilot` policy set) | Credentials, EU debit card numbers and NZ driver licence numbers in Copilot prompts |
| `NZ` | `DLP-NZ-Financial-01`, `DLP-NZ-Financial-DEV-01` | NZ bank account numbers, IRD numbers, IBANs |
| `NZ` | `DLP-NZ-Personal-01`, `DLP-NZ-Personal-DEV-01` | NZ driver licence, NHI and social welfare numbers |
| `AU` | `DLP-AU-Financial-01`, `DLP-AU-Financial-DEV-01` | Australian bank account numbers, tax file numbers |
| `AU` | `DLP-AU-Personal-01`, `DLP-AU-Personal-DEV-01` | Australian driver's licence, passport and Medicare numbers |
| `US` (dev only) | `DLP-US-Financial-01`, `DLP-US-Financial-DEV-01` | US bank account numbers, ABA routing numbers, ITINs |
| `US` (dev only) | `DLP-US-Personal-01`, `DLP-US-Personal-DEV-01` | US Social Security numbers, driver's license numbers, passport numbers |

So `-Region GL` on its own gives five policies with `-PolicySet All`: two for credentials, two for payment cards, and the Copilot prompt policy.

The Copilot policy belongs to `GL`, so it is only built when `GL` is in `-Region` and the policy set is `Copilot` or `All`. Its list of types is fixed and does not change with the other regions selected.

## What each policy does

Two principles run through the whole design:

- **Every block can be overridden.** Any rule that blocks sharing or a device activity lets the user override it with a business justification. The one exception is the Copilot prompt policy, where no override exists.
- **Start permissive, tighten later.** Policies are created in test mode. Once the results have been reviewed, an organisation can make any rule stricter.

"Externally" means shared with people outside the organisation. "Tip" means a policy tip shown to the user, with no block.

### Microsoft 365 policies

| Policy | Rule | Trigger | What happens | Severity | Admin alert |
|--------|------|---------|--------------|----------|-------------|
| `DLP-GL-Credentials-01` | `R1-M365-Internal` | 1 or more, shared internally | Tip | Medium | Yes |
| | `R2-M365-External` | 1 or more, shared externally | Blocked, override with justification | High | Yes |
| `DLP-GL-PaymentCard-01` | `R1-M365-Internal` | 1 or more, shared internally | Tip | Low | No |
| | `R2-M365-External` | 1 or more, shared externally | Blocked, override with justification | High | Yes |
| `DLP-NZ-Financial-01`, `DLP-AU-Financial-01` | `R1-M365-BankAccountOnly` | 1 to 9 bank account numbers with no tax number, shared externally | Audited silently. No tip, no block | Low | No |
| | `R2-M365-LowVolume` | 1 to 9 tax numbers (or IBANs, NZ only), or a bank account together with a tax number, shared externally | Tip | Low | No |
| | `R3-M365-HighVolume` | 10 or more of any of them, shared externally | Blocked, override with justification | High | Yes |
| `DLP-NZ-Personal-01`, `DLP-AU-Personal-01` | `R1-M365-LowVolume` | 1 to 9, shared externally | Tip | Low | No |
| | `R2-M365-HighVolume` | 10 or more, shared externally | Blocked, override with justification | High | Yes |
| `DLP-US-Financial-01`, `DLP-US-Personal-01` (dev only) | `R1-M365-Internal` | 1 or more, shared internally | Tip | Low | No |
| | `R2-M365-External` | 1 or more, shared externally | Blocked, override with justification | High | Yes |

Bank account numbers on their own are only audited in the NZ and AU policies because they appear on every supplier invoice.

The US policies use the strictest pattern in the script, the same one as credentials and payment cards: a block with override from a single match. Expect more matches than the NZ and AU policies produce, particularly for bank account and ABA routing numbers.

Other settings on every Microsoft 365 rule: the block applies per user (`BlockAccessScope PerUser`), the matching email is not attached to the user notification, and later rules still run (`StopPolicyProcessing` is off).

### Device policies

Device rules act on what a user does with a file that contains the data. "Restricted" means blocked with override.

| Activity | Audit set | Upload-only set | Restrict set |
|----------|-----------|-----------------|--------------|
| Upload to restricted cloud services | Audit | Restricted | Restricted |
| Copy to USB or other removable media | Audit | Audit | Restricted |
| Copy to a network share | Audit | Audit | Restricted |
| Transfer by Bluetooth | Audit | Audit | Restricted |
| Copy over Remote Desktop | Audit | Audit | Restricted |
| Paste into a browser | Audit | Audit | Audit |
| Copy to clipboard | Audit | Audit | Audit |
| Print | Audit | Audit | Audit |

| Policy | Rule | Trigger | Activity set | Severity | Admin alert |
|--------|------|---------|--------------|----------|-------------|
| `DLP-GL-Credentials-DEV-01` | `R1-Devices` | 1 or more | Upload-only | High | Yes |
| `DLP-GL-PaymentCard-DEV-01` | `R1-Devices` | 1 or more | Restrict | High | Yes |
| `DLP-NZ-*-DEV-01`, `DLP-AU-*-DEV-01` | `R1-Devices-LowVolume` | 1 to 9 | Audit | Low | No |
| | `R2-Devices-HighVolume` | 10 or more | Restrict | High | Yes |
| `DLP-US-*-DEV-01` (dev only) | `R1-Devices` | 1 or more | Restrict | High | Yes |

### Copilot policy

| Policy | Rule | Trigger | What happens | Severity | Admin alert |
|--------|------|---------|--------------|----------|-------------|
| `DLP-CPL-Prompts-01` | `R1-BlockSensitivePrompts` | A prompt containing credentials, an EU debit card number or an NZ driver licence number | Copilot does not respond, and the prompt is not used for internal or web search. No override | Medium | Yes |

This policy extends the Microsoft default Copilot DLP policy and only lists types that policy did not cover when the script was written. It contains no US types. In a US tenant, compare it with the default policy and add what is missing.

## Sensitive information types and confidence

Only Microsoft built-in sensitive information types are used. Before anything is created, the script checks that every type name it needs exists in the tenant, and stops if one does not.

A rule only counts a match at or above a confidence level: High, Medium or Low. A level also matches every level above it, so Low matches everything. The default is High.

The development copy sends the level by name. The production copy still sends the older numeric form (85 for High), which works but makes the service print a deprecation warning for every rule.

| Region | Type | Confidence level |
|--------|------|--------------------|
| `GL` | All Credential Types | High |
| `GL` | Credit Card Number | High |
| `GL` | EU Debit Card Number | High |
| `NZ` | New Zealand Bank Account Number | High |
| `NZ` | New Zealand Inland Revenue Number | High |
| `NZ` | International Banking Account Number (IBAN) | High |
| `NZ` | New Zealand Driver License Number | High |
| `NZ` | New Zealand Ministry of Health Number | High |
| `NZ` | New Zealand Social Welfare Number | High |
| `AU` | Australia Bank Account Number | High |
| `AU` | Australia Tax File Number | High |
| `AU` | Australia Driver's License Number | High |
| `AU` | Australia Passport Number | High |
| `AU` | Australia Medical Account Number | High |
| `US` (dev only) | U.S. Social Security Number (SSN) | Low |
| `US` (dev only) | U.S. Individual Taxpayer Identification Number (ITIN) | Medium |
| `US` (dev only) | U.S. Bank Account Number | Medium |
| `US` (dev only) | ABA Routing Number | Medium |
| `US` (dev only) | U.S. Driver's License Number | Medium |
| `US` (dev only) | U.S. / U.K. Passport Number | Medium |

Why the US types are lower **(dev only)**:

- **Social Security number, Low.** Microsoft's definition only detects numbers issued since 2011 at low confidence. An organisation holds both older and newer numbers, so the rule accepts all three levels. A keyword such as "SSN" is still required nearby.
- **ITIN, Medium.** High confidence finds formatted numbers only. Medium also finds unformatted ones with a keyword.
- **Bank account, ABA routing, driver's license, Medium.** These types have no high confidence pattern, so a rule set to High would never match.
- **Passport, Medium.** High confidence also needs "date of issue" or "date of expiry" nearby.

The per-type values live in `$S_SitConfidenceLevel` near the top of the dev script.

## Licence: E5 or Business Premium

**(dev only)** `-License` tells the script what the tenant's licence supports. It is required and has no default, because the script does not detect the licence and a wrong guess would build Teams and device policies in a tenant that is not licensed for them.

| Capability | `-License E5` | `-License BusinessPremium` |
|------------|---------------|----------------------------|
| Exchange, SharePoint, OneDrive locations | Built | Built |
| Teams chat and channel messages location | Built | Left out of every Microsoft 365 policy |
| Device policies (Endpoint DLP) | Built | Skipped. Each one appears as `Skipped` in the change log |
| Copilot prompt policy | Built | Built |
| Admin alert on every match | Set | Set |
| Policy descriptions | Mention Teams, and alerts in Defender XDR | No Teams; alerts in the Microsoft Purview portal |

Use `-License E5` for Microsoft 365 E5, and for a Business Premium tenant that has the Microsoft Purview Suite add-on, because the add-on brings Teams DLP and Endpoint DLP.

The split follows the Microsoft Purview service description: DLP for Exchange, SharePoint and OneDrive is included in Business Premium; DLP for Teams and Endpoint DLP need E5 or the Purview Suite. Alerts on every match are available on every DLP licence, while alerts based on a threshold need E5, and the script only uses the first kind.

## Parameters

| Parameter | Values | Default | Purpose |
|-----------|--------|---------|---------|
| `-PolicySet` | `M365`, `Devices`, `Copilot`, `All` | `M365` | Which locations to build policies for |
| `-Region` | `GL`, `NZ`, `AU`, `US` (dev only). One or more | prod: all three. dev: none, required | Which data categories to build |
| `-License` (dev only) | `E5`, `BusinessPremium` | none, required | What the tenant's licence supports |
| `-Mode` | `TestWithoutNotifications`, `TestWithNotifications`, `Enable` | `TestWithoutNotifications` | Mode of the policies this run creates. `TestWithNotifications` also shows policy tips. `Enable` enforces |
| `-Overwrite` | switch | off | Reset existing policies in scope to the design instead of skipping them |
| `-ReferenceRule` | rule name | `DLP-GL-Credentials-01-R1-M365-Internal` | A portal-built rule to copy alert and notification settings from |
| `-CopilotReferencePolicy` | policy name | `Default DLP policy - Protect sensitive M365 Copilot interactions` | The Microsoft default Copilot DLP policy to copy the location and action from |
| `-ReportPath` | folder or file path | current directory | Where the change log is written |
| `-WhatIf` | switch | off | Show what would happen. Nothing is changed |

## Safety

- **Tenant confirmation.** After connecting, the script shows the tenant, tenant ID and signed-in account, and stops unless you answer Yes to "Create or change DLP policies in THIS tenant?". The default is No. It asks on every run that can make changes, whether the session is new or was already open. It does not ask under `-WhatIf`.
- **Existing session.** If a Security & Compliance session is already open, the script shows the account and tenant ID first and offers to disconnect and reconnect.
- **Test mode by default.** Policies are created in `TestWithoutNotifications` unless `-Mode` says otherwise. `-Mode Enable` asks you to type `YES`.
- **Existing policies are left alone.** A policy that already exists is skipped, with its rules, unless `-Overwrite` is given.
- **Checks before changes.** Sensitive information type names and descriptions are validated before the first policy is created.
- **`-WhatIf`.** Shows what would be created or changed, and still writes the change log, with the prefix `New-PurviewDlpPolicies_WHATIF_`.

### What you see in the console

- **The tenant block.** The tenant name is the tenant's own domain, and the line says where it was read from. If the signed-in account uses a different domain, a note says so. That is normal in a tenant with more than one domain; the tenant ID is what identifies the tenant.
- **The result table (dev only).** It lists type, name and outcome. Detail is shown for policies, skips, failures, updates and service warnings. What each rule detects and does is in the change log files. Device policies skipped for the licence appear as one line.
- **"Rule contains no actions".** The service prints this warning for a rule that only records matches, such as the `BankAccountOnly` rules. It is expected and means the rule is audit-only. The production copy shows it; the development copy hides it for audit-only rules and shows it for any other rule.

## Overwrite mode

`-Overwrite` brings existing policies in scope back to the design.

- Each existing policy and rule is compared with the design first. Only what differs is changed. The rest is listed as `Unchanged`.
- A rule missing from an existing policy is created.
- Nothing is removed. A rule that is not in the design is left alone and listed as `Left`.
- Policy locations are not changed. For example, switching an existing policy from E5 to Business Premium does not remove its Teams location.
- The mode (on or test) of an existing policy only changes when `-Mode` is typed on the command line.
- Before the first change, the existing policies and rules are saved to a `_Before.json` file. Read it back with `ConvertFrom-Json -AsHashtable` (PowerShell 7). Plain `ConvertFrom-Json` fails on it, because the service returns some values with keys that differ only in letter case.
- Group names and the order of sensitive information types are ignored in the comparison.

Run `-Overwrite -WhatIf` first to see what would change.

## Settings copied from the tenant

Some settings are not fully documented by Microsoft, so the script copies them from objects that already exist in the tenant instead of guessing.

- **Alert and user notification settings** come from the rule named in `-ReferenceRule`, which should be a rule built in the portal with "Send an alert to admins" and user notifications turned on. If that rule does not exist, the script uses the standard values: an alert on every match, and a notification to the person who last modified the content.
- **The Copilot location and action** come from the Microsoft default Copilot DLP policy named in `-CopilotReferencePolicy`. If it is not found, the Copilot policy is skipped and must be built in the portal.

## Output files

Every run writes a change log in three formats, with one line per policy and rule processed:

| File | Content |
|------|---------|
| `New-PurviewDlpPolicies_<timestamp>.html` | Summary cards and a searchable, sortable table, filterable by outcome. Same layout as the reports in `Reports/`. |
| `New-PurviewDlpPolicies_<timestamp>.csv` | The same lines, with the tenant, mode and overwrite setting on each. The dev copy adds a `License` column. |
| `New-PurviewDlpPolicies_<timestamp>.json` | Run details, summary counts and the same lines. |
| `New-PurviewDlpPolicies_<timestamp>_Before.json` | Overwrite runs only: the existing policies and rules, saved before the first change. |

Outcomes in the change log:

| Outcome | Meaning |
|---------|---------|
| `Created` | The policy or rule was created |
| `Updated` | Overwrite changed it; the detail lists which settings |
| `Unchanged` | Overwrite found it already matches the design |
| `Left` | A rule that is not in the design, left alone |
| `Skipped` | Not built: it already exists, the licence does not include it, or the Copilot reference policy is missing |
| `WhatIf` | What a real run would do |
| `Failed` | The service refused it; the detail holds the error |

Files are written to the directory the script is called from, not the folder it is stored in. `-ReportPath` accepts a folder, or a file path whose name is then used for all the files.

These files contain the tenant name, tenant ID, the signed-in account and policy settings. `.gitignore` excludes the default file names, but not a custom name given with `-ReportPath`, so point `-ReportPath` outside this repository.

## Requirements

- The `ExchangeOnlineManagement` PowerShell module. The script connects with `Connect-IPPSSession`.
- The Compliance Administrator role.
- For the `Devices` set: devices onboarded to Microsoft Purview, and a licence that includes Endpoint DLP.
- For the `Copilot` set: the Microsoft default Copilot DLP policy must exist in the tenant.

## Known limits

- **Device activity names** (`EndpointDlpRestrictions`) are accepted by the service but are not fully documented by Microsoft. Check one device rule in the portal the first time the `Devices` set is built in a tenant.
- **Upload to restricted cloud services** only takes effect once service domains are configured in the Endpoint DLP settings.
- **The default Copilot policy can change.** Compare the Copilot rule's list of types with the default policy in the tenant before relying on it.
- **Business Premium is not yet tested (dev only).** It is not confirmed whether `All Credential Types` is available there, or whether the default Copilot policy exists to copy from.
- **The US set is not yet tested (dev only).** Review the match volume in test mode before turning it on.
- **The licence is not detected.** `-License` is taken at its word. Building Teams or device policies in a tenant without the licence may be refused by the service or may create policies that never apply.

## Promoting dev to prod

Once the development copy has been tested in a tenant, promote it with [`Reports/_PromoteReport.ps1`](../../Reports/_PromoteReport.ps1). It retires the current `_prod` to the next frozen `_vN` snapshot and copies `_dev` over `_prod`.

```powershell
# Preview
..\..\Reports\_PromoteReport.ps1 -ReportName New-PurviewDlpPolicies -Path . -WhatIf

# Promote
..\..\Reports\_PromoteReport.ps1 -ReportName New-PurviewDlpPolicies -Path .
```

Then move the promoted items in the [changelog](New-PurviewDlpPolicies-CHANGELOG.md) out of "In development", and remove the **(dev only)** markers in this file.
