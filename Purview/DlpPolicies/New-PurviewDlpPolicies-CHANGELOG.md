# Changelog — New-PurviewDlpPolicies

Changes to the production script
[`New-PurviewDlpPolicies_prod.ps1`](New-PurviewDlpPolicies_prod.ps1). New work is done in
[`New-PurviewDlpPolicies_dev.ps1`](New-PurviewDlpPolicies_dev.ps1) and promoted with
[`_PromoteReport.ps1`](../../Reports/_PromoteReport.ps1). Older revisions are kept as frozen
reference copies (`_v1`, `_v2`, …) alongside the production script.

---

## [Unreleased]

### In development (`New-PurviewDlpPolicies_dev.ps1` only, not yet promoted)

None of the items below has been run against a tenant. They have only been tested against
stubbed cmdlets.

- **`-Region` is required.** It no longer defaults to every region. This is a breaking
  change for anything that calls the script without `-Region`. `-License` is required too.
- **United States policy set (`-Region US`).** Four policies:
  `DLP-US-Financial-01` and `DLP-US-Financial-DEV-01` (bank account number, ABA routing
  number, ITIN), and `DLP-US-Personal-01` and `DLP-US-Personal-DEV-01` (Social Security
  number, driver's license number, passport number). They use the strictest pattern in the
  script, the one the credentials and payment card policies use: a policy tip when shared
  internally, and a block with override and business justification from a single match
  when shared externally. Device policies restrict from a single match.
- **Confidence is sent as a level, per sensitive information type.** Rules now send
  `confidencelevel` (High, Medium or Low) instead of the numeric `minconfidence` and
  `maxconfidence`, which the service reports as deprecated with a warning on every rule.
  The default stays High. The US types use lower levels because their definitions need
  it: Social Security number Low, so that numbers issued since 2011 are detected as well
  as older ones; ITIN, bank account, ABA routing, driver's license and passport Medium.
  Overwrite mode compares by level and reads either form, so a rule created with the
  numeric form (85) still compares equal to High and is not reported as changed.
- **`-License E5 | BusinessPremium`, required, no default.** `BusinessPremium` builds the
  Microsoft 365 policies without the Teams location, skips the device policies with a
  `Skipped` line in the change log, and rewords the descriptions (no Teams; alerts in the
  Microsoft Purview portal instead of Defender XDR). The Copilot prompt policy is built for
  both. Use `E5` for a Business Premium tenant that has the Microsoft Purview Suite add-on.
- **Sensitive information type check is scoped.** Only the types used by the selected
  policies are checked against the tenant, instead of every type in the script.
- **Change log files carry the licence.** New `License` column in the CSV (after `TenantId`),
  `License` in the JSON, and in the HTML header.
- **`-WhatIf` lists every rule.** The preview used to show one line per policy with a rule
  count. It now adds a line per rule saying what it detects (types, counts and minimum
  confidence), the sharing scope, the action, the severity and whether an admin alert is
  raised. The policy line also names the locations.
- **Real runs carry the same detail.** A created rule used to have an empty detail in the
  change log. Created policies and rules now carry the same description as the preview,
  so the HTML, CSV and JSON from a real run document what was built.
- **Clearer reason when the Copilot policy is skipped.** The change log now says whether
  the reference policy was not found, has no rule, or has a location or action that could
  not be read.
- **The change log records which copy ran.** The HTML footer and a new `Script` value in
  the JSON hold the file name the script was run as (`_dev`, `_prod` or a frozen `_vN`).

### Verified in a tenant

- Microsoft 365 developer (E5) tenant: the six US type names and `All Credential Types`
  exist. `-PolicySet M365 -Region GL -License E5` created two policies and four rules in
  test mode, including the Teams location. This run used the numeric confidence form.
- Same tenant: `-PolicySet M365 -Region US -License E5` created two policies and four
  rules in test mode using `confidencelevel` (Low for Social Security number, Medium for
  the other US types). The service accepted it and printed no deprecation warning.

- Same tenant: `-PolicySet M365 -Region GL, US -License E5 -Overwrite` reported all four
  policies and eight rules as `Unchanged`. The backup shows the service stores both forms
  on every rule: the level (`High`, `Medium`, `Low`) and a number (85, 75, and 55 for Low).
  So rules created with the numeric form and rules created with the level form both
  compare equal to the design. Stored locations, sharing scope, block, override, severity
  and alert settings all match the design.

### To verify in a tenant before promoting

- Overwrite when something really differs: change a rule in the portal, then confirm
  `-Overwrite -WhatIf` names the changed setting and `-Overwrite` resets it.
- The device policies, the NZ and AU sets, and `-License BusinessPremium`.

- Business Premium: whether `All Credential Types` is available, and whether the Copilot
  default policy exists to copy the location and action from.
- United States: false positive volume in test mode, particularly for ABA routing and bank
  account numbers, which appear on invoices and cheques, and for Social Security numbers
  at low confidence.
- The Copilot prompt policy does not include any US types. Compare with the Microsoft
  default Copilot DLP policy in a US tenant and add what it does not cover.

---

## Baseline

The first production version, as added to this repository. Validated on a Microsoft 365 E5
tenant. Policy sets: Microsoft 365, Devices and Copilot. Regions: GL, NZ, AU.
