# PIM Group Manager
 
**PIM Group Manager** is a PowerShell-based graphical tool for creating Microsoft Entra groups.
 
**Version 2.0.0** marks the dark-mode release and keeps light mode as the default.

> **Before you begin:** This tool can change group membership and PIM policies. Test in a suitable tenant, review confirmations, and protect logs and exported reports. Audit results describe collected assignments, not a complete effective-access certification.

## Find your way

- [Prerequisites](#prerequisites) and [connect to Microsoft Entra](#connect-to-microsoft-entra)
- [Assignments and reports](#assignments)
- [Cross-service permission audit](#cross-service-permission-audit)
- [Audit log](#audit-log) and [review and maintenance instructions](#review-and-maintenance-instructions)
- [GUI examples](#gui-examples) and [changelog](#changelog)

Although the tool runs through PowerShell, most group creation and configuration tasks are completed through the graphical interface. You do not need to manually run Microsoft Graph commands to create groups.
 
The tool can create:
 
- PIM-enabled, role-assignable security groups
- Standard security groups
- Dynamic security groups
- Microsoft 365 groups
- Dynamic Microsoft 365 groups
- Multiple groups at once using a CSV or XLSX file
 
For PIM-enabled groups, the tool can also configure the group's **PIM Member policy** and optionally assign users as **eligible members**.

The **Assignments** tab groups **Query one group**, **Add eligible members**, and **Remove members** under **One group**. **All groups (read-only)** contains **Query all eligible**, **Scan permanent active**, and **Query Entra roles**. Queries are read-only; adding or removing members changes access.
 
The window automatically adjusts to the available screen size. If all options cannot be displayed at once, scroll through the group configuration section. The activity log remains available at the bottom of the window.

Larger, bold tabs highlight the selected tab in blue in light mode and muted blue in dark mode. Buttons use a contrasting teal/neutral palette, with red and green accents for member actions. Assignment results resize with the window; **Export results** remains in a separate footer, and the group-action sections scroll when needed.

Select **Dark mode** in the header for neutral charcoal and gray application windows, muted panel and table outlines, and a subtle cyan selected-tab accent; select **Light mode** to restore the original appearance. The choice lasts only for the current session. Disabled buttons remain dark with muted text; other disabled controls use light surfaces where needed for Windows-rendered text. Windows-owned dialogs, date pickers and window borders follow system settings and may remain light.

The separate **Permission audit** tab inventories cross-service permissions for **all PIM-managed groups**, including groups that are not role-assignable. It preserves the existing assignment reports and group-management actions.

## Changelog

### 2.0.0 — 2026-12-02

- Marks the dark-mode release, with light mode retained as the default.
- Made the dark active-assignment warning tint consistent and clarified its heading.
- Fixed restoration of inherited control colors when switching back to light mode.
- Gave disabled dark-mode buttons muted, readable text without bright surfaces.
- Prevented read-only dialog text from opening fully selected.

### 1.9.3 — 2026-12-02

- Refined dark-mode group outlines and table headers, and added a subtle selected-tab accent.

### 1.9.2 — 2026-12-02

- Reduced dark-mode button and tab-frame outlines while retaining the light appearance.

### 1.9.1 — 2026-12-02

- Refined dark mode with neutral charcoal and gray surfaces and updated light and dark screenshots.
- Fixed bulk-create layout so the preview grid and create button remain visible when resizing.

### 1.9 — 2026-12-02

- Added a session-only dark mode for the main window and application-owned dialogs.
- Checked theme switching, text contrast, grid selections, button states and Windows-rendered disabled controls.

### 1.8 — 2026-12-02

- Updated button colors and enabled/disabled styling to contrast with the blue tabs.
- Preserved principal type and directory/application scopes in exported findings, and restored connection details when session history is empty.
- Updated the script organization and public documentation for the current reporting workflows.
- Suitable installed audit modules load automatically; installing missing modules still requires approval.
- Replaced role-access jargon in on-screen service names and messages; existing export identifiers and worksheet names remain unchanged.

### 1.7 — 2026-12-01

- Added selected-service module checks in the audit runspace, including the ExchangeOnlineManagement 3.2.0 minimum.
- Added explicit approval before installing missing modules from PSGallery for CurrentUser or loading installed modules. Suitable versions are reused without updating; cancellation or setup failure stops collection with feedback.
- Added clearer source subsections, nesting-based header/footer divider widths, automated structure checks, and updated review/maintenance instructions.

### 1.6

- Added richer Azure IAM, Purview and Intune inventory exports, live results, and responsive three-column service selections.

## Script organization

[PIM-Group-Manager.ps1](PIM-Group-Manager.ps1) remains a single executable script. Major blocks are separated by full-width `########` lines. Each section and subsection uses a `# MARK: Section Name` header and a matching `# ^^^^^ Section Name ^^^^^` footer, both surrounded by equals-sign divider lines. Two blank lines separate completed section blocks and consecutive functions, making boundaries easier to scan without changing execution order.

Divider widths indicate nesting depth, counting only the equals signs after `# `. Each section's opening and closing markers use the same width; each deeper level shortens the divider by ten characters.

| Depth | Equals signs | Example |
| --- | --- | --- |
| 1 — major block | 80 | Functions |
| 2 — section | 70 | Cross-service Permission Audit |
| 3 — subsection | 60 | Permission Audit Workflow and Export |
| 4 — nested subsection | 50 | Audit Export Paths, Confirmation, and Output |

Read the script in this order:

1. **Script Information** — purpose, prerequisites, usage and changelog.
2. **Startup and Configuration** — separately marked single-instance guard, host/Windows Forms initialization, in-app help content, and initial application state/defaults.
3. **Functions** — all function definitions, grouped by task: validation/logging, Graph connections, group creation and PIM policy/eligibility, assignment reports, cross-service audits, member actions, single/bulk workflows, then GUI window/control helpers. Shared report summaries and exports remain in **Read-only Assignment Reports** because both reporting workflows reuse them.
4. **GUI Construction** — main window and connection controls; create, bulk, assignment and audit tabs; shared export/log controls; activity-log grid; button styling. Larger tabs have their own layout, input, policy, results and action-control subsections.
5. **GUI Event Handlers** — help/group-type selection, destination browsing, policy toggles, Graph connections, group-management actions, assignment actions, permission-audit selection/run/export and window lifecycle handlers.
6. **GUI Startup** — initial group-type visibility, screen sizing and display.
7. **Cleanup** — window disposal and single-instance guard release.

Within **Cross-service Permission Audit**, use these subsection groups:

| Group | Review focus |
| --- | --- |
| Shared helpers; group discovery and access paths | Report row shape, read retries, connection records, Graph consent, complete PIM inventory and parent-group traversal. |
| Service collectors and connections | Named boundaries for Entra/application roles, Azure connection/paging and scope/role inventory, Exchange/Purview connection verification, Purview compliance, Exchange, Defender/Cloud PC, Intune, Fabric, endpoint/web helpers, DevOps, Purview Data Map, SharePoint, Teams and Power Platform. |
| Selected-service module prerequisites | Required-module mapping, installed/loaded status, explicit setup approval and installation/loading. |
| Audit progress and live results; background audit runspace | Worker/UI message forwarding, live results, runspace creation/reuse and pipeline disposal. |
| Audit data collection and service dispatch | Inventory, selected/unselected service coverage, per-service boundaries and diagnostics snapshots. |
| Selected-service audit action; audit export paths, confirmation, and output | GUI operation locking, prerequisite checks, confirmation, collection, export destinations and overwrite handling. |

Control-specific drawing, sizing, text-change and URL-visibility callbacks stay beside the controls they configure. Dialog-local controls and callbacks stay inside their owning functions, such as `Show-AddEligibleMembers` and `Show-RemoveMembers`, to preserve scope and disposal behavior. Main-window click and lifecycle handlers are grouped in **GUI Event Handlers**. This layout pass changes comments and whitespace, not executable statements, function order or access-management behavior.

Function names use PowerShell-approved verbs. The group-type selection handler is named `Invoke-GroupTypeChanged`.

### Review and maintenance instructions

- Start with the comment-based help and requirements, then follow the seven major blocks above. Search for `# MARK:` to navigate sections; header/footer names must match exactly and remain properly nested.
- Keep all function definitions in **Functions**, before **GUI Construction**. Place new functions beside the existing helpers, collector or workflow they support; do not interleave initialization or GUI construction with function definitions.
- Keep control creation/styling in **GUI Construction** and main-window action wiring in **GUI Event Handlers**. Retain the control-local and dialog-local callback exceptions described above.
- Use the existing header/footer format for new logical sections, with divider widths determined by nesting depth as shown above. Match both dividers around each marker and use the same width for its corresponding header/footer. Leave two blank lines between completed sections and between consecutive function definitions. Preserve existing function/variable names, comments, section boundaries and execution order unless a requested behavior change requires otherwise.
- Trace a GUI action from its event handler to its workflow, validation/consent, Graph or service calls, audit logging, error handling and exported results. Distinguish read-only collectors from group creation, PIM policy changes and member add/remove actions.
- For a service change, review its module requirements, Graph scopes, tenant/endpoint verification, collector, coverage limits and export diagnostics together. Update the in-app help and this README if operator behavior changes.
- Before sharing, inspect scripts, tests, screenshots and generated artifacts for tenant-specific identifiers and sensitive data. Never publish real logs or reports without review and redaction.
- Run the existing offline tests in Windows PowerShell 5.1/STA. [Startup.Tests.ps1](tests/Startup.Tests.ps1) checks that section markers are balanced, divider widths match nesting depth, functions remain together and main-window click/lifecycle handlers remain in their event block. The other suites cover diagnostics, assignment reports, permission audits and GUI layout. Offline tests do not replace live tenant validation.

## GUI examples

These screenshots show the disconnected application with example file paths. Expand each dark-mode example to compare appearances.

### Create one group

Configure group properties, PIM policy settings, and optional eligible members.

![Create one group tab with Eligible Assignments and Active Assignments settings](screenshots/create-one-group.png)

<details>
<summary>Dark mode</summary>

![Create one group tab in dark mode](screenshots/create-one-group-dark.png)

</details>

### Bulk create

Import a CSV or XLSX file to create multiple groups.

![Bulk create tab with CSV and XLSX template and import options](screenshots/Bulk_Create.png)

<details>
<summary>Dark mode</summary>

![Bulk create tab in dark mode](screenshots/bulk-create-dark.png)

</details>

### Assignments

Query a group, add or remove members, scan all groups, and export report results.

![Assignments tab with single-group actions, all-group reports, and export results](screenshots/assignments.png)

<details>
<summary>Dark mode</summary>

![Assignments tab in dark mode](screenshots/assignments-dark.png)

</details>

### Permission audit

Select services and query cross-service permissions for PIM-managed groups.

![Permission audit tab with service selections and audit results](screenshots/Permission-audit.png)

<details>
<summary>Dark mode</summary>

![Permission audit tab in dark mode](screenshots/permission-audit-dark.png)

</details>
 
---
 
## Prerequisites
 
Before using the tool, make sure the following requirements are met.
 
### PowerShell
 
Windows PowerShell 5.1 is required.
 
### Microsoft Graph PowerShell
 
Install the Microsoft Graph Authentication module:
 
```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
```
 
### ImportExcel
 
The **ImportExcel** module is required to create, import, or export XLSX files.
 
```powershell
Install-Module ImportExcel -Scope CurrentUser
```
 
CSV files can be used without installing ImportExcel.
 
### Microsoft Entra Licensing
 
Microsoft Entra ID P2 or EMS E5 licensing is required to use Privileged Identity Management (PIM).
 
### Microsoft Graph Permissions
 
When you connect, the tool requests the Microsoft Graph permissions needed to create groups and configure PIM.
 
The requested permissions are:
 
- `User.Read`
- `User.Read.All`
- `Group.ReadWrite.All`
- `RoleManagementPolicy.ReadWrite.AzureADGroup`
- `PrivilegedEligibilitySchedule.ReadWrite.AzureADGroup`
- `PrivilegedAssignmentSchedule.Read.AzureADGroup` (permanent-active scan)

Member removal requests additional permissions only when needed: `PrivilegedAssignmentSchedule.ReadWrite.AzureADGroup` for PIM active schedules, and `RoleManagement.ReadWrite.Directory` for direct membership removal from role-assignable groups. The tool asks before reconnecting for these permissions.
 
Depending on your organization's Microsoft Entra configuration, administrator consent may be required before these permissions can be used.
 
### Administrative Role
 
The account running the tool must have sufficient Microsoft Entra permissions.
 
Creating role-assignable groups and managing their PIM configuration generally requires the **Privileged Role Administrator** role.
 
---
 
## Starting PIM Group Manager
 
Open Windows PowerShell and change to the folder containing `PIM-Group-Manager.ps1`.
 
Launch the tool using:
 
```powershell
powershell.exe -STA -NoProfile -File ".\PIM-Group-Manager.ps1"
```
 
The `-STA` option is required for the graphical interface.

The GUI comes to the front on launch, then behaves like a normal window; it does not remain always-on-top.

Only one instance can run per user in a Windows session, including launches from another PowerShell process or another copy of the script. A duplicate launch warns in the console and stops before resetting any GUI state. In the same PowerShell host, it also attempts to restore and activate the existing window.

In VS Code, selecting the **entire script** and pressing **F8** is supported; do not run only selected internal sections, which bypass startup checks. Prefer the command above in a separate PowerShell process to keep the VS Code PowerShell session available while the GUI is open. VS Code may queue F8 requests while the GUI occupies its PowerShell session; a queued request that runs after the window closes is a new launch, not a simultaneous duplicate.

Closing is blocked during sign-in and long-running operations. Wait for completion and review the activity log before closing. Normal closure or a startup error releases the single-instance guard and disposes the windows so the tool can be launched again. This does not roll back Graph changes or automatically disconnect Graph.
 
Select **How to use** in the main window header to open the instructions in a separate window. The help window closes with the main application.

The guide groups instructions by task and adds spacing between steps and bullet points to make them easier to scan.

---
 
## Connect to Microsoft Entra
 
Before creating or modifying groups, connect the application to Microsoft Entra.
 
1. Review the **Audit log** location shown at the bottom of the window.
2. To change it, type an absolute `.log` path and press Enter or leave the field, or select **Browse**.
3. Select **Connect / Login**.
4. Sign in using the account that will create or manage the groups.
5. If prompted, grant or request administrator consent for the required Microsoft Graph permissions.
6. Select **Check connection**.

Select **Details** beside the connection buttons to view a copyable connection snapshot: account, tenant ID, authentication type, Graph environment, public client ID, context scope, granted scopes, loaded Microsoft.Graph.Authentication version, and PowerShell version. Missing context fields remain null or empty rather than being guessed. Successful connection checks also record these details in the audit log.

The script currently targets **global Microsoft Graph (`graph.microsoft.com`)**. The environment shown in Details describes the Graph session; it does not imply support for sovereign-cloud API endpoints.
 
The connection check verifies:
 
- The signed-in account
- The Microsoft Entra tenant
- The required Microsoft Graph permissions
 
If required permissions are missing, group creation and PIM changes will remain disabled.
 
When you are finished using the tool, select **Disconnect**.
 
---

## Assignments

Connect to Microsoft Graph and open **Assignments**:

1. Under **One group**, enter an exact group display name or object ID and select **Query one group** to see current eligible member and owner assignments. Cloud-only security and Microsoft 365 groups with assigned membership are supported. Use the object ID if names are duplicated.
2. Under **All groups (read-only)**, select **Query all eligible** to scan PIM-managed and role-assignable groups for eligible members/owners and group-assigned directory roles.
3. Select **Scan permanent active** to scan PIM-managed groups for permanent eligibility, permanent active member assignments and direct-member candidates.
4. Select **Query Entra roles** to list active and eligible Microsoft Entra directory roles assigned directly to each role-assignable group. The table shows only **Group name** and **Role assigned to group**; the export retains role IDs, scopes, and eligibility state.
5. Review the table and select **Export results** to save findings. Excel (`.xlsx`) is the default when ImportExcel is installed; otherwise CSV is the default. Choose either format in the save dialog. Standard assignment reports and bulk templates use table style **Light20**. Suggested filenames include the completed report type after `yyyy-MM-dd_HHmm-`: `all-eligible`, `all-permanent`, `one-group-eligible`, or `entra-roles`, followed by `-PIM-Assignment-Report`. Values that could be interpreted as spreadsheet formulas are prefixed with an apostrophe in both formats.

The all-groups eligible grid hides principal ID and type; exports retain them and the role scope fields. Names or UPNs may be blank when Graph does not return them.

The eligible scan combines all PIM-managed groups with all role-assignable groups, including groups not onboarded to PIM. The permanent scan discovers PIM-managed groups; the Entra roles scan covers role-assignable groups. Discovery uses a beta API and requires confirmation and additional read consent. Eligible members can appear once per group role; owner eligibility does not imply inherited directory-role access. Role and membership schedules are separate. Eligible group principals are not expanded. Results are point-in-time views, not user-effective-access certifications; a failed scan clears its partial results and reports the error.

The permanent-active report includes permanent eligibility and covers active membership, not ownership. **Permanent PIM eligible** is not active membership. **Permanent PIM active** means a current assigned (not activated) PIM membership instance with no end date. Other direct members are labeled **verify permanence**: group membership alone does not establish whether access is permanent. A member with a temporary PIM assignment is labeled separately because a concurrent direct assignment cannot be ruled out. Verify all candidates in Entra before taking action. Indirect or nested memberships are not evaluated. The scan uses the Graph beta group-members endpoint because the v1.0 endpoint can omit service principals.

The permanent scan requires the delegated `PrivilegedAssignmentSchedule.Read.AzureADGroup` permission (or its ReadWrite equivalent) and a suitable Entra role, such as directory-scoped Global Reader or Privileged Role Administrator for role-assignable groups. If the permission is missing, the scan offers to reconnect and request consent; an administrator may need to grant it. Other existing operations do not require this additional scope. Reports and exports contain potentially sensitive directory data; store and share them appropriately.

The Entra role report reads provisioned active directory role assignments and returned eligible role schedule instances, including custom roles and scoped assignments. Future and expired eligibility are labeled separately; eligibility is not active access. It does not evaluate users' access through other paths, Azure resource roles, or service-specific roles. A role assigned to a group is not proof that a particular eligible group member currently has the role. Graph provisioning and replication may delay results. The report requests delegated `RoleManagement.Read.Directory` and `RoleEligibilitySchedule.Read.Directory` only when needed; administrator consent and an appropriate directory role, such as Global Reader, may be required. Failed scans do not display partial results.

### Report diagnostics

Exports include session-wide connection and API diagnostics, including earlier scans and failed requests. The completed report's connection snapshot remains available separately:

- **Excel:** each assignment report has a report-specific worksheet. **Connection** contains recorded connection details, report type, and completion time. **API requests** contains request context, UTC time, method, URL, outcome, and HTTP status when returned. Assignment tables use **Light20**.
- **CSV:** report columns remain unchanged. A companion file named `<report-name>-diagnostics.json` contains the connection snapshot and API requests. An existing companion file requires overwrite confirmation. If the report saves but the companion cannot be published, the GUI reports the partial export explicitly.

Graph requests made by the script are also written to the activity/audit log. API diagnostics exclude request bodies, headers, and credentials, and redact pagination tokens. URLs can still contain group names, object IDs, and UPNs; treat these files as sensitive directory data and redact them before sharing publicly. SDK-internal retries and token acquisition are not separately traced. A completed request does not prove completed PIM provisioning; verify request status and Entra audit logs.

Run the offline, mocked tests with `powershell.exe -STA -NoProfile -Command '& .\tests\Diagnostics.Tests.ps1; & .\tests\AssignmentReports.Tests.ps1'`.

### Cross-service permission audit

Use this report to discover assignments outside Entra directory roles. For example, a group's **Global Reader** directory role and its Azure **Reader** assignment at **Tenant root group** are separate findings. Purview role-group membership produces a finding for each returned role, including custom roles; the group name is not used to infer its permissions. A group named `Reader` can have administrative roles.

#### Running the audit

1. Connect to Graph, then open **Permission audit**.
2. Select services. All fourteen services are available in **three columns** at the default window size; scroll horizontally if the window is too narrow. All services start unchecked; select only the collectors and scopes you need. **SharePoint, Teams, Fabric / Power BI workspaces, Azure DevOps and Purview Data Map / catalog** require explicit selection because they query individual sites, containers, workspaces, organizations or governance endpoints. Directory/service roles and application roles appear first, followed by the adjacent Fabric/Teams scope collectors, then the three URL-required collectors. The results area is smaller to make room for the selections and configuration; smaller windows retain configuration scrolling.
3. Enter the SharePoint admin URL when selecting SharePoint. Enter **DevOps organization URLs** such as `https://dev.azure.com/organization` and **Purview governance URLs** such as `https://account.purview.azure.com` or the documented new-portal endpoint `https://api.purview-service.microsoft.com` when selecting those services. Separate multiple URLs with semicolons. Only supplied organizations/accounts are queried; endpoints are not guessed. Missing or inaccessible endpoints produce coverage errors without blocking independent services.
4. Select **Run Selected Queries** and review the confirmation. PIM-group discovery, Defender and Cloud PC use **Microsoft Graph beta**; DevOps Graph, Purview metadata policies and Power Platform admin-center role assignments include **preview** APIs. These APIs can change; Graph beta is not production-supported.
5. Review the selected-service module check. If modules are missing or too old, a confirmation lists their status. Approve to install missing modules from **PSGallery** for **CurrentUser**; decline to cancel before collection. Suitable installed modules are loaded automatically and not updated. Installation needs internet access and may require repository/NuGet confirmation in the PowerShell host; repository trust and execution policy are not changed. Installation/loading runs in the background audit runspace. Obtain additional Graph consent and complete service sign-ins when prompted. No modules are installed without approval, no roles are granted, and the audit does not elevate Azure root access or add SharePoint site administrators.
6. Review **Group**, **Assignment**, and especially **Coverage** records, then select **Export | Append Audit**.

The audit runs in a dedicated background PowerShell runspace, so the main window can be moved or minimized while service calls and sign-in prompts are waiting. Verified group and assignment rows appear in the live results grid as collection proceeds. Sign-in windows are not held behind an always-on-top main window. Connection changes and other operations are disabled until collection finishes; closing the application is also blocked while an audit is running. Progress and service messages are forwarded to the GUI activity log.

The **PIM group inventory** rows only confirm which groups were discovered; they do not represent assigned access. Select each service whose assignments you want included—for example, select **Microsoft Purview compliance roles** to collect Purview role-group assignments. The live results show a group/portal/role summary; export the report for detailed findings and coverage. The exported **PIM-Group-Assignments** worksheet or CSV starts with **GroupName**, **Dashboard/Portal**, and **RoleAssignment**; Azure selection adds a summary column. Each role/access assignment has its own row. Excel keeps coverage in a separate **Coverage** worksheet and includes selected-service worksheets; CSV includes coverage and service findings in its diagnostics JSON companion. Export service identifiers and worksheet names retain their existing terminology for compatibility.

The optional collectors have **bold Scope or URL labels**, without brackets or parentheses; service names retain their normal font. **Scope** groups Fabric and Teams together for auto-discovered workspaces/containers, with no URL input. **URL** groups SharePoint, DevOps and Purview together for scopes requiring endpoint URLs. The legend also uses bold **Scope** and **URL** labels, with normal-weight descriptions on separate lines. Labels remain visible when checked and do not change service identifiers in queries or exports. Click a checkbox, its bold label or its service name to toggle it; keyboard users can Tab between checkboxes and use Space.

Entra **role-assignable** (`isAssignableToRole`) is not the same as a security group being eligible for a service role assignment. Intune and other services can grant their own roles to groups without that Entra flag. This audit includes all discovered PIM-managed groups and matches actual principal IDs rather than inferring permissions from group names.

PIM discovery reads `/beta/identityGovernance/privilegedAccess/group/resources` and resolves each returned group by object ID. It includes onboarded groups with no current eligible members and is not restricted to names beginning with `PIM-`. If discovery, group resolution, or parent-group enumeration fails, no report is published: a partial group inventory cannot establish the requested scope.

Current parent-group relationships are traversed with cycle protection. A representative shortest object-ID path is retained for each group/principal pair. Parent paths are used only in collectors that support them, such as Azure role assignments and SharePoint security-group claims. Enterprise app roles and Purview/Defender/Power Platform group grants are **not** assumed to cascade through nesting. Eligible membership is not traversed as if it were active membership.

#### Connections and prerequisites

The audit requires the same Windows PowerShell 5.1/STA host as the GUI. It supports the public/global cloud only.

**Microsoft.Graph.Authentication** is required for every service and must be installed before the initial **Connect / Login**. **Run Selected Queries** checks only this base module and the additional modules for the selected services, in the same runspace that performs collection. Ready modules are logged without prompting; missing/unloaded modules require approval before setup. A setup failure stops the audit with an error so it cannot be mistaken for a successful scan. An older module already in use may require restarting the dedicated PowerShell host. **ImportExcel** is optional for XLSX operations and is not installed by this check; CSV remains available. Intune, Cloud PC, Defender, Entra roles, enterprise application assignments and the Teams backing-group inventory need no additional PowerShell module.

| Area | Additional prerequisites |
| --- | --- |
| Group discovery and application assignments | Graph delegated `PrivilegedAccess.Read.AzureADGroup` and `Directory.Read.All`, administrator consent, and service-supported directory read privileges. |
| Entra roles | Graph `RoleManagement.Read.Directory` and `RoleEligibilitySchedule.Read.Directory`, with a supported directory role. |
| Intune | Graph `DeviceManagementRBAC.Read.All`, administrator consent and supported Intune read privileges; the tenant needs an active Intune license. |
| Windows 365 / Cloud PC | Graph `CloudPC.Read.All`, administrator consent and supported Cloud PC role read privileges. |
| Azure / Power Platform | **Az.Accounts**, plus **Az.Resources** for Azure resource roles only. Azure sign-in is targeted to the Graph tenant with process-scoped context. Azure requires read access to management groups, subscriptions, role assignments and role definitions. Power Platform uses an audience-specific token and requires API consent and a supported Power Platform administrative/read role. |
| Purview / Exchange | Installed **ExchangeOnlineManagement 3.2.0 or later**, with permission to read role groups/members; Exchange also requires management-role-assignment queries. Purview role management generally requires its **Role Management** permission. Entra Global Reader alone does not guarantee these cmdlets are available. |
| SharePoint | Installed **Microsoft.Online.SharePoint.PowerShell**, Graph `Sites.Read.All` to verify the admin endpoint, SharePoint admin access, and the site permissions required by `Get-SPOSiteGroup` / `Get-SPOUser`. No administrator access is added by the script. |
| Defender | Graph `RoleManagement.Read.Defender` and the corresponding Defender permissions for unified roles. |
| Fabric / Power BI | Installed **MicrosoftPowerBIMgmt.Profile** and **MicrosoftPowerBIMgmt.Workspaces**, interactive public-cloud sign-in to the Graph tenant, and Fabric administrator access. Workspace-user admin calls require delegated `Tenant.Read.All` or `Tenant.ReadWrite.All` and are limited by Microsoft to **200 requests per hour**; throttled workspaces are recorded as not audited. |
| Azure DevOps | Installed **Az.Accounts**, supplied `https://dev.azure.com/organization` URLs, Entra-backed organization access and permission to read Graph identities/memberships and the relevant namespace ACLs. Uses an Azure DevOps audience token, not a PAT. |
| Purview Data Map / catalog | Installed **Az.Accounts**, supplied governance endpoints and collection-policy read access (the documented policy workflow requires **Collection Admin**). Uses a Purview audience token. Network restrictions or unsupported account/portal policy APIs produce explicit coverage failures. |
| Teams | Uses the discovered group's Graph `resourceProvisioningOptions`; no additional Teams module is required for the backing-group relationship inventory. |

Base Graph consent is required before discovery. Optional service-specific Graph scopes are requested separately; denied consent, missing permissions or collector-time module failures produce **Not audited** records for that service rather than suppressing independent collectors. Module setup errors during the earlier prerequisite check stop the audit before discovery.

Purview and Exchange use distinct cmdlet prefixes (`PIMC` and `PIMX`) to prevent identically named commands from querying the wrong service. Connections must expose the Graph tenant ID and expected service type before data is collected. Azure's tenant/cloud and SharePoint's endpoint are also checked. SharePoint cmdlets do not expose the signed-in identity here, so the report records endpoint verification rather than inventing an account.

Fabric checks the tenant ID returned by the Power BI sign-in profile before querying workspaces. DevOps and Purview governance tokens are targeted to the verified Graph tenant and requests are restricted to supplied, validated public-cloud endpoints. This does **not** independently establish an organization's/account's tenant binding; its connection snapshot states that limitation. HTTP redirects and pagination to another host or DevOps organization are rejected.

Additional service sessions remain open in the current PowerShell process. **Disconnect** closes Graph only. Run the GUI in a dedicated PowerShell process and close that process when finished; existing unrelated sessions are not disconnected.

Azure sign-in disables the interactive subscription picker at **Process** scope when the installed Az.Accounts supports `LoginExperienceV2`. It does not change your saved user configuration or limit collection to a default subscription. Azure role collection enumerates the tenants and subscriptions visible to the signed-in account, plus visible management-group/root scopes. Azure IAM inventory can therefore include assignments from other visible tenants; only assignments in the Graph tenant are matched to discovered PIM groups. Access failures remain explicit coverage records.

#### Coverage and limitations

This is an **assignment discovery audit**, not a certification of every permission or a per-user effective-access calculation. There is no single tenant-wide API covering all these services.

| Service | What is collected | Important exclusions / interpretation |
| --- | --- | --- |
| Entra | Direct provisioned active directory roles and returned eligible role instances, with actual directory/application scopes. | Eligibility is labeled separately; it is not active access. Users' activation and service-specific implications of directory roles are not calculated. |
| Azure | Role assignments at Azure root `/`, tenant root management group, visible management groups and visible subscriptions, including returned resource-group/resource assignments and ancestors. Role names, IDs, original scopes, conditions and supported parent-group paths are retained; repeated inherited assignments are deduplicated. | No automatic root elevation. Deny assignments, role eligibility schedules, data-plane ACLs and condition evaluation are excluded. Descendant scope inheritance is described, not expanded into a row for every resource. Visibility does not prove all subscriptions were enumerated. |
| Intune | Direct role member-group assignments from the stable device-management API, resolved role definitions and resource-scope group IDs. | Resource-scope groups identify managed objects, not administrators. Missing scopes remain unknown; scope tags, nested-group implications, licensing and Entra-derived access are not computed. |
| Windows 365 / Cloud PC | Beta Cloud PC provider roles and multiple-principal assignments, preserving directory/application scope IDs. | Intune roles, Entra-derived access, provisioning group assignments, eligibility and nested-group access are not inferred. |
| Purview | Direct security-group membership in compliance role groups and each role currently listed in those groups. Available administrative-unit scope information is retained. | Scope and temporary assignment expiration may require portal verification; missing scope is **not** replaced with tenant-wide access. Data Map/catalog ACLs, solution-specific grants, cases and Entra-derived authorizations are not expanded. |
| Exchange | Management role assignments directly to mail-enabled security groups and through matching Exchange role-group membership, including supported parent groups, returned read/write/custom scopes and disabled state. | Mailbox/folder permissions, role-assignment policies and application role-based access are excluded. Delegating assignments are not automatically interpreted as permission to perform the underlying operation. |
| Enterprise applications | Direct group app-role assignments with resolved application and role names. The zero app-role ID is labeled default access. | Nested groups do not inherit these assignments; application-internal ACLs, delegated OAuth consent and service-principal API permissions are different mechanisms and are not collected. |
| SharePoint | Matching tenant security-group claims inside SharePoint site groups and returned permission levels, per visible site collection. | Direct web permissions, subsites, lists/items, sharing links, site administrators, Microsoft 365 group claims, OneDrive and additional geo endpoints are outside this collector. Presence in a site's user-information list is not treated as permission. |
| Teams | PIM-managed Microsoft 365 groups that back teams. | These are container relationships, not role grants. Team and private/shared channel access belong to active individual members/owners and are not evaluated. Group policy assignments configure behavior; they are not permission grants. |
| Power Platform | Preview admin-center role assignments and definitions returned by the Authorization API, retaining original scope. | Dataverse team/security roles, app/flow sharing, environment security-group gates and legacy environment roles are excluded. If an API response lacks principal/scope identity, the collector fails explicitly rather than guessing. |
| Defender | Preview unified roles and assignments, including multiple principals and directory/application scopes. | Workload activation, nested-group semantics, legacy Defender workload-specific roles and device-group configuration are not evaluated. |
| Fabric / Power BI | Organization-wide workspace enumeration and each accessible workspace's admin-user API, matching group object IDs to Admin/Member/Contributor/Viewer or returned None access. | Workspace roles only: item sharing, app audiences, semantic-model/RLS roles, capacity administration, tenant settings and nested-group effective access are excluded. None is not a grant. |
| Azure DevOps | Entra-origin groups, Azure DevOps parent-group paths, legacy security identity descriptors and visible namespace ACLs. Namespace actions decode allow/deny bits; original scope tokens, inheritance flags and returned extended information are retained. | Only supplied organizations; no PAT required. Raw ACL scopes are not expanded into resource inheritance or a computed per-user effective-access verdict. Access levels, licenses and organization tenant binding require separate verification. |
| Purview Data Map / catalog | Metadata roles and direct positive collection-policy principal/group clauses, retaining DNF branch conditions, role IDs and collection scope. Account endpoints use the documented `2021-07-01-preview` API; the new-portal endpoint uses its documented `2021-07-01` paths. | **Policy-observed bindings**, not evaluated authorization decisions. Inherited references, nested groups and arbitrary policy decision rules are not expanded; Unified Catalog domain/product permissions and source-system data access are not included. This is separate from Purview compliance roles and the account's Azure IAM. |

Every queried service has a **Partial** boundary record describing its exclusions, even when its queries succeed. Unchecked services have explicit **Not selected** coverage records: their permissions were not queried. For example, Exchange Online roles do not substitute for **Microsoft Purview compliance roles**; select Purview to read membership in **Purview Administrators** and other compliance role groups. **Collected** scope records establish only that the particular query completed. **Not audited** means a service/scope failed or could not be queried; it does not mean no permissions exist. Successful Azure scopes, SharePoint sites, Fabric workspaces and DevOps namespaces/organizations are retained with explicit failed-scope records. Purview governance preserves completed endpoints, but discards incomplete findings within a failed endpoint. Other collectors discard their incomplete service findings on failure. Independent services continue.

Official API references: [Intune role assignments](https://learn.microsoft.com/en-us/graph/api/intune-rbac-deviceandappmanagementroleassignment-list?view=graph-rest-1.0), [Cloud PC multiple-principal roles](https://learn.microsoft.com/en-us/graph/api/rbacapplicationmultiple-list-roleassignments?view=graph-rest-beta), [Fabric workspace users](https://learn.microsoft.com/en-us/rest/api/power-bi/admin/groups-get-group-users-as-admin), [DevOps identity descriptor resolution](https://learn.microsoft.com/en-us/rest/api/azure/devops/ims/identities/read-identities?view=azure-devops-rest-7.1), and [Purview collection policies](https://learn.microsoft.com/en-us/purview/legacy/tutorial-metadata-policy-collections-apis).

Group records ensure that PIM-managed groups without matching assignments remain visible. Zero matching findings mean only **none found within the stated collector boundary**. Group owners are not automatically granted the group's assigned roles, and an eligible group member does not have those roles until the applicable membership is active. Replication, concurrent changes, deny/conditional controls and other access paths can affect actual access.

#### Audit exports and validation

Exports default to **`C:\Scripts`** (created if needed) and **`yyyy-MM-dd_HHmm-PIM-Cross-Service-Permission-Audit`**. Type or browse for a destination, then select **Export | Append Audit** after an assignment query or audit. Excel is preferred when ImportExcel is installed; CSV remains available without it. Audit workbooks use **Light21**; standalone assignment exports use **Light20**.

For an existing XLSX, **Yes** appends or updates current scan sheets, **No** replaces the workbook, and **Cancel** leaves it unchanged. Append requires a matching verified tenant and an unlocked workbook. CSV and its diagnostics companion support confirmed replacement only. Assignment scans are separate snapshots with scan times; rerun each query to include it. Assignment changes and Graph reconnect/disconnect clear saved assignment scans. The combined permanent worksheet excludes permanent eligibility, which belongs in the eligible worksheet.

When Azure resource roles are selected, the **PIM-Group-Assignments** worksheet and CSV include an **Azure IAM Assignments** summary column. Excel also adds a separate **Azure IAM Assignments** worksheet with complete returned assignment details. If an Azure summary exceeds Excel's 32,767-character cell limit, use CSV so the complete summary and diagnostics inventory are retained. A PIM name match is unverified unless Graph object-ID matching succeeds.

When Microsoft Purview compliance roles are selected, Excel adds a separate **Purview Roles** worksheet listing role groups, members, roles, role-group GUIDs, directory IDs and PIM group match status. CSV includes the Purview inventory in the diagnostics JSON companion.

When Microsoft Intune roles are selected, Excel adds an **Intune Roles** worksheet with returned roles, assignments, members, scopes, scope tags and group-match status. CSV includes the Intune inventory in the diagnostics JSON companion.

The summary starts with **GroupName**, **Dashboard/Portal**, and **RoleAssignment**, plus the Azure summary column when selected. Each distinct dashboard/role combination is a separate row. Purview role-group memberships and their contained roles are listed individually. Eligibility, allow/deny and disabled labels are retained, as are scoped Entra and Azure resource role scopes. Groups with no matching assignments remain listed with blank portal and role cells; this does not certify no access. Excel keeps **Coverage** separate and includes connection/API diagnostics plus available service-connection snapshots. CSV includes its `-diagnostics.json` companion with coverage and service connections.

Reports and diagnostics contain sensitive tenant data. Restrict access and follow your retention policy. Tokens, headers and credentials are not written to diagnostics.

Run [the offline permission audit tests](tests/PermissionAudit.Tests.ps1) with `powershell.exe -STA -NoProfile -File .\tests\PermissionAudit.Tests.ps1`. These use mocked APIs/cmdlets and validate matching, pagination, scope/path preservation, coverage failures and exports; they do not certify tenant connectivity or permissions. Live verification requires an authorized operator to check known assignments against Azure IAM and the Purview/other service portals.

---

### Add eligible members

Under **One group** in the main Assignments tab, enter an exact group name or object ID before selecting **Add eligible members**. The popup displays that group as bold, non-editable text; cancel and change the main field to choose another group. Enter one or more user UPNs in the popup separated by commas, semicolons, or new lines. Duplicate group names require the object ID. Cloud-only security and Microsoft 365 groups with assigned membership are supported, including non-role-assignable groups; dynamic and on-premises synchronized groups are not.

The start defaults to **Start now** and the end defaults to 365 days from opening the dialog. Uncheck **Start now** to choose a future start, edit the end, or choose permanent eligibility. The date and time controls use the workstation's local time zone and are converted to UTC. The existing group PIM policy may reject the selected duration or permanent eligibility.

Review the resolved group, users, and schedule before confirming. Submitting a request can onboard a group to PIM if it is not already managed; onboarding cannot be undone. This creates eligible membership, not active group membership, and does not change the group's policy. Requests are submitted one at a time: if one fails, later users are not attempted. The message identifies accepted, failed or uncertain, and unattempted users. Check Entra PIM before retrying and verify provisioning status after submission.

This action uses the existing `PrivilegedEligibilitySchedule.ReadWrite.AzureADGroup` delegated scope and requires an appropriate directory role or group ownership. Microsoft documents [supported roles and permissions](https://learn.microsoft.com/en-us/graph/api/privilegedaccessgroup-post-eligibilityschedulerequests?view=graph-rest-1.0).

### Remove members

Under **One group**, enter the exact group name or ID in the main window before selecting **Remove members**. The popup displays that group as bold, non-editable text; cancel and change the main field to choose another group. Enter one or more user UPNs, then select the categories to remove: PIM active schedules, PIM eligible schedules, and/or the direct group members relationship. None is selected by default. Supported groups and UPN separators are the same as for adding eligible members. Owners and indirect or nested membership are not removed.

Review the resolved group, requested users, selected categories, and matching operations before confirming. PIM schedule results can include future assignments. If multiple schedules of the same kind match one user, or a schedule is pending or cannot be classified, the tool stops without changing access; review it in Entra. The preview is a point-in-time view and can change before submission.

**These categories can overlap:** a PIM active assignment or activation also appears in the group's direct members. Removing either can affect active access; deleting the group relationship is not limited to memberships originally added through the groups API. Removing eligibility may not end an existing activation, and users may retain access through other paths. When several categories are selected, one operation can change another operation's target and cause a later operation to fail.

Changes are submitted sequentially and stop on the first error. The outcome identifies accepted requests, the failed or uncertain operation, and operations not attempted. PIM requests can be pending even when accepted; always verify PIM status and group membership in Entra before retrying or assuming access has been removed. The local audit log records each operation.

PIM active removal requires delegated `PrivilegedAssignmentSchedule.ReadWrite.AzureADGroup`; eligible removal uses the existing `PrivilegedEligibilitySchedule.ReadWrite.AzureADGroup`. Removing the direct group relationship uses `Group.ReadWrite.All`, plus `RoleManagement.ReadWrite.Directory` for role-assignable groups. Appropriate Entra roles are also required; a Privileged Role Administrator is the least-privileged supported role for removing members from role-assignable groups. See Microsoft's documentation for [PIM active requests](https://learn.microsoft.com/en-us/graph/api/privilegedaccessgroup-post-assignmentschedulerequests?view=graph-rest-1.0), [eligible requests](https://learn.microsoft.com/en-us/graph/api/privilegedaccessgroup-post-eligibilityschedulerequests?view=graph-rest-1.0), and [group member removal](https://learn.microsoft.com/en-us/graph/api/group-delete-members?view=graph-rest-1.0).

---
 
## Audit Log
 
PIM Group Manager keeps a local audit log of activity performed through the application.
 
The default log is saved in the user's **Documents** folder with a name in this format:
 
```text
yyyy-MM-dd_HHmm-PIM-Group-Manager.log
```
 
If the default log already exists, new entries are appended. Sessions started during the same minute share the file; each entry includes a session ID. The log file is created when the application starts.
 
### Changing the Log Location
 
Type an absolute `.log` path and press Enter or leave the field, or select **Browse** to choose a file.
 
If you select an existing log file, the application will ask for confirmation before adding new entries. Existing log files are never intentionally overwritten.
 
If the log location is changed during a session:
 
- New activity is written to the new log file.
- Previous activity remains in the original log file.
- Each entry contains a session ID that can be used to identify events from the same session.
 
### Information Recorded
 
Each log entry is stored as a JSON record and can include:
 
- UTC timestamp
- Session ID
- Computer name
- Windows user
- Microsoft Graph account
- Microsoft Entra tenant
- Group creation activity
- Created group IDs
- Group configuration
- PIM policy settings
- Eligible-member requests
- Results
- Errors
 
Passwords and Microsoft Graph access tokens are not intentionally written to the log.
 
> **Important:** Logs can contain information such as user UPNs, group descriptions, and dynamic membership rules. Store logs in an access-controlled location and follow your organization's retention requirements.
 
The local audit log is intended for troubleshooting and operational history. It is not tamper-proof. Microsoft Entra audit logs should be used when authoritative service-side auditing is required.
 
### LOG ERROR
 
If **LOG ERROR** appears, the application was unable to write to the configured audit log.
 
Select a different `.log` file in a location where you have write access.
 
The application blocks new Microsoft Graph changes when required audit information cannot be recorded.
 
However, it is possible for a Microsoft Graph operation to complete immediately before a later log write fails.
 
Before retrying an operation after a logging error, check the group in Microsoft Entra to make sure the change was not already completed.
 
---
 
## Create a Single Group
 
### 1. Enter the Group Information
 
Enter the:
 
- Group name
- Description
- Mail nickname
 
### 2. Select the Group Type
 
Choose one of the following:
 
- **PIM-enabled security (role-assignable)** - Default
- **Security group (assigned membership)**
- **Security group (dynamic membership)**
- **Microsoft 365 group (assigned membership)**
- **Microsoft 365 group (dynamic membership)**
 
### 3. Configure Dynamic Membership
 
This step only applies when creating a dynamic group.
 
Select whether the dynamic membership rule applies to:
 
- Users
- Devices
 
Then enter the Microsoft Entra dynamic membership rule.
 
### 4. Review PIM Settings
 
This section applies only to **PIM-enabled security (role-assignable)** groups.

The policy settings separate **Eligible assignments** from **Active assignments**. The Active section is lightly tinted red, and permanent active assignments are marked **NOT RECOMMENDED** because they allow ongoing access without PIM activation. These are policy settings, not a request to add active members; the optional UPN list below still creates eligible assignments only.
 
The default PIM Member settings are:
 
- Maximum activation time: **8 hours**
- MFA required when a user activates membership
- Eligible assignments expire after **365 days**
- Permanent eligible assignments are not allowed by default
- Permanent active assignments are not allowed by default
- MFA is required for active assignments
- Justification is required for active assignments
 
If **Active Assignment Days** is left blank, the tool keeps the maximum duration currently configured in the PIM policy.
 
### 5. Add Eligible Members - Optional
 
You can optionally specify users who should be eligible to activate membership in the group through PIM.
 
Enter each user's UPN and separate multiple users with commas, semicolons, or new lines, just like the Add/Remove members popups.
 
Example:
 
```text
user1@example.invalid;user2@example.invalid,
user3@example.invalid
```
 
These users are added as **PIM-eligible members**.
 
They are **not** immediately added as active members of the group.
 
### 6. Create the Group
 
Select **Create group**.
 
Review the confirmation information and approve the operation.
 
For PIM-enabled groups, the application waits 10 seconds after group creation for Microsoft Entra directory propagation before applying PIM settings.

For PIM-enabled groups, the application automatically adds the following warning to the beginning of the group description:
 
```text
*DO NOT ADD TO THIS GROUP* Add from PIM Assignments portal
```
 
### Important: Creating the Group Does Not Assign an Entra Role
 
Creating a role-assignable group allows Microsoft Entra roles to be assigned to the group.
 
It does **not** automatically assign any Microsoft Entra roles.
 
For example, if the group is intended to provide **Global Reader** access, the Global Reader role must still be assigned to the group separately through Microsoft Entra/PIM.
 
---
 
## Apply PIM Settings to an Existing Group
 
Use this option when the group was successfully created but the PIM configuration did not complete.
 
**Do not create the group again.**
 
Instead:
 
1. Connect to the same Microsoft Entra tenant.
2. Select **PIM-enabled security (role-assignable)**.
3. Enter the existing group's exact display name or **Object ID**. If multiple groups have the same display name, use the Object ID.
4. Review the PIM Member settings.
5. Select **Apply PIM to existing group**.
6. Carefully review the retrieved group name and Object ID.
7. Confirm the operation.
 
After creating a single group, the application automatically places the new group's Object ID into the **Existing group name or ID** field.
 
For groups created through bulk creation, the Object ID is included in the results file.
 
### Existing Group Requirements
 
The group must be:
 
- Cloud-only
- A security group
- Role-assignable
- Configured with assigned membership
 
The tool will not apply this PIM configuration to an incompatible group.
 
### What This Option Does
 
**Apply PIM to existing group**:
 
- Retrieves the existing group
- Verifies that the group is compatible
- Applies the selected PIM Member policy
- Reads the configured rules back from Microsoft Graph for verification
 
It does **not**:
 
- Create another group
- Assign Microsoft Entra roles to the group
- Add eligible members
 
If a previous attempt failed partway through, check the group and its existing PIM assignments before retrying. Some changes may already have completed successfully.
 
---
 
## Understanding Partial PIM Configuration
 
Creating a PIM group involves several separate Microsoft Graph operations.
 
For example:
 
1. Create the group.
2. Retrieve its PIM policy.
3. Configure the PIM Member policy.
4. Verify the policy.
5. Create eligible-member assignments, if requested.
 
Because these are separate operations, the group can be created successfully even if a later PIM configuration step fails.
 
This does **not** necessarily mean the entire operation failed.
 
Review the activity log and the group in Microsoft Entra before attempting the operation again.
 
For certain Microsoft Graph `HTTP 404` responses or temporarily unavailable policy assignments, the tool automatically retries the operation for a limited period and refreshes the policy ID between attempts.
 
If the retry still fails, the application displays information such as:
 
- Microsoft Graph operation
- HTTP status
- Graph error details
 
Use this information for troubleshooting.
 
You can also finish the PIM configuration manually through the Microsoft Entra PIM portal if necessary.
 
---
 
## Bulk Group Creation
 
Bulk creation allows multiple groups to be created from a CSV or XLSX file.
 
### 1. Create a Template
 
Select:
 
**Create CSV / XLSX template**
 
Choose a location and file type.
 
- **CSV** does not require ImportExcel.
- **XLSX** requires the ImportExcel PowerShell module.
 
### 2. Add the Groups
 
Enter one group per row.
 
`GroupName` is required.
 
Supported `GroupType` values are:
 
```text
PIMRoleAssignable
SecurityAssigned
SecurityDynamic
Microsoft365Assigned
Microsoft365Dynamic
```
 
### 3. Configure Dynamic Groups
 
For dynamic groups, complete:
 
`MembershipType`
 
Supported values:
 
```text
User
Device
```
 
Also enter the required dynamic rule in:
 
`MembershipRule`
 
### 4. Configure PIM Groups
 
Each PIM group can have its own PIM settings in the import file.
 
Boolean fields use:
 
```text
True
False
```
 
Eligible users can be entered in `EligibleMemberUPNs` and separated with semicolons.
 
Example:
 
```text
user1@example.invalid;user2@example.invalid
```
 
Leave `ActiveAssignmentDays` blank if you want to keep the maximum duration currently configured in the PIM policy.
 
### 5. Import the File
 
Select:
 
**Import CSV / XLSX**
 
The application validates the entire file before bulk group creation is enabled.
 
If validation fails:
 
- The previous preview is cleared.
- Bulk creation remains disabled.
- Correct the reported problems in the CSV or XLSX file.
- Import the corrected file again.
 
### 6. Create the Groups
 
After the file successfully passes validation:
 
1. Select **Create all validated groups**.
2. Review the number of groups that will be created.
3. Confirm the operation.
4. Allow the tool to process the groups.
5. Review the results CSV created beside the imported file.
 
The results file contains information about each attempted group creation, including the created group ID when available.
 
### XLSX Template Placeholder
 
The XLSX template contains a placeholder group named:
 
```text
__REPLACE_ME__
```
 
Replace this value with an actual group name or remove the row before importing the file.
 
Completely blank template rows are ignored.
 
---
 
## Important Limitations and Considerations
 
### Role-Assignable Groups Cannot Use Dynamic Membership
 
Microsoft Entra role-assignable groups must be:
 
- Security groups
- Configured with assigned membership
 
They cannot use dynamic membership.
 
If dynamic membership is required, create a separate non-role-assignable dynamic group.
 
### Dynamic Membership Rules Are Not Built by the Tool
 
The application submits the dynamic membership rule to Microsoft Entra as entered.
 
Always validate the rule and confirm that it will select the intended users or devices before creating the group.
 
### Group Creation and PIM Configuration Are Separate Operations
 
The following actions are separate Microsoft Graph operations:
 
- Group creation
- PIM policy configuration
- Eligible-member assignment
 
A failure during a later step does not automatically remove a group that was already created.
 
The activity log and bulk results identify partial completion when possible.
 
### Verify PIM Configuration After Creation
 
PIM Group Manager configures PIM through the Microsoft Graph role-management policy APIs.
 
After creating or modifying a PIM group, verify the resulting configuration in the **Microsoft Entra PIM portal**.
 
This is especially important when:
 
- A Microsoft Graph request returned an error
- Automatic retries occurred
- Eligible-member creation partially failed
- PIM settings were reapplied to an existing group
 
---
 
## Recommended Workflow
 
For a new PIM-enabled group:
 
1. Start **PIM Group Manager**.
2. Review the audit log location.
3. Select **Connect / Login**.
4. Select **Check connection**.
5. Enter the new group information.
6. Leave **PIM-enabled security (role-assignable)** selected.
7. Review the PIM Member settings.
8. Optionally enter users who should receive eligible membership.
9. Select **Create group**.
10. Review the activity log for any warnings or errors.
11. Verify the group and PIM configuration in Microsoft Entra.
12. Assign the required Microsoft Entra role to the group separately.
13. Test PIM activation with an eligible user before using the group for production access. 
