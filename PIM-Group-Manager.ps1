################################################################################
# ================================================================================
# MARK: Script Information
# ================================================================================
 
<#
.SYNOPSIS
    Creates Microsoft Entra groups and configures PIM for role-assignable groups.
 
.DESCRIPTION
    Provides a Windows Forms GUI to create Microsoft Entra groups individually
    or from a CSV/XLSX file. Connect, check, and disconnect the Microsoft Graph
    session from the GUI.
 
    Supported group types:
    - PIM-enabled, role-assignable security group (default)
    - Security group with assigned or dynamic membership
    - Microsoft 365 group with assigned or dynamic membership
 
    For role-assignable security groups, the script configures PIM Member
    settings and can optionally create eligible member assignments by UPN.
    The GUI can also apply the selected PIM Member settings to an existing
    role-assignable security group, and submit eligible member requests for
    existing PIM-supported security and Microsoft 365 groups.
 
    Bulk templates support group properties, PIM settings, and optional eligible
    member UPNs per row. Bulk input is validated before group creation.
    A selectable audit log records actions, results, errors, account, and tenant.
    Connection details and Graph API methods/URLs support troubleshooting.
    Report exports include session-wide connection and API diagnostics.
    Eligible scans combine PIM-managed group membership eligibility with
    active and eligible directory roles assigned to role-assignable groups.
    Permanent assignment scans discover all PIM-managed groups.
    The separate Permission Audit tab discovers all PIM-managed groups and
    inventories cross-service assignments with explicit coverage limitations.
    Each selected service has its own Excel findings and coverage worksheet;
    the PIM-Group-Assignments worksheet is the primary PIM-group access summary.
    When Purview compliance roles are selected, the Excel report also includes
    a Purview Roles worksheet containing all returned role-group memberships.
    Azure resource roles use Az.Resources to inventory active assignments across
    all visible Azure tenants and subscriptions, including management-group/root
    scopes. Excel includes an Azure IAM
    Assignments worksheet; CSV diagnostics include the same inventory. The
    Azure summary column lists roles, readable scopes, conditions and assignment
    IDs on separate lines; complete original Azure details remain in the inventory.
    Only assignments in the Graph tenant are matched to PIM groups, by object
    ID where available or by an unverified display name when the ID is missing.
    Purview matches member names to PIM group display names; this does not
    verify directory identity or infer nested membership. CSV diagnostics
    include the same Purview inventory. The audit pane shows scan progress;
    assignment results and coverage details are available in the export.
    Discovery uses a preview Graph API and requires confirmation. Optional
    Azure, Purview, Exchange and SharePoint connections require their own
    modules and read permissions; missing services are reported as not audited.
    Purview/Exchange connections are verified against the imported audit
    commands. Unusable connections trigger one sign-in retry; verification
    failures record the specific mismatch and connection metadata in the log.
 
    PIM MEMBER DEFAULTS
    - Activation maximum: 8 hours; require MFA on activation.
    - Eligible assignments expire after 365 days; permanent eligibility off.
    - Permanent active assignments off; preserve the current maximum duration.
    - Require MFA and justification on active assignment.
    - Notification settings are not changed.
 
    The PIM group description is prefixed with:
    *DO NOT ADD TO THIS GROUP* Add from PIM Assignments portal
 
    REQUIREMENTS
    - Windows PowerShell 5.1 in STA mode and network access to Microsoft Graph.
    - Microsoft.Graph.Authentication PowerShell module.
    - ImportExcel module for XLSX templates, imports, and report exports; CSV does not require it.
    - Microsoft Entra ID P2 or EMS E5 licensing for PIM.
    - Appropriate Entra directory role, generally Privileged Role Administrator
      for creating role-assignable groups and managing their PIM settings.
    - Delegated consent for User.Read, User.Read.All, Group.ReadWrite.All,
      RoleManagementPolicy.ReadWrite.AzureADGroup, and
      PrivilegedEligibilitySchedule.ReadWrite.AzureADGroup. The reports also
      request PrivilegedAssignmentSchedule.Read.AzureADGroup. Active PIM
      removal additionally requests PrivilegedAssignmentSchedule.ReadWrite.AzureADGroup;
      direct removal from role-assignable groups also requires
      RoleManagement.ReadWrite.Directory.
 
    Install modules in the PowerShell environment used to launch the GUI:
        Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
        Install-Module ImportExcel -Scope CurrentUser
 
.EXAMPLE
    powershell.exe -STA -NoProfile -File ".\PIM-Group-Manager.ps1"
 
    Run from the folder containing the script. Select Connect / Login, check
    the connection, enter the group details and settings, then confirm creation.
 
.EXAMPLE
    In the GUI, select Create CSV / XLSX template on the Bulk Create tab.
    Fill in the template, import it, and confirm the validated groups.
    Results are saved as PIM-Group-Creation-Results-yyyy-MM-dd_HHmmss.csv
    beside the imported file.
 
.NOTES
    Script Name : PIM-Group-Manager.ps1
    Author      : Keith Nail (KNail)
    Version     : 2.0.0
    Modified    : 2026-12-02
    Purpose     : Create Entra groups and configure PIM Member settings.
    Repository  : https://github.com/knail/PIM-Group-Manager

    CODE ORGANIZATION
    Startup/configuration, function definitions, GUI construction, GUI event
    handlers, GUI startup, and cleanup are grouped separately. Hash-line
    dividers distinguish major blocks; existing MARK headers/footers remain.
    Each subsection has a matching named footer. Extra blank lines separate
    completed sections and functions; no execution order is changed.
    Equals-sign dividers show nesting depth: 80 for major blocks, then 70,
    60 and 50 for progressively nested sections. Headers and footers use
    the same divider width for their section; widths exclude the "# " prefix.
    Within Functions, review validation/logging, Graph connections, group/PIM
    operations, assignment reports, cross-service audits, member actions,
    single/bulk workflows, then GUI helpers. Audit collectors are marked by
    service; module setup, progress/runspace work, collection and export have
    separate subsections. Main-window action handlers follow GUI construction.
    Drawing/layout callbacks remain beside their controls, and dialog-local
    controls/actions remain inside their owning Show-* functions.
    See README: Script organization and Review and maintenance instructions.
 
    A role-assignable group must be a security group with assigned membership.
    Creating it does not assign an Entra role; assign roles separately.
 
    Group creation, PIM policy changes, and eligible member assignments are
    separate operations. A failure may leave a group or partial changes in
    place. Review the log and Entra PIM before retrying.
 
    To retry PIM settings, enter the existing group's exact display name or
    object ID, review the settings, and select Apply PIM to existing group.
    If multiple groups share a name, use the object ID. This action does not
    create a group, assign roles, or add eligible members.
 
    PIM configuration for newly created groups waits 10 seconds for directory
    propagation. Policy settings are read back after updates. Verify the
    resulting settings and eligible assignments in Entra PIM. Policy-related
    404 responses are retried for a limited time; other errors are reported.
 
    The GUI creates an audit log in Documents by default using the name
    yyyy-MM-dd_HHmm-PIM-Group-Manager.log. A log already at that path is
    appended automatically; sessions started in the same minute share the
    file, and each entry includes a session ID. Browse to choose another
    .log file; an existing file is appended only after confirmation.
    Entries can contain group details, membership rules, and user UPNs.
    Restrict access to the log and retain it according to your policies.
    Graph changes are blocked when required audit records cannot be written.
    This local log is not tamper-proof; use Entra audit logs for authoritative
    service-side auditing.
 
    VERSION
    2.0.0 - Marks the dark-mode release and improves the active-assignment warning panel.
    1.9.3 - Refined dark-mode group and table outlines and selected-tab accent.
    1.9.2 - Softened dark-mode borders while preserving light-mode styling.
    1.9.1 - Refined dark mode, fixed bulk-create layout, and refreshed screenshots.
    1.9 - Added an optional dark appearance for application windows.
    1.8 - Refreshed button contrast, preserved export details, and updated review guidance.
    1.7 - Added selected-service module setup checks and clearer source section hierarchy.
    1.6 - Added richer audit exports, live results, and responsive three-column selections.
    1.5 - Expanded service audits and added compact two-column selections.
    1.4 - Added a bounded cross-service permission audit for PIM-managed groups.
    1.3 - Refreshed GUI layout and bulk import feedback.
 
    CHANGELOG
    2.0.0 - Marks the dark-mode release; keeps the active-assignment warning tint
            consistent in dark mode, improves heading text and border spacing,
            restores inherited control colors when returning to light mode, and
            uses muted dark styling for disabled buttons.
    1.9.3 - Added subtle dark-mode group and table outlines, blue grid
            selections, and a cyan selected-tab accent without changing light mode.
    1.9.2 - Reduced dark-mode button and tab-frame outlines while retaining
            readable text, focus indicators, and the original light appearance.
    1.9.1 - Refined dark mode with neutral charcoal and gray surfaces; kept the
            bulk preview grid and create button visible when the window is resized;
            updated the light and dark screenshots in the README.
    1.9 - Added a session-only dark mode with themed application controls and
          accessible contrast checks; Windows-owned dialogs retain system styling.
    1.8 - Updated button colors, retained principal and role scope export fields,
          restored connection export fallback and function-block organization, and
          refreshed public documentation and review guidance. Service labels and
          messages use plain language without changing export identifiers.
    1.7 - Added selected-service module checks in the audit runspace, including
          ExchangeOnlineManagement minimum-version validation and explicit approval
          before installing missing modules from PSGallery for CurrentUser or loading
          installed modules. Setup cancellation/failure stops collection with feedback.
          Added nesting-based section dividers, clearer subsections, structure checks,
          and updated review/maintenance instructions.
    1.6 - Added Azure IAM, Purview role, and Intune inventory exports; refreshed audit results.
    1.5 - Added Intune, Cloud PC, Fabric, DevOps, and Purview collection audits.
    1.4 - Added read-only service collectors, group paths, and explicit coverage.
    1.3 - Updated the GUI styling and resizing, and cleared stale bulk previews.
    1.2 - Removed environment-specific documentation references.
    1.1 - Added persistent audit records, log selection, and write safeguards.
    1.0 - Documented the current GUI, bulk creation, PIM policy configuration,
          existing-group recovery, and validation behavior.
 
.LINK
    https://github.com/knail/PIM-Group-Manager
#>

# ================================================================================
# ^^^^^ Script Information ^^^^^
# ================================================================================
################################################################################


################################################################################
# ================================================================================
# MARK: Startup and Configuration
# ================================================================================

# ======================================================================
# MARK: Prerequisites and Script Configuration
# ======================================================================
 
& {
# ============================================================
# MARK: Single-Instance Guard
# ============================================================

# Keep the guard local to this invocation so F8 cannot overwrite a running instance.
$InstanceCreated = $false
$InstanceName = 'Local\PIM-Group-Manager-' + [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
$InstanceGuard = [System.Threading.Mutex]::new($false, $InstanceName, [ref]$InstanceCreated)
if (-not $InstanceCreated)
{
    try
    {
        Write-Warning 'PIM Group Manager is already running in this Windows session. Use the existing window from the taskbar; this launch was skipped.'
        if (('System.Windows.Forms.Application' -as [type]) -and $Script:MainForm -and -not $Script:MainForm.IsDisposed)
        {
            if ($Script:MainForm.WindowState -eq [System.Windows.Forms.FormWindowState]::Minimized)
            {
                $Script:MainForm.WindowState = [System.Windows.Forms.FormWindowState]::Normal
            }
            [void]$Script:MainForm.Activate()
        }
    }
    catch
    {
        Write-Warning "Could not bring the existing window forward: $($_.Exception.Message)"
    }
    finally
    {
        $InstanceGuard.Dispose()
    }
    return
}

# ============================================================
# ^^^^^ Single-Instance Guard ^^^^^
# ============================================================


# The named handle's lifetime is the lock; mutex ownership would allow same-thread reentry.
try
{
# ============================================================
# MARK: PowerShell Host and Windows Forms Initialization
# ============================================================

$ErrorActionPreference = 'Stop'
$Script:MainForm = $null
$Script:HelpWindow = $null
 
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA')
{
    throw 'Run this GUI in STA mode: powershell.exe -STA -File .\PIM-Group-Manager.ps1'
}
 
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# ============================================================
# ^^^^^ PowerShell Host and Windows Forms Initialization ^^^^^
# ============================================================


# ============================================================
# MARK: In-App Help Content
# ============================================================

$Script:HelpContent = @'
APPEARANCE

- Select Dark mode in the header for neutral charcoal and gray application windows. Select Light mode to return to the original appearance. The choice lasts for this session only.

- Disabled buttons stay dark with muted text. Other disabled controls use light surfaces for readable Windows disabled text. Windows-owned dialogs, date pickers and window borders follow system styling.

PREREQUISITES

- Run in Windows PowerShell 5.1 with an internet connection.

- Install Microsoft.Graph.Authentication: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser

- XLSX templates, imports, and report exports need ImportExcel: Install-Module ImportExcel -Scope CurrentUser. CSV works without it.

- PIM requires Microsoft Entra ID P2 or EMS E5 licensing.

- The signed-in account needs consent for the Graph permissions listed below.

- Creating role-assignable groups and changing their PIM settings generally requires Privileged Role Administrator or equivalent permissions.

- Delegated Graph scopes requested: User.Read, User.Read.All, Group.ReadWrite.All, RoleManagementPolicy.ReadWrite.AzureADGroup, PrivilegedEligibilitySchedule.ReadWrite.AzureADGroup, and PrivilegedAssignmentSchedule.Read.AzureADGroup (for active-access reports).

PERMISSION AUDIT

- Use the separate Permission Audit tab to discover ALL PIM-managed groups, including non-role-assignable groups, and select the services to inspect. This does not change existing assignment reports or group access.

- Confirm beta/preview API use before starting: PIM inventory, Defender, Cloud PC, DevOps Graph, Purview metadata policies and Power Platform role assignments include beta/preview APIs.

- Additional Graph consent is requested only for this audit, including Intune/Cloud PC read scopes. Azure resource roles need Az.Accounts and Az.Resources; Power Platform/DevOps/Purview governance need Az.Accounts; Purview compliance/Exchange need ExchangeOnlineManagement 3.2.0 or later; Fabric needs MicrosoftPowerBIMgmt.Profile and MicrosoftPowerBIMgmt.Workspaces; SharePoint needs Microsoft.Online.SharePoint.PowerShell.

- Run Selected Queries checks required modules in the audit runspace for the selected services. If installation is needed, review the module list and approve or cancel. Approved missing modules are installed from PSGallery for CurrentUser; suitable installed modules are loaded automatically. Existing suitable versions are not updated. Installation needs internet access and may require repository/NuGet confirmation in the PowerShell host. No repository trust, execution policy or administrator rights are changed. ImportExcel remains optional and is not installed by this check.

- All services start unchecked. Select SharePoint, DevOps or Purview governance to show its URL field; separate multiple endpoints with semicolons. Services appear in three equal columns that expand with the window, with Teams/Fabric Scope collectors (no URL input) and SharePoint/DevOps/Purview URL collectors in the third column. Scroll horizontally if the window is too narrow. Bold Scope/URL labels are explained in the legend. Entra role-assignability is not required for every service security-group role.

- The on-screen audit shows a group, portal and role summary. Export for group IDs, service, roles, role groups, original scopes, states and supported parent-group paths. The primary PIM-Group-Assignments worksheet keeps GroupName, Dashboard/Portal and RoleAssignment, with each role/access assignment on its own row. Assignment queries use their own PIM Eligible Users, PIM Permanent Active Users, PIM One Group Eligible and Entra Group Roles worksheets for both standalone and shared exports. Every selected service also has its own worksheet with full collected findings and coverage, including failed or empty scans. Azure, Purview and Intune retain their additional inventory worksheets. CSV retains service findings and inventories in the diagnostics companion. A failed service/scope is Not audited, never no access.
- Collection runs on a background STA runspace so the window can be moved or minimized during sign-in and service calls. Connection changes and closing are blocked until the audit finishes. Unchecked services are marked Not selected in Coverage; Exchange roles do not include Purview compliance role groups.
- Azure sign-in disables the subscription picker for this process when supported. Azure IAM inventories active assignments across visible tenants and subscriptions, including management groups, resource groups and resources. PIM matching is limited to the Graph tenant; a display-name match without an object ID is unverified. Review coverage and identity-resolution gaps.

- Coverage is bounded: this is not a complete per-user effective-access calculation. Azure deny assignments and eligibility schedules, Purview solution-specific grants/expiry, Exchange mailbox permissions, SharePoint direct/item permissions and sharing links, Teams user/channel access, Power Platform Dataverse/app/flow permissions, and Defender legacy workload roles are not collected. Review every Coverage row.

- Additional connections are tenant-checked where the service exposes tenant identity. They remain open in this PowerShell process. Graph Disconnect closes Graph only; close the dedicated PowerShell process when finished.

- Type or browse for the export location and file name above the audit log, then use Export | Append Audit below the log selector after any assignment query or permission audit. The default is C:\Scripts\yyyy-MM-dd_HHmm-PIM-Cross-Service-Permission-Audit with an XLSX extension when ImportExcel is available, otherwise CSV. For an existing XLSX workbook, Yes appends/updates the latest scan sheets while preserving other audit sheets; No replaces the workbook; Cancel leaves it unchanged. Append requires the same verified Graph tenant and a workbook not locked by Excel. Assignment-only append preserves the existing role-assignment summary. CSV and its diagnostics support confirmed replacement only. All-eligible, permanent, one-group eligible and Entra group-role scans have separate XLSX worksheets with scan times, or snapshots in the CSV diagnostics JSON. These are separate snapshots, not a simultaneous scan. Run each query to include it; assignment changes and Graph reconnect/disconnect clear the saved scans. The permanent worksheet includes direct or temporary members marked for verification and excludes permanent-eligible findings, which belong in the eligible worksheet.

CONNECTION

1. Review the audit log path at the bottom of the window. Type or browse to select a different location and .log file name; press Enter or leave the field to apply it.

2. Click Connect / Login and sign in interactively. Grant/obtain admin consent for the requested Graph scopes.

3. Click Check connection. Group operations remain blocked unless Graph confirms the account and all required scopes.

4. Use Disconnect to sign out of the Graph session.

AUDIT LOG

- By default, the log is stored in the current user's Documents folder as yyyy-MM-dd_HHmm-PIM-Group-Manager.log. The path is chosen when the app starts; sessions launched during the same minute append to the same file, and each entry includes a session ID.

- If the default file already exists, new entries are appended. When selecting an existing file by typing or Browse, the GUI asks for confirmation first.

- Entries include UTC time, session ID, Windows and Graph accounts, tenant, group and PIM actions, outcomes, and errors.

- Entries may contain UPNs, group properties, and dynamic membership rules. Protect the file and follow retention policies.

- If logging fails, required Graph changes are blocked; earlier actions may have completed. Review the log and Entra PIM.

- The file is not tamper-proof. Use Entra audit logs as the authoritative service-side record.

CONNECTION AND API DIAGNOSTICS

- Select Details beside the connection controls to view the account, tenant, authentication type, Graph environment, client ID, context scope, granted scopes, module version, and PowerShell version. Missing context fields are shown as null or empty, not inferred.

- This script uses the global graph.microsoft.com endpoints. Displaying the Graph environment does not add support for sovereign-cloud endpoints.

- The activity log displays local date/time, the selected tab or current audit service, and the message in separate columns. Select cells and press Ctrl+C to copy them, or double-click a row to select text from the full entry. The persistent audit log remains JSON lines. Graph diagnostics include HTTP methods, URLs, outcomes, and HTTP status when returned; request bodies, headers, and credentials are not included, and pagination tokens are redacted. URLs can still contain group names, object IDs, and UPNs.

- Excel report exports include Connection and API requests worksheets with session-wide diagnostics from every executed section, including failed requests and earlier scans. Section, Caller and Service identify the source; account, tenant and captured connection scopes identify the context. Cross-service SDK reads are recorded as read operations, not as an interception of each SDK-internal HTTP request. CSV retains the same history in its -diagnostics.json companion. History covers this running session only and may include multiple tenants; filter by TenantId and timestamp. No request bodies, authentication headers or tokens are exported.

- A completed HTTP request is not proof of completed PIM provisioning. Keep diagnostics private and use Entra audit logs to verify service-side results.

ONE GROUP

1. Enter a group name. The description and mail nickname are optional; if the mail nickname is blank, the app generates one from the group name.

2. Choose a group type. PIM-enabled role-assignable security is selected by default.

3. For dynamic groups, enter an Entra membership rule. Dynamic security groups can target Users or Devices; Microsoft 365 dynamic groups support Users only. Entra validates the rule.

4. For a PIM group, review the Member policy settings. Defaults are 8-hour activation, MFA, 365-day eligible assignments, no permanent active assignments, and MFA plus justification for active assignments.

5. Optionally enter user UPNs separated by commas, semicolons, or new lines to assign as PIM-eligible members. This does not make them active members.

6. Click Create group and confirm. Newly created PIM groups wait 10 seconds for Microsoft Entra propagation before PIM settings are applied. Review the outcome in the log.

RETRY PIM SETTINGS ON AN EXISTING GROUP

1. Select the PIM-enabled role-assignable group type and enter the existing group's exact display name or object ID. The group must be cloud-only, role-assignable security with assigned membership. If multiple groups have that name, use the object ID.

2. Review the Member settings, then select Apply PIM to existing group. Check the returned group name and ID before confirming.

3. This changes policy only: it does not create a group, assign roles, or add eligible members. It can partially update settings on failure.

4. Review the log and verify the settings and any prior eligible assignments in Entra PIM.

BULK GROUPS

1. Click Create CSV / XLSX template. XLSX creation requires ImportExcel; CSV does not.

2. Fill GroupName for each row. GroupType must be PIMRoleAssignable, SecurityAssigned, SecurityDynamic, Microsoft365Assigned, or Microsoft365Dynamic.

3. For dynamic groups, set MembershipType and provide MembershipRule. Security dynamic groups can use User or Device; Microsoft 365 dynamic groups support User only.

4. PIM fields can be set per row. Use True/False values. EligibleMemberUPNs accepts semicolon-separated UPNs.

5. Import the file. The GUI validates all rows before allowing creation. Confirm the group count before changes are submitted.

6. Review the results CSV saved beside the bulk input.

ASSIGNMENTS

1. Connect to Graph, then open Assignments. In One group, enter its exact display name or object ID and select Query one group.

2. Query all eligible combines all PIM-managed groups with all role-assignable groups in the connected tenant, without a group-name filter. It shows current eligible members/owners and active/eligible directory roles assigned to groups, including groups not onboarded for PIM membership. Confirm beta discovery and any additional read consent. Scan permanent active continues to inspect permanent eligibility, active member assignments and direct members in PIM-managed groups. Permanent eligibility is not active membership. Query Entra roles remains a separate group-role report.

- In the combined query, Access=group role identifies a role assignment to the group itself. Eligible member rows are repeated per group role, with RoleFinding distinguishing active roles from roles requiring activation. Owner eligibility is not linked as inherited directory-role access. StartUtc/EndUtc describe the row's membership or group-role schedule; RoleStartUtc/RoleEndUtc retain the separate role schedule. This is not a user-effective-access certification and does not include direct user directory-role eligibility or Azure role eligibility.

- Every discovered group is queried directly for member/owner eligibility, even if it was absent from the beta PIM resource inventory. The activity log records returned, current member, current owner and future/expired counts for each group. Graph read failures stop the report instead of being treated as no eligibility. Delegated consent alone is not sufficient: the calling account must have the required group access or an active supported directory role (for role-assignable groups, Global Reader or Privileged Role Administrator, or equivalent permissions).

3. Review the results and optionally export them to Excel or CSV. Excel is the default when ImportExcel is installed. Results contain directory information; protect the exported file.

- If the permanent scan needs additional permission, choose whether to reconnect and request consent. An administrator may need to grant it.

- The Entra roles report requests RoleManagement.Read.Directory and RoleEligibilitySchedule.Read.Directory if needed. It shows active roles and returned eligible role schedules; future and expired eligibility are labeled separately. It does not evaluate user-effective access or Azure IAMC.

- The all-groups eligible grid hides principal ID and type to reduce clutter. Exports retain principal IDs, type, role IDs and scopes.

- Enter the group name or ID in One group before selecting Add eligible members or Remove members. The popup shows that group as bold, non-editable text; close it to change groups in the main window. Query one group is read-only. Removal requires selecting categories and reviewing the resolved users and group before confirming.

- Removal can request additional consent: PrivilegedAssignmentSchedule.ReadWrite.AzureADGroup for PIM active schedules, and RoleManagement.ReadWrite.Directory for direct membership of role-assignable groups.

- PIM active membership also appears in the group's direct members. Removing either can affect active access; removing eligibility may not end an activation. Owners and nested access are not removed. Check Entra after each request, especially after an error.

- Select Add eligible members to submit eligible member requests for an existing cloud-only, assigned-membership security or Microsoft 365 group. Enter the exact group name or ID in the main window, then enter one or more user UPNs in the popup separated by commas, semicolons, or new lines.

- Start defaults to now and end to one year later. Choose local start/end times or permanent eligibility if the group policy allows it. Review the group, users and schedule before confirming. The action may onboard a group to PIM.

- Role-assignable groups are included even if not onboarded to PIM. Other groups are not included. Direct members are candidates, not proof of permanence; verify in Entra. A member with a temporary PIM assignment may also have separate direct access.

IMPORTANT

- A role-assignable group must be a security group with assigned (not dynamic) membership. Entra does not allow dynamic membership for role-assignable groups.

- Creating a role-assignable group only makes it eligible to receive Entra roles. It does not assign any role. Assign the required role to the group separately in Entra PIM.

- The GUI automatically prefixes PIM group descriptions with "*DO NOT ADD TO THIS GROUP* Add from PIM Assignments portal".

- EligibleMemberUPNs creates eligible membership assignments through PIM. The group policy is configured first. A failed PIM configuration can leave the group created; the log and results file report partial completion.

- Dynamic rules are submitted to Entra as entered. Validate the rule and membership impact before creating the group.

- PIM policy changes use Microsoft Graph role-management policy APIs and are read back after updating. Verify the resulting settings in the Entra PIM portal.
'@

# ============================================================
# ^^^^^ In-App Help Content ^^^^^
# ============================================================


# ============================================================
# MARK: Initial Application State and Defaults
# ============================================================

$Script:GraphScopes = @(
    'User.Read'
    'User.Read.All'
    'Group.ReadWrite.All'
    'RoleManagementPolicy.ReadWrite.AzureADGroup'
    'PrivilegedEligibilitySchedule.ReadWrite.AzureADGroup'
)
$Script:ReportScope = 'PrivilegedAssignmentSchedule.Read.AzureADGroup'
$Script:AssignmentWriteScope = 'PrivilegedAssignmentSchedule.ReadWrite.AzureADGroup'
$Script:RoleManagementWriteScope = 'RoleManagement.ReadWrite.Directory'
$Script:ReportRows = @()
$Script:ReportMode = $null
$Script:ReportDiagnostics = $null
$Script:AssignmentReportSnapshots = @{}
$Script:CaptureReportApi = $false
$Script:ReportApiRequests = $null
$Script:SessionApiRequests = [System.Collections.Generic.List[object]]::new()
$Script:SessionConnections = [System.Collections.Generic.List[object]]::new()
$Script:PermissionAuditRows = @()
$Script:PermissionAuditDiagnostics = $null
$Script:PermissionAuditRunspace = $null
$Script:PermissionAuditMessages = $null
$Script:PermissionAuditLogContext = $null
$Script:PermissionAuditScopeFont = $null
$Script:DarkMode = $false
$Script:PermissionAuditServiceBoxes = @()
$Script:PermissionAuditServices = @(
    'Entra directory roles'
    'Azure resource RBAC'
    'Microsoft Intune RBAC'
    'Windows 365 / Cloud PC RBAC'
    'Microsoft Purview compliance RBAC'
    'Exchange Online RBAC'
    'Microsoft Defender RBAC'
    'Power Platform permissions'
    'Enterprise application role assignments'
    'Fabric / Power BI workspace roles'
    'Teams permissions'
    'SharePoint site permissions'
    'Azure DevOps permissions'
    'Purview Data Map / catalog roles'
)
$Script:PermissionAuditOptionalServices = @(
    'Fabric / Power BI workspace roles'
    'Teams permissions'
    'SharePoint site permissions'
    'Azure DevOps permissions'
    'Purview Data Map / catalog roles'
)
$Script:BulkRows = @()
$Script:BulkPath = ''
$Script:ConnectionStatusLabel = $null
$Script:MainForm = $null
$Script:HelpWindow = $null
$Script:GroupTypeBox = $null
$Script:PreviousGroupTypeIndex = 0
$Script:MembershipTypeBox = $null
$Script:MembershipRuleBox = $null
$Script:MembershipTypeLabel = $null
$Script:MembershipRuleLabel = $null
$Script:PimGroupBox = $null
$Script:EligibleMembersBox = $null
$Script:EligibleMembersLabel = $null
$Script:GroupNameBox = $null
$Script:ExistingGroupIdBox = $null
$Script:ExistingGroupIdLabel = $null
$Script:ExistingGroupHint = $null
$Script:ApplyExistingButton = $null
$Script:DescriptionBox = $null
$Script:MailNicknameBox = $null
$Script:ActivationHoursBox = $null
$Script:EligibilityDaysBox = $null
$Script:ActiveAssignmentDaysBox = $null
$Script:RequireMfaActivationBox = $null
$Script:RequireMfaActiveBox = $null
$Script:RequireJustificationActiveBox = $null
$Script:AllowPermanentEligibleBox = $null
$Script:AllowPermanentActiveBox = $null
$Script:BulkPathBox = $null
$Script:BulkGrid = $null
$Script:BulkCreateButton = $null
$Script:LogBox = $null
$Script:AuditPathBox = $null
$Script:AuditStatusLabel = $null
$Script:AuditBrowseButton = $null
$Script:AuditSessionId = [guid]::NewGuid().ToString()
$Script:AuditAccount = 'Not connected'
$Script:AuditTenant = 'Unknown'
$Script:AuditFailure = $null
$AuditDirectory = [Environment]::GetFolderPath('MyDocuments')
$Script:AuditPath = if ([string]::IsNullOrWhiteSpace($AuditDirectory)) { '' } else {
    Join-Path $AuditDirectory ("{0}-PIM-Group-Manager.log" -f (Get-Date -Format 'yyyy-MM-dd_HHmm'))
}
$Script:TabControl = $null
$Script:TemplateColumns = @(
    'GroupName'
    'Description'
    'MailNickname'
    'GroupType'
    'MembershipType'
    'MembershipRule'
    'ActivationMaxHours'
    'RequireMFAOnActivation'
    'RequireMFAOnActiveAssignment'
    'RequireJustificationOnActiveAssignment'
    'AllowPermanentEligibleAssignments'
    'EligibleAssignmentDays'
    'AllowPermanentActiveAssignments'
    'ActiveAssignmentDays'
    'EligibleMemberUPNs'
)
 
$Script:GroupTypeOptions = @(
    'PIMRoleAssignable'
    'SecurityAssigned'
    'SecurityDynamic'
    'Microsoft365Assigned'
    'Microsoft365Dynamic'
)

# ============================================================
# ^^^^^ Initial Application State and Defaults ^^^^^
# ============================================================


# ======================================================================
# ^^^^^ Prerequisites and Script Configuration ^^^^^
# ======================================================================


# ================================================================================
# ^^^^^ Startup and Configuration ^^^^^
# ================================================================================
################################################################################


################################################################################
# ================================================================================
# MARK: Functions
# ================================================================================

# ======================================================================
# MARK: Validation and Group Configuration Helpers
# ======================================================================

# ============================================================
# MARK: UI Messages and Audit Logging
# ============================================================

function Show-Message
{
    param
    (
        [Parameter(Mandatory = $true)]
        [System.String]$Message,
 
        [System.String]$Title = 'PIM Group Manager',
 
        [System.Windows.Forms.MessageBoxIcon]$Icon = [System.Windows.Forms.MessageBoxIcon]::Information
    )
 
    [void][System.Windows.Forms.MessageBox]::Show(
        $Script:MainForm,
        $Message,
        $Title,
        [System.Windows.Forms.MessageBoxButtons]::OK,
        $Icon
    )
}


function Get-PermissionAuditDisplayName
{
    param([string]$Service)
    switch ($Service)
    {
        'Azure resource RBAC' { 'Azure resource roles' }
        'Microsoft Intune RBAC' { 'Microsoft Intune roles' }
        'Windows 365 / Cloud PC RBAC' { 'Windows 365 / Cloud PC roles' }
        'Microsoft Purview compliance RBAC' { 'Microsoft Purview compliance roles' }
        'Exchange Online RBAC' { 'Exchange Online roles' }
        'Microsoft Defender RBAC' { 'Microsoft Defender roles' }
        default { $Service }
    }
}


function Add-UiLogEntry
{
    param([datetime]$Timestamp, [string]$Context, [string]$Message)
    if (-not $Script:LogBox) { return }
    $RowIndex = $Script:LogBox.Rows.Add($Timestamp.ToString('yyyy-MM-dd HH:mm:ss'), (Get-PermissionAuditDisplayName -Service $Context), $Message)
    if ($Script:LogBox.Visible -and $Script:LogBox.IsHandleCreated)
    {
        $Script:LogBox.FirstDisplayedScrollingRowIndex = $RowIndex
    }
    $Script:LogBox.Refresh()
}


function Write-UiLog
{
    param
    (
        [Parameter(Mandatory = $true)]
        [System.String]$Message,

        [string]$Context,
        [datetime]$Timestamp = (Get-Date),
        [switch]$Required
    )

    if ([string]::IsNullOrWhiteSpace($Context))
    {
        $Context = if ($Script:PermissionAuditLogContext) { $Script:PermissionAuditLogContext }
            elseif ($null -ne $Script:PermissionAuditMessages) { 'Permission Audit' }
            elseif ($Script:TabControl -and $Script:TabControl.SelectedTab) { $Script:TabControl.SelectedTab.Text }
            else { 'Application' }
    }
    if ($null -ne $Script:PermissionAuditMessages)
    {
        $Script:PermissionAuditMessages.Enqueue([pscustomobject]@{ Kind = 'Log'; Message = $Message; Context = $Context; Timestamp = $Timestamp; Required = [bool]$Required })
        return
    }

    Add-UiLogEntry -Timestamp $Timestamp -Context $Context -Message $Message
 
    try
    {
        if ([string]::IsNullOrWhiteSpace($Script:AuditPath) -or
            -not [System.IO.Path]::IsPathRooted($Script:AuditPath) -or
            [System.IO.Path]::GetExtension($Script:AuditPath) -ne '.log')
        {
            throw 'Select an absolute path ending in .log.'
        }
        $Entry = [ordered]@{
            timestampUtc = [DateTime]::UtcNow.ToString('o')
            sessionId = $Script:AuditSessionId
            computer = [Environment]::MachineName
            windowsUser = '{0}\{1}' -f [Environment]::UserDomainName, [Environment]::UserName
            account = $Script:AuditAccount
            tenantId = $Script:AuditTenant
            message = $Message
        } | ConvertTo-Json -Compress -Depth 10
        [System.IO.File]::AppendAllText($Script:AuditPath, $Entry + [Environment]::NewLine, [System.Text.UTF8Encoding]::new($false))
        $Script:AuditFailure = $null
        if ($Script:AuditStatusLabel)
        {
            $Script:AuditStatusLabel.Text = 'Audit log'
            Set-UiStatusColor -Control $Script:AuditStatusLabel -Color ([System.Drawing.Color]::Black)
        }
    }
    catch
    {
        $Script:AuditFailure = "Cannot write audit log '$($Script:AuditPath)': $($_.Exception.Message)"
        if ($Script:AuditStatusLabel)
        {
            $Script:AuditStatusLabel.Text = 'LOG ERROR'
            Set-UiStatusColor -Control $Script:AuditStatusLabel -Color ([System.Drawing.Color]::DarkRed)
        }
        Add-UiLogEntry -Timestamp (Get-Date) -Context 'Audit log' -Message $Script:AuditFailure
        if ($Required)
        {
            throw "$($Script:AuditFailure) No further changes will be submitted until logging is restored."
        }
    }
}
 
# ============================================================
# ^^^^^ UI Messages and Audit Logging ^^^^^
# ============================================================


# ============================================================
# MARK: Input Conversion and Group Configuration
# ============================================================

function Get-RowValue
{
    param
    (
        [Parameter(Mandatory = $true)]
        [System.Object]$Row,
 
        [Parameter(Mandatory = $true)]
        [System.String]$Name
    )
 
    $Property = $Row.PSObject.Properties[$Name]
    if ($null -eq $Property)
    {
        return $null
    }
 
    return $Property.Value
}


function ConvertTo-BooleanSetting
{
    param
    (
        [AllowNull()]
        [System.Object]$Value,
 
        [Parameter(Mandatory = $true)]
        [System.String]$FieldName,
 
        [System.Boolean]$DefaultValue
    )
 
    if ($null -eq $Value -or [System.String]::IsNullOrWhiteSpace([System.String]$Value))
    {
        return $DefaultValue
    }
 
    $ParsedValue = $false
    if (-not [System.Boolean]::TryParse(([System.String]$Value).Trim(), [ref]$ParsedValue))
    {
        throw "The '$FieldName' value '$Value' must be True or False."
    }
 
    return $ParsedValue
}


function ConvertTo-IntegerSetting
{
    param
    (
        [AllowNull()]
        [System.Object]$Value,
 
        [Parameter(Mandatory = $true)]
        [System.String]$FieldName,
 
        [Parameter(Mandatory = $true)]
        [System.Int32]$Minimum,
 
        [Parameter(Mandatory = $true)]
        [System.Int32]$Maximum,
 
        [Parameter(Mandatory = $true)]
        [System.Int32]$DefaultValue,
 
        [System.Boolean]$AllowBlank = $false
    )
 
    if ($null -eq $Value -or [System.String]::IsNullOrWhiteSpace([System.String]$Value))
    {
        if ($AllowBlank)
        {
            return $null
        }
 
        return $DefaultValue
    }
 
    $ParsedValue = 0
    if (-not [System.Int32]::TryParse(([System.String]$Value).Trim(), [ref]$ParsedValue))
    {
        throw "The '$FieldName' value '$Value' must be a whole number."
    }
 
    if ($ParsedValue -lt $Minimum -or $ParsedValue -gt $Maximum)
    {
        throw "The '$FieldName' value must be between $Minimum and $Maximum."
    }
 
    return $ParsedValue
}


function Get-DescriptionForGroupType
{
    param
    (
        [Parameter(Mandatory = $true)]
        [System.String]$GroupType,
 
        [AllowEmptyString()]
        [System.String]$Description
    )
 
    $PimPrefix = '*DO NOT ADD TO THIS GROUP* Add from PIM Assignments portal'
    if ($GroupType -ne 'PIMRoleAssignable')
    {
        return $Description.Trim()
    }
 
    if ([System.String]::IsNullOrWhiteSpace($Description))
    {
        return $PimPrefix
    }
 
    if ($Description.StartsWith($PimPrefix, [System.StringComparison]::OrdinalIgnoreCase))
    {
        return $Description.Trim()
    }
 
    return "$PimPrefix | $($Description.Trim())"
}


function Get-SafeMailNickname
{
    param([Parameter(Mandatory = $true)][System.String]$DisplayName)
 
    $Nickname = $DisplayName -replace '[^A-Za-z0-9._-]', ''
    $Nickname = $Nickname.Trim('.', '-', '_')
    if ([System.String]::IsNullOrWhiteSpace($Nickname))
    {
        throw 'MailNickname must contain at least one letter or number.'
    }
 
    if ($Nickname.Length -gt 64)
    {
        $Nickname = $Nickname.Substring(0, 64)
    }
 
    return $Nickname
}


function ConvertTo-EligibleMemberUPNs
{
    param([AllowEmptyString()][string]$Text)

    $Seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $EligibleMemberUPNs = [System.Collections.Generic.List[string]]::new()
    foreach ($Entry in ($Text -split '[;,\r\n]+'))
    {
        $Upn = $Entry.Trim()
        if ([string]::IsNullOrWhiteSpace($Upn)) { continue }
        if ($Upn -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$')
        {
            throw "EligibleMemberUPNs contains an invalid UPN: $Upn"
        }
        if ($Seen.Add($Upn)) { $EligibleMemberUPNs.Add($Upn) }
    }
    return $EligibleMemberUPNs.ToArray()
}


function ConvertTo-GroupConfiguration
{
    param([Parameter(Mandatory = $true)][System.Object]$Row)
 
    $GroupName = ([System.String](Get-RowValue -Row $Row -Name 'GroupName')).Trim()
    if ([System.String]::IsNullOrWhiteSpace($GroupName))
    {
        throw 'GroupName is required.'
    }
 
    if ($GroupName -eq '__REPLACE_ME__')
    {
        throw 'Replace the XLSX template placeholder GroupName before creating groups.'
    }
 
    $GroupType = [System.String](Get-RowValue -Row $Row -Name 'GroupType')
    if ([System.String]::IsNullOrWhiteSpace($GroupType))
    {
        throw "GroupType is required. Choose one of: $($Script:GroupTypeOptions -join ', ')."
    }
 
    if ($Script:GroupTypeOptions -notcontains $GroupType)
    {
        throw "Unsupported GroupType '$GroupType'. Use: $($Script:GroupTypeOptions -join ', ')."
    }
 
    $Description = Get-DescriptionForGroupType -GroupType $GroupType -Description ([System.String](Get-RowValue -Row $Row -Name 'Description'))
    $MailNickname = [System.String](Get-RowValue -Row $Row -Name 'MailNickname')
    if ([System.String]::IsNullOrWhiteSpace($MailNickname))
    {
        $MailNickname = Get-SafeMailNickname -DisplayName $GroupName
    }
    elseif ($MailNickname -notmatch '^[A-Za-z0-9._-]{1,64}$')
    {
        throw 'MailNickname must contain 1-64 letters, numbers, periods, underscores, or hyphens.'
    }
 
    $IsDynamic = $GroupType -in @('SecurityDynamic', 'Microsoft365Dynamic')
    $IsMicrosoft365 = $GroupType -in @('Microsoft365Assigned', 'Microsoft365Dynamic')
    $MembershipType = [System.String](Get-RowValue -Row $Row -Name 'MembershipType')
    if ([System.String]::IsNullOrWhiteSpace($MembershipType))
    {
        $MembershipType = 'User'
    }
 
    if ($MembershipType -notin @('User', 'Device'))
    {
        throw "MembershipType '$MembershipType' must be User or Device."
    }
 
    if ($IsMicrosoft365 -and $MembershipType -eq 'Device')
    {
        throw 'Microsoft 365 groups support user membership only.'
    }
 
    $MembershipRule = [System.String](Get-RowValue -Row $Row -Name 'MembershipRule')
    if ($IsDynamic -and [System.String]::IsNullOrWhiteSpace($MembershipRule))
    {
        throw 'MembershipRule is required for a dynamic group.'
    }
 
    $EligibleMemberText = [System.String](Get-RowValue -Row $Row -Name 'EligibleMemberUPNs')
    $EligibleMemberUPNs = @(ConvertTo-EligibleMemberUPNs -Text $EligibleMemberText)
 
    if ($EligibleMemberUPNs.Count -gt 0 -and $GroupType -ne 'PIMRoleAssignable')
    {
        throw 'EligibleMemberUPNs can only be used with a PIM-enabled role-assignable group.'
    }
 
    $ActivationMaxHours = ConvertTo-IntegerSetting `
        -Value (Get-RowValue -Row $Row -Name 'ActivationMaxHours') `
        -FieldName 'ActivationMaxHours' -Minimum 1 -Maximum 24 -DefaultValue 8
    $EligibleAssignmentDays = ConvertTo-IntegerSetting `
        -Value (Get-RowValue -Row $Row -Name 'EligibleAssignmentDays') `
        -FieldName 'EligibleAssignmentDays' -Minimum 1 -Maximum 3650 -DefaultValue 365
    $ActiveAssignmentDays = ConvertTo-IntegerSetting `
        -Value (Get-RowValue -Row $Row -Name 'ActiveAssignmentDays') `
        -FieldName 'ActiveAssignmentDays' -Minimum 1 -Maximum 3650 -DefaultValue 365 -AllowBlank $true
 
    return [PSCustomObject]@{
        GroupName                         = $GroupName
        Description                       = $Description
        MailNickname                      = $MailNickname
        GroupType                         = $GroupType
        IsDynamic                         = $IsDynamic
        IsMicrosoft365                    = $IsMicrosoft365
        MembershipType                    = $MembershipType
        MembershipRule                    = $MembershipRule.Trim()
        ActivationMaxHours                = $ActivationMaxHours
        RequireMFAOnActivation            = ConvertTo-BooleanSetting (Get-RowValue -Row $Row -Name 'RequireMFAOnActivation') 'RequireMFAOnActivation' $true
        RequireMFAOnActiveAssignment      = ConvertTo-BooleanSetting (Get-RowValue -Row $Row -Name 'RequireMFAOnActiveAssignment') 'RequireMFAOnActiveAssignment' $true
        RequireJustificationOnActiveAssignment = ConvertTo-BooleanSetting (Get-RowValue -Row $Row -Name 'RequireJustificationOnActiveAssignment') 'RequireJustificationOnActiveAssignment' $true
        AllowPermanentEligibleAssignments = ConvertTo-BooleanSetting (Get-RowValue -Row $Row -Name 'AllowPermanentEligibleAssignments') 'AllowPermanentEligibleAssignments' $false
        EligibleAssignmentDays            = $EligibleAssignmentDays
        AllowPermanentActiveAssignments   = ConvertTo-BooleanSetting (Get-RowValue -Row $Row -Name 'AllowPermanentActiveAssignments') 'AllowPermanentActiveAssignments' $false
        ActiveAssignmentDays              = $ActiveAssignmentDays
        EligibleMemberUPNs                = $EligibleMemberUPNs
    }
}
 
# ============================================================
# ^^^^^ Input Conversion and Group Configuration ^^^^^
# ============================================================


# ======================================================================
# ^^^^^ Validation and Group Configuration Helpers ^^^^^
# ======================================================================


# ======================================================================
# MARK: Microsoft Graph Connection
# ======================================================================
 
function Get-GraphContext
{
    if (-not (Get-Module -Name Microsoft.Graph.Authentication))
    {
        Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    }
 
    $Context = Get-MgContext
    if ($Context)
    {
        $Script:AuditAccount = $Context.Account
        $Script:AuditTenant = $Context.TenantId
        [void](Get-GraphConnectionDetails -Context $Context)
    }
    return $Context
}

function Get-DiagnosticContext
{
    $Stack = @(Get-PSCallStack | Where-Object {
        $_.FunctionName -notin @('Get-DiagnosticContext', 'Get-GraphContext', 'Get-GraphConnectionDetails',
            'Invoke-LoggedGraphRequest', 'Invoke-PimGraphRequest', 'Invoke-PermissionAuditRead',
            'Add-PermissionAuditConnection', 'Add-SessionDiagnostic', 'Get-GraphCollection') -and
        $_.FunctionName -ne '<ScriptBlock>'
    })
    $Caller = if ($Stack.Count -gt 0) { $Stack[0].FunctionName } else { 'Application' }
    $Section = if ($Script:PermissionAuditLogContext -or $null -ne $Script:PermissionAuditMessages) { 'Permission Audit' }
        elseif ($Stack.FunctionName -contains 'Invoke-AssignmentReport') { 'Assignments' }
        elseif ($Stack.FunctionName -contains 'Invoke-BulkCreate') { 'Bulk Create' }
        elseif ($Stack.FunctionName -contains 'Invoke-CreateGroupWorkflow') { 'Create One Group' }
        elseif ($Stack.FunctionName -contains 'Show-AddEligibleMembers' -or $Stack.FunctionName -contains 'Show-RemoveMembers') { 'Assignments' }
        elseif ($Caller -in @('Connect-ToGraph', 'Test-GraphConnection', 'Show-GraphConnectionDetails')) { 'Graph Connection' }
        elseif ($Script:TabControl -and $Script:TabControl.SelectedTab) { $Script:TabControl.SelectedTab.Text }
        else { 'Application' }
    [pscustomobject]@{
        Section = $Section
        Caller = $Caller
        Service = if ($Script:PermissionAuditLogContext) { $Script:PermissionAuditLogContext } else { 'Microsoft Graph' }
    }
}

function Add-SessionDiagnostic
{
    param([ValidateSet('ApiRequest', 'Connection')][string]$Kind, [object]$Entry)
    if ($null -ne $Script:PermissionAuditMessages)
    {
        $Script:PermissionAuditMessages.Enqueue([pscustomobject]@{ Kind = 'Diagnostic'; DiagnosticKind = $Kind; Entry = $Entry })
        return
    }
    if ($Kind -eq 'ApiRequest')
    {
        if ($null -eq $Script:SessionApiRequests) { $Script:SessionApiRequests = [System.Collections.Generic.List[object]]::new() }
        $Script:SessionApiRequests.Add($Entry)
    }
    else
    {
        if ($null -eq $Script:SessionConnections) { $Script:SessionConnections = [System.Collections.Generic.List[object]]::new() }
        $Script:SessionConnections.Add($Entry)
    }
}


function Get-GraphConnectionDetails
{
    param([Parameter(Mandatory = $true)]$Context)

    $Module = Get-Module -Name Microsoft.Graph.Authentication
    $Origin = Get-DiagnosticContext
    $Details = [pscustomobject][ordered]@{
        CapturedUtc = [datetime]::UtcNow.ToString('o')
        Section = $Origin.Section
        Caller = $Origin.Caller
        Service = 'Microsoft Graph'
        Account = $Context.Account
        TenantId = $Context.TenantId
        AuthType = $Context.AuthType
        Environment = $Context.Environment
        ApiHost = 'graph.microsoft.com'
        ClientId = $Context.ClientId
        ContextScope = $Context.ContextScope
        Scopes = @($Context.Scopes | Sort-Object -Unique)
        GraphAuthenticationVersion = [string]$Module.Version
        PowerShellVersion = $PSVersionTable.PSVersion.ToString()
    }
    Add-SessionDiagnostic -Kind Connection -Entry $Details
    return $Details
}


function Show-GraphConnectionDetails
{
    $Context = Get-GraphContext
    if ($null -eq $Context -or [string]::IsNullOrWhiteSpace($Context.Account))
    {
        throw 'Connect to Microsoft Graph before viewing connection details.'
    }
    $Details = Get-GraphConnectionDetails -Context $Context
    Write-UiLog "Graph connection details: $($Details | ConvertTo-Json -Depth 5 -Compress)"
    $Dialog = New-Object System.Windows.Forms.Form
    try
    {
        $Dialog.Text = 'Microsoft Graph connection details'
        $Dialog.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
        $Dialog.Size = New-Object System.Drawing.Size(760, 560)
        $Dialog.Padding = New-Object System.Windows.Forms.Padding(12)
        $TextBox = Add-UiTextBox -Parent $Dialog -X 12 -Y 12 -Width 710 -Height 500 -Multiline $true
        $TextBox.Dock = [System.Windows.Forms.DockStyle]::Fill
        $TextBox.ReadOnly = $true
        $TextBox.Text = $Details | ConvertTo-Json -Depth 5
        $Dialog.Add_Shown({ $TextBox.Select(0, 0) }.GetNewClosure())
        if ($Script:DarkMode) { Set-UiTheme -Control $Dialog -Dark $true }
        [void]$Dialog.ShowDialog($Script:MainForm)
    }
    finally { $Dialog.Dispose() }
}


function Get-GraphRequestLogUri
{
    param([Parameter(Mandatory = $true)][string]$Uri)
    return $Uri -replace '(?i)([?&](?:%24|\$)?(?:skiptoken|deltatoken|continuationtoken|access_token|token|client_secret|assertion|code)=)[^&]*', '$1[REDACTED]'
}


function Invoke-LoggedGraphRequest
{
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][ValidateSet('GET', 'POST', 'PATCH', 'DELETE')][string]$Method,
        [Parameter(Mandatory = $true)][string]$Uri,
        [AllowNull()][object]$Body,
        [string]$ContentType = 'application/json',
        [switch]$SkipHttpErrorCheck,
        [string]$StatusCodeVariable
    )

    $Origin = Get-DiagnosticContext
    $Entry = [pscustomobject][ordered]@{
        TimestampUtc = [datetime]::UtcNow.ToString('o')
        Section = $Origin.Section
        Caller = $Origin.Caller
        Service = $Origin.Service
        Account = $Script:AuditAccount
        TenantId = $Script:AuditTenant
        Method = $Method
        Uri = Get-GraphRequestLogUri -Uri $Uri
        HttpStatusCode = $null
        Outcome = 'Pending'
    }
    Write-UiLog -Message "Graph API request: $Method $($Entry.Uri)" -Required:($Method -ne 'GET')
    $StatusCode = $null
    $Parameters = @{
        Method = $Method
        Uri = $Uri
        StatusCodeVariable = 'StatusCode'
        SkipHttpErrorCheck = $SkipHttpErrorCheck
        ErrorAction = 'Stop'
    }
    if ($PSBoundParameters.ContainsKey('Body'))
    {
        $Parameters.Body = $Body
        $Parameters.ContentType = $ContentType
    }
    try
    {
        $Response = Invoke-MgGraphRequest @Parameters
        $Entry.HttpStatusCode = $StatusCode
        $Entry.Outcome = if ($null -ne $StatusCode -and ([int]$StatusCode -lt 200 -or [int]$StatusCode -ge 300)) { 'HTTP error' } else { 'Completed' }
        return $Response
    }
    catch
    {
        $Entry.HttpStatusCode = $StatusCode
        $Entry.Outcome = 'Failed'
        throw
    }
    finally
    {
        if ($StatusCodeVariable) { Set-Variable -Name $StatusCodeVariable -Value $StatusCode -Scope 1 }
        if ($Script:CaptureReportApi) { $Script:ReportApiRequests.Add($Entry) }
        Add-SessionDiagnostic -Kind ApiRequest -Entry $Entry
        Write-UiLog -Message "Graph API result: $Method $($Entry.Uri); outcome: $($Entry.Outcome); HTTP status: $($Entry.HttpStatusCode)" -Required:($Method -ne 'GET')
    }
}


function Connect-ToGraph
{
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication))
    {
        throw 'Microsoft.Graph.Authentication is not installed. Run: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
    }
 
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    Connect-MgGraph -Scopes ($Script:GraphScopes + $Script:ReportScope) -ContextScope Process -ErrorAction Stop
    Test-GraphConnection
}


function Test-GraphConnection
{
    $Context = Get-GraphContext
    if ($null -eq $Context -or [System.String]::IsNullOrWhiteSpace($Context.Account))
    {
        throw 'No Microsoft Graph account is connected.'
    }
 
    $Me = Invoke-LoggedGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/me?$select=id,userPrincipalName' -ErrorAction Stop
    $Script:AuditAccount = $Me.userPrincipalName
    $Script:AuditTenant = $Context.TenantId
    $Details = Get-GraphConnectionDetails -Context $Context
    Write-UiLog "Graph connection details: $($Details | ConvertTo-Json -Depth 5 -Compress)"
    $MissingScopes = @($Script:GraphScopes | Where-Object { $Context.Scopes -notcontains $_ })
    $ScopeNote = if ($MissingScopes.Count -gt 0) { " Missing consented scopes: $($MissingScopes -join ', ')." } else { '' }
    if (-not (Test-ReportAssignmentScope -Context $Context)) { $ScopeNote += ' Permanent scan permission missing.' }
    $Script:ConnectionStatusLabel.Text = "Connected: $($Me.userPrincipalName) | Tenant: $($Context.TenantId)$ScopeNote"
    $StatusColor = if ($MissingScopes.Count -gt 0 -or -not (Test-ReportAssignmentScope -Context $Context)) { [System.Drawing.Color]::DarkOrange } else { [System.Drawing.Color]::DarkGreen }
    Set-UiStatusColor -Control $Script:ConnectionStatusLabel -Color $StatusColor
 
    if ($MissingScopes.Count -gt 0)
    {
        Write-UiLog "Graph connectivity succeeded, but the token is missing: $($MissingScopes -join ', '). Reconnect and consent."
        return $false
    }
 
    Write-UiLog "Graph connection check succeeded for $($Me.userPrincipalName)."
    return $true
}


function Assert-GraphReady
{
    $Context = Get-GraphContext
    if ($null -eq $Context -or [System.String]::IsNullOrWhiteSpace($Context.Account))
    {
        throw 'Connect to Microsoft Graph and check the connection before creating groups.'
    }
 
    $Script:AuditAccount = $Context.Account
    $Script:AuditTenant = $Context.TenantId
    $MissingScopes = @($Script:GraphScopes | Where-Object { $Context.Scopes -notcontains $_ })
    if ($MissingScopes.Count -gt 0)
    {
        throw "Reconnect to Microsoft Graph and consent to: $($MissingScopes -join ', ')."
    }
}
 
# ======================================================================
# ^^^^^ Microsoft Graph Connection ^^^^^
# ======================================================================


# ======================================================================
# MARK: Entra Group Creation
# ======================================================================
 
function New-EntraGroup
{
    param([Parameter(Mandatory = $true)][System.Object]$Configuration)
 
    $Body = [ordered]@{
        displayName     = $Configuration.GroupName
        description     = $Configuration.Description
        mailNickname    = $Configuration.MailNickname
        mailEnabled     = [bool]$Configuration.IsMicrosoft365
        securityEnabled = [bool](-not $Configuration.IsMicrosoft365)
        groupTypes      = @()
    }
 
    if ($Configuration.GroupType -eq 'PIMRoleAssignable')
    {
        $Body.isAssignableToRole = $true
    }
 
    if ($Configuration.IsMicrosoft365)
    {
        $Body.groupTypes += 'Unified'
    }
 
    if ($Configuration.IsDynamic)
    {
        $Body.groupTypes += 'DynamicMembership'
        $Body.membershipRule = $Configuration.MembershipRule
        $Body.membershipRuleProcessingState = 'On'
    }
 
    $ConfigurationJson = $Configuration | ConvertTo-Json -Compress -Depth 8
    Write-UiLog -Message "Submitting group creation: $ConfigurationJson" -Required
    try
    {
        $Response = Invoke-LoggedGraphRequest `
            -Method POST `
            -Uri 'https://graph.microsoft.com/v1.0/groups' `
            -Body ($Body | ConvertTo-Json -Depth 8) `
            -ContentType 'application/json' `
            -ErrorAction Stop
    }
    catch
    {
        throw "Graph group creation failed: $($_.Exception.Message) $($_.ErrorDetails.Message)"
    }
 
    if ([System.String]::IsNullOrWhiteSpace($Response.id))
    {
        throw "Microsoft Graph returned no group ID for '$($Configuration.GroupName)'."
    }
 
    return $Response
}
 
# ======================================================================
# ^^^^^ Entra Group Creation ^^^^^
# ======================================================================


# ======================================================================
# MARK: PIM Member Policy and Existing Group Recovery
# ======================================================================
 
function Invoke-PimGraphRequest
{
    param
    (
        [Parameter(Mandatory = $true)]
        [ValidateSet('GET', 'PATCH')]
        [System.String]$Method,
 
        [Parameter(Mandatory = $true)]
        [System.String]$Uri,
 
        [AllowNull()]
        [System.Collections.IDictionary]$Body
    )
 
    $LogUri = Get-GraphRequestLogUri -Uri $Uri
    $StatusCode = $null
    $Parameters = @{
        Method = $Method
        Uri = $Uri
        SkipHttpErrorCheck = $true
        StatusCodeVariable = 'StatusCode'
        ErrorAction = 'Stop'
    }
    if ($null -ne $Body)
    {
        $Parameters.Body = $Body | ConvertTo-Json -Depth 10
        $Parameters.ContentType = 'application/json'
    }
    try
    {
        $Response = Invoke-LoggedGraphRequest @Parameters
    }
    catch
    {
        throw "PIM Graph $Method $LogUri failed: $($_.Exception.Message) $($_.ErrorDetails.Message)"
    }
    if ($null -eq $StatusCode)
    {
        throw "PIM Graph $Method $LogUri returned no HTTP status; the result cannot be verified."
    }
    if ([int]$StatusCode -lt 200 -or [int]$StatusCode -ge 300)
    {
        $Message = "PIM Graph $Method $LogUri returned HTTP $StatusCode"
        if ($Response.error)
        {
            $Message += ': ' + ($Response.error | ConvertTo-Json -Depth 10 -Compress)
        }
        elseif ($Response)
        {
            $Message += ": $Response"
        }
        $Exception = New-Object System.Exception($Message)
        $Exception.Data['HttpStatusCode'] = [int]$StatusCode
        throw $Exception
    }
    return $Response
}


function Get-PimMemberPolicyAssignment
{
    param([Parameter(Mandatory = $true)][System.String]$GroupId)
 
    $Filter = "scopeId eq '$GroupId' and scopeType eq 'Group'"
    $Uri = 'https://graph.microsoft.com/v1.0/policies/roleManagementPolicyAssignments?$filter=' + [uri]::EscapeDataString($Filter)
    $Response = Invoke-PimGraphRequest -Method GET -Uri $Uri
    $Assignments = @($Response.value | Where-Object { $_.roleDefinitionId -eq 'member' })
 
    if ($Assignments.Count -ne 1 -or [System.String]::IsNullOrWhiteSpace($Assignments[0].policyId))
    {
        $Exception = New-Object System.Exception("Could not resolve exactly one PIM Member policy assignment for group $GroupId (found $($Assignments.Count)).")
        if ($Assignments.Count -eq 0)
        {
            $Exception.Data['HttpStatusCode'] = 404
        }
        throw $Exception
    }
 
    return $Assignments[0]
}


function Get-PimPolicyRule
{
    param
    (
        [Parameter(Mandatory = $true)]
        [System.String]$PolicyId,
 
        [Parameter(Mandatory = $true)]
        [System.String]$RuleId
    )
 
    $Uri = "https://graph.microsoft.com/v1.0/policies/roleManagementPolicies/$PolicyId/rules/$RuleId"
    return Invoke-PimGraphRequest -Method GET -Uri $Uri
}


function Set-PimPolicyRule
{
    param
    (
        [Parameter(Mandatory = $true)]
        [System.String]$GroupId,
 
        [Parameter(Mandatory = $true)]
        [System.String]$PolicyId,
 
        [Parameter(Mandatory = $true)]
        [System.String]$RuleId,
 
        [Parameter(Mandatory = $true)]
        [System.Collections.IDictionary]$Body
    )
 
    $Uri = "https://graph.microsoft.com/v1.0/policies/roleManagementPolicies/$PolicyId/rules/$RuleId"
    $RuleJson = $Body | ConvertTo-Json -Compress -Depth 10
    Write-UiLog -Message "Submitting PIM rule '$RuleId' for group $GroupId, policy ${PolicyId}: $RuleJson" -Required
    Invoke-PimGraphRequest -Method PATCH -Uri $Uri -Body $Body | Out-Null
    Write-UiLog -Message "PIM rule '$RuleId' updated for group $GroupId, policy $PolicyId." -Required
}


function Update-PimEnablementRule
{
    param
    (
        [Parameter(Mandatory = $true)]
        [System.String]$GroupId,
 
        [Parameter(Mandatory = $true)]
        [System.String]$RuleId,
 
        [Parameter(Mandatory = $true)]
        [System.String[]]$ManagedRequirements,
 
        [Parameter(Mandatory = $true)]
        [System.Collections.IDictionary]$DesiredRequirements
    )
 
    $Assignment = Get-PimMemberPolicyAssignment -GroupId $GroupId
    $CurrentRule = Get-PimPolicyRule -PolicyId $Assignment.policyId -RuleId $RuleId
    $EnabledRules = [System.Collections.Generic.List[System.String]]::new()
    foreach ($EnabledRule in @($CurrentRule.enabledRules))
    {
        if (-not [System.String]::IsNullOrWhiteSpace([System.String]$EnabledRule) -and $ManagedRequirements -notcontains [System.String]$EnabledRule)
        {
            $EnabledRules.Add([System.String]$EnabledRule)
        }
    }
 
    foreach ($Requirement in $ManagedRequirements)
    {
        if ($DesiredRequirements[$Requirement] -and -not $EnabledRules.Contains($Requirement))
        {
            $EnabledRules.Add($Requirement)
        }
    }
 
    $Body = [ordered]@{
        '@odata.type' = '#microsoft.graph.unifiedRoleManagementPolicyEnablementRule'
        id            = $RuleId
        enabledRules  = @($EnabledRules.ToArray())
    }
    Set-PimPolicyRule -GroupId $GroupId -PolicyId $Assignment.policyId -RuleId $RuleId -Body $Body
}


function Update-PimExpirationRule
{
    param
    (
        [Parameter(Mandatory = $true)]
        [System.String]$GroupId,
 
        [Parameter(Mandatory = $true)]
        [System.String]$RuleId,
 
        [Parameter(Mandatory = $true)]
        [System.Boolean]$ExpirationRequired,
 
        [AllowNull()]
        [System.String]$MaximumDuration
    )
 
    $Assignment = Get-PimMemberPolicyAssignment -GroupId $GroupId
    $CurrentRule = Get-PimPolicyRule -PolicyId $Assignment.policyId -RuleId $RuleId
    if ([System.String]::IsNullOrWhiteSpace($MaximumDuration))
    {
        $MaximumDuration = [System.String]$CurrentRule.maximumDuration
    }
 
    if ($ExpirationRequired -and [System.String]::IsNullOrWhiteSpace($MaximumDuration))
    {
        throw "PIM policy rule '$RuleId' has no maximum duration to preserve."
    }
 
    $Body = [ordered]@{
        '@odata.type'       = '#microsoft.graph.unifiedRoleManagementPolicyExpirationRule'
        id                  = $RuleId
        isExpirationRequired = $ExpirationRequired
    }
    if (-not [System.String]::IsNullOrWhiteSpace($MaximumDuration))
    {
        $Body.maximumDuration = $MaximumDuration
    }
 
    Set-PimPolicyRule -GroupId $GroupId -PolicyId $Assignment.policyId -RuleId $RuleId -Body $Body
}


function Invoke-PimRuleUpdate
{
    param
    (
        [Parameter(Mandatory = $true)]
        [System.String]$GroupId,
 
        [Parameter(Mandatory = $true)]
        [System.String]$RuleId,
 
        [Parameter(Mandatory = $true)]
        [System.Collections.IDictionary]$Parameters,
 
        [Parameter(Mandatory = $true)]
        [ValidateSet('Expiration', 'Enablement')]
        [System.String]$Kind
    )
 
    for ($Attempt = 1; $Attempt -le 5; $Attempt++)
    {
        try
        {
            if ($Kind -eq 'Expiration')
            {
                Update-PimExpirationRule -GroupId $GroupId -RuleId $RuleId @Parameters
            }
            else
            {
                Update-PimEnablementRule -GroupId $GroupId -RuleId $RuleId @Parameters
            }
            return
        }
        catch
        {
            if ($_.Exception.Data['HttpStatusCode'] -ne 404 -or $Attempt -eq 5)
            {
                throw "PIM rule '$RuleId' failed for group $GroupId (attempt $Attempt): $($_.Exception.Message)"
            }
            $DelaySeconds = $Attempt * 5
            Write-UiLog "PIM rule '$RuleId' returned 404; refreshing the policy and retrying in $DelaySeconds seconds (attempt $Attempt of 5)."
            Start-Sleep -Seconds $DelaySeconds
        }
    }
}


function Assert-PimMemberSettings
{
    param
    (
        [Parameter(Mandatory = $true)]
        [System.String]$GroupId,
 
        [Parameter(Mandatory = $true)]
        [System.Object]$Configuration
    )
 
    $Rules = @(
        @{ Id = 'Expiration_EndUser_Assignment'; Required = $true; Duration = "PT$($Configuration.ActivationMaxHours)H" }
        @{ Id = 'Enablement_EndUser_Assignment'; Requirements = @{ MultiFactorAuthentication = $Configuration.RequireMFAOnActivation } }
        @{ Id = 'Expiration_Admin_Eligibility'; Required = (-not $Configuration.AllowPermanentEligibleAssignments); Duration = "P$($Configuration.EligibleAssignmentDays)D" }
        @{ Id = 'Expiration_Admin_Assignment'; Required = (-not $Configuration.AllowPermanentActiveAssignments); Duration = $(if ($null -ne $Configuration.ActiveAssignmentDays) { "P$($Configuration.ActiveAssignmentDays)D" } else { $null }) }
        @{ Id = 'Enablement_Admin_Assignment'; Requirements = @{ MultiFactorAuthentication = $Configuration.RequireMFAOnActiveAssignment; Justification = $Configuration.RequireJustificationOnActiveAssignment } }
    )
 
    for ($Attempt = 1; $Attempt -le 5; $Attempt++)
    {
        try
        {
            $Mismatches = [System.Collections.Generic.List[System.String]]::new()
            $Assignment = Get-PimMemberPolicyAssignment -GroupId $GroupId
            foreach ($Expected in $Rules)
            {
                $Actual = Get-PimPolicyRule -PolicyId $Assignment.policyId -RuleId $Expected.Id
                if ($Expected.ContainsKey('Required'))
                {
                    if ($null -eq $Actual.isExpirationRequired -or [bool]$Actual.isExpirationRequired -ne $Expected.Required)
                    {
                        $Mismatches.Add("$($Expected.Id): expiration required expected $($Expected.Required), returned '$($Actual.isExpirationRequired)'")
                    }
                    if ($Expected.Duration -and ([System.String]::IsNullOrWhiteSpace([string]$Actual.maximumDuration) -or
                        [System.Xml.XmlConvert]::ToTimeSpan([string]$Actual.maximumDuration) -ne [System.Xml.XmlConvert]::ToTimeSpan($Expected.Duration)))
                    {
                        $Mismatches.Add("$($Expected.Id): duration expected $($Expected.Duration), returned '$($Actual.maximumDuration)'")
                    }
                }
                else
                {
                    if ($null -eq $Actual.enabledRules)
                    {
                        $Mismatches.Add("$($Expected.Id): Graph returned no enabledRules")
                        continue
                    }
                    foreach ($Requirement in $Expected.Requirements.Keys)
                    {
                        $Enabled = @($Actual.enabledRules) -contains $Requirement
                        if ($Enabled -ne $Expected.Requirements[$Requirement])
                        {
                            $Mismatches.Add("$($Expected.Id): $Requirement expected $($Expected.Requirements[$Requirement]), returned $Enabled")
                        }
                    }
                }
            }
            if ($Mismatches.Count -eq 0) { return }
            $Failure = "PIM settings verification mismatch for group ${GroupId}: $($Mismatches -join '; ')"
        }
        catch
        {
            if ($_.Exception.Data['HttpStatusCode'] -ne 404)
            {
                throw "PIM settings verification failed for group ${GroupId}: $($_.Exception.Message)"
            }
            $Failure = "PIM settings verification failed for group ${GroupId}: $($_.Exception.Message)"
        }
        if ($Attempt -eq 5) { throw $Failure }
        $DelaySeconds = $Attempt * 5
        Write-UiLog "$Failure Retrying verification in $DelaySeconds seconds (attempt $Attempt of 5)."
        Start-Sleep -Seconds $DelaySeconds
    }
}


function Set-PimMemberSettings
{
    param
    (
        [Parameter(Mandatory = $true)]
        [System.String]$GroupId,
 
        [Parameter(Mandatory = $true)]
        [System.Object]$Configuration
    )
 
    Invoke-PimRuleUpdate -GroupId $GroupId -RuleId 'Expiration_EndUser_Assignment' -Kind Expiration -Parameters @{
        ExpirationRequired = $true
        MaximumDuration = "PT$($Configuration.ActivationMaxHours)H"
    }
    Invoke-PimRuleUpdate -GroupId $GroupId -RuleId 'Enablement_EndUser_Assignment' -Kind Enablement -Parameters @{
        ManagedRequirements = @('MultiFactorAuthentication')
        DesiredRequirements = @{ MultiFactorAuthentication = $Configuration.RequireMFAOnActivation }
    }
    Invoke-PimRuleUpdate -GroupId $GroupId -RuleId 'Expiration_Admin_Eligibility' -Kind Expiration -Parameters @{
        ExpirationRequired = (-not $Configuration.AllowPermanentEligibleAssignments)
        MaximumDuration = "P$($Configuration.EligibleAssignmentDays)D"
    }
 
    $ActiveAssignmentDuration = $null
    if ($null -ne $Configuration.ActiveAssignmentDays)
    {
        $ActiveAssignmentDuration = "P$($Configuration.ActiveAssignmentDays)D"
    }
    Invoke-PimRuleUpdate -GroupId $GroupId -RuleId 'Expiration_Admin_Assignment' -Kind Expiration -Parameters @{
        ExpirationRequired = (-not $Configuration.AllowPermanentActiveAssignments)
        MaximumDuration = $ActiveAssignmentDuration
    }
    Invoke-PimRuleUpdate -GroupId $GroupId -RuleId 'Enablement_Admin_Assignment' -Kind Enablement -Parameters @{
        ManagedRequirements = @('MultiFactorAuthentication', 'Justification')
        DesiredRequirements = @{
            MultiFactorAuthentication = $Configuration.RequireMFAOnActiveAssignment
            Justification             = $Configuration.RequireJustificationOnActiveAssignment
        }
    }
    Assert-PimMemberSettings -GroupId $GroupId -Configuration $Configuration
}


function Get-ExistingPimGroup
{
    param([Parameter(Mandatory = $true)][System.String]$GroupNameOrId, [switch]$AllowNonRoleAssignable)
 
    $SearchTerm = $GroupNameOrId.Trim()
    if ([System.String]::IsNullOrWhiteSpace($SearchTerm))
    {
        throw 'Enter an existing group display name or object ID.'
    }

    $ParsedId = [guid]::Empty
    $IsObjectId = [guid]::TryParse($SearchTerm, [ref]$ParsedId)
    if ($IsObjectId)
    {
        $Uri = 'https://graph.microsoft.com/v1.0/groups/' + $ParsedId.ToString() + '?$select=id,displayName,securityEnabled,mailEnabled,isAssignableToRole,groupTypes,onPremisesSyncEnabled'
        $Group = Invoke-PimGraphRequest -Method GET -Uri $Uri
    }
    else
    {
        $EscapedDisplayName = $SearchTerm.Replace("'", "''")
        $Filter = "displayName eq '$EscapedDisplayName'"
        $Uri = 'https://graph.microsoft.com/v1.0/groups?$filter=' + [uri]::EscapeDataString($Filter) + '&$select=id,displayName,securityEnabled,mailEnabled,isAssignableToRole,groupTypes,onPremisesSyncEnabled&$top=2'
        $GroupMatches = @(Get-GraphCollection -Uri $Uri)
        if ($GroupMatches.Count -eq 0)
        {
            throw "No group with the exact display name '$SearchTerm' was found. No settings were changed."
        }
        if ($GroupMatches.Count -gt 1)
        {
            throw "Multiple groups have the display name '$SearchTerm'. Enter the group's object ID instead. No settings were changed."
        }
        $Group = $GroupMatches[0]
    }

    $VerifiedId = [guid]::Empty
    $IsSecurityGroup = $Group.securityEnabled -eq $true -and $Group.mailEnabled -eq $false
    $IsMicrosoft365Group = $Group.mailEnabled -eq $true -and @($Group.groupTypes) -contains 'Unified'
    if (($IsObjectId -and $Group.id -ne $ParsedId.ToString()) -or
        -not [guid]::TryParse([string]$Group.id, [ref]$VerifiedId) -or [string]::IsNullOrWhiteSpace($Group.displayName) -or
        (-not $IsSecurityGroup -and -not ($AllowNonRoleAssignable -and $IsMicrosoft365Group)) -or
        (-not $AllowNonRoleAssignable -and $Group.isAssignableToRole -ne $true) -or
        $Group.onPremisesSyncEnabled -eq $true -or @($Group.groupTypes) -contains 'DynamicMembership')
    {
        $Requirement = if ($AllowNonRoleAssignable) { 'cloud-only security or Microsoft 365 group with assigned membership' } else { 'cloud-only, role-assignable security group with assigned membership' }
        throw "Group '$($Group.displayName)' [$($Group.id)] is not a verified $Requirement. No settings were changed."
    }
    return $Group
}
 
# ======================================================================
# ^^^^^ PIM Member Policy and Existing Group Recovery ^^^^^
# ======================================================================


# ======================================================================
# MARK: PIM Eligible Member Assignments
# ======================================================================
 
function Get-EntraUserByUpn
{
    param([Parameter(Mandatory = $true)][System.String]$UserPrincipalName)
 
    $EscapedUpn = $UserPrincipalName.Replace("'", "''")
    $Filter = "userPrincipalName eq '$EscapedUpn'"
    $Uri = 'https://graph.microsoft.com/v1.0/users?$filter=' + [uri]::EscapeDataString($Filter) + '&$select=id,userPrincipalName'
    $Response = Invoke-LoggedGraphRequest -Method GET -Uri $Uri -ErrorAction Stop
    $Users = @($Response.value)
 
    if ($Users.Count -ne 1 -or [System.String]::IsNullOrWhiteSpace($Users[0].id))
    {
        throw "Could not resolve exactly one Entra user for '$UserPrincipalName'."
    }
 
    return $Users[0]
}


function Add-PimEligibleMember
{
    param
    (
        [Parameter(Mandatory = $true)]
        [System.String]$GroupId,
 
        [Parameter(Mandatory = $true)]
        [System.String]$UserPrincipalName,
 
        [Parameter(Mandatory = $true)]
        [System.Object]$Configuration,

        [AllowNull()]
        [System.Collections.IDictionary]$ScheduleInfo,

        [AllowNull()]
        [System.Object]$ResolvedUser
    )
 
    $User = if ($ResolvedUser) { $ResolvedUser } else { Get-EntraUserByUpn -UserPrincipalName $UserPrincipalName }
    if ([string]::IsNullOrWhiteSpace([string]$User.id) -or $User.userPrincipalName -ne $UserPrincipalName)
    {
        throw "Could not verify the resolved user for '$UserPrincipalName'."
    }
    if ($null -eq $ScheduleInfo)
    {
        $ScheduleInfo = @{
            startDateTime = [DateTime]::UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'")
        }
        if ($Configuration.AllowPermanentEligibleAssignments)
        {
            $ScheduleInfo.expiration = @{ type = 'noExpiration' }
        }
        else
        {
            $ScheduleInfo.expiration = @{
                type        = 'afterDateTime'
                endDateTime = [DateTime]::UtcNow.AddDays($Configuration.EligibleAssignmentDays).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'")
            }
        }
    }
 
    $Body = @{
        accessId     = 'member'
        principalId  = $User.id
        groupId      = $GroupId
        action       = 'AdminAssign'
        scheduleInfo = $ScheduleInfo
        justification = 'Eligible membership created by PIM Group Manager.'
    }
 
    Write-UiLog -Message "Submitting eligible member assignment for '$UserPrincipalName' [$($User.id)] to group $GroupId; expiration: $($ScheduleInfo.expiration | ConvertTo-Json -Compress)." -Required
    try
    {
        Invoke-LoggedGraphRequest `
            -Method POST `
            -Uri 'https://graph.microsoft.com/v1.0/identityGovernance/privilegedAccess/group/eligibilityScheduleRequests' `
            -Body ($Body | ConvertTo-Json -Depth 8) `
            -ContentType 'application/json' `
            -ErrorAction Stop | Out-Null
    }
    catch
    {
        throw "Eligible member request for '$UserPrincipalName' in group $GroupId failed: $($_.Exception.Message) $($_.ErrorDetails.Message)"
    }
    Write-UiLog -Message "Eligible member assignment request accepted for '$UserPrincipalName' [$($User.id)] in group $GroupId." -Required
}


function New-EligibleAssignmentSchedule
{
    param(
        [bool]$StartNow,
        [datetime]$StartLocal,
        [bool]$Permanent,
        [datetime]$EndLocal,
        [datetime]$NowUtc = [datetime]::UtcNow
    )

    $TimeZone = [System.TimeZoneInfo]::Local
    $Start = [datetime]::SpecifyKind($StartLocal, [DateTimeKind]::Unspecified)
    $End = [datetime]::SpecifyKind($EndLocal, [DateTimeKind]::Unspecified)
    if (-not $StartNow -and ($TimeZone.IsInvalidTime($Start) -or $TimeZone.IsAmbiguousTime($Start)))
    {
        throw 'The selected start time is invalid or ambiguous in the local time zone. Choose another time.'
    }
    if (-not $Permanent -and ($TimeZone.IsInvalidTime($End) -or $TimeZone.IsAmbiguousTime($End)))
    {
        throw 'The selected end time is invalid or ambiguous in the local time zone. Choose another time.'
    }
    $StartUtc = if ($StartNow) { $NowUtc } else { [System.TimeZoneInfo]::ConvertTimeToUtc($Start, $TimeZone) }
    if (-not $StartNow -and $StartUtc -lt $NowUtc) { throw 'The start time must not be in the past.' }
    $ScheduleInfo = @{ startDateTime = $StartUtc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'") }
    if ($Permanent)
    {
        $ScheduleInfo.expiration = @{ type = 'noExpiration' }
    }
    else
    {
        $EndUtc = [System.TimeZoneInfo]::ConvertTimeToUtc($End, $TimeZone)
        if ($EndUtc -le $StartUtc) { throw 'The end time must be after the start time.' }
        $ScheduleInfo.expiration = @{ type = 'afterDateTime'; endDateTime = $EndUtc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'") }
    }
    return $ScheduleInfo
}
 
# ======================================================================
# ^^^^^ PIM Eligible Member Assignments ^^^^^
# ======================================================================


# ======================================================================
# MARK: Read-only Assignment Reports
# ======================================================================

# ============================================================
# MARK: Assignment Inventory and Row Collection
# ============================================================

function Get-GraphCollection
{
    param([Parameter(Mandatory = $true)][string]$Uri)

    $Seen = @{}
    while ($Uri)
    {
        $ParsedUri = [uri]$Uri
        if ($ParsedUri.Scheme -ne 'https' -or $ParsedUri.Host -ne 'graph.microsoft.com' -or
            -not $ParsedUri.IsDefaultPort -or $Seen.ContainsKey($Uri))
        {
            throw "Invalid or repeated Graph pagination URL: $(Get-GraphRequestLogUri -Uri $Uri)"
        }
        $Seen[$Uri] = $true
        $Response = Invoke-PimGraphRequest -Method GET -Uri $Uri
        if ($Response -isnot [System.Collections.IDictionary] -or -not $Response.Contains('value') -or $null -eq $Response.value)
        {
            throw "Graph returned an invalid collection for $(Get-GraphRequestLogUri -Uri $Uri)."
        }
        foreach ($Item in $Response.value) { $Item }
        $Uri = [string]$Response.'@odata.nextLink'
    }
}


function Get-ReportGroups
{
    $Uri = 'https://graph.microsoft.com/v1.0/groups?$filter=isAssignableToRole%20eq%20true&$select=id,displayName,isAssignableToRole'
    foreach ($Group in @(Get-GraphCollection -Uri $Uri))
    {
        $GroupId = [guid]::Empty
        if (-not [guid]::TryParse([string]$Group.id, [ref]$GroupId) -or
            [string]::IsNullOrWhiteSpace($Group.displayName) -or $Group.isAssignableToRole -ne $true)
        {
            throw 'Graph returned a role-assignable group without a valid ID, name, or role-assignable flag.'
        }
        $Group
    }
}

function Get-AssignmentReportGroups
{
    param([ValidateSet('OneEligible', 'AllEligible', 'Permanent', 'EntraRoles')][string]$Mode, [string]$GroupNameOrId)
    switch ($Mode)
    {
        'OneEligible' { Get-ExistingPimGroup -GroupNameOrId $GroupNameOrId -AllowNonRoleAssignable }
        'EntraRoles' { Get-ReportGroups }
        'AllEligible' {
            $Groups = @{}
            foreach ($Group in @(Get-PermissionAuditGroups))
            {
                $Groups[[string]$Group.id] = [pscustomobject]@{
                    id = [string]$Group.id
                    displayName = [string]$Group.displayName
                    isAssignableToRole = $Group.isAssignableToRole -eq $true
                    groupTypes = @($Group.groupTypes)
                    PimManaged = $true
                }
            }
            foreach ($Group in @(Get-ReportGroups))
            {
                if ($Groups.ContainsKey([string]$Group.id)) { continue }
                $Groups[[string]$Group.id] = [pscustomobject]@{
                    id = [string]$Group.id
                    displayName = [string]$Group.displayName
                    isAssignableToRole = $true
                    groupTypes = @($Group.groupTypes)
                    PimManaged = $false
                }
            }
            $Groups.Values | Sort-Object displayName, id
        }
        default { Get-PermissionAuditGroups }
    }
}


function Get-GroupReportInstances
{
    param(
        [Parameter(Mandatory = $true)][string]$GroupId,
        [Parameter(Mandatory = $true)][ValidateSet('eligibilityScheduleInstances', 'assignmentScheduleInstances')][string]$Kind
    )
    $ParsedId = [guid]::Empty
    if (-not [guid]::TryParse($GroupId, [ref]$ParsedId)) { throw "Invalid group ID: $GroupId" }
    $Filter = [uri]::EscapeDataString("groupId eq '$ParsedId'")
    $Uri = "https://graph.microsoft.com/v1.0/identityGovernance/privilegedAccess/group/${Kind}?`$filter=$Filter&`$expand=principal"
    Get-GraphCollection -Uri $Uri
}


function ConvertTo-ReportUtcDate
{
    param([AllowNull()]$Value)
    if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)) { return $null }
    if ($Value -is [datetimeoffset]) { return $Value.ToUniversalTime() }
    if ($Value -is [datetime]) { return ([datetimeoffset]$Value).ToUniversalTime() }
    return [datetimeoffset]::Parse([string]$Value, [cultureinfo]::InvariantCulture,
        [System.Globalization.DateTimeStyles]::AssumeUniversal).ToUniversalTime()
}


function Test-CurrentReportInstance
{
    param([Parameter(Mandatory = $true)]$Instance, [Parameter(Mandatory = $true)][datetimeoffset]$Now)
    if ($Instance -isnot [System.Collections.IDictionary] -or -not $Instance.principalId -or -not $Instance.accessId -or
        -not $Instance.Contains('startDateTime') -or -not $Instance.Contains('endDateTime'))
    {
        throw 'Graph returned an assignment instance without its principal, access type, start, or end date.'
    }
    $StartDate = ConvertTo-ReportUtcDate -Value $Instance.startDateTime
    $EndDate = ConvertTo-ReportUtcDate -Value $Instance.endDateTime
    if ($null -ne $StartDate -and $StartDate -gt $Now) { return $false }
    if ($null -ne $EndDate) { return $EndDate -gt $Now }
    return $true
}


function New-AssignmentReportRow
{
    param($Group, [string]$Type, [string]$Access, [string]$PrincipalId, $Principal, $Start, $End)
    $StartDate = ConvertTo-ReportUtcDate -Value $Start
    $EndDate = ConvertTo-ReportUtcDate -Value $End
    [PSCustomObject][ordered]@{
        GroupName = [string]$Group.displayName
        GroupId = [string]$Group.id
        Finding = $Type
        Access = $Access
        PrincipalName = [string]$Principal.displayName
        UserPrincipalName = [string]$Principal.userPrincipalName
        PrincipalId = $PrincipalId
        PrincipalType = [string]$Principal.'@odata.type'
        StartUtc = if ($null -ne $StartDate) { $StartDate.ToString('o') } else { '' }
        EndUtc = if ($null -ne $EndDate) { $EndDate.ToString('o') } else { '' }
        RoleName = ''
        RoleDefinitionId = ''
        DirectoryScopeId = ''
        AppScopeId = ''
        AssignmentId = ''
        RoleFinding = ''
        RoleStartUtc = ''
        RoleEndUtc = ''
        Status = ''
        ActivationType = ''
        RoleDetails = ''
    }
}


function Get-EligibleReportRows
{
    param($Group, [datetimeoffset]$Now, [switch]$IncludeActive)
    $Instances = @(Get-GroupReportInstances -GroupId $Group.id -Kind 'eligibilityScheduleInstances')
    $ActivePrincipals = @{}
    if ($IncludeActive)
    {
        foreach ($ActiveInstance in @(Get-GroupReportInstances -GroupId $Group.id -Kind 'assignmentScheduleInstances'))
        {
            if (-not (Test-CurrentReportInstance -Instance $ActiveInstance -Now $Now)) { continue }
            if ($ActiveInstance.assignmentType -notin @('assigned', 'activated'))
            {
                throw "Unknown PIM assignment type '$($ActiveInstance.assignmentType)' for group $($Group.id); cannot determine current activation safely."
            }
            $Key = "$($ActiveInstance.principalId)|$($ActiveInstance.accessId)"
            if (-not $ActivePrincipals.ContainsKey($Key) -or $ActiveInstance.assignmentType -eq 'activated')
            {
                $ActivePrincipals[$Key] = [string]$ActiveInstance.assignmentType
            }
        }
        Write-UiLog "PIM current active assignments for '$($Group.displayName)' [$($Group.id)]: $($ActivePrincipals.Count) distinct principal/access pair(s); checked at $($Now.ToUniversalTime().ToString('o'))."
    }
    $MemberCount = 0
    $OwnerCount = 0
    $NonCurrentCount = 0
    foreach ($Instance in $Instances)
    {
        if (Test-CurrentReportInstance -Instance $Instance -Now $Now)
        {
            if ($Instance.accessId -eq 'member') { $MemberCount++ }
            elseif ($Instance.accessId -eq 'owner') { $OwnerCount++ }
            $Finding = if ([string]::IsNullOrWhiteSpace([string]$Instance.endDateTime)) { 'Permanent PIM eligible' } else { 'PIM eligible' }
            $ActiveType = $ActivePrincipals["$($Instance.principalId)|$($Instance.accessId)"]
            if ($ActiveType -eq 'activated') { $Finding += ' | Active (Check for accuracy)' }
            elseif ($ActiveType -eq 'assigned') { $Finding += ' | Active (Assigned; check for accuracy)' }
            $Row = New-AssignmentReportRow -Group $Group -Type $Finding -Access $Instance.accessId `
                -PrincipalId $Instance.principalId -Principal $Instance.principal -Start $Instance.startDateTime -End $Instance.endDateTime
            if ($IncludeActive) { $Row.Status = if ($ActiveType) { 'Eligible | Active' } else { 'Eligible' } }
            $Row
        }
        else { $NonCurrentCount++ }
    }
    Write-UiLog "PIM eligibility for '$($Group.displayName)' [$($Group.id)]: $($Instances.Count) returned; $MemberCount current member; $OwnerCount current owner; $NonCurrentCount future/expired."
}

function Add-AssignmentReportRoleDetails
{
    param($Row, $Role)
    foreach ($Property in @('RoleName', 'RoleDefinitionId', 'DirectoryScopeId', 'AppScopeId', 'AssignmentId'))
    {
        $Row | Add-Member -NotePropertyName $Property -NotePropertyValue $Role.$Property -Force
    }
    $Row | Add-Member -NotePropertyName RoleFinding -NotePropertyValue $Role.Finding -Force
    $Row | Add-Member -NotePropertyName RoleStartUtc -NotePropertyValue $Role.StartUtc -Force
    $Row | Add-Member -NotePropertyName RoleEndUtc -NotePropertyValue $Role.EndUtc -Force
    return $Row
}

function Get-GroupEligibleAccessReportRows
{
    param($Group, [datetimeoffset]$Now, [switch]$Enhanced)
    $Roles = if ($Group.isAssignableToRole -eq $true) {
        @(@(Get-EntraRoleReportRows -Group $Group) + @(Get-EntraRoleEligibilityReportRows -Group $Group) |
            Where-Object { $_.Finding -notin @('Future directory role eligibility', 'Expired directory role eligibility') })
    } else { @() }
    foreach ($Eligible in @(Get-EligibleReportRows -Group $Group -Now $Now -IncludeActive:$Enhanced))
    {
        if ($Enhanced)
        {
            $Eligible.ActivationType = if ($Eligible.Status -eq 'Eligible | Active') { 'None (group access active)' } else { 'Group Activation' }
        }
        if ($Eligible.Access -eq 'member' -and $Roles.Count -gt 0)
        {
            foreach ($Role in $Roles)
            {
                $Row = $Eligible | Select-Object -Property *
                [void](Add-AssignmentReportRoleDetails -Row $Row -Role $Role)
                if ($Enhanced)
                {
                    $Row.ActivationType = if ($Role.Finding -eq 'Eligible directory role (activation required)') {
                        if ($Row.Status -eq 'Eligible | Active') { 'Role Activation' } else { 'Group Activation; Role Activation' }
                    } else { $Eligible.ActivationType }
                    $Row.RoleDetails = $Role.RoleName
                }
                $Row
            }
        }
        else {
            $Eligible
        }
    }
    foreach ($Role in $Roles)
    {
        $Principal = @{ displayName = $Group.displayName; '@odata.type' = '#microsoft.graph.group' }
        $Row = New-AssignmentReportRow -Group $Group -Type $Role.Finding -Access 'group role' `
            -PrincipalId $Group.id -Principal $Principal -Start $Role.StartUtc -End $Role.EndUtc
        [void](Add-AssignmentReportRoleDetails -Row $Row -Role $Role)
        if ($Enhanced)
        {
            $Row.Status = if ($Role.Finding -match 'Active') { 'Active' } else { 'Eligible' }
            $Row.ActivationType = if ($Row.Status -eq 'Active') { 'None (role active)' } else { 'Role Activation' }
            $Row.RoleDetails = $Role.RoleName
        }
        $Row
    }
}


function Get-PermanentReportRows
{
    param($Group, [datetimeoffset]$Now)
    foreach ($Eligible in @(Get-EligibleReportRows -Group $Group -Now $Now))
    {
        if ($Eligible.Finding -eq 'Permanent PIM eligible') { $Eligible }
    }
    $ActivePrincipals = @{}
    foreach ($Instance in @(Get-GroupReportInstances -GroupId $Group.id -Kind 'assignmentScheduleInstances'))
    {
        if (-not (Test-CurrentReportInstance -Instance $Instance -Now $Now) -or $Instance.accessId -ne 'member') { continue }
        if ($Instance.assignmentType -notin @('assigned', 'activated'))
        {
            throw "Unknown PIM assignment type '$($Instance.assignmentType)' for group $($Group.id); cannot classify direct members safely."
        }
        if ($Instance.assignmentType -eq 'assigned' -and [string]::IsNullOrWhiteSpace([string]$Instance.endDateTime))
        {
            $ActivePrincipals[[string]$Instance.principalId] = 'Permanent'
            New-AssignmentReportRow -Group $Group -Type 'Permanent PIM active' -Access 'member' `
                -PrincipalId $Instance.principalId -Principal $Instance.principal -Start $Instance.startDateTime -End $null
        }
        elseif (-not $ActivePrincipals.ContainsKey([string]$Instance.principalId))
        {
            $ActivePrincipals[[string]$Instance.principalId] = 'Temporary'
        }
    }

    # Graph v1.0 omits service principals from this collection; Microsoft documents beta as a workaround.
    $Uri = "https://graph.microsoft.com/beta/groups/$($Group.id)/members"
    foreach ($Member in @(Get-GraphCollection -Uri $Uri))
    {
        if ([string]::IsNullOrWhiteSpace([string]$Member.id)) { throw "Graph returned a member without an ID for group $($Group.id)." }
        $Classification = $ActivePrincipals[[string]$Member.id]
        if ($Classification -ne 'Permanent')
        {
            $Finding = if ($Classification -eq 'Temporary') { 'Direct member / temporary PIM - verify' } else { 'Direct member - verify permanence' }
            New-AssignmentReportRow -Group $Group -Type $Finding -Access 'member' `
                -PrincipalId $Member.id -Principal $Member -Start $null -End $null
        }
    }
}


function Get-EntraRoleReportRows
{
    param([Parameter(Mandatory = $true)]$Group)

    $GroupId = [guid]::Empty
    if (-not [guid]::TryParse([string]$Group.id, [ref]$GroupId)) { throw "Invalid group ID: $($Group.id)" }
    $Filter = [uri]::EscapeDataString("principalId eq '$GroupId'")
    $Uri = "https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignments?`$filter=$Filter&`$expand=roleDefinition"
    foreach ($Assignment in @(Get-GraphCollection -Uri $Uri))
    {
        if ($Assignment -isnot [System.Collections.IDictionary] -or
            [string]$Assignment.principalId -ne [string]$GroupId -or
            [string]::IsNullOrWhiteSpace([string]$Assignment.id) -or
            [string]::IsNullOrWhiteSpace([string]$Assignment.roleDefinitionId) -or
            [string]::IsNullOrWhiteSpace([string]$Assignment.roleDefinition.displayName) -or
            ([string]::IsNullOrWhiteSpace([string]$Assignment.directoryScopeId) -and
             [string]::IsNullOrWhiteSpace([string]$Assignment.appScopeId)))
        {
            throw "Graph returned an incomplete or mismatched directory role assignment for group $GroupId."
        }
        [pscustomobject][ordered]@{
            GroupName = [string]$Group.displayName
            GroupId = [string]$GroupId
            Finding = 'Active Entra role'
            RoleName = [string]$Assignment.roleDefinition.displayName
            RoleDefinitionId = [string]$Assignment.roleDefinitionId
            DirectoryScopeId = [string]$Assignment.directoryScopeId
            AppScopeId = [string]$Assignment.appScopeId
            AssignmentId = [string]$Assignment.id
            StartUtc = ''
            EndUtc = ''
        }
    }
}


function Get-EntraRoleEligibilityReportRows
{
    param([Parameter(Mandatory = $true)]$Group)

    $GroupId = [guid]::Empty
    if (-not [guid]::TryParse([string]$Group.id, [ref]$GroupId)) { throw "Invalid group ID: $($Group.id)" }
    $Filter = [uri]::EscapeDataString("principalId eq '$GroupId'")
    $Uri = "https://graph.microsoft.com/v1.0/roleManagement/directory/roleEligibilityScheduleInstances?`$filter=$Filter&`$expand=roleDefinition"
    $Now = [datetimeoffset]::UtcNow
    foreach ($Assignment in @(Get-GraphCollection -Uri $Uri))
    {
        if ($Assignment -isnot [System.Collections.IDictionary] -or
            -not $Assignment.Contains('startDateTime') -or -not $Assignment.Contains('endDateTime') -or
            [string]$Assignment.principalId -ne [string]$GroupId -or
            [string]::IsNullOrWhiteSpace([string]$Assignment.id) -or
            [string]::IsNullOrWhiteSpace([string]$Assignment.roleDefinitionId) -or
            [string]::IsNullOrWhiteSpace([string]$Assignment.roleDefinition.displayName))
        {
            throw "Graph returned an incomplete or mismatched directory role eligibility for group $GroupId."
        }
        $Scope = if ($Assignment.directoryScopeId) { [string]$Assignment.directoryScopeId } else { [string]$Assignment.appScopeId }
        if ([string]::IsNullOrWhiteSpace($Scope)) { throw "Directory role eligibility has no scope for group $GroupId." }
        $StartDate = ConvertTo-ReportUtcDate -Value $Assignment.startDateTime
        $EndDate = ConvertTo-ReportUtcDate -Value $Assignment.endDateTime
        $Finding = 'Eligible directory role (activation required)'
        if ($StartDate -and $StartDate -gt $Now) { $Finding = 'Future directory role eligibility' }
        if ($EndDate -and $EndDate -le $Now) { $Finding = 'Expired directory role eligibility' }
        [pscustomobject][ordered]@{
            GroupName = [string]$Group.displayName
            GroupId = [string]$GroupId
            Finding = $Finding
            RoleName = [string]$Assignment.roleDefinition.displayName
            RoleDefinitionId = [string]$Assignment.roleDefinitionId
            DirectoryScopeId = [string]$Assignment.directoryScopeId
            AppScopeId = [string]$Assignment.appScopeId
            AssignmentId = [string]$Assignment.id
            StartUtc = if ($null -ne $StartDate) { $StartDate.ToString('o') } else { '' }
            EndUtc = if ($null -ne $EndDate) { $EndDate.ToString('o') } else { '' }
        }
    }
}


function Test-EntraRoleReportScope
{
    param($Context)
    $ActiveRoleScopes = @('RoleManagement.Read.Directory', 'RoleManagement.Read.All', 'Directory.Read.All', 'RoleManagement.ReadWrite.Directory', 'Directory.ReadWrite.All')
    $EligibleRoleScopes = @('RoleEligibilitySchedule.Read.Directory', 'RoleEligibilitySchedule.ReadWrite.Directory', 'RoleManagement.Read.All', 'Directory.Read.All', 'RoleManagement.ReadWrite.Directory', 'Directory.ReadWrite.All')
    return @($Context.Scopes | Where-Object { $_ -in $ActiveRoleScopes }).Count -gt 0 -and
        @($Context.Scopes | Where-Object { $_ -in $EligibleRoleScopes }).Count -gt 0
}


function Test-ReportAssignmentScope
{
    param($Context)
    return ($Context.Scopes -contains $Script:ReportScope -or
        $Context.Scopes -contains 'PrivilegedAssignmentSchedule.ReadWrite.AzureADGroup')
}

# ============================================================
# ^^^^^ Assignment Inventory and Row Collection ^^^^^
# ============================================================


# ============================================================
# MARK: Assignment Report Execution
# ============================================================

function Invoke-AssignmentReport
{
    param([ValidateSet('OneEligible', 'AllEligible', 'Permanent', 'EntraRoles')][string]$Mode)
    $Script:AssignmentReportSnapshots.Remove($Mode)
    $Script:ReportRows = @()
    $Script:ReportMode = $null
    $Script:ReportDiagnostics = $null
    $Script:ReportApiRequests = [System.Collections.Generic.List[object]]::new()
    $Script:CaptureReportApi = $true
    $Script:ReportGrid.Rows.Clear()
    foreach ($Column in @('Access', 'PrincipalName', 'UserPrincipalName', 'PrincipalId', 'PrincipalType', 'StartUtc', 'EndUtc'))
    {
        $Script:ReportGrid.Columns[$Column].Visible = $Mode -ne 'EntraRoles' -and ($Mode -ne 'AllEligible' -or $Column -notin @('PrincipalId', 'PrincipalType'))
    }
    foreach ($Column in @('GroupId', 'Finding'))
    {
        $Script:ReportGrid.Columns[$Column].Visible = $Mode -ne 'EntraRoles'
    }
    foreach ($Column in @('RoleName', 'RoleDefinitionId', 'DirectoryScopeId', 'AppScopeId', 'AssignmentId', 'RoleFinding', 'RoleStartUtc', 'RoleEndUtc'))
    {
        $Script:ReportGrid.Columns[$Column].Visible = ($Mode -eq 'EntraRoles' -and $Column -eq 'RoleName') -or
            ($Mode -eq 'AllEligible' -and $Column -in @('RoleName', 'DirectoryScopeId', 'AppScopeId', 'RoleFinding', 'RoleStartUtc', 'RoleEndUtc'))
    }
    foreach ($Column in @('Status', 'ActivationType', 'RoleDetails'))
    {
        $Script:ReportGrid.Columns[$Column].Visible = $Mode -eq 'AllEligible'
    }
    $Script:ReportGrid.Columns['GroupName'].HeaderText = if ($Mode -eq 'EntraRoles') { 'Group name' } else { 'GroupName' }
    $Script:ReportGrid.Columns['RoleName'].HeaderText = if ($Mode -eq 'EntraRoles') { 'Role assigned to group' } else { 'RoleName' }
    $Script:ReportStatus.Text = 'Scanning...'
    $Script:ReportExportButton.Enabled = $false
    try
    {
        Assert-GraphReady
        $Context = Get-GraphContext
        if ($Mode -in @('EntraRoles', 'AllEligible') -and -not (Test-EntraRoleReportScope -Context $Context))
        {
            $Scopes = @('RoleManagement.Read.Directory', 'RoleEligibilitySchedule.Read.Directory')
            $Prompt = "The Entra role report needs $($Scopes -join ' and ') to read active and eligible role assignments. Reconnect to request consent now? An administrator may need to grant it."
            if ([System.Windows.Forms.MessageBox]::Show($Script:MainForm, $Prompt, 'Additional Graph permission',
                [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question) -ne [System.Windows.Forms.DialogResult]::Yes)
            {
                throw "Permission was not requested. Reconnect and obtain consent for $($Scopes -join ' and ') before scanning."
            }
            $OriginalAccount = $Context.Account
            $OriginalTenant = $Context.TenantId
            Write-UiLog 'Requesting Graph consent for active and eligible Entra role assignments.'
            Connect-MgGraph -Scopes @($Script:GraphScopes + $Scopes) -TenantId $OriginalTenant -ContextScope Process -ErrorAction Stop | Out-Null
            $Context = Get-GraphContext
            if ($null -eq $Context -or $Context.Account -ne $OriginalAccount -or $Context.TenantId -ne $OriginalTenant)
            {
                $Script:ConnectionStatusLabel.Text = 'Connection changed; check connection'
                Set-UiStatusColor -Control $Script:ConnectionStatusLabel -Color ([System.Drawing.Color]::DarkOrange)
                throw 'The Graph account or tenant changed during sign-in. Check the connection and run the report again.'
            }
            [void](Test-GraphConnection)
            Assert-GraphReady
            if (-not (Test-EntraRoleReportScope -Context $Context))
            {
                throw "The signed-in Graph session still lacks the permissions required for active and eligible Entra roles. Ask an administrator to grant consent, then disconnect and reconnect."
            }
        }
        if ($Mode -in @('OneEligible', 'AllEligible', 'Permanent') -and -not (Test-ReportAssignmentScope -Context $Context))
        {
            $Prompt = "Checking current PIM activation or permanent access needs $($Script:ReportScope). Reconnect to request consent now? An administrator may need to grant it."
            if ([System.Windows.Forms.MessageBox]::Show($Script:MainForm, $Prompt, 'Additional Graph permission',
                [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question) -ne [System.Windows.Forms.DialogResult]::Yes)
            {
                throw "Permission was not requested. Reconnect and obtain consent for $($Script:ReportScope) before scanning."
            }
            $OriginalAccount = $Context.Account
            $OriginalTenant = $Context.TenantId
            Write-UiLog "Requesting Graph consent to read current PIM active assignments."
            Connect-MgGraph -Scopes ($Script:GraphScopes + $Script:ReportScope) -TenantId $OriginalTenant -ContextScope Process -ErrorAction Stop | Out-Null
            $Context = Get-GraphContext
            if ($null -eq $Context -or $Context.Account -ne $OriginalAccount -or $Context.TenantId -ne $OriginalTenant)
            {
                $Script:ConnectionStatusLabel.Text = 'Connection changed; check connection'
                Set-UiStatusColor -Control $Script:ConnectionStatusLabel -Color ([System.Drawing.Color]::DarkOrange)
                throw 'The Graph account or tenant changed during sign-in. Check the connection and run the report again.'
            }
            [void](Test-GraphConnection)
            Assert-GraphReady
            if (-not (Test-ReportAssignmentScope -Context $Context))
            {
                throw "The signed-in Graph session still lacks $($Script:ReportScope). Ask an administrator to grant consent, then disconnect and reconnect."
            }
        }
        if ($Mode -in @('AllEligible', 'Permanent'))
        {
            if ([System.Windows.Forms.MessageBox]::Show($Script:MainForm,
                'This read-only scan uses Graph beta to discover all PIM-managed groups, including non-role-assignable security and Microsoft 365 groups. Beta APIs can change. Continue?',
                'Confirm PIM group discovery', [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning) -ne [System.Windows.Forms.DialogResult]::Yes)
            {
                $Script:ReportStatus.Text = 'Scan cancelled.'
                return
            }
            Request-PermissionAuditGraphScopes -ExpectedContext $Context -Scopes @('PrivilegedAccess.Read.AzureADGroup', 'Directory.Read.All')
            $Context = Get-GraphContext
        }
        $ConnectionDetails = Get-GraphConnectionDetails -Context $Context
        $Script:TabControl.Enabled = $false
        $Script:AuditBrowseButton.Enabled = $false
        $Script:MainForm.UseWaitCursor = $true
        [System.Windows.Forms.Application]::DoEvents()
        $Groups = @(Get-AssignmentReportGroups -Mode $Mode -GroupNameOrId $Script:ReportGroupBox.Text)
        $Rows = [System.Collections.Generic.List[object]]::new()
        $Now = [datetimeoffset]::UtcNow
        $Index = 0
        foreach ($Group in $Groups)
        {
            $Index++
            $Script:ReportStatus.Text = "Scanning group $Index of $($Groups.Count): $($Group.displayName)"
            $Script:ReportStatus.Refresh()
            Write-UiLog "Assignment report ${Mode}: scanning $Index of $($Groups.Count): '$($Group.displayName)' [$($Group.id)]."
            $Findings = switch ($Mode)
            {
                'Permanent' { @(Get-PermanentReportRows -Group $Group -Now $Now) }
                'AllEligible' { @(Get-GroupEligibleAccessReportRows -Group $Group -Now $Now -Enhanced) }
                'EntraRoles' {
                    @(Get-EntraRoleReportRows -Group $Group) + @(Get-EntraRoleEligibilityReportRows -Group $Group)
                }
                default { @(Get-EligibleReportRows -Group $Group -Now $Now -IncludeActive) }
            }
            foreach ($Finding in $Findings) { $Rows.Add($Finding) }
        }
        $Script:ReportRows = $Rows.ToArray()
        foreach ($Row in $Script:ReportRows)
        {
            [void]$Script:ReportGrid.Rows.Add(@($Row.GroupName, $Row.GroupId, $Row.Finding, $Row.Access, $Row.PrincipalName, $Row.UserPrincipalName, $Row.PrincipalId, $Row.PrincipalType, $Row.StartUtc, $Row.EndUtc, $Row.RoleName, $Row.RoleDefinitionId, $Row.DirectoryScopeId, $Row.AppScopeId, $Row.AssignmentId, $Row.RoleFinding, $Row.RoleStartUtc, $Row.RoleEndUtc, $Row.Status, $Row.ActivationType, $Row.RoleDetails))
        }
        $Script:ReportStatus.Text = "Completed: $($Groups.Count) group(s), $($Rows.Count) finding(s)."
        $Script:ReportMode = $Mode
        $Script:ReportDiagnostics = [pscustomobject][ordered]@{
            ReportMode = $Mode
            CompletedUtc = [datetime]::UtcNow.ToString('o')
            Connection = $ConnectionDetails
            ApiRequests = $Script:ReportApiRequests.ToArray()
        }
        $SnapshotRows = @(if ($Mode -eq 'Permanent') {
            $Script:ReportRows | Where-Object { $_.Finding -ne 'Permanent PIM eligible' }
        } else { $Script:ReportRows })
        $Script:AssignmentReportSnapshots[$Mode] = [pscustomobject]@{
            Rows = $SnapshotRows
            CompletedUtc = $Script:ReportDiagnostics.CompletedUtc
            TenantId = [string]$ConnectionDetails.TenantId
            Connection = $ConnectionDetails
        }
        $Script:ReportExportButton.Enabled = $Rows.Count -gt 0
        Write-UiLog "Assignment report ${Mode} completed: $($Groups.Count) group(s), $($Rows.Count) finding(s)."
    }
    catch
    {
        $Script:ReportRows = @()
        $Script:ReportMode = $null
        $Script:ReportDiagnostics = $null
        $Script:ReportDiagnostics = $null
        $Script:ReportGrid.Rows.Clear()
        $Script:ReportStatus.Text = 'Scan failed; no results displayed.'
        Write-UiLog "Assignment report ${Mode} failed: $($_.Exception.Message)"
        Show-Message -Message "The report could not be completed; no partial results are shown.`r`n`r`n$($_.Exception.Message)" -Title 'Assignment report failed' -Icon Error
    }
    finally
    {
        $Script:CaptureReportApi = $false
        $Script:TabControl.Enabled = $true
        $Script:AuditBrowseButton.Enabled = $true
        $Script:MainForm.UseWaitCursor = $false
        Update-PermissionAuditExportState
    }
}

# ============================================================
# ^^^^^ Assignment Report Execution ^^^^^
# ============================================================


# ============================================================
# MARK: Shared Report Summaries, Serialization, and Export
# ============================================================

function ConvertTo-SafeExportRows
{
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows)
    foreach ($Row in $Rows)
    {
        $Safe = [ordered]@{}
        foreach ($Property in $Row.PSObject.Properties)
        {
            $Value = if ($Property.Value -is [array]) { $Property.Value -join '; ' } else { [string]$Property.Value }
            if ($Value -match '^[\s]*[=+\-@]' -or $Value -match '^[\t\r\n]') { $Value = "'" + $Value }
            $Safe[$Property.Name] = $Value
        }
        [PSCustomObject]$Safe
    }
}


function Get-ReportDiagnosticsPath
{
    param([Parameter(Mandatory = $true)][string]$Path)
    return Join-Path ([System.IO.Path]::GetDirectoryName($Path)) ([System.IO.Path]::GetFileNameWithoutExtension($Path) + '-diagnostics.json')
}


function Get-PermissionAuditRoleSummaryRows
{
    param([AllowEmptyCollection()][object[]]$Rows, [switch]$IncludeAzure,
        [AllowEmptyCollection()][object[]]$AzureInventory = @(), [string]$AzureTenantId)

    $AzureById = @{}
    if ($IncludeAzure -and $AzureTenantId)
    {
        foreach ($Assignment in $AzureInventory)
        {
            if ([string]$Assignment.TenantId -eq $AzureTenantId -and $Assignment.RoleAssignmentId)
            {
                $AzureById[[string]$Assignment.RoleAssignmentId] = $Assignment
            }
        }
    }
    $Groups = @{}
    foreach ($Row in $Rows)
    {
        if ($Row.RecordType -notin @('Group', 'Assignment') -or
            ($Row.RecordType -eq 'Group' -and $Row.Service -ne 'PIM group inventory') -or
            ($Row.RecordType -eq 'Assignment' -and [string]$Row.AssignmentState -match '(?i)not an RBAC grant') -or
            [string]::IsNullOrWhiteSpace([string]$Row.GroupName))
        {
            continue
        }
        $GroupId = [string]$Row.GroupId
        $Key = if ($GroupId) { $GroupId } else { "Name:$($Row.GroupName)" }
        if (-not $Groups.ContainsKey($Key))
        {
            $Groups[$Key] = [pscustomobject][ordered]@{
                GroupId = $GroupId
                GroupName = [string]$Row.GroupName
                Assignments = [System.Collections.Generic.List[object]]::new()
                AzureAssignments = [System.Collections.Generic.List[string]]::new()
                AzureSeen = @{}
            }
        }
    }

    foreach ($Row in $Rows | Where-Object { $_.RecordType -eq 'Assignment' -and [string]$_.AssignmentState -notmatch '(?i)not an RBAC grant' })
    {
        if ([string]::IsNullOrWhiteSpace([string]$Row.GroupName)) { continue }
        $GroupId = [string]$Row.GroupId
        $Key = if ($GroupId) { $GroupId } else { "Name:$($Row.GroupName)" }
        if (-not $Groups.ContainsKey($Key)) { continue }
        $Summary = $Groups[$Key]
        $RoleName = [string]$Row.RoleName
        $RoleGroup = [string]$Row.RoleGroup
        $State = [string]$Row.AssignmentState
        $StateLabel = switch -Regex ($State)
        {
            '(?i)possible name match' { 'Possible name match - unverified'; break }
            '(?i)future' { 'Future eligible'; break }
            '(?i)expired' { 'Expired eligible'; break }
            '(?i)eligible' { 'Eligible'; break }
            '(?i)allow and deny' { 'Allow and deny'; break }
            '(?i)allow' { 'Allow'; break }
            '(?i)deny' { 'Deny'; break }
            '(?i)disabled' { 'Disabled'; break }
            default { '' }
        }
        $ServiceLabel = switch ([string]$Row.Service)
        {
            'Entra directory roles' { 'Microsoft Entra' }
            'Microsoft Purview compliance RBAC' { 'Purview' }
            'Purview Data Map / catalog roles' { 'Purview Data Map' }
            'Microsoft Intune RBAC' { 'Intune' }
            'Windows 365 / Cloud PC RBAC' { 'Windows 365 / Cloud PC' }
            'Exchange Online RBAC' { 'Exchange Online' }
            'Microsoft Defender RBAC' { 'Defender' }
            'Azure resource RBAC' { 'Azure IAM' }
            'Power Platform permissions' { 'Power Platform' }
            'Enterprise application role assignments' { 'Enterprise application' }
            'Fabric / Power BI workspace roles' { 'Fabric / Power BI' }
            'Azure DevOps permissions' { 'Azure DevOps' }
            'SharePoint site permissions' { 'SharePoint' }
            default { [string]$Row.Service }
        }
        $AccessNames = [System.Collections.Generic.List[string]]::new()
        if ($Row.Service -eq 'Microsoft Purview compliance RBAC')
        {
            if ($RoleGroup -and $RoleName) { $AccessNames.Add("$RoleGroup - $RoleName") }
            elseif ($RoleGroup) { $AccessNames.Add($RoleGroup) }
            elseif ($RoleName) { $AccessNames.Add($RoleName) }
        }
        elseif ($RoleName -and $RoleGroup)
        {
            $AccessNames.Add("$RoleGroup - $RoleName")
        }
        elseif ($RoleName)
        {
            $AccessName = [string]$RoleName
            $AccessNames.Add($AccessName)
        }
        elseif ($RoleGroup)
        {
            $AccessNames.Add($RoleGroup)
        }
        else
        {
            $AccessNames.Add('Access observed (permission name unavailable)')
        }
        foreach ($AccessName in $AccessNames)
        {
            $Permission = $AccessName
            if ($Row.Service -in @('Entra directory roles', 'Azure resource RBAC') -and
                -not [string]::IsNullOrWhiteSpace([string]$Row.Scope) -and [string]$Row.Scope -ne '/')
            {
                $Permission += " @ $($Row.Scope)"
            }
            if ($StateLabel) { $Permission += " [$StateLabel]" }
            if ($Row.Service -eq 'Azure resource RBAC')
            {
                $AzureDetails = $AzureById[[string]$Row.AssignmentId]
                $Parts = [System.Collections.Generic.List[string]]::new()
                $Parts.Add($AccessName)
                if ($AzureDetails -and $AzureDetails.ScopeType -eq 'Tenant Root')
                {
                    $Parts.Add('Tenant root')
                }
                elseif ($AzureDetails -and $AzureDetails.ScopeType -in @('Management Group', 'Subscription', 'Resource Group', 'Resource') -and $AzureDetails.ScopeName)
                {
                    $Parts.Add("$($AzureDetails.ScopeType): $($AzureDetails.ScopeName)")
                    if ($AzureDetails.ScopeType -eq 'Resource' -and $AzureDetails.ResourceGroupName)
                    {
                        $Parts.Add("Resource group: $($AzureDetails.ResourceGroupName)")
                    }
                    if ($AzureDetails.ScopeType -in @('Resource Group', 'Resource') -and $AzureDetails.SubscriptionName)
                    {
                        $Parts.Add("Subscription: $($AzureDetails.SubscriptionName)")
                    }
                }
                elseif ($Row.Scope) { $Parts.Add("Scope: $($Row.Scope)") }
                if ($StateLabel) { $Parts.Add($StateLabel) }
                if ($Row.Conditions) { $Parts.Add("Condition: $($Row.Conditions)") }
                if ($Row.AssignmentId) { $Parts.Add("Assignment ID: $(($Row.AssignmentId -split '/')[-1])") }
                $AzureKey = "$($Row.AssignmentId)|$($Row.Scope)|$AccessName|$StateLabel|$($Row.Conditions)"
                if (-not $Summary.AzureSeen.ContainsKey($AzureKey))
                {
                    $Summary.AzureSeen[$AzureKey] = $true
                    $Summary.AzureAssignments.Add(($Parts -join ' | '))
                }
            }
            $Summary.Assignments.Add([pscustomobject][ordered]@{
                GroupName = $Summary.GroupName
                'Dashboard/Portal' = $ServiceLabel
                RoleAssignment = $Permission
            })
        }
    }

    foreach ($Summary in @($Groups.Values | Sort-Object GroupName, GroupId))
    {
        $Items = @($Summary.Assignments | Sort-Object 'Dashboard/Portal', RoleAssignment -Unique)
        if ($Items.Count -eq 0)
        {
            $Items = @([pscustomobject]@{
                GroupName = $Summary.GroupName
                'Dashboard/Portal' = ''
                RoleAssignment = ''
            })
        }
        $AzureSummary = @($Summary.AzureAssignments | Sort-Object) -join [Environment]::NewLine
        foreach ($Item in $Items)
        {
            $ExportRow = [ordered]@{
                GroupName = $Item.GroupName
                'Dashboard/Portal' = $Item.'Dashboard/Portal'
                RoleAssignment = $Item.RoleAssignment
            }
            if ($IncludeAzure) { $ExportRow['Azure IAM Assignments'] = $AzureSummary }
            [pscustomobject]$ExportRow
        }
    }
}


function Write-AssignmentReportFile
{
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows,
        [AllowNull()][object]$Diagnostics,
        [AllowNull()][object]$AssignmentReports,
        [switch]$Append
    )

    if ($null -ne $Diagnostics)
    {
        $Diagnostics = $Diagnostics | Select-Object -Property *
        if ($Script:SessionApiRequests -and $Script:SessionApiRequests.Count -gt 0)
        {
            $Diagnostics | Add-Member -NotePropertyName ApiRequests -NotePropertyValue $Script:SessionApiRequests.ToArray() -Force
        }
        if ($Script:SessionConnections -and $Script:SessionConnections.Count -gt 0)
        {
            $Diagnostics | Add-Member -NotePropertyName Connections -NotePropertyValue $Script:SessionConnections.ToArray() -Force
        }
    }
    $Extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($Extension -notin @('.csv', '.xlsx')) { throw 'Choose a .csv or .xlsx report file.' }
    if ($Append -and ($Extension -ne '.xlsx' -or -not (Test-Path -LiteralPath $Path)))
    {
        throw 'Append requires an existing XLSX audit workbook. CSV exports support replacement only.'
    }
    if ($Extension -eq '.xlsx')
    {
        if (-not (Get-Module -ListAvailable -Name ImportExcel))
        {
            throw 'ImportExcel is required for XLSX export. Install it with: Install-Module ImportExcel -Scope CurrentUser'
        }
        Import-Module ImportExcel -ErrorAction Stop
    }
    $SafeRows = @(ConvertTo-SafeExportRows -Rows $Rows)
    $IsPermissionAudit = $null -ne $Diagnostics -and $Diagnostics.ReportMode -eq 'CrossServicePermissions'
    $IncludeAzure = $IsPermissionAudit -and @($Diagnostics.Services) -contains 'Azure resource RBAC'
    $AssignmentDefinitions = @(
        @{ Mode = 'AllEligible'; Sheet = 'PIM Eligible Users'; Table = 'PIMEligibleUsers' }
        @{ Mode = 'Permanent'; Sheet = 'PIM Permanent Active Users'; Table = 'PIMPermanentActiveUsers' }
        @{ Mode = 'OneEligible'; Sheet = 'PIM One Group Eligible'; Table = 'PIMOneGroupEligible' }
        @{ Mode = 'EntraRoles'; Sheet = 'Entra Group Roles'; Table = 'EntraGroupRoles' }
    )
    $PrimaryDefinition = $AssignmentDefinitions | Where-Object { $_.Mode -eq $Diagnostics.ReportMode } | Select-Object -First 1
    $PrimarySheet = if ($IsPermissionAudit) { 'PIM-Group-Assignments' } elseif ($PrimaryDefinition) { $PrimaryDefinition.Sheet } else { 'Assignments' }
    $PrimaryTable = if ($IsPermissionAudit) { 'PIMGroupAssignments' } elseif ($PrimaryDefinition) { $PrimaryDefinition.Table } else { 'PIMAssignments' }
    if ($Extension -eq '.xlsx' -and $IncludeAzure)
    {
        foreach ($Row in $SafeRows)
        {
            if ([string]$Row.'Azure IAM Assignments' -and ([string]$Row.'Azure IAM Assignments').Length -gt 32767)
            {
                throw "Azure IAM assignments for '$($Row.GroupName)' exceed Excel's 32,767-character cell limit. Export to CSV to retain the complete summary."
            }
        }
    }
    $TableStyle = if ($IsPermissionAudit) { 'Light21' } else { 'Light20' }
    $ServiceSheets = @{
        'Entra directory roles' = 'Entra Directory Roles'
        'Azure resource RBAC' = 'Azure RBAC'
        'Microsoft Intune RBAC' = 'Intune RBAC'
        'Windows 365 / Cloud PC RBAC' = 'Windows 365 Cloud PC'
        'Microsoft Purview compliance RBAC' = 'Purview Compliance RBAC'
        'Exchange Online RBAC' = 'Exchange Online RBAC'
        'Microsoft Defender RBAC' = 'Defender RBAC'
        'Power Platform permissions' = 'Power Platform'
        'Enterprise application role assignments' = 'Enterprise Application Roles'
        'Fabric / Power BI workspace roles' = 'Fabric Power BI'
        'Teams permissions' = 'Teams Permissions'
        'SharePoint site permissions' = 'SharePoint Permissions'
        'Azure DevOps permissions' = 'Azure DevOps'
        'Purview Data Map / catalog roles' = 'Purview Data Map'
    }
    $TempPath = Join-Path ([System.IO.Path]::GetDirectoryName($Path)) ('.PIM-Assignment-Report-' + [guid]::NewGuid().ToString() + $Extension)
    $TempDiagnosticsPath = $null
    $Previous = @{ Connection = @(); 'API requests' = @(); 'PIM scan details' = @(); Coverage = @(); 'Service connections' = @() }
    $PreserveSummary = $Append -and $IsPermissionAudit -and @($Diagnostics.Services).Count -eq 0 -and $SafeRows.Count -eq 0
    try
    {
        if ($Append)
        {
            if (-not $IsPermissionAudit -or [string]::IsNullOrWhiteSpace([string]$Diagnostics.Connection.TenantId))
            {
                throw 'Append requires audit diagnostics with a verified Graph tenant.'
            }
            Copy-Item -LiteralPath $Path -Destination $TempPath -ErrorAction Stop
            $Package = Open-ExcelPackage -Path $TempPath -ErrorAction Stop
            try
            {
                foreach ($Name in @('Connection', 'API requests', 'PIM scan details', 'Coverage', 'Service connections'))
                {
                    $Sheet = $Package.Workbook.Worksheets[$Name]
                    if ($Sheet -and $Sheet.Dimension -and $Sheet.Dimension.End.Row -gt 1)
                    {
                        $Previous[$Name] = @(Import-Excel -ExcelPackage $Package -WorksheetName $Name -ErrorAction Stop)
                    }
                }
                $TenantIds = @(@($Previous['Connection']) + @($Previous['PIM scan details']) |
                    Where-Object { $_.TenantId } | Select-Object -ExpandProperty TenantId -Unique)
                if ($TenantIds.Count -ne 1 -or $TenantIds[0] -ne [string]$Diagnostics.Connection.TenantId)
                {
                    throw 'The existing workbook is from a different or unknown tenant. Choose a different file or replace it.'
                }
                $LegacySummary = $Package.Workbook.Worksheets['Assignments']
                if ($LegacySummary -and -not $Package.Workbook.Worksheets['PIM-Group-Assignments'] -and
                    $LegacySummary.Cells[1, 2].Text -eq 'Dashboard/Portal' -and $LegacySummary.Cells[1, 3].Text -eq 'RoleAssignment')
                {
                    $LegacySummary.Name = 'PIM-Group-Assignments'
                }
                $ReplaceSheets = @('Connection', 'API requests')
                if (-not $PreserveSummary) { $ReplaceSheets += $PrimarySheet }
                foreach ($Definition in $AssignmentDefinitions)
                {
                    if ($AssignmentReports -and $AssignmentReports[$Definition.Mode])
                    {
                        $ReplaceSheets += @($Definition.Sheet, 'PIM scan details')
                    }
                }
                foreach ($Service in @($Diagnostics.Services))
                {
                    if (-not $ServiceSheets[$Service]) { throw "No audit worksheet is defined for selected service '$(Get-PermissionAuditDisplayName -Service $Service)'." }
                    $ReplaceSheets += $ServiceSheets[$Service]
                }
                if (@($Diagnostics.Services).Count -gt 0) { $ReplaceSheets += 'Coverage' }
                if (@($Diagnostics.ServiceConnections).Count -gt 0) { $ReplaceSheets += 'Service connections' }
                if ($IncludeAzure) { $ReplaceSheets += 'Azure IAM Assignments' }
                if (@($Diagnostics.Services) -contains 'Microsoft Purview compliance RBAC') { $ReplaceSheets += 'Purview Roles' }
                if (@($Diagnostics.Services) -contains 'Microsoft Intune RBAC') { $ReplaceSheets += 'Intune Roles' }
                foreach ($Name in @($ReplaceSheets | Select-Object -Unique))
                {
                    if ($Package.Workbook.Worksheets[$Name]) { $Package.Workbook.Worksheets.Delete($Name) }
                }
                $RebuildWorkbook = $Package.Workbook.Worksheets.Count -eq 0
                if (-not $RebuildWorkbook) { $Package.Save() }
            }
            finally { $Package.Dispose() }
            if ($RebuildWorkbook)
            {
                # Excel cannot save a workbook without sheets; the exports below recreate the temporary file.
                Remove-Item -LiteralPath $TempPath -ErrorAction Stop
            }
        }
        if ($Extension -eq '.csv')
        {
            if ($IsPermissionAudit -and $SafeRows.Count -eq 0)
            {
                $Header = if ($IncludeAzure) { '"GroupName","Dashboard/Portal","RoleAssignment","Azure IAM Assignments"' } else { '"GroupName","Dashboard/Portal","RoleAssignment"' }
                Set-Content -LiteralPath $TempPath -Value $Header -Encoding UTF8
            }
            elseif ($IsPermissionAudit) { $SafeRows | Export-Csv -LiteralPath $TempPath -Encoding UTF8 -NoTypeInformation }
            else { $SafeRows | Export-Csv -LiteralPath $TempPath -Encoding UTF8 }
            if ($null -ne $Diagnostics)
            {
                $TempDiagnosticsPath = $TempPath + '.json'
                $Diagnostics | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $TempDiagnosticsPath -Encoding UTF8
            }
        }
        else
        {
            if (-not $PreserveSummary -and $IsPermissionAudit -and $SafeRows.Count -eq 0)
            {
                $EmptyRoleTable = [System.Data.DataTable]::new()
                [void]$EmptyRoleTable.Columns.Add('GroupName', [string])
                [void]$EmptyRoleTable.Columns.Add('Dashboard/Portal', [string])
                [void]$EmptyRoleTable.Columns.Add('RoleAssignment', [string])
                if ($IncludeAzure) { [void]$EmptyRoleTable.Columns.Add('Azure IAM Assignments', [string]) }
                Export-Excel -InputObject $EmptyRoleTable -Path $TempPath -WorksheetName $PrimarySheet -TableName $PrimaryTable -TableStyle $TableStyle -AutoSize -FreezeTopRow -AutoFilter -NoNumberConversion '*' -NoHyperLinkConversion '*'
            }
            elseif (-not $PreserveSummary)
            {
                $SafeRows | Export-Excel -Path $TempPath -WorksheetName $PrimarySheet -TableName $PrimaryTable -TableStyle $TableStyle -AutoSize -FreezeTopRow -AutoFilter -NoNumberConversion '*' -NoHyperLinkConversion '*'
            }
            if ($IsPermissionAudit -and $AssignmentReports)
            {
                $ScanDetails = @($Previous['PIM scan details'] | Where-Object { -not $AssignmentReports[$_.ReportMode] })
                foreach ($Definition in $AssignmentDefinitions)
                {
                    $Snapshot = $AssignmentReports[$Definition.Mode]
                    if ($null -eq $Snapshot) { continue }
                    $SnapshotRows = @(ConvertTo-SafeExportRows -Rows @($Snapshot.Rows))
                    if ($SnapshotRows.Count -gt 0)
                    {
                        $SnapshotRows | Export-Excel -Path $TempPath -WorksheetName $Definition.Sheet -TableName $Definition.Table -TableStyle $TableStyle -AutoSize -FreezeTopRow -AutoFilter -NoNumberConversion '*' -NoHyperLinkConversion '*'
                    }
                    else
                    {
                        $EmptyTable = [System.Data.DataTable]::new()
                        foreach ($Column in @('GroupName', 'GroupId', 'Finding', 'Access', 'PrincipalName', 'UserPrincipalName', 'PrincipalId',
                            'StartUtc', 'EndUtc', 'RoleName', 'RoleDefinitionId', 'AssignmentId', 'RoleFinding', 'RoleStartUtc', 'RoleEndUtc'))
                        {
                            [void]$EmptyTable.Columns.Add($Column, [string])
                        }
                        Export-Excel -InputObject $EmptyTable -Path $TempPath -WorksheetName $Definition.Sheet -TableName $Definition.Table -TableStyle $TableStyle -AutoSize -FreezeTopRow -AutoFilter -NoNumberConversion '*' -NoHyperLinkConversion '*'
                    }
                    $ScanDetails += [pscustomobject]@{ ReportMode = $Definition.Mode; CompletedUtc = $Snapshot.CompletedUtc; TenantId = $Snapshot.TenantId; Findings = $SnapshotRows.Count }
                }
                if ($ScanDetails.Count -gt 0)
                {
                    ConvertTo-SafeExportRows -Rows $ScanDetails |
                        Export-Excel -Path $TempPath -WorksheetName 'PIM scan details' -TableName 'PIMScanDetails' -TableStyle $TableStyle -AutoSize -FreezeTopRow -NoNumberConversion '*' -NoHyperLinkConversion '*'
                }
            }
            if ($IncludeAzure)
            {
                $AzureRows = @($Diagnostics.AzureIAMAssignments)
                if ($AzureRows.Count -gt 0)
                {
                    ConvertTo-SafeExportRows -Rows $AzureRows |
                        Export-Excel -Path $TempPath -WorksheetName 'Azure IAM Assignments' -TableName 'AzureIAMAssignments' -TableStyle $TableStyle -AutoSize -FreezeTopRow -AutoFilter -NoNumberConversion '*' -NoHyperLinkConversion '*'
                }
                else
                {
                    $EmptyAzureTable = [System.Data.DataTable]::new()
                    foreach ($Column in @('TenantId', 'SubscriptionName', 'SubscriptionId', 'ScopeType', 'ScopeName', 'ResourceGroupName', 'ResourceName', 'DisplayName', 'SignInName', 'UserPrincipalName', 'ObjectType', 'ObjectId', 'IdentityResolution', 'RoleDefinitionName', 'RoleDefinitionId', 'AssignmentScope', 'RoleAssignmentId', 'Condition', 'ConditionVersion', 'CanDelegate'))
                    {
                        [void]$EmptyAzureTable.Columns.Add($Column, [string])
                    }
                    Export-Excel -InputObject $EmptyAzureTable -Path $TempPath -WorksheetName 'Azure IAM Assignments' -TableName 'AzureIAMAssignments' -TableStyle $TableStyle -AutoSize -FreezeTopRow -AutoFilter -NoNumberConversion '*' -NoHyperLinkConversion '*'
                }
            }
            if ($IsPermissionAudit -and @($Diagnostics.Services) -contains 'Microsoft Purview compliance RBAC')
            {
                $PurviewRows = @($Diagnostics.PurviewRoles)
                if ($PurviewRows.Count -gt 0)
                {
                    ConvertTo-SafeExportRows -Rows $PurviewRows |
                        Export-Excel -Path $TempPath -WorksheetName 'Purview Roles' -TableName 'PurviewRoleInventory' -TableStyle $TableStyle -AutoSize -FreezeTopRow -AutoFilter -NoNumberConversion '*' -NoHyperLinkConversion '*'
                }
                else
                {
                    $EmptyPurviewTable = [System.Data.DataTable]::new()
                    foreach ($Column in @('RoleGroup', 'MemberName', 'Role', 'RoleGroupGuid', 'MemberUPN', 'MemberType', 'DirectoryObjectId', 'MatchStatus', 'PIMGroupName', 'Details'))
                    {
                        [void]$EmptyPurviewTable.Columns.Add($Column, [string])
                    }
                    Export-Excel -InputObject $EmptyPurviewTable -Path $TempPath -WorksheetName 'Purview Roles' -TableName 'PurviewRoleInventory' -TableStyle $TableStyle -AutoSize -FreezeTopRow -AutoFilter -NoNumberConversion '*' -NoHyperLinkConversion '*'
                }
            }
            if ($IsPermissionAudit -and @($Diagnostics.Services) -contains 'Microsoft Intune RBAC')
            {
                $IntuneRows = @($Diagnostics.IntuneRoleAssignments)
                if ($IntuneRows.Count -gt 0)
                {
                    ConvertTo-SafeExportRows -Rows $IntuneRows |
                        Export-Excel -Path $TempPath -WorksheetName 'Intune Roles' -TableName 'IntuneRoleAssignments' -TableStyle $TableStyle -AutoSize -FreezeTopRow -AutoFilter -NoNumberConversion '*' -NoHyperLinkConversion '*'
                }
                else
                {
                    $EmptyIntuneTable = [System.Data.DataTable]::new()
                    foreach ($Column in @('RoleName', 'AssignmentName', 'MemberType', 'MemberName', 'MemberUPN', 'MemberId', 'MatchStatus', 'PIMGroupName', 'ScopeType', 'ScopeGroups', 'ScopeTags', 'RoleType', 'AssignmentId', 'Details'))
                    {
                        [void]$EmptyIntuneTable.Columns.Add($Column, [string])
                    }
                    Export-Excel -InputObject $EmptyIntuneTable -Path $TempPath -WorksheetName 'Intune Roles' -TableName 'IntuneRoleAssignments' -TableStyle $TableStyle -AutoSize -FreezeTopRow -AutoFilter -NoNumberConversion '*' -NoHyperLinkConversion '*'
                }
            }
            if ($IsPermissionAudit)
            {
                foreach ($Service in @($Diagnostics.Services | Select-Object -Unique))
                {
                    $SheetName = $ServiceSheets[$Service]
                    if (-not $SheetName) { throw "No audit worksheet is defined for selected service '$(Get-PermissionAuditDisplayName -Service $Service)'." }
                    $ServiceRows = @($Diagnostics.ServiceFindings | Where-Object { $_.Service -eq $Service })
                    if ($ServiceRows.Count -eq 0)
                    {
                        $ServiceRows = @($Diagnostics.Coverage | Where-Object { $_.Service -eq $Service })
                    }
                    if ($ServiceRows.Count -eq 0)
                    {
                        $ServiceRows = @(New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' `
                            -Details 'No findings or coverage were recorded for this service. Review the scan diagnostics; this does not prove no access.')
                    }
                    $ServiceTable = 'Audit' + ($SheetName -replace '[^A-Za-z0-9]', '')
                    $SafeServiceRows = @(ConvertTo-SafeExportRows -Rows $ServiceRows)
                    foreach ($Row in $SafeServiceRows)
                    {
                        foreach ($Property in $Row.PSObject.Properties)
                        {
                            if (([string]$Property.Value).Length -gt 32767)
                            {
                                throw "Service '$(Get-PermissionAuditDisplayName -Service $Service)' field '$($Property.Name)' exceeds Excel's 32,767-character cell limit. Export to CSV to retain the complete service findings."
                            }
                        }
                    }
                    $SafeServiceRows |
                        Export-Excel -Path $TempPath -WorksheetName $SheetName -TableName $ServiceTable -TableStyle $TableStyle -AutoSize -FreezeTopRow -AutoFilter -NoNumberConversion '*' -NoHyperLinkConversion '*'
                }
            }
            if ($null -ne $Diagnostics)
            {
                $ConnectionRows = @($Diagnostics.Connections | Where-Object { $null -ne $_ })
                if ($ConnectionRows.Count -eq 0) { $ConnectionRows = @($Diagnostics.Connection) }
                $ConnectionRows = @($ConnectionRows | Select-Object -Property CapturedUtc, Section, Caller, Service,
                    Account, TenantId, AuthType, Environment, ApiHost, Endpoint, ClientId, ContextScope, Scopes,
                    GraphAuthenticationVersion, PowerShellVersion, ModulePrefix, Verification,
                    @{ Name = 'ReportMode'; Expression = { $Diagnostics.ReportMode } },
                    @{ Name = 'CompletedUtc'; Expression = { $Diagnostics.CompletedUtc } })
                $ConnectionRows = @($Previous['Connection']) + $ConnectionRows
                ConvertTo-SafeExportRows -Rows $ConnectionRows |
                    Export-Excel -Path $TempPath -WorksheetName 'Connection' -TableName 'GraphConnection' -TableStyle $TableStyle -AutoSize -FreezeTopRow -NoNumberConversion '*' -NoHyperLinkConversion '*'
                $ApiRows = @($Previous['API requests']) + @($Diagnostics.ApiRequests | Where-Object { $null -ne $_ })
                if ($ApiRows.Count -gt 0)
                {
                    ConvertTo-SafeExportRows -Rows $ApiRows |
                        Export-Excel -Path $TempPath -WorksheetName 'API requests' -TableName 'GraphApiRequests' -TableStyle $TableStyle -AutoSize -FreezeTopRow -NoNumberConversion '*' -NoHyperLinkConversion '*'
                }
                if ($IsPermissionAudit -and @($Diagnostics.ServiceConnections).Count -gt 0)
                {
                    ConvertTo-SafeExportRows -Rows (@($Previous['Service connections']) + @($Diagnostics.ServiceConnections)) |
                        Export-Excel -Path $TempPath -WorksheetName 'Service connections' -TableName 'ServiceConnections' -TableStyle $TableStyle -AutoSize -FreezeTopRow -NoNumberConversion '*' -NoHyperLinkConversion '*'
                }
                if ($IsPermissionAudit -and @($Diagnostics.Services).Count -gt 0)
                {
                    $CoverageRows = @($Previous['Coverage'] | Where-Object { $_.Service -notin @($Diagnostics.Services) }) +
                        @($Diagnostics.Coverage | Select-Object Service, Status, Scope, Details)
                    if ($CoverageRows.Count -gt 0)
                    {
                        ConvertTo-SafeExportRows -Rows $CoverageRows |
                            Export-Excel -Path $TempPath -WorksheetName 'Coverage' -TableName 'AuditCoverage' -TableStyle $TableStyle -AutoSize -FreezeTopRow -AutoFilter -NoNumberConversion '*' -NoHyperLinkConversion '*'
                    }
                }
            }
            if ($IsPermissionAudit)
            {
                $Package = Open-ExcelPackage -Path $TempPath -ErrorAction Stop
                try
                {
                    $Sheet = $Package.Workbook.Worksheets[$PrimarySheet]
                    if ($Sheet) { $Package.Workbook.Worksheets.MoveToStart($PrimarySheet) }
                    if ($IncludeAzure)
                    {
                        $Sheet.Column(4).Width = 70
                        $Sheet.Column(4).Style.WrapText = $true
                        $Sheet.Column(4).Style.VerticalAlignment = [OfficeOpenXml.Style.ExcelVerticalAlignment]::Top
                        for ($Index = 0; $Index -lt $SafeRows.Count; $Index++)
                        {
                            $Text = [string]$SafeRows[$Index].'Azure IAM Assignments'
                            if (-not $Text) { continue }
                            $Lines = 0
                            foreach ($Line in ($Text -split '\r?\n'))
                            {
                                $Lines += [Math]::Max(1, [Math]::Ceiling($Line.Length / 65.0))
                            }
                            $Sheet.Row($Index + 2).Height = [Math]::Min(409, [Math]::Max(15, $Lines * 15))
                        }
                    }
                    $Package.Save()
                }
                finally { $Package.Dispose() }
            }
        }
        Move-Item -LiteralPath $TempPath -Destination $Path -Force -ErrorAction Stop
        if ($TempDiagnosticsPath)
        {
            $DiagnosticsPath = Get-ReportDiagnosticsPath -Path $Path
            try { Move-Item -LiteralPath $TempDiagnosticsPath -Destination $DiagnosticsPath -Force -ErrorAction Stop }
            catch { throw "CSV report was saved to '$Path', but its diagnostics could not be saved to '$DiagnosticsPath': $($_.Exception.Message)" }
        }
    }
    finally
    {
        if (Test-Path -LiteralPath $TempPath) { Remove-Item -LiteralPath $TempPath -ErrorAction Stop }
        if ($TempDiagnosticsPath -and (Test-Path -LiteralPath $TempDiagnosticsPath)) { Remove-Item -LiteralPath $TempDiagnosticsPath -ErrorAction Stop }
    }
}


function Export-AssignmentReport
{
    if (@($Script:ReportRows).Count -eq 0) { throw 'Run a report with findings before exporting.' }
    $Dialog = New-Object System.Windows.Forms.SaveFileDialog
    try
    {
        $Dialog.Title = 'Export assignment report'
        $ExcelAvailable = [bool](Get-Module -ListAvailable -Name ImportExcel)
        $Dialog.Filter = if ($ExcelAvailable) { 'Excel workbook (*.xlsx)|*.xlsx|CSV files (*.csv)|*.csv' } else { 'CSV files (*.csv)|*.csv|Excel workbook (*.xlsx)|*.xlsx' }
        $Dialog.DefaultExt = if ($ExcelAvailable) { 'xlsx' } else { 'csv' }
        $Dialog.AddExtension = $true
        $Dialog.OverwritePrompt = $true
        $ReportName = switch ($Script:ReportMode)
        {
            'OneEligible' { 'one-group-eligible' }
            'AllEligible' { 'All-Eligible' }
            'Permanent' { 'All-Permanent' }
            'EntraRoles' { 'Entra-Roles' }
            default { throw 'The report type is unavailable. Run the report again before exporting.' }
        }
        $Dialog.FileName = "$(Get-Date -Format 'yyyy-MM-dd_HHmm')-$ReportName-PIM-Assignment-Report"
        if ($null -eq $Script:ReportDiagnostics) { throw 'Report diagnostics are unavailable. Run the report again before exporting.' }
        if ($Dialog.ShowDialog($Script:MainForm) -ne [System.Windows.Forms.DialogResult]::OK) { return }
        $DiagnosticsPath = if ([System.IO.Path]::GetExtension($Dialog.FileName) -eq '.csv') { Get-ReportDiagnosticsPath -Path $Dialog.FileName } else { $null }
        if ($DiagnosticsPath -and (Test-Path -LiteralPath $DiagnosticsPath) -and
            [System.Windows.Forms.MessageBox]::Show($Script:MainForm, "Replace existing diagnostics file '$DiagnosticsPath'?",
                'Confirm diagnostics overwrite', [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning) -ne [System.Windows.Forms.DialogResult]::Yes) { return }
        Write-AssignmentReportFile -Path $Dialog.FileName -Rows @($Script:ReportRows) -Diagnostics $Script:ReportDiagnostics
        Write-UiLog "Assignment report exported to '$($Dialog.FileName)' ($(@($Script:ReportRows).Count) findings)."
        if ($DiagnosticsPath) { Write-UiLog "Report diagnostics exported to '$DiagnosticsPath'." }
    }
    finally { $Dialog.Dispose() }
}

# ============================================================
# ^^^^^ Shared Report Summaries, Serialization, and Export ^^^^^
# ============================================================


# ======================================================================
# ^^^^^ Read-only Assignment Reports ^^^^^
# ======================================================================

################################################################################
# ======================================================================
# MARK: Cross-service Permission Audit
# ======================================================================

# ============================================================
# MARK: Permission Audit Shared Helpers
# ============================================================

function New-PermissionAuditRow
{
    param(
        $Group, [string]$Service, [string]$RoleName, [string]$Scope,
        [string]$State = 'Assignment observed', [string]$PrincipalId,
        [string]$Path, [string]$AssignmentId, [string]$RoleDefinitionId,
        [string]$RoleGroup, [string]$Conditions, [string]$Details,
        [ValidateSet('Assignment', 'Coverage', 'Group')][string]$RecordType = 'Assignment',
        [string]$Status = 'Observed'
    )
    [pscustomobject][ordered]@{
        RecordType = $RecordType
        Status = $Status
        GroupName = [string]$Group.displayName
        GroupId = [string]$Group.id
        Service = $Service
        RoleName = $RoleName
        RoleGroup = $RoleGroup
        Scope = $Scope
        AssignmentState = $State
        AssignedPrincipalId = $PrincipalId
        AccessPath = $Path
        AssignmentId = $AssignmentId
        RoleDefinitionId = $RoleDefinitionId
        Conditions = $Conditions
        Details = $Details
    }
}


function Invoke-PermissionAuditRead
{
    param([string]$Service, [string]$Operation, [scriptblock]$Action)
    $Origin = Get-DiagnosticContext
    $Entry = [pscustomobject][ordered]@{
        TimestampUtc = [datetime]::UtcNow.ToString('o')
        Section = 'Permission Audit'
        Caller = $Origin.Caller
        Account = $Script:AuditAccount
        TenantId = $Script:AuditTenant
        Method = 'Read'
        Uri = Get-GraphRequestLogUri -Uri $Operation
        HttpStatusCode = $null
        Outcome = 'Pending'
        Service = $Service
    }
    Write-UiLog "Permission audit read [$(Get-PermissionAuditDisplayName -Service $Service)]: $($Entry.Uri)"
    try
    {
        & $Action
        $Entry.Outcome = 'Completed'
    }
    catch
    {
        $Entry.Outcome = 'Failed'
        throw
    }
    finally
    {
        if ($Script:CaptureReportApi) { $Script:ReportApiRequests.Add($Entry) }
        Add-SessionDiagnostic -Kind ApiRequest -Entry $Entry
        Write-UiLog "Permission audit read [$(Get-PermissionAuditDisplayName -Service $Service)]: $($Entry.Outcome); $($Entry.Uri)"
    }
}


function Add-PermissionAuditConnection
{
    param([string]$Service, [string]$Account, [string]$TenantId, [string]$Environment,
        [string]$Endpoint, [string]$Prefix, [string]$Verification)
    $Origin = Get-DiagnosticContext
    $Entry = [pscustomobject][ordered]@{
        CapturedUtc = [datetime]::UtcNow.ToString('o')
        Section = 'Permission Audit'
        Caller = $Origin.Caller
        Service = $Service
        Account = $Account
        TenantId = $TenantId
        Environment = $Environment
        Endpoint = $Endpoint
        ModulePrefix = $Prefix
        Verification = $Verification
    }
    $Script:PermissionAuditConnections.Add($Entry)
    Add-SessionDiagnostic -Kind Connection -Entry $Entry
}


function Request-PermissionAuditGraphScopes
{
    param($ExpectedContext, [string[]]$Scopes)
    $Scopes = @($Scopes | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $Context = Get-GraphContext
    if (-not $Context -or $Context.TenantId -ne $ExpectedContext.TenantId -or
        $Context.Account -ne $ExpectedContext.Account -or $Context.Environment -ne 'Global')
    {
        throw 'Graph tenant/account/environment changed. Check connection and restart the audit.'
    }
    $Missing = @($Scopes | Where-Object { $Context.Scopes -notcontains $_ })
    if ($Missing.Count -eq 0) { return }
    Write-UiLog "Requesting audit Graph read scopes: $($Missing -join ', ')."
    Connect-MgGraph -TenantId $Context.TenantId -ContextScope Process `
        -Scopes @(@($Context.Scopes) + $Scopes | Sort-Object -Unique) -ErrorAction Stop | Out-Null
    $Context = Get-GraphContext
    if (-not $Context -or $Context.TenantId -ne $ExpectedContext.TenantId -or
        $Context.Account -ne $ExpectedContext.Account -or $Context.Environment -ne 'Global')
    {
        throw 'Graph tenant/account/environment changed during consent. Check connection and restart the audit.'
    }
    if (@($Scopes | Where-Object { $Context.Scopes -notcontains $_ }).Count -gt 0)
    {
        throw "Required read scopes are still missing after consent: $($Scopes -join ', ')."
    }
}

# ============================================================
# ^^^^^ Permission Audit Shared Helpers ^^^^^
# ============================================================


# ============================================================
# MARK: Permission Audit Group Discovery and Access Paths
# ============================================================

function Get-PermissionAuditGroups
{
    $Seen = @{}
    foreach ($Resource in @(Get-GraphCollection -Uri 'https://graph.microsoft.com/beta/identityGovernance/privilegedAccess/group/resources'))
    {
        $Id = [guid]::Empty
        if (-not [guid]::TryParse([string]$Resource.id, [ref]$Id)) { throw 'PIM discovery returned an invalid group ID.' }
        if ($Seen.ContainsKey([string]$Id)) { continue }
        $Seen[[string]$Id] = $true
        $Group = Invoke-PimGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/groups/${Id}?`$select=id,displayName,securityEnabled,mailEnabled,groupTypes,isAssignableToRole,resourceProvisioningOptions"
        if ([string]$Group.id -ne [string]$Id -or [string]::IsNullOrWhiteSpace([string]$Group.displayName))
        {
            throw "Cannot resolve PIM-managed group $Id. Discovery is incomplete; no report will be published."
        }
        $Group
    }
}


function Get-PermissionAuditPaths
{
    param([object[]]$Groups)
    $Index = @{}
    $Parents = @{}
    foreach ($Group in $Groups)
    {
        $Queue = [System.Collections.Generic.Queue[object]]::new()
        $Queue.Enqueue([pscustomobject]@{ Principal = $Group; Ids = @([string]$Group.id) })
        $Visited = @{}
        while ($Queue.Count -gt 0)
        {
            $Current = $Queue.Dequeue()
            $Id = [string]$Current.Principal.id
            if ($Visited.ContainsKey($Id)) { continue }
            $Visited[$Id] = $true
            if (-not $Index.ContainsKey($Id)) { $Index[$Id] = [System.Collections.Generic.List[object]]::new() }
            $Index[$Id].Add([pscustomobject]@{
                Group = $Group
                Principal = $Current.Principal
                Direct = $Id -eq [string]$Group.id
                Path = $Current.Ids -join ' -> '
            })
            if (-not $Parents.ContainsKey($Id))
            {
                $Parents[$Id] = @(Get-GraphCollection -Uri "https://graph.microsoft.com/v1.0/groups/$Id/memberOf/microsoft.graph.group?`$select=id,displayName,securityEnabled,mailEnabled,groupTypes,isAssignableToRole")
            }
            foreach ($Parent in $Parents[$Id])
            {
                $ParentId = [guid]::Empty
                if (-not [guid]::TryParse([string]$Parent.id, [ref]$ParentId) -or
                    [string]::IsNullOrWhiteSpace([string]$Parent.displayName)) { throw "Invalid parent group for $Id." }
                # Microsoft 365 and role-assignable groups do not support nested group membership.
                if ($Parent.groupTypes -contains 'Unified' -or $Parent.isAssignableToRole -eq $true)
                {
                    throw "Unexpected unsupported nested group relationship: $Id -> $ParentId."
                }
                $Queue.Enqueue([pscustomobject]@{ Principal = $Parent; Ids = @($Current.Ids) + [string]$ParentId })
            }
        }
    }
    return ,$Index
}

# ============================================================
# ^^^^^ Permission Audit Group Discovery and Access Paths ^^^^^
# ============================================================


# ============================================================
# MARK: Permission Audit Service Collectors and Connections
# ============================================================

# ==================================================
# MARK: Entra Directory and Application Collectors
# ==================================================

function Get-PermissionAuditEntraRows
{
    param([object[]]$Groups)
    foreach ($Group in $Groups)
    {
        foreach ($Assignment in @(Get-EntraRoleReportRows -Group $Group))
        {
            $Scope = if ($Assignment.DirectoryScopeId) { $Assignment.DirectoryScopeId } else { $Assignment.AppScopeId }
            New-PermissionAuditRow -Group $Group -Service 'Entra directory roles' -RoleName $Assignment.RoleName `
                -Scope $Scope -PrincipalId $Group.id -Path $Group.id -AssignmentId $Assignment.AssignmentId `
                -RoleDefinitionId $Assignment.RoleDefinitionId -State 'Active directory role'
        }
        foreach ($Assignment in @(Get-EntraRoleEligibilityReportRows -Group $Group))
        {
            $Scope = if ($Assignment.DirectoryScopeId) { $Assignment.DirectoryScopeId } else { $Assignment.AppScopeId }
            New-PermissionAuditRow -Group $Group -Service 'Entra directory roles' -RoleName $Assignment.RoleName `
                -Scope $Scope -PrincipalId $Group.id -Path $Group.id -AssignmentId $Assignment.AssignmentId `
                -RoleDefinitionId $Assignment.RoleDefinitionId -State $Assignment.Finding `
                -Details "StartUtc=$($Assignment.StartUtc); EndUtc=$($Assignment.EndUtc)"
        }
    }
}


function Get-PermissionAuditAppRows
{
    param([object[]]$Groups)
    $Applications = @{}
    foreach ($Group in $Groups)
    {
        foreach ($Assignment in @(Get-GraphCollection -Uri "https://graph.microsoft.com/v1.0/groups/$($Group.id)/appRoleAssignments"))
        {
            if ([string]$Assignment.principalId -ne [string]$Group.id -or -not $Assignment.resourceId -or
                -not $Assignment.appRoleId -or -not $Assignment.id) { throw "Incomplete application assignment for $($Group.id)." }
            $ResourceId = [string]$Assignment.resourceId
            if (-not $Applications.ContainsKey($ResourceId))
            {
                $Applications[$ResourceId] = Invoke-PimGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/${ResourceId}?`$select=id,displayName,appRoles"
            }
            $Application = $Applications[$ResourceId]
            if ([string]$Application.id -ne $ResourceId -or -not $Application.displayName) { throw "Invalid application $ResourceId." }
            $RoleName = 'Default access (no specific app role)'
            if ([string]$Assignment.appRoleId -ne [guid]::Empty.ToString())
            {
                $Role = @($Application.appRoles | Where-Object { [string]$_.id -eq [string]$Assignment.appRoleId })
                if ($Role.Count -ne 1 -or -not $Role[0].displayName) { throw "Cannot resolve app role $($Assignment.appRoleId) in $ResourceId." }
                $RoleName = [string]$Role[0].displayName
            }
            New-PermissionAuditRow -Group $Group -Service 'Enterprise application role assignments' `
                -RoleName $RoleName -Scope "/servicePrincipals/$ResourceId" -RoleGroup $Application.displayName `
                -PrincipalId $Group.id -Path $Group.id -AssignmentId $Assignment.id -RoleDefinitionId $Assignment.appRoleId `
                -Details 'Nested groups are not expanded: enterprise application group assignments do not cascade through nested groups.'
        }
    }
}

# ==================================================
# ^^^^^ Entra Directory and Application Collectors ^^^^^
# ==================================================


# ==================================================
# MARK: Azure Connection and ARM Paging
# ==================================================

function Connect-PermissionAuditAzure
{
    param($Context)
    if (-not (Get-Module -ListAvailable -Name Az.Accounts)) { throw 'Az.Accounts is required. Install it in this PowerShell host before auditing Azure or Power Platform.' }
    Import-Module Az.Accounts -ErrorAction Stop
    $Profile = Get-AzContext -ErrorAction Stop
    if ($null -eq $Profile -or [string]$Profile.Tenant.Id -ne [string]$Context.TenantId)
    {
        $ConfigCommand = Get-Command Update-AzConfig -ErrorAction SilentlyContinue
        if ($ConfigCommand -and $ConfigCommand.Parameters.ContainsKey('LoginExperienceV2'))
        {
            Update-AzConfig -LoginExperienceV2 Off -Scope Process -ErrorAction Stop | Out-Null
        }
        Connect-AzAccount -Tenant $Context.TenantId -Scope Process -SkipContextPopulation -ErrorAction Stop | Out-Null
        $Profile = Get-AzContext -ErrorAction Stop
    }
    if ($null -eq $Profile -or [string]$Profile.Tenant.Id -ne [string]$Context.TenantId -or
        $Profile.Environment.Name -ne 'AzureCloud') { throw 'Azure must be connected to the Graph tenant in the public Azure cloud.' }
    Add-PermissionAuditConnection -Service 'Azure authentication' -Account $Profile.Account.Id -TenantId $Profile.Tenant.Id `
        -Environment $Profile.Environment.Name -Endpoint 'https://management.azure.com' -Verification 'Tenant ID matched to Graph'
    return $Profile
}


function Get-PermissionAuditHttpCollection
{
    param([string]$Uri, [string]$Service, $Profile, [switch]$PowerPlatform, [switch]$Single)
    $HostName = if ($PowerPlatform) { 'api.powerplatform.com' } else { 'management.azure.com' }
    $Seen = @{}
    while ($Uri)
    {
        $Parsed = [uri]$Uri
        if ($Parsed.Scheme -ne 'https' -or $Parsed.Host -ne $HostName -or $Parsed.Port -ne 443 -or
            $Parsed.UserInfo -or $Seen.ContainsKey($Uri)) { throw "Invalid or repeated $(Get-PermissionAuditDisplayName -Service $Service) pagination URL." }
        $Seen[$Uri] = $true
        $Response = Invoke-PermissionAuditRead -Service $Service -Operation $Uri -Action {
            if ($PowerPlatform)
            {
                $Token = Get-AzAccessToken -ResourceUrl 'https://api.powerplatform.com/' -TenantId $Profile.Tenant.Id -DefaultProfile $Profile -ErrorAction Stop
                $TokenText = if ($Token.Token -is [System.Security.SecureString]) {
                    [System.Net.NetworkCredential]::new('', $Token.Token).Password
                } else { [string]$Token.Token }
                try
                {
                    Invoke-RestMethod -Method Get -Uri $Uri -Headers @{ Authorization = "Bearer $TokenText" } -ErrorAction Stop
                }
                finally { $TokenText = $null; $Token = $null }
            }
            else
            {
                $Result = Invoke-AzRestMethod -Method GET -Uri $Uri -DefaultProfile $Profile -ErrorAction Stop
                if ([int]$Result.StatusCode -lt 200 -or [int]$Result.StatusCode -ge 300)
                {
                    throw "Azure returned HTTP $($Result.StatusCode) for $(Get-GraphRequestLogUri -Uri $Uri)."
                }
                $Result.Content | ConvertFrom-Json -ErrorAction Stop
            }
        }
        if ($Single) { return $Response }
        if ($null -eq $Response -or $null -eq $Response.PSObject.Properties['value'] -or $null -eq $Response.value)
        {
            throw "$(Get-PermissionAuditDisplayName -Service $Service) returned an invalid collection."
        }
        foreach ($Item in $Response.value) { $Item }
        $Uri = [string]$Response.nextLink
        if (-not $Uri) { $Uri = [string]$Response.'@odata.nextLink' }
    }
}

# ==================================================
# ^^^^^ Azure Connection and ARM Paging ^^^^^
# ==================================================


# ==================================================
# MARK: Azure Scope Discovery and RBAC Inventory
# ==================================================

function Add-PermissionAuditAzureScope
{
    param([string]$TenantId, [string]$Scope, $Profile, [hashtable]$State, [switch]$IncludeDescendants)
    $Service = 'Azure resource RBAC'
    $Key = "$TenantId|$Scope"
    if ($State.Scopes.ContainsKey($Key)) { return }
    $State.Scopes[$Key] = $true
    $Assignments = [System.Collections.Generic.List[object]]::new()
    $Queries = if ($IncludeDescendants) { @('Subscription and descendants', 'Scope and ancestors') } else { @('Scope and ancestors') }
    foreach ($Query in $Queries)
    {
        try
        {
            $Items = @(Invoke-PermissionAuditRead -Service $Service -Operation "Azure IAM $TenantId $Scope $Query" -Action {
                if ($Query -eq 'Subscription and descendants') { Get-AzRoleAssignment -DefaultProfile $Profile -ErrorAction Stop }
                else { Get-AzRoleAssignment -Scope $Scope -AtScope -DefaultProfile $Profile -ErrorAction Stop }
            })
            foreach ($Item in $Items) { $Assignments.Add($Item) }
            $State.Rows.Add((New-PermissionAuditRow -Service $Service -RecordType Coverage -Status Collected -Scope "$TenantId $Scope" -Details "$Query`: $($Items.Count) assignments returned."))
        }
        catch
        {
            $State.Rows.Add((New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' -Scope "$TenantId $Scope" -Details "$Query`: $($_.Exception.Message)"))
        }
    }
    foreach ($Assignment in $Assignments)
    {
        if (-not $Assignment.Scope -or -not $Assignment.RoleAssignmentId)
        {
            $State.Rows.Add((New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' -Scope "$TenantId $Scope" -Details 'Azure returned an assignment without its original scope or assignment ID.'))
            continue
        }
        $AssignmentKey = "$TenantId|$($Assignment.RoleAssignmentId)"
        if ($State.Assignments.ContainsKey($AssignmentKey)) { continue }
        $State.Assignments[$AssignmentKey] = $true
        $OriginalScope = ([string]$Assignment.Scope).TrimEnd('/')
        if (-not $OriginalScope) { $OriginalScope = '/' }
        $SubscriptionId = ''; $SubscriptionName = ''; $ResourceGroup = ''; $ResourceName = ''
        $ScopeName = $OriginalScope
        if ($OriginalScope -eq '/') { $ScopeType = 'Tenant Root' }
        elseif ($OriginalScope -match '^/providers/Microsoft.Management/managementGroups/([^/]+)$')
        {
            $ScopeType = 'Management Group'; $ScopeName = $Matches[1]
            if ($State.ManagementNames.ContainsKey("$TenantId|$ScopeName")) { $ScopeName = $State.ManagementNames["$TenantId|$ScopeName"] }
        }
        elseif ($OriginalScope -match '^/subscriptions/([^/]+)(/.*)?$')
        {
            $SubscriptionId = $Matches[1]
            if ($State.SubscriptionNames.ContainsKey("$TenantId|$SubscriptionId")) { $SubscriptionName = $State.SubscriptionNames["$TenantId|$SubscriptionId"] }
            if ($OriginalScope -match '^/subscriptions/[^/]+$') { $ScopeType = 'Subscription'; $ScopeName = $SubscriptionName }
            elseif ($OriginalScope -match '^/subscriptions/[^/]+/resourceGroups/([^/]+)$') { $ScopeType = 'Resource Group'; $ResourceGroup = $Matches[1]; $ScopeName = $ResourceGroup }
            else
            {
                $ScopeType = 'Resource'
                if ($OriginalScope -match '^/subscriptions/[^/]+/resourceGroups/([^/]+)/') { $ResourceGroup = $Matches[1] }
                $ResourceName = ($OriginalScope -split '/')[-1]; $ScopeName = $ResourceName
            }
        }
        else { $ScopeType = 'Other' }
        $IdentityResolution = 'Resolved'
        if (-not $Assignment.ObjectId -or -not $Assignment.DisplayName -or -not $Assignment.ObjectType -or
            $Assignment.ObjectType -eq 'Unknown' -or ($Assignment.ObjectType -eq 'User' -and -not $Assignment.SignInName))
        {
            $IdentityResolution = 'Unresolved or incomplete'
            $IdentityKey = "$TenantId|$($Assignment.ObjectId)"
            if (-not $State.Unresolved.ContainsKey($IdentityKey))
            {
                $State.Unresolved[$IdentityKey] = $true
                $State.Rows.Add((New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' -Scope "$TenantId $OriginalScope" `
                    -Details "Identity '$($Assignment.ObjectId)' could not be fully resolved; it may be deleted or directory read permissions may be missing."))
            }
        }
        $Script:AzureIAMInventory.Add([pscustomobject][ordered]@{
            TenantId = $TenantId; SubscriptionName = $SubscriptionName; SubscriptionId = $SubscriptionId
            ScopeType = $ScopeType; ScopeName = $ScopeName; ResourceGroupName = $ResourceGroup; ResourceName = $ResourceName
            DisplayName = $Assignment.DisplayName; SignInName = $Assignment.SignInName
            UserPrincipalName = if ($Assignment.ObjectType -eq 'User') { $Assignment.SignInName } else { '' }
            ObjectType = $Assignment.ObjectType; ObjectId = $Assignment.ObjectId; IdentityResolution = $IdentityResolution
            RoleDefinitionName = $Assignment.RoleDefinitionName; RoleDefinitionId = $Assignment.RoleDefinitionId
            AssignmentScope = $OriginalScope; RoleAssignmentId = $Assignment.RoleAssignmentId
            Condition = $Assignment.Condition; ConditionVersion = $Assignment.ConditionVersion; CanDelegate = $Assignment.CanDelegate
        })
    }
}


function Get-PermissionAuditAzureRows
{
    param([object[]]$Groups, [hashtable]$Paths, $Profile)
    $Service = 'Azure resource RBAC'
    if (-not (Get-Module -ListAvailable -Name Az.Resources)) { throw 'Az.Resources is required for Azure resource roles. Install-Module Az.Resources -Scope CurrentUser' }
    Import-Module Az.Resources -ErrorAction Stop
    $State = @{ Scopes = @{}; Assignments = @{}; Unresolved = @{}; ManagementNames = @{}; SubscriptionNames = @{}
        Rows = [System.Collections.Generic.List[object]]::new() }
    try
    {
        $Tenants = @(Invoke-PermissionAuditRead -Service $Service -Operation 'Azure tenant discovery' -Action { Get-AzTenant -DefaultProfile $Profile -ErrorAction Stop })
        if ($Tenants.Count -eq 0) { throw 'Azure tenant discovery returned no tenants; the inventory could not be collected.' }
        $State.Rows.Add((New-PermissionAuditRow -Service $Service -RecordType Coverage -Status Collected -Scope 'Tenant discovery' -Details "$($Tenants.Count) visible tenants discovered. Visibility does not establish completeness."))
        $Subscriptions = [System.Collections.Generic.List[object]]::new()
        foreach ($Tenant in $Tenants)
        {
            try
            {
                if (-not $Tenant.Id) { throw 'Azure returned a tenant without an ID.' }
                $Items = @(Invoke-PermissionAuditRead -Service $Service -Operation "Azure subscription discovery $($Tenant.Id)" -Action {
                    Get-AzSubscription -TenantId $Tenant.Id -DefaultProfile $Profile -ErrorAction Stop
                })
                foreach ($Subscription in $Items)
                {
                    if (-not $Subscription.Id -or [string]$Subscription.TenantId -ne [string]$Tenant.Id) { throw "Invalid subscription identity returned for tenant $($Tenant.Id)." }
                    $Key = "$($Tenant.Id)|$($Subscription.Id)"
                    if ($State.SubscriptionNames.ContainsKey($Key)) { continue }
                    $State.SubscriptionNames[$Key] = $Subscription.Name
                    $Subscriptions.Add($Subscription)
                }
                $State.Rows.Add((New-PermissionAuditRow -Service $Service -RecordType Coverage -Status Collected -Scope "Tenant $($Tenant.Id)" -Details "$($Items.Count) visible subscriptions discovered."))
            }
            catch { $State.Rows.Add((New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' -Scope "Subscription discovery $($Tenant.Id)" -Details $_.Exception.Message)) }
        }
        foreach ($Tenant in $Tenants)
        {
            try
            {
                $Enabled = @($Subscriptions | Where-Object { $_.TenantId -eq $Tenant.Id -and $_.State -eq 'Enabled' })
                if ($Enabled.Count -gt 0) { $TenantProfile = Set-AzContext -TenantId $Tenant.Id -SubscriptionId $Enabled[0].Id -Scope Process -ErrorAction Stop }
                else { $TenantProfile = Set-AzContext -TenantId $Tenant.Id -Scope Process -ErrorAction Stop }
                if ([string]$TenantProfile.Tenant.Id -ne [string]$Tenant.Id) { throw "Azure context does not match tenant $($Tenant.Id)." }
                $ManagementGroups = @(Invoke-PermissionAuditRead -Service $Service -Operation "Azure management group discovery $($Tenant.Id)" -Action {
                    Get-AzManagementGroup -DefaultProfile $TenantProfile -ErrorAction Stop
                })
                foreach ($ManagementGroup in $ManagementGroups) { $State.ManagementNames["$($Tenant.Id)|$($ManagementGroup.Name)"] = $ManagementGroup.DisplayName }
                foreach ($ManagementGroup in $ManagementGroups)
                {
                    Add-PermissionAuditAzureScope -TenantId $Tenant.Id -Scope "/providers/Microsoft.Management/managementGroups/$($ManagementGroup.Name)" -Profile $TenantProfile -State $State
                }
                $State.Rows.Add((New-PermissionAuditRow -Service $Service -RecordType Coverage -Status Collected -Scope "Management groups $($Tenant.Id)" -Details "$($ManagementGroups.Count) visible management groups discovered."))
            }
            catch { $State.Rows.Add((New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' -Scope "Management groups $($Tenant.Id)" -Details $_.Exception.Message)) }
        }
        foreach ($Subscription in $Subscriptions)
        {
            try
            {
                $SubscriptionProfile = Set-AzContext -SubscriptionId $Subscription.Id -TenantId $Subscription.TenantId -Scope Process -ErrorAction Stop
                if ([string]$SubscriptionProfile.Tenant.Id -ne [string]$Subscription.TenantId -or [string]$SubscriptionProfile.Subscription.Id -ne [string]$Subscription.Id) { throw "Azure context does not match subscription $($Subscription.Id)." }
                Add-PermissionAuditAzureScope -TenantId $Subscription.TenantId -Scope "/subscriptions/$($Subscription.Id)" -Profile $SubscriptionProfile -State $State -IncludeDescendants
            }
            catch { $State.Rows.Add((New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' -Scope "Subscription $($Subscription.Id)" -Details $_.Exception.Message)) }
        }
    }
    finally
    {
        try { Set-AzContext -Context $Profile -Scope Process -ErrorAction Stop | Out-Null }
        catch
        {
            $State.Rows.Add((New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' -Scope 'Azure context restoration' -Details $_.Exception.Message))
            Write-Warning "Unable to restore the original Azure context: $($_.Exception.Message)"
        }
    }
    foreach ($Assignment in $Script:AzureIAMInventory)
    {
        if ([string]$Assignment.TenantId -ne [string]$Profile.Tenant.Id -or $Assignment.ObjectType -notin @('Group', 'Unknown', '')) { continue }
        $MatchesForAssignment = @()
        $MatchState = 'Assignment observed'
        if ($Assignment.ObjectId -and $Paths.ContainsKey([string]$Assignment.ObjectId)) { $MatchesForAssignment = @($Paths[[string]$Assignment.ObjectId]) }
        elseif (-not $Assignment.ObjectId -and $Assignment.DisplayName)
        {
            $MatchState = 'Possible name match - unverified'
            $MatchesForAssignment = @($Groups | Where-Object { $_.displayName -eq $Assignment.DisplayName } | ForEach-Object {
                [pscustomobject]@{ Group = $_; Path = '' }
            })
        }
        foreach ($Match in $MatchesForAssignment)
        {
            $State.Rows.Add((New-PermissionAuditRow -Group $Match.Group -Service $Service -RoleName $Assignment.RoleDefinitionName `
                -Scope $Assignment.AssignmentScope -State $MatchState -PrincipalId $Assignment.ObjectId -Path $Match.Path `
                -AssignmentId $Assignment.RoleAssignmentId -RoleDefinitionId $Assignment.RoleDefinitionId -Conditions $Assignment.Condition `
                -Details "Tenant $($Assignment.TenantId). Original assignment scope; Azure inheritance applies. Name-only matches are unverified. Conditions, deny assignments, data-plane ACLs and user activation are not evaluated."))
        }
    }
    $State.Rows.ToArray()
}

# ==================================================
# ^^^^^ Azure Scope Discovery and RBAC Inventory ^^^^^
# ==================================================


# ==================================================
# MARK: Exchange and Purview Connection Verification
# ==================================================

function Connect-PermissionAuditExchange
{
    param($Context, [switch]$Compliance)
    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) { throw 'ExchangeOnlineManagement 3.2.0 or later is required for Purview/Exchange audit connections.' }
    Import-Module ExchangeOnlineManagement -MinimumVersion 3.2.0 -ErrorAction Stop
    $Prefix = if ($Compliance) { 'PIMC' } else { 'PIMX' }
    $Service = if ($Compliance) { 'Microsoft Purview compliance RBAC' } else { 'Exchange Online RBAC' }
    $RequiredCommands = @("Get-${Prefix}RoleGroup", "Get-${Prefix}RoleGroupMember")
    if (-not $Compliance) { $RequiredCommands += "Get-${Prefix}ManagementRoleAssignment" }
    $Connection = $null
    for ($Attempt = 0; $Attempt -lt 2; $Attempt++)
    {
        $Connections = @(Get-ConnectionInformation -ErrorAction Stop | Where-Object { $_.ModulePrefix -eq $Prefix })
        $Commands = @(
            foreach ($CommandName in $RequiredCommands)
            {
                Get-Command -Name $CommandName -ListImported -ErrorAction SilentlyContinue
            }
        )
        $CommandModules = @($Commands | Select-Object -ExpandProperty ModuleName -Unique)
        $Reason = ''
        $BoundConnections = @()
        if ($Commands.Count -ne $RequiredCommands.Count -or $CommandModules.Count -ne 1 -or -not $CommandModules[0])
        {
            $Reason = "Required commands are missing or do not belong to one imported service module: $($RequiredCommands -join ', ')."
        }
        else
        {
            $CommandModule = $CommandModules[0]
            $BoundConnections = @($Connections | Where-Object {
                $ModulePath = [string]$_.ModuleName
                $ModulePath -and (
                    $ModulePath -eq [string]$Commands[0].Module.Path -or
                    [System.IO.Path]::GetFileName($ModulePath) -eq $CommandModule -or
                    [System.IO.Path]::GetFileNameWithoutExtension($ModulePath) -eq $CommandModule)
            })
            if ($BoundConnections.Count -ne 1)
            {
                $Reason = "Found $($BoundConnections.Count) connection(s) backing imported module '$CommandModule'; expected one."
            }
            else
            {
                $Candidate = $BoundConnections[0]
                $IsCompliance = $false
                if ($Candidate.State -ne 'Connected')
                {
                    $Reason = "The command connection state is '$($Candidate.State)', not Connected."
                }
                elseif ([string]$Candidate.TenantID -ne [string]$Context.TenantId)
                {
                    $Reason = "The command connection tenant '$($Candidate.TenantID)' differs from Graph tenant '$($Context.TenantId)'."
                }
                elseif (-not [bool]::TryParse([string]$Candidate.IsEopSession, [ref]$IsCompliance) -or
                    $IsCompliance -ne [bool]$Compliance)
                {
                    $Reason = "The command connection IsEopSession value '$($Candidate.IsEopSession)' does not verify the required service (Compliance=$([bool]$Compliance))."
                }
                else { $Connection = $Candidate; break }
            }
        }
        Write-UiLog "Permission audit [$(Get-PermissionAuditDisplayName -Service $Service)] connection verification: $Reason"
        foreach ($Candidate in $Connections)
        {
            Write-UiLog "Permission audit connection: Prefix=$Prefix; ConnectionId=$($Candidate.ConnectionId); Module=$($Candidate.ModuleName); State=$($Candidate.State); TenantId=$($Candidate.TenantID); IsEopSession=$($Candidate.IsEopSession); Endpoint=$($Candidate.ConnectionUri)."
        }
        if ($Attempt -eq 0)
        {
            Set-PermissionAuditProgress "Connecting to dashboard/admin center: $(Get-PermissionAuditDisplayName -Service $Service)..."
            Write-UiLog "Permission audit [$(Get-PermissionAuditDisplayName -Service $Service)]: connecting as '$($Context.Account)' and importing $Prefix commands in the audit runspace."
            if ($Compliance)
            {
                Connect-IPPSSession -UserPrincipalName $Context.Account -Prefix $Prefix -ShowBanner:$false -ErrorAction Stop | Out-Null
            }
            else
            {
                Connect-ExchangeOnline -UserPrincipalName $Context.Account -Prefix $Prefix -ShowBanner:$false -ErrorAction Stop | Out-Null
            }
        }
    }
    if ($null -eq $Connection)
    {
        throw "Cannot verify $Prefix after connecting. $Reason No assignments were queried. Review the connection diagnostics in the activity log."
    }
    Add-PermissionAuditConnection -Service $Service -Account $Connection.UserPrincipalName -TenantId $Connection.TenantID `
        -Endpoint $Connection.ConnectionUri -Prefix $Prefix -Verification 'Imported audit commands bound to this connection; tenant ID and service type matched'
    return $Prefix
}

# ==================================================
# ^^^^^ Exchange and Purview Connection Verification ^^^^^
# ==================================================


# ==================================================
# MARK: Purview Compliance RBAC Collector
# ==================================================

function Get-PermissionAuditComplianceRows
{
    param([object[]]$Groups, [string]$Prefix)
    $Service = 'Microsoft Purview compliance RBAC'
    $TargetsByName = @{}
    foreach ($Group in $Groups)
    {
        $Name = ([string]$Group.displayName).Trim()
        if (-not $Name) { continue }
        if (-not $TargetsByName.ContainsKey($Name)) { $TargetsByName[$Name] = [System.Collections.Generic.List[object]]::new() }
        $TargetsByName[$Name].Add($Group)
    }
    $RoleGroups = @(Invoke-PermissionAuditRead -Service $Service -Operation "Get-${Prefix}RoleGroup -ResultSize Unlimited" -Action {
        & "Get-${Prefix}RoleGroup" -ResultSize Unlimited -ErrorAction Stop
    })
    $RoleGroupNumber = 0
    foreach ($RoleGroup in $RoleGroups)
    {
        $RoleGroupNumber++
        Set-PermissionAuditProgress "Scanning Microsoft Purview admin center: role group $RoleGroupNumber of $($RoleGroups.Count) - $($RoleGroup.Name)"
        $RoleGroupGuid = [guid]::Empty
        $Members = @()
        $MemberError = ''
        try
        {
            if (-not $RoleGroup.Name) { throw 'Purview returned a role group without a name.' }
            if (-not [guid]::TryParse([string]$RoleGroup.Guid, [ref]$RoleGroupGuid) -or $RoleGroupGuid -eq [guid]::Empty)
            {
                throw "Purview role group '$($RoleGroup.Name)' has no valid Guid."
            }
            $Members = @(Invoke-PermissionAuditRead -Service $Service -Operation "Get-${Prefix}RoleGroupMember [$RoleGroupGuid]" -Action {
                & "Get-${Prefix}RoleGroupMember" -Identity $RoleGroupGuid.ToString() -ResultSize Unlimited -ErrorAction Stop
            })
        }
        catch
        {
            $MemberError = $_.Exception.Message
            Write-UiLog "Permission audit [$(Get-PermissionAuditDisplayName -Service $Service)] role group '$($RoleGroup.Name)' not audited: $MemberError"
            New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' `
                -Scope "Role group: $($RoleGroup.Name) [$($RoleGroup.Guid)]" -Details $MemberError
        }
        $Roles = @($RoleGroup.Roles | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        if ($Members.Count -eq 0) { $Members = @($null) }
        $UnresolvedMembers = 0
        foreach ($Member in $Members)
        {
            $Id = [string]$Member.ExternalDirectoryObjectId
            if (-not $Id) { $Id = [string]$Member.ExchangeObjectId }
            $MemberName = ([string]$Member.Name).Trim()
            $Match = $null
            $MatchStatus = if ($MemberError) { 'Member lookup failed' } elseif ($null -eq $Member) { 'No members' } else { 'Not matched' }
            if ($null -ne $Member)
            {
                if ($MemberName -and $TargetsByName.ContainsKey($MemberName))
                {
                    if ($TargetsByName[$MemberName].Count -eq 1)
                    {
                        $Match = $TargetsByName[$MemberName][0]
                        $MatchStatus = 'Member name match'
                    }
                    else { $MatchStatus = 'Ambiguous PIM group name' }
                }
                if (-not $MemberName -or $MatchStatus -eq 'Ambiguous PIM group name') { $UnresolvedMembers++ }
            }
            $Scope = 'Not returned by role-group cmdlet'
            $AdministrativeUnits = @($RoleGroup.AdministrativeUnits | Where-Object { $_ })
            if ($AdministrativeUnits.Count -gt 0) { $Scope = 'Administrative units: ' + ($AdministrativeUnits -join '; ') }
            $Script:PurviewRoleInventory.Add([pscustomobject][ordered]@{
                RoleGroup = [string]$RoleGroup.Name
                MemberName = $MemberName
                Role = $Roles -join '; '
                RoleGroupGuid = [string]$RoleGroup.Guid
                MemberUPN = [string]$Member.WindowsLiveID
                MemberType = [string]$Member.RecipientType
                DirectoryObjectId = $Id
                MatchStatus = $MatchStatus
                PIMGroupName = [string]$Match.displayName
                Details = $MemberError
            })
            if ($null -eq $Match) { continue }
            foreach ($Role in $Roles)
            {
                New-PermissionAuditRow -Group $Match -Service $Service -RoleName $Role -RoleGroup $RoleGroup.Name `
                    -Scope $Scope -State 'Direct role-group membership (name match)' -PrincipalId $Id `
                    -Path "$MemberName -> Purview role group $($RoleGroup.Name)" `
                    -AssignmentId ($RoleGroupGuid.ToString() + ':' + $MemberName + ':' + $Role) `
                    -Details 'Purview returned this name as a direct role-group member. Matched to the PIM group by name, not verified directory identity. Roles are defined on the role group; no nested membership or Entra-role-derived access is inferred.'
            }
        }
        if ($UnresolvedMembers -gt 0)
        {
            New-PermissionAuditRow -Service $Service -RecordType Coverage -Status Partial `
                -Scope "Role group: $($RoleGroup.Name) [$($RoleGroup.Guid)]" `
                -Details "$UnresolvedMembers member(s) lacked a name or matched multiple PIM groups with the same name; review the Purview Roles inventory."
        }
    }
}

# ==================================================
# ^^^^^ Purview Compliance RBAC Collector ^^^^^
# ==================================================


# ==================================================
# MARK: Exchange Online RBAC Collector
# ==================================================

function Get-PermissionAuditExchangeRows
{
    param([hashtable]$Paths, [string]$Prefix)
    $Service = 'Exchange Online RBAC'
    $Assignees = [System.Collections.Generic.List[object]]::new()
    $RoleGroups = @(Invoke-PermissionAuditRead -Service $Service -Operation "Get-${Prefix}RoleGroup -ResultSize Unlimited" -Action {
        & "Get-${Prefix}RoleGroup" -ResultSize Unlimited -ErrorAction Stop
    })
    foreach ($RoleGroup in $RoleGroups)
    {
        if (-not $RoleGroup.Identity -or -not $RoleGroup.Name) { throw 'Exchange returned an incomplete role group.' }
        $Members = @(Invoke-PermissionAuditRead -Service $Service -Operation "Get-${Prefix}RoleGroupMember [$($RoleGroup.Identity)]" -Action {
            & "Get-${Prefix}RoleGroupMember" -Identity $RoleGroup.Identity -ResultSize Unlimited -ErrorAction Stop
        })
        $RoleGroupMatches = [System.Collections.Generic.List[object]]::new()
        foreach ($Member in $Members)
        {
            $Id = [string]$Member.ExternalDirectoryObjectId
            if (-not $Id) { $Id = [string]$Member.ExchangeObjectId }
            if (-not $Id) { throw "Exchange role group '$($RoleGroup.Name)' has a member without a directory ID." }
            if (-not $Paths.ContainsKey($Id)) { continue }
            foreach ($Match in $Paths[$Id])
            {
                if ($Match.Principal.mailEnabled -eq $true -and $Match.Principal.securityEnabled -eq $true)
                {
                    $RoleGroupMatches.Add($Match)
                }
            }
        }
        if ($RoleGroupMatches.Count -gt 0)
        {
            $Assignees.Add([pscustomobject]@{ Identity = $RoleGroup.Identity; Matches = $RoleGroupMatches.ToArray(); RoleGroup = [string]$RoleGroup.Name })
        }
    }
    foreach ($Id in $Paths.Keys)
    {
        $Matches = @($Paths[$Id] | Where-Object { $_.Principal.mailEnabled -eq $true -and $_.Principal.securityEnabled -eq $true })
        if ($Matches.Count -eq 0) { continue }
        $Assignees.Add([pscustomobject]@{ Identity = $Id; Matches = $Matches; RoleGroup = '' })
    }
    $Seen = @{}
    foreach ($Assignee in $Assignees)
    {
        $Assignments = @(Invoke-PermissionAuditRead -Service $Service -Operation "Get-${Prefix}ManagementRoleAssignment -RoleAssignee $($Assignee.Identity)" -Action {
            & "Get-${Prefix}ManagementRoleAssignment" -RoleAssignee $Assignee.Identity -ErrorAction Stop
        })
        foreach ($Assignment in $Assignments)
        {
            if (-not $Assignment.Identity -or -not $Assignment.Role) { throw "Exchange returned an incomplete management role assignment for $($Assignee.Identity)." }
            $Scope = @('RecipientReadScope', 'RecipientWriteScope', 'ConfigReadScope', 'ConfigWriteScope',
                'CustomRecipientWriteScope', 'CustomConfigWriteScope', 'ExclusiveRecipientWriteScope',
                'ExclusiveConfigWriteScope', 'RecipientAdministrativeUnitScope') | ForEach-Object {
                    if ($null -ne $Assignment.$_) { "$_=$($Assignment.$_)" }
                }
            if (@($Scope).Count -eq 0) { throw "Exchange assignment $($Assignment.Identity) has no returned scope." }
            $State = if ($Assignment.Enabled -eq $false) { 'Disabled management role assignment' } else { 'Management role assignment observed' }
            foreach ($Match in $Assignee.Matches)
            {
                $Key = "$($Match.Group.id):$($Assignment.Identity)"
                if ($Seen.ContainsKey($Key)) { continue }
                $Seen[$Key] = $true
                $Path = $Match.Path
                if ($Assignee.RoleGroup) { $Path += " -> Exchange role group $($Assignee.RoleGroup)" }
                New-PermissionAuditRow -Group $Match.Group -Service $Service -RoleName ([string]$Assignment.Role) `
                    -Scope ($Scope -join '; ') -PrincipalId $Match.Principal.id -Path $Path -RoleGroup $Assignee.RoleGroup -AssignmentId ([string]$Assignment.Identity) `
                    -State $State -Details "AssignmentMethod=$($Assignment.AssignmentMethod); DelegationType=$($Assignment.DelegationType). Mailbox permissions and end-user role-assignment policies are not included."
            }
        }
    }
}

# ==================================================
# ^^^^^ Exchange Online RBAC Collector ^^^^^
# ==================================================


# ==================================================
# MARK: Defender and Cloud PC Role Collectors
# ==================================================

function Get-PermissionAuditUnifiedRoleRows
{
    param([object[]]$Groups, [ValidateSet('defender', 'cloudPc')][string]$Provider, [string]$Service)
    $Targets = @{}
    foreach ($Group in $Groups) { $Targets[[string]$Group.id] = $Group }
    $Roles = @{}
    foreach ($Role in @(Get-GraphCollection -Uri "https://graph.microsoft.com/beta/roleManagement/$Provider/roleDefinitions"))
    {
        if (-not $Role.id -or -not $Role.displayName) { throw "$(Get-PermissionAuditDisplayName -Service $Service) returned an invalid role definition." }
        $Roles[[string]$Role.id] = $Role
    }
    foreach ($Assignment in @(Get-GraphCollection -Uri "https://graph.microsoft.com/beta/roleManagement/$Provider/roleAssignments"))
    {
        if (-not $Assignment.id -or -not $Assignment.roleDefinitionId -or @($Assignment.principalIds).Count -eq 0)
        {
            throw "$(Get-PermissionAuditDisplayName -Service $Service) returned an incomplete unified role assignment."
        }
        foreach ($Id in $Assignment.principalIds)
        {
            if (-not $Targets.ContainsKey([string]$Id)) { continue }
            $Role = $Roles[[string]$Assignment.roleDefinitionId]
            $Scopes = @($Assignment.directoryScopeIds) + @($Assignment.appScopeIds) | Where-Object { $_ }
            if (-not $Role -or @($Scopes).Count -eq 0) { throw "Cannot resolve role or scopes for $(Get-PermissionAuditDisplayName -Service $Service) assignment $($Assignment.id)." }
            $Details = if ($Provider -eq 'defender') {
                "Unified RBAC assignment: $($Assignment.displayName). Activation of unified RBAC for each workload and legacy workload-specific permissions are not evaluated."
            } else {
                "Cloud PC RBAC assignment: $($Assignment.displayName). Intune roles, Entra-derived permissions, provisioning assignments and nested-group entitlements are not inferred."
            }
            New-PermissionAuditRow -Group $Targets[[string]$Id] -Service $Service -RoleName $Role.displayName `
                -Scope ($Scopes -join '; ') -PrincipalId $Id -Path $Id -AssignmentId $Assignment.id -RoleDefinitionId $Role.id `
                -Details $Details
        }
    }
}


function Get-PermissionAuditDefenderRows
{
    param([object[]]$Groups)
    Get-PermissionAuditUnifiedRoleRows -Groups $Groups -Provider defender -Service 'Microsoft Defender RBAC'
}


function Get-PermissionAuditCloudPcRows
{
    param([object[]]$Groups)
    Get-PermissionAuditUnifiedRoleRows -Groups $Groups -Provider cloudPc -Service 'Windows 365 / Cloud PC RBAC'
}

# ==================================================
# ^^^^^ Defender and Cloud PC Role Collectors ^^^^^
# ==================================================


# ==================================================
# MARK: Intune Object Resolution and RBAC Collector
# ==================================================

function Resolve-PermissionAuditIntuneObject
{
    param([string]$ObjectId, [hashtable]$Cache)
    if ([string]::IsNullOrWhiteSpace($ObjectId)) { return $null }
    if (-not $Cache.ContainsKey($ObjectId))
    {
        try
        {
            $Object = Invoke-PimGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/directoryObjects/$([uri]::EscapeDataString($ObjectId))"
            $Cache[$ObjectId] = [pscustomobject]@{ Object = $Object; Error = '' }
        }
        catch { $Cache[$ObjectId] = [pscustomobject]@{ Object = $null; Error = $_.Exception.Message } }
    }
    $Cache[$ObjectId]
}


function Get-PermissionAuditIntuneRows
{
    param([object[]]$Groups)
    $Service = 'Microsoft Intune RBAC'
    $TargetsById = @{}
    $TargetsByName = @{}
    foreach ($Group in $Groups)
    {
        $TargetsById[[string]$Group.id] = $Group
        $Name = ([string]$Group.displayName).Trim()
        if (-not $Name) { continue }
        if (-not $TargetsByName.ContainsKey($Name)) { $TargetsByName[$Name] = [System.Collections.Generic.List[object]]::new() }
        $TargetsByName[$Name].Add($Group)
    }
    $ObjectCache = @{}

    $ScopeTagLookup = @{}
    try
    {
        foreach ($ScopeTag in @(Get-GraphCollection -Uri 'https://graph.microsoft.com/beta/deviceManagement/roleScopeTags'))
        {
            $ScopeTagLookup[[string]$ScopeTag.id] = [string]$ScopeTag.displayName
        }
    }
    catch
    {
        Write-UiLog "Permission audit [$(Get-PermissionAuditDisplayName -Service $Service)] scope tags not resolved: $($_.Exception.Message)"
        New-PermissionAuditRow -Service $Service -RecordType Coverage -Status Partial -Scope 'Scope tags' `
            -Details "Scope tag names could not be read; IDs are shown instead. $($_.Exception.Message)"
    }

    $RoleDefinitions = @(Get-GraphCollection -Uri 'https://graph.microsoft.com/v1.0/deviceManagement/roleDefinitions')
    $RoleNumber = 0
    foreach ($Role in $RoleDefinitions)
    {
        $RoleNumber++
        $RoleId = [string]$Role.id
        $RoleName = [string]$Role.displayName
        Set-PermissionAuditProgress "Scanning Microsoft Intune admin center: role $RoleNumber of $($RoleDefinitions.Count) - $RoleName"
        $RoleType = if ($Role.isBuiltIn) { 'Built-in' } else { 'Custom' }
        try
        {
            $Assignments = @(Get-GraphCollection -Uri "https://graph.microsoft.com/beta/deviceManagement/roleDefinitions/$([uri]::EscapeDataString($RoleId))/roleAssignments")
        }
        catch
        {
            Write-UiLog "Permission audit [$(Get-PermissionAuditDisplayName -Service $Service)] role '$RoleName' not audited: $($_.Exception.Message)"
            New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' `
                -Scope "Role: $RoleName [$RoleId]" -Details $_.Exception.Message
            continue
        }
        foreach ($ListedAssignment in $Assignments)
        {
            # The per-role list returns empty members/scopeMembers; the single-assignment GET returns them.
            $Assignment = $ListedAssignment
            try
            {
                $Assignment = Invoke-PimGraphRequest -Method GET -Uri "https://graph.microsoft.com/beta/deviceManagement/roleAssignments/$([uri]::EscapeDataString([string]$ListedAssignment.id))"
            }
            catch
            {
                Write-UiLog "Permission audit [$(Get-PermissionAuditDisplayName -Service $Service)] assignment '$($ListedAssignment.displayName)' details not read: $($_.Exception.Message)"
                New-PermissionAuditRow -Service $Service -RecordType Coverage -Status Partial `
                    -Scope "Role: $RoleName; assignment: $($ListedAssignment.displayName) [$($ListedAssignment.id)]" -Details $_.Exception.Message
            }
            $ScopeGroupNames = @(foreach ($ScopeId in @($Assignment.resourceScopes | Where-Object { $_ }))
            {
                $Resolved = Resolve-PermissionAuditIntuneObject -ObjectId ([string]$ScopeId) -Cache $ObjectCache
                if ($Resolved.Object.displayName) { [string]$Resolved.Object.displayName } else { [string]$ScopeId }
            }) | Sort-Object -Unique
            $ScopeTagNames = @(foreach ($TagId in @($Assignment.roleScopeTagIds | Where-Object { $_ }))
            {
                if ($ScopeTagLookup.ContainsKey([string]$TagId)) { $ScopeTagLookup[[string]$TagId] } else { [string]$TagId }
            }) | Sort-Object -Unique
            $ScopeText = switch ([string]$Assignment.scopeType)
            {
                'allDevices' { 'All devices' }
                'allLicensedUsers' { 'All licensed users' }
                'allDevicesAndLicensedUsers' { 'All devices and licensed users' }
                default { if ($ScopeGroupNames.Count) { 'Scope groups: ' + ($ScopeGroupNames -join '; ') } else { 'Scope groups not returned; verify in Intune' } }
            }
            if ($ScopeTagNames.Count) { $ScopeText += " | Scope tags: $($ScopeTagNames -join '; ')" }

            $MemberIds = @(@($Assignment.scopeMembers) + @($Assignment.members) | Where-Object { $_ } | ForEach-Object { [string]$_ } | Sort-Object -Unique)
            if ($MemberIds.Count -eq 0) { $MemberIds = @('') }
            foreach ($MemberId in $MemberIds)
            {
                $Member = $null
                $LookupError = ''
                if ($MemberId)
                {
                    $Resolved = Resolve-PermissionAuditIntuneObject -ObjectId $MemberId -Cache $ObjectCache
                    $Member = $Resolved.Object
                    $LookupError = $Resolved.Error
                }
                $MemberName = if ($Member.displayName) { ([string]$Member.displayName).Trim() } else { $MemberId }
                $MemberType = if (-not $MemberId) { 'Not returned' }
                    elseif ($LookupError) { 'Lookup failed' }
                    else
                    {
                        switch -Wildcard ([string]$Member.'@odata.type')
                        {
                            '*group' { 'Group' }
                            '*user' { 'User' }
                            '*servicePrincipal' { 'ServicePrincipal' }
                            default { 'Unknown' }
                        }
                    }

                $Match = $null
                $MatchStatus = if (-not $MemberId) { 'No members' } elseif ($LookupError) { 'Member lookup failed' } else { 'Not matched' }
                if ($MemberId -and $TargetsById.ContainsKey($MemberId))
                {
                    $Match = $TargetsById[$MemberId]
                    $MatchStatus = 'Group ID match'
                }
                elseif ($MemberName -and $TargetsByName.ContainsKey($MemberName))
                {
                    if ($TargetsByName[$MemberName].Count -eq 1)
                    {
                        $Match = $TargetsByName[$MemberName][0]
                        $MatchStatus = 'Group name match'
                    }
                    else { $MatchStatus = 'Ambiguous PIM group name' }
                }

                $Script:IntuneRoleInventory.Add([pscustomobject][ordered]@{
                    RoleName = $RoleName
                    AssignmentName = [string]$Assignment.displayName
                    MemberType = $MemberType
                    MemberName = $MemberName
                    MemberUPN = [string]$Member.userPrincipalName
                    MemberId = $MemberId
                    MatchStatus = $MatchStatus
                    PIMGroupName = [string]$Match.displayName
                    ScopeType = [string]$Assignment.scopeType
                    ScopeGroups = $ScopeGroupNames -join '; '
                    ScopeTags = $ScopeTagNames -join '; '
                    RoleType = $RoleType
                    AssignmentId = [string]$Assignment.id
                    Details = $LookupError
                })
                if ($null -eq $Match) { continue }
                New-PermissionAuditRow -Group $Match -Service $Service -RoleName $RoleName `
                    -Scope $ScopeText -PrincipalId $MemberId -Path "$MemberName -> Intune assignment $($Assignment.displayName)" `
                    -AssignmentId ([string]$Assignment.id) -RoleDefinitionId $RoleId `
                    -State "Intune role member-group assignment ($($MatchStatus.ToLower()))" `
                    -Details "Assignment=$($Assignment.displayName); RoleType=$RoleType. Member groups grant the role; scope groups/tags limit which objects it applies to. Nested membership and Entra-role implications are not evaluated."
            }
        }
    }
}
# ==================================================
# ^^^^^ Intune Object Resolution and RBAC Collector ^^^^^
# ==================================================


# ==================================================
# MARK: Fabric and Power BI Workspace Collector
# ==================================================

function Get-PermissionAuditFabricRows
{
    param([object[]]$Groups, $Context)
    $Service = 'Fabric / Power BI workspace roles'
    foreach ($ModuleName in @('MicrosoftPowerBIMgmt.Profile', 'MicrosoftPowerBIMgmt.Workspaces'))
    {
        if (-not (Get-Module -ListAvailable -Name $ModuleName)) { throw "$ModuleName is required for the Fabric workspace audit." }
        Import-Module $ModuleName -ErrorAction Stop
    }
    $Connection = Connect-PowerBIServiceAccount -Environment Public -ErrorAction Stop
    if ([string]$Connection.TenantId -ne [string]$Context.TenantId) { throw 'Power BI signed in to a different or unverifiable tenant. Sign in to the Graph tenant and restart this audit.' }
    Add-PermissionAuditConnection -Service $Service -Account $Connection.UserName -TenantId $Connection.TenantId `
        -Environment Public -Endpoint 'https://api.powerbi.com' -Verification 'Power BI connection tenant ID matched to Graph'
    $Targets = @{}
    foreach ($Group in $Groups) { $Targets[[string]$Group.id] = $Group }
    $Workspaces = @(Invoke-PermissionAuditRead -Service $Service -Operation 'Get-PowerBIWorkspace -Scope Organization -All' -Action {
        Get-PowerBIWorkspace -Scope Organization -All -ErrorAction Stop
    })
    foreach ($Workspace in $Workspaces)
    {
        try
        {
            if (-not $Workspace.Id -or -not $Workspace.Name) { throw 'Fabric returned an incomplete workspace.' }
            $WorkspaceRows = [System.Collections.Generic.List[object]]::new()
            $Response = Invoke-PermissionAuditRead -Service $Service -Operation "GET admin/groups/$($Workspace.Id)/users" -Action {
                Invoke-PowerBIRestMethod -Url "admin/groups/$($Workspace.Id)/users" -Method Get -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
            }
            if ($null -eq $Response.value) { throw "Fabric returned an invalid workspace-user collection for $($Workspace.Id)." }
            foreach ($Principal in $Response.value)
            {
                if ($Principal.principalType -ne 'Group') { continue }
                $Id = [string]$Principal.graphId
                if (-not $Id) { $Id = [string]$Principal.identifier }
                $ParsedId = [guid]::Empty
                if (-not [guid]::TryParse($Id, [ref]$ParsedId)) { throw "Workspace $($Workspace.Id) has a group without a valid directory ID." }
                if (-not $Targets.ContainsKey($Id)) { continue }
                if ($Principal.groupUserAccessRight -notin @('Admin', 'Member', 'Contributor', 'Viewer', 'None'))
                {
                    throw "Unknown Fabric workspace access right '$($Principal.groupUserAccessRight)'."
                }
                $WorkspaceRows.Add((New-PermissionAuditRow -Group $Targets[$Id] -Service $Service -RoleName $Principal.groupUserAccessRight `
                    -RoleGroup $Workspace.Name -Scope "/workspaces/$($Workspace.Id)" -PrincipalId $Id -Path $Id `
                    -AssignmentId "$($Workspace.Id):$Id" -State 'Workspace group role observed' `
                    -Details 'Workspace roles only. Item permissions, app audiences, semantic-model/RLS roles, capacity administration and nested-group effective access are not included.'))
            }
            $WorkspaceRows.ToArray()
            New-PermissionAuditRow -Service $Service -RecordType Coverage -Status Collected -Scope "/workspaces/$($Workspace.Id)" -Details 'Workspace-user admin API completed.'
        }
        catch
        {
            New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' -Scope "/workspaces/$($Workspace.Id)" -Details $_.Exception.Message
        }
    }
}

# ==================================================
# ^^^^^ Fabric and Power BI Workspace Collector ^^^^^
# ==================================================


# ==================================================
# MARK: Service Endpoint Validation and Web Paging
# ==================================================

function Get-PermissionAuditEndpoints
{
    param([string]$Text, [ValidateSet('AzureDevOps', 'Purview')][string]$Kind)
    if ([string]::IsNullOrWhiteSpace($Text)) { throw "Enter $Kind endpoints before auditing this service." }
    $Seen = @{}
    foreach ($Value in @($Text -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ }))
    {
        $Uri = $null
        if (-not [uri]::TryCreate($Value, [System.UriKind]::Absolute, [ref]$Uri) -or $Uri.Scheme -ne 'https' -or
            $Uri.Port -ne 443 -or $Uri.UserInfo -or $Uri.Query -or $Uri.Fragment) { throw "Invalid $Kind endpoint. Use HTTPS without credentials, query parameters, fragments or a nonstandard port." }
        if ($Kind -eq 'AzureDevOps')
        {
            if ($Uri.Host -ne 'dev.azure.com' -or $Uri.AbsolutePath -notmatch '^/([A-Za-z0-9][A-Za-z0-9-]*)/?$')
            {
                throw 'Azure DevOps endpoints must be https://dev.azure.com/organization; separate multiple URLs with semicolons.'
            }
        }
        elseif (($Uri.Host -notmatch '^[a-z0-9-]+\.purview\.azure\.com$' -and $Uri.Host -ne 'api.purview-service.microsoft.com') -or $Uri.AbsolutePath -ne '/')
        {
            throw 'Purview endpoints must be https://account.purview.azure.com or https://api.purview-service.microsoft.com, without extra paths.'
        }
        $Endpoint = $Uri.AbsoluteUri.TrimEnd('/')
        if (-not $Seen.ContainsKey($Endpoint)) { $Seen[$Endpoint] = $true; $Endpoint }
    }
    if ($Seen.Count -eq 0) { throw "No valid $Kind endpoints were supplied." }
}


function Get-PermissionAuditWebCollection
{
    param([string]$Uri, [string]$Service, $Profile, [string]$Audience,
        [ValidateSet('value', 'values')][string]$CollectionProperty = 'value')
    $BaseUri = [uri]$Uri
    $AllowedPath = if ($BaseUri.Host -in @('dev.azure.com', 'vssps.dev.azure.com')) {
        '/' + $BaseUri.AbsolutePath.Split('/')[1] + '/'
    } else { '/' }
    if ($BaseUri.Host -notin @('dev.azure.com', 'vssps.dev.azure.com', 'api.purview-service.microsoft.com') -and
        $BaseUri.Host -notmatch '^[a-z0-9-]+\.purview\.azure\.com$') { throw 'Unsupported audit HTTP host.' }
    $Seen = @{}
    while ($Uri)
    {
        $Current = [uri]$Uri
        if ($Current.Scheme -ne 'https' -or $Current.Host -ne $BaseUri.Host -or $Current.Port -ne 443 -or
            $Current.UserInfo -or -not $Current.AbsolutePath.StartsWith($AllowedPath, [System.StringComparison]::OrdinalIgnoreCase) -or
            $Seen.ContainsKey($Uri)) { throw "Invalid or repeated $(Get-PermissionAuditDisplayName -Service $Service) pagination URL." }
        $Seen[$Uri] = $true
        $Response = Invoke-PermissionAuditRead -Service $Service -Operation $Uri -Action {
            $Token = Get-AzAccessToken -ResourceUrl $Audience -TenantId $Profile.Tenant.Id -DefaultProfile $Profile -ErrorAction Stop
            $TokenText = if ($Token.Token -is [System.Security.SecureString]) { [System.Net.NetworkCredential]::new('', $Token.Token).Password } else { [string]$Token.Token }
            try
            {
                if (-not $TokenText) { throw "$(Get-PermissionAuditDisplayName -Service $Service) authentication returned no access token." }
                $WebResponse = Invoke-WebRequest -UseBasicParsing -Method Get -Uri $Uri -MaximumRedirection 0 `
                    -Headers @{ Authorization = "Bearer $TokenText" } -ErrorAction Stop
                [pscustomobject]@{ Body = $WebResponse.Content | ConvertFrom-Json -ErrorAction Stop; Headers = $WebResponse.Headers }
            }
            finally { $TokenText = $null; $Token = $null }
        }
        $Property = $Response.Body.PSObject.Properties[$CollectionProperty]
        if ($null -eq $Property -or $null -eq $Property.Value) { throw "$(Get-PermissionAuditDisplayName -Service $Service) returned an invalid $CollectionProperty collection." }
        foreach ($Item in $Property.Value) { $Item }
        $NextLink = [string]$Response.Body.nextLink
        $Continuation = [string]$Response.Headers['X-MS-ContinuationToken']
        if ($NextLink -and $Continuation) { throw "$(Get-PermissionAuditDisplayName -Service $Service) returned ambiguous pagination instructions." }
        if ($Continuation)
        {
            $Separator = if ($BaseUri.Query) { '&' } else { '?' }
            $Uri = $BaseUri.AbsoluteUri + $Separator + 'continuationToken=' + [uri]::EscapeDataString($Continuation)
        }
        elseif ($NextLink)
        {
            $Uri = [uri]::new($BaseUri, $NextLink).AbsoluteUri
        }
        else { $Uri = $null }
    }
}

# ==================================================
# ^^^^^ Service Endpoint Validation and Web Paging ^^^^^
# ==================================================


# ==================================================
# MARK: Azure DevOps Permissions Collector
# ==================================================

function Get-PermissionAuditDevOpsRows
{
    param([object[]]$Groups, $Profile, [string]$Endpoints)
    $Service = 'Azure DevOps permissions'
    $Targets = @{}
    foreach ($Group in $Groups) { $Targets[[string]$Group.id] = $Group }
    foreach ($Endpoint in @(Get-PermissionAuditEndpoints -Text $Endpoints -Kind AzureDevOps))
    {
        try
        {
            $Organization = ([uri]$Endpoint).AbsolutePath.Trim('/')
            $GraphRoot = "https://vssps.dev.azure.com/$Organization"
            $Audience = '499b84ac-1321-427f-aa17-267ca6975798'
            $Arguments = @{ Service = $Service; Profile = $Profile; Audience = $Audience }
            $ServiceGroups = @(Get-PermissionAuditWebCollection @Arguments -Uri "$GraphRoot/_apis/graph/groups?api-version=7.1-preview.1")
            $Parents = @{}
            $Assignees = @{}
            foreach ($ServiceGroup in $ServiceGroups)
            {
                if (-not $ServiceGroup.descriptor -or -not $ServiceGroup.origin -or ($ServiceGroup.origin -eq 'aad' -and -not $ServiceGroup.originId))
                {
                    throw 'Azure DevOps returned an incomplete Graph group.'
                }
                $Id = [string]$ServiceGroup.originId
                if ($ServiceGroup.origin -ne 'aad' -or -not $Targets.ContainsKey($Id)) { continue }
                $Queue = [System.Collections.Generic.Queue[object]]::new()
                $Queue.Enqueue([pscustomobject]@{ Descriptor = [string]$ServiceGroup.descriptor; Path = "$Id -> $($ServiceGroup.descriptor)" })
                $Visited = @{}
                while ($Queue.Count)
                {
                    $Current = $Queue.Dequeue()
                    $Descriptor = [string]$Current.Descriptor
                    if (-not $Descriptor) { throw 'Azure DevOps returned an empty group descriptor.' }
                    if ($Visited.ContainsKey($Descriptor)) { continue }
                    $Visited[$Descriptor] = $true
                    $Encoded = [uri]::EscapeDataString($Descriptor)
                    $Identity = @(Get-PermissionAuditWebCollection @Arguments -Uri "$GraphRoot/_apis/identities?subjectDescriptors=$Encoded&queryMembership=None&api-version=7.1")
                    if ($Identity.Count -ne 1 -or -not $Identity[0].descriptor) { throw "Cannot resolve the legacy security descriptor for $Descriptor." }
                    $LegacyDescriptor = [string]$Identity[0].descriptor
                    if (-not $Assignees.ContainsKey($LegacyDescriptor)) { $Assignees[$LegacyDescriptor] = [System.Collections.Generic.List[object]]::new() }
                    $Assignees[$LegacyDescriptor].Add([pscustomobject]@{ Group = $Targets[$Id]; Path = $Current.Path })
                    if (-not $Parents.ContainsKey($Descriptor))
                    {
                        $Parents[$Descriptor] = @(Get-PermissionAuditWebCollection @Arguments -Uri "$GraphRoot/_apis/graph/memberships/${Encoded}?direction=up&depth=1&api-version=7.1-preview.1")
                    }
                    foreach ($Membership in $Parents[$Descriptor])
                    {
                        if (-not $Membership.containerDescriptor -or $Membership.memberDescriptor -ne $Descriptor) { throw "Incomplete DevOps membership for $Descriptor." }
                        $Queue.Enqueue([pscustomobject]@{ Descriptor = [string]$Membership.containerDescriptor; Path = "$($Current.Path) -> $($Membership.containerDescriptor)" })
                    }
                }
            }
            Add-PermissionAuditConnection -Service $Service -TenantId $Profile.Tenant.Id -Account $Profile.Account.Id `
                -Endpoint $Endpoint -Verification 'Token targeted to Graph tenant; organization endpoint explicitly supplied'
            $Namespaces = @(Get-PermissionAuditWebCollection @Arguments -Uri "$Endpoint/_apis/securitynamespaces?api-version=7.1")
            foreach ($Namespace in $Namespaces)
            {
                try
                {
                    if (-not $Namespace.namespaceId -or -not $Namespace.name -or $null -eq $Namespace.actions) { throw 'Invalid Azure DevOps security namespace.' }
                    $NamespaceRows = [System.Collections.Generic.List[object]]::new()
                    foreach ($Descriptor in $Assignees.Keys)
                    {
                        $Filter = [uri]::EscapeDataString($Descriptor)
                        $Acls = @(Get-PermissionAuditWebCollection @Arguments -Uri "$Endpoint/_apis/accesscontrollists/$($Namespace.namespaceId)?descriptors=$Filter&includeExtendedInfo=true&api-version=7.1")
                        foreach ($Acl in $Acls)
                        {
                            if ($null -eq $Acl.token -or $null -eq $Acl.acesDictionary) { throw 'Incomplete Azure DevOps ACL.' }
                            foreach ($Property in $Acl.acesDictionary.PSObject.Properties)
                            {
                                $Ace = $Property.Value
                                if ([string]$Ace.descriptor -ne $Descriptor) { continue }
                                if ($null -eq $Ace.allow -or $null -eq $Ace.deny) { throw 'Azure DevOps ACE has no allow/deny masks.' }
                                $Allow = [long]$Ace.allow
                                $Deny = [long]$Ace.deny
                                $Remaining = $Allow -bor $Deny
                                foreach ($Action in $Namespace.actions)
                                {
                                    $Bit = [long]$Action.bit
                                    if ($Bit -le 0 -or -not $Action.name) { throw 'Azure DevOps action has no valid bit/name.' }
                                    if (($Remaining -band $Bit) -eq 0) { continue }
                                    $State = if (($Allow -band $Bit) -ne 0 -and ($Deny -band $Bit) -ne 0) { 'Allow and deny recorded' }
                                        elseif (($Deny -band $Bit) -ne 0) { 'Deny recorded' } else { 'Allow recorded' }
                                    foreach ($Match in $Assignees[[string]$Ace.descriptor])
                                    {
                                        $NamespaceRows.Add((New-PermissionAuditRow -Group $Match.Group -Service $Service `
                                            -RoleName $Action.name -RoleGroup $Namespace.name -Scope "$Endpoint; token=$($Acl.token)" `
                                            -PrincipalId $Ace.descriptor -Path $Match.Path -State $State -RoleDefinitionId $Namespace.namespaceId `
                                            -AssignmentId "$($Namespace.namespaceId):$($Acl.token):$($Ace.descriptor):$Bit" `
                                            -Conditions "Allow=$Allow; Deny=$Deny; InheritPermissions=$($Acl.inheritPermissions)" `
                                            -Details "ExtendedInfo=$($Ace.extendedInfo | ConvertTo-Json -Depth 5 -Compress). Raw ACL permission bits, not a computed user effective-access decision; access levels and licensing are separate."))
                                    }
                                    $Remaining = $Remaining -band (-bnot $Bit)
                                }
                                if ($Remaining -ne 0) { throw "Azure DevOps returned permission bits not described by namespace $($Namespace.name)." }
                            }
                        }
                    }
                    $NamespaceRows.ToArray()
                    $CoverageDetail = if ($Assignees.Count) { 'Visible ACLs queried for matching Entra groups and their Azure DevOps parent groups.' }
                        else { 'Group inventory completed without matching Entra groups; no ACL principal queries were made.' }
                    New-PermissionAuditRow -Service $Service -RecordType Coverage -Status Collected -Scope "$Endpoint; namespace=$($Namespace.name)" -Details $CoverageDetail
                }
                catch
                {
                    New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' -Scope "$Endpoint; namespace=$($Namespace.name)" -Details $_.Exception.Message
                }
            }
        }
        catch
        {
            New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' -Scope $Endpoint -Details $_.Exception.Message
        }
    }
}

# ==================================================
# ^^^^^ Azure DevOps Permissions Collector ^^^^^
# ==================================================


# ==================================================
# MARK: Purview Data Map and Catalog Collector
# ==================================================

function Get-PermissionAuditPurviewDataMapRows
{
    param([object[]]$Groups, $Profile, [string]$Endpoints)
    $Service = 'Purview Data Map / catalog roles'
    $Targets = @{}
    foreach ($Group in $Groups) { $Targets[[string]$Group.id] = $Group }
    foreach ($Endpoint in @(Get-PermissionAuditEndpoints -Text $Endpoints -Kind Purview))
    {
        try
        {
            $Arguments = @{ Service = $Service; Profile = $Profile; Audience = 'https://purview.azure.net'; CollectionProperty = 'values' }
            if (([uri]$Endpoint).Host -eq 'api.purview-service.microsoft.com')
            {
                $RolesUri = "$Endpoint/policystore/metadataroles?api-version=2021-07-01"
                $PoliciesUri = "$Endpoint/policystore/metadataPolicies?api-version=2021-07-01"
            }
            else
            {
                $RolesUri = "$Endpoint/policyStore/metadataRoles?api-version=2021-07-01-preview"
                $PoliciesUri = "$Endpoint/policyStore/metadataPolicies?api-version=2021-07-01-preview"
            }
            $Roles = @{}
            foreach ($Role in @(Get-PermissionAuditWebCollection @Arguments -Uri $RolesUri))
            {
                $Name = if ($Role.properties.friendlyName) { [string]$Role.properties.friendlyName } else { [string]$Role.name }
                if (-not $Role.id -or -not $Name) { throw 'Purview returned an incomplete metadata role.' }
                $Roles[[string]$Role.id] = $Name
            }
            $EndpointRows = [System.Collections.Generic.List[object]]::new()
            foreach ($Policy in @(Get-PermissionAuditWebCollection @Arguments -Uri $PoliciesUri))
            {
                $Collection = [string]$Policy.properties.collection.referenceName
                if (-not $Policy.id -or -not $Collection -or $null -eq $Policy.properties.attributeRules) { throw 'Purview returned an incomplete collection metadata policy.' }
                foreach ($Rule in $Policy.properties.attributeRules)
                {
                    foreach ($Clause in $Rule.dnfCondition)
                    {
                        $Principals = @($Clause | Where-Object { $_.attributeName -in @('principal.microsoft.id', 'principal.microsoft.groups') -and $null -ne $_.attributeValueIncludedIn })
                        if ($Principals.Count -eq 0) { continue }
                        $Ids = @($Principals | ForEach-Object { $_.attributeValueIncludedIn } | Sort-Object -Unique)
                        $MatchingIds = @($Ids | Where-Object { $Targets.ContainsKey([string]$_) })
                        if ($MatchingIds.Count -eq 0) { continue }
                        if ($Principals.Count -ne 1) { throw "Purview policy $($Policy.id) has multiple principal conditions; their intersection is not evaluated." }
                        $RoleConditions = @($Clause | Where-Object { $_.attributeName -eq 'derived.purview.role' -and $_.attributeValueIncludes })
                        if ($RoleConditions.Count -ne 1 -or -not $Roles.ContainsKey([string]$RoleConditions[0].attributeValueIncludes))
                        {
                            throw "Cannot resolve a metadata role for matching group(s) in Purview policy $($Policy.id)."
                        }
                        $RoleId = [string]$RoleConditions[0].attributeValueIncludes
                        foreach ($Id in $MatchingIds)
                        {
                            $EndpointRows.Add((New-PermissionAuditRow -Group $Targets[[string]$Id] -Service $Service -RoleName $Roles[$RoleId] `
                                -Scope "$Endpoint/collections/$Collection" -PrincipalId $Id -Path $Id -RoleDefinitionId $RoleId `
                                -AssignmentId "$($Policy.id):$($Rule.id):$Id" -State 'Collection role binding (policy observed)' `
                                -Conditions ($Clause | ConvertTo-Json -Depth 8 -Compress) `
                                -Details "Policy=$($Policy.id); ParentCollection=$($Policy.properties.parentCollectionName). Direct positive role bindings only; policy decision rules, inherited references and nested groups are not evaluated. Unified Catalog domain/product permissions are not included."))
                        }
                    }
                }
            }
            $EndpointRows.ToArray()
            Add-PermissionAuditConnection -Service $Service -TenantId $Profile.Tenant.Id -Account $Profile.Account.Id `
                -Endpoint $Endpoint -Verification 'Token targeted to Graph tenant; governance endpoint explicitly supplied'
            New-PermissionAuditRow -Service $Service -RecordType Coverage -Status Partial -Scope $Endpoint -Details 'Collection metadata roles/policies collected. Inheritance, decision evaluation and Unified Catalog domain/product ACLs remain outside this collector.'
        }
        catch
        {
            New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' -Scope $Endpoint -Details $_.Exception.Message
        }
    }
}

# ==================================================
# ^^^^^ Purview Data Map and Catalog Collector ^^^^^
# ==================================================


# ==================================================
# MARK: SharePoint Site Permissions Collector
# ==================================================

function Get-PermissionAuditSharePointRows
{
    param([hashtable]$Paths, [string]$AdminUrl)
    $Service = 'SharePoint site permissions'
    $RootSite = Invoke-PimGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/sites/root?$select=webUrl'
    $AdminUri = $null
    if (-not $RootSite.webUrl -or -not [uri]::TryCreate($AdminUrl, [System.UriKind]::Absolute, [ref]$AdminUri))
    {
        throw 'Enter the SharePoint admin URL for the connected tenant. Graph Sites.Read.All is required to verify it.'
    }
    $RootUri = [uri]$RootSite.webUrl
    $ExpectedHost = $RootUri.Host -replace '\.sharepoint\.com$', '-admin.sharepoint.com'
    if ($AdminUri.Scheme -ne 'https' -or $AdminUri.Host -ne $ExpectedHost -or $AdminUri.Port -ne 443 -or
        $AdminUri.UserInfo -or $AdminUri.Query -or $AdminUri.Fragment -or $AdminUri.AbsolutePath -ne '/')
    {
        throw "SharePoint admin URL must be https://$ExpectedHost for the Graph tenant. Multi-geo endpoints require a separate audit."
    }
    if (-not (Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell)) { throw 'Microsoft.Online.SharePoint.PowerShell is required for the site-group audit.' }
    Import-Module Microsoft.Online.SharePoint.PowerShell -ErrorAction Stop
    Connect-SPOService -Url $AdminUri.AbsoluteUri -ErrorAction Stop
    Add-PermissionAuditConnection -Service $Service -Endpoint $AdminUri.AbsoluteUri -Verification "Endpoint matched to Graph root site $($RootSite.webUrl)"
    $Sites = @(Invoke-PermissionAuditRead -Service $Service -Operation 'Get-SPOSite -Limit All' -Action { Get-SPOSite -Limit All -ErrorAction Stop })
    foreach ($Site in $Sites)
    {
        try
        {
            $SiteRows = [System.Collections.Generic.List[object]]::new()
            $SiteGroups = @(Invoke-PermissionAuditRead -Service $Service -Operation "Get-SPOSiteGroup [$($Site.Url)]" -Action {
                Get-SPOSiteGroup -Site $Site.Url -Limit ([int]::MaxValue) -ErrorAction Stop
            })
            foreach ($SiteGroup in $SiteGroups)
            {
                $Members = @(Invoke-PermissionAuditRead -Service $Service -Operation "Get-SPOUser [$($Site.Url)] group [$($SiteGroup.Title)]" -Action {
                    Get-SPOUser -Site $Site.Url -Group $SiteGroup.Title -Limit All -ErrorAction Stop
                })
                foreach ($Member in $Members)
                {
                    # Only the tenant security-group claim is expanded, never a display-name match.
                    if ([string]$Member.LoginName -notmatch '^c:0t\.c\|tenant\|([0-9a-fA-F-]{36})$') { continue }
                    $Id = $Matches[1]
                    if (-not $Paths.ContainsKey($Id)) { continue }
                    if (@($SiteGroup.Roles).Count -eq 0) { throw "SharePoint group '$($SiteGroup.Title)' returned no permission levels." }
                    foreach ($Match in $Paths[$Id])
                    {
                        foreach ($Role in $SiteGroup.Roles)
                        {
                            $SiteRows.Add((New-PermissionAuditRow -Group $Match.Group -Service $Service -RoleName ([string]$Role) `
                                -RoleGroup $SiteGroup.Title -Scope $Site.Url -PrincipalId $Id `
                                -Path "$($Match.Path) -> SharePoint group $($SiteGroup.Title)" `
                                -AssignmentId "$($Site.Url):$($SiteGroup.Id):${Id}:$Role" `
                                -Details 'Site-group permission levels only. Direct web grants, subsites, lists/items, sharing links, Microsoft 365 group claims, and site administrators are not included.'))
                        }
                    }
                }
            }
            $SiteRows.ToArray()
            New-PermissionAuditRow -Service $Service -RecordType Coverage -Status Partial -Scope $Site.Url -Details 'Site groups collected; other SharePoint permission mechanisms are outside this collector.'
        }
        catch
        {
            New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' -Scope $Site.Url -Details $_.Exception.Message
        }
    }
}

# ==================================================
# ^^^^^ SharePoint Site Permissions Collector ^^^^^
# ==================================================


# ==================================================
# MARK: Teams Backing-Group Collector
# ==================================================

function Get-PermissionAuditTeamsRows
{
    param([object[]]$Groups)
    foreach ($Group in $Groups)
    {
        if ($Group.resourceProvisioningOptions -notcontains 'Team') { continue }
        New-PermissionAuditRow -Group $Group -Service 'Teams permissions' -RoleName 'PIM-managed team membership/ownership container' `
            -Scope "/teams/$($Group.id)" -PrincipalId $Group.id -Path $Group.id -State 'Container relationship (not an RBAC grant)' `
            -Details 'This PIM-managed Microsoft 365 group backs a team. Access is granted to active individual members/owners, not to nested groups. Private/shared channel membership and per-user permissions are not evaluated.'
    }
}

# ==================================================
# ^^^^^ Teams Backing-Group Collector ^^^^^
# ==================================================


# ==================================================
# MARK: Power Platform Permissions Collector
# ==================================================

function Get-PermissionAuditPowerPlatformRows
{
    param([object[]]$Groups, $Profile)
    $Service = 'Power Platform permissions'
    $Targets = @{}
    foreach ($Group in $Groups) { $Targets[[string]$Group.id] = $Group }
    $Roles = @{}
    foreach ($Role in @(Get-PermissionAuditHttpCollection -Uri 'https://api.powerplatform.com/authorization/roleDefinitions?api-version=2024-10-01' -Service $Service -Profile $Profile -PowerPlatform))
    {
        if (-not $Role.roleDefinitionId -or -not $Role.roleDefinitionName) { throw 'Power Platform returned an invalid role definition.' }
        $Roles[[string]$Role.roleDefinitionId] = [string]$Role.roleDefinitionName
    }
    foreach ($Assignment in @(Get-PermissionAuditHttpCollection -Uri 'https://api.powerplatform.com/authorization/roleAssignments?api-version=2024-10-01' -Service $Service -Profile $Profile -PowerPlatform))
    {
        if (-not $Assignment.principalObjectId -or -not $Assignment.roleAssignmentId -or -not $Assignment.scope -or
            -not $Assignment.roleDefinitionId) { throw 'Power Platform returned an incomplete assignment; group auditing cannot be verified with this API response.' }
        $Id = [string]$Assignment.principalObjectId
        if (-not $Targets.ContainsKey($Id)) { continue }
        $RoleName = $Roles[[string]$Assignment.roleDefinitionId]
        if (-not $RoleName) { throw "Cannot resolve Power Platform role $($Assignment.roleDefinitionId)." }
        New-PermissionAuditRow -Group $Targets[$Id] -Service $Service -RoleName $RoleName -Scope $Assignment.scope `
            -PrincipalId $Id -Path $Id -AssignmentId $Assignment.roleAssignmentId -RoleDefinitionId $Assignment.roleDefinitionId `
            -Details 'Preview admin-center RBAC only; original scope retained. Dataverse team security roles, app/flow sharing, environment security-group gates and legacy environment roles are not included.'
    }
}

# ==================================================
# ^^^^^ Power Platform Permissions Collector ^^^^^
# ==================================================


# ============================================================
# ^^^^^ Permission Audit Service Collectors and Connections ^^^^^
# ============================================================


# ============================================================
# MARK: Permission Audit Workflow and Export
# ============================================================

# ==================================================
# MARK: Selected-Service Module Prerequisites
# ==================================================

function Get-PermissionAuditModuleRequirements
{
    param([string[]]$Services)

    $Names = @('Microsoft.Graph.Authentication')
    foreach ($Service in $Services)
    {
        $Names += switch ($Service)
        {
            'Azure resource RBAC' { 'Az.Accounts'; 'Az.Resources' }
            'Power Platform permissions' { 'Az.Accounts' }
            'Azure DevOps permissions' { 'Az.Accounts' }
            'Purview Data Map / catalog roles' { 'Az.Accounts' }
            'Microsoft Purview compliance RBAC' { 'ExchangeOnlineManagement' }
            'Exchange Online RBAC' { 'ExchangeOnlineManagement' }
            'Fabric / Power BI workspace roles' { 'MicrosoftPowerBIMgmt.Profile'; 'MicrosoftPowerBIMgmt.Workspaces' }
            'SharePoint site permissions' { 'Microsoft.Online.SharePoint.PowerShell' }
        }
    }
    foreach ($Name in $Names | Select-Object -Unique)
    {
        [pscustomobject]@{
            Name = $Name
            MinimumVersion = if ($Name -eq 'ExchangeOnlineManagement') { [version]'3.2.0' } else { [version]'0.0' }
        }
    }
}


function Get-PermissionAuditModuleStatus
{
    param([object[]]$Modules)

    foreach ($Module in $Modules)
    {
        $Loaded = Get-Module -Name $Module.Name -ErrorAction Stop |
            Where-Object { $_.Version -ge $Module.MinimumVersion } | Sort-Object Version -Descending | Select-Object -First 1
        $Installed = Get-Module -ListAvailable -Name $Module.Name -ErrorAction Stop |
            Where-Object { $_.Version -ge $Module.MinimumVersion } | Sort-Object Version -Descending | Select-Object -First 1
        $Status = if ($Loaded) { "Loaded ($($Loaded.Version))" }
            elseif ($Installed) { "Installed ($($Installed.Version)); load required" }
            else { 'Missing or below minimum version; install and load required' }
        [pscustomobject]@{
            Name = $Module.Name
            MinimumVersion = $Module.MinimumVersion
            Status = $Status
            NeedsInstall = -not ($Loaded -or $Installed)
            NeedsImport = -not [bool]$Loaded
        }
    }
}


function Confirm-PermissionAuditModuleSetup
{
    param([object[]]$Modules)

    $Lines = foreach ($Module in $Modules)
    {
        $Minimum = if ($Module.MinimumVersion -gt [version]'0.0') { " >= $($Module.MinimumVersion)" } else { '' }
        "$($Module.Name)$Minimum : $($Module.Status)"
    }
    $Prompt = "Selected-service modules (audit runspace):`r`n`r`n$($Lines -join "`r`n")`r`n`r`nInstall missing modules from PSGallery for CurrentUser and load required modules? Suitable installed versions will not be updated. Installation requires internet access; repository/NuGet prompts may appear in the PowerShell host. No repository trust or execution policy is changed. ImportExcel is optional and is not included.`r`n`r`nSelect No to cancel the audit without installing or loading modules."
    return [System.Windows.Forms.MessageBox]::Show($Script:MainForm, $Prompt, 'Permission audit module prerequisites',
        [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question,
        [System.Windows.Forms.MessageBoxDefaultButton]::Button2) -eq [System.Windows.Forms.DialogResult]::Yes
}


function Initialize-PermissionAuditModules
{
    param([object[]]$Modules, [switch]$AllowInstall)

    foreach ($Module in @(Get-PermissionAuditModuleStatus -Modules $Modules))
    {
        try
        {
            if ($Module.NeedsInstall)
            {
                if (-not $AllowInstall)
                {
                    throw 'The module is no longer available. Rerun the audit to review and approve installation of missing modules.'
                }
                if (-not (Get-Command Install-Module -ErrorAction SilentlyContinue))
                {
                    throw 'Install-Module is unavailable. Install PowerShellGet using your approved administrative process, then retry.'
                }
                Set-PermissionAuditProgress "Installing module: $($Module.Name)..."
                Write-UiLog "Permission audit: installing approved module $($Module.Name) from PSGallery for CurrentUser."
                $InstallParameters = @{
                    Name = $Module.Name
                    Repository = 'PSGallery'
                    Scope = 'CurrentUser'
                    ErrorAction = 'Stop'
                }
                if ($Module.MinimumVersion -gt [version]'0.0') { $InstallParameters.MinimumVersion = $Module.MinimumVersion }
                Install-Module @InstallParameters | Out-Null
            }
            if ($Module.NeedsImport)
            {
                Set-PermissionAuditProgress "Loading module: $($Module.Name)..."
                # Collector calls run later in this runspace, outside this function's scope.
                Import-Module -Name $Module.Name -MinimumVersion $Module.MinimumVersion -Global -ErrorAction Stop
            }
            $Verified = @(Get-PermissionAuditModuleStatus -Modules @($Module))
            if ($Verified.Count -ne 1 -or $Verified[0].NeedsImport)
            {
                throw 'A suitable module version was not loaded. Review any installation prompts or restart the dedicated PowerShell host if an older module is already in use.'
            }
            Write-UiLog "Permission audit module $($Module.Name): $($Verified[0].Status)."
        }
        catch
        {
            throw "Could not prepare module $($Module.Name): $($_.Exception.Message)"
        }
    }
}

# ==================================================
# ^^^^^ Selected-Service Module Prerequisites ^^^^^
# ==================================================


# ==================================================
# MARK: Audit Progress and Live Results
# ==================================================

function Set-PermissionAuditProgress
{
    param([string]$Message)
    if ($null -ne $Script:PermissionAuditMessages)
    {
        $Script:PermissionAuditMessages.Enqueue([pscustomobject]@{ Kind = 'Progress'; Message = $Message })
    }
    elseif ($Script:PermissionAuditStatus)
    {
        $Script:PermissionAuditStatus.Text = $Message
        $Script:PermissionAuditStatus.Refresh()
        $Script:PermissionAuditScanStatus.Text = $Message
        $Script:PermissionAuditScanStatus.Refresh()
    }
}


function Send-PermissionAuditLiveRows
{
    param([AllowEmptyCollection()][object[]]$Rows)
    if ($null -ne $Script:PermissionAuditMessages -and @($Rows).Count -gt 0)
    {
        $Script:PermissionAuditMessages.Enqueue([pscustomobject]@{ Kind = 'Rows'; Rows = @($Rows) })
    }
}


function Update-PermissionAuditLiveGrid
{
    param([AllowEmptyCollection()][object[]]$Rows = @())
    $Grid = $Script:PermissionAuditLiveGrid
    if (-not $Grid) { return }
    $Summary = @(Get-PermissionAuditRoleSummaryRows -Rows @($Rows))
    $FirstRow = $Grid.FirstDisplayedScrollingRowIndex
    $Grid.SuspendLayout()
    try
    {
        $Grid.Rows.Clear()
        foreach ($Row in $Summary)
        {
            [void]$Grid.Rows.Add([string]$Row.GroupName, [string]$Row.'Dashboard/Portal', [string]$Row.RoleAssignment)
        }
        if ($FirstRow -gt 0 -and $FirstRow -lt $Grid.Rows.Count) { $Grid.FirstDisplayedScrollingRowIndex = $FirstRow }
    }
    finally { $Grid.ResumeLayout() }
    $GroupCount = @($Summary | ForEach-Object { $_.GroupName } | Sort-Object -Unique).Count
    $AssignmentCount = @($Summary | Where-Object { $_.RoleAssignment }).Count
    $Script:PermissionAuditLiveHeader.Text = "Live results: $GroupCount PIM group(s), $AssignmentCount role assignment(s) found so far. Export for full details and coverage."
}


function Receive-PermissionAuditMessages
{
    param($Messages, $Pipeline)
    $Message = $null
    $RowsChanged = $false
    while ($Messages.TryDequeue([ref]$Message))
    {
        if ($Message.Kind -eq 'Progress') { Set-PermissionAuditProgress -Message $Message.Message }
        elseif ($Message.Kind -eq 'Diagnostic') { Add-SessionDiagnostic -Kind $Message.DiagnosticKind -Entry $Message.Entry }
        elseif ($Message.Kind -eq 'Rows')
        {
            foreach ($Row in @($Message.Rows)) { $Script:PermissionAuditLiveRows.Add($Row) }
            $RowsChanged = $true
        }
        else { Write-UiLog -Message $Message.Message -Context $Message.Context -Timestamp $Message.Timestamp -Required:$Message.Required }
    }
    if ($RowsChanged) { Update-PermissionAuditLiveGrid -Rows $Script:PermissionAuditLiveRows.ToArray() }
    if ($Pipeline)
    {
        foreach ($Warning in $Pipeline.Streams.Warning.ReadAll()) { Write-UiLog -Context 'Permission Audit' -Message "Audit warning: $($Warning.Message)" }
        foreach ($Information in $Pipeline.Streams.Information.ReadAll()) { Write-UiLog -Context 'Permission Audit' -Message "Audit: $($Information.MessageData)" }
    }
}

# ==================================================
# ^^^^^ Audit Progress and Live Results ^^^^^
# ==================================================


# ==================================================
# MARK: Background Audit Runspace
# ==================================================

function Invoke-PermissionAuditBackground
{
    param([hashtable]$Parameters,
        [ValidateSet('Collect', 'CheckModules', 'PrepareModules')][string]$Operation = 'Collect')

    if (-not $Script:PermissionAuditRunspace)
    {
        $State = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
        $Dependencies = @('Write-UiLog', 'Get-GraphContext', 'Get-GraphConnectionDetails', 'Get-GraphRequestLogUri',
            'Get-DiagnosticContext', 'Add-SessionDiagnostic',
            'Invoke-LoggedGraphRequest', 'Invoke-PimGraphRequest', 'Get-GraphCollection',
            'Get-EntraRoleReportRows', 'Get-EntraRoleEligibilityReportRows')
        foreach ($Function in @(Get-Command -CommandType Function | Where-Object { $_.Name -like '*PermissionAudit*' -or $_.Name -in $Dependencies }))
        {
            $State.Commands.Add([System.Management.Automation.Runspaces.SessionStateFunctionEntry]::new($Function.Name, $Function.Definition))
        }
        $Runspace = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace($Host, $State)
        try
        {
            $Runspace.ApartmentState = 'STA'
            $Runspace.ThreadOptions = 'ReuseThread'
            $Runspace.Open()
            $Script:PermissionAuditRunspace = $Runspace
        }
        catch
        {
            $Runspace.Dispose()
            throw
        }
    }

    $Messages = [System.Collections.Concurrent.ConcurrentQueue[object]]::new()
    $Pipeline = [powershell]::Create()
    try
    {
        $Pipeline.Runspace = $Script:PermissionAuditRunspace
        [void]$Pipeline.AddScript({
            param($Parameters, $Messages, $Operation)
            $ErrorActionPreference = 'Stop'
            $Script:PermissionAuditMessages = $Messages
            try
            {
                switch ($Operation)
                {
                    'CheckModules' { Get-PermissionAuditModuleStatus @Parameters }
                    'PrepareModules' { Initialize-PermissionAuditModules @Parameters }
                    'Collect' { Get-PermissionAuditData @Parameters }
                }
            }
            finally { $Script:PermissionAuditMessages = $null; $Script:PermissionAuditLogContext = $null }
        }.ToString()).AddArgument($Parameters).AddArgument($Messages).AddArgument($Operation)
        $Pending = $Pipeline.BeginInvoke()
        while (-not $Pending.IsCompleted)
        {
            Receive-PermissionAuditMessages -Messages $Messages -Pipeline $Pipeline
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 50
        }
        $Result = @($Pipeline.EndInvoke($Pending))
        if ($Pipeline.Streams.Error.Count -gt 0) { throw ($Pipeline.Streams.Error | Out-String) }
        return $Result
    }
    finally
    {
        try { Receive-PermissionAuditMessages -Messages $Messages -Pipeline $Pipeline }
        finally { $Pipeline.Dispose() }
    }
}

# ==================================================
# ^^^^^ Background Audit Runspace ^^^^^
# ==================================================


# ==================================================
# MARK: Audit Data Collection and Service Dispatch
# ==================================================

function Get-PermissionAuditData
{
    param($Context, [string[]]$Services, [string[]]$AvailableServices, [string]$AdminUrl,
        [string]$DevOpsEndpoints, [string]$PurviewEndpoints)

    $Script:PermissionAuditConnections = [System.Collections.Generic.List[object]]::new()
    $Script:PurviewRoleInventory = [System.Collections.Generic.List[object]]::new()
    $Script:AzureIAMInventory = [System.Collections.Generic.List[object]]::new()
    $Script:IntuneRoleInventory = [System.Collections.Generic.List[object]]::new()
    $Script:ReportApiRequests = [System.Collections.Generic.List[object]]::new()
    $Script:CaptureReportApi = $true
    $Script:AuditAccount = $Context.Account
    $Script:AuditTenant = $Context.TenantId
    try
    {
        if ($Context.Environment -ne 'Global') { throw 'Cross-service audit currently supports the public/global cloud only.' }
        Request-PermissionAuditGraphScopes -ExpectedContext $Context -Scopes @('PrivilegedAccess.Read.AzureADGroup', 'Directory.Read.All')
        Set-PermissionAuditProgress 'Scanning Microsoft Entra: discovering PIM-managed groups...'
        $Groups = @(Get-PermissionAuditGroups)
        $Paths = @{}
        if ($Services.Count -ne 1 -or $Services[0] -ne 'Microsoft Purview compliance RBAC')
        {
            Set-PermissionAuditProgress 'Scanning Microsoft Entra: discovering parent-group paths...'
            $Paths = Get-PermissionAuditPaths -Groups $Groups
        }
        $Rows = [System.Collections.Generic.List[object]]::new()
        foreach ($Group in $Groups)
        {
            $Rows.Add((New-PermissionAuditRow -Group $Group -Service 'PIM group inventory' -RecordType Group -Status Discovered `
                -Details "RoleAssignable=$($Group.isAssignableToRole); SecurityEnabled=$($Group.securityEnabled); MailEnabled=$($Group.mailEnabled). Group is PIM-managed; eligibility and activation of individual users are not evaluated."))
        }
        Send-PermissionAuditLiveRows -Rows $Rows.ToArray()
        foreach ($Service in $AvailableServices | Where-Object { $_ -notin $Services })
        {
            $Rows.Add((New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not selected' -Scope 'Collector' `
                -Details 'This service was not selected. Its permissions were not queried; select it and rerun the audit to include them.'))
        }
        foreach ($Row in @(Invoke-PermissionAuditCollectors -Groups $Groups -Paths $Paths -Services $Services -Context $Context `
            -AdminUrl $AdminUrl -DevOpsEndpoints $DevOpsEndpoints -PurviewEndpoints $PurviewEndpoints))
        {
            $Rows.Add($Row)
        }
        $Script:PermissionAuditLogContext = $null
        Request-PermissionAuditGraphScopes -ExpectedContext $Context -Scopes @()
        $Context = Get-GraphContext
        $SortedRows = @($Rows.ToArray() | Sort-Object Service, RecordType, GroupName, Scope, RoleName)
        [pscustomobject]@{
            Rows = $SortedRows
            Diagnostics = [pscustomobject][ordered]@{
                ReportMode = 'CrossServicePermissions'
                CompletedUtc = [datetime]::UtcNow.ToString('yyyy-MM-dd_HHmmss')
                Connection = Get-GraphConnectionDetails -Context $Context
                ServiceConnections = $Script:PermissionAuditConnections.ToArray()
                ApiRequests = $Script:ReportApiRequests.ToArray()
                GroupCount = $Groups.Count
                Services = $Services
                ServiceFindings = @($SortedRows | Where-Object { $_.Service -in $Services })
                PurviewRoles = @($Script:PurviewRoleInventory.ToArray() | Sort-Object RoleGroup, MemberName, DirectoryObjectId -Unique)
                AzureIAMAssignments = @($Script:AzureIAMInventory.ToArray() | Sort-Object TenantId, SubscriptionName, ScopeType, ScopeName, RoleDefinitionName, DisplayName)
                IntuneRoleAssignments = @($Script:IntuneRoleInventory.ToArray() | Sort-Object RoleName, AssignmentName, MemberName)
                Coverage = @($SortedRows | Where-Object { $_.RecordType -eq 'Coverage' })
            }
        }
    }
    finally { $Script:CaptureReportApi = $false; $Script:PermissionAuditLogContext = $null }
}


function Invoke-PermissionAuditCollectors
{
    param([object[]]$Groups, [hashtable]$Paths, [string[]]$Services, $Context, [string]$AdminUrl,
        [string]$DevOpsEndpoints, [string]$PurviewEndpoints)
    $Profile = $null
    foreach ($Service in $Services)
    {
        $Script:PermissionAuditLogContext = $Service
        Write-UiLog "Permission audit: collecting $(Get-PermissionAuditDisplayName -Service $Service)."
        Set-PermissionAuditProgress "Scanning dashboard/admin center: $(Get-PermissionAuditDisplayName -Service $Service)..."
        try
        {
            $Scopes = switch ($Service)
            {
                'Entra directory roles' { @('RoleManagement.Read.Directory', 'RoleEligibilitySchedule.Read.Directory') }
                'Microsoft Defender RBAC' { @('RoleManagement.Read.Defender') }
                'Microsoft Intune RBAC' { @('DeviceManagementRBAC.Read.All') }
                'Windows 365 / Cloud PC RBAC' { @('CloudPC.Read.All') }
                'SharePoint site permissions' { @('Sites.Read.All') }
                default { @() }
            }
            Request-PermissionAuditGraphScopes -ExpectedContext $Context -Scopes @($Scopes)
            $Findings = @(
                switch ($Service)
                {
                    'Entra directory roles' { Get-PermissionAuditEntraRows -Groups $Groups }
                    'Enterprise application role assignments' { Get-PermissionAuditAppRows -Groups $Groups }
                    'Azure resource RBAC' {
                        if (-not $Profile) { $Profile = Connect-PermissionAuditAzure -Context $Context }
                        Get-PermissionAuditAzureRows -Groups $Groups -Paths $Paths -Profile $Profile
                    }
                    'Microsoft Purview compliance RBAC' {
                        $Prefix = Connect-PermissionAuditExchange -Context $Context -Compliance
                        Get-PermissionAuditComplianceRows -Groups $Groups -Prefix $Prefix
                    }
                    'Exchange Online RBAC' {
                        $Prefix = Connect-PermissionAuditExchange -Context $Context
                        Get-PermissionAuditExchangeRows -Paths $Paths -Prefix $Prefix
                    }
                    'Microsoft Defender RBAC' { Get-PermissionAuditDefenderRows -Groups $Groups }
                    'Microsoft Intune RBAC' { Get-PermissionAuditIntuneRows -Groups $Groups }
                    'Windows 365 / Cloud PC RBAC' { Get-PermissionAuditCloudPcRows -Groups $Groups }
                    'Fabric / Power BI workspace roles' { Get-PermissionAuditFabricRows -Groups $Groups -Context $Context }
                    'Azure DevOps permissions' {
                        if (-not $Profile) { $Profile = Connect-PermissionAuditAzure -Context $Context }
                        Get-PermissionAuditDevOpsRows -Groups $Groups -Profile $Profile -Endpoints $DevOpsEndpoints
                    }
                    'Purview Data Map / catalog roles' {
                        if (-not $Profile) { $Profile = Connect-PermissionAuditAzure -Context $Context }
                        Get-PermissionAuditPurviewDataMapRows -Groups $Groups -Profile $Profile -Endpoints $PurviewEndpoints
                    }
                    'SharePoint site permissions' { Get-PermissionAuditSharePointRows -Paths $Paths -AdminUrl $AdminUrl }
                    'Teams permissions' { Get-PermissionAuditTeamsRows -Groups $Groups }
                    'Power Platform permissions' {
                        if (-not $Profile) { $Profile = Connect-PermissionAuditAzure -Context $Context }
                        Get-PermissionAuditPowerPlatformRows -Groups $Groups -Profile $Profile
                    }
                    default { throw "Unsupported permission audit service: $(Get-PermissionAuditDisplayName -Service $Service)" }
                }
            )
            Send-PermissionAuditLiveRows -Rows $Findings
            $Findings
            $Detail = switch ($Service)
            {
                'Entra directory roles' { 'Direct active roles and returned eligible instances; not user effective access or cross-service role mappings.' }
                'Enterprise application role assignments' { 'Direct group app-role assignments; excludes nested group grants and application-internal permissions.' }
                'Azure resource RBAC' { 'Visible tenants and scopes only; PIM matching is limited to the Graph tenant. Review scope and identity-resolution coverage. Deny assignments, role eligibility schedules, and data-plane ACLs are not collected.' }
                'Microsoft Purview compliance RBAC' { 'Direct role-group memberships matched by member name to PIM group display name, not verified directory identity. Review role-group failures and all memberships in Purview Roles. Scope/expiry, solution-specific grants and Data Map/catalog ACLs require separate verification.' }
                'Exchange Online RBAC' { 'Management role assignments through mail-enabled security groups; excludes mailbox/folder permissions and end-user policies.' }
                'SharePoint site permissions' { 'Site-group membership only; review per-site coverage. Direct/item grants, sharing links, site administrators, Microsoft 365 group claims and multi-geo are excluded.' }
                'Teams permissions' { 'PIM-managed team backing groups only; user/channel permissions are not collected. Teams policy assignments are configuration, not RBAC grants.' }
                'Power Platform permissions' { 'Preview admin-center RBAC only; excludes Dataverse roles, app/flow sharing and legacy environment permissions. No nested-group access inferred.' }
                'Microsoft Defender RBAC' { 'Preview unified RBAC assignments only; legacy workload RBAC, workload activation and nested-group semantics are not evaluated.' }
                'Microsoft Intune RBAC' { 'Direct role member-group assignments with scope-group IDs; scope tags, nested groups, licensing and Entra-derived access are not evaluated.' }
                'Windows 365 / Cloud PC RBAC' { 'Preview Cloud PC provider roles and scopes; Intune roles, provisioning assignments and nested-group access are not inferred.' }
                'Fabric / Power BI workspace roles' { 'Workspace roles only; review workspace coverage failures. Item permissions, app audiences, semantic-model/RLS roles and capacity/tenant administration are excluded.' }
                'Azure DevOps permissions' { 'Supplied organizations and visible namespace ACLs only. Direct and DevOps-parent-group allow/deny bits are retained; resource inheritance and user effective access are not computed. Organization tenant binding is not independently verified.' }
                'Purview Data Map / catalog roles' { 'Supplied governance endpoints only; preview collection metadata role bindings, not inherited/decision-evaluated grants or Unified Catalog domain/product permissions.' }
            }
            New-PermissionAuditRow -Service $Service -RecordType Coverage -Status Partial -Scope 'Collector boundary' `
                -Details "$(@($Findings | Where-Object { $_.RecordType -eq 'Assignment' }).Count) matching assignments/relationships. $Detail Zero findings do not prove no access."
        }
        catch
        {
            Write-UiLog "Permission audit [$(Get-PermissionAuditDisplayName -Service $Service)] not audited: $($_.Exception.Message)"
            New-PermissionAuditRow -Service $Service -RecordType Coverage -Status 'Not audited' -Scope 'Collector' -Details $_.Exception.Message
        }
    }
}

# ==================================================
# ^^^^^ Audit Data Collection and Service Dispatch ^^^^^
# ==================================================


# ==================================================
# MARK: Selected-Service Audit Action
# ==================================================

function Invoke-CrossServicePermissionAudit
{
    if ($Script:MainForm.UseWaitCursor) { throw 'Wait for the current operation to finish before starting another audit.' }
    $Script:PermissionAuditRows = @()
    $Script:PermissionAuditDiagnostics = $null
    Set-PermissionAuditProgress 'Preparing audit...'
    $Script:PermissionAuditExportButton.Enabled = $false
    $ConnectionGroupWasEnabled = $ConnectionGroup.Enabled
    try
    {
        Assert-GraphReady
        $Services = @($Script:PermissionAuditServiceBoxes | Where-Object { $_.Checked } | ForEach-Object { [string]$_.Tag })
        if ($Services.Count -eq 0) { throw 'Select at least one service to audit.' }
        $Prompt = "This read-only audit uses Graph beta to discover ALL PIM-managed groups. Defender, Cloud PC, DevOps Graph, Purview metadata policies and Power Platform role assignments also use beta/preview APIs. These APIs can change; Graph beta is not production-supported.`r`n`r`nDevOps and Purview governance are limited to explicitly entered endpoints. Additional service sign-ins and admin consent may be required. Missing/unsupported coverage will be exported, not treated as no access. Service connections remain open in this PowerShell process; Graph Disconnect does not close them.`r`n`r`nContinue?"
        if ([System.Windows.Forms.MessageBox]::Show($Script:MainForm, $Prompt, 'Confirm cross-service audit',
            [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning) -ne [System.Windows.Forms.DialogResult]::Yes)
        {
            Set-PermissionAuditProgress 'Audit cancelled.'
            return
        }
        $Script:TabControl.Enabled = $false
        $Script:AuditBrowseButton.Enabled = $false
        $ConnectionGroup.Enabled = $false
        $Script:MainForm.UseWaitCursor = $true
        $Script:MainForm.TopMost = $false
        $Modules = @(Get-PermissionAuditModuleRequirements -Services $Services)
        Set-PermissionAuditProgress 'Checking selected-service modules...'
        $ModuleStatus = @(Invoke-PermissionAuditBackground -Operation CheckModules -Parameters @{ Modules = $Modules })
        foreach ($Module in $ModuleStatus) { Write-UiLog "Permission audit module $($Module.Name): $($Module.Status)." }
        $NeedsInstall = @($ModuleStatus | Where-Object { $_.NeedsInstall }).Count -gt 0
        if ($NeedsInstall)
        {
            if (-not (Confirm-PermissionAuditModuleSetup -Modules $ModuleStatus))
            {
                Set-PermissionAuditProgress 'Audit cancelled: missing-module installation was not approved.'
                Write-UiLog $Script:PermissionAuditStatus.Text
                return
            }
        }
        if (@($ModuleStatus | Where-Object { $_.NeedsImport }).Count -gt 0)
        {
            Invoke-PermissionAuditBackground -Operation PrepareModules -Parameters @{ Modules = $Modules; AllowInstall = $NeedsInstall } | Out-Null
        }
        $Script:PermissionAuditLiveRows = [System.Collections.Generic.List[object]]::new()
        Update-PermissionAuditLiveGrid
        Write-UiLog "Permission audit selected services: $(@($Services | ForEach-Object { Get-PermissionAuditDisplayName -Service $_ }) -join '; ')."
        $Parameters = @{
            Context = Get-GraphContext
            Services = $Services
            AvailableServices = $Script:PermissionAuditServices
            AdminUrl = $Script:PermissionAuditAdminUrl.Text.Trim()
            DevOpsEndpoints = $Script:PermissionAuditDevOpsEndpoints.Text.Trim()
            PurviewEndpoints = $Script:PermissionAuditPurviewEndpoints.Text.Trim()
        }
        $Result = Invoke-PermissionAuditBackground -Parameters $Parameters
        $Script:PermissionAuditRows = @($Result.Rows)
        $Script:PermissionAuditDiagnostics = $Result.Diagnostics
        Update-PermissionAuditLiveGrid -Rows $Script:PermissionAuditRows
        $GroupCount = $Result.Diagnostics.GroupCount
        $Failed = @($Script:PermissionAuditRows | Where-Object { $_.Status -eq 'Not audited' }).Count
        Set-PermissionAuditProgress "Scan finished: $GroupCount PIM groups; $Failed coverage failure(s). Export to view assignments and coverage."
        $Script:PermissionAuditExportButton.Enabled = $Script:PermissionAuditRows.Count -gt 0
        Write-UiLog $Script:PermissionAuditStatus.Text
    }
    catch
    {
        $Script:PermissionAuditRows = @()
        $Script:PermissionAuditDiagnostics = $null
        Set-PermissionAuditProgress 'Audit failed before a verified report could be published.'
        Write-UiLog "Cross-service permission audit failed: $($_.Exception.Message)"
        Show-Message -Message $_.Exception.Message -Title 'Permission audit failed' -Icon Error
    }
    finally
    {
        $Script:CaptureReportApi = $false
        $Script:TabControl.Enabled = $true
        $Script:AuditBrowseButton.Enabled = $true
        $ConnectionGroup.Enabled = $ConnectionGroupWasEnabled
        $Script:MainForm.UseWaitCursor = $false
        Update-PermissionAuditExportState
    }
}

# ==================================================
# ^^^^^ Selected-Service Audit Action ^^^^^
# ==================================================


# ==================================================
# MARK: Audit Export Paths, Confirmation, and Output
# ==================================================

function Set-AuditLogDestination
{
    param([string]$Path)
    if ($Script:MainForm.UseWaitCursor) { throw 'Wait for the current operation to finish before changing the audit log destination.' }
    if ([string]::IsNullOrWhiteSpace($Path) -or -not [System.IO.Path]::IsPathRooted($Path))
    {
        throw 'Enter an absolute path ending in .log.'
    }
    $Root = [System.IO.Path]::GetPathRoot($Path)
    if ($Root -eq '\' -or $Root -match '^[A-Za-z]:$') { throw 'Enter an absolute path ending in .log.' }
    $Path = [System.IO.Path]::GetFullPath($Path.Trim())
    if ([System.IO.Path]::GetExtension($Path) -ne '.log') { throw 'The audit file must have a .log extension.' }
    if (-not [System.IO.Directory]::Exists([System.IO.Path]::GetDirectoryName($Path))) { throw 'The audit log directory does not exist.' }
    if ($Path -eq $Script:AuditPath) { return }
    if ([System.IO.File]::Exists($Path) -and [System.Windows.Forms.MessageBox]::Show(
        $Script:MainForm, 'This log file already exists. Append audit records to it without overwriting?',
        'Confirm audit log', [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Warning
    ) -ne [System.Windows.Forms.DialogResult]::Yes) { return }

    $PreviousPath = $Script:AuditPath
    Write-UiLog "Audit destination change requested for '$Path'."
    $Script:AuditPath = $Path
    try { Write-UiLog -Message "Audit destination selected. Earlier events remain in '$PreviousPath'." -Required }
    catch
    {
        $Script:AuditPath = $PreviousPath
        throw
    }
}


function Get-PermissionAuditExportTargets
{
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path) -or -not [System.IO.Path]::IsPathRooted($Path))
    {
        throw 'Select an absolute export file path.'
    }
    $Root = [System.IO.Path]::GetPathRoot($Path)
    if ($Root -eq '\' -or $Root -match '^[A-Za-z]:$') { throw 'Select an absolute export file path.' }
    $Path = [System.IO.Path]::GetFullPath($Path)
    $Extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($Extension -notin @('.xlsx', '.csv')) { throw 'Choose an .xlsx or .csv audit export file.' }
    [pscustomobject]@{
        Path = $Path
        DiagnosticsPath = if ($Extension -eq '.csv') { Get-ReportDiagnosticsPath -Path $Path } else { $null }
    }
}


function Confirm-PermissionAuditExportOverwrite
{
    param([string[]]$Paths)
    return [System.Windows.Forms.MessageBox]::Show($Script:MainForm, "Replace existing export file(s)?`r`n`r`n$($Paths -join "`r`n")",
        'Confirm overwrite', [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Warning) -eq [System.Windows.Forms.DialogResult]::Yes
}


function Select-PermissionAuditExportAction
{
    param([string[]]$Paths, [switch]$AllowAppend)
    if (-not $AllowAppend)
    {
        if (Confirm-PermissionAuditExportOverwrite -Paths $Paths) { return 'Replace' }
        return 'Cancel'
    }
    $Result = [System.Windows.Forms.MessageBox]::Show($Script:MainForm,
        "An audit workbook already exists.`r`n`r`nYes: Append/update the latest scan sheets; preserve other audit sheets.`r`nNo: Replace the entire workbook.`r`nCancel: Leave the file unchanged.`r`n`r`n$($Paths -join "`r`n")",
        'Export | Append Audit', [System.Windows.Forms.MessageBoxButtons]::YesNoCancel,
        [System.Windows.Forms.MessageBoxIcon]::Question)
    if ($Result -eq [System.Windows.Forms.DialogResult]::Yes) { return 'Append' }
    if ($Result -eq [System.Windows.Forms.DialogResult]::No) { return 'Replace' }
    return 'Cancel'
}


function Update-PermissionAuditExportState
{
    if ($null -eq $Script:PermissionAuditExportButton) { return }
    $HasAudit = $null -ne $Script:PermissionAuditDiagnostics -and @($Script:PermissionAuditRows).Count -gt 0
    $HasAssignments = $Script:AssignmentReportSnapshots -and $Script:AssignmentReportSnapshots.Count -gt 0
    $Script:PermissionAuditExportButton.Enabled = -not $Script:MainForm.UseWaitCursor -and ($HasAudit -or $HasAssignments)
}


function Export-CrossServicePermissionAudit
{
    if ($Script:MainForm.UseWaitCursor) { throw 'Wait for the current operation to finish before exporting.' }
    $HasAudit = $null -ne $Script:PermissionAuditDiagnostics -and @($Script:PermissionAuditRows).Count -gt 0
    $Diagnostics = $Script:PermissionAuditDiagnostics
    if (-not $HasAudit)
    {
        $Snapshot = @('AllEligible', 'Permanent', 'OneEligible', 'EntraRoles') | ForEach-Object {
            if ($Script:AssignmentReportSnapshots) { $Script:AssignmentReportSnapshots[$_] }
        } | Where-Object { $null -ne $_ } | Select-Object -First 1
        if ($null -eq $Snapshot) { throw 'Run an assignment report or Permission Audit before exporting.' }
        $Connection = if ($Snapshot.Connection) { $Snapshot.Connection } else { [pscustomobject]@{ TenantId = $Snapshot.TenantId } }
        $Diagnostics = [pscustomobject]@{
            ReportMode = 'CrossServicePermissions'
            CompletedUtc = $Snapshot.CompletedUtc
            Connection = $Connection
            Services = @()
            ApiRequests = @()
            ServiceConnections = @()
            Coverage = @()
        }
    }
    $Targets = Get-PermissionAuditExportTargets -Path $Script:PermissionAuditExportPathBox.Text
    $Directory = [System.IO.Path]::GetDirectoryName($Targets.Path)
    if (-not [System.IO.Directory]::Exists($Directory))
    {
        if ($Directory.TrimEnd('\') -ne 'C:\Scripts') { throw "The export directory does not exist: $Directory" }
        [void](New-Item -Path $Directory -ItemType Directory -ErrorAction Stop)
    }
    $Existing = @(@($Targets.Path, $Targets.DiagnosticsPath) | Where-Object { $_ -and (Test-Path -LiteralPath $_) })
    $IncludeAzure = @($Diagnostics.Services) -contains 'Azure resource RBAC'
    $Snapshots = @{}
    foreach ($Mode in @('AllEligible', 'Permanent', 'OneEligible', 'EntraRoles'))
    {
        $Snapshot = if ($Script:AssignmentReportSnapshots) { $Script:AssignmentReportSnapshots[$Mode] } else { $null }
        if ($null -eq $Snapshot) { continue }
        if ([string]::IsNullOrWhiteSpace($Snapshot.TenantId) -or $Snapshot.TenantId -ne [string]$Diagnostics.Connection.TenantId)
        {
            throw "The $Mode assignment scan is from a different or unknown tenant. Reconnect and rerun the scans before exporting."
        }
        $Snapshots[$Mode] = $Snapshot
    }
    $Action = if ($Existing.Count -gt 0) {
        Select-PermissionAuditExportAction -Paths $Existing -AllowAppend:([System.IO.Path]::GetExtension($Targets.Path) -eq '.xlsx')
    } else { 'Replace' }
    if ($Action -eq 'Cancel') { return }
    if ($Action -notin @('Append', 'Replace')) { throw "Unknown audit export action: $Action" }
    $RoleSummaryRows = @(if ($HasAudit) {
        Get-PermissionAuditRoleSummaryRows -Rows @($Script:PermissionAuditRows) -IncludeAzure:$IncludeAzure `
            -AzureInventory @($Diagnostics.AzureIAMAssignments) -AzureTenantId $Diagnostics.Connection.TenantId
    })
    $ExportDiagnostics = $Diagnostics | Select-Object -Property *
    $ExportDiagnostics | Add-Member -NotePropertyName AssignmentReports -NotePropertyValue $Snapshots -Force
    Write-AssignmentReportFile -Path $Targets.Path -Rows @($RoleSummaryRows) -Diagnostics $ExportDiagnostics -AssignmentReports $Snapshots -Append:($Action -eq 'Append')
    Write-UiLog "Audit export $Action completed: '$($Targets.Path)' ($($Snapshots.Count) assignment scan(s); $(@($RoleSummaryRows).Count) current role-assignment summary rows)."
}

# ==================================================
# ^^^^^ Audit Export Paths, Confirmation, and Output ^^^^^
# ==================================================


# ============================================================
# ^^^^^ Permission Audit Workflow and Export ^^^^^
# ============================================================


# ======================================================================
# ^^^^^ Cross-service Permission Audit ^^^^^
# ======================================================================
################################################################################

# ======================================================================
# MARK: Existing Group Eligible Assignments
# ======================================================================

function Get-MemberManagementGroupNameOrId
{
    if ([string]::IsNullOrWhiteSpace($Script:ReportGroupBox.Text))
    {
        throw 'Enter a group name or object ID in One group on the Assignments tab before adding or removing members.'
    }
    return $Script:ReportGroupBox.Text.Trim()
}


function Show-AddEligibleMembers
{
    $GroupNameOrId = Get-MemberManagementGroupNameOrId
    $Dialog = New-Object System.Windows.Forms.Form
    try
    {
        $Dialog.Text = 'Add eligible members'
        $Dialog.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
        $Dialog.Size = New-Object System.Drawing.Size(670, 430)
        $Dialog.MinimumSize = $Dialog.Size
        $Dialog.Font = $Script:MainForm.Font
        $Dialog.BackColor = [System.Drawing.Color]::White
        [void](Add-UiLabel -Parent $Dialog -Text 'Group Name or ID' -X 18 -Y 18 -Width 140)
        $GroupLabel = Add-UiLabel -Parent $Dialog -Text $GroupNameOrId -X 165 -Y 18 -Width 460 -Height 28
        $GroupLabel.Font = New-Object System.Drawing.Font($Dialog.Font.FontFamily, ($Dialog.Font.Size + 1), [System.Drawing.FontStyle]::Bold)
        $GroupLabel.AutoEllipsis = $true
        [void](Add-UiLabel -Parent $Dialog -Text 'User UPNs' -X 18 -Y 57 -Width 140)
        $MembersBox = Add-UiTextBox -Parent $Dialog -X 165 -Y 57 -Width 460 -Height 70 -Multiline $true
        [void](Add-UiLabel -Parent $Dialog -Text 'Separate UPNs with commas, semicolons, or new lines.' -X 165 -Y 130 -Width 460)
        $Now = [datetime]::Now
        $StartNowBox = Add-UiCheckBox -Parent $Dialog -Text 'Start now' -X 18 -Y 169 -Checked $true -Width 130
        $StartPicker = New-Object System.Windows.Forms.DateTimePicker
        $StartPicker.Format = [System.Windows.Forms.DateTimePickerFormat]::Custom
        $StartPicker.CustomFormat = 'yyyy-MM-dd HH:mm:ss'
        $StartPicker.Location = New-Object System.Drawing.Point(165, 169)
        $StartPicker.Size = New-Object System.Drawing.Size(220, 24)
        $StartPicker.Value = $Now
        $StartPicker.Enabled = $false
        $Dialog.Controls.Add($StartPicker)
        $StartNowBox.Add_CheckedChanged({ $StartPicker.Enabled = -not $StartNowBox.Checked }.GetNewClosure())
        [void](Add-UiLabel -Parent $Dialog -Text 'End (local time)' -X 18 -Y 207 -Width 140)
        $EndPicker = New-Object System.Windows.Forms.DateTimePicker
        $EndPicker.Format = [System.Windows.Forms.DateTimePickerFormat]::Custom
        $EndPicker.CustomFormat = 'yyyy-MM-dd HH:mm:ss'
        $EndPicker.Location = New-Object System.Drawing.Point(165, 207)
        $EndPicker.Size = New-Object System.Drawing.Size(220, 24)
        $EndPicker.Value = $Now.ToUniversalTime().AddDays(365).ToLocalTime()
        $Dialog.Controls.Add($EndPicker)
        $PermanentBox = Add-UiCheckBox -Parent $Dialog -Text 'Permanent eligibility (if allowed by policy)' -X 165 -Y 243 -Checked $false -Width 400
        $PermanentBox.Add_CheckedChanged({ $EndPicker.Enabled = -not $PermanentBox.Checked }.GetNewClosure())
        $Hint = Add-UiLabel -Parent $Dialog -Text 'Dates and times use this computer''s local time. The group''s PIM policy may reject the requested schedule.' -X 18 -Y 278 -Width 600 -Height 38
        $Hint.ForeColor = [System.Drawing.Color]::DimGray
        $SubmitButton = New-Object System.Windows.Forms.Button
        $SubmitButton.Text = 'Review assignments'
        $SubmitButton.Location = New-Object System.Drawing.Point(315, 333)
        $SubmitButton.Size = New-Object System.Drawing.Size(150, 34)
        $SubmitButton.DialogResult = [System.Windows.Forms.DialogResult]::OK
        Set-UiButtonStyle -Button $SubmitButton -Primary $true
        $Dialog.Controls.Add($SubmitButton)
        $CancelButton = New-Object System.Windows.Forms.Button
        $CancelButton.Text = 'Cancel'
        $CancelButton.Location = New-Object System.Drawing.Point(475, 333)
        $CancelButton.Size = New-Object System.Drawing.Size(150, 34)
        $CancelButton.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        Set-UiButtonStyle -Button $CancelButton
        $Dialog.Controls.Add($CancelButton)
        $Dialog.AcceptButton = $SubmitButton
        $Dialog.CancelButton = $CancelButton
        if ($Script:DarkMode) { Set-UiTheme -Control $Dialog -Dark $true }

        while ($true)
        {
            if ($Dialog.ShowDialog($Script:MainForm) -ne [System.Windows.Forms.DialogResult]::OK) { return }
            try
            {
                $Upns = @(ConvertTo-EligibleMemberUPNs -Text $MembersBox.Text)
                if ($Upns.Count -eq 0) { throw 'Enter at least one user UPN.' }
                $ScheduleInfo = New-EligibleAssignmentSchedule -StartNow $StartNowBox.Checked -StartLocal $StartPicker.Value `
                    -Permanent $PermanentBox.Checked -EndLocal $EndPicker.Value
                break
            }
            catch { Show-Message -Message $_.Exception.Message -Title 'Invalid assignment details' -Icon Error }
        }

        $Script:TabControl.Enabled = $false
        $ConnectionGroup.Enabled = $false
        $Script:AuditBrowseButton.Enabled = $false
        $Script:MainForm.UseWaitCursor = $true
        [System.Windows.Forms.Application]::DoEvents()
        try
        {
            Assert-GraphReady
            $Group = Get-ExistingPimGroup -GroupNameOrId $GroupNameOrId -AllowNonRoleAssignable
            $Users = @()
            foreach ($Upn in $Upns) { $Users += Get-EntraUserByUpn -UserPrincipalName $Upn }
            $StartDescription = if ($StartNowBox.Checked) { 'At submission' } else { $StartPicker.Value.ToString('yyyy-MM-dd HH:mm:ss') }
            $EndDescription = if ($PermanentBox.Checked) { 'Permanent' } else { $EndPicker.Value.ToString('yyyy-MM-dd HH:mm:ss') }
            $Summary = "Add PIM-eligible members to:`r`n$($Group.displayName)`r`nGroup ID: $($Group.id)`r`n`r`nUsers: $($Upns -join ', ')`r`nStart: $StartDescription`r`nEnd: $EndDescription`r`nTimes are local.`r`n`r`nThis may onboard the group to PIM if it is not already managed; onboarding cannot be undone. This does not grant active membership. Continue?"
            if ([System.Windows.Forms.MessageBox]::Show($Script:MainForm, $Summary, 'Confirm eligible assignments',
                [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning) -ne [System.Windows.Forms.DialogResult]::Yes) { return }

            $Script:ReportGroupBox.Text = $Group.id
            $Script:AssignmentReportSnapshots = @{}
            $Script:ReportRows = @()
            $Script:ReportMode = $null
            $Script:ReportDiagnostics = $null
            $Script:ReportGrid.Rows.Clear()
            $Script:ReportExportButton.Enabled = $false
            $Script:ReportStatus.Text = 'Assignments may have changed; run a new report.'
            $Accepted = [System.Collections.Generic.List[string]]::new()
            $Configuration = @{ AllowPermanentEligibleAssignments = $PermanentBox.Checked }
            for ($Index = 0; $Index -lt $Upns.Count; $Index++)
            {
                try
                {
                    if ($StartNowBox.Checked)
                    {
                        $ScheduleInfo = New-EligibleAssignmentSchedule -StartNow $true -StartLocal $StartPicker.Value `
                            -Permanent $PermanentBox.Checked -EndLocal $EndPicker.Value
                    }
                    Add-PimEligibleMember -GroupId $Group.id -UserPrincipalName $Upns[$Index] -Configuration $Configuration `
                        -ScheduleInfo $ScheduleInfo -ResolvedUser $Users[$Index]
                    $Accepted.Add($Upns[$Index])
                }
                catch
                {
                    $Remaining = @($Upns | Select-Object -Skip ($Index + 1))
                    $Details = "Accepted requests: $(if ($Accepted.Count) { $Accepted -join ', ' } else { 'none' }).`r`nFailed or uncertain: $($Upns[$Index]).`r`nNot attempted: $(if ($Remaining.Count) { $Remaining -join ', ' } else { 'none' }).`r`n`r`n$($_.Exception.Message)`r`n`r`nA failed request may have been accepted before the error. Check Entra PIM before retrying."
                    Write-UiLog "Eligible assignment batch stopped for group $($Group.id): $Details"
                    Show-Message -Message $Details -Title 'Eligible assignments incomplete' -Icon Error
                    return
                }
            }
            Show-Message -Message "Submitted $($Accepted.Count) eligible-member request(s) for $($Group.displayName) [$($Group.id)].`r`n`r`nCheck Entra PIM for provisioning and assignment status."
        }
        finally
        {
            $Script:TabControl.Enabled = $true
            $ConnectionGroup.Enabled = $true
            $Script:AuditBrowseButton.Enabled = $true
            $Script:MainForm.UseWaitCursor = $false
            Update-PermissionAuditExportState
        }
    }
    finally { $Dialog.Dispose() }
}

# ======================================================================
# ^^^^^ Existing Group Eligible Assignments ^^^^^
# ======================================================================


# ======================================================================
# MARK: Existing Group Member Removal
# ======================================================================

function Get-MemberRemovalPlan
{
    param(
        [Parameter(Mandatory = $true)]$Group,
        [Parameter(Mandatory = $true)][object[]]$Users,
        [bool]$Eligible,
        [bool]$Active,
        [bool]$Direct
    )

    $GroupId = [guid]::Empty
    if (-not [guid]::TryParse([string]$Group.id, [ref]$GroupId)) { throw 'The group ID is invalid.' }
    if (-not ($Eligible -or $Active -or $Direct)) { throw 'Select at least one removal category.' }
    $UserById = @{}
    foreach ($User in $Users)
    {
        $UserId = [guid]::Empty
        if (-not [guid]::TryParse([string]$User.id, [ref]$UserId) -or [string]::IsNullOrWhiteSpace([string]$User.userPrincipalName))
        {
            throw 'Graph returned a user without a valid ID and UPN.'
        }
        $UserById[$UserId.ToString()] = $User
    }

    $Plan = [System.Collections.Generic.List[object]]::new()
    $Filter = [uri]::EscapeDataString("groupId eq '$GroupId'")
    foreach ($Kind in @('assignmentSchedules', 'eligibilitySchedules'))
    {
        if (($Kind -eq 'assignmentSchedules' -and -not $Active) -or
            ($Kind -eq 'eligibilitySchedules' -and -not $Eligible)) { continue }
        $Uri = "https://graph.microsoft.com/v1.0/identityGovernance/privilegedAccess/group/${Kind}?`$filter=$Filter"
        $Seen = @{}
        foreach ($Schedule in @(Get-GraphCollection -Uri $Uri))
        {
            if ($Schedule.groupId -ne $GroupId.ToString()) { throw "Graph returned a schedule outside group $GroupId." }
            if ($Schedule.accessId -ne 'member' -or -not $UserById.ContainsKey([string]$Schedule.principalId)) { continue }
            if ($Schedule.memberType -eq 'group') { continue }
            if ($Schedule.memberType -ne 'direct' -or [string]::IsNullOrWhiteSpace([string]$Schedule.id))
            {
                throw "Cannot safely classify a membership schedule for $($Schedule.principalId)."
            }
            if ($Schedule.status -in @('Canceled', 'Denied', 'Failed', 'Revoked')) { continue }
            if ($Schedule.status -notin @('Provisioned', 'ScheduleCreated'))
            {
                throw "Membership schedule $($Schedule.id) has status '$($Schedule.status)'. Review it in Entra before removing access."
            }
            if ($Kind -eq 'assignmentSchedules' -and $Schedule.assignmentType -notin @('assigned', 'activated'))
            {
                throw "Cannot safely classify active schedule $($Schedule.id)."
            }
            $User = $UserById[[string]$Schedule.principalId]
            if ($Seen.ContainsKey([string]$User.id))
            {
                throw "Multiple $Kind exist for $($User.userPrincipalName). Review them in Entra before removing access."
            }
            $Seen[[string]$User.id] = $true
            $Category = if ($Kind -eq 'assignmentSchedules') { 'PIM active' } else { 'PIM eligible' }
            $Plan.Add([pscustomobject]@{
                Category = $Category; UserPrincipalName = $User.userPrincipalName; UserId = $User.id
                Detail = "Schedule: $($Schedule.id); status: $($Schedule.status); type: $($Schedule.assignmentType); schedule: $(ConvertTo-Json -InputObject $Schedule.scheduleInfo -Depth 6 -Compress)"
            })
        }
    }
    if ($Direct)
    {
        $Uri = "https://graph.microsoft.com/v1.0/groups/$GroupId/members?`$select=id"
        foreach ($Member in @(Get-GraphCollection -Uri $Uri))
        {
            if ([string]::IsNullOrWhiteSpace([string]$Member.id)) { throw "Graph returned a group member without an ID." }
            if ($UserById.ContainsKey([string]$Member.id))
            {
                $User = $UserById[[string]$Member.id]
                $Plan.Add([pscustomobject]@{
                    Category = 'Group membership'; UserPrincipalName = $User.userPrincipalName
                    UserId = $User.id; Detail = 'Direct members relationship (may be PIM-provisioned)'
                })
            }
        }
    }
    return $Plan.ToArray()
}


function Invoke-MemberRemoval
{
    param([Parameter(Mandatory = $true)][string]$GroupId, [Parameter(Mandatory = $true)]$Operation)
    $ParsedGroup = [guid]::Empty
    $ParsedUser = [guid]::Empty
    if (-not [guid]::TryParse($GroupId, [ref]$ParsedGroup) -or
        -not [guid]::TryParse([string]$Operation.UserId, [ref]$ParsedUser))
    {
        throw 'Invalid group or user ID; no removal request was sent.'
    }
    if ($Operation.Category -notin @('PIM active', 'PIM eligible', 'Group membership'))
    {
        throw 'Invalid removal category; no removal request was sent.'
    }
    Write-UiLog -Message "Removing $($Operation.Category) for '$($Operation.UserPrincipalName)' [$ParsedUser] from group $ParsedGroup. $($Operation.Detail)" -Required
    if ($Operation.Category -eq 'Group membership')
    {
        $Uri = "https://graph.microsoft.com/v1.0/groups/$ParsedGroup/members/$ParsedUser/`$ref"
        Invoke-LoggedGraphRequest -Method DELETE -Uri $Uri -ErrorAction Stop | Out-Null
        $Result = 'Group membership DELETE accepted'
    }
    else
    {
        $Endpoint = if ($Operation.Category -eq 'PIM active') { 'assignmentScheduleRequests' } else { 'eligibilityScheduleRequests' }
        $Body = @{
            action = 'adminRemove'; accessId = 'member'; groupId = $ParsedGroup.ToString(); principalId = $ParsedUser.ToString()
            justification = 'Membership removal requested by PIM Group Manager.'
        }
        $Response = Invoke-LoggedGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/identityGovernance/privilegedAccess/group/$Endpoint" `
            -Body ($Body | ConvertTo-Json -Depth 8) -ContentType 'application/json' -ErrorAction Stop
        if ([string]::IsNullOrWhiteSpace([string]$Response.id) -or [string]::IsNullOrWhiteSpace([string]$Response.status))
        {
            throw 'Graph returned no request ID or status; the removal outcome is uncertain.'
        }
        if ($Response.status -in @('Canceled', 'Denied', 'Failed', 'Revoked'))
        {
            throw "PIM request $($Response.id) returned status $($Response.status); review it in Entra."
        }
        $Result = "PIM request $($Response.id), status $($Response.status)"
    }
    Write-UiLog -Message "$Result for $($Operation.UserPrincipalName) [$ParsedUser] in group $ParsedGroup." -Required
    return $Result
}


function Invoke-MemberRemovalBatch
{
    param([Parameter(Mandatory = $true)][string]$GroupId, [Parameter(Mandatory = $true)][object[]]$Plan)
    $Accepted = [System.Collections.Generic.List[string]]::new()
    for ($Index = 0; $Index -lt $Plan.Count; $Index++)
    {
        $Operation = $Plan[$Index]
        try
        {
            $Result = Invoke-MemberRemoval -GroupId $GroupId -Operation $Operation
            $Accepted.Add("$($Operation.UserPrincipalName) - $($Operation.Category): $Result")
        }
        catch
        {
            return [pscustomobject]@{
                Accepted = $Accepted.ToArray()
                Failed = "$($Operation.UserPrincipalName) - $($Operation.Category)"
                Remaining = @($Plan | Select-Object -Skip ($Index + 1) | ForEach-Object { "$($_.UserPrincipalName) - $($_.Category)" })
                ErrorMessage = $_.Exception.Message
            }
        }
    }
    return [pscustomobject]@{ Accepted = $Accepted.ToArray(); Failed = $null; Remaining = @(); ErrorMessage = $null }
}


function Request-MemberRemovalScopes
{
    param([string[]]$RequiredScopes)
    $Context = Get-GraphContext
    $Missing = @($RequiredScopes | Where-Object { $Context.Scopes -notcontains $_ })
    if ($Missing.Count -eq 0) { return }
    $Prompt = "Removal needs additional Graph permissions: $($Missing -join ', '). Reconnect to request consent? An administrator may need to grant it."
    if ([System.Windows.Forms.MessageBox]::Show($Script:MainForm, $Prompt, 'Additional Graph permissions',
        [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question) -ne [System.Windows.Forms.DialogResult]::Yes)
    {
        throw 'Additional permissions were not requested; no memberships were changed.'
    }
    $OriginalAccount = $Context.Account
    $OriginalTenant = $Context.TenantId
    Write-UiLog "Requesting Graph consent for member removal: $($Missing -join ', ')."
    Connect-MgGraph -Scopes @($Script:GraphScopes + $Script:ReportScope + $RequiredScopes | Select-Object -Unique) `
        -TenantId $OriginalTenant -ContextScope Process -ErrorAction Stop | Out-Null
    $Context = Get-GraphContext
    if ($null -eq $Context -or $Context.Account -ne $OriginalAccount -or $Context.TenantId -ne $OriginalTenant)
    {
        $Script:ConnectionStatusLabel.Text = 'Connection changed; check connection'
        Set-UiStatusColor -Control $Script:ConnectionStatusLabel -Color ([System.Drawing.Color]::DarkOrange)
        throw 'The Graph account or tenant changed during sign-in. Check the connection and start again.'
    }
    [void](Test-GraphConnection)
    Assert-GraphReady
    $Missing = @($RequiredScopes | Where-Object { $Context.Scopes -notcontains $_ })
    if ($Missing.Count) { throw "Missing Graph permissions: $($Missing -join ', '). No memberships were changed." }
}


function Show-RemoveMembers
{
    $GroupNameOrId = Get-MemberManagementGroupNameOrId
    $Dialog = New-Object System.Windows.Forms.Form
    try
    {
        $Dialog.Text = 'Remove members'
        $Dialog.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
        $Dialog.Size = New-Object System.Drawing.Size(670, 435)
        $Dialog.MinimumSize = $Dialog.Size
        $Dialog.Font = $Script:MainForm.Font
        $Dialog.BackColor = [System.Drawing.Color]::White
        [void](Add-UiLabel -Parent $Dialog -Text 'Group Name or ID' -X 18 -Y 18 -Width 140)
        $GroupLabel = Add-UiLabel -Parent $Dialog -Text $GroupNameOrId -X 165 -Y 18 -Width 460 -Height 28
        $GroupLabel.Font = New-Object System.Drawing.Font($Dialog.Font.FontFamily, ($Dialog.Font.Size + 1), [System.Drawing.FontStyle]::Bold)
        $GroupLabel.AutoEllipsis = $true
        [void](Add-UiLabel -Parent $Dialog -Text 'User UPNs' -X 18 -Y 57 -Width 140)
        $MembersBox = Add-UiTextBox -Parent $Dialog -X 165 -Y 57 -Width 460 -Height 70 -Multiline $true
        [void](Add-UiLabel -Parent $Dialog -Text 'Separate UPNs with commas, semicolons, or new lines.' -X 165 -Y 130 -Width 460)
        [void](Add-UiLabel -Parent $Dialog -Text 'Select what to remove:' -X 18 -Y 166 -Width 140)
        $ActiveBox = Add-UiCheckBox -Parent $Dialog -Text 'PIM active membership schedules' -X 165 -Y 166 -Checked $false -Width 400
        $EligibleBox = Add-UiCheckBox -Parent $Dialog -Text 'PIM eligible membership schedules' -X 165 -Y 193 -Checked $false -Width 400
        $DirectBox = Add-UiCheckBox -Parent $Dialog -Text 'Direct group members relationship' -X 165 -Y 220 -Checked $false -Width 400
        $Hint = Add-UiLabel -Parent $Dialog -Text 'PIM active membership also appears as a direct group member. Removing either can affect active access; eligibility can still allow reactivation. Nested access and owners are not removed.' -X 18 -Y 255 -Width 610 -Height 55
        $Hint.ForeColor = [System.Drawing.Color]::DimGray
        $SubmitButton = New-Object System.Windows.Forms.Button
        $SubmitButton.Text = 'Review removals'
        $SubmitButton.Location = New-Object System.Drawing.Point(315, 333)
        $SubmitButton.Size = New-Object System.Drawing.Size(150, 34)
        $SubmitButton.DialogResult = [System.Windows.Forms.DialogResult]::OK
        Set-UiButtonStyle -Button $SubmitButton -Primary $true
        $Dialog.Controls.Add($SubmitButton)
        $CancelButton = New-Object System.Windows.Forms.Button
        $CancelButton.Text = 'Cancel'
        $CancelButton.Location = New-Object System.Drawing.Point(475, 333)
        $CancelButton.Size = New-Object System.Drawing.Size(150, 34)
        $CancelButton.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        Set-UiButtonStyle -Button $CancelButton
        $Dialog.Controls.Add($CancelButton)
        $Dialog.AcceptButton = $SubmitButton
        $Dialog.CancelButton = $CancelButton
        if ($Script:DarkMode) { Set-UiTheme -Control $Dialog -Dark $true }
        while ($true)
        {
            if ($Dialog.ShowDialog($Script:MainForm) -ne [System.Windows.Forms.DialogResult]::OK) { return }
            try
            {
                $Upns = @(ConvertTo-EligibleMemberUPNs -Text $MembersBox.Text)
                if ($Upns.Count -eq 0) { throw 'Enter at least one user UPN.' }
                if (-not ($ActiveBox.Checked -or $EligibleBox.Checked -or $DirectBox.Checked)) { throw 'Select at least one removal category.' }
                break
            }
            catch { Show-Message -Message $_.Exception.Message -Title 'Invalid removal details' -Icon Error }
        }
        $Script:TabControl.Enabled = $false
        $ConnectionGroup.Enabled = $false
        $Script:AuditBrowseButton.Enabled = $false
        $Script:MainForm.UseWaitCursor = $true
        [System.Windows.Forms.Application]::DoEvents()
        try
        {
            Assert-GraphReady
            $Group = Get-ExistingPimGroup -GroupNameOrId $GroupNameOrId -AllowNonRoleAssignable
            $Scopes = @()
            if ($ActiveBox.Checked) { $Scopes += $Script:AssignmentWriteScope }
            if ($DirectBox.Checked -and $Group.isAssignableToRole -eq $true) { $Scopes += $Script:RoleManagementWriteScope }
            if ($Scopes.Count) { Request-MemberRemovalScopes -RequiredScopes $Scopes }
            $Users = @()
            foreach ($Upn in $Upns)
            {
                $User = Get-EntraUserByUpn -UserPrincipalName $Upn
                if ($User.userPrincipalName -ne $Upn) { throw "Could not verify the resolved user for '$Upn'." }
                $Users += $User
            }
            $Plan = @(Get-MemberRemovalPlan -Group $Group -Users $Users -Eligible $EligibleBox.Checked -Active $ActiveBox.Checked -Direct $DirectBox.Checked)
            if ($Plan.Count -eq 0)
            {
                Show-Message -Message 'No matching direct memberships or PIM membership schedules were found for the selected categories. Indirect or nested access is not evaluated.' -Title 'No matching removals'
                return
            }
            $Lines = @($Plan | ForEach-Object { "$($_.UserPrincipalName) [$($_.UserId)] - $($_.Category): $($_.Detail)" })
            $Categories = @()
            if ($ActiveBox.Checked) { $Categories += 'PIM active' }
            if ($EligibleBox.Checked) { $Categories += 'PIM eligible' }
            if ($DirectBox.Checked) { $Categories += 'Group membership' }
            $Summary = "Group: $($Group.displayName) [$($Group.id)]`r`nRequested users: $($Upns -join ', ')`r`nSelected categories: $($Categories -join ', ')`r`n`r`nMatching operations:`r`n$($Lines -join "`r`n")`r`n`r`nOnly the matching operations listed above will be submitted. PIM schedules may include future assignments. Removing an active PIM assignment or direct group membership can affect the same access. Removing eligibility may not end an existing activation; users may retain access through other paths. PIM requests can take time to provision. Continue?"
            $Review = New-Object System.Windows.Forms.Form
            try
            {
                $Review.Text = 'Confirm member removals'
                $Review.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
                $Review.Size = New-Object System.Drawing.Size(760, 500)
                $Review.Font = $Script:MainForm.Font
                $Details = Add-UiTextBox -Parent $Review -X 15 -Y 15 -Width 710 -Height 390 -Multiline $true
                $Details.ReadOnly = $true
                $Details.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
                $Details.Anchor = 'Top, Bottom, Left, Right'
                $Details.Text = $Summary
                $Review.Add_Shown({ $Details.Select(0, 0) }.GetNewClosure())
                $Confirm = New-Object System.Windows.Forms.Button
                $Confirm.Text = 'Remove selected access'
                $Confirm.Location = New-Object System.Drawing.Point(410, 415)
                $Confirm.Size = New-Object System.Drawing.Size(190, 34)
                $Confirm.Anchor = 'Bottom, Right'
                $Confirm.DialogResult = [System.Windows.Forms.DialogResult]::Yes
                Set-UiButtonStyle -Button $Confirm -Primary $true
                $Review.Controls.Add($Confirm)
                $Cancel = New-Object System.Windows.Forms.Button
                $Cancel.Text = 'Cancel'
                $Cancel.Location = New-Object System.Drawing.Point(610, 415)
                $Cancel.Size = New-Object System.Drawing.Size(115, 34)
                $Cancel.Anchor = 'Bottom, Right'
                $Cancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
                Set-UiButtonStyle -Button $Cancel
                $Review.Controls.Add($Cancel)
                $Review.CancelButton = $Cancel
                if ($Script:DarkMode) { Set-UiTheme -Control $Review -Dark $true }
                if ($Review.ShowDialog($Script:MainForm) -ne [System.Windows.Forms.DialogResult]::Yes) { return }
            }
            finally { $Review.Dispose() }
            $Script:ReportGroupBox.Text = $Group.id
            $Script:AssignmentReportSnapshots = @{}
            $Script:ReportRows = @()
            $Script:ReportMode = $null
            $Script:ReportGrid.Rows.Clear()
            $Script:ReportExportButton.Enabled = $false
            $Script:ReportStatus.Text = 'Assignments may have changed; run a new report.'
            $Outcome = Invoke-MemberRemovalBatch -GroupId $Group.id -Plan $Plan
            if ($Outcome.Failed)
            {
                $Details = "Accepted: $(if ($Outcome.Accepted.Count) { $Outcome.Accepted -join '; ' } else { 'none' }).`r`nFailed or uncertain: $($Outcome.Failed).`r`nNot attempted: $(if ($Outcome.Remaining.Count) { $Outcome.Remaining -join '; ' } else { 'none' }).`r`n`r`n$($Outcome.ErrorMessage)`r`n`r`nA request may have succeeded before the error. Check Entra PIM and group membership before retrying."
                Write-UiLog "Member removal batch stopped for group $($Group.id): $Details"
                Show-Message -Message $Details -Title 'Member removals incomplete' -Icon Error
                return
            }
            Show-Message -Message "Removal requests submitted:`r`n$($Outcome.Accepted -join "`r`n")`r`n`r`nVerify PIM request statuses and group membership in Entra; accepted requests do not guarantee completed removal."
        }
        finally
        {
            $Script:TabControl.Enabled = $true
            $ConnectionGroup.Enabled = $true
            $Script:AuditBrowseButton.Enabled = $true
            $Script:MainForm.UseWaitCursor = $false
            Update-PermissionAuditExportState
        }
    }
    finally { $Dialog.Dispose() }
}

# ======================================================================
# ^^^^^ Existing Group Member Removal ^^^^^
# ======================================================================


# ======================================================================
# MARK: Single Group Workflow and Form Configuration
# ======================================================================
 
function Invoke-CreateGroupWorkflow
{
    param([Parameter(Mandatory = $true)][System.Object]$Configuration)
 
    Assert-GraphReady
    $Group = New-EntraGroup -Configuration $Configuration
    $Result = [PSCustomObject]@{
        GroupName = $Configuration.GroupName
        GroupId   = $Group.id
        Status    = 'Created'
        Details   = "Group created. MailNickname: $($Configuration.MailNickname)"
    }
 
    try
    {
        Write-UiLog -Message "Group created: '$($Configuration.GroupName)' [$($Group.id)], type $($Configuration.GroupType)." -Required
    }
    catch
    {
        $Result.Status = 'Group created; audit logging failed'
        $Result.Details += " $($_.Exception.Message) Review this group before retrying."
        return $Result
    }
 
    if ($Configuration.GroupType -eq 'PIMRoleAssignable')
    {
        try
        {
            $PropagationDelaySeconds = 10
            Write-UiLog "Waiting $PropagationDelaySeconds seconds for Microsoft Entra propagation before configuring PIM for '$($Configuration.GroupName)' [$($Group.id)]."
            Start-Sleep -Seconds $PropagationDelaySeconds
            Set-PimMemberSettings -GroupId $Group.id -Configuration $Configuration
            $Result.Details += ' PIM Member settings configured and verified.'
 
            foreach ($Upn in $Configuration.EligibleMemberUPNs)
            {
                Add-PimEligibleMember -GroupId $Group.id -UserPrincipalName $Upn -Configuration $Configuration
                $Result.Details += " Eligible member added: $Upn."
            }
            Write-UiLog -Message "PIM setup completed and verified for '$($Configuration.GroupName)' [$($Group.id)]." -Required
        }
        catch
        {
            $Result.Status = 'Group created; PIM setup failed'
            $Result.Details += " PIM setup error: $($_.Exception.Message) Settings or eligible assignments may be partially applied; inspect before retrying."
            Write-UiLog "ERROR for '$($Configuration.GroupName)': $($_.Exception.Message)"
        }
    }
    elseif ($Configuration.IsDynamic)
    {
        $Result.Details += " Dynamic $($Configuration.MembershipType.ToLowerInvariant()) membership rule submitted to Entra."
    }
 
    return $Result
}


function Get-GroupTypeName
{
    param([Parameter(Mandatory = $true)][System.Int32]$Index)
 
    switch ($Index)
    {
        0 { return 'PIMRoleAssignable' }
        1 { return 'SecurityAssigned' }
        2 { return 'SecurityDynamic' }
        3 { return 'Microsoft365Assigned' }
        4 { return 'Microsoft365Dynamic' }
        default { throw 'Select a supported group type.' }
    }
}


function Update-GroupTypeVisibility
{
    if ($null -eq $Script:GroupTypeBox -or $Script:GroupTypeBox.SelectedIndex -lt 0)
    {
        return
    }
 
    $GroupType = Get-GroupTypeName -Index $Script:GroupTypeBox.SelectedIndex
    $IsDynamic = $GroupType -in @('SecurityDynamic', 'Microsoft365Dynamic')
    $IsPim = $GroupType -eq 'PIMRoleAssignable'
    $Script:MembershipTypeLabel.Visible = $IsDynamic
    $Script:MembershipTypeBox.Visible = $IsDynamic
    $Script:MembershipRuleLabel.Visible = $IsDynamic
    $Script:MembershipRuleBox.Visible = $IsDynamic
    $Script:PimGroupBox.Visible = $IsPim
    $Script:EligibleMembersLabel.Visible = $IsPim
    $Script:EligibleMembersBox.Visible = $IsPim
    $Script:ExistingGroupIdLabel.Visible = $IsPim
    $Script:ExistingGroupIdBox.Visible = $IsPim
    $Script:ApplyExistingButton.Visible = $IsPim
    $Script:ExistingGroupHint.Visible = $IsPim
}


function Invoke-GroupTypeChanged
{
    $NewIndex = $Script:GroupTypeBox.SelectedIndex
    if ($NewIndex -lt 0)
    {
        return
    }
 
    $PreviousType = Get-GroupTypeName -Index $Script:PreviousGroupTypeIndex
    $NewType = Get-GroupTypeName -Index $NewIndex
    $PimPrefix = '*DO NOT ADD TO THIS GROUP* Add from PIM Assignments portal'
    if ($PreviousType -eq 'PIMRoleAssignable' -and $NewType -ne 'PIMRoleAssignable')
    {
        if ($Script:DescriptionBox.Text -eq $PimPrefix)
        {
            $Script:DescriptionBox.Clear()
        }
        elseif ($Script:DescriptionBox.Text.StartsWith("$PimPrefix | ", [System.StringComparison]::OrdinalIgnoreCase))
        {
            $Script:DescriptionBox.Text = $Script:DescriptionBox.Text.Substring($PimPrefix.Length + 3)
        }
    }
    elseif ($PreviousType -ne 'PIMRoleAssignable' -and $NewType -eq 'PIMRoleAssignable')
    {
        $Script:DescriptionBox.Text = Get-DescriptionForGroupType -GroupType $NewType -Description $Script:DescriptionBox.Text
    }
 
    $Script:PreviousGroupTypeIndex = $NewIndex
    Update-GroupTypeVisibility
}


function Get-SingleGroupConfiguration
{
    param([switch]$PolicyOnly)
 
    $GroupType = Get-GroupTypeName -Index $Script:GroupTypeBox.SelectedIndex
    $Row = [PSCustomObject]@{
        GroupName = $Script:GroupNameBox.Text
        Description = $Script:DescriptionBox.Text
        MailNickname = $Script:MailNicknameBox.Text
        GroupType = $GroupType
        MembershipType = [System.String]$Script:MembershipTypeBox.SelectedItem
        MembershipRule = $Script:MembershipRuleBox.Text
        ActivationMaxHours = [System.String]$Script:ActivationHoursBox.Value
        RequireMFAOnActivation = $Script:RequireMfaActivationBox.Checked.ToString()
        RequireMFAOnActiveAssignment = $Script:RequireMfaActiveBox.Checked.ToString()
        RequireJustificationOnActiveAssignment = $Script:RequireJustificationActiveBox.Checked.ToString()
        AllowPermanentEligibleAssignments = $Script:AllowPermanentEligibleBox.Checked.ToString()
        EligibleAssignmentDays = [System.String]$Script:EligibilityDaysBox.Value
        AllowPermanentActiveAssignments = $Script:AllowPermanentActiveBox.Checked.ToString()
        ActiveAssignmentDays = $Script:ActiveAssignmentDaysBox.Text
        EligibleMemberUPNs = $Script:EligibleMembersBox.Text
    }
 
    if ($PolicyOnly)
    {
        $Row.GroupName = 'existing-group'
        $Row.MailNickname = 'existing-group'
        $Row.EligibleMemberUPNs = ''
    }
    return ConvertTo-GroupConfiguration -Row $Row
}
 
# ======================================================================
# ^^^^^ Single Group Workflow and Form Configuration ^^^^^
# ======================================================================


# ======================================================================
# MARK: Bulk Templates, Import, and Creation
# ======================================================================
 
function Import-BulkFile
{
    param([Parameter(Mandatory = $true)][System.String]$Path)
 
    $Extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($Extension -eq '.csv')
    {
        $Rows = @(Import-Csv -LiteralPath $Path -ErrorAction Stop)
    }
    elseif ($Extension -eq '.xlsx')
    {
        if (-not (Get-Module -ListAvailable -Name ImportExcel))
        {
            throw 'ImportExcel is required for XLSX files. Install it with: Install-Module ImportExcel -Scope CurrentUser'
        }
 
        Import-Module ImportExcel -ErrorAction Stop
        $Rows = @(Import-Excel -Path $Path -ErrorAction Stop)
    }
    else
    {
        throw 'Choose a .csv or .xlsx file.'
    }
 
    if ($Rows.Count -eq 0)
    {
        throw 'The selected file has no data rows.'
    }
 
    $NormalizedRows = [System.Collections.Generic.List[System.Object]]::new()
    $Errors = [System.Collections.Generic.List[System.String]]::new()
    $Index = 0
    foreach ($Row in $Rows)
    {
        $Index++
        $GroupName = Get-RowValue -Row $Row -Name 'GroupName'
        if ([System.String]::IsNullOrWhiteSpace([System.String]$GroupName))
        {
            $HasContent = @($Script:TemplateColumns | Where-Object {
                -not [System.String]::IsNullOrWhiteSpace([System.String](Get-RowValue -Row $Row -Name $_))
            }).Count -gt 0
            if (-not $HasContent)
            {
                continue
            }
        }
 
        try
        {
            $NormalizedRows.Add((ConvertTo-GroupConfiguration -Row $Row))
        }
        catch
        {
            $Errors.Add("Row $Index : $($_.Exception.Message)")
        }
    }
 
    if ($Errors.Count -gt 0)
    {
        throw "Bulk file validation failed. No groups were created.`r`n`r`n$($Errors -join "`r`n")"
    }
 
    if ($NormalizedRows.Count -eq 0)
    {
        throw 'No complete group rows were found in the selected file.'
    }
 
    return $NormalizedRows.ToArray()
}


function Set-BulkGrid
{
    param([Parameter(Mandatory = $true)][System.Object[]]$Configurations)
 
    $Table = New-Object System.Data.DataTable
    foreach ($ColumnName in @(
        'GroupName'
        'GroupType'
        'MembershipType'
        'ActivationMaxHours'
        'RequireMFAOnActivation'
        'EligibleAssignmentDays'
        'AllowPermanentEligibleAssignments'
        'RequireMFAOnActiveAssignment'
        'RequireJustificationOnActiveAssignment'
        'AllowPermanentActiveAssignments'
        'EligibleMemberUPNs'
    ))
    {
        [void]$Table.Columns.Add($ColumnName)
    }
 
    foreach ($Configuration in $Configurations)
    {
        $Row = $Table.NewRow()
        $Row['GroupName'] = $Configuration.GroupName
        $Row['GroupType'] = $Configuration.GroupType
        $Row['MembershipType'] = if ($Configuration.IsDynamic) { $Configuration.MembershipType } else { 'Assigned' }
        $Row['ActivationMaxHours'] = if ($Configuration.GroupType -eq 'PIMRoleAssignable') { $Configuration.ActivationMaxHours } else { '' }
        $Row['RequireMFAOnActivation'] = if ($Configuration.GroupType -eq 'PIMRoleAssignable') { $Configuration.RequireMFAOnActivation } else { '' }
        $Row['EligibleAssignmentDays'] = if ($Configuration.GroupType -eq 'PIMRoleAssignable' -and -not $Configuration.AllowPermanentEligibleAssignments) { $Configuration.EligibleAssignmentDays } else { '' }
        $Row['AllowPermanentEligibleAssignments'] = if ($Configuration.GroupType -eq 'PIMRoleAssignable') { $Configuration.AllowPermanentEligibleAssignments } else { '' }
        $Row['RequireMFAOnActiveAssignment'] = if ($Configuration.GroupType -eq 'PIMRoleAssignable') { $Configuration.RequireMFAOnActiveAssignment } else { '' }
        $Row['RequireJustificationOnActiveAssignment'] = if ($Configuration.GroupType -eq 'PIMRoleAssignable') { $Configuration.RequireJustificationOnActiveAssignment } else { '' }
        $Row['AllowPermanentActiveAssignments'] = if ($Configuration.GroupType -eq 'PIMRoleAssignable') { $Configuration.AllowPermanentActiveAssignments } else { '' }
        $Row['EligibleMemberUPNs'] = $Configuration.EligibleMemberUPNs -join '; '
        $Table.Rows.Add($Row)
    }
 
    $Script:BulkGrid.DataSource = $Table
    $Script:BulkCreateButton.Enabled = $true
}


function New-TemplateFile
{
    $Dialog = New-Object System.Windows.Forms.SaveFileDialog
    $Dialog.Title = 'Create bulk group template'
    $Dialog.Filter = 'CSV template (*.csv)|*.csv|Excel workbook (*.xlsx)|*.xlsx'
    $Dialog.FileName = 'PIM-Group-Creation-Template'
    $Dialog.DefaultExt = 'csv'
    $Dialog.AddExtension = $true
    $Dialog.OverwritePrompt = $true
 
    if ($Dialog.ShowDialog($Script:MainForm) -ne [System.Windows.Forms.DialogResult]::OK)
    {
        return
    }
 
    $Extension = [System.IO.Path]::GetExtension($Dialog.FileName).ToLowerInvariant()
    if ($Extension -eq '.csv')
    {
        $Header = [ordered]@{}
        foreach ($ColumnName in $Script:TemplateColumns)
        {
            $Header[$ColumnName] = ''
        }
        [PSCustomObject]$Header | Export-Csv -LiteralPath $Dialog.FileName -Encoding UTF8
    }
    elseif ($Extension -eq '.xlsx')
    {
        if (-not (Get-Module -ListAvailable -Name ImportExcel))
        {
            Show-Message -Message 'The ImportExcel module is required for XLSX templates. Install it with: Install-Module ImportExcel -Scope CurrentUser' -Icon Warning
            return
        }
 
        Import-Module ImportExcel -ErrorAction Stop
        $Template = [ordered]@{}
        foreach ($ColumnName in $Script:TemplateColumns)
        {
            $Template[$ColumnName] = ''
        }
        $Template.GroupName = '__REPLACE_ME__'
        $Template.GroupType = 'PIMRoleAssignable'
        $Template.MembershipType = 'User'
        $Template.ActivationMaxHours = 8
        $Template.RequireMFAOnActivation = $true
        $Template.RequireMFAOnActiveAssignment = $true
        $Template.RequireJustificationOnActiveAssignment = $true
        $Template.AllowPermanentEligibleAssignments = $false
        $Template.EligibleAssignmentDays = 365
        $Template.AllowPermanentActiveAssignments = $false
        [PSCustomObject]$Template | Export-Excel -Path $Dialog.FileName -WorksheetName 'Groups' -AutoSize -TableName 'PIMGroupTemplate' -TableStyle Light20
    }
    else
    {
        throw 'Choose a .csv or .xlsx template file.'
    }
 
    Write-UiLog "Created bulk template: $($Dialog.FileName)"
    Show-Message -Message "Template created:`r`n$($Dialog.FileName)`r`n`r`nFor each row, use GroupType values: $($Script:GroupTypeOptions -join ', '). The XLSX placeholder row must be replaced or removed."
}


function Select-BulkFile
{
    $Dialog = New-Object System.Windows.Forms.OpenFileDialog
    $Dialog.Title = 'Select a bulk group file'
    $Dialog.Filter = 'CSV or Excel (*.csv;*.xlsx)|*.csv;*.xlsx|CSV (*.csv)|*.csv|Excel (*.xlsx)|*.xlsx'
    $Dialog.Multiselect = $false
 
    if ($Dialog.ShowDialog($Script:MainForm) -ne [System.Windows.Forms.DialogResult]::OK)
    {
        return
    }
 
    try
    {
        $Configurations = @(Import-BulkFile -Path $Dialog.FileName)
        $Script:BulkPath = $Dialog.FileName
        $Script:BulkRows = $Configurations
        $Script:BulkPathBox.Text = $Dialog.FileName
        Set-BulkGrid -Configurations $Configurations
        Write-UiLog "Validated $($Configurations.Count) bulk row(s) from $($Dialog.FileName)."
    }
    catch
    {
        $Script:BulkRows = @()
        $Script:BulkPath = ''
        $Script:BulkPathBox.Clear()
        $Script:BulkGrid.DataSource = $null
        $Script:BulkCreateButton.Enabled = $false
        Show-Message -Message $_.Exception.Message -Title 'Bulk file validation' -Icon Error
        Write-UiLog "Bulk import failed: $($_.Exception.Message)"
    }
}


function Export-BulkResults
{
    param([Parameter(Mandatory = $true)][System.Object[]]$Results)
 
    $OutputDirectory = if (-not [System.String]::IsNullOrWhiteSpace($Script:BulkPath)) {
        Split-Path -Parent $Script:BulkPath
    }
    else {
        Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'PIM-Group-Manager'
    }
    if (-not (Test-Path -LiteralPath $OutputDirectory))
    {
        New-Item -Path $OutputDirectory -ItemType Directory -Force | Out-Null
    }
 
    $OutputPath = Join-Path $OutputDirectory ("PIM-Group-Creation-Results-{0}.csv" -f (Get-Date -Format 'yyyy-MM-dd_HHmmss'))
    $Results | Export-Csv -LiteralPath $OutputPath -Encoding UTF8
    return $OutputPath
}


function Invoke-BulkCreate
{
    if ($Script:BulkRows.Count -eq 0)
    {
        Show-Message -Message 'Import and validate a CSV or XLSX file first.' -Icon Warning
        return
    }
 
    try
    {
        Assert-GraphReady
    }
    catch
    {
        Show-Message -Message $_.Exception.Message -Icon Warning
        return
    }
 
    $PimCount = @($Script:BulkRows | Where-Object GroupType -eq 'PIMRoleAssignable').Count
    $Prompt = "Create $($Script:BulkRows.Count) group(s), including $PimCount role-assignable PIM group(s)?`r`n`r`nFor PIM groups, this applies Member policy settings and optional eligible-member assignments."
    if ([System.Windows.Forms.MessageBox]::Show(
        $Script:MainForm,
        $Prompt,
        'Confirm bulk group creation',
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Warning
    ) -ne [System.Windows.Forms.DialogResult]::Yes)
    {
        return
    }
 
    $Script:AssignmentReportSnapshots = @{}
    $Results = [System.Collections.Generic.List[System.Object]]::new()
    $Script:BulkCreateButton.Enabled = $false
    $Script:TabControl.Enabled = $false
    $Script:AuditBrowseButton.Enabled = $false
    $Script:MainForm.UseWaitCursor = $true
    try
    {
        $Index = 0
        foreach ($Configuration in $Script:BulkRows)
        {
            $Index++
            [System.Windows.Forms.Application]::DoEvents()
            Write-UiLog "Creating $Index of $($Script:BulkRows.Count): $($Configuration.GroupName)"
            try
            {
                $Result = Invoke-CreateGroupWorkflow -Configuration $Configuration
                Write-UiLog "$($Result.Status): $($Result.GroupName) [$($Result.GroupId)] $($Result.Details)"
                if ($Script:AuditFailure -and $Result.Status -eq 'Created')
                {
                    $Result.Status = 'Group created; audit logging failed'
                    $Result.Details += " $($Script:AuditFailure)"
                }
                $Results.Add($Result)
            }
            catch
            {
                $Results.Add([PSCustomObject]@{
                    GroupName = $Configuration.GroupName
                    GroupId   = ''
                    Status    = 'Failed'
                    Details   = $_.Exception.Message
                })
                Write-UiLog "ERROR creating '$($Configuration.GroupName)': $($_.Exception.Message)"
            }
        }
 
        $ResultsPath = Export-BulkResults -Results $Results.ToArray()
        Write-UiLog "Bulk processing finished. Results: $ResultsPath"
        $FailedCount = @($Results | Where-Object Status -ne 'Created').Count
        $AuditWarning = if ($Script:AuditFailure) { "`r`n`r`nWARNING: $($Script:AuditFailure)" } else { '' }
        Show-Message -Message "Bulk processing finished.`r`nCreated: $($Results.Count - $FailedCount)`r`nFailed or partially configured: $FailedCount`r`n`r`nResults: $ResultsPath$AuditWarning"
    }
    finally
    {
        $Script:TabControl.Enabled = $true
        $Script:AuditBrowseButton.Enabled = $true
        $Script:BulkCreateButton.Enabled = ($Script:BulkRows.Count -gt 0)
        $Script:MainForm.UseWaitCursor = $false
        Update-PermissionAuditExportState
    }
}
 
# ======================================================================
# ^^^^^ Bulk Templates, Import, and Creation ^^^^^
# ======================================================================


# ======================================================================
# MARK: GUI Window Helpers
# ======================================================================

function Show-HelpWindow
{
    if ($Script:HelpWindow -and -not $Script:HelpWindow.IsDisposed)
    {
        if ($Script:HelpWindow.WindowState -eq [System.Windows.Forms.FormWindowState]::Minimized)
        {
            $Script:HelpWindow.WindowState = [System.Windows.Forms.FormWindowState]::Normal
        }
        $Script:HelpWindow.Activate()
        return
    }

    $HelpWindow = New-Object System.Windows.Forms.Form
    $HelpWindow.Text = 'PIM Group Manager - How to use'
    $HelpWindow.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $HelpWindow.Size = New-Object System.Drawing.Size(950, 760)
    $HelpWindow.MinimumSize = New-Object System.Drawing.Size(700, 500)
    $HelpWindow.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $HelpWindow.BackColor = [System.Drawing.Color]::White
    $HelpWindow.ShowInTaskbar = $false

    $HelpTextBox = New-Object System.Windows.Forms.TextBox
    $HelpTextBox.Multiline = $true
    $HelpTextBox.ReadOnly = $true
    $HelpTextBox.WordWrap = $true
    $HelpTextBox.Font = New-Object System.Drawing.Font('Segoe UI', 10)
    $HelpTextBox.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    $HelpTextBox.Location = New-Object System.Drawing.Point(16, 16)
    $HelpTextBox.Size = New-Object System.Drawing.Size(900, 690)
    $HelpTextBox.Anchor = 'Top, Bottom, Left, Right'
    $HelpTextBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $HelpTextBox.BackColor = [System.Drawing.Color]::White
    $HelpTextBox.Text = $Script:HelpContent
    $HelpWindow.Controls.Add($HelpTextBox)
    $HelpWindow.Add_Shown({ $HelpTextBox.Select(0, 0) }.GetNewClosure())
    if ($Script:DarkMode) { Set-UiTheme -Control $HelpWindow -Dark $true }
    $HelpWindow.Add_FormClosed({ $Script:HelpWindow = $null })
    $Script:HelpWindow = $HelpWindow
    $HelpWindow.Show($Script:MainForm) | Out-Null
}

# ======================================================================
# ^^^^^ GUI Window Helpers ^^^^^
# ======================================================================


# ======================================================================
# MARK: GUI Control Helpers
# ======================================================================
 
function Add-UiLabel
{
    param
    (
        [System.Windows.Forms.Control]$Parent,
        [System.String]$Text,
        [System.Int32]$X,
        [System.Int32]$Y,
        [System.Int32]$Width = 190,
        [System.Int32]$Height = 24
    )
 
    $Label = New-Object System.Windows.Forms.Label
    $Label.Text = $Text
    $Label.Location = New-Object System.Drawing.Point($X, $Y)
    $Label.Size = New-Object System.Drawing.Size($Width, $Height)
    $Label.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $Parent.Controls.Add($Label)
    return $Label
}


function Add-UiTextBox
{
    param
    (
        [System.Windows.Forms.Control]$Parent,
        [System.Int32]$X,
        [System.Int32]$Y,
        [System.Int32]$Width = 540,
        [System.Int32]$Height = 24,
        [System.Boolean]$Multiline = $false
    )
 
    $TextBox = New-Object System.Windows.Forms.TextBox
    $TextBox.Location = New-Object System.Drawing.Point($X, $Y)
    $TextBox.Size = New-Object System.Drawing.Size($Width, $Height)
    $TextBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $TextBox.Multiline = $Multiline
    if ($Multiline)
    {
        $TextBox.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
        $TextBox.AcceptsReturn = $true
    }
    $Parent.Controls.Add($TextBox)
    return $TextBox
}


function Update-PermissionAuditUrlLayout
{
    $ScrollPosition = New-Object System.Drawing.Point(
        (-$Script:PermissionAuditHeader.AutoScrollPosition.X), (-$Script:PermissionAuditHeader.AutoScrollPosition.Y))
    $Script:PermissionAuditHeader.SuspendLayout()
    try
    {
        $Script:PermissionAuditHeader.AutoScrollPosition = New-Object System.Drawing.Point(0, 0)
        $Top = $Script:PermissionAuditServiceList.Bottom + 8
        foreach ($Row in $Script:PermissionAuditUrlRows)
        {
            $Selected = $Row.CheckBox.Checked
            $Row.Label.Visible = $Selected
            $Row.TextBox.Visible = $Selected
            if ($Selected)
            {
                $Row.Label.Top = $Top + 2
                $Row.TextBox.Top = $Top
                $Top += 32
            }
        }
        $Script:PermissionAuditHint.Top = $Top + 2
        $Height = $Script:PermissionAuditHint.Bottom + 8
        $Script:PermissionAuditHeader.AutoScrollMinSize = New-Object System.Drawing.Size($Script:PermissionAuditMinimumWidth, $Height)
        $Script:PermissionAuditLayout.RowStyles[0].Height = [Math]::Min($Height, [Math]::Max(90, $Script:PermissionAuditLayout.ClientSize.Height - 224))
    }
    finally
    {
        $Script:PermissionAuditHeader.ResumeLayout($true)
        $Script:PermissionAuditHeader.AutoScrollPosition = $ScrollPosition
    }
}


function Update-PermissionAuditServiceLayout
{
    $List = $Script:PermissionAuditServiceList
    $List.Width = [Math]::Max($Script:PermissionAuditMinimumWidth - 36, $Script:PermissionAuditHeader.ClientSize.Width - 36)
    $ColumnWidth = [int][Math]::Floor(($List.ClientSize.Width - 12) / 3.0)
    foreach ($Box in $Script:PermissionAuditServiceBoxes)
    {
        $Row = $Box.Parent
        $Row.Left = 6 + [int]$Row.Name * $ColumnWidth
        $Row.Width = $ColumnWidth
        $Caption = $Row.Controls['ServiceCaption']
        $Caption.Width = $ColumnWidth - $Caption.Left
    }
}


function Add-UiCheckBox
{
    param
    (
        [System.Windows.Forms.Control]$Parent,
        [System.String]$Text,
        [System.Int32]$X,
        [System.Int32]$Y,
        [System.Boolean]$Checked = $false,
        [System.Int32]$Width = 400
    )
 
    $CheckBox = New-Object System.Windows.Forms.CheckBox
    $CheckBox.Text = $Text
    $CheckBox.Location = New-Object System.Drawing.Point($X, $Y)
    $CheckBox.Size = New-Object System.Drawing.Size($Width, 24)
    $CheckBox.Checked = $Checked
    $Parent.Controls.Add($CheckBox)
    return $CheckBox
}


function Add-UiNumeric
{
    param
    (
        [System.Windows.Forms.Control]$Parent,
        [System.Int32]$X,
        [System.Int32]$Y,
        [System.Int32]$Minimum,
        [System.Int32]$Maximum,
        [System.Int32]$Value
    )
 
    $Numeric = New-Object System.Windows.Forms.NumericUpDown
    $Numeric.Location = New-Object System.Drawing.Point($X, $Y)
    $Numeric.Size = New-Object System.Drawing.Size(90, 24)
    $Numeric.Minimum = $Minimum
    $Numeric.Maximum = $Maximum
    $Numeric.Value = $Value
    $Parent.Controls.Add($Numeric)
    return $Numeric
}


function Set-UiButtonStyle
{
    param
    (
        [System.Windows.Forms.Button]$Button,
        [System.Boolean]$Primary = $false,
        [System.Drawing.Color]$AccentColor = [System.Drawing.Color]::FromArgb(30, 94, 85),
        [System.Boolean]$Dark = $false
    )
 
    $PreviousHandler = $Button.PSObject.Properties['UiButtonStateHandler']
    if ($PreviousHandler) { $Button.Remove_EnabledChanged($PreviousHandler.Value) }
    $PreviousPaintHandler = $Button.PSObject.Properties['UiButtonDisabledPaintHandler']
    if ($PreviousPaintHandler)
    {
        $Button.Remove_Paint($PreviousPaintHandler.Value)
        $Button.PSObject.Properties.Remove('UiButtonDisabledPaintHandler')
    }
    $Button | Add-Member -NotePropertyName UiButtonPrimary -NotePropertyValue $Primary -Force
    $Button | Add-Member -NotePropertyName UiButtonAccent -NotePropertyValue $AccentColor -Force
    $Button.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $Button.UseVisualStyleBackColor = $false
    $Button.FlatAppearance.BorderSize = if ($Dark) { 1 } else { 2 }
    $StateHandler = [System.EventHandler]{
        param($Sender, $EventArgs)
        if ($Sender.Enabled)
        {
            if ($Dark)
            {
                $DarkAccent = if ($AccentColor.ToArgb() -eq [System.Drawing.Color]::DarkRed.ToArgb()) {
                    [System.Drawing.Color]::FromArgb(255, 190, 185)
                } elseif ($AccentColor.ToArgb() -eq [System.Drawing.Color]::DarkGreen.ToArgb()) {
                    [System.Drawing.Color]::FromArgb(174, 230, 190)
                } else { [System.Drawing.Color]::FromArgb(220, 220, 220) }
                $DarkBorder = if ($Primary) {
                    [System.Drawing.Color]::FromArgb(170, 205, 198)
                } elseif ($AccentColor.ToArgb() -eq [System.Drawing.Color]::DarkRed.ToArgb()) {
                    [System.Drawing.Color]::FromArgb(217, 152, 148)
                } elseif ($AccentColor.ToArgb() -eq [System.Drawing.Color]::DarkGreen.ToArgb()) {
                    [System.Drawing.Color]::FromArgb(160, 201, 170)
                } else { [System.Drawing.Color]::FromArgb(154, 166, 172) }
                $Sender.BackColor = if ($Primary) { [System.Drawing.Color]::FromArgb(30, 94, 85) } else { [System.Drawing.Color]::FromArgb(56, 56, 56) }
                $Sender.ForeColor = if ($Primary) { [System.Drawing.Color]::White } else { $DarkAccent }
                $Sender.FlatAppearance.BorderColor = $DarkBorder
                $Sender.FlatAppearance.MouseOverBackColor = if ($Primary) { [System.Drawing.Color]::FromArgb(25, 82, 74) } else { [System.Drawing.Color]::FromArgb(69, 69, 69) }
                $Sender.FlatAppearance.MouseDownBackColor = if ($Primary) { [System.Drawing.Color]::FromArgb(20, 70, 64) } else { [System.Drawing.Color]::FromArgb(81, 81, 81) }
            }
            else
            {
                $Sender.BackColor = if ($Primary) { $AccentColor } else { [System.Drawing.Color]::FromArgb(245, 245, 242) }
                $Sender.ForeColor = if ($Primary) { [System.Drawing.Color]::White } else { $AccentColor }
                $Sender.FlatAppearance.BorderColor = $AccentColor
                $Sender.FlatAppearance.MouseOverBackColor = if ($Primary) {
                    [System.Windows.Forms.ControlPaint]::Dark($AccentColor, 0.1)
                } else { [System.Drawing.Color]::FromArgb(231, 234, 229) }
                $Sender.FlatAppearance.MouseDownBackColor = if ($Primary) {
                    [System.Windows.Forms.ControlPaint]::Dark($AccentColor, 0.2)
                } else { [System.Drawing.Color]::FromArgb(215, 222, 215) }
            }
            $Sender.Cursor = [System.Windows.Forms.Cursors]::Hand
        }
        else
        {
            $Sender.BackColor = if ($Dark) { [System.Drawing.Color]::FromArgb(52, 52, 52) } else { [System.Drawing.Color]::FromArgb(227, 230, 234) }
            $Sender.ForeColor = if ($Dark) { [System.Drawing.Color]::FromArgb(168, 168, 168) } else { [System.Drawing.Color]::FromArgb(107, 114, 128) }
            $Sender.FlatAppearance.BorderColor = if ($Dark) { [System.Drawing.Color]::FromArgb(119, 119, 119) } else { [System.Drawing.Color]::FromArgb(196, 202, 210) }
            $Sender.FlatAppearance.MouseOverBackColor = $Sender.BackColor
            $Sender.FlatAppearance.MouseDownBackColor = $Sender.BackColor
            $Sender.Cursor = [System.Windows.Forms.Cursors]::Default
        }
    }.GetNewClosure()
    if ($Dark)
    {
        # Windows otherwise paints disabled button text using system colors.
        $PaintHandler = [System.Windows.Forms.PaintEventHandler]{
            param($Sender, $EventArgs)
            if ($Sender.Enabled -or $Sender.Width -lt 2 -or $Sender.Height -lt 2) { return }
            $EventArgs.Graphics.Clear($Sender.BackColor)
            $Pen = New-Object System.Drawing.Pen($Sender.FlatAppearance.BorderColor)
            try { $EventArgs.Graphics.DrawRectangle($Pen, 0, 0, ($Sender.Width - 1), ($Sender.Height - 1)) }
            finally { $Pen.Dispose() }
            [System.Windows.Forms.TextRenderer]::DrawText($EventArgs.Graphics, $Sender.Text, $Sender.Font,
                $Sender.ClientRectangle, $Sender.ForeColor,
                ([System.Windows.Forms.TextFormatFlags]::HorizontalCenter -bor [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor [System.Windows.Forms.TextFormatFlags]::SingleLine -bor [System.Windows.Forms.TextFormatFlags]::EndEllipsis))
        }
        $Button | Add-Member -NotePropertyName UiButtonDisabledPaintHandler -NotePropertyValue $PaintHandler -Force
        $Button.Add_Paint($PaintHandler)
    }
    $Button | Add-Member -NotePropertyName UiButtonStateHandler -NotePropertyValue $StateHandler -Force
    $Button.Add_EnabledChanged($StateHandler)
    $StateHandler.Invoke($Button, [System.EventArgs]::Empty)
    $Button.Invalidate()
}


function Set-UiStatusColor
{
    param([System.Windows.Forms.Control]$Control, [System.Drawing.Color]$Color)
    if ($Script:DarkMode)
    {
        if ($Control.PSObject.Properties['UiLightTheme']) { $Control.UiLightTheme.ForeColor = $Color }
        $DarkColor = if ($Color.ToArgb() -eq [System.Drawing.Color]::DarkRed.ToArgb()) {
            [System.Drawing.Color]::FromArgb(255, 190, 185)
        } elseif ($Color.ToArgb() -eq [System.Drawing.Color]::DarkOrange.ToArgb()) {
            [System.Drawing.Color]::FromArgb(255, 211, 146)
        } elseif ($Color.ToArgb() -eq [System.Drawing.Color]::DarkGreen.ToArgb()) {
            [System.Drawing.Color]::FromArgb(174, 230, 190)
        } else { [System.Drawing.Color]::FromArgb(238, 238, 238) }
        if ($Control.PSObject.Properties['UiDarkEnabledHandler'])
        {
            $Control.UiDarkForeColor = $DarkColor
            $Control.UiDarkEnabledHandler.Invoke($Control, [System.EventArgs]::Empty)
        }
        else { $Control.ForeColor = $DarkColor }
    }
    else { $Control.ForeColor = $Color }
}


function Update-UiTabBackground
{
    param([System.Windows.Forms.TabControl]$TabControl, [System.Windows.Forms.Panel]$Panel, [bool]$Dark)

    $BorderPanels = if ($TabControl.PSObject.Properties['UiDarkBorderPanels']) { @($TabControl.UiDarkBorderPanels) } else { @() }
    if (-not $Dark -or $TabControl.Width -le 0 -or $TabControl.Height -le 0)
    {
        $Panel.Visible = $false
        foreach ($BorderPanel in $BorderPanels) { $BorderPanel.Visible = $false }
        return
    }

    if ($BorderPanels.Count -eq 3)
    {
        $PageBounds = $TabControl.DisplayRectangle
        $BorderPanels[0].SetBounds($TabControl.Left, $TabControl.Top + $PageBounds.Top,
            $PageBounds.Left, $PageBounds.Height)
        $BorderPanels[1].SetBounds($TabControl.Left + $PageBounds.Right, $TabControl.Top + $PageBounds.Top,
            [Math]::Max(0, $TabControl.ClientSize.Width - $PageBounds.Right), $PageBounds.Height)
        $BorderPanels[2].SetBounds($TabControl.Left, $TabControl.Top + $PageBounds.Bottom,
            $TabControl.ClientSize.Width, [Math]::Max(0, $TabControl.ClientSize.Height - $PageBounds.Bottom))
        foreach ($BorderPanel in $BorderPanels)
        {
            $BorderPanel.BringToFront()
            $BorderPanel.Visible = $true
        }
    }

    $Right = 0
    for ($Index = 0; $Index -lt $TabControl.TabCount; $Index++)
    {
        $Bounds = $TabControl.GetTabRect($Index)
        if ($Bounds.Left -lt 0 -or $Bounds.Right -gt $TabControl.ClientSize.Width)
        {
            $Panel.Visible = $false
            return
        }
        $Right = [Math]::Max($Right, $Bounds.Right)
    }
    $Right += 2
    $ScrollWidth = 2 * [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth + 4
    if ($TabControl.TabCount -eq 0 -or $TabControl.ClientSize.Width - $Right -le $ScrollWidth)
    {
        $Panel.Visible = $false
        return
    }
    # Keep the overlay outside the tabs and page, and leave native overflow navigation unobstructed.
    $Panel.SetBounds($TabControl.Left + $Right, $TabControl.Top,
        $TabControl.ClientSize.Width - $Right, $TabControl.DisplayRectangle.Top)
    $Panel.BringToFront()
    $Panel.Visible = $true
}


function Set-UiTheme
{
    param([System.Windows.Forms.Control]$Control, [bool]$Dark, [bool]$Capture = $true)

    if ($Control -is [System.Windows.Forms.DateTimePicker]) { return }
    if ($Dark -and $Capture)
    {
        # Capture inherited colors before any parent control is recolored.
        $PendingControls = [System.Collections.Generic.Queue[System.Windows.Forms.Control]]::new()
        $PendingControls.Enqueue($Control)
        while ($PendingControls.Count -gt 0)
        {
            $Current = $PendingControls.Dequeue()
            if ($Current -is [System.Windows.Forms.DateTimePicker]) { continue }
            $State = @{
                BackColor = $Current.BackColor
                ForeColor = $Current.ForeColor
            }
            if ($Current -is [System.Windows.Forms.DataGridView])
            {
                $State.BackgroundColor = $Current.BackgroundColor
                $State.GridColor = $Current.GridColor
                $State.EnableHeadersVisualStyles = $Current.EnableHeadersVisualStyles
                $State.ColumnHeadersBorderStyle = $Current.ColumnHeadersBorderStyle
                $State.HeaderBorders = @(
                    $Current.AdvancedColumnHeadersBorderStyle.Left
                    $Current.AdvancedColumnHeadersBorderStyle.Right
                    $Current.AdvancedColumnHeadersBorderStyle.Top
                    $Current.AdvancedColumnHeadersBorderStyle.Bottom
                )
                $State.DefaultCellStyle = $Current.DefaultCellStyle.Clone()
                $State.AlternatingRowsDefaultCellStyle = $Current.AlternatingRowsDefaultCellStyle.Clone()
                $State.ColumnHeadersDefaultCellStyle = $Current.ColumnHeadersDefaultCellStyle.Clone()
            }
            if ($Current -is [System.Windows.Forms.CheckBox]) { $State.UseVisualStyleBackColor = $Current.UseVisualStyleBackColor }
            $Current | Add-Member -NotePropertyName UiLightTheme -NotePropertyValue $State -Force
            foreach ($Child in $Current.Controls) { $PendingControls.Enqueue($Child) }
        }
    }
    if ($Dark)
    {
        $State = $Control.UiLightTheme
        if ($Control -is [System.Windows.Forms.Button] -and $Control.PSObject.Properties['UiButtonPrimary'])
        {
            Set-UiButtonStyle -Button $Control -Primary $Control.UiButtonPrimary -AccentColor $Control.UiButtonAccent -Dark $true
        }
        else
        {
            $Control.BackColor = if ($Control -is [System.Windows.Forms.TextBoxBase] -or
                $Control -is [System.Windows.Forms.ComboBox] -or $Control -is [System.Windows.Forms.NumericUpDown]) {
                [System.Drawing.Color]::FromArgb(60, 60, 60)
            } elseif ($State.BackColor.ToArgb() -eq [System.Drawing.Color]::FromArgb(255, 242, 242).ToArgb()) {
                [System.Drawing.Color]::FromArgb(74, 40, 43)
            } else { [System.Drawing.Color]::FromArgb(32, 32, 32) }
            Set-UiStatusColor -Control $Control -Color $State.ForeColor
            if ($Control -is [System.Windows.Forms.Label] -or $Control -is [System.Windows.Forms.CheckBox] -or
                $Control -is [System.Windows.Forms.GroupBox] -or $Control -is [System.Windows.Forms.TextBoxBase] -or
                $Control -is [System.Windows.Forms.ComboBox] -or $Control -is [System.Windows.Forms.NumericUpDown])
            {
                if ($Control -is [System.Windows.Forms.CheckBox]) { $Control.UseVisualStyleBackColor = $false }
                $Control | Add-Member -NotePropertyName UiDarkBackColor -NotePropertyValue $Control.BackColor -Force
                $Control | Add-Member -NotePropertyName UiDarkForeColor -NotePropertyValue $Control.ForeColor -Force
                $EnabledHandler = [System.EventHandler]{
                    param($Sender, $EventArgs)
                    if ($Sender.Enabled)
                    {
                        $Sender.BackColor = $Sender.UiDarkBackColor
                        $Sender.ForeColor = $Sender.UiDarkForeColor
                    }
                    else
                    {
                        $Sender.BackColor = [System.Drawing.Color]::FromArgb(245, 245, 242)
                        $Sender.ForeColor = [System.Drawing.Color]::FromArgb(70, 70, 70)
                    }
                }
                $Control | Add-Member -NotePropertyName UiDarkEnabledHandler -NotePropertyValue $EnabledHandler -Force
                $Control.Add_EnabledChanged($EnabledHandler)
                $EnabledHandler.Invoke($Control, [System.EventArgs]::Empty)
            }
        }
        if ($Control -is [System.Windows.Forms.DataGridView])
        {
            $Control.BackgroundColor = [System.Drawing.Color]::FromArgb(32, 32, 32)
            $Control.GridColor = [System.Drawing.Color]::FromArgb(74, 74, 74)
            $Control.EnableHeadersVisualStyles = $false
            $Control.ColumnHeadersBorderStyle = [System.Windows.Forms.DataGridViewHeaderBorderStyle]::Single
            foreach ($Style in @($Control.DefaultCellStyle, $Control.AlternatingRowsDefaultCellStyle, $Control.ColumnHeadersDefaultCellStyle))
            {
                $Style.BackColor = [System.Drawing.Color]::FromArgb(41, 41, 41)
                $Style.ForeColor = [System.Drawing.Color]::FromArgb(238, 238, 238)
                $Style.SelectionBackColor = [System.Drawing.Color]::FromArgb(48, 75, 130)
                $Style.SelectionForeColor = [System.Drawing.Color]::White
            }
            $Control.AlternatingRowsDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(50, 50, 50)
            $Control.ColumnHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(41, 41, 41)
        }
        if ($Control -is [System.Windows.Forms.GroupBox] -and -not $Control.PSObject.Properties['UiDarkPaintHandler'])
        {
            $PaintHandler = [System.Windows.Forms.PaintEventHandler]{
                param($Sender, $EventArgs)
                if ($Sender.Width -lt 2 -or $Sender.Height -lt 2) { return }
                $EventArgs.Graphics.Clear($Sender.BackColor)
                $Top = [Math]::Min([int][Math]::Floor($Sender.Font.Height / 2), $Sender.Height - 2)
                $Pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(112, 112, 112))
                try { $EventArgs.Graphics.DrawRectangle($Pen, 0, $Top, ($Sender.Width - 1), ($Sender.Height - $Top - 2)) }
                finally { $Pen.Dispose() }
                [System.Windows.Forms.TextRenderer]::DrawText($EventArgs.Graphics, $Sender.Text, $Sender.Font,
                    (New-Object System.Drawing.Point(8, 0)), $Sender.ForeColor, $Sender.BackColor)
            }
            $Control | Add-Member -NotePropertyName UiDarkPaintHandler -NotePropertyValue $PaintHandler -Force
            $Control.Add_Paint($PaintHandler)
            $Control.Invalidate()
        }
    }
    elseif ($Control.PSObject.Properties['UiLightTheme'])
    {
        $State = $Control.UiLightTheme
        if ($Control.PSObject.Properties['UiDarkPaintHandler'])
        {
            $Control.Remove_Paint($Control.UiDarkPaintHandler)
            $Control.PSObject.Properties.Remove('UiDarkPaintHandler')
            $Control.Invalidate()
        }
        if ($Control.PSObject.Properties['UiDarkEnabledHandler'])
        {
            $Control.Remove_EnabledChanged($Control.UiDarkEnabledHandler)
            $Control.PSObject.Properties.Remove('UiDarkEnabledHandler')
        }
        $Control.BackColor = $State.BackColor
        $Control.ForeColor = $State.ForeColor
        if ($Control -is [System.Windows.Forms.CheckBox]) { $Control.UseVisualStyleBackColor = $State.UseVisualStyleBackColor }
        if ($Control -is [System.Windows.Forms.Button] -and $Control.PSObject.Properties['UiButtonPrimary'])
        {
            Set-UiButtonStyle -Button $Control -Primary $Control.UiButtonPrimary -AccentColor $Control.UiButtonAccent
        }
        if ($Control -is [System.Windows.Forms.DataGridView])
        {
            $Control.BackgroundColor = $State.BackgroundColor
            $Control.GridColor = $State.GridColor
            $Control.EnableHeadersVisualStyles = $State.EnableHeadersVisualStyles
            if ($State.ColumnHeadersBorderStyle -eq [System.Windows.Forms.DataGridViewHeaderBorderStyle]::Custom)
            {
                $Control.AdvancedColumnHeadersBorderStyle.Left = $State.HeaderBorders[0]
                $Control.AdvancedColumnHeadersBorderStyle.Right = $State.HeaderBorders[1]
                $Control.AdvancedColumnHeadersBorderStyle.Top = $State.HeaderBorders[2]
                $Control.AdvancedColumnHeadersBorderStyle.Bottom = $State.HeaderBorders[3]
            }
            else { $Control.ColumnHeadersBorderStyle = $State.ColumnHeadersBorderStyle }
            $Control.DefaultCellStyle = $State.DefaultCellStyle
            $Control.AlternatingRowsDefaultCellStyle = $State.AlternatingRowsDefaultCellStyle
            $Control.ColumnHeadersDefaultCellStyle = $State.ColumnHeadersDefaultCellStyle
        }
    }
    foreach ($Child in $Control.Controls) { Set-UiTheme -Control $Child -Dark $Dark -Capture $false }
    if ($Control -is [System.Windows.Forms.TabControl]) { $Control.Invalidate() }
}
 
# ======================================================================
# ^^^^^ GUI Control Helpers ^^^^^
# ======================================================================


# ================================================================================
# ^^^^^ Functions ^^^^^
# ================================================================================
################################################################################


################################################################################
# ================================================================================
# MARK: GUI Construction
# ================================================================================

# ======================================================================
# MARK: Main Window and Connection Controls
# ======================================================================

# ============================================================
# MARK: Main Window and Application Header
# ============================================================

$Script:MainForm = New-Object System.Windows.Forms.Form
$Script:MainForm.Text = 'Microsoft Entra PIM Group Manager'
$Script:MainForm.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
$Script:MainForm.TopMost = $true
$Script:MainForm.Size = New-Object System.Drawing.Size(1040, 970)
$Script:MainForm.MinimumSize = New-Object System.Drawing.Size(840, 800)
$Script:MainForm.Font = New-Object System.Drawing.Font('Segoe UI', 9)
$Script:MainForm.BackColor = [System.Drawing.Color]::FromArgb(242, 245, 250)
 
$HeaderPanel = New-Object System.Windows.Forms.Panel
$HeaderPanel.Location = New-Object System.Drawing.Point(0, 0)
$HeaderPanel.Size = New-Object System.Drawing.Size(1024, 60)
$HeaderPanel.Anchor = 'Top, Left, Right'
$HeaderPanel.BackColor = [System.Drawing.Color]::FromArgb(23, 38, 62)
$Script:MainForm.Controls.Add($HeaderPanel)
$HeaderTitle = Add-UiLabel -Parent $HeaderPanel -Text 'PIM Group Manager' -X 18 -Y 7 -Width 500 -Height 27
$HeaderTitle.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
$HeaderTitle.ForeColor = [System.Drawing.Color]::White
$HeaderSubtitle = Add-UiLabel -Parent $HeaderPanel -Text 'Microsoft Entra groups and privileged access' -X 20 -Y 34 -Width 500 -Height 18
$HeaderSubtitle.ForeColor = [System.Drawing.Color]::FromArgb(194, 208, 228)
$ThemeButton = New-Object System.Windows.Forms.Button
$ThemeButton.Text = 'Dark mode'
$ThemeButton.Location = New-Object System.Drawing.Point(735, 15)
$ThemeButton.Size = New-Object System.Drawing.Size(115, 30)
$ThemeButton.Anchor = 'Top, Right'
$HeaderPanel.Controls.Add($ThemeButton)
$HelpButton = New-Object System.Windows.Forms.Button
$HelpButton.Text = 'How to use'
$HelpButton.Location = New-Object System.Drawing.Point(860, 15)
$HelpButton.Size = New-Object System.Drawing.Size(145, 30)
$HelpButton.Anchor = 'Top, Right'
$HeaderPanel.Controls.Add($HelpButton)
 
# ============================================================
# ^^^^^ Main Window and Application Header ^^^^^
# ============================================================


# ============================================================
# MARK: Graph Connection Controls
# ============================================================

$ConnectionGroup = New-Object System.Windows.Forms.GroupBox
$ConnectionGroup.Text = 'Microsoft Graph connection'
$ConnectionGroup.Location = New-Object System.Drawing.Point(12, 68)
$ConnectionGroup.Size = New-Object System.Drawing.Size(1000, 66)
$ConnectionGroup.Anchor = 'Top, Left, Right'
$ConnectionGroup.BackColor = [System.Drawing.Color]::White
$Script:MainForm.Controls.Add($ConnectionGroup)
 
$Script:ConnectionStatusLabel = Add-UiLabel -Parent $ConnectionGroup -Text 'Not connected' -X 12 -Y 24 -Width 515 -Height 28
$Script:ConnectionStatusLabel.Anchor = 'Top, Left, Right'
$Script:ConnectionStatusLabel.AutoEllipsis = $true
$ConnectButton = New-Object System.Windows.Forms.Button
$ConnectButton.Text = 'Connect / Login'
$ConnectButton.Location = New-Object System.Drawing.Point(540, 22)
$ConnectButton.Size = New-Object System.Drawing.Size(112, 30)
$ConnectButton.Anchor = 'Top, Right'
$ConnectionGroup.Controls.Add($ConnectButton)
$CheckConnectionButton = New-Object System.Windows.Forms.Button
$CheckConnectionButton.Text = 'Check connection'
$CheckConnectionButton.Location = New-Object System.Drawing.Point(660, 22)
$CheckConnectionButton.Size = New-Object System.Drawing.Size(120, 30)
$CheckConnectionButton.Anchor = 'Top, Right'
$ConnectionGroup.Controls.Add($CheckConnectionButton)
$DisconnectButton = New-Object System.Windows.Forms.Button
$DisconnectButton.Text = 'Disconnect'
$DisconnectButton.Location = New-Object System.Drawing.Point(788, 22)
$DisconnectButton.Size = New-Object System.Drawing.Size(90, 30)
$DisconnectButton.Anchor = 'Top, Right'
$ConnectionGroup.Controls.Add($DisconnectButton)
$ConnectionDetailsButton = New-Object System.Windows.Forms.Button
$ConnectionDetailsButton.Text = 'Details'
$ConnectionDetailsButton.Location = New-Object System.Drawing.Point(886, 22)
$ConnectionDetailsButton.Size = New-Object System.Drawing.Size(102, 30)
$ConnectionDetailsButton.Anchor = 'Top, Right'
$ConnectionGroup.Controls.Add($ConnectionDetailsButton)
 
# ============================================================
# ^^^^^ Graph Connection Controls ^^^^^
# ============================================================


# ============================================================
# MARK: Tab Navigation and Drawing Callbacks
# ============================================================

$Script:TabControl = New-Object System.Windows.Forms.TabControl
$Script:TabControl.Location = New-Object System.Drawing.Point(12, 142)
$Script:TabControl.Size = New-Object System.Drawing.Size(1000, 538)
$Script:TabControl.Anchor = 'Top, Bottom, Left, Right'
$Script:TabControl.SizeMode = [System.Windows.Forms.TabSizeMode]::Fixed
$Script:TabControl.ItemSize = New-Object System.Drawing.Size(180, 40)
$Script:TabControl.DrawMode = [System.Windows.Forms.TabDrawMode]::OwnerDrawFixed
$Script:TabControl.Add_DrawItem({
    param($Sender, $EventArgs)
    $Selected = $EventArgs.Index -eq $Sender.SelectedIndex
    $Background = if ($Script:DarkMode -and $Selected) { [System.Drawing.Color]::FromArgb(48, 75, 130) }
        elseif ($Script:DarkMode) { [System.Drawing.Color]::FromArgb(48, 48, 48) }
        elseif ($Selected) { [System.Drawing.Color]::FromArgb(36, 92, 176) }
        else { [System.Drawing.Color]::FromArgb(231, 237, 246) }
    $Foreground = if ($Selected -or $Script:DarkMode) { [System.Drawing.Color]::White } else { [System.Drawing.Color]::FromArgb(37, 52, 74) }
    $Brush = New-Object System.Drawing.SolidBrush($Background)
    $Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    try
    {
        $PaintBounds = $EventArgs.Bounds
        if ($Script:DarkMode) { $PaintBounds.Inflate(2, 2) }
        $EventArgs.Graphics.FillRectangle($Brush, $PaintBounds)
        if ($Script:DarkMode -and $Selected)
        {
            $AccentBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(94, 206, 214))
            try { $EventArgs.Graphics.FillRectangle($AccentBrush, $EventArgs.Bounds.X, ($EventArgs.Bounds.Bottom - 2), $EventArgs.Bounds.Width, 2) }
            finally { $AccentBrush.Dispose() }
        }
        [System.Windows.Forms.TextRenderer]::DrawText($EventArgs.Graphics, $Sender.TabPages[$EventArgs.Index].Text,
            $Font, $EventArgs.Bounds, $Foreground,
            ([System.Windows.Forms.TextFormatFlags]::HorizontalCenter -bor [System.Windows.Forms.TextFormatFlags]::VerticalCenter))
        if ($Selected -and $Sender.ContainsFocus)
        {
            $FocusBounds = $EventArgs.Bounds
            $FocusBounds.Inflate(-3, -3)
            [System.Windows.Forms.ControlPaint]::DrawFocusRectangle($EventArgs.Graphics, $FocusBounds, $Foreground, $Background)
        }
    }
    finally
    {
        $Font.Dispose()
        $Brush.Dispose()
    }
})
$Script:TabControl.Add_SelectedIndexChanged({
    $Script:TabControl.Invalidate()
    Update-UiTabBackground -TabControl $Script:TabControl -Panel $TabBackgroundPanel -Dark $Script:DarkMode
    Update-PermissionAuditExportState
})
$Script:MainForm.Controls.Add($Script:TabControl)
$TabBackgroundPanel = New-Object System.Windows.Forms.Panel
$TabBackgroundPanel.BackColor = [System.Drawing.Color]::FromArgb(32, 32, 32)
$TabBackgroundPanel.Visible = $false
$Script:MainForm.Controls.Add($TabBackgroundPanel)
$TabBackgroundPanel.BringToFront()
$TabBorderPanels = @(
    (New-Object System.Windows.Forms.Panel),
    (New-Object System.Windows.Forms.Panel),
    (New-Object System.Windows.Forms.Panel)
)
foreach ($TabBorderPanel in $TabBorderPanels)
{
    $TabBorderPanel.BackColor = [System.Drawing.Color]::FromArgb(32, 32, 32)
    $TabBorderPanel.Visible = $false
    $Script:MainForm.Controls.Add($TabBorderPanel)
}
$Script:TabControl | Add-Member -NotePropertyName UiDarkBorderPanels -NotePropertyValue $TabBorderPanels
$Script:TabControl.Add_SizeChanged({
    Update-UiTabBackground -TabControl $Script:TabControl -Panel $TabBackgroundPanel -Dark $Script:DarkMode
})
 
# ============================================================
# ^^^^^ Tab Navigation and Drawing Callbacks ^^^^^
# ============================================================


# ======================================================================
# ^^^^^ Main Window and Connection Controls ^^^^^
# ======================================================================


# ======================================================================
# MARK: Create One Group Tab
# ======================================================================

# ============================================================
# MARK: Group Identity, Type, and Membership Controls
# ============================================================

$CreateTab = New-Object System.Windows.Forms.TabPage
$CreateTab.Text = 'Create One Group'
$CreateTab.BackColor = [System.Drawing.Color]::White
$CreateTab.AutoScroll = $true
$CreateTab.AutoScrollMinSize = New-Object System.Drawing.Size(960, 622)
$Script:TabControl.TabPages.Add($CreateTab)
 
[void](Add-UiLabel -Parent $CreateTab -Text 'Group name *' -X 18 -Y 16)
$Script:GroupNameBox = Add-UiTextBox -Parent $CreateTab -X 215 -Y 16 -Width 735
[void](Add-UiLabel -Parent $CreateTab -Text 'Description' -X 18 -Y 50)
$Script:DescriptionBox = Add-UiTextBox -Parent $CreateTab -X 215 -Y 50 -Width 735 -Height 44 -Multiline $true
$Script:DescriptionBox.Text = '*DO NOT ADD TO THIS GROUP* Add from PIM Assignments portal'
[void](Add-UiLabel -Parent $CreateTab -Text 'Mail nickname *' -X 18 -Y 105)
$Script:MailNicknameBox = Add-UiTextBox -Parent $CreateTab -X 215 -Y 105 -Width 350
$Script:GroupNameBox.Add_TextChanged({
    if ([System.String]::IsNullOrWhiteSpace($Script:MailNicknameBox.Text) -or $Script:MailNicknameBox.Tag -eq 'Auto')
    {
        try
        {
            $Script:MailNicknameBox.Text = Get-SafeMailNickname -DisplayName $Script:GroupNameBox.Text
            $Script:MailNicknameBox.Tag = 'Auto'
        }
        catch
        {
            $Script:MailNicknameBox.Clear()
        }
    }
})
$Script:MailNicknameBox.Add_TextChanged({
    if ($Script:MailNicknameBox.Focused) { $Script:MailNicknameBox.Tag = 'Manual' }
})
 
[void](Add-UiLabel -Parent $CreateTab -Text 'Group type' -X 18 -Y 142)
$Script:GroupTypeBox = New-Object System.Windows.Forms.ComboBox
$Script:GroupTypeBox.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$Script:GroupTypeBox.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$Script:GroupTypeBox.BackColor = [System.Drawing.Color]::FromArgb(231, 237, 246)
$Script:GroupTypeBox.Items.AddRange(@(
    'PIM-enabled security (role-assignable)'
    'Security group (assigned membership)'
    'Security group (dynamic membership)'
    'Microsoft 365 group (assigned membership)'
    'Microsoft 365 group (dynamic membership)'
))
$Script:GroupTypeBox.SelectedIndex = 0
$Script:GroupTypeBox.Location = New-Object System.Drawing.Point(215, 142)
$Script:GroupTypeBox.Size = New-Object System.Drawing.Size(420, 26)
$CreateTab.Controls.Add($Script:GroupTypeBox)
 
$Script:MembershipTypeLabel = Add-UiLabel -Parent $CreateTab -Text 'Dynamic member type' -X 18 -Y 178
$Script:MembershipTypeBox = New-Object System.Windows.Forms.ComboBox
$Script:MembershipTypeBox.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$Script:MembershipTypeBox.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$Script:MembershipTypeBox.Items.AddRange(@('User', 'Device'))
$Script:MembershipTypeBox.SelectedIndex = 0
$Script:MembershipTypeBox.Location = New-Object System.Drawing.Point(215, 178)
$Script:MembershipTypeBox.Size = New-Object System.Drawing.Size(180, 26)
$CreateTab.Controls.Add($Script:MembershipTypeBox)
$Script:MembershipRuleLabel = Add-UiLabel -Parent $CreateTab -Text 'Membership rule' -X 18 -Y 212
$Script:MembershipRuleBox = Add-UiTextBox -Parent $CreateTab -X 215 -Y 212 -Width 735 -Height 54 -Multiline $true
$Script:MembershipRuleBox.Visible = $false
$Script:MembershipRuleLabel.Visible = $false
$Script:MembershipTypeBox.Visible = $false
$Script:MembershipTypeLabel.Visible = $false
 
$Script:ExistingGroupIdLabel = Add-UiLabel -Parent $CreateTab -Text 'Existing Group Name or ID' -X 18 -Y 178
$Script:ExistingGroupIdBox = Add-UiTextBox -Parent $CreateTab -X 215 -Y 178 -Width 400
$Script:ApplyExistingButton = New-Object System.Windows.Forms.Button
$Script:ApplyExistingButton.Text = 'Apply PIM to existing group'
$Script:ApplyExistingButton.Location = New-Object System.Drawing.Point(630, 175)
$Script:ApplyExistingButton.Size = New-Object System.Drawing.Size(220, 30)
$CreateTab.Controls.Add($Script:ApplyExistingButton)
$Script:ExistingGroupHint = Add-UiLabel -Parent $CreateTab -Text 'Enter the exact display name or object ID. If multiple groups match, use the object ID. Only PIM settings are changed; no eligible members are added.' -X 215 -Y 212 -Width 700 -Height 38
 
# ============================================================
# ^^^^^ Group Identity, Type, and Membership Controls ^^^^^
# ============================================================


# ============================================================
# MARK: PIM Activation and Assignment Policy Controls
# ============================================================

$Script:PimGroupBox = New-Object System.Windows.Forms.GroupBox
$Script:PimGroupBox.Text = 'PIM Member settings'
$Script:PimGroupBox.Location = New-Object System.Drawing.Point(18, 276)
$Script:PimGroupBox.Size = New-Object System.Drawing.Size(932, 230)
$Script:PimGroupBox.ForeColor = [System.Drawing.Color]::FromArgb(37, 52, 74)
$CreateTab.Controls.Add($Script:PimGroupBox)
[void](Add-UiLabel -Parent $Script:PimGroupBox -Text 'Activation maximum (hours)' -X 14 -Y 28 -Width 240)
$Script:ActivationHoursBox = Add-UiNumeric -Parent $Script:PimGroupBox -X 260 -Y 28 -Minimum 1 -Maximum 24 -Value 8
$Script:RequireMfaActivationBox = Add-UiCheckBox -Parent $Script:PimGroupBox -Text 'Require MFA on activation' -X 375 -Y 28 -Checked $true
$EligiblePolicySection = New-Object System.Windows.Forms.GroupBox
$EligiblePolicySection.Text = 'Eligible Assignments'
$EligiblePolicySection.Location = New-Object System.Drawing.Point(14, 62)
$EligiblePolicySection.Size = New-Object System.Drawing.Size(430, 154)
$Script:PimGroupBox.Controls.Add($EligiblePolicySection)
[void](Add-UiLabel -Parent $EligiblePolicySection -Text 'Eligible assignment expiry (days)' -X 12 -Y 26 -Width 245)
$Script:EligibilityDaysBox = Add-UiNumeric -Parent $EligiblePolicySection -X 270 -Y 26 -Minimum 1 -Maximum 3650 -Value 365
$Script:AllowPermanentEligibleBox = Add-UiCheckBox -Parent $EligiblePolicySection -Text 'Allow permanent eligible assignments' -X 12 -Y 58 -Checked $false -Width 400
$ActivePolicySection = New-Object System.Windows.Forms.GroupBox
$ActivePolicySection.Text = 'Active Assignments'
$ActivePolicySection.Font = New-Object System.Drawing.Font($Script:MainForm.Font.FontFamily, $Script:MainForm.Font.Size, [System.Drawing.FontStyle]::Bold)
$ActivePolicySection.ForeColor = [System.Drawing.Color]::DarkRed
$ActivePolicySection.Location = New-Object System.Drawing.Point(456, 62)
$ActivePolicySection.Size = New-Object System.Drawing.Size(462, 154)
$Script:PimGroupBox.Controls.Add($ActivePolicySection)
$ActivePolicyNote = Add-UiLabel -Parent $ActivePolicySection -Text 'permanent assignments allow always-active access' -X 145 -Y 0 -Width 305 -Height 18
$ActivePolicyNote.Font = $Script:MainForm.Font
$ActivePolicyNote.AutoSize = $true
$ActivePolicyNote.ForeColor = $Script:PimGroupBox.ForeColor
$ActivePolicyBody = New-Object System.Windows.Forms.Panel
$ActivePolicyBody.Location = New-Object System.Drawing.Point(6, 22)
$ActivePolicyBody.Size = New-Object System.Drawing.Size(450, 126)
$ActivePolicyBody.Anchor = 'Top, Bottom, Left, Right'
$ActivePolicyBody.BackColor = [System.Drawing.Color]::FromArgb(255, 242, 242)
$ActivePolicyBody.Font = $Script:MainForm.Font
$ActivePolicyBody.ForeColor = $Script:PimGroupBox.ForeColor
$ActivePolicySection.Controls.Add($ActivePolicyBody)
[void](Add-UiLabel -Parent $ActivePolicyBody -Text 'Expiry days (blank keeps current default)' -X 6 -Y 6 -Width 285)
$Script:ActiveAssignmentDaysBox = Add-UiTextBox -Parent $ActivePolicyBody -X 304 -Y 6 -Width 90
$Script:AllowPermanentActiveBox = Add-UiCheckBox -Parent $ActivePolicyBody -Text 'Allow permanent active assignments (NOT RECOMMENDED)' -X 6 -Y 38 -Checked $false -Width 438
$Script:AllowPermanentActiveBox.ForeColor = [System.Drawing.Color]::DarkRed
$Script:RequireMfaActiveBox = Add-UiCheckBox -Parent $ActivePolicyBody -Text 'Require MFA on active assignment' -X 6 -Y 70 -Checked $true -Width 438
$Script:RequireJustificationActiveBox = Add-UiCheckBox -Parent $ActivePolicyBody -Text 'Require justification on active assignment' -X 6 -Y 100 -Checked $true -Width 438

# ============================================================
# ^^^^^ PIM Activation and Assignment Policy Controls ^^^^^
# ============================================================


# ============================================================
# MARK: Eligible Member Input and Create Button
# ============================================================

$Script:EligibleMembersLabel = Add-UiLabel -Parent $CreateTab -Text "Eligible member UPNs (optional)`r`nSeparate with commas, semicolons, or new lines." -X 18 -Y 518 -Width 330 -Height 50
$Script:EligibleMembersBox = Add-UiTextBox -Parent $CreateTab -X 350 -Y 518 -Width 600 -Height 50 -Multiline $true
$CreateHint = Add-UiLabel -Parent $CreateTab -Text 'This assigns listed users as PIM-eligible members, not active members. Entra role assignment to the group is a separate step.' -X 18 -Y 574 -Width 745 -Height 42
$CreateHint.ForeColor = [System.Drawing.Color]::DimGray
$CreateButton = New-Object System.Windows.Forms.Button
$CreateButton.Text = 'Create group'
$CreateButton.Location = New-Object System.Drawing.Point(780, 574)
$CreateButton.Size = New-Object System.Drawing.Size(170, 34)
$CreateTab.Controls.Add($CreateButton)
 
# ============================================================
# ^^^^^ Eligible Member Input and Create Button ^^^^^
# ============================================================


# ======================================================================
# ^^^^^ Create One Group Tab ^^^^^
# ======================================================================


# ======================================================================
# MARK: Bulk Create Tab
# ======================================================================
 
$BulkTab = New-Object System.Windows.Forms.TabPage
$BulkTab.Text = 'Bulk Create'
$BulkTab.BackColor = [System.Drawing.Color]::White
$Script:TabControl.TabPages.Add($BulkTab)
$TemplateButton = New-Object System.Windows.Forms.Button
$TemplateButton.Text = 'Create CSV / XLSX template'
$TemplateButton.Location = New-Object System.Drawing.Point(18, 16)
$TemplateButton.Size = New-Object System.Drawing.Size(210, 32)
$BulkTab.Controls.Add($TemplateButton)
$ImportBulkButton = New-Object System.Windows.Forms.Button
$ImportBulkButton.Text = 'Import CSV / XLSX'
$ImportBulkButton.Location = New-Object System.Drawing.Point(240, 16)
$ImportBulkButton.Size = New-Object System.Drawing.Size(160, 32)
$BulkTab.Controls.Add($ImportBulkButton)
$Script:BulkPathBox = Add-UiTextBox -Parent $BulkTab -X 410 -Y 20 -Width 540
$Script:BulkPathBox.ReadOnly = $true
$Script:BulkPathBox.Anchor = 'Top, Left'
$BulkHint = Add-UiLabel -Parent $BulkTab -Text 'Bulk rows are fully validated before any group is created. For PIM groups, the row can include optional EligibleMemberUPNs separated by semicolons.' -X 18 -Y 58 -Width 930 -Height 40
$BulkHint.ForeColor = [System.Drawing.Color]::DimGray
$BulkHint.Anchor = 'Top, Left'
$Script:BulkGrid = New-Object System.Windows.Forms.DataGridView
$Script:BulkGrid.Location = New-Object System.Drawing.Point(18, 105)
$Script:BulkGrid.Size = New-Object System.Drawing.Size(930, 425)
$Script:BulkGrid.Anchor = 'Top, Left'
$Script:BulkGrid.ReadOnly = $true
$Script:BulkGrid.AllowUserToAddRows = $false
$Script:BulkGrid.AllowUserToDeleteRows = $false
$Script:BulkGrid.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::DisplayedCells
$Script:BulkGrid.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
$Script:BulkGrid.RowHeadersVisible = $false
$Script:BulkGrid.BackgroundColor = [System.Drawing.Color]::White
$Script:BulkGrid.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$Script:BulkGrid.EnableHeadersVisualStyles = $false
$Script:BulkGrid.ColumnHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(231, 237, 246)
$Script:BulkGrid.ColumnHeadersDefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(37, 52, 74)
$Script:BulkGrid.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(214, 230, 250)
$Script:BulkGrid.DefaultCellStyle.SelectionForeColor = [System.Drawing.Color]::FromArgb(23, 38, 62)
$Script:BulkGrid.AlternatingRowsDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(247, 249, 252)
$BulkTab.Controls.Add($Script:BulkGrid)
$Script:BulkCreateButton = New-Object System.Windows.Forms.Button
$Script:BulkCreateButton.Text = 'Create all validated groups'
$Script:BulkCreateButton.Location = New-Object System.Drawing.Point(730, 548)
$Script:BulkCreateButton.Size = New-Object System.Drawing.Size(220, 36)
$Script:BulkCreateButton.Anchor = 'Top, Left'
$Script:BulkCreateButton.Enabled = $false
$BulkTab.Controls.Add($Script:BulkCreateButton)
$BulkLayoutHandler = {
    param($Sender, $EventArgs)
    $Sender.SuspendLayout()
    try
    {
        $Script:BulkPathBox.Width = [Math]::Max(1, $Sender.ClientSize.Width - $Script:BulkPathBox.Left - 18)
        $BulkHint.Width = [Math]::Max(1, $Sender.ClientSize.Width - $BulkHint.Left - 18)
        $Script:BulkCreateButton.Left = [Math]::Max(18, $Sender.ClientSize.Width - $Script:BulkCreateButton.Width - 18)
        $Script:BulkCreateButton.Top = [Math]::Max(105, $Sender.ClientSize.Height - $Script:BulkCreateButton.Height - 18)
        $Script:BulkGrid.Width = [Math]::Max(1, $Sender.ClientSize.Width - $Script:BulkGrid.Left - 18)
        $Script:BulkGrid.Height = [Math]::Max(1, $Script:BulkCreateButton.Top - $Script:BulkGrid.Top - 12)
    }
    finally { $Sender.ResumeLayout() }
}
$BulkTab.Add_SizeChanged($BulkLayoutHandler)
& $BulkLayoutHandler $BulkTab ([System.EventArgs]::Empty)
 
# ======================================================================
# ^^^^^ Bulk Create Tab ^^^^^
# ======================================================================


# ======================================================================
# MARK: Assignment Reports Tab
# ======================================================================

# ============================================================
# MARK: Assignment Layout and Query Controls
# ============================================================

$ReportTab = New-Object System.Windows.Forms.TabPage
$ReportTab.Text = 'Assignments'
$ReportTab.BackColor = [System.Drawing.Color]::White
$Script:TabControl.TabPages.Add($ReportTab)
$ReportLayout = New-Object System.Windows.Forms.TableLayoutPanel
$ReportLayout.Dock = [System.Windows.Forms.DockStyle]::Fill
$ReportLayout.ColumnCount = 1
$ReportLayout.RowCount = 4
[void]$ReportLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
foreach ($Height in @(218, 28))
{
    [void]$ReportLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, $Height)))
}
[void]$ReportLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$ReportLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 52)))
$ReportLayout.Add_SizeChanged({
    param($Sender, $EventArgs)
    $Sender.RowStyles[0].Height = [Math]::Min(218, [Math]::Max(100, $Sender.ClientSize.Height - 180))
})
$ReportTab.Controls.Add($ReportLayout)
$ReportHeader = New-Object System.Windows.Forms.Panel
$ReportHeader.Dock = [System.Windows.Forms.DockStyle]::Fill
$ReportHeader.Margin = New-Object System.Windows.Forms.Padding(0)
$ReportHeader.AutoScroll = $true
$ReportHeader.AutoScrollMinSize = New-Object System.Drawing.Size(970, 210)
$ReportLayout.Controls.Add($ReportHeader, 0, 0)
$SingleGroupSection = New-Object System.Windows.Forms.GroupBox
$SingleGroupSection.Text = 'One group'
$SingleGroupSection.Location = New-Object System.Drawing.Point(18, 10)
$SingleGroupSection.Size = New-Object System.Drawing.Size(940, 110)
$ReportHeader.Controls.Add($SingleGroupSection)
[void](Add-UiLabel -Parent $SingleGroupSection -Text 'Group Name or ID' -X 12 -Y 29 -Width 128)
$Script:ReportGroupBox = Add-UiTextBox -Parent $SingleGroupSection -X 150 -Y 27 -Width 280
$Script:ReportGroupBox.BackColor = [System.Drawing.Color]::WhiteSmoke
$ReportOneButton = New-Object System.Windows.Forms.Button
$ReportOneButton.Text = 'Query one group'
$ReportOneButton.Location = New-Object System.Drawing.Point(445, 24)
$ReportOneButton.Size = New-Object System.Drawing.Size(150, 32)
$SingleGroupSection.Controls.Add($ReportOneButton)
$AddEligibleButton = New-Object System.Windows.Forms.Button
$AddEligibleButton.Text = 'Add eligible members'
$AddEligibleButton.Location = New-Object System.Drawing.Point(605, 24)
$AddEligibleButton.Size = New-Object System.Drawing.Size(180, 32)
$SingleGroupSection.Controls.Add($AddEligibleButton)
$RemoveMembersButton = New-Object System.Windows.Forms.Button
$RemoveMembersButton.Text = 'Remove members'
$RemoveMembersButton.Location = New-Object System.Drawing.Point(795, 24)
$RemoveMembersButton.Size = New-Object System.Drawing.Size(135, 32)
$SingleGroupSection.Controls.Add($RemoveMembersButton)
$SingleGroupHint = Add-UiLabel -Parent $SingleGroupSection -Text 'Query is read-only. Add/remove changes access; review the group, users and changes before confirming.' -X 12 -Y 68 -Width 900 -Height 30
$SingleGroupHint.ForeColor = [System.Drawing.Color]::DimGray
$AllGroupsSection = New-Object System.Windows.Forms.GroupBox
$AllGroupsSection.Text = 'All groups (read-only)'
$AllGroupsSection.Location = New-Object System.Drawing.Point(18, 128)
$AllGroupsSection.Size = New-Object System.Drawing.Size(940, 65)
$ReportHeader.Controls.Add($AllGroupsSection)
$ReportAllButton = New-Object System.Windows.Forms.Button
$ReportAllButton.Text = 'Query all eligible'
$ReportAllButton.Location = New-Object System.Drawing.Point(12, 24)
$ReportAllButton.Size = New-Object System.Drawing.Size(150, 32)
$AllGroupsSection.Controls.Add($ReportAllButton)
$ReportPermanentButton = New-Object System.Windows.Forms.Button
$ReportPermanentButton.Text = 'Scan permanent active'
$ReportPermanentButton.Location = New-Object System.Drawing.Point(172, 24)
$ReportPermanentButton.Size = New-Object System.Drawing.Size(165, 32)
$AllGroupsSection.Controls.Add($ReportPermanentButton)
$ReportEntraRolesButton = New-Object System.Windows.Forms.Button
$ReportEntraRolesButton.Text = 'Query Entra roles'
$ReportEntraRolesButton.Location = New-Object System.Drawing.Point(347, 24)
$ReportEntraRolesButton.Size = New-Object System.Drawing.Size(150, 32)
$AllGroupsSection.Controls.Add($ReportEntraRolesButton)
$ReportHint = Add-UiLabel -Parent $AllGroupsSection -Text 'All eligible: PIM membership + group roles. Permanent: PIM groups.' -X 510 -Y 24 -Width 415 -Height 32
$ReportHint.ForeColor = [System.Drawing.Color]::DimGray
# ============================================================
# ^^^^^ Assignment Layout and Query Controls ^^^^^
# ============================================================


# ============================================================
# MARK: Assignment Status, Results Grid, and Export Button
# ============================================================

$Script:ReportStatus = Add-UiLabel -Parent $ReportTab -Text 'No report run.' -X 18 -Y 202 -Width 930 -Height 28
$Script:ReportStatus.Dock = [System.Windows.Forms.DockStyle]::Fill
$Script:ReportStatus.Margin = New-Object System.Windows.Forms.Padding(18, 0, 18, 0)
$Script:ReportStatus.AutoEllipsis = $true
$ReportLayout.Controls.Add($Script:ReportStatus, 0, 1)
$Script:ReportGrid = New-Object System.Windows.Forms.DataGridView
$Script:ReportGrid.Dock = [System.Windows.Forms.DockStyle]::Fill
$Script:ReportGrid.Margin = New-Object System.Windows.Forms.Padding(18, 0, 18, 0)
$Script:ReportGrid.ReadOnly = $true
$Script:ReportGrid.AllowUserToAddRows = $false
$Script:ReportGrid.AllowUserToDeleteRows = $false
$Script:ReportGrid.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::DisplayedCells
$Script:ReportGrid.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
$Script:ReportGrid.RowHeadersVisible = $false
$Script:ReportGrid.BackgroundColor = [System.Drawing.Color]::White
$Script:ReportGrid.EnableHeadersVisualStyles = $false
$Script:ReportGrid.ColumnHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(231, 237, 246)
foreach ($Column in @('GroupName', 'GroupId', 'Finding', 'Access', 'PrincipalName', 'UserPrincipalName', 'PrincipalId', 'PrincipalType', 'StartUtc', 'EndUtc', 'RoleName', 'RoleDefinitionId', 'DirectoryScopeId', 'AppScopeId', 'AssignmentId', 'RoleFinding', 'RoleStartUtc', 'RoleEndUtc', 'Status', 'ActivationType', 'RoleDetails'))
{
    [void]$Script:ReportGrid.Columns.Add($Column, $Column)
    if ($Column -in @('RoleName', 'RoleDefinitionId', 'DirectoryScopeId', 'AppScopeId', 'AssignmentId', 'RoleFinding', 'RoleStartUtc', 'RoleEndUtc', 'Status', 'ActivationType', 'RoleDetails')) { $Script:ReportGrid.Columns[$Column].Visible = $false }
}
$ReportLayout.Controls.Add($Script:ReportGrid, 0, 2)
$ReportFooter = New-Object System.Windows.Forms.FlowLayoutPanel
$ReportFooter.Dock = [System.Windows.Forms.DockStyle]::Fill
$ReportFooter.Margin = New-Object System.Windows.Forms.Padding(0)
$ReportFooter.Padding = New-Object System.Windows.Forms.Padding(18, 8, 18, 8)
$ReportFooter.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
$ReportFooter.WrapContents = $false
$ReportLayout.Controls.Add($ReportFooter, 0, 3)
$Script:ReportExportButton = New-Object System.Windows.Forms.Button
$Script:ReportExportButton.Text = 'Export results'
$Script:ReportExportButton.Size = New-Object System.Drawing.Size(200, 36)
$Script:ReportExportButton.Margin = New-Object System.Windows.Forms.Padding(0)
$Script:ReportExportButton.Enabled = $false
$ReportFooter.Controls.Add($Script:ReportExportButton)

# ============================================================
# ^^^^^ Assignment Status, Results Grid, and Export Button ^^^^^
# ============================================================


# ======================================================================
# ^^^^^ Assignment Reports Tab ^^^^^
# ======================================================================


# ======================================================================
# MARK: Permission Audit Tab
# ======================================================================

# ============================================================
# MARK: Audit Tab Layout and Responsive Header
# ============================================================

$PermissionAuditTab = New-Object System.Windows.Forms.TabPage
$PermissionAuditTab.Text = 'Permission Audit'
$PermissionAuditTab.BackColor = [System.Drawing.Color]::White
$Script:TabControl.TabPages.Add($PermissionAuditTab)
$Script:PermissionAuditLayout = New-Object System.Windows.Forms.TableLayoutPanel
$PermissionAuditLayout.Dock = [System.Windows.Forms.DockStyle]::Fill
$PermissionAuditLayout.ColumnCount = 1
$PermissionAuditLayout.RowCount = 4
[void]$PermissionAuditLayout.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$PermissionAuditLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 300)))
[void]$PermissionAuditLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 42)))
[void]$PermissionAuditLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$PermissionAuditLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 52)))
$PermissionAuditLayout.Add_SizeChanged({
    param($Sender, $EventArgs)
    $Header = $Sender.GetControlFromPosition(0, 0)
    if ($Header)
    {
        $Sender.RowStyles[0].Height = [Math]::Min($Header.AutoScrollMinSize.Height, [Math]::Max(90, $Sender.ClientSize.Height - 224))
    }
})
$PermissionAuditTab.Controls.Add($PermissionAuditLayout)
$Script:PermissionAuditHeader = New-Object System.Windows.Forms.Panel
$PermissionAuditHeader.Dock = [System.Windows.Forms.DockStyle]::Fill
$PermissionAuditHeader.Margin = New-Object System.Windows.Forms.Padding(0)
$PermissionAuditHeader.AutoScroll = $true
$PermissionAuditHeader.AutoScrollMinSize = New-Object System.Drawing.Size(780, 300)
$PermissionAuditLayout.Controls.Add($PermissionAuditHeader, 0, 0)
[void](Add-UiLabel -Parent $PermissionAuditHeader -Text 'All PIM-managed groups (including non-role-assignable). Select services to audit:' -X 18 -Y 8 -Width 720 -Height 24)
# ============================================================
# ^^^^^ Audit Tab Layout and Responsive Header ^^^^^
# ============================================================


# ============================================================
# MARK: Audit Service Selection Controls
# ============================================================

$Script:PermissionAuditServiceList = New-Object System.Windows.Forms.Panel
$Script:PermissionAuditServiceList.Location = New-Object System.Drawing.Point(18, 36)
$Script:PermissionAuditServiceList.Font = $Script:MainForm.Font
$Script:PermissionAuditServiceList.BackColor = [System.Drawing.Color]::FromArgb(242, 242, 242)
$StandardServices = @($Script:PermissionAuditServices | Where-Object { $_ -notin $Script:PermissionAuditOptionalServices })
$OptionalServices = @($Script:PermissionAuditServices | Where-Object { $_ -in $Script:PermissionAuditOptionalServices })
$StandardRowsPerColumn = [int][Math]::Ceiling($StandardServices.Count / 2.0)
$PermissionAuditRowCount = [Math]::Max($StandardRowsPerColumn, $OptionalServices.Count)
$PermissionAuditRowHeight = $Script:MainForm.Font.Height + 4
$Script:PermissionAuditServiceList.Size = New-Object System.Drawing.Size(762, ($PermissionAuditRowCount * $PermissionAuditRowHeight + 12))
$Script:PermissionAuditScopeFont = New-Object System.Drawing.Font($Script:MainForm.Font, [System.Drawing.FontStyle]::Bold)
$Script:PermissionAuditServiceBoxes = [System.Collections.Generic.List[System.Windows.Forms.CheckBox]]::new()
$ColumnWidth = 250
$StandardIndex = 0
$OptionalIndex = 0
foreach ($Service in $Script:PermissionAuditServices)
{
    if ($Service -in $Script:PermissionAuditOptionalServices)
    {
        $ColumnIndex = 2
        $RowIndex = $OptionalIndex++
    }
    else
    {
        $ColumnIndex = if ($StandardIndex -lt $StandardRowsPerColumn) { 0 } else { 1 }
        $RowIndex = $StandardIndex++ % $StandardRowsPerColumn
    }
    $ServiceRow = New-Object System.Windows.Forms.Panel
    $ServiceRow.Name = [string]$ColumnIndex
    $ServiceRow.Location = New-Object System.Drawing.Point((6 + $ColumnIndex * $ColumnWidth), (6 + $RowIndex * $PermissionAuditRowHeight))
    $ServiceRow.Size = New-Object System.Drawing.Size($ColumnWidth, $PermissionAuditRowHeight)
    $ServiceBox = New-Object System.Windows.Forms.CheckBox
    $ServiceBox.Location = New-Object System.Drawing.Point(0, 0)
    $ServiceBox.Size = New-Object System.Drawing.Size(18, $PermissionAuditRowHeight)
    $ServiceBox.Checked = $false
    $ServiceBox.UseVisualStyleBackColor = $false
    $ServiceBox.BackColor = $Script:PermissionAuditServiceList.BackColor
    $ServiceBox.Tag = $Service
    $ServiceBox.AccessibleName = Get-PermissionAuditDisplayName -Service $Service
    $ServiceRow.Tag = $ServiceBox
    $ServiceRow.Controls.Add($ServiceBox)
    $CaptionX = 22
    $ScopeMarker = if ($Service -in @('Teams permissions', 'Fabric / Power BI workspace roles')) { 'Scope' }
        elseif ($Service -in $Script:PermissionAuditOptionalServices) { 'URL' } else { '' }
    if ($ScopeMarker)
    {
        $ScopeLabel = New-Object System.Windows.Forms.Label
        $ScopeLabel.Name = 'ScopeMarker'
        $ScopeLabel.Text = $ScopeMarker
        $ScopeLabel.Font = $Script:PermissionAuditScopeFont
        $ScopeLabel.Location = New-Object System.Drawing.Point($CaptionX, 0)
        $ScopeLabel.Size = New-Object System.Drawing.Size(([System.Windows.Forms.TextRenderer]::MeasureText($ScopeMarker, $ScopeLabel.Font).Width), $PermissionAuditRowHeight)
        $ScopeLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
        $ScopeLabel.Cursor = [System.Windows.Forms.Cursors]::Hand
        $ServiceRow.Controls.Add($ScopeLabel)
        $CaptionX = $ScopeLabel.Right + 2
        $ServiceBox.AccessibleDescription = if ($ScopeMarker -eq 'Scope') { 'Optional discovered-container scope; no URL input.' } else { 'Optional scope requiring an endpoint URL.' }
    }
    $ServiceCaption = New-Object System.Windows.Forms.Label
    $ServiceCaption.Name = 'ServiceCaption'
    $ServiceCaption.Text = Get-PermissionAuditDisplayName -Service $Service
    $ServiceCaption.Location = New-Object System.Drawing.Point($CaptionX, 0)
    $ServiceCaption.Size = New-Object System.Drawing.Size(($ServiceRow.Width - $CaptionX), $PermissionAuditRowHeight)
    $ServiceCaption.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $ServiceCaption.UseMnemonic = $false
    $ServiceCaption.Cursor = [System.Windows.Forms.Cursors]::Hand
    $ServiceRow.Controls.Add($ServiceCaption)
    $Script:PermissionAuditServiceBoxes.Add($ServiceBox)
    $Script:PermissionAuditServiceList.Controls.Add($ServiceRow)
}
$PermissionAuditHeader.Controls.Add($Script:PermissionAuditServiceList)
$MinimumColumnWidth = 250
foreach ($ServiceBox in $Script:PermissionAuditServiceBoxes)
{
    $Caption = $ServiceBox.Parent.Controls['ServiceCaption']
    $MinimumColumnWidth = [Math]::Max($MinimumColumnWidth, $Caption.Left + [System.Windows.Forms.TextRenderer]::MeasureText($Caption.Text, $Caption.Font).Width + 8)
}
$Script:PermissionAuditMinimumWidth = 36 + 12 + 3 * $MinimumColumnWidth
$PermissionAuditHeader.Add_ClientSizeChanged({ Update-PermissionAuditServiceLayout })
Update-PermissionAuditServiceLayout
# ============================================================
# ^^^^^ Audit Service Selection Controls ^^^^^
# ============================================================


# ============================================================
# MARK: Audit Endpoint Inputs and Scope Legend
# ============================================================

$PermissionAuditAdminUrlLabel = Add-UiLabel -Parent $PermissionAuditHeader -Text 'SharePoint admin URL' -X 18 -Y ($Script:PermissionAuditServiceList.Bottom + 10) -Width 165 -Height 24
$Script:PermissionAuditAdminUrl = Add-UiTextBox -Parent $PermissionAuditHeader -X 190 -Y ($Script:PermissionAuditServiceList.Bottom + 8) -Width 548
$PermissionAuditDevOpsLabel = Add-UiLabel -Parent $PermissionAuditHeader -Text 'DevOps organization URLs' -X 18 -Y ($Script:PermissionAuditServiceList.Bottom + 42) -Width 165 -Height 24
$Script:PermissionAuditDevOpsEndpoints = Add-UiTextBox -Parent $PermissionAuditHeader -X 190 -Y ($Script:PermissionAuditServiceList.Bottom + 40) -Width 548
$PermissionAuditPurviewLabel = Add-UiLabel -Parent $PermissionAuditHeader -Text 'Purview governance URLs' -X 18 -Y ($Script:PermissionAuditServiceList.Bottom + 74) -Width 165 -Height 24
$Script:PermissionAuditPurviewEndpoints = Add-UiTextBox -Parent $PermissionAuditHeader -X 190 -Y ($Script:PermissionAuditServiceList.Bottom + 72) -Width 548
$Script:PermissionAuditUrlRows = @(
    [pscustomobject]@{ CheckBox = $Script:PermissionAuditServiceBoxes | Where-Object { $_.Tag -eq 'SharePoint site permissions' }; Label = $PermissionAuditAdminUrlLabel; TextBox = $Script:PermissionAuditAdminUrl }
    [pscustomobject]@{ CheckBox = $Script:PermissionAuditServiceBoxes | Where-Object { $_.Tag -eq 'Azure DevOps permissions' }; Label = $PermissionAuditDevOpsLabel; TextBox = $Script:PermissionAuditDevOpsEndpoints }
    [pscustomobject]@{ CheckBox = $Script:PermissionAuditServiceBoxes | Where-Object { $_.Tag -eq 'Purview Data Map / catalog roles' }; Label = $PermissionAuditPurviewLabel; TextBox = $Script:PermissionAuditPurviewEndpoints }
)
$Script:PermissionAuditHint = New-Object System.Windows.Forms.Panel
$PermissionAuditHint.Location = New-Object System.Drawing.Point(18, ($Script:PermissionAuditServiceList.Bottom + 106))
$PermissionAuditHint.Size = New-Object System.Drawing.Size(720, ($Script:MainForm.Font.Height * 3 + 4))
$PermissionAuditHint.Font = $Script:MainForm.Font
$PermissionAuditHeader.Controls.Add($PermissionAuditHint)
$LegendLabelWidth = [System.Windows.Forms.TextRenderer]::MeasureText('Scope:', $Script:PermissionAuditScopeFont).Width + 2
$LegendIndex = 0
foreach ($LegendEntry in @(
    @{ Label = 'Scope'; Description = 'Teams/Fabric - discovered containers, no URL input.' }
    @{ Label = 'URL'; Description = 'SharePoint/DevOps/Purview - enter endpoint URLs (semicolon-separated).' }
))
{
    $LegendLabel = Add-UiLabel -Parent $PermissionAuditHint -Text "$($LegendEntry.Label):" -X 0 -Y ($LegendIndex * $Script:MainForm.Font.Height) -Width $LegendLabelWidth -Height $Script:MainForm.Font.Height
    $LegendLabel.Name = $LegendEntry.Label
    $LegendLabel.Font = $Script:PermissionAuditScopeFont
    $LegendDescription = Add-UiLabel -Parent $PermissionAuditHint -Text $LegendEntry.Description -X ($LegendLabelWidth + 2) -Y $LegendLabel.Top -Width ($PermissionAuditHint.Width - $LegendLabelWidth - 2) -Height $Script:MainForm.Font.Height
    $LegendDescription.Name = "$($LegendEntry.Label)Description"
    $LegendIndex++
}
[void](Add-UiLabel -Parent $PermissionAuditHint -Text 'Not a user effective-access certification.' -X 0 -Y ($Script:MainForm.Font.Height * 2) -Width 720 -Height $Script:MainForm.Font.Height)
foreach ($UrlRow in $Script:PermissionAuditUrlRows)
{
    $UrlRow.CheckBox.Add_CheckedChanged({ Update-PermissionAuditUrlLayout })
}
Update-PermissionAuditUrlLayout

# ============================================================
# ^^^^^ Audit Endpoint Inputs and Scope Legend ^^^^^
# ============================================================


# ============================================================
# MARK: Audit Progress Labels and Live Results Grid
# ============================================================

$Script:PermissionAuditStatus = Add-UiLabel -Parent $PermissionAuditTab -Text 'No permission audit run.' -X 18 -Y 0 -Width 720 -Height 42
$Script:PermissionAuditStatus.Dock = [System.Windows.Forms.DockStyle]::Fill
$Script:PermissionAuditStatus.AutoEllipsis = $true
$Script:PermissionAuditStatus.Margin = New-Object System.Windows.Forms.Padding(18, 0, 18, 0)
$PermissionAuditLayout.Controls.Add($Script:PermissionAuditStatus, 0, 1)
$Script:PermissionAuditScanStatus = New-Object System.Windows.Forms.Label
$Script:PermissionAuditScanStatus.Text = 'Select the dashboards/admin centers to scan, then run the audit.'
$Script:PermissionAuditScanStatus.Size = New-Object System.Drawing.Size(500, 36)
$Script:PermissionAuditScanStatus.Margin = New-Object System.Windows.Forms.Padding(0, 0, 8, 0)
$Script:PermissionAuditScanStatus.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
$Script:PermissionAuditScanStatus.AutoEllipsis = $true
$Script:PermissionAuditScanStatus.UseMnemonic = $false
$PermissionAuditLivePanel = New-Object System.Windows.Forms.TableLayoutPanel
$PermissionAuditLivePanel.Dock = [System.Windows.Forms.DockStyle]::Fill
$PermissionAuditLivePanel.Margin = New-Object System.Windows.Forms.Padding(18, 0, 18, 0)
$PermissionAuditLivePanel.ColumnCount = 1
$PermissionAuditLivePanel.RowCount = 2
[void]$PermissionAuditLivePanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
[void]$PermissionAuditLivePanel.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 24)))
[void]$PermissionAuditLivePanel.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
$PermissionAuditLayout.Controls.Add($PermissionAuditLivePanel, 0, 2)
$Script:PermissionAuditLiveHeader = New-Object System.Windows.Forms.Label
$Script:PermissionAuditLiveHeader.Text = 'Live results: run the audit to list PIM groups and their role assignments.'
$Script:PermissionAuditLiveHeader.Dock = [System.Windows.Forms.DockStyle]::Fill
$Script:PermissionAuditLiveHeader.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
$Script:PermissionAuditLiveHeader.AutoEllipsis = $true
$Script:PermissionAuditLiveHeader.UseMnemonic = $false
$PermissionAuditLivePanel.Controls.Add($Script:PermissionAuditLiveHeader, 0, 0)
$Script:PermissionAuditLiveRows = [System.Collections.Generic.List[object]]::new()
$Script:PermissionAuditLiveGrid = New-Object System.Windows.Forms.DataGridView
$Script:PermissionAuditLiveGrid.Dock = [System.Windows.Forms.DockStyle]::Fill
$Script:PermissionAuditLiveGrid.ReadOnly = $true
$Script:PermissionAuditLiveGrid.AllowUserToAddRows = $false
$Script:PermissionAuditLiveGrid.AllowUserToDeleteRows = $false
$Script:PermissionAuditLiveGrid.AllowUserToResizeRows = $false
$Script:PermissionAuditLiveGrid.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::Fill
$Script:PermissionAuditLiveGrid.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
$Script:PermissionAuditLiveGrid.RowHeadersVisible = $false
$Script:PermissionAuditLiveGrid.BackgroundColor = [System.Drawing.Color]::White
foreach ($LiveColumn in @(@('GroupName', 30), @('Dashboard/Portal', 20), @('RoleAssignment', 50)))
{
    $ColumnIndex = $Script:PermissionAuditLiveGrid.Columns.Add($LiveColumn[0], $LiveColumn[0])
    $Script:PermissionAuditLiveGrid.Columns[$ColumnIndex].FillWeight = $LiveColumn[1]
}
$PermissionAuditLivePanel.Controls.Add($Script:PermissionAuditLiveGrid, 0, 1)
# ============================================================
# ^^^^^ Audit Progress Labels and Live Results Grid ^^^^^
# ============================================================


# ============================================================
# MARK: Audit Run Button and Footer Layout
# ============================================================

$PermissionAuditFooter = New-Object System.Windows.Forms.FlowLayoutPanel
$PermissionAuditFooter.Dock = [System.Windows.Forms.DockStyle]::Fill
$PermissionAuditFooter.Margin = New-Object System.Windows.Forms.Padding(0)
$PermissionAuditFooter.Padding = New-Object System.Windows.Forms.Padding(18, 8, 18, 8)
$PermissionAuditFooter.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
$PermissionAuditFooter.WrapContents = $false
$PermissionAuditLayout.Controls.Add($PermissionAuditFooter, 0, 3)
$PermissionAuditRunButton = New-Object System.Windows.Forms.Button
$PermissionAuditRunButton.Text = 'Run Selected Queries'
$PermissionAuditRunButton.Size = New-Object System.Drawing.Size(220, 36)
$PermissionAuditRunButton.Margin = New-Object System.Windows.Forms.Padding(0, 0, 8, 0)
$PermissionAuditFooter.Controls.Add($PermissionAuditRunButton)
$PermissionAuditFooter.Controls.Add($Script:PermissionAuditScanStatus)
$PermissionAuditFooter.Add_SizeChanged({
    param($Sender, $EventArgs)
    $Script:PermissionAuditScanStatus.Width = [Math]::Max(100, $Sender.ClientSize.Width - $Sender.Padding.Horizontal - 220 - 16)
})
Set-UiButtonStyle -Button $PermissionAuditRunButton

# ============================================================
# ^^^^^ Audit Run Button and Footer Layout ^^^^^
# ============================================================


# ======================================================================
# ^^^^^ Permission Audit Tab ^^^^^
# ======================================================================


# ======================================================================
# MARK: Activity Log
# ======================================================================

# ============================================================
# MARK: Shared Audit Export and Log Controls
# ============================================================

$PermissionAuditExportLabel = Add-UiLabel -Parent $Script:MainForm -Text 'Export audit' -X 12 -Y 692 -Width 85 -Height 30
$PermissionAuditExportLabel.Anchor = 'Bottom, Left'
$Script:PermissionAuditExportPathBox = Add-UiTextBox -Parent $Script:MainForm -X 100 -Y 695 -Width 760
$Script:PermissionAuditExportPathBox.Anchor = 'Bottom, Left, Right'
$DefaultExportExtension = if (Get-Module -ListAvailable -Name ImportExcel) { 'xlsx' } else { 'csv' }
$Script:PermissionAuditExportPathBox.Text = Join-Path 'C:\Scripts' ("{0}-PIM-Cross-Service-Permission-Audit.{1}" -f (Get-Date -Format 'yyyy-MM-dd_HHmm'), $DefaultExportExtension)
$Script:PermissionAuditExportBrowseButton = New-Object System.Windows.Forms.Button
$Script:PermissionAuditExportBrowseButton.Text = 'Browse...'
$Script:PermissionAuditExportBrowseButton.Location = New-Object System.Drawing.Point(870, 691)
$Script:PermissionAuditExportBrowseButton.Size = New-Object System.Drawing.Size(140, 30)
$Script:PermissionAuditExportBrowseButton.Anchor = 'Bottom, Right'
$Script:MainForm.Controls.Add($Script:PermissionAuditExportBrowseButton)

$Script:AuditStatusLabel = Add-UiLabel -Parent $Script:MainForm -Text 'Audit log' -X 12 -Y 732 -Width 85 -Height 30
$Script:AuditStatusLabel.Anchor = 'Bottom, Left'
$Script:AuditPathBox = Add-UiTextBox -Parent $Script:MainForm -X 100 -Y 735 -Width 760
$Script:AuditPathBox.Anchor = 'Bottom, Left, Right'
$Script:AuditPathBox.Text = $Script:AuditPath
$Script:AuditBrowseButton = New-Object System.Windows.Forms.Button
$Script:AuditBrowseButton.Text = 'Browse...'
$Script:AuditBrowseButton.Location = New-Object System.Drawing.Point(870, 731)
$Script:AuditBrowseButton.Size = New-Object System.Drawing.Size(140, 30)
$Script:AuditBrowseButton.Anchor = 'Bottom, Right'
$Script:MainForm.Controls.Add($Script:AuditBrowseButton)

$Script:PermissionAuditExportButton = New-Object System.Windows.Forms.Button
$Script:PermissionAuditExportButton.Text = 'Export | Append Audit'
$Script:PermissionAuditExportButton.Location = New-Object System.Drawing.Point(810, 770)
$Script:PermissionAuditExportButton.Size = New-Object System.Drawing.Size(200, 30)
$Script:PermissionAuditExportButton.Anchor = 'Bottom, Right'
$Script:PermissionAuditExportButton.Enabled = $false
$Script:MainForm.Controls.Add($Script:PermissionAuditExportButton)

# ============================================================
# ^^^^^ Shared Audit Export and Log Controls ^^^^^
# ============================================================


# ============================================================
# MARK: Activity Log Grid and Entry Detail Dialog
# ============================================================

$Script:LogBox = New-Object System.Windows.Forms.DataGridView
$Script:LogBox.ReadOnly = $true
$Script:LogBox.AllowUserToAddRows = $false
$Script:LogBox.AllowUserToDeleteRows = $false
$Script:LogBox.AllowUserToResizeRows = $false
$Script:LogBox.RowHeadersVisible = $false
$Script:LogBox.AutoSizeRowsMode = [System.Windows.Forms.DataGridViewAutoSizeRowsMode]::DisplayedCells
$Script:LogBox.DefaultCellStyle.WrapMode = [System.Windows.Forms.DataGridViewTriState]::True
$Script:LogBox.ClipboardCopyMode = [System.Windows.Forms.DataGridViewClipboardCopyMode]::EnableWithoutHeaderText
$Script:LogBox.Location = New-Object System.Drawing.Point(12, 808)
$Script:LogBox.Size = New-Object System.Drawing.Size(1000, 110)
$Script:LogBox.Anchor = 'Bottom, Left, Right'
$Script:LogBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$Script:LogBox.BackgroundColor = [System.Drawing.Color]::White
[void]$Script:LogBox.Columns.Add('Timestamp', 'Date / time')
[void]$Script:LogBox.Columns.Add('Context', 'Tab / service')
[void]$Script:LogBox.Columns.Add('Message', 'Message / action')
$Script:LogBox.Columns['Timestamp'].Width = [System.Windows.Forms.TextRenderer]::MeasureText('0000-00-00 00:00:00', $Script:MainForm.Font).Width + 18
$Script:LogBox.Columns['Context'].Width = 190
$Script:LogBox.Columns['Message'].AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
foreach ($Column in $Script:LogBox.Columns) { $Column.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable }
$Script:LogBox.Add_CellDoubleClick({
    param($Sender, $EventArgs)
    if ($EventArgs.RowIndex -lt 0) { return }
    $Row = $Sender.Rows[$EventArgs.RowIndex]
    $Dialog = New-Object System.Windows.Forms.Form
    try
    {
        $Dialog.Text = 'Activity log entry'
        $Dialog.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
        $Dialog.Size = New-Object System.Drawing.Size(760, 400)
        $Dialog.Padding = New-Object System.Windows.Forms.Padding(12)
        $TextBox = Add-UiTextBox -Parent $Dialog -X 12 -Y 12 -Width 710 -Height 350 -Multiline $true
        $TextBox.Dock = [System.Windows.Forms.DockStyle]::Fill
        $TextBox.ReadOnly = $true
        $TextBox.Text = "{0}  {1}`r`n{2}" -f $Row.Cells['Timestamp'].Value, $Row.Cells['Context'].Value, $Row.Cells['Message'].Value
        $Dialog.Add_Shown({ $TextBox.Select(0, 0) }.GetNewClosure())
        if ($Script:DarkMode) { Set-UiTheme -Control $Dialog -Dark $true }
        [void]$Dialog.ShowDialog($Script:MainForm)
    }
    finally { $Dialog.Dispose() }
})
$Script:MainForm.Controls.Add($Script:LogBox)

# ============================================================
# ^^^^^ Activity Log Grid and Entry Detail Dialog ^^^^^
# ============================================================


# ============================================================
# MARK: Shared Button Styling
# ============================================================

foreach ($Button in @($CheckConnectionButton, $DisconnectButton, $ConnectionDetailsButton, $Script:ApplyExistingButton, $TemplateButton, $ImportBulkButton, $Script:AuditBrowseButton, $Script:PermissionAuditExportBrowseButton, $Script:PermissionAuditExportButton, $HelpButton, $ThemeButton, $ReportOneButton, $ReportAllButton, $ReportPermanentButton, $ReportEntraRolesButton, $Script:ReportExportButton, $RemoveMembersButton, $AddEligibleButton))
{
    Set-UiButtonStyle -Button $Button
}
Set-UiButtonStyle -Button $RemoveMembersButton -AccentColor ([System.Drawing.Color]::DarkRed)
Set-UiButtonStyle -Button $AddEligibleButton -AccentColor ([System.Drawing.Color]::DarkGreen)
foreach ($Button in @($ConnectButton, $CreateButton, $Script:BulkCreateButton))
{
    Set-UiButtonStyle -Button $Button -Primary $true
}
 
# ============================================================
# ^^^^^ Shared Button Styling ^^^^^
# ============================================================


# ======================================================================
# ^^^^^ Activity Log ^^^^^
# ======================================================================


# ================================================================================
# ^^^^^ GUI Construction ^^^^^
# ================================================================================
################################################################################


################################################################################
# ================================================================================
# MARK: GUI Event Handlers
# ================================================================================

# ======================================================================
# MARK: Form and Graph Connection Events
# ======================================================================

# ============================================================
# MARK: Group Type Selection and Help Events
# ============================================================

$Script:GroupTypeBox.Add_SelectedIndexChanged({ Invoke-GroupTypeChanged })
$ThemeButton.Add_Click({
    $Script:DarkMode = -not $Script:DarkMode
    Set-UiTheme -Control $Script:MainForm -Dark $Script:DarkMode
    Update-UiTabBackground -TabControl $Script:TabControl -Panel $TabBackgroundPanel -Dark $Script:DarkMode
    if ($Script:HelpWindow -and -not $Script:HelpWindow.IsDisposed)
    {
        Set-UiTheme -Control $Script:HelpWindow -Dark $Script:DarkMode
    }
    $ThemeButton.Text = if ($Script:DarkMode) { 'Light mode' } else { 'Dark mode' }
})
$HelpButton.Add_Click({
    try
    {
        Show-HelpWindow
    }
    catch
    {
        Write-UiLog "Could not open the help window: $($_.Exception.Message)"
        Show-Message -Message $_.Exception.Message -Title 'Help window failed to open' -Icon Error
    }
})
# ============================================================
# ^^^^^ Group Type Selection and Help Events ^^^^^
# ============================================================


# ============================================================
# MARK: Audit Export and Log Destination Events
# ============================================================

$Script:AuditPathBox.Add_Leave({
    try { Set-AuditLogDestination -Path $Script:AuditPathBox.Text }
    catch { Show-Message -Message $_.Exception.Message -Title 'Audit log selection failed' -Icon Error }
    finally { $Script:AuditPathBox.Text = $Script:AuditPath }
})
$Script:AuditPathBox.Add_KeyDown({
    param($Sender, $EventArgs)
    if ($EventArgs.KeyCode -eq [System.Windows.Forms.Keys]::Enter)
    {
        $EventArgs.SuppressKeyPress = $true
        $Script:AuditBrowseButton.Focus()
    }
})

$Script:PermissionAuditExportBrowseButton.Add_Click({
    if ($Script:MainForm.UseWaitCursor)
    {
        Show-Message -Message 'Wait for the current operation to finish before changing the export destination.' -Title 'Export destination' -Icon Warning
        return
    }
    $Dialog = New-Object System.Windows.Forms.SaveFileDialog
    try
    {
        $ExcelAvailable = [bool](Get-Module -ListAvailable -Name ImportExcel)
        $Dialog.Title = 'Select audit export location and file name'
        $Dialog.Filter = if ($ExcelAvailable) { 'Excel workbook (*.xlsx)|*.xlsx|CSV files (*.csv)|*.csv' } else { 'CSV files (*.csv)|*.csv|Excel workbook (*.xlsx)|*.xlsx' }
        $CurrentPath = $Script:PermissionAuditExportPathBox.Text.Trim()
        $IsCsv = [System.IO.Path]::GetExtension($CurrentPath) -eq '.csv'
        $Dialog.FilterIndex = if ($IsCsv -eq $ExcelAvailable) { 2 } else { 1 }
        $Dialog.AddExtension = $true
        $Dialog.CheckPathExists = $true
        $Dialog.OverwritePrompt = $false
        $Dialog.FileName = [System.IO.Path]::GetFileNameWithoutExtension($CurrentPath)
        $Directory = [System.IO.Path]::GetDirectoryName($CurrentPath)
        if ([System.IO.Directory]::Exists($Directory)) { $Dialog.InitialDirectory = $Directory }
        if ($Dialog.ShowDialog($Script:MainForm) -ne [System.Windows.Forms.DialogResult]::OK) { return }
        $Targets = Get-PermissionAuditExportTargets -Path $Dialog.FileName
        $Script:PermissionAuditExportPathBox.Text = $Targets.Path
    }
    catch
    {
        Show-Message -Message $_.Exception.Message -Title 'Audit export selection failed' -Icon Error
    }
    finally { $Dialog.Dispose() }
})
$Script:AuditBrowseButton.Add_Click({
    $Dialog = New-Object System.Windows.Forms.SaveFileDialog
    try
    {
        $Dialog.Title = 'Select audit log location and file name'
        $Dialog.Filter = 'Log files (*.log)|*.log'
        $Dialog.DefaultExt = 'log'
        $Dialog.AddExtension = $true
        $Dialog.CheckPathExists = $true
        $Dialog.OverwritePrompt = $false
        if (-not [string]::IsNullOrWhiteSpace($Script:AuditPath))
        {
            $Dialog.FileName = [System.IO.Path]::GetFileName($Script:AuditPath)
            $Dialog.InitialDirectory = [System.IO.Path]::GetDirectoryName($Script:AuditPath)
        }
        if ($Dialog.ShowDialog($Script:MainForm) -ne [System.Windows.Forms.DialogResult]::OK) { return }
        Set-AuditLogDestination -Path $Dialog.FileName
        $Script:AuditPathBox.Text = $Script:AuditPath
    }
    catch
    {
        Show-Message -Message $_.Exception.Message -Title 'Audit log selection failed' -Icon Error
    }
    finally
    {
        $Dialog.Dispose()
    }
})
# ============================================================
# ^^^^^ Audit Export and Log Destination Events ^^^^^
# ============================================================


# ============================================================
# MARK: Assignment Policy Toggle Events
# ============================================================

$Script:AllowPermanentEligibleBox.Add_CheckedChanged({
    $Script:EligibilityDaysBox.Enabled = -not $Script:AllowPermanentEligibleBox.Checked
})
$Script:AllowPermanentActiveBox.Add_CheckedChanged({
    $Script:ActiveAssignmentDaysBox.Enabled = -not $Script:AllowPermanentActiveBox.Checked
})
# ============================================================
# ^^^^^ Assignment Policy Toggle Events ^^^^^
# ============================================================


# ============================================================
# MARK: Graph Login, Verification, and Disconnect Events
# ============================================================

$ConnectButton.Add_Click({
    try
    {
        $Script:AssignmentReportSnapshots = @{}
        $Script:ReportRows = @()
        $Script:ReportMode = $null
        $Script:ReportDiagnostics = $null
        $Script:ReportGrid.Rows.Clear()
        $Script:ReportExportButton.Enabled = $false
        $Script:ReportStatus.Text = 'No report run.'
        Update-PermissionAuditExportState
        $ConnectButton.Enabled = $false
        $Script:ConnectionStatusLabel.Text = 'Signing in to Microsoft Graph...'
        Set-UiStatusColor -Control $Script:ConnectionStatusLabel -Color ([System.Drawing.Color]::DarkOrange)
        [System.Windows.Forms.Application]::DoEvents()
        Connect-ToGraph | Out-Null
    }
    catch
    {
        $Script:ConnectionStatusLabel.Text = 'Connection failed'
        Set-UiStatusColor -Control $Script:ConnectionStatusLabel -Color ([System.Drawing.Color]::DarkRed)
        Write-UiLog "Graph sign-in failed: $($_.Exception.Message)"
        Show-Message -Message $_.Exception.Message -Title 'Microsoft Graph sign-in failed' -Icon Error
    }
    finally
    {
        $ConnectButton.Enabled = $true
    }
})
$CheckConnectionButton.Add_Click({
    try
    {
        if (-not (Test-GraphConnection))
        {
            Show-Message -Message 'The Graph connection works, but required scopes are missing. Disconnect and reconnect to consent to all requested scopes.' -Icon Warning
        }
    }
    catch
    {
        $Script:ConnectionStatusLabel.Text = 'Not connected or check failed'
        Set-UiStatusColor -Control $Script:ConnectionStatusLabel -Color ([System.Drawing.Color]::DarkRed)
        Write-UiLog "Graph connection check failed: $($_.Exception.Message)"
        Show-Message -Message $_.Exception.Message -Title 'Connection check failed' -Icon Error
    }
})
$ConnectionDetailsButton.Add_Click({
    try { Show-GraphConnectionDetails }
    catch
    {
        Write-UiLog "Connection details unavailable: $($_.Exception.Message)"
        Show-Message -Message $_.Exception.Message -Title 'Connection details unavailable' -Icon Error
    }
})
$DisconnectButton.Add_Click({
    try
    {
        if (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)
        {
            Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
            Disconnect-MgGraph -ErrorAction Stop | Out-Null
        }
        $Script:ConnectionStatusLabel.Text = 'Not connected'
        Set-UiStatusColor -Control $Script:ConnectionStatusLabel -Color ([System.Drawing.Color]::Black)
        $Script:AssignmentReportSnapshots = @{}
        $Script:ReportRows = @()
        $Script:ReportMode = $null
        $Script:ReportDiagnostics = $null
        $Script:ReportGrid.Rows.Clear()
        $Script:ReportExportButton.Enabled = $false
        $Script:ReportStatus.Text = 'No report run.'
        Update-PermissionAuditExportState
        Write-UiLog 'Disconnected from Microsoft Graph.'
        $Script:AuditAccount = 'Not connected'
        $Script:AuditTenant = 'Unknown'
    }
    catch
    {
        Write-UiLog "Graph disconnect failed: $($_.Exception.Message)"
        Show-Message -Message $_.Exception.Message -Title 'Disconnect failed' -Icon Error
    }
})
# ============================================================
# ^^^^^ Graph Login, Verification, and Disconnect Events ^^^^^
# ============================================================


# ======================================================================
# ^^^^^ Form and Graph Connection Events ^^^^^
# ======================================================================


# ======================================================================
# MARK: Single Group Creation and PIM Recovery Events
# ======================================================================
 
$CreateButton.Add_Click({
    try
    {
        $Configuration = Get-SingleGroupConfiguration
        Assert-GraphReady
        $Summary = "Create '$($Configuration.GroupName)' as $($Configuration.GroupType)?"
        if ($Configuration.GroupType -eq 'PIMRoleAssignable')
        {
            $Summary += "`r`n`r`nPIM activation: up to $($Configuration.ActivationMaxHours) hours; activation MFA: $($Configuration.RequireMFAOnActivation); eligible expiry: $(if ($Configuration.AllowPermanentEligibleAssignments) { 'permanent allowed' } else { "$($Configuration.EligibleAssignmentDays) days" }); active-assignment MFA: $($Configuration.RequireMFAOnActiveAssignment); active-assignment justification: $($Configuration.RequireJustificationOnActiveAssignment); permanent active assignments: $($Configuration.AllowPermanentActiveAssignments)."
            if ($Configuration.EligibleMemberUPNs.Count -gt 0)
            {
                $Summary += "`r`nEligible member UPNs: $($Configuration.EligibleMemberUPNs -join ', ')"
            }
        }
 
        if ([System.Windows.Forms.MessageBox]::Show(
            $Script:MainForm,
            $Summary,
            'Confirm group creation',
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) -ne [System.Windows.Forms.DialogResult]::Yes)
        {
            return
        }
 
        $Script:AssignmentReportSnapshots = @{}
        $CreateButton.Enabled = $false
        $Script:TabControl.Enabled = $false
        $Script:AuditBrowseButton.Enabled = $false
        $Script:MainForm.UseWaitCursor = $true
        [System.Windows.Forms.Application]::DoEvents()
        $Result = Invoke-CreateGroupWorkflow -Configuration $Configuration
        if ($Configuration.GroupType -eq 'PIMRoleAssignable')
        {
            $Script:ExistingGroupIdBox.Text = $Result.GroupId
        }
        Write-UiLog "$($Result.Status): $($Result.GroupName) [$($Result.GroupId)] $($Result.Details)"
        if ($Script:AuditFailure)
        {
            $Result.Details += "`r`nWARNING: $($Script:AuditFailure)"
        }
        Show-Message -Message "$($Result.Status)`r`n$($Result.GroupName)`r`nGroup ID: $($Result.GroupId)`r`n`r`n$($Result.Details)"
    }
    catch
    {
        Write-UiLog "Create failed: $($_.Exception.Message)"
        Show-Message -Message $_.Exception.Message -Title 'Group creation failed' -Icon Error
    }
    finally
    {
        $CreateButton.Enabled = $true
        $Script:TabControl.Enabled = $true
        $Script:AuditBrowseButton.Enabled = $true
        $Script:MainForm.UseWaitCursor = $false
        Update-PermissionAuditExportState
    }
})
$Script:ApplyExistingButton.Add_Click({
    try
    {
        Assert-GraphReady
        $Configuration = Get-SingleGroupConfiguration -PolicyOnly
        if ($Configuration.GroupType -ne 'PIMRoleAssignable')
        {
            throw 'Select the PIM-enabled role-assignable group type.'
        }
        $Group = Get-ExistingPimGroup -GroupNameOrId $Script:ExistingGroupIdBox.Text
        $Summary = "Apply the selected PIM Member settings to:`r`n$($Group.displayName)`r`nGroup ID: $($Group.id)`r`n`r`nThis changes the existing policy, can partially complete if an error occurs, and does not create a group, assign roles, or add eligible members. Continue?"
        if ([System.Windows.Forms.MessageBox]::Show(
            $Script:MainForm, $Summary, 'Confirm existing group PIM changes',
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) -ne [System.Windows.Forms.DialogResult]::Yes) { return }
 
        $Script:TabControl.Enabled = $false
        $Script:AuditBrowseButton.Enabled = $false
        $Script:MainForm.UseWaitCursor = $true
        [System.Windows.Forms.Application]::DoEvents()
        $Settings = $Configuration | Select-Object ActivationMaxHours, RequireMFAOnActivation, AllowPermanentEligibleAssignments, EligibleAssignmentDays, AllowPermanentActiveAssignments, ActiveAssignmentDays, RequireMFAOnActiveAssignment, RequireJustificationOnActiveAssignment | ConvertTo-Json -Compress
        Write-UiLog -Message "Applying PIM Member settings to existing group '$($Group.displayName)' [$($Group.id)]: $Settings" -Required
        Set-PimMemberSettings -GroupId $Group.id -Configuration $Configuration
        Write-UiLog -Message "PIM Member settings applied and verified for '$($Group.displayName)' [$($Group.id)]. No eligible members were added." -Required
        Show-Message -Message "PIM Member settings applied and verified for $($Group.displayName).`r`nGroup ID: $($Group.id)`r`n`r`nNo eligible members were added. Verify the settings in Entra PIM."
    }
    catch
    {
        Write-UiLog "Existing group PIM update failed; settings may be partially applied: $($_.Exception.Message)"
        Show-Message -Message "PIM update failed. Settings may be partially applied; review the group in Entra PIM.`r`n`r`n$($_.Exception.Message)" -Title 'PIM update failed' -Icon Error
    }
    finally
    {
        $Script:TabControl.Enabled = $true
        $Script:AuditBrowseButton.Enabled = $true
        $Script:MainForm.UseWaitCursor = $false
    }
})
# ======================================================================
# ^^^^^ Single Group Creation and PIM Recovery Events ^^^^^
# ======================================================================


# ======================================================================
# MARK: Bulk Creation Events
# ======================================================================
 
$TemplateButton.Add_Click({
    try
    {
        New-TemplateFile
    }
    catch
    {
        Show-Message -Message $_.Exception.Message -Title 'Template creation failed' -Icon Error
        Write-UiLog "Template creation failed: $($_.Exception.Message)"
    }
})
$ImportBulkButton.Add_Click({
    try
    {
        Select-BulkFile
    }
    catch
    {
        Show-Message -Message $_.Exception.Message -Title 'Bulk import failed' -Icon Error
        Write-UiLog "Bulk import failed: $($_.Exception.Message)"
    }
})
$Script:BulkCreateButton.Add_Click({ Invoke-BulkCreate })
 
# ======================================================================
# ^^^^^ Bulk Creation Events ^^^^^
# ======================================================================


# ======================================================================
# MARK: Assignment Events
# ======================================================================

$ReportOneButton.Add_Click({ Invoke-AssignmentReport -Mode 'OneEligible' })
$ReportAllButton.Add_Click({ Invoke-AssignmentReport -Mode 'AllEligible' })
$ReportPermanentButton.Add_Click({ Invoke-AssignmentReport -Mode 'Permanent' })
$ReportEntraRolesButton.Add_Click({ Invoke-AssignmentReport -Mode 'EntraRoles' })
$AddEligibleButton.Add_Click({
    try { Show-AddEligibleMembers }
    catch
    {
        Write-UiLog "Eligible assignment preparation failed: $($_.Exception.Message)"
        Show-Message -Message $_.Exception.Message -Title 'Eligible assignment failed' -Icon Error
    }
})
$RemoveMembersButton.Add_Click({
    try { Show-RemoveMembers }
    catch
    {
        Write-UiLog "Member removal preparation failed: $($_.Exception.Message)"
        Show-Message -Message $_.Exception.Message -Title 'Member removal failed' -Icon Error
    }
})
$Script:ReportExportButton.Add_Click({
    try { Export-AssignmentReport }
    catch
    {
        Write-UiLog "Assignment report export failed: $($_.Exception.Message)"
        Show-Message -Message $_.Exception.Message -Title 'Export failed' -Icon Error
    }
})

# ======================================================================
# ^^^^^ Assignment Events ^^^^^
# ======================================================================


# ======================================================================
# MARK: Permission Audit Events
# ======================================================================

# ============================================================
# MARK: Permission Audit Selection Events
# ============================================================

foreach ($ServiceRow in $Script:PermissionAuditServiceList.Controls)
{
    foreach ($Control in $ServiceRow.Controls)
    {
        if ($Control -is [System.Windows.Forms.Label])
        {
            $Control.Add_Click({
                param($Sender, $EventArgs)
                $ServiceBox = $Sender.Parent.Tag
                if ($ServiceBox.Enabled)
                {
                    [void]$ServiceBox.Focus()
                    $ServiceBox.Checked = -not $ServiceBox.Checked
                }
            })
        }
    }
}

# ============================================================
# ^^^^^ Permission Audit Selection Events ^^^^^
# ============================================================


# ============================================================
# MARK: Permission Audit Run and Export Events
# ============================================================

$PermissionAuditRunButton.Add_Click({ Invoke-CrossServicePermissionAudit })
$Script:PermissionAuditExportButton.Add_Click({
    try { Export-CrossServicePermissionAudit }
    catch
    {
        Write-UiLog "Permission audit export failed: $($_.Exception.Message)"
        Show-Message -Message $_.Exception.Message -Title 'Permission audit export failed' -Icon Error
    }
})

# ============================================================
# ^^^^^ Permission Audit Run and Export Events ^^^^^
# ============================================================


# ======================================================================
# ^^^^^ Permission Audit Events ^^^^^
# ======================================================================


# ======================================================================
# MARK: GUI Lifecycle Events
# ======================================================================

$Script:MainForm.Add_Shown({
    $Script:MainForm.BringToFront()
    [void]$Script:MainForm.Activate()
    $Script:MainForm.TopMost = $false
    Write-UiLog "Session started. Audit file: $($Script:AuditPath)"
    try
    {
        $Context = Get-GraphContext
        if ($Context -and -not [System.String]::IsNullOrWhiteSpace($Context.Account))
        {
            [void](Test-GraphConnection)
        }
    }
    catch
    {
        Write-UiLog "Startup connection check failed: $($_.Exception.Message)"
        $Script:ConnectionStatusLabel.Text = 'Not connected'
        Set-UiStatusColor -Control $Script:ConnectionStatusLabel -Color ([System.Drawing.Color]::Black)
    }
})
$Script:MainForm.Add_FormClosed({ Write-UiLog 'Session closed.' })
$Script:MainForm.Add_FormClosing({
    param($Sender, $EventArgs)
    if ($Sender.UseWaitCursor -or -not $ConnectButton.Enabled)
    {
        $EventArgs.Cancel = $true
        Write-UiLog 'Close blocked: wait for the current operation to finish before closing PIM Group Manager.'
    }
})

# ======================================================================
# ^^^^^ GUI Lifecycle Events ^^^^^
# ======================================================================


# ================================================================================
# ^^^^^ GUI Event Handlers ^^^^^
# ================================================================================
################################################################################


################################################################################
# ================================================================================
# MARK: GUI Startup
# ================================================================================

# ======================================================================
# MARK: Initialize and Display the GUI
# ======================================================================

Update-GroupTypeVisibility
$WorkingArea = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$Script:MainForm.MinimumSize = New-Object System.Drawing.Size(
    [Math]::Min($Script:MainForm.MinimumSize.Width, $WorkingArea.Width),
    [Math]::Min($Script:MainForm.MinimumSize.Height, $WorkingArea.Height)
)
$Script:MainForm.Size = New-Object System.Drawing.Size(
    [Math]::Min($Script:MainForm.Width, $WorkingArea.Width),
    [Math]::Min($Script:MainForm.Height, $WorkingArea.Height)
)
[void]$Script:MainForm.ShowDialog()
 
# ======================================================================
# ^^^^^ Initialize and Display the GUI ^^^^^
# ======================================================================


# ================================================================================
# ^^^^^ GUI Startup ^^^^^
# ================================================================================
################################################################################
}

################################################################################
# ================================================================================
# MARK: Cleanup
# ================================================================================

finally
{
    try
    {
        if ($Script:PermissionAuditRunspace)
        {
            $Script:PermissionAuditRunspace.Dispose()
            $Script:PermissionAuditRunspace = $null
        }
        if ($Script:HelpWindow -and -not $Script:HelpWindow.IsDisposed)
        {
            $Script:HelpWindow.Dispose()
        }
        if ($Script:MainForm -and -not $Script:MainForm.IsDisposed)
        {
            $Script:MainForm.Dispose()
        }
    }
    finally
    {
        try
        {
            if ($Script:PermissionAuditScopeFont)
            {
                $Script:PermissionAuditScopeFont.Dispose()
                $Script:PermissionAuditScopeFont = $null
            }
        }
        finally { $InstanceGuard.Dispose() }
    }
}

# ================================================================================
# ^^^^^ Cleanup ^^^^^
# ================================================================================
################################################################################
}