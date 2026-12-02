# ==================================================
# MARK: Offline Test Setup
# ==================================================

# Runs extracted audit functions with mocked services; never signs in or changes tenant access.
$ErrorActionPreference = 'Stop'
$ScriptPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'PIM-Group-Manager.ps1'
$ParseErrors = $null
$Ast = [System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$null, [ref]$ParseErrors)
if ($ParseErrors) { throw ($ParseErrors | Out-String) }
$Definitions = @{}
foreach ($Function in $Ast.FindAll({
    param($Node)
    $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and
    ($Node.Name -match 'PermissionAudit' -or $Node.Name -in @('Get-GraphCollection', 'Get-EntraRoleReportRows', 'Get-EntraRoleEligibilityReportRows',
        'Get-GraphRequestLogUri', 'Get-GraphConnectionDetails', 'Get-DiagnosticContext', 'Add-SessionDiagnostic', 'ConvertTo-ReportUtcDate', 'ConvertTo-SafeExportRows', 'Write-AssignmentReportFile', 'Get-ReportDiagnosticsPath'))
}, $true))
{
    $Definitions[$Function.Name] = $Function.Extent.Text
    . ([scriptblock]::Create($Function.Extent.Text))
}
$Script:Assertions = 0
function Assert-True($Condition, [string]$Message)
{
    $Script:Assertions++
    if (-not $Condition) { throw $Message }
}
function Assert-Fails([scriptblock]$Action, [string]$Pattern)
{
    try { & $Action | Out-Null }
    catch { Assert-True ($_.Exception.Message -match $Pattern) "Wrong error: $($_.Exception.Message)"; return }
    throw "Expected failure: $Pattern"
}
function Write-UiLog { param($Message) }
function Get-Module
{
    param([switch]$ListAvailable, $Name)
    if ($Name -in @('Az.Accounts', 'Az.Resources')) { [pscustomobject]@{ Name = $Name; Version = [version]'3.2.0' } }
}
function Import-Module { param($Name, $ErrorAction) }
$Script:CaptureReportApi = $true
$Script:ReportApiRequests = [System.Collections.Generic.List[object]]::new()
$Script:PermissionAuditConnections = [System.Collections.Generic.List[object]]::new()
$Script:GraphResponses = @{}
$Script:GraphCalls = [System.Collections.Generic.List[string]]::new()
function Invoke-PimGraphRequest
{
    param($Method, $Uri)
    if ($Method -ne 'GET') { throw 'Audit attempted a Graph mutation.' }
    $Script:GraphCalls.Add($Uri)
    if (-not $Script:GraphResponses.ContainsKey($Uri)) { throw "Unexpected Graph read: $Uri" }
    return $Script:GraphResponses[$Uri]
}
$Group = @{ id = '11111111-1111-1111-1111-111111111111'; displayName = 'PIM-Example'; securityEnabled = $true; mailEnabled = $true; isAssignableToRole = $false; groupTypes = @() }
$Script:TestGroupId = $Group.id
$Other = @{ id = '22222222-2222-2222-2222-222222222222'; displayName = 'PIM-Team'; securityEnabled = $false; mailEnabled = $true; isAssignableToRole = $false; groupTypes = @('Unified'); resourceProvisioningOptions = @('Team') }
$Parent = @{ id = '33333333-3333-3333-3333-333333333333'; displayName = 'Parent'; securityEnabled = $true; mailEnabled = $true; isAssignableToRole = $false; groupTypes = @() }
$TenantId = 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'
$Context = [pscustomobject]@{ TenantId = $TenantId; Account = 'audit@example.invalid'; Environment = 'Global'; Scopes = @('PrivilegedAccess.Read.AzureADGroup', 'Directory.Read.All', 'RoleManagement.Read.Directory', 'RoleEligibilitySchedule.Read.Directory', 'RoleManagement.Read.Defender', 'Sites.Read.All', 'DeviceManagementRBAC.Read.All', 'CloudPC.Read.All') }
$Script:TestGraphContext = $Context
function Get-GraphContext { return $Script:TestGraphContext }
$Profile = [pscustomobject]@{ Tenant = @{ Id = $TenantId }; Account = @{ Id = $Context.Account }; Environment = @{ Name = 'AzureCloud' } }
$Script:AzureIAMInventory = [System.Collections.Generic.List[object]]::new()
$Script:PurviewRoleInventory = [System.Collections.Generic.List[object]]::new()
$Script:IntuneRoleInventory = [System.Collections.Generic.List[object]]::new()
$Script:AzureOtherTenantId = 'dddddddd-dddd-dddd-dddd-dddddddddddd'
function Get-AzTenant
{
    param($DefaultProfile, $ErrorAction)
    [pscustomobject]@{ Id = $TenantId }
    [pscustomobject]@{ Id = $Script:AzureOtherTenantId }
}
function Get-AzSubscription
{
    param($TenantId, $DefaultProfile, $ErrorAction)
    if ($TenantId -eq $Script:TestGraphContext.TenantId)
    {
        [pscustomobject]@{ Id = 'bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb'; Name = 'Example subscription'; TenantId = $TenantId; State = 'Enabled' }
        [pscustomobject]@{ Id = 'cccccccc-cccc-cccc-cccc-cccccccccccc'; Name = 'Another subscription'; TenantId = $TenantId; State = 'Enabled' }
    }
    else
    {
        [pscustomobject]@{ Id = 'eeeeeeee-eeee-eeee-eeee-eeeeeeeeeeee'; Name = 'Other tenant subscription'; TenantId = $TenantId; State = 'Enabled' }
    }
}
function Get-AzManagementGroup
{
    param($DefaultProfile, $ErrorAction)
    [pscustomobject]@{ Name = $DefaultProfile.Tenant.Id; DisplayName = 'Tenant root group' }
}
function Set-AzContext
{
    param($Context, $TenantId, $SubscriptionId, $Scope, $ErrorAction)
    if ($Context)
    {
        $Script:ConnectedAzure = $Context
        return $Context
    }
    $ContextTenantId = if ($TenantId) { $TenantId } else { $Script:ConnectedAzure.Tenant.Id }
    $ContextSubscriptionId = if ($SubscriptionId) { $SubscriptionId } else { '' }
    $Script:ConnectedAzure = [pscustomobject]@{
        Tenant = [pscustomobject]@{ Id = $ContextTenantId }
        Subscription = [pscustomobject]@{ Id = $ContextSubscriptionId }
    }
    return $Script:ConnectedAzure
}
function Get-AzRoleAssignment
{
    param($Scope, [switch]$AtScope, $DefaultProfile, $ErrorAction)
    if ($Scope)
    {
        if ($Scope -eq $Script:AzureRootScope -and $DefaultProfile.Tenant.Id -eq $Script:TestGraphContext.TenantId)
        {
            return $Script:AzureRootAssignment
        }
        return @()
    }
    if ($DefaultProfile.Tenant.Id -eq $Script:TestGraphContext.TenantId) { return $Script:AzureRootAssignment }
    return $Script:AzureOtherTenantAssignment
}

# ==================================================
# ^^^^^ Offline Test Setup ^^^^^
# ==================================================

# ==================================================
# MARK: Selected-Service Module Prerequisites
# ==================================================

& {
    Assert-True ((Get-PermissionAuditDisplayName -Service 'Microsoft Purview compliance RBAC') -eq 'Microsoft Purview compliance roles' -and
        (Get-PermissionAuditDisplayName -Service 'Teams permissions') -eq 'Teams permissions') 'Readable service labels must replace the acronym without changing unrelated names.'
    $Requirements = @(Get-PermissionAuditModuleRequirements -Services @('Azure resource RBAC', 'Power Platform permissions',
        'Microsoft Purview compliance RBAC', 'Exchange Online RBAC', 'Fabric / Power BI workspace roles',
        'SharePoint site permissions', 'Azure DevOps permissions', 'Purview Data Map / catalog roles'))
    Assert-True (($Requirements.Name -join '|') -eq
        'Microsoft.Graph.Authentication|Az.Accounts|Az.Resources|ExchangeOnlineManagement|MicrosoftPowerBIMgmt.Profile|MicrosoftPowerBIMgmt.Workspaces|Microsoft.Online.SharePoint.PowerShell') 'Selected services must include all required modules without duplicate shared dependencies or optional ImportExcel.'
    $GraphOnly = @(Get-PermissionAuditModuleRequirements -Services @('Entra directory roles', 'Microsoft Intune RBAC',
        'Windows 365 / Cloud PC RBAC', 'Microsoft Defender RBAC', 'Enterprise application role assignments', 'Teams permissions'))
    Assert-True ($GraphOnly.Count -eq 1 -and $GraphOnly[0].Name -eq 'Microsoft.Graph.Authentication') 'Graph-backed collectors must not require unrelated service modules.'
    $PowerPlatform = @(Get-PermissionAuditModuleRequirements -Services @('Power Platform permissions'))
    Assert-True (($PowerPlatform.Name -join '|') -eq 'Microsoft.Graph.Authentication|Az.Accounts') 'Power Platform must not require Azure resource RBAC modules.'
    $Exchange = @($Requirements | Where-Object Name -eq 'ExchangeOnlineManagement')
    Assert-True ($Exchange.Count -eq 1 -and $Exchange[0].MinimumVersion -eq [version]'3.2.0') 'Both Exchange services must enforce the supported minimum module version.'

    $ModuleState = @{ Installed = @([version]'3.1.0'); Loaded = @(); FailInstall = $false; FailImport = $false; SkipImport = $false }
    $ModuleActions = [System.Collections.Generic.List[string]]::new()
    function Get-Module
    {
        param($Name, [switch]$ListAvailable, $ErrorAction)
        $Versions = if ($ListAvailable) { $ModuleState.Installed } else { $ModuleState.Loaded }
        foreach ($Version in $Versions) { [pscustomobject]@{ Name = $Name; Version = $Version } }
    }
    function Install-Module
    {
        param($Name, $Repository, $Scope, $MinimumVersion, $ErrorAction)
        $ModuleActions.Add("Install:$Name")
        Assert-True ($Repository -eq 'PSGallery' -and $Scope -eq 'CurrentUser' -and $MinimumVersion -eq [version]'3.2.0' -and
            $ErrorAction -eq 'Stop') 'Approved installation must use PSGallery, CurrentUser, the minimum version and terminating errors.'
        if ($ModuleState.FailInstall) { throw 'Mock installation denied' }
        $ModuleState.Installed = @([version]'3.2.0')
    }
    function Import-Module
    {
        param($Name, $MinimumVersion, [switch]$Global, $ErrorAction)
        $ModuleActions.Add("Import:$Name")
        Assert-True ($Global -and $MinimumVersion -eq [version]'3.2.0' -and $ErrorAction -eq 'Stop') 'Imports must remain available to subsequent collector calls and enforce the minimum version.'
        if ($ModuleState.FailImport) { throw 'Mock import failure' }
        if (-not $ModuleState.SkipImport) { $ModuleState.Loaded = @([version]'3.2.0') }
    }

    $Status = @(Get-PermissionAuditModuleStatus -Modules $Exchange)
    Assert-True ($Status[0].NeedsInstall -and $Status[0].NeedsImport) 'An installed but unsupported module version must require installation and loading.'
    Initialize-PermissionAuditModules -Modules $Exchange -AllowInstall
    Assert-True (($ModuleActions -join '|') -eq 'Install:ExchangeOnlineManagement|Import:ExchangeOnlineManagement') 'Missing or outdated modules must be installed before importing.'
    $ModuleActions.Clear()
    Initialize-PermissionAuditModules -Modules $Exchange
    Assert-True ($ModuleActions.Count -eq 0) 'A suitable loaded module must not be reinstalled, updated or imported again.'
    $ModuleState.Loaded = @()
    Initialize-PermissionAuditModules -Modules $Exchange
    Assert-True (($ModuleActions -join '|') -eq 'Import:ExchangeOnlineManagement') 'A suitable installed module must only be loaded, without installation.'
    $ModuleState.Loaded = @()
    $ModuleState.Installed = @()
    $ModuleState.FailInstall = $true
    Assert-Fails { Initialize-PermissionAuditModules -Modules $Exchange -AllowInstall } 'Could not prepare module ExchangeOnlineManagement: Mock installation denied'
    $ModuleState.FailInstall = $false
    $ModuleState.Installed = @([version]'3.2.0')
    $ModuleState.FailImport = $true
    Assert-Fails { Initialize-PermissionAuditModules -Modules $Exchange } 'Could not prepare module ExchangeOnlineManagement: Mock import failure'
    $ModuleState.FailImport = $false
    $ModuleState.SkipImport = $true
    Assert-Fails { Initialize-PermissionAuditModules -Modules $Exchange } 'suitable module version was not loaded'
}

# ==================================================
# ^^^^^ Selected-Service Module Prerequisites ^^^^^
# ==================================================

# ==================================================
# MARK: PIM Inventory and Access Paths
# ==================================================

$InventoryUri = 'https://graph.microsoft.com/beta/identityGovernance/privilegedAccess/group/resources'
$InventoryPage = $InventoryUri + '?next=2'
$Script:GraphResponses[$InventoryUri] = @{ value = @(@{ id = $Group.id }); '@odata.nextLink' = $InventoryPage }
$Script:GraphResponses[$InventoryPage] = @{ value = @(@{ id = $Other.id }, @{ id = $Group.id }) }
foreach ($Item in @($Group, $Other))
{
    $Script:GraphResponses["https://graph.microsoft.com/v1.0/groups/$($Item.id)?`$select=id,displayName,securityEnabled,mailEnabled,groupTypes,isAssignableToRole,resourceProvisioningOptions"] = $Item
}
$Groups = @(Get-PermissionAuditGroups)
Assert-True ($Groups.Count -eq 2 -and $Groups[0].isAssignableToRole -eq $false -and $Groups[1].groupTypes -contains 'Unified') 'PIM discovery must include non-role-assignable security and Microsoft 365 groups, deduplicating pages.'
$Script:GraphResponses[$InventoryPage] = @{ value = @(@{ id = 'bad-id' }) }
Assert-Fails { Get-PermissionAuditGroups } 'invalid group ID'
$Script:GraphResponses[$InventoryPage] = @{ value = @(@{ id = $Other.id }) }
foreach ($Item in @($Group, $Other, $Parent))
{
    $Script:GraphResponses["https://graph.microsoft.com/v1.0/groups/$($Item.id)/memberOf/microsoft.graph.group?`$select=id,displayName,securityEnabled,mailEnabled,groupTypes,isAssignableToRole"] = @{ value = @() }
}
$Script:GraphResponses["https://graph.microsoft.com/v1.0/groups/$($Group.id)/memberOf/microsoft.graph.group?`$select=id,displayName,securityEnabled,mailEnabled,groupTypes,isAssignableToRole"].value = @($Parent)
$Script:GraphResponses["https://graph.microsoft.com/v1.0/groups/$($Parent.id)/memberOf/microsoft.graph.group?`$select=id,displayName,securityEnabled,mailEnabled,groupTypes,isAssignableToRole"].value = @($Group)
$Paths = Get-PermissionAuditPaths -Groups $Groups
Assert-True ($Paths.Count -eq 3 -and $Paths[$Parent.id][0].Path -eq "$($Group.id) -> $($Parent.id)" -and -not $Paths[$Parent.id][0].Direct) 'Parent paths must retain object IDs and terminate on cycles.'
$Parent.isAssignableToRole = $true
Assert-Fails { Get-PermissionAuditPaths -Groups $Groups } 'unsupported nested group'
$Parent.isAssignableToRole = $false

# ==================================================
# ^^^^^ PIM Inventory and Access Paths ^^^^^
# ==================================================

# ==================================================
# MARK: Directory and Application Assignments
# ==================================================

$Filter = [uri]::EscapeDataString("principalId eq '$($Group.id)'")
$Script:GraphResponses["https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignments?`$filter=$Filter&`$expand=roleDefinition"] = @{ value = @(
    @{ id = 'active'; principalId = $Group.id; roleDefinitionId = 'reader'; roleDefinition = @{ displayName = 'Global Reader' }; directoryScopeId = '/' }
) }
$EligibilityUri = "https://graph.microsoft.com/v1.0/roleManagement/directory/roleEligibilityScheduleInstances?`$filter=$Filter&`$expand=roleDefinition"
$Script:GraphResponses[$EligibilityUri] = @{ value = @(
    @{ id = 'eligible'; principalId = $Group.id; roleDefinitionId = 'reader'; roleDefinition = @{ displayName = 'Global Reader' }; directoryScopeId = '/administrativeUnits/example'; startDateTime = '2020-01-01T00:00:00Z'; endDateTime = '2099-01-01T00:00:00Z' }
) }
$EntraRows = @(Get-PermissionAuditEntraRows -Groups @($Group))
Assert-True ($EntraRows.Count -eq 2 -and $EntraRows[1].AssignmentState -match 'activation required' -and $EntraRows[1].Scope -eq '/administrativeUnits/example') 'Directory roles and eligible instances must preserve scopes and distinguish eligibility from active access.'
$AppUri = "https://graph.microsoft.com/v1.0/groups/$($Group.id)/appRoleAssignments"
$ApplicationId = '44444444-4444-4444-4444-444444444444'
$Script:GraphResponses[$AppUri] = @{ value = @(@{ id = 'app-assignment'; principalId = $Group.id; resourceId = $ApplicationId; appRoleId = [guid]::Empty.ToString() }) }
$Script:GraphResponses["https://graph.microsoft.com/v1.0/servicePrincipals/${ApplicationId}?`$select=id,displayName,appRoles"] = @{ id = $ApplicationId; displayName = 'Example app'; appRoles = @() }
$AppRows = @(Get-PermissionAuditAppRows -Groups @($Group))
Assert-True ($AppRows.Count -eq 1 -and $AppRows[0].RoleName -match 'Default access' -and $AppRows[0].AccessPath -eq $Group.id) 'Zero app-role ID must represent default app access without inventing nested-group grants.'
$Script:GraphResponses[$AppUri].value[0].appRoleId = 'unresolvable'
Assert-Fails { Get-PermissionAuditAppRows -Groups @($Group) } 'Cannot resolve app role'

# ==================================================
# ^^^^^ Directory and Application Assignments ^^^^^
# ==================================================

# ==================================================
# MARK: Azure Pagination and Root Scope
# ==================================================

$Script:HttpResponses = @{}
$Script:HttpCalls = [System.Collections.Generic.List[string]]::new()
function Invoke-AzRestMethod
{
    param($Method, $Uri, $DefaultProfile, $ErrorAction)
    if ($Method -ne 'GET') { throw 'Azure audit attempted a mutation.' }
    $Script:HttpCalls.Add($Uri)
    if (-not $Script:HttpResponses.ContainsKey($Uri)) { throw "Unexpected Azure read: $Uri" }
    if ($Script:HttpResponses[$Uri] -is [string]) { throw $Script:HttpResponses[$Uri] }
    return [pscustomobject]@{ StatusCode = 200; Content = $Script:HttpResponses[$Uri] | ConvertTo-Json -Depth 12 }
}
$RootScope = "/providers/Microsoft.Management/managementGroups/$TenantId"
$SubscriptionScope = '/subscriptions/bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb'
$SecondSubscriptionScope = '/subscriptions/cccccccc-cccc-cccc-cccc-cccccccccccc'
$Script:AzureRootScope = $RootScope
$Script:AzureRootAssignment = [pscustomobject]@{
    Scope = $RootScope; RoleAssignmentId = 'root-reader'; ObjectId = $Parent.id; ObjectType = 'Group'
    DisplayName = $Parent.displayName; RoleDefinitionName = 'Reader'; RoleDefinitionId = 'reader'
    Condition = 'example condition'; ConditionVersion = '2.0'; CanDelegate = $false
}
$Script:AzureOtherTenantAssignment = [pscustomobject]@{
    Scope = "/subscriptions/eeeeeeee-eeee-eeee-eeee-eeeeeeeeeeee"; RoleAssignmentId = 'other-reader'
    ObjectId = $Group.id; ObjectType = 'Group'; DisplayName = $Group.displayName
    RoleDefinitionName = 'Reader'; RoleDefinitionId = 'reader'; Condition = ''; ConditionVersion = ''; CanDelegate = $false
}
$RootAssignments = 'https://management.azure.com/providers/Microsoft.Authorization/roleAssignments?api-version=2022-04-01'
$RootPage = $RootAssignments + '&next=2'
$Script:HttpResponses[$RootAssignments] = @{ value = @(); nextLink = $RootPage }
$Script:HttpResponses[$RootPage] = @{ value = @() }
$Script:AzureOtherTenantId = 'dddddddd-dddd-dddd-dddd-dddddddddddd'
$Script:AzureOtherTenantAssignment.Scope = "/subscriptions/eeeeeeee-eeee-eeee-eeee-eeeeeeeeeeee"
$AzureRows = @(Get-PermissionAuditAzureRows -Paths $Paths -Profile $Profile)
$AzureAssignments = @($AzureRows | Where-Object { $_.RecordType -eq 'Assignment' })
Assert-True ($AzureAssignments.Count -eq 1 -and $AzureAssignments[0].Scope -eq $RootScope -and $AzureAssignments[0].AssignedPrincipalId -eq $Parent.id -and $AzureAssignments[0].Conditions -eq 'example condition') 'Tenant root Reader must be discovered with nested access path, original scope, conditions, pagination, and no duplicates from subscription inheritance.'
Assert-True ($Script:AzureIAMInventory.Count -eq 2 -and @($Script:AzureIAMInventory | Where-Object { $_.TenantId -eq $Script:AzureOtherTenantId }).Count -eq 1) 'Azure inventory must include assignments from all visible tenants while only matching Graph-tenant assignments to PIM groups.'
Assert-True (@($AzureRows | Where-Object { $_.RecordType -eq 'Coverage' -and $_.Status -eq 'Collected' -and $_.Scope -match [regex]::Escape($SecondSubscriptionScope) }).Count -gt 0) 'Azure must query all visible subscriptions in the connected tenant.'
$Script:HttpResponses[$RootPage].nextLink = $RootPage
Assert-Fails { Get-PermissionAuditHttpCollection -Uri $RootAssignments -Service 'Azure resource RBAC' -Profile $Profile } 'repeated'
$Script:HttpResponses[$RootPage].Remove('nextLink')
$Script:HttpResponses[$RootAssignments].nextLink = 'https://untrusted.example.invalid/page'
Assert-Fails { Get-PermissionAuditHttpCollection -Uri $RootAssignments -Service 'Azure resource RBAC' -Profile $Profile } 'Invalid'
$Script:HttpResponses[$RootAssignments].nextLink = $RootPage
Assert-True (-not ($Script:HttpCalls -contains 'https://untrusted.example.invalid/page')) 'Authentication must not be forwarded to an untrusted pagination host.'

# ==================================================
# ^^^^^ Azure Pagination and Root Scope ^^^^^
# ==================================================

# ==================================================
# MARK: Service Roles and Failure Isolation
# ==================================================

function Get-PIMCRoleGroup
{
    param($ResultSize, $ErrorAction)
    [pscustomobject]@{ Identity = 'PurviewReaders'; Name = 'Purview Readers'; Guid = '66666666-6666-6666-6666-666666666666'; Roles = @('Purview Admin', 'Insider Risk Management Admin', 'Content Explorer Content Viewer'); AdministrativeUnits = @('unit-1') }
}
function Get-PIMCRoleGroupMember
{
    param($Identity, $ResultSize, $ErrorAction)
    [pscustomobject]@{ ExchangeObjectId = $Script:TestGroupId; Name = 'PIM-Example'; DisplayName = 'Different display name' }
}
$PurviewRows = @(Get-PermissionAuditComplianceRows -Groups $Groups -Prefix 'PIMC')
Assert-True ($PurviewRows.Count -eq 3 -and $PurviewRows[2].RoleName -eq 'Content Explorer Content Viewer' -and
    $PurviewRows[0].GroupId -eq $Group.id -and $PurviewRows[0].Scope -eq 'Administrative units: unit-1' -and
    $PurviewRows[0].AssignmentState -match 'name match' -and $Script:PurviewRoleInventory[0].MatchStatus -eq 'Member name match') 'Purview must preserve each role and scope while explicitly marking the PIM group name match as unverified identity.'
function Get-PIMXRoleGroup
{
    param($ResultSize, $ErrorAction)
    [pscustomobject]@{ Identity = 'ExchangeReaders'; Name = 'Exchange Readers' }
}
function Get-PIMXRoleGroupMember
{
    param($Identity, $ResultSize, $ErrorAction)
    [pscustomobject]@{ ExternalDirectoryObjectId = $Parent.id }
}
function Get-PIMXManagementRoleAssignment
{
    param($RoleAssignee, $ErrorAction)
    if ($RoleAssignee -eq 'ExchangeReaders')
    {
        [pscustomobject]@{ Identity = 'exchange-assignment'; Role = 'View-Only Recipients'; RecipientReadScope = 'Organization'; Enabled = $false }
    }
}
$ExchangeRows = @(Get-PermissionAuditExchangeRows -Paths $Paths -Prefix 'PIMX')
Assert-True ($ExchangeRows.Count -eq 1 -and $ExchangeRows[0].AccessPath -match 'Exchange role group' -and $ExchangeRows[0].AssignmentState -match 'Disabled' -and $ExchangeRows[0].AssignedPrincipalId -eq $Parent.id) 'Exchange must find role-group membership through a supported parent security group without presenting disabled assignments as active.'
$Script:GraphResponses['https://graph.microsoft.com/beta/roleManagement/defender/roleDefinitions'] = @{ value = @(@{ id = 'defender-reader'; displayName = 'Security Reader' }) }
$Script:GraphResponses['https://graph.microsoft.com/beta/roleManagement/defender/roleAssignments'] = @{ value = @(@{ id = 'defender-assignment'; roleDefinitionId = 'defender-reader'; principalIds = @($Group.id, $Other.id); appScopeIds = @('/workloads/example'); directoryScopeIds = @() }) }
$DefenderRows = @(Get-PermissionAuditDefenderRows -Groups $Groups)
Assert-True ($DefenderRows.Count -eq 2 -and $DefenderRows[0].Scope -eq '/workloads/example') 'Defender must handle multiple principals and actual app scopes.'
$TeamRows = @(Get-PermissionAuditTeamsRows -Groups $Groups)
Assert-True ($TeamRows.Count -eq 1 -and $TeamRows[0].GroupId -eq $Other.id -and $TeamRows[0].AssignmentState -match 'not an RBAC grant') 'Teams must distinguish a backing group from an assigned security-group RBAC grant.'

# A service that emits one row and then fails must not publish that incomplete service's assignments.
function Get-PermissionAuditEntraRows
{
    param($Groups)
    New-PermissionAuditRow -Group $Groups[0] -Service 'Entra directory roles' -RoleName 'Unverified partial role'
    throw 'Directory query failed'
}
$Collected = @(Invoke-PermissionAuditCollectors -Groups $Groups -Paths $Paths -Services @('Entra directory roles', 'Teams permissions') -Context $Context)
Assert-True (@($Collected | Where-Object { $_.Service -eq 'Entra directory roles' -and $_.RecordType -eq 'Assignment' }).Count -eq 0) 'Failed service must discard its partial assignments.'
Assert-True (@($Collected | Where-Object { $_.Service -eq 'Entra directory roles' -and $_.Status -eq 'Not audited' -and $_.Details -match 'Directory query failed' }).Count -eq 1) 'Failed service must export a meaningful coverage error.'
Assert-True (@($Collected | Where-Object { $_.Service -eq 'Teams permissions' -and $_.RecordType -eq 'Assignment' }).Count -eq 1) 'A failed service must not prevent independent collectors.'
. ([scriptblock]::Create($Definitions['Get-PermissionAuditEntraRows']))
Assert-Fails { Invoke-PermissionAuditRead -Service 'Example' -Operation 'Read example' -Action { throw 'Read failed' } } 'Read failed'
Assert-True ($Script:ReportApiRequests[$Script:ReportApiRequests.Count - 1].Outcome -eq 'Failed') 'Read failures must remain in diagnostics.'

# ==================================================
# ^^^^^ Service Roles and Failure Isolation ^^^^^
# ==================================================

# ==================================================
# MARK: Connection Boundaries and Additional Services
# ==================================================

function Get-Module
{
    param([switch]$ListAvailable, $Name)
    if ($Name -ne 'ImportExcel') { [pscustomobject]@{ Name = $Name; Version = [version]'3.2.0' } }
}
function Import-Module { param($Name, $MinimumVersion, $ErrorAction) }
$Script:ConnectedAzure = $Profile
function Get-AzContext { param($ErrorAction) return $Script:ConnectedAzure }
function Connect-AzAccount { throw 'Unexpected Azure sign-in in an offline test.' }
$VerifiedProfile = Connect-PermissionAuditAzure -Context $Context
Assert-True ($VerifiedProfile.Tenant.Id -eq $TenantId -and $Script:PermissionAuditConnections[0].TenantId -eq $TenantId) 'Azure connection must retain a verified tenant snapshot.'
$Script:ConnectedAzure = $null
$Script:ExpectedAzureProfile = $Profile
$Script:AzureLoginConfiguration = $null
function Update-AzConfig
{
    [CmdletBinding()]
    param($LoginExperienceV2, $Scope)
    $Script:AzureLoginConfiguration = "$LoginExperienceV2/$Scope"
}
function Connect-AzAccount
{
    [CmdletBinding()]
    param($Tenant, $Scope, [switch]$SkipContextPopulation)
    Assert-True ($Script:AzureLoginConfiguration -eq 'Off/Process' -and $Tenant -eq $TenantId -and
        $Scope -eq 'Process' -and $SkipContextPopulation) 'Azure login must disable the subscription picker only for this process and stay bound to the Graph tenant without populating a single-subscription context.'
    $Script:ConnectedAzure = $Script:ExpectedAzureProfile
}
$VerifiedProfile = Connect-PermissionAuditAzure -Context $Context
Assert-True ($VerifiedProfile.Tenant.Id -eq $TenantId) 'An Azure sign-in without the subscription picker must still verify the returned tenant.'
$Script:ServiceConnections = @([pscustomobject]@{
    ModulePrefix = 'PIMC'; ModuleName = 'ExchangeOnlineManagement'; State = 'Connected'; TenantID = 'wrong-tenant'
    IsEopSession = $true; UserPrincipalName = $Context.Account; ConnectionUri = 'https://example.ps.compliance.protection.outlook.com'
})
function Get-ConnectionInformation { param($ErrorAction) return $Script:ServiceConnections }
function Get-Command
{
    [CmdletBinding()]
    param($Name, [switch]$ListImported, $CommandType)
    if ($Name -in @('Get-PIMCRoleGroup', 'Get-PIMCRoleGroupMember'))
    {
        [pscustomobject]@{
            Name = $Name
            ModuleName = 'ExchangeOnlineManagement'
            Module = [pscustomobject]@{ Path = 'C:\Modules\ExchangeOnlineManagement.psd1' }
        }
    }
    else { Microsoft.PowerShell.Core\Get-Command @PSBoundParameters }
}
function Connect-IPPSSession { param($UserPrincipalName, $Prefix, [switch]$ShowBanner, $ErrorAction) }
Assert-Fails { Connect-PermissionAuditExchange -Context $Context -Compliance } 'Cannot verify'
$Script:ServiceConnections[0].TenantID = $TenantId
Assert-True ((Connect-PermissionAuditExchange -Context $Context -Compliance) -eq 'PIMC') 'Purview must use its dedicated prefix with verified tenant and service type.'
$Script:ServiceConnections[0].IsEopSession = $false
Assert-Fails { Connect-PermissionAuditExchange -Context $Context -Compliance } 'Cannot verify'
$Script:ServiceConnections[0].IsEopSession = $true
$OriginalGraphContext = $Script:TestGraphContext
$Script:TestGraphContext = [pscustomobject]@{ TenantId = 'wrong-tenant'; Account = $Context.Account; Environment = 'Global'; Scopes = $Context.Scopes }
Assert-Fails { Request-PermissionAuditGraphScopes -ExpectedContext $Context -Scopes @() } 'changed'
$Script:TestGraphContext = $OriginalGraphContext

$Script:GraphResponses['https://graph.microsoft.com/v1.0/sites/root?$select=webUrl'] = @{ webUrl = 'https://example.sharepoint.com' }
function Connect-SPOService { param($Url, $ErrorAction) $Script:ConnectedSharePointUrl = $Url }
function Get-SPOSite
{
    param($Limit, $ErrorAction)
    [pscustomobject]@{ Url = 'https://example.sharepoint.com/sites/good' }
    [pscustomobject]@{ Url = 'https://example.sharepoint.com/sites/denied' }
}
function Get-SPOSiteGroup
{
    param($Site, $Limit, $ErrorAction)
    if ($Site -match '/denied$') { throw 'Site access denied' }
    [pscustomobject]@{ Id = 1; Title = 'Site Readers'; Roles = @('Read', 'Edit') }
}
function Get-SPOUser
{
    param($Site, $Group, $Limit, $ErrorAction)
    [pscustomobject]@{ LoginName = 'c:0t.c|tenant|33333333-3333-3333-3333-333333333333' }
    [pscustomobject]@{ LoginName = 'c:0o.c|federateddirectoryclaimprovider|22222222-2222-2222-2222-222222222222' }
    [pscustomobject]@{ LoginName = 'i:0#.f|membership|user@example.invalid' }
}
Assert-Fails { Get-PermissionAuditSharePointRows -Paths $Paths -AdminUrl 'https://other-admin.sharepoint.com' } 'admin URL must'
$SharePointRows = @(Get-PermissionAuditSharePointRows -Paths $Paths -AdminUrl 'https://example-admin.sharepoint.com')
$SharePointAssignments = @($SharePointRows | Where-Object { $_.RecordType -eq 'Assignment' })
Assert-True ($SharePointAssignments.Count -eq 2 -and
    ($SharePointAssignments.RoleName -join ',') -eq 'Read,Edit' -and
    $SharePointAssignments[0].AccessPath -match 'SharePoint group Site Readers' -and
    $SharePointAssignments[0].AssignmentId -ne $SharePointAssignments[1].AssignmentId) 'SharePoint must emit each permission level separately and resolve actual tenant security-group claims without inferring grants for unrelated claim types.'
Assert-True (@($SharePointRows | Where-Object { $_.Status -eq 'Not audited' -and $_.Scope -match '/denied$' -and $_.Details -match 'Site access denied' }).Count -eq 1) 'SharePoint site failures must preserve successful sites and explicit failed-site coverage.'
function Get-AzAccessToken
{
    param($ResourceUrl, $TenantId, $DefaultProfile, $ErrorAction)
    if ($ResourceUrl -notin @('https://api.powerplatform.com/', 'https://purview.azure.net', '499b84ac-1321-427f-aa17-267ca6975798')) { throw 'Wrong token audience.' }
    if ($TenantId -ne $Script:TestGraphContext.TenantId -or $DefaultProfile.Tenant.Id -ne $TenantId) { throw 'Wrong token tenant.' }
    [pscustomobject]@{ Token = ConvertTo-SecureString 'offline-mock-token' -AsPlainText -Force }
}
$Script:PowerPlatformMalformed = $false
function Invoke-RestMethod
{
    param($Method, $Uri, $Headers, $ErrorAction)
    if ($Method -ne 'Get' -or $Headers.Authorization -ne 'Bearer offline-mock-token') { throw 'Invalid authenticated read.' }
    if ($Uri -match '/roleDefinitions\?')
    {
        [pscustomobject]@{ value = @([pscustomobject]@{ roleDefinitionId = 'pp-reader'; roleDefinitionName = 'Power Platform reader' }) }
    }
    elseif ($Script:PowerPlatformMalformed)
    {
        [pscustomobject]@{ value = @([pscustomobject]@{ roleDefinitionId = 'pp-reader'; permissions = @('Read') }) }
    }
    else
    {
        [pscustomobject]@{ value = @([pscustomobject]@{ principalObjectId = $Script:TestGroupId; roleAssignmentId = 'pp-assignment'; scope = "/tenants/$TenantId"; roleDefinitionId = 'pp-reader' }) }
    }
}
$PowerPlatformRows = @(Get-PermissionAuditPowerPlatformRows -Groups $Groups -Profile $Profile)
Assert-True ($PowerPlatformRows.Count -eq 1 -and $PowerPlatformRows[0].RoleName -eq 'Power Platform reader' -and $PowerPlatformRows[0].Scope -eq "/tenants/$TenantId") 'Power Platform must retain the role name, principal, and original scope using the proper token audience.'
$Script:PowerPlatformMalformed = $true
Assert-Fails { Get-PermissionAuditPowerPlatformRows -Groups $Groups -Profile $Profile } 'incomplete assignment'
Assert-True (-not (($Script:ReportApiRequests | ConvertTo-Json -Depth 6) -match 'offline-mock-token')) 'Service diagnostics must not contain bearer tokens.'
$SavedApiRequests = $Script:ReportApiRequests.ToArray()
$SavedServiceConnections = $Script:PermissionAuditConnections.ToArray()

# ==================================================
# ^^^^^ Connection Boundaries and Additional Services ^^^^^
# ==================================================

# ==================================================
# MARK: Expanded Role Collectors
# ==================================================

$IntuneRoleDefinitionsUri = 'https://graph.microsoft.com/v1.0/deviceManagement/roleDefinitions'
$IntuneRoleAssignmentsUri = 'https://graph.microsoft.com/beta/deviceManagement/roleDefinitions/intune-role/roleAssignments'
$IntuneAssignmentUri = 'https://graph.microsoft.com/beta/deviceManagement/roleAssignments/intune-assignment'
$Script:GraphResponses['https://graph.microsoft.com/beta/deviceManagement/roleScopeTags'] = @{ value = @() }
$Script:GraphResponses[$IntuneRoleDefinitionsUri] = @{ value = @(
    @{ id = 'intune-role'; displayName = 'Help Desk Operator'; isBuiltIn = $true }
) }
$Script:GraphResponses[$IntuneRoleAssignmentsUri] = @{ value = @(
    @{ id = 'intune-assignment'; displayName = 'Helpdesk assignment' }
) }
$IntuneAssignment = @{
    id = 'intune-assignment'; displayName = 'Helpdesk assignment'
    members = @($Group.id); resourceScopes = @($Parent.id); scopeType = 'resourceScopes'; roleScopeTagIds = @()
}
$Script:GraphResponses[$IntuneAssignmentUri] = $IntuneAssignment
$Script:GraphResponses["https://graph.microsoft.com/v1.0/directoryObjects/$($Group.id)"] = @{
    id = $Group.id; displayName = $Group.displayName; '@odata.type' = '#microsoft.graph.group'
}
$Script:GraphResponses["https://graph.microsoft.com/v1.0/directoryObjects/$($Parent.id)"] = @{
    id = $Parent.id; displayName = $Parent.displayName; '@odata.type' = '#microsoft.graph.group'
}
$IntuneRows = @(Get-PermissionAuditIntuneRows -Groups @($Group))
Assert-True ($IntuneRows.Count -eq 1 -and $IntuneRows[0].RoleName -eq 'Help Desk Operator' -and
    $IntuneRows[0].AssignedPrincipalId -eq $Group.id -and $IntuneRows[0].Scope -match 'Scope groups: Parent') 'Intune must match role member groups, never mistake resource scope groups for administrators.'
$Script:GraphResponses[$IntuneAssignmentUri].resourceScopes = @()
$IntuneUnscoped = @(Get-PermissionAuditIntuneRows -Groups @($Group))
Assert-True ($IntuneUnscoped[0].Scope -match 'not returned' -and $IntuneUnscoped[0].Scope -notmatch 'tenant-wide') 'Missing Intune resource scopes must remain explicitly unknown.'
$Script:GraphResponses.Remove($IntuneAssignmentUri)
$IntunePartial = @(Get-PermissionAuditIntuneRows -Groups @($Group))
Assert-True (@($IntunePartial | Where-Object { $_.RecordType -eq 'Coverage' -and $_.Status -eq 'Partial' }).Count -eq 1 -and
    @($IntunePartial | Where-Object { $_.RecordType -eq 'Assignment' }).Count -eq 0) 'Intune assignment-detail failures must be explicit and must not invent a group assignment.'
$Script:GraphResponses[$IntuneAssignmentUri] = $IntuneAssignment
$CloudRoot = 'https://graph.microsoft.com/beta/roleManagement/cloudPc'
$Script:GraphResponses["$CloudRoot/roleDefinitions"] = @{ value = @(@{ id = 'cloud-reader'; displayName = 'Cloud PC Reader' }) }
$Script:GraphResponses["$CloudRoot/roleAssignments"] = @{ value = @(@{ id = 'cloud-assignment'; roleDefinitionId = 'cloud-reader'; principalIds = @($Group.id, $Other.id); directoryScopeIds = @('/'); appScopeIds = @('/scope/example') }) }
$CloudRows = @(Get-PermissionAuditCloudPcRows -Groups $Groups)
Assert-True ($CloudRows.Count -eq 2 -and $CloudRows[0].RoleName -eq 'Cloud PC Reader' -and $CloudRows[0].Scope -eq '/; /scope/example') 'Cloud PC must support multiple group principals and preserve both provider scope types.'
$Expanded = @(Invoke-PermissionAuditCollectors -Groups $Groups -Paths $Paths -Services @('Microsoft Intune RBAC', 'Windows 365 / Cloud PC RBAC') -Context $Context)
Assert-True (@($Expanded | Where-Object { $_.RecordType -eq 'Assignment' }).Count -eq 3 -and @($Expanded | Where-Object { $_.Status -eq 'Not audited' }).Count -eq 0) 'Dispatcher must request the correct scopes and invoke both new Graph collectors.'

$Script:FabricTenantId = $TenantId
function Connect-PowerBIServiceAccount
{
    param($Environment, $ErrorAction)
    if ($Environment -ne 'Public') { throw 'Unexpected Power BI environment.' }
    [pscustomobject]@{ TenantId = $Script:FabricTenantId; UserName = 'audit@example.invalid' }
}
function Get-PowerBIWorkspace
{
    param($Scope, [switch]$All, $ErrorAction)
    if ($Scope -ne 'Organization' -or -not $All) { throw 'Workspace enumeration must not truncate to default page size.' }
    [pscustomobject]@{ Id = 'workspace-good'; Name = 'Finance' }
    [pscustomobject]@{ Id = 'workspace-denied'; Name = 'Restricted' }
}
function Invoke-PowerBIRestMethod
{
    param($Url, $Method, $ErrorAction)
    if ($Method -ne 'Get') { throw 'Unexpected Power BI mutation.' }
    if ($Url -match 'workspace-denied') { throw 'Workspace access denied' }
    @{ value = @(
        @{ principalType = 'Group'; graphId = $Script:TestGroupId; groupUserAccessRight = 'Admin' },
        @{ principalType = 'User'; graphId = $Script:TestGroupId; groupUserAccessRight = 'Admin' }
    ) } | ConvertTo-Json -Depth 5
}
$FabricRows = @(Get-PermissionAuditFabricRows -Groups $Groups -Context $Context)
Assert-True (@($FabricRows | Where-Object { $_.RecordType -eq 'Assignment' -and $_.RoleName -eq 'Admin' -and $_.RoleGroup -eq 'Finance' }).Count -eq 1 -and
    @($FabricRows | Where-Object { $_.Status -eq 'Not audited' -and $_.Scope -match 'workspace-denied' }).Count -eq 1) 'Fabric must retain good workspace group roles, ignore users and expose failed workspace queries.'
$Script:FabricTenantId = 'wrong-tenant'
Assert-Fails { Get-PermissionAuditFabricRows -Groups $Groups -Context $Context } 'different or unverifiable tenant'
$Script:FabricTenantId = $TenantId

$Script:WebResponses = @{}
$Script:WebCalls = [System.Collections.Generic.List[string]]::new()
function Invoke-WebRequest
{
    param([switch]$UseBasicParsing, $Method, $Uri, $MaximumRedirection, $Headers, $ErrorAction)
    if ($Method -ne 'Get' -or $Headers.Authorization -ne 'Bearer offline-mock-token' -or $MaximumRedirection -ne 0) { throw 'Unsafe authenticated web request.' }
    $Script:WebCalls.Add($Uri)
    if (-not $Script:WebResponses.ContainsKey($Uri)) { throw "Unexpected web read: $Uri" }
    $Response = $Script:WebResponses[$Uri]
    [pscustomobject]@{ Content = $Response.Body | ConvertTo-Json -Depth 20 -Compress; Headers = $Response.Headers }
}
Assert-Fails { Get-PermissionAuditEndpoints -Text 'https://dev.azure.com/org?secret=example' -Kind AzureDevOps } 'Invalid'
Assert-Fails { Get-PermissionAuditEndpoints -Text 'https://untrusted.invalid/org' -Kind AzureDevOps } 'must be'
Assert-Fails { Get-PermissionAuditEndpoints -Text 'https://account.purview.azure.com/path' -Kind Purview } 'must be'
Assert-True (@(Get-PermissionAuditEndpoints -Text 'https://dev.azure.com/example; https://dev.azure.com/example/' -Kind AzureDevOps).Count -eq 1) 'Endpoint lists must normalize and deduplicate explicitly supplied organizations.'

$DevOpsRoot = 'https://dev.azure.com/example'
$DevOpsGraph = 'https://vssps.dev.azure.com/example'
$DevOpsGroupUri = "$DevOpsGraph/_apis/graph/groups?api-version=7.1-preview.1"
$Script:WebResponses[$DevOpsGroupUri] = @{ Body = @{ value = @(@{ origin = 'aad'; originId = $Group.id; descriptor = 'aad.root' }) }; Headers = @{ 'X-MS-ContinuationToken' = 'page2' } }
$Script:WebResponses["$DevOpsGroupUri&continuationToken=page2"] = @{ Body = @{ value = @(@{ origin = 'vsts'; originId = 'local'; descriptor = 'vssgp.parent' }) }; Headers = @{} }
foreach ($Descriptor in @('aad.root', 'vssgp.parent'))
{
    $Script:WebResponses["$DevOpsGraph/_apis/identities?subjectDescriptors=$Descriptor&queryMembership=None&api-version=7.1"] = @{
        Body = @{ value = @(@{ descriptor = "Legacy;$Descriptor"; subjectDescriptor = $Descriptor }) }; Headers = @{}
    }
    $Container = if ($Descriptor -eq 'aad.root') { 'vssgp.parent' } else { 'aad.root' }
    $Script:WebResponses["$DevOpsGraph/_apis/graph/memberships/${Descriptor}?direction=up&depth=1&api-version=7.1-preview.1"] = @{
        Body = @{ value = @(@{ memberDescriptor = $Descriptor; containerDescriptor = $Container }) }; Headers = @{}
    }
}
$Actions = @(@{ bit = 1; name = 'Read'; displayName = 'Read' }, @{ bit = 2; name = 'Write'; displayName = 'Write' })
$Script:WebResponses["$DevOpsRoot/_apis/securitynamespaces?api-version=7.1"] = @{
    Body = @{ value = @(@{ namespaceId = 'namespace-good'; name = 'Project'; actions = $Actions }, @{ namespaceId = 'namespace-denied'; name = 'Denied'; actions = $Actions }) }; Headers = @{}
}
foreach ($Descriptor in @('aad.root', 'vssgp.parent'))
{
    $Legacy = "Legacy;$Descriptor"
    $Encoded = [uri]::EscapeDataString($Legacy)
    $Allow = if ($Descriptor -eq 'vssgp.parent') { 1 } else { 0 }
    $Deny = if ($Descriptor -eq 'vssgp.parent') { 2 } else { 0 }
    $Script:WebResponses["$DevOpsRoot/_apis/accesscontrollists/namespace-good?descriptors=$Encoded&includeExtendedInfo=true&api-version=7.1"] = @{
        Body = @{ value = @(@{ token = 'project-token'; inheritPermissions = $true; acesDictionary = @{ $Legacy = @{ descriptor = $Legacy; allow = $Allow; deny = $Deny; extendedInfo = @{ effectiveAllow = $Allow; effectiveDeny = $Deny } } } }) }; Headers = @{}
    }
}
$DevOpsRows = @(Get-PermissionAuditDevOpsRows -Groups $Groups -Profile $Profile -Endpoints $DevOpsRoot)
$DevOpsAssignments = @($DevOpsRows | Where-Object { $_.RecordType -eq 'Assignment' })
Assert-True ($DevOpsAssignments.Count -eq 2 -and $DevOpsAssignments[0].AccessPath -match 'aad.root -> vssgp.parent' -and
    $DevOpsAssignments[0].AssignedPrincipalId -eq 'Legacy;vssgp.parent' -and @($DevOpsAssignments | Where-Object { $_.AssignmentState -eq 'Deny recorded' }).Count -eq 1) 'DevOps must resolve Graph to legacy descriptors, terminate parent cycles and distinguish allow from deny bits.'
Assert-True ($Script:WebCalls.Contains("$DevOpsGroupUri&continuationToken=page2") -and @($DevOpsRows | Where-Object { $_.Status -eq 'Not audited' -and $_.Scope -match 'Denied' }).Count -eq 1) 'DevOps header pagination and independent namespace failures must be retained.'
$ParentAclUri = "$DevOpsRoot/_apis/accesscontrollists/namespace-good?descriptors=$([uri]::EscapeDataString('Legacy;vssgp.parent'))&includeExtendedInfo=true&api-version=7.1"
$Script:WebResponses[$ParentAclUri].Body.value[0].acesDictionary['Legacy;vssgp.parent'].allow = 4
$UnknownDevOpsBits = @(Get-PermissionAuditDevOpsRows -Groups $Groups -Profile $Profile -Endpoints $DevOpsRoot)
Assert-True (@($UnknownDevOpsBits | Where-Object { $_.RecordType -eq 'Assignment' }).Count -eq 0 -and
    @($UnknownDevOpsBits | Where-Object { $_.Status -eq 'Not audited' -and $_.Details -match 'permission bits not described' }).Count -eq 1) 'Unknown DevOps permission bits must invalidate that namespace instead of silently omitting permissions or publishing partial grants.'
$Script:WebResponses[$ParentAclUri].Body.value[0].acesDictionary['Legacy;vssgp.parent'].allow = 1
$Script:WebResponses["$DevOpsGroupUri&continuationToken=page2"].Headers = @{ 'X-MS-ContinuationToken' = 'page2' }
Assert-Fails { Get-PermissionAuditWebCollection -Uri $DevOpsGroupUri -Service DevOps -Profile $Profile -Audience '499b84ac-1321-427f-aa17-267ca6975798' } 'pagination URL'
$Script:WebResponses["$DevOpsGroupUri&continuationToken=page2"].Headers = @{}
$Script:WebResponses[$DevOpsGroupUri].Headers = @{}
$Script:WebResponses[$DevOpsGroupUri].Body.nextLink = 'https://untrusted.invalid/steal'
Assert-Fails { Get-PermissionAuditWebCollection -Uri $DevOpsGroupUri -Service DevOps -Profile $Profile -Audience '499b84ac-1321-427f-aa17-267ca6975798' } 'pagination URL'
$Script:WebResponses[$DevOpsGroupUri].Body.nextLink = 'https://vssps.dev.azure.com/other/_apis/graph/groups'
Assert-Fails { Get-PermissionAuditWebCollection -Uri $DevOpsGroupUri -Service DevOps -Profile $Profile -Audience '499b84ac-1321-427f-aa17-267ca6975798' } 'pagination URL'
$Script:WebResponses[$DevOpsGroupUri].Body.Remove('nextLink')
$Script:WebResponses[$DevOpsGroupUri].Headers = @{ 'X-MS-ContinuationToken' = 'page2' }

$PurviewEndpoint = 'https://example.purview.azure.com'
$MetadataRolesUri = "$PurviewEndpoint/policyStore/metadataRoles?api-version=2021-07-01-preview"
$MetadataPoliciesUri = "$PurviewEndpoint/policyStore/metadataPolicies?api-version=2021-07-01-preview"
$Script:WebResponses[$MetadataRolesUri] = @{ Body = @{ values = @(@{ id = 'metadata-reader'; name = 'reader'; properties = @{ friendlyName = 'Data Reader' } }) }; Headers = @{} }
$PrincipalClause = @{ attributeName = 'principal.microsoft.groups'; attributeValueIncludedIn = @($Group.id) }
$RoleClause = @{ attributeName = 'derived.purview.role'; attributeValueIncludes = 'metadata-reader'; fromRule = 'metadata-reader' }
$InheritedClause = @{ attributeName = 'derived.purview.permission'; fromRule = 'parent-rule'; attributeValueIncludes = 'parent-rule' }
$ExcludedClause = @{ attributeName = 'principal.microsoft.id'; attributeValueExcludedIn = @($Group.id) }
$Policy = @{ id = 'policy1'; properties = @{ collection = @{ referenceName = 'collection1' }; parentCollectionName = 'parent'; attributeRules = @(
    @{ id = 'reader-rule'; dnfCondition = @(@($PrincipalClause, $RoleClause), @($InheritedClause), @($ExcludedClause, $RoleClause)) }
) } }
$Script:WebResponses[$MetadataPoliciesUri] = @{ Body = @{ values = @($Policy); nextLink = "$PurviewEndpoint/policyStore/metadataPolicies?next=2" }; Headers = @{} }
$Script:WebResponses["$PurviewEndpoint/policyStore/metadataPolicies?next=2"] = @{ Body = @{ values = @() }; Headers = @{} }
$DataMapRows = @(Get-PermissionAuditPurviewDataMapRows -Groups $Groups -Profile $Profile -Endpoints $PurviewEndpoint)
$DataMapAssignments = @($DataMapRows | Where-Object { $_.RecordType -eq 'Assignment' })
Assert-True ($DataMapAssignments.Count -eq 1 -and $DataMapAssignments[0].RoleName -eq 'Data Reader' -and $DataMapAssignments[0].Scope -eq "$PurviewEndpoint/collections/collection1" -and
    $DataMapAssignments[0].Conditions -match 'principal.microsoft.groups' -and $DataMapAssignments[0].AssignmentState -match 'policy observed') 'Purview must match group clauses, resolve metadata roles and retain DNF conditions without inventing inherited/excluded grants.'
$PortalEndpoint = 'https://api.purview-service.microsoft.com'
$Script:WebResponses["$PortalEndpoint/policystore/metadataroles?api-version=2021-07-01"] = @{ Body = $Script:WebResponses[$MetadataRolesUri].Body; Headers = @{} }
$Script:WebResponses["$PortalEndpoint/policystore/metadataPolicies?api-version=2021-07-01"] = @{ Body = @{ values = @($Policy) }; Headers = @{} }
$PortalRows = @(Get-PermissionAuditPurviewDataMapRows -Groups $Groups -Profile $Profile -Endpoints $PortalEndpoint)
Assert-True (@($PortalRows | Where-Object { $_.RecordType -eq 'Assignment' -and $_.Scope -eq "$PortalEndpoint/collections/collection1" }).Count -eq 1) 'The documented new Purview portal endpoint must use its supported policy API version and path.'
$Script:WebResponses[$MetadataRolesUri].Body = @{ value = @() }
$FailedDataMap = @(Get-PermissionAuditPurviewDataMapRows -Groups $Groups -Profile $Profile -Endpoints $PurviewEndpoint)
Assert-True ($FailedDataMap.Count -eq 1 -and $FailedDataMap[0].Status -eq 'Not audited' -and $FailedDataMap[0].Details -match 'invalid values collection') 'Malformed Purview collection envelopes must fail explicitly, not masquerade as zero permissions.'
$Script:WebResponses[$MetadataRolesUri].Body = @{ values = @(@{ id = 'metadata-reader'; name = 'reader'; properties = @{ friendlyName = 'Data Reader' } }) }
$EndpointDispatch = @(Invoke-PermissionAuditCollectors -Groups $Groups -Paths $Paths -Services @('Azure DevOps permissions', 'Purview Data Map / catalog roles', 'Fabric / Power BI workspace roles') -Context $Context -DevOpsEndpoints $DevOpsRoot -PurviewEndpoints $PurviewEndpoint)
Assert-True (@($EndpointDispatch | Where-Object { $_.RecordType -eq 'Assignment' }).Count -eq 4) 'Dispatcher must pass entered endpoint lists and verified contexts to all new service collectors.'
Assert-True (-not (($Script:ReportApiRequests | ConvertTo-Json -Depth 6) -match 'offline-mock-token')) 'Expanded HTTP collectors must keep tokens out of recorded diagnostics.'
Assert-True (@($Script:ReportApiRequests | Where-Object { $_.Uri -match 'continuationToken=\[REDACTED\]' }).Count -gt 0 -and
    @($Script:ReportApiRequests | Where-Object { $_.Uri -match 'continuationToken=page2' }).Count -eq 0) 'DevOps continuation tokens must be redacted in reusable API diagnostics.'
$SavedApiRequests = $Script:ReportApiRequests.ToArray()
$SavedServiceConnections = $Script:PermissionAuditConnections.ToArray()

# ==================================================
# ^^^^^ Expanded Role Collectors ^^^^^
# ==================================================

# ==================================================
# MARK: Permission Audit GUI Layout
# ==================================================

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::SetUnhandledExceptionMode([System.Windows.Forms.UnhandledExceptionMode]::ThrowException)
foreach ($Name in @('Add-UiLabel', 'Add-UiTextBox', 'Set-UiButtonStyle', 'Set-UiStatusColor', 'Update-UiTabBackground', 'Set-UiTheme'))
{
    $Function = $Ast.Find({ param($Node) $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $Node.Name -eq $Name }, $true)
    . ([scriptblock]::Create($Function.Extent.Text))
}
$ServicesAssignment = $Ast.Find({
    param($Node)
    $Node -is [System.Management.Automation.Language.AssignmentStatementAst] -and $Node.Left.Extent.Text -eq '$Script:PermissionAuditServices'
}, $true)
. ([scriptblock]::Create($ServicesAssignment.Extent.Text))
$OptionalServicesAssignment = $Ast.Find({
    param($Node)
    $Node -is [System.Management.Automation.Language.AssignmentStatementAst] -and $Node.Left.Extent.Text -eq '$Script:PermissionAuditOptionalServices'
}, $true)
. ([scriptblock]::Create($OptionalServicesAssignment.Extent.Text))
$Source = [System.IO.File]::ReadAllText($ScriptPath)
$Script:DarkMode = $false
$Start = $Source.IndexOf('$Script:MainForm = New-Object System.Windows.Forms.Form')
$End = $Source.IndexOf('# ^^^^^ Main Window and Connection Controls ^^^^^', $Start)
. ([scriptblock]::Create($Source.Substring($Start, $End - $Start)))
try
{
    foreach ($Title in @('Create one group', 'Bulk create', 'Assignments'))
    {
        $Tab = New-Object System.Windows.Forms.TabPage
        $Tab.Text = $Title
        $Script:TabControl.TabPages.Add($Tab)
    }
    $Start = $Source.IndexOf('$PermissionAuditTab = New-Object System.Windows.Forms.TabPage')
    $End = $Source.IndexOf('# ^^^^^ Permission Audit Tab ^^^^^', $Start)
    . ([scriptblock]::Create($Source.Substring($Start, $End - $Start)))
    $Start = $Source.IndexOf('# MARK: Permission Audit Selection Events')
    $End = $Source.IndexOf('# ^^^^^ Permission Audit Selection Events ^^^^^', $Start)
    . ([scriptblock]::Create($Source.Substring($Start, $End - $Start)))
    $Script:TabControl.SelectedTab = $PermissionAuditTab
    [void]$Script:MainForm.Handle
    [void]$Script:TabControl.Handle
    [void]$PermissionAuditTab.Handle
    [void]$Script:PermissionAuditServiceList.Handle
    $Script:DarkMode = $true
    $Script:TabControl.SelectedIndex = 0
    $Script:TabControl.SelectedTab = $PermissionAuditTab
    Assert-True ($TabBackgroundPanel.Width -gt 0 -and
        $TabBackgroundPanel.Left -gt $Script:TabControl.Left) 'Tab selection must update the dark background without a GUI callback error.'
    $Script:DarkMode = $false
    Update-UiTabBackground -TabControl $Script:TabControl -Panel $TabBackgroundPanel -Dark $false
    foreach ($Size in @($Script:MainForm.MinimumSize, (New-Object System.Drawing.Size(1040, 970))))
    {
        $Script:MainForm.Size = $Size
        $Script:MainForm.PerformLayout()
        $Script:TabControl.PerformLayout()
        $PermissionAuditTab.PerformLayout()
        $PermissionAuditLayout.PerformLayout()
        $PermissionAuditHeader.PerformLayout()
        $PermissionAuditFooter.PerformLayout()
        Assert-True ($PermissionAuditLayout.ClientRectangle.Contains($PermissionAuditFooter.Bounds) -and $Script:PermissionAuditLiveGrid.Height -ge 100) "Audit grid/footer must remain accessible at $Size. Layout=$($PermissionAuditLayout.ClientRectangle); Footer=$($PermissionAuditFooter.Bounds); Grid=$($Script:PermissionAuditLiveGrid.Bounds)."
        Assert-True ($Script:TabControl.GetTabRect(3).Right -le $Script:TabControl.Width) "Fourth tab must remain visible at $Size."
        foreach ($Control in $PermissionAuditFooter.Controls)
        {
            Assert-True ($PermissionAuditFooter.ClientRectangle.Contains($Control.Bounds)) "Audit button is clipped at $Size."
        }
        if ($Size.Width -eq 1040)
        {
            Assert-True (-not $PermissionAuditHeader.VerticalScroll.Visible -and -not $PermissionAuditHeader.HorizontalScroll.Visible) 'Audit selections and configuration must not require panel scrolling at the default window size.'
            for ($Index = 0; $Index -lt $Script:PermissionAuditServiceBoxes.Count; $Index++)
            {
                $ServiceRow = $Script:PermissionAuditServiceList.Controls[$Index]
                $ServiceBox = $Script:PermissionAuditServiceBoxes[$Index]
                $Service = [string]$ServiceBox.Tag
                $Caption = $ServiceRow.Controls['ServiceCaption']
                $Marker = $ServiceRow.Controls['ScopeMarker']
                $ExpectedCaption = Get-PermissionAuditDisplayName -Service $Service
                $ExpectedMarker = if ($Service -in @('Teams permissions', 'Fabric / Power BI workspace roles')) { 'Scope' }
                    elseif ($Service -in @('SharePoint site permissions', 'Azure DevOps permissions', 'Purview Data Map / catalog roles')) { 'URL' } else { '' }
                Assert-True ($Script:PermissionAuditServiceList.ClientRectangle.Contains($ServiceRow.Bounds) -and
                    @($ServiceRow.Controls | Where-Object { -not $ServiceRow.ClientRectangle.Contains($_.Bounds) }).Count -eq 0) "Service selection $Index is clipped or requires scrolling."
                Assert-True ($Caption.Text -eq $ExpectedCaption -and -not $Caption.Font.Bold -and $ServiceBox.AccessibleName -eq $ExpectedCaption -and $ServiceBox.Tag -eq $Service) "Service $Index must use the readable caption and accessible name without changing its dispatcher identity."
                Assert-True (($ExpectedMarker -and $Marker.Text -eq $ExpectedMarker -and $Marker.Font.Bold) -or
                    (-not $ExpectedMarker -and $null -eq $Marker)) "Only optional service $Index prefixes should display bold Scope/URL without brackets."
                $CaptionSize = [System.Windows.Forms.TextRenderer]::MeasureText($Caption.Text, $Caption.Font)
                Assert-True ($CaptionSize.Width -le $Caption.Width -and $CaptionSize.Height -le $Caption.Height) "Service caption $Index is truncated inside its audit row."
            }
            foreach ($Control in @($PermissionAuditHeader.Controls | Where-Object Visible))
            {
                Assert-True ($PermissionAuditHeader.ClientRectangle.Contains($Control.Bounds)) 'Visible default audit configuration must fit entirely above the results.'
            }
        }
        else
        {
            Assert-True $PermissionAuditHeader.VerticalScroll.Visible 'Smaller windows must retain scrolling so all audit selections remain accessible.'
        }
    }
    $SelectionBitmap = [System.Drawing.Bitmap]::new($Script:PermissionAuditServiceList.Width, $Script:PermissionAuditServiceList.Height)
    try
    {
        $Script:PermissionAuditServiceList.DrawToBitmap($SelectionBitmap, $Script:PermissionAuditServiceList.ClientRectangle)
    }
    finally { $SelectionBitmap.Dispose() }
    Assert-True (@($Script:PermissionAuditServiceBoxes | Where-Object { $_.Checked }).Count -eq 0 -and
        $Script:PermissionAuditServiceBoxes.Count -eq $Script:PermissionAuditServices.Count -and
        ($Script:PermissionAuditLiveGrid.Columns | ForEach-Object Name) -join ',' -eq 'GroupName,Dashboard/Portal,RoleAssignment') 'GUI must start with every service unchecked while keeping all collectors and live summary columns available.'
    Assert-True (@($Script:PermissionAuditServiceList.Controls | Select-Object -ExpandProperty Name -Unique).Count -eq 3) 'Audit selections must retain three visible columns.'
    Assert-True (($Script:PermissionAuditServices[9..13] -join '|') -eq
        'Fabric / Power BI workspace roles|Teams permissions|SharePoint site permissions|Azure DevOps permissions|Purview Data Map / catalog roles') 'Teams/Fabric must be grouped together after the tenant-level collectors, followed by the three URL-required collectors.'
    $FabricBounds = $Script:PermissionAuditServiceList.Controls[9].Bounds
    $TeamsBounds = $Script:PermissionAuditServiceList.Controls[10].Bounds
    Assert-True ($FabricBounds.X -eq $TeamsBounds.X -and $FabricBounds.Bottom -eq $TeamsBounds.Top) 'Teams/Fabric scope selections must be visually adjacent in the same column.'
    $TeamsRow = $Script:PermissionAuditServiceList.Controls[10]
    $LabelClick = [System.Windows.Forms.Label].GetMethod('OnClick', [System.Reflection.BindingFlags]'Instance,NonPublic')
    [void]$LabelClick.Invoke($TeamsRow.Controls['ServiceCaption'], @([System.EventArgs]::Empty))
    Assert-True ($Script:PermissionAuditServiceBoxes[10].Checked) 'Clicking a service caption must check its associated service.'
    [void]$LabelClick.Invoke($TeamsRow.Controls['ScopeMarker'], @([System.EventArgs]::Empty))
    Assert-True (-not $Script:PermissionAuditServiceBoxes[10].Checked) 'Clicking a bold scope marker must toggle the same service.'
    $Script:PermissionAuditServiceList.Enabled = $false
    [void]$LabelClick.Invoke($TeamsRow.Controls['ScopeMarker'], @([System.EventArgs]::Empty))
    Assert-True (-not $Script:PermissionAuditServiceBoxes[10].Checked) 'Disabled audit selections must not change through label clicks.'
    $Script:PermissionAuditServiceList.Enabled = $true
    foreach ($ServiceBox in $Script:PermissionAuditServiceBoxes)
    {
        $ServiceBox.Checked = $ServiceBox.Tag -eq 'Teams permissions'
    }
    Assert-True ($Script:PermissionAuditServiceBoxes[10].Tag -eq 'Teams permissions' -and $TeamsRow.Controls['ScopeMarker'].Font.Bold -and
        $TeamsRow.Controls['ScopeMarker'].Text -eq 'Scope') 'Selecting an optional collector must retain its bold marker and original dispatcher identifier.'
    $ScopeLegendLabel = $PermissionAuditHint.Controls['Scope']
    $UrlLegendLabel = $PermissionAuditHint.Controls['URL']
    $ScopeDescription = $PermissionAuditHint.Controls['ScopeDescription']
    $UrlDescription = $PermissionAuditHint.Controls['URLDescription']
    Assert-True ($ScopeLegendLabel.Text -eq 'Scope:' -and $ScopeLegendLabel.Font.Bold -and $UrlLegendLabel.Text -eq 'URL:' -and $UrlLegendLabel.Font.Bold -and
        -not $ScopeDescription.Font.Bold -and -not $UrlDescription.Font.Bold) 'Only the Scope and URL words in the legend must be bold; descriptions must retain normal text.'
    Assert-True ($ScopeLegendLabel.Top -eq $ScopeDescription.Top -and $UrlLegendLabel.Top -eq $UrlDescription.Top -and
        $ScopeDescription.Bottom -le $UrlDescription.Top -and $ScopeDescription.Text -match '^Teams/Fabric.*no URL input' -and
        $UrlDescription.Text -match '^SharePoint/DevOps/Purview.*enter endpoint URLs') 'Scope and URL legend descriptions must remain on separate lines with the same scope guidance.'
    foreach ($LegendControl in $PermissionAuditHint.Controls)
    {
        $LegendSize = [System.Windows.Forms.TextRenderer]::MeasureText($LegendControl.Text, $LegendControl.Font)
        Assert-True ($PermissionAuditHint.ClientRectangle.Contains($LegendControl.Bounds) -and $LegendSize.Width -le $LegendControl.Width -and
            $LegendSize.Height -le $LegendControl.Height) 'Every legend label and description must fit without clipping.'
    }
    $Script:AuditBrowseButton = [pscustomobject]@{ Enabled = $true }
    $Script:PermissionAuditExportButton = [pscustomobject]@{ Enabled = $false }
    $Script:AssignmentReportSnapshots = @{}
    $Script:DarkMode = $true
    Set-UiTheme -Control $PermissionAuditTab -Dark $true
    Assert-True ($Script:PermissionAuditServiceList.BackColor.GetBrightness() -lt 0.3 -and
        $Script:PermissionAuditServiceBoxes[0].ForeColor.GetBrightness() -gt 0.8 -and
        $Script:PermissionAuditLiveGrid.DefaultCellStyle.ForeColor.GetBrightness() -gt 0.8) 'Dark audit service selections and live results must remain readable.'
    $Script:DarkMode = $false
    Set-UiTheme -Control $PermissionAuditTab -Dark $false
    function Assert-GraphReady {}
    function Show-Message { param($Message, $Title, $Icon) throw "Unexpected GUI failure: $Message" }
    $AuditFunction = $Ast.Find({ param($Node) $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $Node.Name -eq 'Invoke-CrossServicePermissionAudit' }, $true)
    $Confirmation = $AuditFunction.Body.Find({ param($Node) $Node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $Node.Member.Value -eq 'Show' }, $true)
    . ([scriptblock]::Create($AuditFunction.Extent.Text.Replace($Confirmation.Extent.Text, '[System.Windows.Forms.DialogResult]::Yes')))
    & {
        function Invoke-PermissionAuditBackground
        {
            param($Operation, $Parameters)
            if ($Operation -ne 'CheckModules') { throw 'Declined setup must not prepare modules or collect data.' }
            [pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; MinimumVersion = [version]'0.0'; Status = 'Install required'; NeedsInstall = $true; NeedsImport = $true }
        }
        function Confirm-PermissionAuditModuleSetup { param($Modules) return $false }
        Invoke-CrossServicePermissionAudit
        Assert-True ($Script:PermissionAuditStatus.Text -match '^Audit cancelled: missing-module' -and
            -not $Script:PermissionAuditExportButton.Enabled -and $ConnectionGroup.Enabled -and
            -not $Script:MainForm.UseWaitCursor) 'Declining module setup must cancel before installing/loading or querying services and restore the GUI.'
    }
    & {
        $Setup = @{ Fail = $false; Error = $null; Operations = [System.Collections.Generic.List[string]]::new() }
        function Invoke-PermissionAuditBackground
        {
            param($Operation = 'Collect', $Parameters)
            $Setup.Operations.Add($Operation)
            switch ($Operation)
            {
                'CheckModules' {
                    [pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; MinimumVersion = [version]'0.0'; Status = 'Install required'; NeedsInstall = $true; NeedsImport = $true }
                }
                'PrepareModules' {
                    if ($Setup.Fail) { throw 'Mock prerequisite setup failure' }
                }
                'Collect' {
                    [pscustomobject]@{
                        Rows = @(New-PermissionAuditRow -Group $Group -Service 'PIM group inventory' -RecordType Group)
                        Diagnostics = [pscustomobject]@{ GroupCount = 1 }
                    }
                }
            }
        }
        function Confirm-PermissionAuditModuleSetup { param($Modules) return $true }
        function Show-Message { param($Message, $Title, $Icon) $Setup.Error = $Message }
        Invoke-CrossServicePermissionAudit
        Assert-True (($Setup.Operations -join '|') -eq 'CheckModules|PrepareModules|Collect' -and
            $null -eq $Setup.Error -and $Script:PermissionAuditExportButton.Enabled) 'Approved setup must finish before discovery/collection and allow the audit to publish results.'
        $Setup.Operations.Clear()
        $Setup.Fail = $true
        Invoke-CrossServicePermissionAudit
        Assert-True (($Setup.Operations -join '|') -eq 'CheckModules|PrepareModules' -and
            $Setup.Error -eq 'Mock prerequisite setup failure' -and -not $Script:PermissionAuditExportButton.Enabled -and
            $ConnectionGroup.Enabled -and -not $Script:MainForm.UseWaitCursor) 'Setup failures must notify the user, stop before discovery/collection, invalidate exports and restore GUI controls.'
    }
    $Data = Get-PermissionAuditData -Context $Context -Services @('Teams permissions') -AvailableServices $Script:PermissionAuditServices
    Assert-True ($Data.Diagnostics.GroupCount -eq 2 -and
        @($Data.Rows | Where-Object { $_.Service -eq 'Microsoft Purview compliance RBAC' -and $_.Status -eq 'Not selected' }).Count -eq 1 -and
        @($Data.Diagnostics.Coverage | Where-Object { $_.Status -eq 'Not selected' }).Count -eq 13) 'An unchecked Purview collector must be explicitly marked Not selected, not silently omitted or represented as no access.'
    $Data = Get-PermissionAuditData -Context $Context -Services @('Microsoft Purview compliance RBAC') -AvailableServices $Script:PermissionAuditServices
    $PurviewSummary = @(Get-PermissionAuditRoleSummaryRows -Rows $Data.Rows | Where-Object { $_.'Dashboard/Portal' -eq 'Purview' })
    Assert-True (@($PurviewSummary | Where-Object { $_.GroupName -eq $Group.displayName }).Count -eq 3 -and
        ($PurviewSummary.RoleAssignment -join '|') -match 'Purview Readers - Purview Admin' -and
        ($PurviewSummary.RoleAssignment -join '|') -match 'Purview Readers - Content Explorer Content Viewer') 'Selecting Purview must publish each role-group role separately under the Purview portal in the main export.'
    function Get-PermissionAuditData
    {
        param($Context, $Services, $AvailableServices, $AdminUrl, $DevOpsEndpoints, $PurviewEndpoints)
        if ($Context.Account -eq 'fail@example.invalid') { throw 'Simulated background audit failure' }
        $Script:WorkerAuditCount++
        $CoverageStatus = 'Partial'
        if ($Context.Account -eq 'partial@example.invalid')
        {
            try { Write-Error 'Simulated service authorization failure' -ErrorAction Stop }
            catch { $CoverageStatus = 'Not audited' }
        }
        Set-PermissionAuditProgress 'Waiting for a mocked service sign-in...'
        Start-Sleep -Milliseconds 250
        $Rows = @(
            New-PermissionAuditRow -Group @{ id = '11111111-1111-1111-1111-111111111111'; displayName = 'PIM-Example' } -Service 'PIM group inventory' -RecordType Group
            New-PermissionAuditRow -Group @{ id = '22222222-2222-2222-2222-222222222222'; displayName = 'PIM-Team' } -Service 'PIM group inventory' -RecordType Group
            New-PermissionAuditRow -Group @{ id = '22222222-2222-2222-2222-222222222222'; displayName = 'PIM-Team' } -Service 'Teams permissions' -RoleName 'Team container' -State 'Container relationship (not an RBAC grant)'
            New-PermissionAuditRow -Service 'Teams permissions' -RecordType Coverage -Status $CoverageStatus
        )
        [pscustomobject]@{
            Rows = $Rows
            Diagnostics = [pscustomobject]@{ GroupCount = 2; Connection = $Context; Coverage = @($Rows[-1]) }
            ThreadId = [System.Threading.Thread]::CurrentThread.ManagedThreadId
            RunCount = $Script:WorkerAuditCount
        }
    }
    function Get-PermissionAuditModuleStatus
    {
        param($Modules)
        foreach ($Module in $Modules)
        {
            [pscustomobject]@{ Name = $Module.Name; MinimumVersion = $Module.MinimumVersion; Status = 'Loaded (mock)'; NeedsImport = $false; NeedsInstall = $false }
        }
    }
    $WorkerModules = @(Invoke-PermissionAuditBackground -Operation CheckModules -Parameters @{
        Modules = @(Get-PermissionAuditModuleRequirements -Services @('Teams permissions'))
    })
    Assert-True ($WorkerModules.Count -eq 1 -and $WorkerModules[0].Status -eq 'Loaded (mock)') 'Module status must be returned from the same background runspace used for collection.'
    $WorkerResult = Invoke-PermissionAuditBackground -Parameters @{ Context = $Context }
    Assert-True ($WorkerResult.ThreadId -ne [System.Threading.Thread]::CurrentThread.ManagedThreadId -and
        $WorkerResult.RunCount -eq 1 -and $Script:PermissionAuditStatus.Text -eq 'Waiting for a mocked service sign-in...') 'Audit collection must run on a separate thread and marshal progress back to the UI.'
    $PartialResult = Invoke-PermissionAuditBackground -Parameters @{ Context = [pscustomobject]@{ Account = 'partial@example.invalid' } }
    Assert-True ($PartialResult.Diagnostics.Coverage[0].Status -eq 'Not audited' -and $PartialResult.Rows.Count -eq 4) 'A handled collector error must preserve successful background findings and its Not audited coverage, rather than invalidating the entire audit.'
    Assert-Fails { Invoke-PermissionAuditBackground -Parameters @{ Context = [pscustomobject]@{ Account = 'fail@example.invalid' } } } 'Simulated background audit failure'
    $Script:GuiTimerTicked = $false
    $UiTimer = [System.Windows.Forms.Timer]::new()
    $UiTimer.Interval = 50
    $UiTimer.Add_Tick({
        $Script:GuiTimerTicked = $true
        $Script:MainForm.WindowState = 'Minimized'
        $Script:MainForm.WindowState = 'Normal'
        $Script:MainForm.Left += 1
        $UiTimer.Stop()
    })
    $UiTimer.Start()
    try { Invoke-CrossServicePermissionAudit }
    finally { $UiTimer.Dispose() }
    Assert-True ($Script:PermissionAuditRows.Count -eq 4 -and @($Script:PermissionAuditRows | Where-Object { $_.RecordType -eq 'Group' }).Count -eq 2 -and
        $Script:PermissionAuditDiagnostics.GroupCount -eq 2 -and $Script:PermissionAuditExportButton.Enabled) 'A completed GUI audit must publish inventory, assignments, coverage and a reusable diagnostics snapshot.'
    Assert-True ($Script:PermissionAuditDiagnostics.Connection.TenantId -eq $TenantId -and -not $Script:CaptureReportApi -and -not $Script:MainForm.UseWaitCursor) 'The GUI must retain the verified connection and release its operation lock after completion.'
    Assert-True ($Script:GuiTimerTicked -and $ConnectionGroup.Enabled -and -not $Script:MainForm.TopMost) 'The GUI must keep processing window events during a blocking service call and restore connection controls without hiding sign-in windows behind an always-on-top form.'
    . ([scriptblock]::Create($Definitions['Get-PermissionAuditData']))
    . ([scriptblock]::Create($Definitions['Get-PermissionAuditModuleStatus']))
}
finally
{
    if ($Script:PermissionAuditRunspace) { $Script:PermissionAuditRunspace.Dispose(); $Script:PermissionAuditRunspace = $null }
    $Script:MainForm.Dispose()
    if ($Script:PermissionAuditScopeFont) { $Script:PermissionAuditScopeFont.Dispose(); $Script:PermissionAuditScopeFont = $null }
    $Script:MainForm = $null
    $Script:PermissionAuditStatus = $null
}

# ==================================================
# ^^^^^ Permission Audit GUI Layout ^^^^^
# ==================================================

# ==================================================
# MARK: Export Verification
# ==================================================

$GroupWithoutRoles = @{ id = '55555555-5555-5555-5555-555555555555'; displayName = 'PIM-No-Roles' }
$SummaryRows = @(
    New-PermissionAuditRow -Group $Group -Service 'PIM group inventory' -RecordType Group -Status Discovered
    New-PermissionAuditRow -Group $GroupWithoutRoles -Service 'PIM group inventory' -RecordType Group -Status Discovered
    New-PermissionAuditRow -Group $Group -Service 'Entra directory roles' -RoleName 'Global Reader' -State 'Active directory role'
    New-PermissionAuditRow -Group $Group -Service 'Entra directory roles' -RoleName 'Global Administrator' -State 'Active directory role'
    New-PermissionAuditRow -Group $Group -Service 'Entra directory roles' -RoleName 'Teams Administrator' -Scope '/administrativeUnits/example' -State 'Eligible directory role (activation required)'
    New-PermissionAuditRow -Group $Group -Service 'Microsoft Purview compliance RBAC' -RoleGroup 'Purview Administrators' -RoleName 'Content Explorer Content Viewer'
    New-PermissionAuditRow -Group $Group -Service 'Microsoft Purview compliance RBAC' -RoleGroup 'Purview Administrators' -RoleName 'Insider Risk Management Admins'
    New-PermissionAuditRow -Group $Group -Service 'Azure DevOps permissions' -RoleGroup 'Build' -RoleName 'View builds' -State 'Allow recorded'
    New-PermissionAuditRow -Group $Group -Service 'SharePoint site permissions' -RoleGroup 'Site Members' -RoleName 'Full Control'
    New-PermissionAuditRow -Group $Group -Service 'SharePoint site permissions' -RoleGroup 'Site Members' -RoleName 'Edit'
    New-PermissionAuditRow -Group $Group -Service 'Enterprise application role assignments' -RoleGroup 'Example app' -RoleName 'Basic User'
    New-PermissionAuditRow -Group $Group -Service 'Azure resource RBAC' -RoleName 'Reader' -Scope '/subscriptions/example'
    New-PermissionAuditRow -Group $Group -Service 'Teams permissions' -RoleName 'PIM-managed team membership/ownership container' -State 'Container relationship (not an RBAC grant)'
    New-PermissionAuditRow -Service 'Microsoft Purview compliance RBAC' -RecordType Coverage -Status Partial
)
$RoleSummary = @(Get-PermissionAuditRoleSummaryRows -Rows $SummaryRows)
$RoleSummaryProperties = (($RoleSummary[0].PSObject.Properties.Name) -join ',')
$GroupAssignments = @($RoleSummary | Where-Object { $_.GroupName -eq $Group.displayName })
$EntraAssignments = @($GroupAssignments | Where-Object { $_.'Dashboard/Portal' -eq 'Microsoft Entra' })
$PurviewAssignments = @($GroupAssignments | Where-Object { $_.'Dashboard/Portal' -eq 'Purview' })
Assert-True ($RoleSummary.Count -eq 11 -and $RoleSummaryProperties -eq 'GroupName,Dashboard/Portal,RoleAssignment' -and
    $GroupAssignments.Count -eq 10 -and $EntraAssignments.Count -eq 3 -and
    ($EntraAssignments.RoleAssignment -join ',') -eq 'Global Administrator,Global Reader,Teams Administrator @ /administrativeUnits/example [Eligible]' -and
    $PurviewAssignments.Count -eq 2 -and
    ($PurviewAssignments.RoleAssignment -join ',') -eq 'Purview Administrators - Content Explorer Content Viewer,Purview Administrators - Insider Risk Management Admins' -and
    @($GroupAssignments | Where-Object { $_.'Dashboard/Portal' -eq 'Azure IAM' -and $_.RoleAssignment -eq 'Reader @ /subscriptions/example' }).Count -eq 1 -and
    @($GroupAssignments | Where-Object { $_.'Dashboard/Portal' -eq 'Azure DevOps' -and $_.RoleAssignment -eq 'Build - View builds [Allow]' }).Count -eq 1 -and
    @($GroupAssignments | Where-Object { $_.'Dashboard/Portal' -eq 'SharePoint' }).Count -eq 2 -and
    @($RoleSummary | Where-Object { $_.RoleAssignment -match '\||membership/ownership' }).Count -eq 0 -and
    $RoleSummary[-1].GroupName -eq $GroupWithoutRoles.displayName -and
    [string]::IsNullOrWhiteSpace($RoleSummary[-1].'Dashboard/Portal') -and
    [string]::IsNullOrWhiteSpace($RoleSummary[-1].RoleAssignment)) 'Summary must repeat the group name for each separate portal/role, deduplicate repeated Purview role groups, exclude non-grants and retain groups without assignments.'

$ExportDirectory = Join-Path ([System.IO.Path]::GetTempPath()) ('PIM-PermissionAudit-Test-' + [guid]::NewGuid())
[void](New-Item -Path $ExportDirectory -ItemType Directory)
try
{
    $ExportPath = Join-Path $ExportDirectory '2026-01-01_1200-PIM-Permission-Audit.csv'
    $EmptyExportPath = Join-Path $ExportDirectory '2026-01-01_1200-PIM-Permission-Audit-Empty.csv'
    $Dangerous = New-PermissionAuditRow -Group $Group -Service 'Entra directory roles' -RoleName '=dangerous' -Scope '/'
    $Rows = @($Dangerous) + $SummaryRows
    $RoleRows = @(Get-PermissionAuditRoleSummaryRows -Rows $Rows)
    $Diagnostics = [pscustomobject]@{
        ReportMode = 'CrossServicePermissions'; CompletedUtc = '2026-01-01_120000'
        Connection = [pscustomobject]@{ TenantId = $TenantId; Account = $Context.Account }
        ServiceConnections = $SavedServiceConnections; ApiRequests = $SavedApiRequests
        Coverage = @($Collected | Where-Object { $_.RecordType -eq 'Coverage' }); Services = @('Entra directory roles')
    }
    Write-AssignmentReportFile -Path $ExportPath -Rows $RoleRows -Diagnostics $Diagnostics
    $Imported = @(Import-Csv -LiteralPath $ExportPath)
    $SavedDiagnostics = Get-Content -LiteralPath (Get-ReportDiagnosticsPath -Path $ExportPath) -Raw | ConvertFrom-Json
    Assert-True ($Imported.Count -eq $RoleRows.Count -and
        (($Imported[0].PSObject.Properties.Name) -join ',') -eq 'GroupName,Dashboard/Portal,RoleAssignment' -and
        @($Imported | Where-Object { $_.RoleAssignment -eq "'=dangerous" }).Count -eq 1 -and
        @($Imported | Where-Object { $_.GroupName -eq $Group.displayName }).Count -eq 11 -and
        (Get-Content -LiteralPath $ExportPath -TotalCount 1) -eq '"GroupName","Dashboard/Portal","RoleAssignment"') 'CSV must contain separate assignment rows with the group and portal repeated and protect formula-like role names.'
    Assert-True ($SavedDiagnostics.Coverage.Count -eq 2 -and $SavedDiagnostics.Connection.TenantId -eq $TenantId) 'CSV diagnostics must retain coverage and tenant snapshot.'
    Write-AssignmentReportFile -Path $EmptyExportPath -Rows @() -Diagnostics $Diagnostics
    Assert-True ((Get-Content -LiteralPath $EmptyExportPath -TotalCount 1) -eq '"GroupName","Dashboard/Portal","RoleAssignment"') 'An empty role summary must still export its three-column header.'
    function Get-Module { param([switch]$ListAvailable, $Name) [pscustomobject]@{ Name = 'ImportExcel' } }
    function Import-Module { param($Name, $ErrorAction) }
    $Script:ExcelCalls = @()
    function Export-Excel
    {
        param($Path, $WorksheetName, $TableName, $TableStyle, [switch]$AutoSize, [switch]$FreezeTopRow,
            [switch]$AutoFilter, $NoNumberConversion, $NoHyperLinkConversion)
        $Script:ExcelCalls += [pscustomobject]@{ Worksheet = $WorksheetName; Style = $TableStyle; Rows = @($Input) }
        Set-Content -LiteralPath $Path -Value 'Mock workbook'
    }
    function Open-ExcelPackage
    {
        param($Path, $ErrorAction)
        $Package = [pscustomobject]@{ Workbook = [pscustomobject]@{ Worksheets = @{} } }
        $Package | Add-Member ScriptMethod Save {}
        $Package | Add-Member ScriptMethod Dispose {}
        return $Package
    }
    Write-AssignmentReportFile -Path (Join-Path $ExportDirectory '2026-01-01_1200-PIM-Permission-Audit.xlsx') -Rows $RoleRows -Diagnostics $Diagnostics
    Assert-True (@($Script:ExcelCalls | Where-Object { $_.Style -ne 'Light21' }).Count -eq 0 -and
        $Script:ExcelCalls.Count -eq 6 -and
        $Script:ExcelCalls[0].Rows.Count -eq $RoleRows.Count -and
        ($Script:ExcelCalls[0].Rows[0].PSObject.Properties.Name -join ',') -eq 'GroupName,Dashboard/Portal,RoleAssignment' -and
        @($Script:ExcelCalls | Where-Object { $_.Worksheet -eq 'Coverage' }).Count -eq 1) 'Audit export must send the separate assignment rows and three-column schema to Excel and preserve coverage on its own Light21 worksheet.'
}
finally
{
    Remove-Item -LiteralPath $ExportDirectory -Recurse -Force
}
Write-Host "Permission audit tests passed ($($Script:Assertions) assertions)."

# ==================================================
# ^^^^^ Export Verification ^^^^^
# ==================================================
