$ErrorActionPreference = 'Stop'
$ScriptPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'PIM-Group-Manager.ps1'
$ParseErrors = $null
$Ast = [System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$null, [ref]$ParseErrors)
if ($ParseErrors) { throw ($ParseErrors | Out-String) }
$Names = @('Get-GraphCollection', 'Get-ReportGroups', 'Get-GroupReportInstances', 'ConvertTo-ReportUtcDate',
    'Test-CurrentReportInstance', 'New-AssignmentReportRow', 'Get-EligibleReportRows', 'Get-PermanentReportRows',
    'Get-EntraRoleReportRows', 'Get-EntraRoleEligibilityReportRows', 'Test-EntraRoleReportScope',
    'Test-ReportAssignmentScope', 'Write-AssignmentReportFile', 'ConvertTo-EligibleMemberUPNs',
    'Get-ExistingPimGroup', 'Get-EntraUserByUpn', 'Add-PimEligibleMember', 'New-EligibleAssignmentSchedule',
    'Get-MemberRemovalPlan', 'Invoke-MemberRemoval', 'Invoke-MemberRemovalBatch',
    'Invoke-LoggedGraphRequest', 'Get-GraphRequestLogUri', 'Get-GraphConnectionDetails',
    'ConvertTo-SafeExportRows', 'Get-ReportDiagnosticsPath', 'Get-DiagnosticContext', 'Add-SessionDiagnostic')
foreach ($Name in $Names)
{
    $Function = $Ast.Find({ param($Node) $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $Node.Name -eq $Name }, $true)
    if (-not $Function) { throw "Missing function $Name" }
    . ([scriptblock]::Create($Function.Extent.Text))
}

function Assert-True($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
function Write-UiLog { param($Message, [switch]$Required) }

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
foreach ($Name in @('Get-MemberManagementGroupNameOrId', 'Show-AddEligibleMembers', 'Show-RemoveMembers',
    'Add-UiLabel', 'Add-UiTextBox', 'Add-UiCheckBox', 'Set-UiButtonStyle', 'Set-UiStatusColor', 'Set-UiTheme'))
{
    $Function = $Ast.Find({ param($Node) $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $Node.Name -eq $Name }, $true)
    $Definition = $Function.Extent.Text.Replace('$Dialog.ShowDialog($Script:MainForm)', '(Test-MemberManagementDialog -Dialog $Dialog)')
    . ([scriptblock]::Create($Definition))
}
function Test-MemberManagementDialog($Dialog)
{
    $GroupField = @($Dialog.Controls | Where-Object { $_ -is [System.Windows.Forms.Label] -and $_.Text -eq 'Example group' })[0]
    Assert-True ($GroupField -and $GroupField.BorderStyle -eq [System.Windows.Forms.BorderStyle]::None -and
        $GroupField.Font.Bold -and $GroupField.Font.Size -eq $Dialog.Font.Size + 1) 'Member popup must show the main group as borderless, bold text one font size larger.'
    if ($Script:DarkMode)
    {
        $InputBox = @($Dialog.Controls | Where-Object { $_ -is [System.Windows.Forms.TextBox] })[0]
        Assert-True ($Dialog.BackColor.GetBrightness() -lt 0.3 -and $GroupField.ForeColor.GetBrightness() -gt 0.8 -and
            $InputBox.ForeColor.GetBrightness() -gt 0.8 -and $InputBox.BackColor.GetBrightness() -lt 0.3) 'Dark member dialogs must keep labels and input text readable.'
    }
    if ($Dialog.Text -eq 'Remove members')
    {
        $Heading = @($Dialog.Controls | Where-Object { $_.Text -eq 'Select what to remove:' })[0]
        $ActiveOption = @($Dialog.Controls | Where-Object { $_.Text -eq 'PIM active membership schedules' })[0]
        Assert-True (-not $Heading.Bounds.IntersectsWith($ActiveOption.Bounds)) 'Removal heading must not hide the first checkbox.'
    }
    $Script:CheckedMemberDialogs++
    return [System.Windows.Forms.DialogResult]::Cancel
}
$Script:MainForm = [pscustomobject]@{ Font = New-Object System.Drawing.Font('Segoe UI', 9) }
$Script:ReportGroupBox = [pscustomobject]@{ Text = '' }
$Script:CheckedMemberDialogs = 0
try
{
    foreach ($Dark in @($false, $true))
    {
        $Script:DarkMode = $Dark
        foreach ($Action in @('Show-AddEligibleMembers', 'Show-RemoveMembers'))
        {
            foreach ($Blank in @('', '   '))
            {
                $Script:ReportGroupBox.Text = $Blank
                try { & $Action; throw 'Empty main group field was accepted.' }
                catch { if ($_.Exception.Message -notmatch 'Enter a group name or object ID in One group') { throw } }
            }
            $Script:ReportGroupBox.Text = '  Example group  '
            & $Action
        }
    }
    Assert-True ($Script:CheckedMemberDialogs -eq 4) 'Both member popups must validate and copy the main group in each theme.'
}
finally
{
    $Script:MainForm.Font.Dispose()
    $Script:MainForm = $null
    $Script:ReportGroupBox = $null
    $Script:DarkMode = $false
}

$Group = @{ id = '11111111-1111-1111-1111-111111111111'; displayName = 'Example group'; isAssignableToRole = $true }
$Now = [datetimeoffset]'2026-01-03T00:00:00Z'
$Script:Responses = @{}
$Script:Calls = @()
function Invoke-PimGraphRequest
{
    param($Method, $Uri)
    $Script:Calls += $Uri
    if (-not $Script:Responses.ContainsKey($Uri)) { throw "Unexpected Graph request: $Uri" }
    return $Script:Responses[$Uri]
}

$GroupList = 'https://graph.microsoft.com/v1.0/groups?$filter=isAssignableToRole%20eq%20true&$select=id,displayName,isAssignableToRole'
$Page2 = 'https://graph.microsoft.com/v1.0/groups?next=2'
$Script:Responses[$GroupList] = @{ value = @($Group); '@odata.nextLink' = $Page2 }
$Script:Responses[$Page2] = @{ value = @(@{ id = '22222222-2222-2222-2222-222222222222'; displayName = 'Second'; isAssignableToRole = $true }) }
$Groups = @(Get-ReportGroups)
Assert-True ($Groups.Count -eq 2) 'All group pages should be read.'
$Script:Responses[$Page2] = @{ value = @(); '@odata.nextLink' = $Page2 }
try { @(Get-ReportGroups) | Out-Null; throw 'Repeated page was accepted.' }
catch { if ($_.Exception.Message -notmatch 'repeated Graph pagination') { throw } }
$Script:Responses[$Page2] = @{}
try { @(Get-ReportGroups) | Out-Null; throw 'Invalid page was accepted.' }
catch { if ($_.Exception.Message -notmatch 'invalid collection') { throw } }

$RoleFilter = [uri]::EscapeDataString("principalId eq '$($Group.id)'")
$RoleUri = "https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignments?`$filter=$RoleFilter&`$expand=roleDefinition"
$RolePage2 = 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignments?next=2'
$RoleAssignment = @{ id = 'assignment-1'; principalId = $Group.id; roleDefinitionId = 'role-1'; directoryScopeId = '/'; appScopeId = $null; roleDefinition = @{ displayName = 'Global Reader' } }
$ScopedAssignment = @{ id = 'assignment-2'; principalId = $Group.id; roleDefinitionId = 'role-2'; directoryScopeId = '/administrativeUnits/abc'; appScopeId = $null; roleDefinition = @{ displayName = 'Custom role' } }
$Script:Responses[$RoleUri] = @{ value = @($RoleAssignment); '@odata.nextLink' = $RolePage2 }
$Script:Responses[$RolePage2] = @{ value = @($ScopedAssignment) }
$RoleRows = @(Get-EntraRoleReportRows -Group $Group)
Assert-True ($RoleRows.Count -eq 2 -and $RoleRows[0].RoleName -eq 'Global Reader' -and $RoleRows[0].DirectoryScopeId -eq '/' -and $RoleRows[1].DirectoryScopeId -eq '/administrativeUnits/abc' -and $RoleRows[1].RoleDefinitionId -eq 'role-2') 'Entra report must preserve role names, IDs, scopes, and all pages.'
$ScopedAssignment.directoryScopeId = $null
$ScopedAssignment.appScopeId = '/app/scope'
Assert-True (@(Get-EntraRoleReportRows -Group $Group)[1].AppScopeId -eq '/app/scope') 'Application scope must be preserved.'
$ScopedAssignment.appScopeId = $null
try { @(Get-EntraRoleReportRows -Group $Group) | Out-Null; throw 'Missing scope was accepted.' }
catch { if ($_.Exception.Message -notmatch 'incomplete or mismatched') { throw } }
$Script:Responses[$RolePage2] = @{ value = @() }
$Script:Responses[$RoleUri] = @{ value = @() }
Assert-True (@(Get-EntraRoleReportRows -Group $Group).Count -eq 0) 'A group without directory roles should produce no findings.'
$Script:Responses[$RoleUri] = @{ value = @($RoleAssignment) }
$RoleAssignment.principalId = '22222222-2222-2222-2222-222222222222'
try { @(Get-EntraRoleReportRows -Group $Group) | Out-Null; throw 'Mismatched principal was accepted.' }
catch { if ($_.Exception.Message -notmatch 'incomplete or mismatched') { throw } }
$RoleAssignment.principalId = $Group.id
$RoleAssignment.roleDefinition = $null
try { @(Get-EntraRoleReportRows -Group $Group) | Out-Null; throw 'Missing role definition was accepted.' }
catch { if ($_.Exception.Message -notmatch 'incomplete or mismatched') { throw } }
Assert-True (Test-EntraRoleReportScope @{ Scopes = @('RoleManagement.Read.Directory', 'RoleEligibilitySchedule.Read.Directory') }) 'Directory role and eligibility read permissions should permit the report.'
Assert-True (Test-EntraRoleReportScope @{ Scopes = @('RoleManagement.ReadWrite.Directory') }) 'Directory role read-write permission should permit the report.'
Assert-True (-not (Test-EntraRoleReportScope @{ Scopes = @('RoleManagement.Read.Directory') })) 'Active-role read permission alone must not permit eligible-role queries.'
Assert-True (-not (Test-EntraRoleReportScope @{ Scopes = @('User.Read') })) 'Missing directory role permission should not permit the report.'

$EligibilityRoleUri = "https://graph.microsoft.com/v1.0/roleManagement/directory/roleEligibilityScheduleInstances?`$filter=$RoleFilter&`$expand=roleDefinition"
$EligibilityNow = [datetimeoffset]::UtcNow
$Script:Responses[$EligibilityRoleUri] = @{ value = @(
    @{ id = 'eligible-current'; principalId = $Group.id; roleDefinitionId = 'eligible-role'; directoryScopeId = '/'; appScopeId = $null; roleDefinition = @{ displayName = 'Directory Reader' }; startDateTime = $EligibilityNow.AddDays(-1).ToString('o'); endDateTime = $EligibilityNow.AddDays(30).ToString('o') },
    @{ id = 'eligible-future'; principalId = $Group.id; roleDefinitionId = 'future-role'; directoryScopeId = '/administrativeUnits/abc'; appScopeId = $null; roleDefinition = @{ displayName = 'Future role' }; startDateTime = $EligibilityNow.AddDays(1).ToString('o'); endDateTime = $EligibilityNow.AddDays(30).ToString('o') },
    @{ id = 'eligible-expired'; principalId = $Group.id; roleDefinitionId = 'expired-role'; directoryScopeId = '/'; appScopeId = $null; roleDefinition = @{ displayName = 'Expired role' }; startDateTime = $EligibilityNow.AddDays(-30).ToString('o'); endDateTime = $EligibilityNow.AddDays(-1).ToString('o') }
) }
$EligibilityRows = @(Get-EntraRoleEligibilityReportRows -Group $Group)
Assert-True ($EligibilityRows.Count -eq 3 -and
    @($EligibilityRows | Where-Object { $_.Finding -eq 'Eligible directory role (activation required)' -and $_.RoleName -eq 'Directory Reader' }).Count -eq 1 -and
    @($EligibilityRows | Where-Object { $_.Finding -eq 'Future directory role eligibility' }).Count -eq 1 -and
    @($EligibilityRows | Where-Object { $_.Finding -eq 'Expired directory role eligibility' }).Count -eq 1) 'Eligible role report must show group roles and distinguish current, future, and expired eligibility.'
$Script:Responses[$EligibilityRoleUri] = @{ value = @() }
Assert-True (@(Get-EntraRoleEligibilityReportRows -Group $Group).Count -eq 0) 'A group without eligible directory roles should produce no findings.'

$Filter = [uri]::EscapeDataString("groupId eq '$($Group.id)'")
$EligibilityUri = "https://graph.microsoft.com/v1.0/identityGovernance/privilegedAccess/group/eligibilityScheduleInstances?`$filter=$Filter&`$expand=principal"
$AssignmentUri = "https://graph.microsoft.com/v1.0/identityGovernance/privilegedAccess/group/assignmentScheduleInstances?`$filter=$Filter&`$expand=principal"
$MembersUri = "https://graph.microsoft.com/beta/groups/$($Group.id)/members"
$Principal = @{ displayName = 'Example User'; userPrincipalName = 'example@example.invalid'; '@odata.type' = '#microsoft.graph.user' }
$Script:Responses[$EligibilityUri] = @{ value = @(
    @{ principalId = 'one'; accessId = 'member'; startDateTime = '2026-01-01T00:00:00Z'; endDateTime = $null; principal = $Principal },
    @{ principalId = 'two'; accessId = 'owner'; startDateTime = '2026-01-01T00:00:00Z'; endDateTime = '2026-01-04T00:00:00Z'; principal = $Principal },
    @{ principalId = 'future'; accessId = 'member'; startDateTime = '2026-01-04T00:00:00Z'; endDateTime = $null; principal = $Principal },
    @{ principalId = 'expired'; accessId = 'member'; startDateTime = '2026-01-01T00:00:00Z'; endDateTime = '2026-01-03T00:00:00Z'; principal = $Principal }
) }
$Eligible = @(Get-EligibleReportRows -Group $Group -Now $Now)
Assert-True ($Eligible.Count -eq 2 -and $Eligible[1].Access -eq 'owner' -and $Eligible[0].UserPrincipalName -eq 'example@example.invalid') 'Eligible report should include current member and owner only.'

$Script:Responses[$AssignmentUri] = @{ value = @(
    @{ principalId = 'perm'; accessId = 'member'; startDateTime = $null; endDateTime = $null; assignmentType = 'assigned'; principal = $Principal },
    @{ principalId = 'temp'; accessId = 'member'; startDateTime = '2026-01-01T00:00:00Z'; endDateTime = '2026-01-04T00:00:00Z'; assignmentType = 'activated'; principal = $Principal },
    @{ principalId = 'owner'; accessId = 'owner'; startDateTime = '2026-01-01T00:00:00Z'; endDateTime = $null; assignmentType = 'assigned'; principal = $Principal }
) }
$Script:Responses[$MembersUri] = @{ value = @(
    @{ id = 'perm'; displayName = 'Permanent' },
    @{ id = 'temp'; displayName = 'Temporary' },
    @{ id = 'direct'; displayName = 'Direct' }
) }
$Active = @(Get-PermanentReportRows -Group $Group -Now $Now)
Assert-True ($Active.Count -eq 4 -and @($Active | Where-Object { $_.Finding -eq 'Permanent PIM eligible' -and $_.PrincipalId -eq 'one' }).Count -eq 1) 'Expected permanent eligibility, permanent active membership and both direct-member candidates without duplication.'
Assert-True (@($Active | Where-Object { $_.Finding -eq 'Permanent PIM active' -and $_.PrincipalId -eq 'perm' }).Count -eq 1) 'Permanent PIM assignment missing.'
Assert-True (@($Active | Where-Object { $_.Finding -eq 'Direct member / temporary PIM - verify' -and $_.PrincipalId -eq 'temp' }).Count -eq 1) 'Temporary PIM member must not be presented as confirmed permanent.'
Assert-True (@($Active | Where-Object { $_.Finding -eq 'Direct member - verify permanence' -and $_.PrincipalId -eq 'direct' }).Count -eq 1) 'Direct member candidate missing.'
$Script:Responses[$AssignmentUri].value[1].assignmentType = 'unknownFutureValue'
try { @(Get-PermanentReportRows -Group $Group -Now $Now) | Out-Null; throw 'Unknown assignment type was accepted.' }
catch { if ($_.Exception.Message -notmatch 'Unknown PIM assignment type') { throw } }
$Script:Responses[$EligibilityUri].value[0].Remove('endDateTime')
try { @(Get-EligibleReportRows -Group $Group -Now $Now) | Out-Null; throw 'Missing expiration was accepted.' }
catch { if ($_.Exception.Message -notmatch 'without its principal') { throw } }

$Script:ReportScope = 'PrivilegedAssignmentSchedule.Read.AzureADGroup'
Assert-True (Test-ReportAssignmentScope @{ Scopes = @($Script:ReportScope) }) 'Read permission should permit the scan.'
Assert-True (Test-ReportAssignmentScope @{ Scopes = @('PrivilegedAssignmentSchedule.ReadWrite.AzureADGroup') }) 'ReadWrite permission should permit the scan.'
Assert-True (-not (Test-ReportAssignmentScope @{ Scopes = @('User.Read') })) 'Missing permission should not permit the scan.'

$Upns = @(ConvertTo-EligibleMemberUPNs -Text "one@example.invalid,two@example.invalid; three@example.invalid`r`nfour@example.invalid,ONE@example.invalid")
Assert-True ($Upns.Count -eq 4 -and $Upns[1] -eq 'two@example.invalid') 'UPN separators should work with or without spaces.'
try { ConvertTo-EligibleMemberUPNs -Text 'valid@example.invalid;bad' | Out-Null; throw 'Invalid UPN was accepted.' }
catch { if ($_.Exception.Message -notmatch 'invalid UPN') { throw } }

$LookupFilter = [uri]::EscapeDataString("displayName eq 'Example group'")
$LookupUri = 'https://graph.microsoft.com/v1.0/groups?$filter=' + $LookupFilter + '&$select=id,displayName,securityEnabled,mailEnabled,isAssignableToRole,groupTypes,onPremisesSyncEnabled&$top=2'
$Group.securityEnabled = $true
$Group.mailEnabled = $false
$Group.groupTypes = @()
$Group.onPremisesSyncEnabled = $false
$Script:Responses[$LookupUri] = @{ value = @($Group); '@odata.nextLink' = $Page2 }
$Script:Responses[$Page2] = @{ value = @(@{ id = '22222222-2222-2222-2222-222222222222' }) }
try { Get-ExistingPimGroup -GroupNameOrId 'Example group' | Out-Null; throw 'Duplicate group on a later page was accepted.' }
catch { if ($_.Exception.Message -notmatch 'Multiple groups') { throw } }
$Script:Responses[$Page2] = @{ value = @() }
Assert-True ((Get-ExistingPimGroup -GroupNameOrId 'Example group').id -eq $Group.id) 'Unique role-assignable group should be resolved.'
$Group.isAssignableToRole = $false
$Group.securityEnabled = $false
$Group.mailEnabled = $true
$Group.groupTypes = @('Unified')
Assert-True ((Get-ExistingPimGroup -GroupNameOrId 'Example group' -AllowNonRoleAssignable).id -eq $Group.id) 'Microsoft 365 groups should be accepted for eligible assignments.'
try { Get-ExistingPimGroup -GroupNameOrId 'Example group' | Out-Null; throw 'Non-role-assignable group was accepted for policy changes.' }
catch { if ($_.Exception.Message -notmatch 'not a verified') { throw } }
$Group.groupTypes = @('Unified', 'DynamicMembership')
try { Get-ExistingPimGroup -GroupNameOrId 'Example group' -AllowNonRoleAssignable | Out-Null; throw 'Dynamic group was accepted.' }
catch { if ($_.Exception.Message -notmatch 'not a verified') { throw } }
$Group.groupTypes = @('Unified')
$Group.onPremisesSyncEnabled = $true
try { Get-ExistingPimGroup -GroupNameOrId 'Example group' -AllowNonRoleAssignable | Out-Null; throw 'Synced group was accepted.' }
catch { if ($_.Exception.Message -notmatch 'not a verified') { throw } }

$Start = [datetime]::Now.AddDays(5)
$End = $Start.AddDays(30)
$Schedule = New-EligibleAssignmentSchedule -StartNow $false -StartLocal $Start -Permanent $false -EndLocal $End
$ExpectedStart = [System.TimeZoneInfo]::ConvertTimeToUtc([datetime]::SpecifyKind($Start, [DateTimeKind]::Unspecified)).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'")
Assert-True ($Schedule.startDateTime -eq $ExpectedStart -and $Schedule.expiration.type -eq 'afterDateTime') 'Custom local dates must be converted to UTC.'
$PermanentSchedule = New-EligibleAssignmentSchedule -StartNow $true -StartLocal $Start -Permanent $true -EndLocal $End
Assert-True ($PermanentSchedule.expiration.type -eq 'noExpiration') 'Permanent eligibility should use noExpiration.'
try { New-EligibleAssignmentSchedule -StartNow $false -StartLocal $Start -Permanent $false -EndLocal $Start | Out-Null; throw 'Invalid end was accepted.' }
catch { if ($_.Exception.Message -notmatch 'end time must be after') { throw } }

$Script:SubmittedBody = $null
function Write-UiLog { param($Message, [switch]$Required) }
function Invoke-MgGraphRequest
{
    param($Method, $Uri, $Body, $ContentType)
    if ($Method -ne 'POST') { throw 'Unexpected Graph request.' }
    $Script:SubmittedBody = $Body | ConvertFrom-Json
}
$Config = @{ AllowPermanentEligibleAssignments = $false; EligibleAssignmentDays = 365 }
$User = @{ id = '33333333-3333-3333-3333-333333333333'; userPrincipalName = 'one@example.invalid' }
Add-PimEligibleMember -GroupId $Group.id -UserPrincipalName 'one@example.invalid' -Configuration $Config -ScheduleInfo $Schedule -ResolvedUser $User
$SubmittedStartUtc = [datetimeoffset]$Script:SubmittedBody.scheduleInfo.startDateTime
$ExpectedStartUtc = [datetimeoffset]::Parse($Schedule.startDateTime)
$SubmittedEndUtc = [datetimeoffset]$Script:SubmittedBody.scheduleInfo.expiration.endDateTime
$ExpectedEndUtc = [datetimeoffset]::Parse($Schedule.expiration.endDateTime)
Assert-True ($Script:SubmittedBody.accessId -eq 'member' -and $Script:SubmittedBody.action -eq 'AdminAssign' -and
    $SubmittedStartUtc -eq $ExpectedStartUtc -and $SubmittedEndUtc -eq $ExpectedEndUtc) 'Eligible request must include the selected schedule and membership.'
Add-PimEligibleMember -GroupId $Group.id -UserPrincipalName 'one@example.invalid' -Configuration $Config -ResolvedUser $User
Assert-True ($Script:SubmittedBody.scheduleInfo.expiration.type -eq 'afterDateTime') 'Existing group creation must retain its default eligibility schedule.'

$EligibleSchedulesUri = "https://graph.microsoft.com/v1.0/identityGovernance/privilegedAccess/group/eligibilitySchedules?`$filter=$Filter"
$ActiveSchedulesUri = "https://graph.microsoft.com/v1.0/identityGovernance/privilegedAccess/group/assignmentSchedules?`$filter=$Filter"
$DirectMembersUri = "https://graph.microsoft.com/v1.0/groups/$($Group.id)/members?`$select=id"
$EligibleSchedule = @{ id = 'eligible-schedule'; groupId = $Group.id; principalId = $User.id; accessId = 'member'; memberType = 'direct'; status = 'Provisioned'; scheduleInfo = @{ startDateTime = '2026-01-01T00:00:00Z' } }
$ActiveSchedule = @{ id = 'active-schedule'; groupId = $Group.id; principalId = $User.id; accessId = 'member'; memberType = 'direct'; status = 'Provisioned'; assignmentType = 'activated'; scheduleInfo = @{ startDateTime = '2026-01-01T00:00:00Z' } }
$Script:Responses[$EligibleSchedulesUri] = @{ value = @($EligibleSchedule); '@odata.nextLink' = $Page2 }
$Script:Responses[$Page2] = @{ value = @(@{ id = 'owner'; groupId = $Group.id; principalId = $User.id; accessId = 'owner'; memberType = 'direct'; status = 'Provisioned' }) }
$Script:Responses[$ActiveSchedulesUri] = @{ value = @($ActiveSchedule) }
$Script:Responses[$DirectMembersUri] = @{ value = @(@{ id = $User.id }) }
$Script:Calls = @()
$Plan = @(Get-MemberRemovalPlan -Group $Group -Users @($User) -Eligible $true -Active $true -Direct $true)
Assert-True ($Plan.Count -eq 3 -and $Plan[0].Category -eq 'PIM active' -and $Plan[1].Category -eq 'PIM eligible' -and $Plan[2].Category -eq 'Group membership') 'Removal plan should include selected matching categories, not owner assignments.'
Assert-True ($Script:Calls -contains $Page2) 'Removal planning must follow schedule pagination.'
$Script:Calls = @()
$Plan = @(Get-MemberRemovalPlan -Group $Group -Users @($User) -Eligible $true -Active $false -Direct $false)
Assert-True ($Plan.Count -eq 1 -and $Plan[0].Category -eq 'PIM eligible' -and $Script:Calls -notcontains $ActiveSchedulesUri -and $Script:Calls -notcontains $DirectMembersUri) 'Unselected categories must not be queried or included.'
$EligibleSchedule.status = 'PendingProvisioning'
try { Get-MemberRemovalPlan -Group $Group -Users @($User) -Eligible $true | Out-Null; throw 'Pending schedule was accepted.' }
catch { if ($_.Exception.Message -notmatch 'Review it in Entra') { throw } }
$EligibleSchedule.status = 'Provisioned'
$Script:Responses[$Page2] = @{ value = @($EligibleSchedule) }
try { Get-MemberRemovalPlan -Group $Group -Users @($User) -Eligible $true | Out-Null; throw 'Ambiguous schedules were accepted.' }
catch { if ($_.Exception.Message -notmatch 'Multiple eligibilitySchedules') { throw } }
$Script:Responses[$Page2] = @{ value = @() }

$Script:RemovalCalls = @()
function Invoke-MgGraphRequest
{
    param($Method, $Uri, $Body, $ContentType)
    $Script:RemovalCalls += [pscustomobject]@{ Method = $Method; Uri = $Uri; Body = $Body }
    if ($Method -eq 'POST') { return @{ id = 'request-1'; status = 'PendingProvisioning' } }
}
$Plan = @(Get-MemberRemovalPlan -Group $Group -Users @($User) -Eligible $true -Active $true -Direct $true)
foreach ($Operation in $Plan) { Invoke-MemberRemoval -GroupId $Group.id -Operation $Operation | Out-Null }
Assert-True ($Script:RemovalCalls.Count -eq 3) 'One request per planned operation should be submitted.'
$ActiveBody = $Script:RemovalCalls[0].Body | ConvertFrom-Json
$EligibleBody = $Script:RemovalCalls[1].Body | ConvertFrom-Json
Assert-True ($Script:RemovalCalls[0].Uri -match '/assignmentScheduleRequests$' -and $ActiveBody.action -eq 'adminRemove' -and $ActiveBody.accessId -eq 'member' -and $ActiveBody.principalId -eq $User.id -and $ActiveBody.groupId -eq $Group.id) 'Active request must remove the selected user membership.'
Assert-True ($Script:RemovalCalls[1].Uri -match '/eligibilityScheduleRequests$' -and $EligibleBody.action -eq 'adminRemove' -and $EligibleBody.principalId -eq $User.id) 'Eligible request must remove the selected user membership.'
Assert-True ($Script:RemovalCalls[2].Method -eq 'DELETE' -and $Script:RemovalCalls[2].Uri -eq "https://graph.microsoft.com/v1.0/groups/$($Group.id)/members/$($User.id)/`$ref") 'Direct removal must delete only the membership reference.'
try { Invoke-MemberRemoval -GroupId 'invalid' -Operation $Plan[2] | Out-Null; throw 'Invalid group ID was accepted.' }
catch { if ($_.Exception.Message -notmatch 'Invalid group or user ID') { throw } }
Assert-True ($Script:RemovalCalls.Count -eq 3) 'Invalid IDs must not trigger Graph changes.'
function Invoke-MgGraphRequest
{
    param($Method, $Uri, $Body, $ContentType)
    $Script:RemovalCalls += [pscustomobject]@{ Method = $Method; Uri = $Uri; Body = $Body }
    if ($Uri -match '/eligibilityScheduleRequests$') { throw 'Simulated network failure' }
    if ($Method -eq 'POST') { return @{ id = 'request-1'; status = 'PendingProvisioning' } }
}
$Script:RemovalCalls = @()
$Outcome = Invoke-MemberRemovalBatch -GroupId $Group.id -Plan $Plan
Assert-True ($Script:RemovalCalls.Count -eq 2 -and $Outcome.Accepted.Count -eq 1 -and $Outcome.Failed -match 'PIM eligible' -and $Outcome.Remaining.Count -eq 1 -and $Outcome.Remaining[0] -match 'Group membership' -and $Outcome.ErrorMessage -match 'Simulated network failure') 'Batch must stop on error and distinguish accepted, uncertain and unattempted operations.'

$TestDirectory = Join-Path ([System.IO.Path]::GetTempPath()) ('PimReportTest-' + [guid]::NewGuid().ToString())
[void](New-Item -ItemType Directory -Path $TestDirectory)
$CsvPath = Join-Path $TestDirectory 'report.csv'
$ExcelPath = Join-Path $TestDirectory 'report.xlsx'
$AuditExcelPath = Join-Path $TestDirectory 'audit.xlsx'
$DiagnosticsPath = Get-ReportDiagnosticsPath -Path $CsvPath
try
{
    $Script:SessionApiRequests = [System.Collections.Generic.List[object]]::new()
    $Script:SessionConnections = [System.Collections.Generic.List[object]]::new()
    $Rows = @([pscustomobject][ordered]@{ GroupName = '=danger'; PrincipalName = 'Sample'; GroupId = '00123'; PrincipalType = 'User'; DirectoryScopeId = '/administrativeUnits/example'; AppScopeId = '/' })
    $Diagnostics = [pscustomobject]@{
        ReportMode = 'AllEligible'
        Connection = [pscustomobject]@{ Account = '=connection'; TenantId = 'test-tenant'; Scopes = @('User.Read', 'Group.ReadWrite.All') }
        ApiRequests = @([pscustomobject]@{ Method = 'GET'; Uri = 'https://graph.microsoft.com/v1.0/groups'; HttpStatusCode = 200; Outcome = 'Completed' })
    }
    Write-AssignmentReportFile -Path $CsvPath -Rows $Rows -Diagnostics $Diagnostics
    $Csv = @(Import-Csv -LiteralPath $CsvPath)
    Assert-True ($Csv.Count -eq 1 -and $Csv[0].GroupName -eq "'=danger" -and $Csv[0].GroupId -eq '00123') 'CSV export must protect formulas and preserve text.'
    Assert-True ($Csv[0].PrincipalType -eq 'User' -and $Csv[0].DirectoryScopeId -eq '/administrativeUnits/example' -and $Csv[0].AppScopeId -eq '/') 'Exports must preserve principal type and role scopes.'
    $SavedDiagnostics = Get-Content -LiteralPath $DiagnosticsPath -Raw | ConvertFrom-Json
    Assert-True ($SavedDiagnostics.ReportMode -eq 'AllEligible' -and $SavedDiagnostics.Connection.Account -eq '=connection' -and
        $SavedDiagnostics.ApiRequests[0].Method -eq 'GET') 'CSV companion must preserve the report connection and request metadata.'
    $Rows[0].PrincipalName = 'Updated'
    Write-AssignmentReportFile -Path $CsvPath -Rows $Rows
    Assert-True ((Import-Csv -LiteralPath $CsvPath).PrincipalName -eq 'Updated') 'CSV overwrite should replace the previous report.'
    if (Get-Module -ListAvailable -Name ImportExcel)
    {
        Write-AssignmentReportFile -Path $ExcelPath -Rows $Rows -Diagnostics $Diagnostics
        $Excel = @(Import-Excel -Path $ExcelPath -WorksheetName 'PIM Eligible Users')
        Assert-True ($Excel.Count -eq 1 -and $Excel[0].GroupName -eq "'=danger" -and $Excel[0].GroupId -eq '00123') 'Excel export must protect formulas and preserve text.'
        $ConnectionRows = @(Import-Excel -Path $ExcelPath -WorksheetName 'Connection')
        $ApiRows = @(Import-Excel -Path $ExcelPath -WorksheetName 'API requests')
        $Package = Open-ExcelPackage -Path $ExcelPath
        try
        {
            $Worksheet = $Package.Workbook.Worksheets['PIM Eligible Users']
            Assert-True ([string]::IsNullOrWhiteSpace($Worksheet.Cells['A2'].Formula)) 'Excel cell must not be a formula.'
            Assert-True ($Worksheet.Tables.Count -eq 1 -and $Worksheet.Tables['PIMEligibleUsers'].StyleName -eq 'TableStyleLight20') 'Excel report must contain a Light20 table.'
            $ConnectionSheet = $Package.Workbook.Worksheets['Connection']
            $ApiSheet = $Package.Workbook.Worksheets['API requests']
            Assert-True ($ConnectionRows[0].Account -eq "'=connection") 'Connection metadata must also protect spreadsheet formulas.'
            Assert-True ($ConnectionRows[0].Scopes -eq 'User.Read; Group.ReadWrite.All' -and
                $ApiRows[0].Method -eq 'GET' -and $ApiSheet.Tables['GraphApiRequests'].StyleName -eq 'TableStyleLight20') 'Excel diagnostics worksheets must contain the connection scopes and API trace.'
        }
        finally { Close-ExcelPackage -ExcelPackage $Package -NoSave }
        $Rows[0].PrincipalName = 'Replaced'
        Write-AssignmentReportFile -Path $ExcelPath -Rows $Rows
        Assert-True ((Import-Excel -Path $ExcelPath -WorksheetName 'Assignments').PrincipalName -eq 'Replaced') 'Excel overwrite should replace the previous report.'

        $AuditDiagnostics = [pscustomobject]@{
            ReportMode = 'CrossServicePermissions'; CompletedUtc = '2026-01-03_000000'
            Connection = [pscustomobject]@{ Account = 'audit@example.invalid'; TenantId = 'test-tenant' }
            Services = @(); Coverage = @(); ApiRequests = @(); ServiceConnections = @()
        }
        $SummaryRows = @([pscustomobject]@{ GroupName = 'Example group'; 'Dashboard/Portal' = 'Microsoft Entra'; RoleAssignment = 'Reader' })
        Write-AssignmentReportFile -Path $AuditExcelPath -Rows $SummaryRows -Diagnostics $AuditDiagnostics
        $Snapshots = @{ AllEligible = [pscustomobject]@{ Rows = $Rows; CompletedUtc = '2026-01-03_000000'; TenantId = 'test-tenant' } }
        Write-AssignmentReportFile -Path $AuditExcelPath -Rows @() -Diagnostics $AuditDiagnostics -AssignmentReports $Snapshots -Append
        $Summary = @(Import-Excel -Path $AuditExcelPath -WorksheetName 'PIM-Group-Assignments')
        $SnapshotRows = @(Import-Excel -Path $AuditExcelPath -WorksheetName 'PIM Eligible Users')
        Assert-True ($Summary.Count -eq 1 -and $Summary[0].RoleAssignment -eq 'Reader' -and
            $SnapshotRows.Count -eq 1 -and $SnapshotRows[0].DirectoryScopeId -eq '/administrativeUnits/example') 'Appending assignment scans must preserve the audit summary and exported role scopes.'
        $AuditDiagnostics.Connection.TenantId = 'different-tenant'
        try { Write-AssignmentReportFile -Path $AuditExcelPath -Rows @() -Diagnostics $AuditDiagnostics -AssignmentReports $Snapshots -Append; throw 'Cross-tenant append was accepted.' }
        catch { if ($_.Exception.Message -notmatch 'different or unknown tenant') { throw } }
        Assert-True (@(Import-Excel -Path $AuditExcelPath -WorksheetName 'PIM-Group-Assignments').Count -eq 1) 'A rejected append must leave the existing workbook intact.'
    }
    function Get-Module { param($Name, [switch]$ListAvailable) return $null }
    try
    {
        try { Write-AssignmentReportFile -Path $ExcelPath -Rows $Rows; throw 'Missing ImportExcel was accepted.' }
        catch { if ($_.Exception.Message -notmatch 'ImportExcel is required') { throw } }
    }
    finally { Remove-Item -LiteralPath 'Function:\Get-Module' }
    function Move-Item
    {
        [CmdletBinding()]
        param($LiteralPath, $Destination, [switch]$Force)
        if ($Destination -eq $DiagnosticsPath) { throw 'Simulated diagnostics publication failure.' }
        Microsoft.PowerShell.Management\Move-Item @PSBoundParameters
    }
    try
    {
        $Rows[0].PrincipalName = 'Partial export'
        try { Write-AssignmentReportFile -Path $CsvPath -Rows $Rows -Diagnostics $Diagnostics; throw 'Partial export was reported as successful.' }
        catch { if ($_.Exception.Message -notmatch 'CSV report was saved.*diagnostics could not be saved') { throw } }
        Assert-True ((Import-Csv -LiteralPath $CsvPath).PrincipalName -eq 'Partial export' -and
            @(Get-ChildItem -LiteralPath $TestDirectory -Filter '.PIM-Assignment-Report-*').Count -eq 0) 'Partial publication must report the saved CSV and clean up its staged diagnostics.'
    }
    finally { Remove-Item -LiteralPath 'Function:\Move-Item' }
}
finally
{
    if (Test-Path -LiteralPath $CsvPath) { Remove-Item -LiteralPath $CsvPath }
    if (Test-Path -LiteralPath $ExcelPath) { Remove-Item -LiteralPath $ExcelPath }
    if (Test-Path -LiteralPath $AuditExcelPath) { Remove-Item -LiteralPath $AuditExcelPath }
    if (Test-Path -LiteralPath $DiagnosticsPath) { Remove-Item -LiteralPath $DiagnosticsPath }
    Remove-Item -LiteralPath $TestDirectory
}
foreach ($Name in @('Invoke-AssignmentReport', 'Export-AssignmentReport'))
{
    $Function = $Ast.Find({ param($Node) $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $Node.Name -eq $Name }, $true)
    $Definition = $Function.Extent.Text.Replace('$Dialog.ShowDialog($Script:MainForm)', '(Test-ReportExportDialog -Dialog $Dialog)')
    if ($Name -eq 'Invoke-AssignmentReport')
    {
        $Confirmation = $Function.Body.Find({ param($Node) $Node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $Node.Member.Value -eq 'Show' -and $Node.Extent.Text -match 'Confirm PIM group discovery' }, $true)
        $Definition = $Definition.Replace($Confirmation.Extent.Text, '[System.Windows.Forms.DialogResult]::Yes')
    }
    . ([scriptblock]::Create($Definition))
}
function Test-ReportExportDialog($Dialog)
{
    Assert-True ($Dialog.FileName -match ('^\d{4}-\d{2}-\d{2}_\d{4}-' + $Script:ExpectedReportSuffix + '-PIM-Assignment-Report$')) 'Export filename must identify the completed report after its timestamp.'
    return [System.Windows.Forms.DialogResult]::Cancel
}
function Assert-GraphReady { if ($Script:FailReport) { throw 'Simulated report failure.' } }
function Get-GraphContext { return $Script:TestReportContext }
function Get-ReportGroups { return @{ id = 'test-group'; displayName = 'Test group' } }
function Get-ExistingPimGroup { param($GroupNameOrId) Get-ReportGroups }
function Get-AssignmentReportGroups { param($Mode, $GroupNameOrId) Get-ReportGroups }
function Request-PermissionAuditGraphScopes { param($ExpectedContext, $Scopes) }
function Update-PermissionAuditExportState {}
function Invoke-MgGraphRequest
{
    param($Method, $Uri, $StatusCodeVariable, $SkipHttpErrorCheck, $ErrorAction)
    Set-Variable -Name $StatusCodeVariable -Value 200 -Scope 1
    return @{}
}
function Get-EligibleReportRows
{
    param($Group, $Now)
    Invoke-LoggedGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/identityGovernance/privilegedAccess/group/eligibilityScheduleInstances' | Out-Null
    return $Script:TestReportRow
}
function Get-GroupEligibleAccessReportRows { param($Group, $Now, [switch]$Enhanced) Get-EligibleReportRows -Group $Group -Now $Now }
function Get-PermanentReportRows
{
    param($Group, $Now)
    Invoke-LoggedGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/identityGovernance/privilegedAccess/group/assignmentScheduleInstances' | Out-Null
    return $Script:TestReportRow
}
function Get-EntraRoleReportRows
{
    param($Group)
    Invoke-LoggedGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignments' | Out-Null
    return [pscustomobject]@{ GroupName = 'Test group'; GroupId = 'test-group'; Finding = 'Active Entra role'; RoleName = 'Global Reader'; RoleDefinitionId = 'role-1'; DirectoryScopeId = '/'; AppScopeId = ''; AssignmentId = 'assignment-1' }
}
function Get-EntraRoleEligibilityReportRows
{
    param($Group)
    Invoke-LoggedGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleEligibilityScheduleInstances' | Out-Null
    return [pscustomobject]@{ GroupName = 'Test group'; GroupId = 'test-group'; Finding = 'Eligible directory role (activation required)'; RoleName = 'Global Reader'; RoleDefinitionId = 'role-1'; DirectoryScopeId = '/'; AppScopeId = ''; AssignmentId = 'eligible-1'; StartUtc = '2026-01-01T00:00:00Z'; EndUtc = '2027-01-01T00:00:00Z' }
}
function Show-Message { param($Message, $Title, $Icon) $Script:ReportError = $Message }
$Script:TestReportRow = [pscustomobject]@{ GroupName = 'Test group'; GroupId = 'test-group'; Finding = 'Example'; Access = 'member'; PrincipalName = 'Example user'; UserPrincipalName = 'example@example.invalid'; PrincipalId = 'test-user'; PrincipalType = 'User'; StartUtc = ''; EndUtc = '' }
$Script:ReportGrid = New-Object System.Windows.Forms.DataGridView
$Script:ReportGrid.AllowUserToAddRows = $false
foreach ($Column in $Script:TestReportRow.PSObject.Properties.Name) { [void]$Script:ReportGrid.Columns.Add($Column, $Column) }
foreach ($Column in @('RoleName', 'RoleDefinitionId', 'DirectoryScopeId', 'AppScopeId', 'AssignmentId', 'RoleFinding', 'RoleStartUtc', 'RoleEndUtc', 'Status', 'ActivationType', 'RoleDetails')) { [void]$Script:ReportGrid.Columns.Add($Column, $Column) }
$Script:MainForm = [pscustomobject]@{ UseWaitCursor = $false }
$Script:TabControl = [pscustomobject]@{ Enabled = $true }
$Script:AuditBrowseButton = [pscustomobject]@{ Enabled = $true }
$Script:ReportExportButton = [pscustomobject]@{ Enabled = $false }
$Script:ReportGroupBox = [pscustomobject]@{ Text = 'Test group' }
$Script:ReportStatus = [pscustomobject]@{ Text = '' }
$Script:ReportStatus | Add-Member ScriptMethod Refresh {}
$Script:FailReport = $false
$Script:AssignmentReportSnapshots = @{}
$Script:TestReportContext = @{ Scopes = @($Script:ReportScope, 'RoleManagement.Read.Directory', 'RoleEligibilitySchedule.Read.Directory'); Account = 'report@example.invalid'; TenantId = 'report-tenant'; AuthType = 'Delegated'; Environment = 'Global' }
try
{
    foreach ($Case in @(
        @{ Mode = 'AllEligible'; Suffix = 'all-eligible' },
        @{ Mode = 'Permanent'; Suffix = 'all-permanent' },
        @{ Mode = 'EntraRoles'; Suffix = 'entra-roles' },
        @{ Mode = 'OneEligible'; Suffix = 'one-group-eligible' }))
    {
        $Script:TestReportContext.Account = 'report@example.invalid'
        Invoke-AssignmentReport -Mode $Case.Mode
        $ExpectedRowCount = if ($Case.Mode -eq 'EntraRoles') { 2 } else { 1 }
        Assert-True (@($Script:ReportRows).Count -eq $ExpectedRowCount -and $Script:ReportMode -eq $Case.Mode) "Completed report must retain its type with its results. $Script:ReportError"
        Assert-True ($Script:ReportGrid.Columns['RoleName'].Visible -eq ($Case.Mode -in @('EntraRoles', 'AllEligible')) -and $Script:ReportGrid.Columns['Access'].Visible -eq ($Case.Mode -ne 'EntraRoles')) 'Report columns must match the selected report.'
        if ($Case.Mode -eq 'EntraRoles')
        {
            Assert-True ($Script:ReportGrid.Columns['GroupName'].Visible -and -not $Script:ReportGrid.Columns['GroupId'].Visible -and
                -not $Script:ReportGrid.Columns['Finding'].Visible -and -not $Script:ReportGrid.Columns['RoleDefinitionId'].Visible -and
                $Script:ReportGrid.Rows[0].Cells['RoleName'].Value -eq 'Global Reader' -and
                $Script:ReportGrid.Rows[1].Cells['RoleName'].Value -eq 'Global Reader' -and
                $Script:ReportRows[0].DirectoryScopeId -eq '/' -and $Script:ReportRows[0].AssignmentId -eq 'assignment-1') 'Role grid and export rows must preserve the role and scope.'
        }
        $Script:TestReportContext.Account = 'changed@example.invalid'
        Assert-True ($Script:ReportDiagnostics.Connection.Account -eq 'report@example.invalid' -and
            $Script:ReportDiagnostics.ApiRequests.Count -eq $(if ($Case.Mode -eq 'EntraRoles') { 2 } else { 1 }) -and
            -not $Script:CaptureReportApi) 'Each report must preserve its original connection and its own API trace, without previous-report requests.'
        $Script:ExpectedReportSuffix = $Case.Suffix
        Export-AssignmentReport
    }
    $Script:FailReport = $true
    Invoke-AssignmentReport -Mode 'AllEligible'
    Assert-True ($Script:ReportMode -eq $null -and $Script:ReportRows.Count -eq 0 -and
        $Script:ReportDiagnostics -eq $null -and -not $Script:CaptureReportApi -and
        $Script:ReportError -match 'Simulated report failure') 'Failed reports must discard results and diagnostics, and stop capturing API requests.'
    $Script:ReportRows = @($Script:TestReportRow)
    try { Export-AssignmentReport; throw 'Missing report type was accepted.' }
    catch { if ($_.Exception.Message -notmatch 'report type is unavailable') { throw } }
}
finally
{
    $Script:ReportGrid.Dispose()
    $Script:MainForm = $null
}
Write-Output 'Assignment report tests passed.'
