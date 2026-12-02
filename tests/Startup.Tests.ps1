$ErrorActionPreference = 'Stop'
$ScriptPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'PIM-Group-Manager.ps1'
$ParseErrors = $null
$Ast = [System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$null, [ref]$ParseErrors)
if ($ParseErrors) { throw ($ParseErrors | Out-String) }

function Assert-True($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }

# Exercise the actual startup and cleanup code without opening a GUI or contacting Graph.
$Wrapper = $Ast.EndBlock.Statements[0].PipelineElements[0].CommandElements[0].ScriptBlock
$LaunchTry = @($Wrapper.EndBlock.Statements | Where-Object { $_ -is [System.Management.Automation.Language.TryStatementAst] })[0]
$Guard = $Wrapper.Extent.Text.Substring(1, $LaunchTry.Extent.StartOffset - $Wrapper.Extent.StartOffset - 1)
$Guard = $Guard.Replace('Local\PIM-Group-Manager-', ('Local\PIM-Group-Manager-Test-' + [guid]::NewGuid() + '-'))
$Cleanup = $LaunchTry.Finally.Extent.Text
$Source = [System.IO.File]::ReadAllText($ScriptPath)
$FunctionsStart = $Source.IndexOf('# MARK: Functions')
$FunctionsEnd = $Source.IndexOf('# ^^^^^ Functions ^^^^^')
$EventsStart = $Source.IndexOf('# MARK: GUI Event Handlers')
$EventsEnd = $Source.IndexOf('# ^^^^^ GUI Event Handlers ^^^^^')
$Functions = @($Ast.FindAll({ param($Node) $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true))
Assert-True ($FunctionsStart -ge 0 -and $FunctionsEnd -gt $FunctionsStart -and
    @($Functions | Where-Object { $_.Extent.StartOffset -lt $FunctionsStart -or $_.Extent.EndOffset -gt $FunctionsEnd }).Count -eq 0) 'All function definitions must remain together before GUI construction.'
Assert-True (@($LaunchTry.Body.Statements | Where-Object {
    $_.Extent.StartOffset -gt $FunctionsStart -and $_.Extent.EndOffset -lt $FunctionsEnd -and
    $_ -isnot [System.Management.Automation.Language.FunctionDefinitionAst]
}).Count -eq 0) 'The Functions block must not mix in configuration or GUI construction statements.'
$WindowEvents = @($Ast.FindAll({
    param($Node)
    $Node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
    $Node.Member.Value -in @('Add_Click', 'Add_Shown', 'Add_FormClosing', 'Add_FormClosed') -and
    ($Node.Member.Value -ne 'Add_Shown' -or $Node.Expression.Extent.Text -eq '$Script:MainForm') -and
    ($Node.Extent.StartOffset -lt $FunctionsStart -or $Node.Extent.EndOffset -gt $FunctionsEnd)
}, $true))
Assert-True ($EventsStart -gt $FunctionsEnd -and $EventsEnd -gt $EventsStart -and
    @($WindowEvents | Where-Object { $_.Extent.StartOffset -lt $EventsStart -or $_.Extent.EndOffset -gt $EventsEnd }).Count -eq 0) 'Main-window click and lifecycle handlers must be grouped separately from GUI construction and startup.'
$Sections = [System.Collections.Generic.Stack[string]]::new()
$SourceLines = [System.IO.File]::ReadAllLines($ScriptPath)
for ($LineIndex = 0; $LineIndex -lt $SourceLines.Count; $LineIndex++)
{
    $Line = $SourceLines[$LineIndex]
    if ($Line -match '^# MARK: (.+)$')
    {
        $Sections.Push($Matches[1])
        $Depth = $Sections.Count
    }
    elseif ($Line -match '^# \^{5} (.+) \^{5}$')
    {
        $Depth = $Sections.Count
        Assert-True ($Sections.Count -gt 0 -and $Sections.Pop() -eq $Matches[1]) "Section footer does not match its header: $Line"
    }
    else { continue }
    $DividerWidth = 90 - 10 * $Depth
    Assert-True ($DividerWidth -gt 0) "Section nesting is too deep for the divider convention: $Line"
    $ExpectedDivider = '# ' + ('=' * $DividerWidth)
    Assert-True ($LineIndex -gt 0 -and $LineIndex + 1 -lt $SourceLines.Count -and
        $SourceLines[$LineIndex - 1] -ceq $ExpectedDivider -and
        $SourceLines[$LineIndex + 1] -ceq $ExpectedDivider) "Section dividers must contain $DividerWidth equals signs at depth ${Depth}: $Line"
}
Assert-True ($Sections.Count -eq 0) 'Every MARK section must retain a matching footer.'
function New-TestLaunch([string]$Body)
{
    [scriptblock]::Create("& {`n$Guard`ntry {`n$Body`n} finally $Cleanup`n}")
}

Add-Type -AssemblyName System.Windows.Forms
$Script:MainForm = $null
$Script:HelpWindow = $null
$Script:LaunchCount = 0
$Duplicate = New-TestLaunch '$Script:LaunchCount++; throw "Duplicate launch entered initialization."'
$Launch = New-TestLaunch @'
$Script:LaunchCount++
$Script:MainForm = [pscustomobject]@{
    IsDisposed = $false
    WindowState = [System.Windows.Forms.FormWindowState]::Minimized
    Activated = $false
}
$Script:MainForm | Add-Member ScriptMethod Activate { $this.Activated = $true }
$Script:MainForm | Add-Member ScriptMethod Dispose { $this.IsDisposed = $true }
$OriginalForm = $Script:MainForm
$DuplicateWarnings = @(& $Duplicate 3>&1)
Assert-True ($Script:LaunchCount -eq 1) 'Same-thread duplicate must not enter initialization.'
Assert-True ([object]::ReferenceEquals($OriginalForm, $Script:MainForm) -and -not $OriginalForm.IsDisposed) 'Duplicate must preserve the running form.'
Assert-True ($OriginalForm.Activated -and $OriginalForm.WindowState -eq [System.Windows.Forms.FormWindowState]::Normal) 'Duplicate should restore and activate the existing form.'
Assert-True ("$DuplicateWarnings" -match 'already running') 'Duplicate must report why it was skipped.'

$Job = Start-Job -ScriptBlock {
    param($Text)
    & ([scriptblock]::Create($Text))
} -ArgumentList $Duplicate.ToString()
try
{
    if (-not (Wait-Job $Job -Timeout 30)) { throw 'Cross-process duplicate test timed out.' }
    $Result = @(Receive-Job $Job -WarningVariable ProcessWarnings -WarningAction SilentlyContinue -ErrorAction Stop)
    Assert-True ($Job.State -eq 'Completed' -and $Result.Count -eq 0) 'Cross-process duplicate must not enter initialization.'
    Assert-True ("$ProcessWarnings" -match 'already running') 'Cross-process duplicate must report why it was skipped.'
}
finally
{
    if ($Job.State -eq 'Running') { Stop-Job $Job }
    Remove-Job $Job
}
'@
$Script:PermissionAuditScopeFont = [pscustomobject]@{ IsDisposed = $false }
$Script:PermissionAuditScopeFont | Add-Member ScriptMethod Dispose { $this.IsDisposed = $true }
$TestScopeFont = $Script:PermissionAuditScopeFont
& $Launch
Assert-True $Script:MainForm.IsDisposed 'Normal exit must dispose the main form.'
Assert-True ($TestScopeFont.IsDisposed -and $null -eq $Script:PermissionAuditScopeFont) 'Normal exit must dispose and clear the shared bold scope-label font.'

$Relaunch = New-TestLaunch '$Script:MainForm = $null; $Script:HelpWindow = $null; $Script:LaunchCount++'
& $Relaunch
Assert-True ($Script:LaunchCount -eq 2) 'Normal exit must release the guard for a new launch.'

$FailedLaunch = New-TestLaunch '$Script:MainForm = $null; $Script:HelpWindow = $null; throw "Simulated startup failure."'
try { & $FailedLaunch; throw 'Startup failure was swallowed.' }
catch { if ($_.Exception.Message -ne 'Simulated startup failure.') { throw } }
& $Relaunch
Assert-True ($Script:LaunchCount -eq 3) 'Startup failure must release the guard.'

$FailedCleanup = New-TestLaunch @'
$Script:MainForm = [pscustomobject]@{ IsDisposed = $false }
$Script:MainForm | Add-Member ScriptMethod Dispose { throw 'Simulated disposal failure.' }
'@
try { & $FailedCleanup; throw 'Disposal failure was swallowed.' }
catch { if ($_.Exception.Message -notmatch 'Simulated disposal failure') { throw } }
& $Relaunch
Assert-True ($Script:LaunchCount -eq 4) 'Disposal failure must still release the guard.'

$ClosingCall = $Ast.Find({
    param($Node)
    $Node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $Node.Member.Value -eq 'Add_FormClosing'
}, $true)
$ClosingHandler = [scriptblock]::Create($ClosingCall.Arguments[0].ScriptBlock.Extent.Text.TrimStart('{').TrimEnd('}'))
function Write-UiLog { param($Message) $Script:LastLog = $Message }
$ConnectButton = [pscustomobject]@{ Enabled = $true }
$Sender = [pscustomobject]@{ UseWaitCursor = $true }
$EventArgs = [pscustomobject]@{ Cancel = $false }
& $ClosingHandler $Sender $EventArgs
Assert-True ($EventArgs.Cancel -and $Script:LastLog -match 'Close blocked') 'Closing during work must be cancelled and logged.'
$Sender.UseWaitCursor = $false
$ConnectButton.Enabled = $false
$EventArgs.Cancel = $false
& $ClosingHandler $Sender $EventArgs
Assert-True $EventArgs.Cancel 'Closing during sign-in must be cancelled.'
$ConnectButton.Enabled = $true
$EventArgs.Cancel = $false
& $ClosingHandler $Sender $EventArgs
Assert-True (-not $EventArgs.Cancel) 'Closing while idle must remain allowed.'

$ShownCall = $Ast.Find({
    param($Node)
    $Node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
    $Node.Member.Value -eq 'Add_Shown' -and $Node.Expression.Extent.Text -eq '$Script:MainForm'
}, $true)
$ShownHandler = [scriptblock]::Create($ShownCall.Arguments[0].ScriptBlock.Extent.Text.TrimStart('{').TrimEnd('}'))
$Script:StartupEvents = @()
$Script:MainForm = [pscustomobject]@{ TopMost = $true }
$Script:MainForm | Add-Member ScriptMethod BringToFront { $Script:StartupEvents += 'Front' }
$Script:MainForm | Add-Member ScriptMethod Activate { $Script:StartupEvents += 'Activate' }
function Get-GraphContext
{
    Assert-True (($Script:StartupEvents -join ',') -eq 'Front,Activate') 'The window must be brought forward and activated before the startup Graph check.'
    Assert-True (-not $Script:MainForm.TopMost) 'Always-on-top must be released before the startup Graph check.'
    $Script:StartupEvents += 'Graph'
    return $null
}
& $ShownHandler
Assert-True (($Script:StartupEvents -join ',') -eq 'Front,Activate,Graph') 'Startup must still check Graph after activating the window.'
$Script:MainForm = $null

'Startup tests passed.'
