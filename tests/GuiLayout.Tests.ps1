$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::SetUnhandledExceptionMode([System.Windows.Forms.UnhandledExceptionMode]::ThrowException)
$ScriptPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'PIM-Group-Manager.ps1'
$Errors = $null
$Ast = [System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$null, [ref]$Errors)
if ($Errors) { throw ($Errors | Out-String) }
function Assert-True($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
function Get-TestContrast([System.Drawing.Color]$First, [System.Drawing.Color]$Second)
{
    $Values = foreach ($Color in @($First, $Second))
    {
        $Components = foreach ($Channel in @($Color.R, $Color.G, $Color.B))
        {
            $Value = $Channel / 255.0
            if ($Value -le 0.04045) { $Value / 12.92 } else { [Math]::Pow(($Value + 0.055) / 1.055, 2.4) }
        }
        0.2126 * $Components[0] + 0.7152 * $Components[1] + 0.0722 * $Components[2]
    }
    return ([Math]::Max($Values[0], $Values[1]) + 0.05) / ([Math]::Min($Values[0], $Values[1]) + 0.05)
}
foreach ($Name in @('Add-UiLabel', 'Add-UiTextBox', 'Add-UiNumeric', 'Add-UiCheckBox', 'Set-UiButtonStyle', 'Set-UiStatusColor', 'Update-UiTabBackground', 'Set-UiTheme'))
{
    $Function = $Ast.Find({ param($Node) $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $Node.Name -eq $Name }, $true)
    . ([scriptblock]::Create($Function.Extent.Text))
}
$Source = [System.IO.File]::ReadAllText($ScriptPath)
function Update-PermissionAuditExportState {}
$Script:DarkMode = $false
$Start = $Source.IndexOf('$Script:MainForm = New-Object System.Windows.Forms.Form')
$End = $Source.IndexOf('# ^^^^^ Main Window and Connection Controls ^^^^^', $Start)
. ([scriptblock]::Create($Source.Substring($Start, $End - $Start)))
try
{
    $Start = $Source.IndexOf('$CreateTab = New-Object System.Windows.Forms.TabPage')
    $End = $Source.IndexOf('# ^^^^^ Create One Group Tab ^^^^^', $Start)
    . ([scriptblock]::Create($Source.Substring($Start, $End - $Start)))
    Assert-True (-not $EligiblePolicySection.Bounds.IntersectsWith($ActivePolicySection.Bounds)) 'Eligible and active policy sections must be separate.'
    foreach ($Section in @($EligiblePolicySection, $ActivePolicySection, $ActivePolicyBody))
    {
        Assert-True ($Section.Parent.ClientRectangle.Contains($Section.Bounds)) 'Policy section exceeds its container.'
        $Controls = @($Section.Controls)
        for ($Index = 0; $Index -lt $Controls.Count; $Index++)
        {
            $Control = $Controls[$Index]
            Assert-True ($Section.ClientRectangle.Contains($Control.Bounds)) "Policy control is clipped: $($Control.Text)."
            for ($Other = $Index + 1; $Other -lt $Controls.Count; $Other++)
            {
                Assert-True (-not $Control.Bounds.IntersectsWith($Controls[$Other].Bounds)) "Policy controls must not overlap: $($Control.Text) $($Control.Bounds); $($Controls[$Other].Text) $($Controls[$Other].Bounds)."
            }
            if ($Control -is [System.Windows.Forms.CheckBox])
            {
                $TextSize = [System.Windows.Forms.TextRenderer]::MeasureText($Control.Text, $Control.Font)
                Assert-True ($TextSize.Width + 24 -le $Control.Width) "Policy checkbox text is clipped: $($Control.Text)."
            }
        }
    }
    Assert-True ($ActivePolicyBody.BackColor.R -gt $ActivePolicyBody.BackColor.G -and
        $Script:AllowPermanentActiveBox.Text -match 'NOT RECOMMENDED') 'Active policy must have a red tint and a permanent-assignment warning.'
    Assert-True ($ActivePolicySection.DisplayRectangle.Contains($ActivePolicyBody.Bounds) -and
        $ActivePolicySection.BackColor.ToArgb() -eq $Script:PimGroupBox.BackColor.ToArgb()) 'Active tint must stay inside the outline without tinting the title area.'
    $NoteSize = [System.Windows.Forms.TextRenderer]::MeasureText($ActivePolicyNote.Text, $ActivePolicyNote.Font)
    $TitleSize = [System.Windows.Forms.TextRenderer]::MeasureText($ActivePolicySection.Text, $ActivePolicySection.Font)
    Assert-True ($ActivePolicyNote.Width -ge $NoteSize.Width -and
        $ActivePolicyNote.Width -le $NoteSize.Width + 8 -and
        $ActivePolicyNote.Left -ge 8 + $TitleSize.Width -and
        $ActivePolicyNote.Right -lt $ActivePolicySection.ClientSize.Width - 4) "The warning heading must fit between the title and border without an oversized gap: note=$($ActivePolicyNote.Bounds), measured=$NoteSize, title=$TitleSize."
    Assert-True ($CreateTab.AutoScrollMinSize.Height -ge $CreateHint.Bottom -and
        $Script:EligibleMembersBox.Top -gt $Script:PimGroupBox.Bottom) 'Eligible-member input and creation controls must remain accessible below policy settings.'
    $Start = $Source.IndexOf('$BulkTab = New-Object System.Windows.Forms.TabPage')
    $End = $Source.IndexOf('# ^^^^^ Bulk Create Tab ^^^^^', $Start)
    . ([scriptblock]::Create($Source.Substring($Start, $End - $Start)))
    $Start = $Source.IndexOf('$ReportTab = New-Object System.Windows.Forms.TabPage')
    $End = $Source.IndexOf('# ^^^^^ Assignment Reports Tab ^^^^^', $Start)
    . ([scriptblock]::Create($Source.Substring($Start, $End - $Start)))
    foreach ($Control in $AllGroupsSection.Controls)
    {
        Assert-True ($AllGroupsSection.ClientRectangle.Contains($Control.Bounds)) "All-groups control is clipped: $($Control.Text)."
        foreach ($Other in $AllGroupsSection.Controls)
        {
            if ($Control -ne $Other) { Assert-True (-not $Control.Bounds.IntersectsWith($Other.Bounds)) 'All-groups controls must not overlap.' }
        }
    }
    $Script:TabControl.SelectedTab = $ReportTab
    [void]$Script:MainForm.Handle
    [void]$Script:TabControl.Handle
    [void]$ReportTab.Handle
    foreach ($Size in @(
        (New-Object System.Drawing.Size(1040, 970)),
        $Script:MainForm.MinimumSize,
        (New-Object System.Drawing.Size(1400, 1000))))
    {
        $Script:MainForm.Size = $Size
        $Script:MainForm.PerformLayout()
        $Script:TabControl.PerformLayout()
        $ReportTab.PerformLayout()
        $ReportLayout.PerformLayout()
        $ReportHeader.PerformLayout()
        $ReportFooter.PerformLayout()
        foreach ($Control in $ConnectionGroup.Controls)
        {
            Assert-True ($ConnectionGroup.ClientRectangle.Contains($Control.Bounds)) "Connection control is clipped at $Size."
        }
        Assert-True ($HeaderPanel.ClientRectangle.Contains($ThemeButton.Bounds) -and
            -not $ThemeButton.Bounds.IntersectsWith($HeaderTitle.Bounds) -and
            -not $ThemeButton.Bounds.IntersectsWith($HelpButton.Bounds)) "Theme button overlaps or is clipped at $Size."
        Assert-True (-not $Script:ConnectionStatusLabel.Bounds.IntersectsWith($ConnectButton.Bounds)) "Connection status overlaps buttons at $Size."
        Assert-True ($ReportTab.ClientRectangle.Contains($ReportLayout.Bounds)) "Report layout exceeds the tab at $Size."
        Assert-True ($ReportLayout.ClientRectangle.Contains($ReportFooter.Bounds)) "Export footer is clipped at $Size."
        Assert-True ($ReportFooter.ClientRectangle.Contains($Script:ReportExportButton.Bounds)) "Export button is clipped at $Size."
        Assert-True (-not $ReportFooter.Bounds.IntersectsWith($Script:ReportGrid.Bounds)) "Results overlap the footer at $Size."
        Assert-True ($Script:ReportGrid.Height -ge 100) "Results have insufficient height at $Size."
        $LastTabBounds = $Script:TabControl.GetTabRect(2)
        Assert-True ($LastTabBounds.Right -le $Script:TabControl.Width) "Larger tabs exceed the available width at $Size."
        $Script:TabControl.SelectedTab = $BulkTab
        $BulkTab.PerformLayout()
        foreach ($Control in @($TemplateButton, $ImportBulkButton, $Script:BulkPathBox, $BulkHint, $Script:BulkGrid, $Script:BulkCreateButton))
        {
            Assert-True ($BulkTab.ClientRectangle.Contains($Control.Bounds)) "Bulk control is clipped at $Size`: $($Control.Text)."
        }
        Assert-True (-not $Script:BulkGrid.Bounds.IntersectsWith($Script:BulkCreateButton.Bounds) -and
            $Script:BulkGrid.Height -ge 100) "Bulk grid and create button must remain accessible at $Size."
        $Script:TabControl.SelectedTab = $ReportTab
    }

    $DrawCall = $Ast.Find({
        param($Node)
        $Node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $Node.Member.Value -eq 'Add_DrawItem'
    }, $true)
    $DrawHandler = [scriptblock]::Create($DrawCall.Arguments[0].ScriptBlock.Extent.Text.TrimStart('{').TrimEnd('}'))
    $Script:TabControl.SelectedIndex = 0
    $Colors = @()
    foreach ($Index in @(0, 1))
    {
        $Bitmap = New-Object System.Drawing.Bitmap(180, 40)
        $Graphics = [System.Drawing.Graphics]::FromImage($Bitmap)
        try
        {
            $Bounds = New-Object System.Drawing.Rectangle(0, 0, 180, 40)
            $EventArgs = New-Object System.Windows.Forms.DrawItemEventArgs($Graphics, $Script:MainForm.Font, $Bounds, $Index, [System.Windows.Forms.DrawItemState]::None)
            & $DrawHandler $Script:TabControl $EventArgs
            $Colors += $Bitmap.GetPixel(2, 2)
        }
        finally
        {
            $Graphics.Dispose()
            $Bitmap.Dispose()
        }
    }
    Assert-True ($Colors[0].ToArgb() -ne $Colors[1].ToArgb() -and $Colors[0].B -gt $Colors[0].R) 'Selected tab must render a distinct blue background.'

    $Button = New-Object System.Windows.Forms.Button
    try
    {
        Set-UiButtonStyle -Button $Button
        $EnabledColor = $Button.ForeColor
        Assert-True ($Button.FlatAppearance.BorderSize -eq 2) 'Light-mode buttons must retain their original border width.'
        Assert-True ($EnabledColor.G -gt $EnabledColor.B -and $Button.BackColor.R -gt 230) 'Enabled secondary buttons should use a contrasting non-blue accent and a light background.'
        $Button.Enabled = $false
        Assert-True ($Button.ForeColor.ToArgb() -ne $EnabledColor.ToArgb() -and $Button.Cursor -eq [System.Windows.Forms.Cursors]::Default) 'Disabled buttons must have a distinct appearance and default cursor.'
        $Button.Enabled = $true
        Assert-True ($Button.ForeColor.ToArgb() -eq $EnabledColor.ToArgb() -and $Button.Cursor -eq [System.Windows.Forms.Cursors]::Hand) 'Re-enabled buttons must restore their appearance and cursor.'
    }
    finally { $Button.Dispose() }

    $Script:DarkMode = $false
    Set-UiButtonStyle -Button $ReportOneButton
    Set-UiButtonStyle -Button $ReportPermanentButton -Primary $true
    Set-UiButtonStyle -Button $RemoveMembersButton -AccentColor ([System.Drawing.Color]::DarkRed)
    Set-UiButtonStyle -Button $AddEligibleButton -AccentColor ([System.Drawing.Color]::DarkGreen)
    $LightForm = $Script:MainForm.BackColor
    $LightGrid = $Script:ReportGrid.ColumnHeadersDefaultCellStyle.BackColor
    $LightGridColor = $Script:ReportGrid.GridColor
    $LightGridBorder = $Script:ReportGrid.ColumnHeadersBorderStyle
    $LightWarning = $ActivePolicyBody.BackColor
    $WarningTextControls = @($ActivePolicyBody.Controls | Where-Object {
        $_ -is [System.Windows.Forms.Label] -or $_ -is [System.Windows.Forms.CheckBox]
    })
    $LightWarningColors = @($WarningTextControls | ForEach-Object {
        [pscustomobject]@{ BackColor = $_.BackColor; ForeColor = $_.ForeColor }
    })
    $RestorableColors = @()
    $PendingControls = [System.Collections.Generic.Queue[System.Windows.Forms.Control]]::new()
    $PendingControls.Enqueue($Script:MainForm)
    while ($PendingControls.Count -gt 0)
    {
        $Control = $PendingControls.Dequeue()
        foreach ($Child in $Control.Controls) { $PendingControls.Enqueue($Child) }
        if ($Control -ne $Script:ConnectionStatusLabel)
        {
            $RestorableColors += [pscustomobject]@{ Control = $Control; BackColor = $Control.BackColor; ForeColor = $Control.ForeColor }
        }
    }
    $Bitmap = New-Object System.Drawing.Bitmap($ConnectionGroup.Width, $ConnectionGroup.Height)
    try
    {
        $ConnectionGroup.DrawToBitmap($Bitmap, (New-Object System.Drawing.Rectangle(0, 0, $Bitmap.Width, $Bitmap.Height)))
        $LightGroupBorder = $Bitmap.GetPixel(0, [int]($Bitmap.Height / 2))
    }
    finally { $Bitmap.Dispose() }
    for ($Pass = 0; $Pass -lt 3; $Pass++)
    {
        $Script:DarkMode = $true
        Set-UiTheme -Control $Script:MainForm -Dark $true
        Assert-True ($Script:MainForm.BackColor.GetBrightness() -lt 0.3 -and
            $Script:GroupNameBox.ForeColor.GetBrightness() -gt 0.8 -and
            $Script:GroupNameBox.BackColor.GetBrightness() -lt 0.3) 'Dark mode must make the window and input fields readable.'
        Assert-True ($Script:MainForm.BackColor.R -eq $Script:MainForm.BackColor.G -and
            $Script:MainForm.BackColor.G -eq $Script:MainForm.BackColor.B -and
            $Script:GroupNameBox.BackColor.R -eq $Script:GroupNameBox.BackColor.G -and
            $Script:GroupNameBox.BackColor.G -eq $Script:GroupNameBox.BackColor.B) 'Dark window and input surfaces must use neutral grays.'
        Assert-True ($ActivePolicyBody.BackColor.R -gt $ActivePolicyBody.BackColor.G -and
            $Script:AllowPermanentActiveBox.ForeColor.R -gt 200) 'The active-assignment warning must retain its visible warning treatment.'
        foreach ($Control in $WarningTextControls)
        {
            Assert-True ($Control.BackColor.ToArgb() -eq $ActivePolicyBody.BackColor.ToArgb() -and
                (Get-TestContrast $Control.ForeColor $Control.BackColor) -ge 4.5) 'Enabled warning text must use the surrounding tint with readable contrast.'
            $Bitmap = New-Object System.Drawing.Bitmap($Control.Width, $Control.Height)
            try
            {
                $Control.DrawToBitmap($Bitmap, (New-Object System.Drawing.Rectangle(0, 0, $Bitmap.Width, $Bitmap.Height)))
                Assert-True ($Bitmap.GetPixel(($Bitmap.Width - 4), ($Bitmap.Height - 4)).ToArgb() -eq $ActivePolicyBody.BackColor.ToArgb()) 'Warning controls must render the surrounding tint.'
            }
            finally { $Bitmap.Dispose() }
        }
        $Script:RequireMfaActiveBox.Enabled = $false
        Assert-True ($Script:RequireMfaActiveBox.BackColor.GetBrightness() -gt 0.8) 'Disabled warning controls must retain the readable Windows-text fallback.'
        $Script:RequireMfaActiveBox.Enabled = $true
        Assert-True ($Script:RequireMfaActiveBox.BackColor.ToArgb() -eq $ActivePolicyBody.BackColor.ToArgb()) 'Re-enabled warning controls must restore the warning tint.'
        Assert-True ($Script:ReportGrid.DefaultCellStyle.ForeColor.GetBrightness() -gt 0.8 -and
            $Script:ReportGrid.ColumnHeadersDefaultCellStyle.BackColor.GetBrightness() -lt 0.4) 'Dark grids must use readable cells and headers.'
        Assert-True ($Script:ReportGrid.ColumnHeadersBorderStyle -eq [System.Windows.Forms.DataGridViewHeaderBorderStyle]::Single -and
            $Script:ReportGrid.GridColor.GetBrightness() -lt 0.35 -and
            $Script:ReportGrid.DefaultCellStyle.SelectionBackColor.B -gt $Script:ReportGrid.DefaultCellStyle.SelectionBackColor.R) 'Dark grids must use subtle single-line headers and distinguishable selections.'
        $Bitmap = New-Object System.Drawing.Bitmap($ConnectionGroup.Width, $ConnectionGroup.Height)
        try
        {
            $ConnectionGroup.DrawToBitmap($Bitmap, (New-Object System.Drawing.Rectangle(0, 0, $Bitmap.Width, $Bitmap.Height)))
            $DarkGroupBorder = $Bitmap.GetPixel(0, [int]($Bitmap.Height / 2))
            Assert-True ($DarkGroupBorder.GetBrightness() -lt 0.5 -and
                (Get-TestContrast $DarkGroupBorder $ConnectionGroup.BackColor) -ge 3) 'Dark group outlines must be subtle but distinguishable.'
        }
        finally { $Bitmap.Dispose() }
        $PendingControls = [System.Collections.Generic.Queue[System.Windows.Forms.Control]]::new()
        $PendingControls.Enqueue($Script:MainForm)
        while ($PendingControls.Count -gt 0)
        {
            $Control = $PendingControls.Dequeue()
            foreach ($Child in $Control.Controls) { $PendingControls.Enqueue($Child) }
            if ($Control -is [System.Windows.Forms.Label] -or $Control -is [System.Windows.Forms.CheckBox] -or
                $Control -is [System.Windows.Forms.GroupBox] -or $Control -is [System.Windows.Forms.TextBoxBase] -or
                $Control -is [System.Windows.Forms.ComboBox] -or $Control -is [System.Windows.Forms.Button])
            {
                Assert-True ((Get-TestContrast $Control.ForeColor $Control.BackColor) -ge 4.5) "Dark text contrast below 4.5:1 for $($Control.GetType().Name): $($Control.Text)."
            }
        }
        foreach ($Style in @($Script:ReportGrid.DefaultCellStyle, $Script:ReportGrid.AlternatingRowsDefaultCellStyle, $Script:ReportGrid.ColumnHeadersDefaultCellStyle))
        {
            Assert-True ((Get-TestContrast $Style.ForeColor $Style.BackColor) -ge 4.5 -and
                (Get-TestContrast $Style.SelectionForeColor $Style.SelectionBackColor) -ge 4.5) 'Dark grid text and selections must meet 4.5:1 contrast.'
        }
        foreach ($StyledButton in @($ReportOneButton, $ReportPermanentButton, $RemoveMembersButton, $AddEligibleButton))
        {
            Assert-True ($StyledButton.FlatAppearance.BorderSize -eq 1 -and
                (Get-TestContrast $StyledButton.FlatAppearance.BorderColor $StyledButton.BackColor) -ge 3 -and
                (Get-TestContrast $StyledButton.FlatAppearance.BorderColor $Script:MainForm.BackColor) -ge 3) 'Dark buttons must use a thin, distinguishable border.'
            foreach ($Color in @($StyledButton.FlatAppearance.MouseOverBackColor, $StyledButton.FlatAppearance.MouseDownBackColor))
            {
                Assert-True ((Get-TestContrast $StyledButton.ForeColor $Color) -ge 4.5 -and
                    (Get-TestContrast $StyledButton.FlatAppearance.BorderColor $Color) -ge 3) 'Dark button hover and pressed states must keep readable text and borders.'
            }
        }
        $DarkTabColors = @()
        $Script:TabControl.SelectedIndex = 0
        foreach ($Index in @(0, 1))
        {
            $Bitmap = New-Object System.Drawing.Bitmap(180, 40)
            $Graphics = [System.Drawing.Graphics]::FromImage($Bitmap)
            try
            {
                $Bounds = New-Object System.Drawing.Rectangle(0, 0, 180, 40)
                $EventArgs = New-Object System.Windows.Forms.DrawItemEventArgs($Graphics, $Script:MainForm.Font, $Bounds, $Index, [System.Windows.Forms.DrawItemState]::None)
                & $DrawHandler $Script:TabControl $EventArgs
                $DarkTabColors += $Bitmap.GetPixel(2, 2)
                if ($Index -eq 0)
                {
                    $Accent = $Bitmap.GetPixel(10, 39)
                    Assert-True ($Accent.G -gt $Accent.R -and $Accent.B -gt $Accent.R -and
                        (Get-TestContrast $Accent $DarkTabColors[0]) -ge 3) 'Selected dark tabs must render a distinguishable cyan accent.'
                }
            }
            finally { $Graphics.Dispose(); $Bitmap.Dispose() }
        }
        foreach ($Color in $DarkTabColors)
        {
            Assert-True ((Get-TestContrast ([System.Drawing.Color]::White) $Color) -ge 4.5) 'Dark tab text must remain readable.'
        }
        Assert-True ($DarkTabColors[0].B -gt $DarkTabColors[0].R -and
            $DarkTabColors[1].R -eq $DarkTabColors[1].G -and $DarkTabColors[1].G -eq $DarkTabColors[1].B -and
            (Get-TestContrast $DarkTabColors[0] $DarkTabColors[1]) -ge 1.4) 'The muted blue-gray selected tab must stand out from neutral tabs.'
        Set-UiStatusColor -Control $Script:ConnectionStatusLabel -Color ([System.Drawing.Color]::DarkOrange)
        Assert-True ($Script:ConnectionStatusLabel.ForeColor.R -gt 200 -and $Script:ConnectionStatusLabel.ForeColor.G -gt 180 -and
            (Get-TestContrast $Script:ConnectionStatusLabel.ForeColor $Script:ConnectionStatusLabel.BackColor) -ge 4.5) 'Status changes during dark mode must remain readable.'
        Set-UiStatusColor -Control $Script:ConnectionStatusLabel -Color ([System.Drawing.Color]::DarkRed)
        Assert-True ((Get-TestContrast $Script:ConnectionStatusLabel.ForeColor $Script:ConnectionStatusLabel.BackColor) -ge 4.5) 'Dark error status must remain readable.'
        $Script:ConnectionStatusLabel.Enabled = $false
        Set-UiStatusColor -Control $Script:ConnectionStatusLabel -Color ([System.Drawing.Color]::DarkGreen)
        Assert-True ($Script:ConnectionStatusLabel.BackColor.GetBrightness() -gt 0.8) 'Disabled status text must use a readable system-text surface.'
        $Script:ConnectionStatusLabel.Enabled = $true
        Assert-True ($Script:ConnectionStatusLabel.BackColor.GetBrightness() -lt 0.3 -and
            $Script:ConnectionStatusLabel.ForeColor.G -gt 200) 'Re-enabled status text must restore the latest dark color.'
        $ReportOneButton.Enabled = $false
        Assert-True ($ReportOneButton.BackColor.GetBrightness() -lt 0.3 -and
            (Get-TestContrast $ReportOneButton.ForeColor $ReportOneButton.BackColor) -ge 4.5 -and
            $ReportOneButton.Cursor -eq [System.Windows.Forms.Cursors]::Default) 'Disabled dark buttons must have a muted, readable appearance and default cursor.'
        $ReportOneButton.Enabled = $true
        Assert-True ($ReportOneButton.ForeColor.GetBrightness() -gt 0.7 -and $ReportOneButton.Cursor -eq [System.Windows.Forms.Cursors]::Hand) 'Re-enabled dark buttons must restore their style.'
        $Script:DarkMode = $false
        Set-UiTheme -Control $Script:MainForm -Dark $false
        Assert-True ($Script:MainForm.BackColor.ToArgb() -eq $LightForm.ToArgb() -and
            $ActivePolicyBody.BackColor.ToArgb() -eq $LightWarning.ToArgb() -and
            $Script:ReportGrid.ColumnHeadersDefaultCellStyle.BackColor.ToArgb() -eq $LightGrid.ToArgb() -and
            $Script:ReportGrid.GridColor.ToArgb() -eq $LightGridColor.ToArgb() -and
            $Script:ReportGrid.ColumnHeadersBorderStyle -eq $LightGridBorder -and
            $Script:ConnectionStatusLabel.ForeColor.ToArgb() -eq [System.Drawing.Color]::DarkGreen.ToArgb() -and
            $ReportOneButton.FlatAppearance.BorderSize -eq 2) 'Returning to light mode must restore the original palette, button borders and current status.'
        for ($Index = 0; $Index -lt $WarningTextControls.Count; $Index++)
        {
            Assert-True ($WarningTextControls[$Index].BackColor.ToArgb() -eq $LightWarningColors[$Index].BackColor.ToArgb() -and
                $WarningTextControls[$Index].ForeColor.ToArgb() -eq $LightWarningColors[$Index].ForeColor.ToArgb()) 'Returning to light mode must restore warning text colors.'
        }
        foreach ($Entry in $RestorableColors)
        {
            Assert-True ($Entry.Control.BackColor.ToArgb() -eq $Entry.BackColor.ToArgb() -and
                $Entry.Control.ForeColor.ToArgb() -eq $Entry.ForeColor.ToArgb()) "Returning to light mode must restore inherited colors for $($Entry.Control.GetType().Name): $($Entry.Control.Text)."
        }
        $Bitmap = New-Object System.Drawing.Bitmap($ConnectionGroup.Width, $ConnectionGroup.Height)
        try
        {
            $ConnectionGroup.DrawToBitmap($Bitmap, (New-Object System.Drawing.Rectangle(0, 0, $Bitmap.Width, $Bitmap.Height)))
            Assert-True ($Bitmap.GetPixel(0, [int]($Bitmap.Height / 2)).ToArgb() -eq $LightGroupBorder.ToArgb()) 'Returning to light mode must restore the native group outline.'
        }
        finally { $Bitmap.Dispose() }
    }

    $Grid = New-Object System.Windows.Forms.DataGridView
    try
    {
        $Grid.AdvancedColumnHeadersBorderStyle.Left = [System.Windows.Forms.DataGridViewAdvancedCellBorderStyle]::None
        $Grid.AdvancedColumnHeadersBorderStyle.Bottom = [System.Windows.Forms.DataGridViewAdvancedCellBorderStyle]::Single
        $Borders = @($Grid.AdvancedColumnHeadersBorderStyle.Left, $Grid.AdvancedColumnHeadersBorderStyle.Right,
            $Grid.AdvancedColumnHeadersBorderStyle.Top, $Grid.AdvancedColumnHeadersBorderStyle.Bottom)
        Assert-True ($Grid.ColumnHeadersBorderStyle -eq [System.Windows.Forms.DataGridViewHeaderBorderStyle]::Custom) 'The grid must exercise a custom header border.'
        $Script:DarkMode = $true
        Set-UiTheme -Control $Grid -Dark $true
        $Script:DarkMode = $false
        Set-UiTheme -Control $Grid -Dark $false
        Assert-True ($Grid.ColumnHeadersBorderStyle -eq [System.Windows.Forms.DataGridViewHeaderBorderStyle]::Custom -and
            $Grid.AdvancedColumnHeadersBorderStyle.Left -eq $Borders[0] -and $Grid.AdvancedColumnHeadersBorderStyle.Right -eq $Borders[1] -and
            $Grid.AdvancedColumnHeadersBorderStyle.Top -eq $Borders[2] -and $Grid.AdvancedColumnHeadersBorderStyle.Bottom -eq $Borders[3]) 'Theme switching must restore custom grid header borders.'
    }
    finally { $Grid.Dispose(); $Script:DarkMode = $false }

    $Tab = New-Object System.Windows.Forms.TabPage
    $Tab.Text = 'Permission audit'
    $Script:TabControl.TabPages.Add($Tab)
    $Script:MainForm.TopMost = $false
    $Script:MainForm.ShowInTaskbar = $false
    $Script:MainForm.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
    $Script:MainForm.Location = New-Object System.Drawing.Point(-32000, -32000)
    $Script:MainForm.Show()
    [System.Windows.Forms.Application]::DoEvents()
    $HelpFunction = $Ast.Find({ param($Node) $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $Node.Name -eq 'Show-HelpWindow' }, $true)
    . ([scriptblock]::Create($HelpFunction.Extent.Text))
    $Script:HelpContent = 'Example help content for selection.'
    foreach ($Dark in @($false, $true))
    {
        $Script:DarkMode = $Dark
        Show-HelpWindow
        [System.Windows.Forms.Application]::DoEvents()
        $HelpTextBox = @($Script:HelpWindow.Controls | Where-Object { $_ -is [System.Windows.Forms.TextBox] })[0]
        Assert-True ($HelpTextBox.SelectionLength -eq 0) 'Help text must not open fully selected.'
        $HelpTextBox.Select(0, 7)
        Assert-True ($HelpTextBox.SelectedText -eq 'Example') 'Help text must remain selectable.'
        $Script:HelpWindow.Close()
    }
    $Script:DarkMode = $false
    foreach ($Size in @(
        $Script:MainForm.MinimumSize,
        (New-Object System.Drawing.Size(1040, 970)),
        (New-Object System.Drawing.Size(1400, 1000))))
    {
        $Script:MainForm.Size = $Size
        $Script:MainForm.PerformLayout()
        $Bitmap = New-Object System.Drawing.Bitmap($Script:TabControl.Width, $Script:TabControl.Height)
        try
        {
            $Script:TabControl.DrawToBitmap($Bitmap, (New-Object System.Drawing.Rectangle(0, 0, $Bitmap.Width, $Bitmap.Height)))
            $LightTabBackground = $Bitmap.GetPixel($Script:TabControl.Width - 8, 20)
        }
        finally { $Bitmap.Dispose() }
        $Script:DarkMode = $true
        Set-UiTheme -Control $Script:MainForm -Dark $true
        Update-UiTabBackground -TabControl $Script:TabControl -Panel $TabBackgroundPanel -Dark $true
        foreach ($Index in 0..3)
        {
            $Script:TabControl.SelectedIndex = $Index
            [System.Windows.Forms.Application]::DoEvents()
            $TabBounds = $Script:TabControl.GetTabRect($Index)
            $OverlayBounds = New-Object System.Drawing.Rectangle(
                ($TabBackgroundPanel.Left - $Script:TabControl.Left), ($TabBackgroundPanel.Top - $Script:TabControl.Top),
                $TabBackgroundPanel.Width, $TabBackgroundPanel.Height)
            Assert-True (-not $OverlayBounds.IntersectsWith($TabBounds)) 'The tab background must not obstruct tab selection.'
            $PageBounds = $Script:TabControl.DisplayRectangle
            Assert-True (-not $OverlayBounds.IntersectsWith($PageBounds)) 'The tab background must not obstruct page controls.'
            foreach ($BorderPanel in $TabBorderPanels)
            {
                $BorderBounds = New-Object System.Drawing.Rectangle(
                    ($BorderPanel.Left - $Script:TabControl.Left), ($BorderPanel.Top - $Script:TabControl.Top),
                    $BorderPanel.Width, $BorderPanel.Height)
                Assert-True ($BorderPanel.Visible -and -not $BorderBounds.IntersectsWith($PageBounds) -and
                    -not $BorderBounds.IntersectsWith($TabBounds)) 'Dark tab edges must not obstruct the tabs or page.'
            }
            Assert-True ($OverlayBounds.Contains(($Script:TabControl.Width - 8), 20) -and
                $Script:MainForm.Controls.GetChildIndex($TabBackgroundPanel) -lt $Script:MainForm.Controls.GetChildIndex($Script:TabControl)) 'The dark surface must cover the unused tab strip in front of the tab control.'
            $Bitmap = New-Object System.Drawing.Bitmap($TabBackgroundPanel.Width, $TabBackgroundPanel.Height)
            try
            {
                $TabBackgroundPanel.DrawToBitmap($Bitmap, (New-Object System.Drawing.Rectangle(0, 0, $Bitmap.Width, $Bitmap.Height)))
                $Pixel = $Bitmap.GetPixel($Bitmap.Width - 8, 20)
                Assert-True ($Pixel.GetBrightness() -lt 0.3) "Unused tab-strip background must render dark at $Size, tab $Index; pixel: $Pixel."
            }
            finally { $Bitmap.Dispose() }
        }
        $Script:DarkMode = $false
        Set-UiTheme -Control $Script:MainForm -Dark $false
        Update-UiTabBackground -TabControl $Script:TabControl -Panel $TabBackgroundPanel -Dark $false
        Assert-True (-not $TabBackgroundPanel.Visible -and @($TabBorderPanels | Where-Object Visible).Count -eq 0) 'Tab overlays must be hidden in light mode.'
        $Bitmap = New-Object System.Drawing.Bitmap($Script:TabControl.Width, $Script:TabControl.Height)
        try
        {
            $Script:TabControl.DrawToBitmap($Bitmap, (New-Object System.Drawing.Rectangle(0, 0, $Bitmap.Width, $Bitmap.Height)))
            $RestoredBackground = $Bitmap.GetPixel($Script:TabControl.Width - 8, 20)
            Assert-True ($RestoredBackground.ToArgb() -eq $LightTabBackground.ToArgb()) 'Switching back must preserve the rendered light tab background.'
        }
        finally { $Bitmap.Dispose() }
    }
    $Script:DarkMode = $true
    $Script:TabControl.Width = 400
    Update-UiTabBackground -TabControl $Script:TabControl -Panel $TabBackgroundPanel -Dark $true
    $Overflow = $false
    foreach ($Index in 0..3)
    {
        $TabBounds = $Script:TabControl.GetTabRect($Index)
        if ($TabBounds.Left -lt 0 -or $TabBounds.Right -gt $Script:TabControl.ClientSize.Width) { $Overflow = $true }
    }
    Assert-True $Overflow 'The narrow tab strip must exercise overflow.'
    Assert-True (-not $TabBackgroundPanel.Visible) 'The tab background must not obstruct native overflow navigation.'
    $Script:DarkMode = $false
    Update-UiTabBackground -TabControl $Script:TabControl -Panel $TabBackgroundPanel -Dark $false

    $Preview = New-Object System.Windows.Forms.Form
    try
    {
        $Preview.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
        $Preview.Location = New-Object System.Drawing.Point(-32000, -32000)
        $Preview.ShowInTaskbar = $false
        $Preview.Size = New-Object System.Drawing.Size(400, 250)
        $Index = 0
        foreach ($Type in @('Label', 'CheckBox', 'TextBox', 'Button'))
        {
            $Control = New-Object "System.Windows.Forms.$Type"
            $Control.Text = 'Disabled example'
            $Control.Location = New-Object System.Drawing.Point(10, (10 + 40 * $Index))
            $Control.Size = New-Object System.Drawing.Size(220, 30)
            $Control.Enabled = $false
            if ($Control -is [System.Windows.Forms.Button]) { Set-UiButtonStyle -Button $Control }
            $Preview.Controls.Add($Control)
            $Index++
        }
        $Script:DarkMode = $true
        Set-UiTheme -Control $Preview -Dark $true
        $Preview.Show()
        [System.Windows.Forms.Application]::DoEvents()
        foreach ($Control in $Preview.Controls)
        {
            $Bitmap = New-Object System.Drawing.Bitmap($Control.Width, $Control.Height)
            try
            {
                $Control.DrawToBitmap($Bitmap, (New-Object System.Drawing.Rectangle(0, 0, $Bitmap.Width, $Bitmap.Height)))
                $Background = $Bitmap.GetPixel($Bitmap.Width - 8, [int]($Bitmap.Height / 2))
                $DarkPixels = 0
                $ContrastPixels = 0
                $StartX = if ($Control -is [System.Windows.Forms.CheckBox]) { 28 } else { 8 }
                $EndX = $Bitmap.Width - 8
                if ($Control -is [System.Windows.Forms.Button])
                {
                    $TextWidth = [System.Windows.Forms.TextRenderer]::MeasureText($Control.Text, $Control.Font).Width
                    $StartX = [Math]::Max(8, [int](($Bitmap.Width - $TextWidth) / 2))
                    $EndX = [Math]::Min(($Bitmap.Width - 8), ($StartX + $TextWidth))
                }
                for ($X = $StartX; $X -lt $EndX; $X++)
                {
                    for ($Y = 7; $Y -lt $Bitmap.Height - 7; $Y++)
                    {
                        $Pixel = $Bitmap.GetPixel($X, $Y)
                        if ($Pixel.R -lt 170 -and $Pixel.G -lt 170 -and $Pixel.B -lt 170) { $DarkPixels++ }
                        if ((Get-TestContrast $Pixel $Background) -ge 4.5) { $ContrastPixels++ }
                    }
                }
                if ($Control -is [System.Windows.Forms.Button])
                {
                    Assert-True ($Background.GetBrightness() -lt 0.3 -and $ContrastPixels -gt 10) 'Disabled buttons must render readable text on a dark surface.'
                }
                else
                {
                    Assert-True ($Background.GetBrightness() -gt 0.8 -and $DarkPixels -gt 10 -and $ContrastPixels -gt 10) "Disabled $($Control.GetType().Name) must render readable dark text on a light surface."
                }
            }
            finally { $Bitmap.Dispose() }
        }
    }
    finally { $Preview.Dispose(); $Script:DarkMode = $false }
}
finally { $Script:MainForm.Dispose(); $Script:MainForm = $null }
'GUI layout tests passed.'
