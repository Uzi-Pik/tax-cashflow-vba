# Run from Windows PowerShell with desktop Excel installed. No registry edits.
[CmdletBinding()]
param(
    [string] $OutputPath = (Join-Path $PSScriptRoot 'Tax-Cashflow-Rebuilt.xlsm'),
    [switch] $Verify,
    [switch] $VerifyChart,
    [switch] $VerifyLiveFx
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

function Color([string] $hex) {
    $r = [Convert]::ToInt32($hex.Substring(1,2),16)
    $g = [Convert]::ToInt32($hex.Substring(3,2),16)
    $b = [Convert]::ToInt32($hex.Substring(5,2),16)
    return $r + 256 * $g + 65536 * $b
}

function Has($object, [string] $key) { return $null -ne $object.PSObject.Properties[$key] }

$target = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if ([IO.Path]::GetExtension($target) -ne '.xlsm') { throw 'OutputPath must end in .xlsm.' }
if (Test-Path -LiteralPath $target) { throw 'Output already exists. Pick a new file name.' }
if (-not (Test-Path -LiteralPath (Split-Path -Parent $target) -PathType Container)) { throw 'The output directory does not exist.' }
$src = Join-Path $PSScriptRoot 'src'
$template = Join-Path $PSScriptRoot 'Tax-Cashflow-Preview.xlsx'
$layout = Get-Content -LiteralPath (Join-Path $src 'frmWorkbench.layout.json') -Raw | ConvertFrom-Json
$excel = $null; $wb = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = [bool]$VerifyChart
    $excel.DisplayAlerts = $false
    $previous = $excel.AutomationSecurity
    try {
        $excel.AutomationSecurity = 3 # Disable macros in files opened by automation.
        $wb = $excel.Workbooks.Open($template, 0, $true)
    } finally { $excel.AutomationSecurity = $previous }
    try { $project = $wb.VBProject; $parts = $project.VBComponents }
    catch { throw 'Excel denied access to VBProject. See README for the one-time build setting. No security setting was changed.' }
    foreach ($file in (Get-ChildItem -LiteralPath (Join-Path $src 'modules') -Filter '*.bas' | Sort-Object Name)) {
        $null = $parts.Import($file.FullName)
    }
    $f = $parts.Add(3) # vbext_ct_MSForm
    $f.Name = $layout.name
    $f.Properties.Item('Caption').Value = $layout.caption
    $f.Properties.Item('Width').Value = [single]$layout.width
    $f.Properties.Item('Height').Value = [single]$layout.height
    $f.Properties.Item('BackColor').Value = [int](Color $layout.background)
    $designer = $f.Designer
    foreach ($item in $layout.controls) {
        $ctl = $designer.Controls.Add(('Forms.' + $item.kind + '.1'), [string]$item.name, $true)
        try {
            $ctl.Left = [single]$item.x; $ctl.Top = [single]$item.y
            $ctl.Width = [single]$item.w; $ctl.Height = [single]$item.h
            if (Has $item 'caption') { $ctl.Caption = $item.caption }
            if (Has $item 'size') { $ctl.Font.Name = 'Aptos'; $ctl.Font.Size = [single]$item.size }
            if (Has $item 'bold') { $ctl.Font.Bold = [bool]$item.bold }
            if (Has $item 'fg') { $ctl.ForeColor = [int](Color $item.fg) }
            if (Has $item 'bg') { $ctl.BackColor = [int](Color $item.bg) }
            if (Has $item 'tab') { $ctl.TabIndex = [int]$item.tab }
            if (Has $item 'tip') { $ctl.ControlTipText = $item.tip }
            if (Has $item 'cols') { $ctl.ColumnCount = [int]$item.cols; $ctl.ColumnWidths = [string]$item.widths }
            if (Has $item 'locked') { $ctl.Locked = [bool]$item.locked }
            if (Has $item 'sizeMode') { $ctl.PictureSizeMode = [int]$item.sizeMode }
            if (Has $item 'default') { $ctl.Default = [bool]$item.default }
            if (Has $item 'cancel') { $ctl.Cancel = [bool]$item.cancel }
        } catch { throw ('Could not create ' + $item.name + ': ' + $_.Exception.Message) }
    }
    $f.CodeModule.AddFromString((Get-Content -LiteralPath (Join-Path $src 'forms\code\frmWorkbench.bas') -Raw))
    $button = $wb.Worksheets.Item('Dashboard').Shapes.AddShape(5, 24, 72, 179, 29)
    $button.Name = 'OpenWorkbench'
    $button.TextFrame.Characters().Text = 'Open VBA workbench'
    $button.Fill.ForeColor.RGB = [int](Color '#19685C')
    $button.Line.Visible = 0
    $button.OnAction = 'OpenTaxWorkbench'
    if ($Verify -or $VerifyChart -or $VerifyLiveFx) {
        $macro = "'" + $wb.Name.Replace("'", "''") + "'!RunPortfolioChecks"
        Write-Output ($excel.Run($macro, [bool]$VerifyChart, [bool]$VerifyLiveFx))
    }
    $wb.Worksheets.Item('Dashboard').Activate()
    $wb.SaveAs($target, 52) # xlOpenXMLWorkbookMacroEnabled
    Write-Output ("Created " + $target)
} finally {
    if ($null -ne $wb) { $wb.Close($false); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($wb) }
    if ($null -ne $excel) { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
}
