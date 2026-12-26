param([Parameter(Mandatory = $true)][string]$OutputPath)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
if ($env:OS -ne 'Windows_NT') { throw 'Requires Windows and desktop Microsoft Excel.' }
$destination = [IO.Path]::GetFullPath($OutputPath)
if ([IO.Path]::GetExtension($destination) -ine '.xlsm') { throw 'Output must be .xlsm.' }
if (Test-Path -LiteralPath $destination) { throw 'Refusing to replace an existing file.' }
$directory = [IO.Path]::GetDirectoryName($destination)
if (-not (Test-Path -LiteralPath $directory -PathType Container)) { throw 'Create an isolated output directory first.' }

$stagingPath = Join-Path $directory ('synthetic-staging-' + [Guid]::NewGuid().ToString('N') + '.xlsm')
$objects = [Collections.Generic.List[object]]::new()
function Keep-ComObject([object]$value) {
    $objects.Add($value)
    return ,$value
}
$excel = $null
$book = $null
try {
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.EnableEvents = $false
        $excel.AutomationSecurity = 3
        $books = Keep-ComObject $excel.Workbooks
        $book = $books.Add()
        $sheets = Keep-ComObject $book.Worksheets
        $sheet = Keep-ComObject $sheets.Item(1)
        $sheet.Name = 'Data'
        $cell = Keep-ComObject $sheet.Range('A1')
        $cell.Value2 = 'Synthetic security regression fixture'
        # Respect existing Trust Center policy. Never enable AccessVBOM or edit registry.
        try {
            $project = Keep-ComObject $book.VBProject
            $components = Keep-ComObject $project.VBComponents
            [void]$components.Count
        } catch {
            throw 'Blocked: Excel policy does not allow VBA project access. No setting was changed.'
        }
        $module = Keep-ComObject $components.Add(1)
        $module.Name = 'mCode'
        $code = Keep-ComObject $module.CodeModule
        $code.AddFromString("Option Explicit`r`nPublic Sub ShowUserForm()`r`n    oUserForm.Show`r`nEnd Sub")
        # Additional inert modules make project-stream preservation checks meaningful.
        for ($index = 1; $index -le 20; $index++) {
            $extra = Keep-ComObject $components.Add(1)
            $extra.Name = "mSynthetic$index"
            $extraCode = Keep-ComObject $extra.CodeModule
            $extraCode.AddFromString("Option Explicit`r`nPublic Const SyntheticValue As Long = $index")
        }
        $form = Keep-ComObject $components.Add(3)
        $form.Name = 'oUserForm'
        $designer = Keep-ComObject $form.Designer
        $designer.Caption = 'Synthetic UserForm'
        $designer.Width = 300
        $designer.Height = 240
        $controls = Keep-ComObject $designer.Controls
        $label = Keep-ComObject $controls.Add('Forms.Label.1', 'lblSynthetic', $true)
        $label.Caption = 'Synthetic label'
        $label.Left = 12; $label.Top = 12; $label.Width = 180; $label.Height = 24
        $button = Keep-ComObject $controls.Add('Forms.CommandButton.1', 'cmdBonjour', $true)
        $button.Caption = 'Synthetic button'
        $button.Left = 12; $button.Top = 48; $button.Width = 120; $button.Height = 24
        $formCode = Keep-ComObject $form.CodeModule
        $formCode.AddFromString('Option Explicit')
        # No Application.Run, Evaluate, event dispatch or macro invocation.
        $book.SaveAs($stagingPath, 52)
    } finally {
        if ($null -ne $book) { try { $book.Close($false) } catch {} }
        if ($null -ne $excel) { try { $excel.Quit() } catch {} }
        for ($index = $objects.Count - 1; $index -ge 0; $index--) {
            if ([Runtime.InteropServices.Marshal]::IsComObject($objects[$index])) {
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($objects[$index])
            }
        }
        foreach ($item in @($book, $excel)) {
            if ($null -ne $item -and [Runtime.InteropServices.Marshal]::IsComObject($item)) {
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($item)
            }
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
    # Close and release all COM references before publishing the staged file.
    # Two-argument Move fails if a destination appeared during preparation.
    [IO.File]::Move($stagingPath, $destination)
    Write-Output "Created synthetic XLSM: $destination"
} finally {
    if (Test-Path -LiteralPath $stagingPath -PathType Leaf) { Remove-Item -LiteralPath $stagingPath -Force }
}
