[CmdletBinding(DefaultParameterSetName = 'Single')]
param(
    [Parameter(ParameterSetName = 'Single')][string]$Pdf = "C:\Users\Lenovo\Downloads\S24_318_001.pdf",
    [string]$Template = "C:\Users\Lenovo\Downloads\output.xlsx",
    [Parameter(ParameterSetName = 'Single')][string]$Output = '',
    [Parameter(ParameterSetName = 'Single')][string]$Pages = '',
    [Parameter(ParameterSetName = 'Single')][switch]$Overwrite,
    [Parameter(ParameterSetName = 'Batch', Mandatory)][switch]$Batch,
    [Parameter(ParameterSetName = 'Batch')][string]$PdfFolder,
    [Parameter(ParameterSetName = 'Batch')][string]$OutputDir,
    [Parameter(ParameterSetName = 'Batch')][ValidateRange(1, 2147483647)][int]$Workers = 2
)
$ErrorActionPreference = 'Stop'
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
$venvPython = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
$pythonCommand = if (Test-Path -LiteralPath $venvPython) { $venvPython } else { 'python' }
if ($Batch) {
    $batchArgs = @((Join-Path $PSScriptRoot 'convert_folder.py'), '--template', $Template, '--workers', $Workers)
    if ($PdfFolder) { $batchArgs += $PdfFolder }
    if ($OutputDir) { $batchArgs += @('--output-dir', $OutputDir) }
    & $pythonCommand @batchArgs
    exit $LASTEXITCODE
}
if (-not $Output) { $Output = Join-Path $PSScriptRoot 'outputs\voter_conversion\S24_318_001.xlsx' }
$converterArgs = @((Join-Path $PSScriptRoot 'voter_pdf_to_excel.py'), '--pdf', $Pdf, '--template', $Template,
                  '--output', $Output, '--device', 'auto', '--english', 'transliterate')
if ($Pages) { $converterArgs += @('--pages', $Pages) }
if ($Overwrite) { $converterArgs += '--overwrite' }
& $pythonCommand @converterArgs
exit $LASTEXITCODE
