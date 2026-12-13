param(
 [Parameter(Mandatory, Position=0)]
 [ValidateSet("extract_pdf","build_page_annotations","analyze_table_annotations","build_annotated_docx","validate_plan","analyze_samples")]
 [string] $Task,
 [Parameter(ValueFromRemainingArguments=$true)] [string[]] $Arguments
)
$ErrorActionPreference = 'Stop'
$env:PYTHONIOENCODING = 'utf-8'
$env:PYTHONDONTWRITEBYTECODE = '1'
$test = "import docx,pymupdf,PIL"
$names = @($env:PAPER_PYTHON)
if ($env:VIRTUAL_ENV) { $names += (Join-Path $env:VIRTUAL_ENV 'Scripts\python.exe') }
$names += @(Get-Command -Name python,python3 -CommandType Application -ErrorAction SilentlyContinue | ForEach-Object { $_.Source })
$names += Join-Path $HOME '.workbuddy\binaries\python\envs\default\Scripts\python.exe'
foreach ($exe in ($names | Select-Object -Unique)) {
 if (!$exe -or !(Test-Path -LiteralPath $exe -PathType Leaf) -or $exe -match 'WindowsApps') {continue}
 & $exe -B -c $test 2>$null
 if ($LASTEXITCODE -eq 0) {
   & $exe -B (Join-Path $PSScriptRoot ($Task + '.py')) @Arguments
   exit $LASTEXITCODE
 }
}
throw 'Set PAPER_PYTHON to a Python executable with PyMuPDF, python-docx and Pillow.'
