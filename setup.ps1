#Requires -Version 7
param([string]$CursorSource)
$ErrorActionPreference = 'Stop'
if (-not $IsWindows) { throw 'Windows desktop is required for Word COM.' }
Push-Location $PSScriptRoot
try {
    $py = './scripts/_word_env/Scripts/python.exe'
    if (-not (Test-Path $py)) {
        python -m venv ./scripts/_word_env
        if ($LASTEXITCODE) { throw 'Could not create Python environment.' }
    }
    & $py -m pip install -r requirements.txt
    if ($LASTEXITCODE) { throw 'Dependency installation failed.' }
    if ($CursorSource) {
        $file = Get-Item -LiteralPath $CursorSource
        $expected = '48a6668b263abd9a45b57d1826061b0c3cd94ef85cab26357c2761ea99cfef66'
        if ((Get-FileHash -LiteralPath $file.FullName).Hash -ne $expected) {
            throw 'Unexpected cursor module. See THIRD_PARTY.md.'
        }
        New-Item -ItemType Directory -Force .local | Out-Null
        Copy-Item -LiteralPath $file.FullName -Destination .local/cursors.py
    }
    & $py -m unittest discover -s tests -v
    if ($LASTEXITCODE) { throw 'Tests failed.' }
    if (-not [type]::GetTypeFromProgID('Word.Application')) { Write-Warning 'Microsoft Word is not registered.' }
} finally { Pop-Location }
