$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
$env:PYTHONUTF8 = '1'
$env:PIP_DISABLE_PIP_VERSION_CHECK = '1'
$localPython = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
if (-not (Test-Path -LiteralPath $localPython)) {
    # Some PCs put LibreOffice's bundled Python first in PATH or retain a broken py registration.
    $candidates = @(
        [PSCustomObject]@{ Exe = 'py'; Args = @('-3') },
        [PSCustomObject]@{ Exe = 'python'; Args = @() }
    )
    $pythonRoot = Join-Path $env:LOCALAPPDATA 'Programs\Python'
    if (Test-Path -LiteralPath $pythonRoot) {
        $candidates += Get-ChildItem -LiteralPath $pythonRoot -Directory | Sort-Object Name -Descending | ForEach-Object {
            [PSCustomObject]@{ Exe = (Join-Path $_.FullName 'python.exe'); Args = @() }
        }
    }
    $chosen = $null
    foreach ($candidate in $candidates) {
        try {
            $candidateArgs = $candidate.Args
            & $candidate.Exe @candidateArgs -c 'import sys, sqlite3, venv; assert sys.version_info >= (3, 10)' 2>$null
            if ($LASTEXITCODE -eq 0) { $chosen = $candidate; break }
        } catch { continue }
    }
    if ($null -eq $chosen) { throw 'Install Python 3.10+ from python.org and try again.' }
    $chosenArgs = $chosen.Args
    & $chosen.Exe @chosenArgs -m venv .venv
    if ($LASTEXITCODE -ne 0) { throw 'Install Python 3.10+ and try again.' }
}
$requirementsPath = Join-Path $PSScriptRoot 'requirements.txt'
$stampPath = Join-Path $PSScriptRoot '.venv\requirements.sha256'
$requirementsHash = (Get-FileHash -LiteralPath $requirementsPath -Algorithm SHA256).Hash
$installedHash = if (Test-Path -LiteralPath $stampPath) { Get-Content -LiteralPath $stampPath -Raw } else { '' }
if ($installedHash.Trim() -ne $requirementsHash) {
    & $localPython -m pip install -r $requirementsPath
    if ($LASTEXITCODE -ne 0) { throw 'Dependency installation failed. Check your internet connection.' }
    Set-Content -LiteralPath $stampPath -Value $requirementsHash -Encoding ASCII
}
& $localPython (Join-Path $PSScriptRoot 'app.py') @args
exit $LASTEXITCODE
