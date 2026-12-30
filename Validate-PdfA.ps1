param(
    [Parameter(Mandatory)][string]$InputDirectory,
    [Parameter(Mandatory)][string]$VeraPdfHome,
    [string]$JavaPath = 'java'
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$validatorDirectory = (Resolve-Path -LiteralPath $VeraPdfHome).Path
$classpath = Join-Path $validatorDirectory 'bin/*'
if (!(Test-Path -LiteralPath (Join-Path $validatorDirectory 'bin'))) { throw 'VeraPdfHome must contain the veraPDF bin directory.' }
$files = @(Get-ChildItem -LiteralPath $InputDirectory -Filter '*.pdf' -File -Recurse)
if (!$files.Count) { throw 'No PDFs found.' }
$results = @()
$failed = $false
foreach ($file in $files) {
    $reportPath = [IO.Path]::ChangeExtension($file.FullName, '.pdfa-3a.xml')
    $errorPath = [IO.Path]::ChangeExtension($file.FullName, '.pdfa-3a.stderr.txt')
    $xmlText = & $JavaPath '-Dfile.encoding=UTF8' '-cp' $classpath 'org.verapdf.apps.GreenfieldCliWrapper' '--format' 'xml' '--flavour' '3a' $file.FullName 2> $errorPath
    $exitCode = $LASTEXITCODE
    $xmlText | Set-Content -LiteralPath $reportPath -Encoding utf8
    $passed = $false
    try {
        [xml]$document = $xmlText -join "`n"
        $validation = $document.SelectNodes("//*[local-name()='validationReport']")
        $passed = $exitCode -eq 0 -and $validation.Count -eq 1 -and $validation[0].GetAttribute('isCompliant') -eq 'true'
    } catch { $passed = $false }
    $results += [pscustomobject]@{
        File = $file.FullName
        Sha256 = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
        Profile = 'PDF/A-3a'
        Status = $(if ($passed) { 'PASS' } else { 'FAIL' })
        Report = $reportPath
        ValidatorExitCode = $exitCode
    }
    Write-Output "$($results[-1].Status): $($file.Name) — PDF/A-3a"
    if (!$passed) { $failed = $true }
}
$results | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $InputDirectory 'pdfa-validation.json') -Encoding utf8
if ($failed) { throw 'One or more PDFs failed independent PDF/A-3a validation. Do not release that batch as validated.' }
