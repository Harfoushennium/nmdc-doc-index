param([Parameter(Mandatory=$true)][string]$PackageDirectory, [string]$SdkCache)
$ErrorActionPreference = 'Stop'
$testRoot = Join-Path ([IO.Path]::GetTempPath()) ('NMDC-desktop-smoke-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $testRoot | Out-Null
$copy = Join-Path $testRoot 'package'
Copy-Item -LiteralPath ([IO.Path]::GetFullPath($PackageDirectory)) -Destination $copy -Recurse
Remove-Item -LiteralPath (Join-Path $copy 'Launch.exe')
$arguments = @{PackageDirectory=$copy;SmokeHost=$true}
if ($SdkCache) { $arguments.SdkCache=$SdkCache }
& (Join-Path $PSScriptRoot '../build.ps1') @arguments
# A real smoke binary must stay unpublishable even after relabelling its sidecar.
@'
import json, pathlib, sys
from v2.package_rc import validate_native_build
package = pathlib.Path(sys.argv[1]); meta = package / 'desktop-build.json'; original = meta.read_bytes()
try:
    data = json.loads(original); data['host_kind'] = 'CANDIDATE'; meta.write_text(json.dumps(data))
    try: validate_native_build(package)
    except ValueError as error:
        assert 'compiled host identity' in str(error), str(error)
        print('PASS: relabelled real NativeSmoke binary rejected by compiled identity.')
    else: raise AssertionError('Relabelled native test host was accepted')
finally: meta.write_bytes(original)
'@ | python - $copy
if ($LASTEXITCODE -ne 0) { throw 'Real test-host relabel regression failed.' }
$workspace = Join-Path $testRoot 'isolated-workspace'
$report = Join-Path $testRoot 'native-report.txt'
$process = Start-Process -FilePath (Join-Path $copy 'Launch.exe') -ArgumentList @(('"'+$workspace+'"'),('"'+$report+'"')) -PassThru -WindowStyle Hidden
if (!$process.WaitForExit(65000)) {
    # Only the just-created smoke host; its job owns and cleans its engine.
    $process.Kill()
    throw "Native desktop smoke timed out. Private evidence: $testRoot"
}
if (!(Test-Path -LiteralPath $report) -or !(Get-Content -LiteralPath $report -Raw).StartsWith('PASS:')) { throw "Native desktop smoke failed. Private evidence: $testRoot" }
Get-Content -LiteralPath $report
Write-Output "Private native smoke workspace/report: $testRoot"
