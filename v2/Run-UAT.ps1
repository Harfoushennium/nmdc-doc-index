param([ValidateSet('work','home')][string]$MachineRole='work')
$ErrorActionPreference='Stop'
$packageRoot=[IO.Path]::GetFullPath($PSScriptRoot)
$packagePrefix=$packageRoot.TrimEnd([IO.Path]::DirectorySeparatorChar,[IO.Path]::AltDirectorySeparatorChar)+[IO.Path]::DirectorySeparatorChar
$manifest=Get-Content -LiteralPath (Join-Path $packageRoot 'manifest.json') -Raw | ConvertFrom-Json
if (-not $manifest.desktop -or $manifest.desktop.host_kind -ne 'CANDIDATE') { throw "Refusing non-candidate host: $($manifest.desktop.host_kind)" }
foreach ($entry in $manifest.files) {
    $candidate=[IO.Path]::GetFullPath((Join-Path $packageRoot $entry.path))
    if (-not $candidate.StartsWith($packagePrefix,[StringComparison]::OrdinalIgnoreCase)) { throw 'Unsafe manifest path' }
    $item=Get-Item -LiteralPath $candidate
    if ($item.Length -ne $entry.bytes -or (Get-FileHash -LiteralPath $candidate -Algorithm SHA256).Hash.ToLowerInvariant() -ne $entry.sha256) { throw "Package verification failed: $($entry.path)" }
}
$evidenceRoot=Join-Path $env:LOCALAPPDATA ('NMDC-V2-UAT/'+$MachineRole+'-'+[DateTime]::UtcNow.ToString('yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $evidenceRoot | Out-Null
$workspace=Join-Path $evidenceRoot 'workspace'
Copy-Item -LiteralPath (Join-Path $packageRoot 'ACCEPTANCE.csv') -Destination (Join-Path $evidenceRoot 'results.csv')
if (Test-Path -LiteralPath (Join-Path $packageRoot 'ACCEPTANCE-NATIVE.csv')) {
    Copy-Item -LiteralPath (Join-Path $packageRoot 'ACCEPTANCE-NATIVE.csv') -Destination (Join-Path $evidenceRoot 'results-native.csv')
}
$wv2Version = 'NOT DETECTED'
foreach ($regPath in @(
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}',
    'HKCU:\Software\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}'
)) {
    if (Test-Path -LiteralPath $regPath) {
        $pv = (Get-ItemProperty -LiteralPath $regPath -Name pv -ErrorAction SilentlyContinue).pv
        if ($pv) { $wv2Version = $pv; break }
    }
}
$envData = [ordered]@{
    machine_role = $MachineRole
    build = $manifest.commit
    executable_sha256 = (Get-FileHash -LiteralPath (Join-Path $packageRoot 'Launch.exe') -Algorithm SHA256).Hash.ToLowerInvariant()
    engine_sha256 = $(if (Test-Path -LiteralPath (Join-Path $packageRoot 'NMDC.Engine.exe')) { (Get-FileHash -LiteralPath (Join-Path $packageRoot 'NMDC.Engine.exe') -Algorithm SHA256).Hash.ToLowerInvariant() } else { '' })
    os = [Environment]::OSVersion.VersionString
    dotnet_clr = [Environment]::Version.ToString()
    webview2_runtime = $wv2Version
    started_utc = [DateTime]::UtcNow.ToString('o')
    status = 'NOT RUN - fill results.csv and results-native.csv using UAT-GUIDE.md'
    package_verified = $true
} | ConvertTo-Json
[IO.File]::WriteAllText((Join-Path $evidenceRoot 'environment.json'), $envData, [Text.UTF8Encoding]::new($false))
Write-Output "Package verified. Isolated workspace and evidence: $evidenceRoot"
Write-Output 'Follow UAT-GUIDE.md. Keep evidence local; share only sanitized results. This runner does not approve any acceptance case.'
Start-Process -FilePath (Join-Path $packageRoot 'Launch.exe') -ArgumentList @('--workspace',('"'+$workspace+'"'))
