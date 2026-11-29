param([Parameter(Mandatory=$true)][string]$SdkCache)
$ErrorActionPreference = 'Stop'
$testRoot = Join-Path ([IO.Path]::GetTempPath()) ('NMDC-sdk-check-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $testRoot | Out-Null
$cache = Join-Path $testRoot 'cache'
New-Item -ItemType Directory -Path $cache | Out-Null
Copy-Item -LiteralPath (Join-Path $SdkCache 'webview2.nupkg') -Destination $cache
Add-Type -AssemblyName System.IO.Compression.FileSystem
$unpacked = Join-Path $cache 'unpacked-1.0.4258.31'
[IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $cache 'webview2.nupkg'), $unpacked)
$mutatedDll = [IO.File]::Open((Join-Path $unpacked 'lib/net462/Microsoft.Web.WebView2.Core.dll'), [IO.FileMode]::Append)
try { $mutatedDll.WriteByte(0) } finally { $mutatedDll.Dispose() }
$package = Join-Path $testRoot 'package'
New-Item -ItemType Directory -Path $package | Out-Null
[IO.File]::WriteAllText((Join-Path $package 'NMDC.Engine.exe'), 'not executed; compiler preflight fixture')
$rejected = $false
try { & (Join-Path $PSScriptRoot '../build.ps1') -PackageDirectory $package -SdkCache $cache }
catch { if ($_.Exception.Message -like '*Extracted WebView2 SDK checksum mismatch*') { $rejected = $true } else { throw } }
if (!$rejected -or (Test-Path -LiteralPath (Join-Path $package 'Launch.exe'))) { throw 'Tampered SDK extraction was not rejected before compilation.' }
Write-Output 'PASS: tampered SDK cache rejected before compilation despite valid pinned archive.'
