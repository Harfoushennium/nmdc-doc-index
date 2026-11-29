param(
    [Parameter(Mandatory=$true)][string]$PackageDirectory,
    [string]$SdkCache = (Join-Path $PSScriptRoot '../../outputs/webview2-sdk'),
    [switch]$SmokeHost
)
$ErrorActionPreference = 'Stop'
$packageRoot = [IO.Path]::GetFullPath($PackageDirectory)
$enginePath = Join-Path $packageRoot 'NMDC.Engine.exe'
$launchPath = Join-Path $packageRoot 'Launch.exe'
if (!(Test-Path -LiteralPath $enginePath)) { throw 'Build the packaged NMDC.Engine.exe first.' }
if (Test-Path -LiteralPath $launchPath) { throw 'Use a fresh build directory; Launch.exe already exists.' }
$sdkVersion = '1.0.4258.31'
$sdkHash = '56f7f4b8bf9aee4b8efefbbdd4f67d5f74ebd1b100ed0806da71bf76af481aa9'
$SdkCache = [IO.Path]::GetFullPath($SdkCache)
New-Item -ItemType Directory -Force $SdkCache | Out-Null
$sdkPackage = Join-Path $SdkCache 'webview2.nupkg'
if (!(Test-Path -LiteralPath $sdkPackage)) {
    & curl.exe -L --fail --max-time 120 "https://api.nuget.org/v3-flatcontainer/microsoft.web.webview2/$sdkVersion/microsoft.web.webview2.$sdkVersion.nupkg" -o $sdkPackage
    if ($LASTEXITCODE -ne 0) { throw 'Pinned WebView2 SDK download failed.' }
}
if ((Get-FileHash -LiteralPath $sdkPackage -Algorithm SHA256).Hash.ToLowerInvariant() -ne $sdkHash) { throw 'WebView2 SDK checksum mismatch.' }
$unpacked = Join-Path $SdkCache ("unpacked-" + $sdkVersion)
if (!(Test-Path -LiteralPath $unpacked)) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [IO.Compression.ZipFile]::ExtractToDirectory($sdkPackage, $unpacked)
}
# A cached extraction is untrusted even when the original archive is genuine.
Add-Type -AssemblyName System.IO.Compression.FileSystem
$sdkArchive = [IO.Compression.ZipFile]::OpenRead($sdkPackage)
try {
    foreach ($relative in @('lib/net462/Microsoft.Web.WebView2.Core.dll','lib/net462/Microsoft.Web.WebView2.WinForms.dll','runtimes/win-x64/native/WebView2Loader.dll','LICENSE.txt','NOTICE.txt')) {
        $entry = $sdkArchive.GetEntry($relative)
        if (!$entry) { throw "Pinned SDK member missing: $relative" }
        $stream = $entry.Open()
        $hasher = [Security.Cryptography.SHA256]::Create()
        try { $expectedHash = [BitConverter]::ToString($hasher.ComputeHash($stream)).Replace('-','').ToLowerInvariant() }
        finally { $stream.Dispose(); $hasher.Dispose() }
        $cached = Join-Path $unpacked $relative
        if (!(Test-Path -LiteralPath $cached) -or (Get-FileHash -LiteralPath $cached -Algorithm SHA256).Hash.ToLowerInvariant() -ne $expectedHash) {
            throw "Extracted WebView2 SDK checksum mismatch: $relative. Use a fresh SDK cache."
        }
    }
} finally { $sdkArchive.Dispose() }
$sdk = Join-Path $unpacked 'lib/net462'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319/csc.exe'
if (!(Test-Path -LiteralPath $compiler)) { throw '.NET Framework x64 compiler is required on the build machine.' }
$compileArgs = @('/nologo','/optimize+','/target:winexe','/platform:x64',"/out:$launchPath",
    "/win32manifest:$(Join-Path $PSScriptRoot 'Launch.manifest')",'/reference:System.dll','/reference:System.Core.dll',
    '/reference:System.Drawing.dll','/reference:System.Windows.Forms.dll','/reference:System.Web.Extensions.dll',
    "/reference:$(Join-Path $sdk 'Microsoft.Web.WebView2.Core.dll')", "/reference:$(Join-Path $sdk 'Microsoft.Web.WebView2.WinForms.dll')",
    (Join-Path $PSScriptRoot 'Program.cs'),(Join-Path $PSScriptRoot 'ShellPolicy.cs'),(Join-Path $PSScriptRoot 'EngineJob.cs'),(Join-Path $PSScriptRoot 'ExportDelivery.cs'))
if ($SmokeHost) { $compileArgs += @('/define:NATIVE_SMOKE','/main:NMDC.Desktop.NativeSmoke',(Join-Path $PSScriptRoot 'tests/NativeSmoke.cs')) }
& $compiler @compileArgs
if ($LASTEXITCODE -ne 0) { throw 'Desktop host compilation failed.' }
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Launch.exe.config') -Destination $packageRoot -Force
foreach ($name in @('Microsoft.Web.WebView2.Core.dll','Microsoft.Web.WebView2.WinForms.dll')) {
    Copy-Item -LiteralPath (Join-Path $sdk $name) -Destination $packageRoot -Force
}
Copy-Item -LiteralPath (Join-Path $unpacked 'runtimes/win-x64/native/WebView2Loader.dll') -Destination $packageRoot -Force
Copy-Item -LiteralPath (Join-Path $unpacked 'LICENSE.txt') -Destination (Join-Path $packageRoot 'WebView2-LICENSE.txt') -Force
Copy-Item -LiteralPath (Join-Path $unpacked 'NOTICE.txt') -Destination (Join-Path $packageRoot 'WebView2-NOTICE.txt') -Force
$meta = [ordered]@{
    sdk = $sdkVersion
    sdk_sha256 = $sdkHash
    runtime = 'Installed .NET Framework 4.7.2+ and Evergreen WebView2 Runtime required; no automatic installation'
    host_kind = $(if ($SmokeHost) { 'TEST_ONLY' } else { 'CANDIDATE' })
    launch_sha256 = (Get-FileHash -LiteralPath $launchPath -Algorithm SHA256).Hash.ToLowerInvariant()
    engine_sha256 = (Get-FileHash -LiteralPath $enginePath -Algorithm SHA256).Hash.ToLowerInvariant()
} | ConvertTo-Json
[IO.File]::WriteAllText((Join-Path $packageRoot 'desktop-build.json'), $meta, [Text.UTF8Encoding]::new($false))
Write-Output "Desktop host built ($($env:COMPUTERNAME)): $packageRoot"
