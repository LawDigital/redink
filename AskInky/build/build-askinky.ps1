# Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
# P18 W367: builds AskInky.exe (self-contained, single file), the MSI and the portable zip.
#   build-askinky.ps1                 unsigned TEST build  -> dist\AskInky-<v>-TEST-UNSIGNED\
#   build-askinky.ps1 -Sign           signed release build -> dist\AskInky-<v>\ (VISCHER AG, automatic)
#   build-askinky.ps1 -PackageOnly -ExePath <signed AskInky.exe> [-Sign]   MSI + zip from an existing EXE
#   build-askinky.ps1 -Unsigned       release names, NOT signed (W382: delivered unsigned; Alles-signieren signs
#                                     the EXE and rebuilds + signs the MSI from it). Paths: everything lives in AskInky\.
#   build-askinky.ps1 -StepsOnly <AskInkySteps.exe>   builds only the small program of the installer, so that it can be signed;
#   -StepsExe <signed AskInkySteps.exe>   (with -PackageOnly) puts this one into the MSI instead of a newly built one
# Needs the .NET 10 SDK (dotnet; P18 W453, .NET 8 support ended 10.11.2026) and the WiX Toolset 5.0.2 build tool; the script installs WiX into
# .tools\wix (NuGet) when it is missing. WiX is a build tool only; the MSI contains no custom action, dialog or picture of it (2.1.44).
# The installer's own small program (Setup\SetupSteps.vb) is built with the VB compiler of the .NET Framework, which is part of Windows.
param([switch]$Sign, [switch]$Unsigned, [switch]$PackageOnly, [string]$ExePath = '', [string]$Dotnet = '', [string]$Wix = '', [string]$StepsOnly = '', [string]$StepsExe = '')
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$project = Join-Path $root 'AskInky.vbproj'
# 2.1.44: the small program of the installer (Setup\SetupSteps.vb).
function Build-Steps([string]$steps) {
    $vbc = Join-Path $env:windir 'Microsoft.NET\Framework64\v4.0.30319\vbc.exe'
    if (-not (Test-Path $vbc)) { throw "Der VB-Compiler von .NET Framework fehlt: $vbc" }
    & $vbc /nologo /target:winexe /platform:x64 /optimize+ /debug- /optionstrict+ /optionexplicit+ "/win32icon:$(Join-Path $root 'Assets\RedInk.ico')" "/out:$steps" (Join-Path $root 'Setup\SetupSteps.vb')
    if ($LASTEXITCODE -ne 0) { throw 'Das kleine Programm des Installers (SetupSteps.vb) liess sich nicht bauen.' }
}
if ($StepsOnly) { Build-Steps $StepsOnly; Write-Host "Fertig: $StepsOnly"; exit 0 }
if ($StepsExe -and -not (Test-Path $StepsExe)) { throw "Programm des Installers nicht gefunden: $StepsExe" }
[xml]$proj = Get-Content $project -Raw
$version = ($proj.Project.PropertyGroup | Where-Object { $_.Version } | Select-Object -First 1).Version
if (-not $version) { throw 'Version fehlt in AskInky.vbproj.' }
# W382: the .NET 10 SDK is needed to compile (and to fetch WiX once); packaging an existing EXE with a given -Wix needs none.
if (-not $Dotnet) { $Dotnet = (Get-Command dotnet -ErrorAction SilentlyContinue).Source }
if (-not $Dotnet -and -not ($PackageOnly -and $Wix)) { throw 'dotnet (.NET 10 SDK) wurde nicht gefunden.' }
if ($Dotnet -and -not $PackageOnly) {
    $sdk = (& $Dotnet --version) 2>$null
    if (-not $sdk -or [int]($sdk.Split('.')[0]) -lt 10) { throw "Ask Inky braucht das .NET 10 SDK (gefunden: $sdk)." }
}
# 2.1.24 W994 (BUG-16860): minimum embedded .NET runtime (security fixes), from AskInky.vbproj.
$minRuntime = ($proj.Project.PropertyGroup | Where-Object { $_.RedInkMinimumDotnetRuntime } | Select-Object -First 1).RedInkMinimumDotnetRuntime
if (-not $minRuntime) { throw 'RedInkMinimumDotnetRuntime fehlt in AskInky.vbproj.' }
if ($Dotnet -and -not $PackageOnly) {
    $bundled = $null
    $props = Join-Path (Split-Path -Parent $Dotnet) ("sdk\" + $sdk.Trim() + "\Microsoft.NETCoreSdk.BundledVersions.props")
    if (Test-Path $props) { $bundled = ([xml](Get-Content $props -Raw)).Project.PropertyGroup.BundledNETCoreAppPackageVersion | Where-Object { $_ } | Select-Object -First 1 }
    if (-not $bundled -or [version]$bundled -lt [version]$minRuntime) {
        throw "Das .NET SDK $sdk bringt die Laufzeit $bundled mit; Ask Inky braucht mindestens $minRuntime (neueres SDK verwenden)."
    }
}
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'; $env:DOTNET_NOLOGO = '1'
if ($Dotnet -and -not $env:DOTNET_ROOT) { $env:DOTNET_ROOT = Split-Path -Parent $Dotnet }

$label = if ($Sign -or $Unsigned) { "AskInky-$version" } else { "AskInky-$version-TEST-UNSIGNED" }
$dist = Join-Path $root ("dist\" + $label)
$stage = Join-Path $root 'obj\askinky-setup-stage'
if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
New-Item -ItemType Directory -Force $stage, $dist | Out-Null

if (-not $PackageOnly) {
    & $Dotnet publish $project -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -o (Join-Path $root 'obj\publish')
    if ($LASTEXITCODE -ne 0) { throw 'dotnet publish fehlgeschlagen.' }
    # 2.1.24 W994 (BUG-16860): every runtime pack embedded in the EXE must be at least the minimum version.
    $deps = Join-Path $root 'obj\Release\net10.0-windows\win-x64\AskInky.deps.json'
    if (-not (Test-Path $deps)) { throw "Laufzeit-Prüfung: $deps fehlt." }
    $packs = @((Get-Content $deps -Raw | ConvertFrom-Json).libraries.PSObject.Properties | Where-Object { $_.Name -like 'runtimepack.*' } | ForEach-Object { $_.Name })
    if ($packs.Count -lt 2) { throw 'Laufzeit-Prüfung: keine eingebetteten Laufzeitpakete gefunden.' }
    foreach ($pk in $packs) {
        $pv = $pk.Split('/')[-1]
        if ([version]$pv -lt [version]$minRuntime) { throw "Laufzeit-Prüfung: $pk ist älter als $minRuntime." }
        Write-Host "Laufzeit: $pk"
    }
    $ExePath = Join-Path $root 'obj\publish\AskInky.exe'
}
if (-not (Test-Path $ExePath)) { throw "AskInky.exe nicht gefunden: $ExePath" }
Copy-Item $ExePath (Join-Path $stage 'AskInky.exe')
Copy-Item (Join-Path $root 'LICENSE.txt') (Join-Path $stage 'LICENSE.txt')
Copy-Item (Join-Path $root 'Assets\RedInk.ico') (Join-Path $stage 'RedInk.ico')
# Licence page of the installer: RTF made from LICENSE.txt (plain text, escaped, Unicode as \uN?).
$lic = [IO.File]::ReadAllText((Join-Path $root 'LICENSE.txt'))
$sb = New-Object Text.StringBuilder
[void]$sb.Append('{\rtf1\ansi\deff0{\fonttbl{\f0 Segoe UI;}}\fs16 ')
foreach ($ch in $lic.ToCharArray()) { $c = [int]$ch; if ($ch -eq '\' -or $ch -eq '{' -or $ch -eq '}') { [void]$sb.Append('\' + $ch) } elseif ($c -eq 10) { [void]$sb.Append('\par ') } elseif ($c -eq 13) { } elseif ($c -gt 127) { [void]$sb.Append('\u' + $(if ($c -gt 32767) { $c - 65536 } else { $c }) + '?') } else { [void]$sb.Append($ch) } }
[void]$sb.Append('}')
[IO.File]::WriteAllText((Join-Path $stage 'License.rtf'), $sb.ToString(), (New-Object Text.ASCIIEncoding))
$steps = Join-Path $stage 'AskInkySteps.exe'
if ($StepsExe) { Copy-Item $StepsExe $steps } else { Build-Steps $steps }
if ($Sign) { & (Join-Path $PSScriptRoot 'sign-askinky.ps1') -Path (Join-Path $stage 'AskInky.exe'), $steps; if ($LASTEXITCODE -ne 0) { throw 'Signieren der Programme fehlgeschlagen.' } }

if (-not $Wix) {
    $Wix = Join-Path $root '.tools\wix\wix.exe'
    if (-not (Test-Path $Wix)) {
        & $Dotnet tool install wix --version 5.0.2 --tool-path (Join-Path $root '.tools\wix')
        if ($LASTEXITCODE -ne 0) { throw 'WiX 5.0.2 konnte nicht installiert werden.' }
    }
}
$msi = Join-Path $dist ("AskInky-$version-x64.msi")
Push-Location $root
try {
  # 2.1.44: no WiX extension; they would bring WiX code and dialogs (MS-RL) into the MSI.
  & $Wix build (Join-Path $root 'Setup\Package.wxs') (Join-Path $root 'Setup\Dialogs.wxs') -arch x64 -d "ProductVersion=$version" -d "SourceDir=$stage" -o $msi
if ($LASTEXITCODE -ne 0) { throw 'MSI-Build fehlgeschlagen.' }
} finally { Pop-Location }
if ($Sign) { & (Join-Path $PSScriptRoot 'sign-askinky.ps1') -Path $msi; if ($LASTEXITCODE -ne 0) { throw 'Signieren des MSI fehlgeschlagen.' } }

$zip = Join-Path $dist ("AskInky-$version-portable.zip")
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path (Join-Path $stage 'AskInky.exe'), (Join-Path $stage 'LICENSE.txt') -DestinationPath $zip
Remove-Item (Join-Path $dist '*.wixpdb') -ErrorAction SilentlyContinue

$lines = foreach ($f in Get-ChildItem $dist -File | Where-Object { $_.Name -ne 'SHA256SUMS.txt' -and $_.Name -ne 'build-info.json' }) {
    '{0}  {1}' -f (Get-FileHash $f.FullName -Algorithm SHA256).Hash.ToLower(), $f.Name
}
[IO.File]::WriteAllLines((Join-Path $dist 'SHA256SUMS.txt'), $lines)
$info = [ordered]@{ product = 'askinky-windows'; version = $version; signed = [bool]$Sign; builtAt = (Get-Date).ToString('s');
    files = @(Get-ChildItem $dist -File | Where-Object { $_.Name -like 'AskInky-*' } | ForEach-Object { [ordered]@{ name = $_.Name; size = $_.Length; sha256 = (Get-FileHash $_.FullName -Algorithm SHA256).Hash.ToLower() } }) }
[IO.File]::WriteAllText((Join-Path $dist 'build-info.json'), ($info | ConvertTo-Json -Depth 4), (New-Object Text.UTF8Encoding($false)))
Write-Host "Fertig: $dist"
