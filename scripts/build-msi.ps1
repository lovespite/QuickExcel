[CmdletBinding()]
param([Parameter(Mandatory)][string]$CertificateThumbprint, [switch]$UseActivePackage,
      [string]$JscSourceUrl = 'https://github.com/lovespite/QuickExcel')
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
. "$PSScriptRoot/jsc-installer-notices.ps1"
$JscSourceUrl = Resolve-JscSourceUrl $JscSourceUrl
$root = Split-Path $PSScriptRoot -Parent
$artifacts = Join-Path $root 'artifacts'
if (-not $UseActivePackage) {
    & "$PSScriptRoot/build-quickexcel.ps1" -SkipTests -RunSmoke -CodeSigningCertificateThumbprint $CertificateThumbprint
}
$pointer = Get-Content -Raw -LiteralPath "$artifacts/avalonia/active-windows.json" | ConvertFrom-Json
$source = (Resolve-Path -LiteralPath $pointer.directory).Path
$manifest = Join-Path $source 'release.json'
if (-not $source.StartsWith($artifacts + '\', [StringComparison]::OrdinalIgnoreCase) -or
    (Get-FileHash -LiteralPath $manifest).Hash -ne $pointer.manifestSha256) { throw 'Invalid active package pointer.' }
$release = Get-Content -Raw -LiteralPath $manifest | ConvertFrom-Json
$version = ([xml](Get-Content -Raw "$root/QuickExcel.Desktop.Avalonia/QuickExcel.Desktop.Avalonia.csproj")).SelectSingleNode('/Project/PropertyGroup/Version').InnerText
if ($release.version -ne $version -or -not $release.checks.passed -or -not $release.selfContained -or
    $release.workerDeployment -ne 'NativeAOT' -or $release.rid -ne 'win-x64') { throw 'The active package has not passed release verification.' }
$id = [DateTime]::UtcNow.ToString('yyyyMMdd-HHmmss') + '-' + [guid]::NewGuid().ToString('N').Substring(0,8)
$output = Join-Path $artifacts "msi/$id"
$work = Join-Path $output 'build'
New-Item -ItemType Directory -Path $work | Out-Null
$wixDir = Join-Path $artifacts 'tools/wix4'
$wixSource = Join-Path $wixDir 'wix-v4.0.6-source.zip'
$wixHash = 'E122C95B3C7C7082855D7A77EED595550F4F8CF6BDAE294431EAE57F0F454D97'
if (-not (Test-Path -LiteralPath $wixSource)) {
    New-Item -ItemType Directory -Force -Path $wixDir | Out-Null
    $download = Join-Path $work 'wix-source.zip'
    Invoke-WebRequest 'https://codeload.github.com/wixtoolset/wix/zip/refs/tags/v4.0.6' -OutFile $download
    if ((Get-FileHash -LiteralPath $download).Hash -ne $wixHash) { throw 'Unexpected WiX source archive.' }
    Copy-Item -LiteralPath $download -Destination $wixSource
}
if ((Get-FileHash -LiteralPath $wixSource).Hash -ne $wixHash) { throw 'WiX source hash mismatch.' }
$jscNotices = Join-Path $work 'JSC-Licenses'
Write-JscInstallerNotices "$source/JSC-Licenses" $jscNotices $release.sourceHead $JscSourceUrl
$product = & python "$PSScriptRoot/msi/harvest.py" $source "$work/Payload.wxs" $wixSource $jscNotices
if ($LASTEXITCODE) { throw 'MSI payload verification failed.' }
. "$PSScriptRoot/windows-signing.ps1"
foreach ($file in @('quickxl.exe','bin/quickxl-cli.exe','ScriptWorker/QuickExcel.ScriptWorker.exe')) {
    Assert-QuickExcelCodeSignature (Join-Path $source $file) $CertificateThumbprint
}
$wix = Join-Path $wixDir 'wix.exe'
if (-not (Test-Path $wix)) {
    & dotnet tool install wix --version 4.0.6 --tool-path $wixDir
    if ($LASTEXITCODE) { throw 'WiX installation failed.' }
}
& cmake -S "$PSScriptRoot/msi" -B "$work/native" -A x64
if ($LASTEXITCODE) { throw 'MSI checks configuration failed.' }
& cmake --build "$work/native" --config Release
if ($LASTEXITCODE) { throw 'MSI checks build failed.' }
$checks = "$work/native/Release/InstallerChecks.dll"
& "$PSScriptRoot/sign-windows-code.ps1" -CertificateThumbprint $CertificateThumbprint -Path $checks
Push-Location $work
try {
    & $wix extension add WixToolset.UI.wixext/4.0.6
    if ($LASTEXITCODE) { throw 'WiX UI extension installation failed.' }
    $msi = Join-Path $output "QuickExcel-$version-win-x64.msi"
    & $wix build "$PSScriptRoot/msi/Package.wxs" "$work/Payload.wxs" -arch x64 -ext WixToolset.UI.wixext/4.0.6 -culture zh-CN -d "Version=$version" -d "ProductCode=$product" -d "Checks=$checks" -d "Icon=$root/QuickExcel.Desktop.Avalonia/Assets/QuickExcel.ico" -d "LicenseRtf=$PSScriptRoot/msi/notices.rtf" -intermediatefolder "$work/wix" -pdbtype none -out $msi
    if ($LASTEXITCODE) { throw 'MSI link failed.' }
    & "$PSScriptRoot/sign-windows-code.ps1" -CertificateThumbprint $CertificateThumbprint -Path $msi
    (Get-FileHash -LiteralPath $msi).Hash + '  ' + [IO.Path]::GetFileName($msi) | Set-Content -LiteralPath "$msi.sha256" -Encoding ascii
    [ordered]@{version=$version; productCode=$product; sourceDirectory=$source; manifestSha256=$pointer.manifestSha256;
        msiSha256=(Get-FileHash -LiteralPath $msi).Hash; certificateThumbprint=$CertificateThumbprint; jscSourceUrl=$JscSourceUrl} |
        ConvertTo-Json | Set-Content -LiteralPath "$output/msi-release.json" -Encoding utf8
    Write-Host "PASS: $msi"
} finally { Pop-Location }
