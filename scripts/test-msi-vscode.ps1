# Exercise the real UI sequence in a disposable MSI. Substitute the user's
# answer and code.cmd destination so no real editor profile changes.
param([Parameter(Mandatory)][string]$Vsix)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$id = [guid]::NewGuid().ToString('N')
$work = Join-Path $root "artifacts/msi-vscode-$id"
$product = '{' + [guid]::NewGuid().ToString().ToUpperInvariant() + '}'
$installer = New-Object -ComObject WindowsInstaller.Installer
$vsixFile = (Resolve-Path $Vsix).Path
New-Item -ItemType Directory -Path $work | Out-Null
Push-Location $work
try {
    Copy-Item "$PSScriptRoot/msi/CMakeLists.txt" .
    $source = Get-Content "$PSScriptRoot/msi/InstallerChecks.cpp" -Raw -Encoding utf8
    $hook = @"
namespace fs = std::filesystem;
#include <fstream>
static const fs::path fixture = LR"($work)";
static int answer(HWND, LPCWSTR, LPCWSTR, UINT flags) {
    std::ofstream(fixture / "answer", std::ios::app) << flags << std::endl;
    return fs::exists(fixture / "yes") ? IDYES : IDNO;
}
#define MessageBoxW answer
"@
    if (!$source.Contains('auto code = findVSCode();') -or !$source.Contains('namespace fs = std::filesystem;')) { throw 'Update fixture hook.' }
    $source.Replace('namespace fs = std::filesystem;', $hook).Replace('auto code = findVSCode();',
        'auto code = findVSCode().empty() || fs::exists(fixture / "absent") ? fs::path{} : fixture / "editor & test.cmd";') |
        Set-Content InstallerChecks.cpp -Encoding utf8
    @'
@echo off
if not "%~1"=="--install-extension" exit /b 1
copy /y "%~2" "%~dp0installed.vsix" >nul
'@ | Set-Content -LiteralPath 'editor & test.cmd' -Encoding ascii
    cmake -S . -B native -A x64
    if ($LASTEXITCODE) { throw 'Configure failed.' }
    cmake --build native --config Release
    if ($LASTEXITCODE) { throw 'Build failed.' }
    $package = ([xml](Get-Content "$PSScriptRoot/msi/Package.wxs" -Raw -Encoding utf8)).Wix.Package
    $action = ($package.CustomAction | Where-Object Id -eq OfferVSCode).OuterXml
    $sequence = $package.InstallUISequence.OuterXml
    Copy-Item $vsixFile 'quickexcel-scripts.vsix'
    @"
<Wix xmlns="http://wixtoolset.org/schemas/v4/wxs">
 <Package Name="QuickExcel UI fixture $id" Manufacturer="QuickExcel" Version="1.0.0"
          ProductCode="$product" UpgradeCode="$([guid]::NewGuid())" Scope="perUser">
  <MediaTemplate EmbedCab="yes"/>
  <StandardDirectory Id="LocalAppDataFolder"><Directory Id="INSTALLFOLDER" Name="QE-$id">
    <Component Id="Base" Guid="$([guid]::NewGuid())"><File Source="CMakeLists.txt"/></Component>
    <Directory Id="Bin" Name="bin"><Component Id="Extension" Guid="$([guid]::NewGuid())">
      <File Source="quickexcel-scripts.vsix"/>
    </Component></Directory>
  </Directory></StandardDirectory>
  <Feature Id="Desktop" Level="1"><ComponentRef Id="Base"/></Feature>
  <Feature Id="Cli" Level="2"><ComponentRef Id="Extension"/></Feature>
  <Binary Id="InstallerChecks" SourceFile="native/Release/InstallerChecks.dll"/>
  $action
  $sequence
 </Package>
</Wix>
"@ | Set-Content fixture.wxs -Encoding utf8
    & "$root/artifacts/tools/wix4/wix.exe" build fixture.wxs -arch x64 -o fixture.msi
    if ($LASTEXITCODE) { throw 'Link failed.' }
    foreach ($case in 'desktop','silent','absent','no','yes') {
        if ($case -in 'absent','yes') { New-Item $case -ItemType File | Out-Null }
        $ui = if ($case -eq 'silent') { '/qn' } else { '/qf' }
        $features = if ($case -eq 'desktop') { 'Desktop' } else { 'Desktop,Cli' }
        $process = Start-Process msiexec.exe -WindowStyle Hidden -PassThru -Wait -ArgumentList (
            '/i "{0}\fixture.msi" {1} ADDLOCAL={2} INSTALLFOLDER="{0}\app & test" /l*v "{0}\{3}.log"' -f $work,$ui,$features,$case)
        if ($process.ExitCode -or (Test-Path answer) -ne ($case -in 'no','yes') -or
            (Test-Path installed.vsix) -ne ($case -eq 'yes')) { throw "Unexpected result for $case. See $work" }
        if ($case -eq 'yes' -and (Get-FileHash installed.vsix).Hash -ne (Get-FileHash $vsixFile).Hash) { throw 'Wrong VSIX.' }
        if (Test-Path answer) {
            if ((Get-Content answer -Raw).Trim() -ne '292') { throw 'Expected one Yes/No prompt defaulting to No.' }
            Remove-Item answer
        }
        if ($case -eq 'absent') { Remove-Item absent }
        $process = Start-Process msiexec.exe -WindowStyle Hidden -PassThru -Wait -ArgumentList "/x $product /qn"
        if ($process.ExitCode) { throw 'Fixture uninstall failed.' }
    }
    Write-Host "PASS: MSI VS Code selection cases in $work"
} finally {
    if ($installer.ProductState($product) -eq 5) {
        Start-Process msiexec.exe -WindowStyle Hidden -Wait -ArgumentList "/x $product /qn"
    }
    Pop-Location
}
