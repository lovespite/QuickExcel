[CmdletBinding()]
param([Parameter(Mandatory)][string]$PackageDirectory)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$root = Split-Path $PSScriptRoot -Parent
$package = (Resolve-Path -LiteralPath $PackageDirectory).Path
$id = [guid]::NewGuid().ToString('N')
$work = Join-Path $root "artifacts/msi-tests/$id"
$folder = Join-Path $work 'custom install'
$state = "Software\QuickExcel-MsiTest-$id"
$pathVariable = "QuickExcelMsiTestPath_$id"
$installer = New-Object -ComObject WindowsInstaller.Installer
$productCodes = @{}
$taskName = "QuickExcel-MsiTest-$id"
$taskRegistered = $false
$wix = "$root/artifacts/tools/wix4/wix.exe"
$msi = @(Get-ChildItem -LiteralPath $package -Filter '*.msi')
if ($msi.Count -ne 1) { throw 'Supply the directory created by build-msi.ps1.' }
$msi = $msi[0].FullName
$signed = Get-AuthenticodeSignature -LiteralPath $msi
if (-not $signed.SignerCertificate) { throw 'Expected a signed production MSI.' }
. "$PSScriptRoot/windows-signing.ps1"
Assert-QuickExcelCodeSignature $msi $signed.SignerCertificate.Thumbprint
New-Item -ItemType Directory -Path $work | Out-Null

function Assert([bool]$condition, [string]$message) { if (-not $condition) { throw $message } }
function Install([string]$label, [string[]]$options, [int]$expected = 0) {
    $log = Join-Path $work "$label.log"
    $argsText = @($options | ForEach-Object {
        if ($_ -match '^/') { $_ }
        elseif ($_ -match '^([A-Z]+)=(.*)$') { $Matches[1] + '="' + $Matches[2] + '"' }
        elseif ([IO.Path]::IsPathFullyQualified($_)) { '"' + [IO.Path]::GetFullPath($_) + '"' }
        else { '"' + $_ + '"' }
    }) + @('/qn','/norestart','/l*v',('"' + $log + '"'))
    $process = Start-Process msiexec.exe -ArgumentList $argsText -WindowStyle Hidden -PassThru
    if (-not $process.WaitForExit(180000)) { throw "$label exceeded three minutes. See $log" }
    Assert ($process.ExitCode -eq $expected) "$label returned $($process.ExitCode), expected $expected. See $log"
}
function ReadReg([string]$key, [string]$name) {
    [Microsoft.Win32.Registry]::GetValue("HKEY_CURRENT_USER\$key", $name, $null)
}

# Use the signed MSI itself for administrative extraction. The lifecycle fixtures
# below redirect associations, shortcuts, component IDs and the environment row
# to disposable names so a developer's installed applications and Path stay intact.
Install 'extract' @('/a',$msi,("TARGETDIR=" + (Join-Path $work 'image')))
$imageCli = @(Get-ChildItem "$work/image" -Filter quickxl-cli.exe -File -Recurse)
Assert ($imageCli.Count -eq 1) 'Missing CLI in administrative image.'
$version = (& $imageCli[0].FullName --version)
$imageRoot = Split-Path (Split-Path $imageCli[0].FullName -Parent) -Parent
$metadata = Get-Content -Raw "$package/msi-release.json" | ConvertFrom-Json
$manifestPath = Join-Path $metadata.sourceDirectory 'release.json'
Assert ((Get-FileHash -LiteralPath $msi).Hash -eq $metadata.msiSha256) 'MSI hash mismatch.'
Assert ((Get-FileHash -LiteralPath $manifestPath).Hash -eq $metadata.manifestSha256) 'Source package manifest mismatch.'
$release = Get-Content -Raw $manifestPath | ConvertFrom-Json
Assert ($version -eq $release.version) 'CLI version mismatch.'
Assert (Test-Path "$imageRoot/bin/quickexcel-scripts.vsix") 'Missing VS Code extension.'
$sourceLink = $metadata.PSObject.Properties['jscSourceUrl']
if ([version]$version -ge [version]'14.7.1') {
    Assert ($null -ne $sourceLink) 'Missing JSC source address in MSI release metadata.'
}
if ($sourceLink) {
    . "$PSScriptRoot/jsc-installer-notices.ps1"
    $url = Resolve-JscSourceUrl $sourceLink.Value
    $licenses = Join-Path $imageRoot 'JSC-Licenses'
    $expectedNotices = Join-Path $work 'expected-jsc-notices'
    Write-JscInstallerNotices "$($metadata.sourceDirectory)/JSC-Licenses" $expectedNotices $release.sourceHead $url
    Assert (-not (Get-ChildItem -LiteralPath $imageRoot -File -Recurse -Filter 'JSC-CORRESPONDING-SOURCE.zip')) 'MSI contains the JSC source archive.'
    Assert ((Get-Content -Raw -LiteralPath "$licenses/JSC-SOURCE.txt").Trim() -ceq $url) 'MSI source address mismatch.'
    foreach ($name in @('JSC-REBUILD.txt','JSC-THIRD-PARTY-NOTICES.txt')) {
        Assert ((Get-FileHash -LiteralPath "$licenses/$name").Hash -eq (Get-FileHash -LiteralPath "$expectedNotices/$name").Hash) "MSI notice mismatch: $name"
        Assert ((Get-Content -Raw -LiteralPath "$licenses/$name").Contains('JSC-SOURCE.txt')) "Missing source link in $name"
    }
    Assert ((Get-Content -LiteralPath "$licenses/JSC-REBUILD.txt" -TotalCount 1) -ceq "QuickExcel source revision: $($release.sourceHead)") 'Missing source revision.'
}
foreach ($file in $release.files) {
    if ($sourceLink -and $file.path -in @('JSC-Licenses/JSC-CORRESPONDING-SOURCE.zip','JSC-Licenses/JSC-REBUILD.txt','JSC-Licenses/JSC-THIRD-PARTY-NOTICES.txt')) { continue }
    Assert ((Get-FileHash -LiteralPath (Join-Path $imageRoot $file.path)).Hash -eq $file.sha256) "Extracted payload mismatch: $($file.path)"
}
Assert ((Get-FileHash -LiteralPath "$imageRoot/Licenses/WIX-SOURCE.zip").Hash -eq 'E122C95B3C7C7082855D7A77EED595550F4F8CF6BDAE294431EAE57F0F454D97') 'Missing MSI UI corresponding source.'
& python "$PSScriptRoot/test-headless.py" $imageCli[0].FullName
if ($LASTEXITCODE) { throw 'MSI console integration failed.' }
$check = Join-Path $work 'desktop-check'
$desktop = Start-Process (Join-Path $imageRoot 'quickxl.exe') -ArgumentList @('--self-check',('"' + $check + '"')) -WindowStyle Hidden -Wait -PassThru
Assert ($desktop.ExitCode -eq 0 -and (Get-Content -Raw "$check/result.json" | ConvertFrom-Json).passed) 'MSI desktop self-check failed.'

$guidMap = @{}
$template = (Get-Content -Raw -Encoding utf8 "$PSScriptRoot/msi/Package.wxs").Replace('Software\QuickExcel', $state).
    Replace('Software\Classes', "$state\Classes").Replace('Software\RegisteredApplications', "$state\RegisteredApplications").
    Replace('Name="QuickExcel" Target=', ('Name="QuickExcel fixture ' + $id + '" Target=')).
    Replace('Name="Path" Action=', ('Name="' + $pathVariable + '" Action=')).Replace('Name="QuickExcel" Manufacturer=', ('Name="QuickExcel MSI fixture ' + $id + '" Manufacturer=')).
    Replace('Id="INSTALLFOLDER" Name="QuickExcel"', ('Id="INSTALLFOLDER" Name="QuickExcelTest-' + $id + '"'))
$template = [regex]::Replace($template, '(?<=Guid="|UpgradeCode=")[A-Fa-f0-9-]{36}', {
    param($match)
    if (-not $guidMap.ContainsKey($match.Value)) { $guidMap[$match.Value] = [guid]::NewGuid().ToString() }
    $guidMap[$match.Value]
})
# An identified MSI predecessor is synthesized for this first release. Exercise the
# identical transaction tables with small payloads and a real console image in use.
$cliSource = $imageCli[0].FullName
$dummy = Join-Path $work 'desktop.txt'
$desktopGuid = [guid]::NewGuid()
$cliGuid = [guid]::NewGuid()
$oldArchiveGuid = [guid]::NewGuid()
$payload = @"
<Wix xmlns="http://wixtoolset.org/schemas/v4/wxs"><Fragment>
 <DirectoryRef Id="INSTALLFOLDER"><Directory Id="Bin" Name="bin" />
 <Component Id="MainFile" Guid="$desktopGuid"><File Source="$dummy" Name="desktop.txt" KeyPath="yes" /></Component></DirectoryRef>
 <DirectoryRef Id="Bin"><Component Id="ConsoleFile" Guid="$cliGuid"><File Source="$cliSource" Name="quickxl-cli.exe" KeyPath="yes" /></Component></DirectoryRef>
 <DirectoryRef Id="INSTALLFOLDER"><Directory Id="OldJscLicenses" Name="JSC-Licenses"><Component Id="OldSourceArchive" Guid="$oldArchiveGuid"><File Source="$dummy" Name="JSC-CORRESPONDING-SOURCE.zip" KeyPath="yes" /></Component></Directory></DirectoryRef>
 <ComponentGroup Id="DesktopFiles"><ComponentRef Id="MainFile"/><ComponentRef Id="OldSourceArchive"/></ComponentGroup>
 <ComponentGroup Id="CliFiles"><ComponentRef Id="ConsoleFile"/></ComponentGroup>
</Fragment></Wix>
"@
Set-Content -LiteralPath "$work/Payload.wxs" -Value $payload -Encoding utf8
# Install the complete release payload in the upgrade successor. Give every
# test component its own GUID to keep component reference counts independent.
$fullPayload = (Get-Content -Raw (Join-Path $package 'build/Payload.wxs')).Replace(
    '<ComponentGroup Id="DesktopFiles">', '<ComponentGroup Id="DesktopFiles"><ComponentRef Id="MainFile" />')
$cliComponent = ([xml]$fullPayload).SelectSingleNode('//*[local-name()="File" and @Name="quickxl-cli.exe"]').ParentNode.Guid
$fullPayload = [regex]::Replace($fullPayload, '(?<=Guid=")[a-f0-9-]{36}', {
    param($match)
    if ($match.Value -eq $cliComponent) { return $cliGuid.ToString() }
    [guid]::NewGuid().ToString()
})
$fullPayload = $fullPayload.Replace('<DirectoryRef Id="INSTALLFOLDER">', ('<DirectoryRef Id="INSTALLFOLDER"><Component Id="MainFile" Guid="' + $desktopGuid + '"><File Source="' + $dummy + '" Name="desktop.txt" KeyPath="yes" /></Component>'))
Set-Content -LiteralPath "$work/FullPayload.wxs" -Value $fullPayload -Encoding utf8
$checks = Join-Path $package 'build/native/Release/InstallerChecks.dll'
Push-Location (Join-Path $package 'build')
try {
    foreach ($variant in @('old','new','rollback','missing-runtime')) {
        $v = if ($variant -eq 'old') { '10.99.0' } else { $version }
        $code = '{' + [guid]::NewGuid().ToString().ToUpperInvariant() + '}'
        $productCodes[$variant] = $code
        $source = $template
        if ($variant -eq 'rollback') {
            $source = $source.Replace('<InstallExecuteSequence>', '<CustomAction Id="InjectFailure" Directory="INSTALLFOLDER" ExeCommand="&quot;[SystemFolder]cmd.exe&quot; /d /c exit 1" Execute="deferred" Impersonate="yes" Return="check" /><InstallExecuteSequence><Custom Action="InjectFailure" After="InstallFiles" />')
        }
        if ($variant -eq 'missing-runtime') { $source = $source.Replace('Software\Microsoft\EdgeUpdate', "$state\MissingRuntime") }
        Set-Content -LiteralPath "$work/$variant.wxs" -Value $source -Encoding utf8
        Set-Content -LiteralPath $dummy -Value $v
        $files = if ($variant -eq 'new') { "$work/FullPayload.wxs" } else { "$work/Payload.wxs" }
        & $wix build "$work/$variant.wxs" $files -arch x64 -culture zh-CN -ext WixToolset.UI.wixext/4.0.6 -d "Version=$v" -d "ProductCode=$code" -d "Checks=$checks" -d "Icon=$root/QuickExcel.Desktop.Avalonia/Assets/QuickExcel.ico" -d "LicenseRtf=$PSScriptRoot/msi/notices.rtf" -pdbtype none -out "$work/$variant.msi"
        if ($LASTEXITCODE) { throw 'Lifecycle fixture build failed.' }
    }
} finally { Pop-Location }
$bin = Join-Path $folder 'bin'
$envKey = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Environment', $true)
try {
    Assert ($null -eq (ReadReg 'Environment' $pathVariable)) 'Fixture name collision.'
    Install 'missing-runtime' @('/i',"$work/missing-runtime.msi","INSTALLFOLDER=$folder") 1603
    Install 'defaults' @('/i',"$work/old.msi","INSTALLFOLDER=$folder")
    Assert (Test-Path -LiteralPath "$folder/JSC-Licenses/JSC-CORRESPONDING-SOURCE.zip") 'Predecessor fixture is missing the old source archive.'
    Assert ((Test-Path "$folder/desktop.txt") -and -not (Test-Path "$bin/quickxl-cli.exe")) 'Unexpected default features.'
    Assert ((ReadReg "$state\Capabilities\FileAssociations" '.xlsq') -eq 'QuickExcel.xlsq') 'Missing default association.'
    Install 'add-cli' @('/i',"$work/old.msi",'ADDLOCAL=Cli')
    Assert ((ReadReg 'Environment' $pathVariable) -eq $bin) 'CLI Path was not added.'
    Install 'remove-cli' @('/i',"$work/old.msi",'REMOVE=Cli')
    Assert (-not (Test-Path "$bin/quickxl-cli.exe") -and -not (ReadReg 'Environment' $pathVariable)) 'CLI removal left files or Path.'
    $existing = "C:\fixture-before;$bin\;C:\fixture-after"
    $envKey.SetValue($pathVariable,$existing,[Microsoft.Win32.RegistryValueKind]::ExpandString)
    Install 'add-existing-path' @('/i',"$work/old.msi",'ADDLOCAL=Cli')
    Assert ((ReadReg 'Environment' $pathVariable) -eq $existing) 'Changed existing Path.'
    $advertisement = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey("$state\Capabilities\FileAssociations", $true)
    try { $advertisement.DeleteValue('.xlsq') } finally { $advertisement.Dispose() }
    Install 'repair' @('/fa',"$work/old.msi")
    Assert (-not (ReadReg "$state\Capabilities\FileAssociations" '.xlsq')) 'Repair re-enabled a deselected association.'
    $lock = [IO.File]::Open("$bin/quickxl-cli.exe",'Open','Read','None')
    try { Install 'in-use' @('/i',"$work/new.msi") 1603 }
    finally { $lock.Dispose() }
    Assert ((Get-Content -Raw "$work/in-use.log") -match 'QuickExcel files are in use') 'Missing diagnostic for the locked application.'
    Install 'failed-upgrade' @('/i',"$work/rollback.msi") 1603
    Assert ($installer.ProductState($productCodes.old) -eq 5) 'Rollback lost the old MSI registration.'
    Assert (Test-Path -LiteralPath "$folder/JSC-Licenses/JSC-CORRESPONDING-SOURCE.zip") 'Rollback lost the predecessor source archive.'
    Assert ((Get-Content -Raw "$folder/desktop.txt").Trim() -eq '10.99.0' -and (Test-Path "$bin/quickxl-cli.exe")) 'Rollback lost old package.'
    $scheduledOutput = Join-Path $work 'scheduled.xlsx'
    $scheduledInput = Join-Path $work 'input.xlsx'
    & python -c "import runpy,sys,pathlib; runpy.run_path(sys.argv[1])['workbook'](pathlib.Path(sys.argv[2]))" "$PSScriptRoot/test-headless.py" $scheduledInput
    if ($LASTEXITCODE) { throw 'Scheduled input creation failed.' }
    $scheduledScript = Join-Path $work 'scheduled.js'
    Set-Content -LiteralPath $scheduledScript -Value "export function main(w){ w.getActiveCell().setValue(123); }"
    $action = New-ScheduledTaskAction -Execute "$bin\quickxl-cli.exe" -Argument ('run "' + $scheduledInput + '" --script "' + $scheduledScript + '" --out "' + $scheduledOutput + '"')
    $user = [Security.Principal.WindowsIdentity]::GetCurrent().Name
    foreach ($logon in @('S4U','Interactive')) {
        try {
            $principal = New-ScheduledTaskPrincipal -UserId $user -LogonType $logon -RunLevel Limited
            Register-ScheduledTask -TaskName $taskName -Action $action -Principal $principal -ErrorAction Stop | Out-Null
            $taskRegistered = $true; break
        } catch { Write-Warning "Scheduler $logon registration: $($_.Exception.Message)" }
    }
    Install 'upgrade' @('/i',"$work/new.msi")
    if ($sourceLink) {
        Assert (-not (Test-Path -LiteralPath "$folder/JSC-Licenses/JSC-CORRESPONDING-SOURCE.zip")) 'Upgrade left the old JSC source archive installed.'
        Assert ((Get-Content -Raw -LiteralPath "$folder/JSC-Licenses/JSC-SOURCE.txt").Trim() -ceq $url) 'Upgrade lost the JSC source address.'
    }
    Assert ($installer.ProductState($productCodes.old) -eq -1) 'Old MSI registration remained after major upgrade.'
    Assert ((Get-Content -Raw "$folder/desktop.txt").Trim() -eq $version -and (Test-Path "$bin/quickxl-cli.exe")) 'Upgrade lost path or CLI choice.'
    Assert (-not (ReadReg "$state\Capabilities\FileAssociations" '.xlsq')) 'Upgrade re-enabled association.'
    Assert ((& "$bin/quickxl-cli.exe" --version) -eq $version) 'Installed CLI version mismatch.'
    Assert (Test-Path "$bin/quickexcel-scripts.vsix") 'CLI upgrade omitted VSIX.'
    $terminal = [Diagnostics.ProcessStartInfo]::new($env:ComSpec)
    $terminal.Arguments = '/d /c quickxl-cli --version'
    $terminal.WorkingDirectory = $work
    $terminal.UseShellExecute = $false
    $terminal.CreateNoWindow = $true
    $terminal.RedirectStandardOutput = $true
    $terminal.Environment['Path'] = (ReadReg 'Environment' $pathVariable) + ';' + $env:Path
    $child = [Diagnostics.Process]::Start($terminal)
    try {
        $foundVersion = $child.StandardOutput.ReadToEnd().Trim()
        $child.WaitForExit()
        Assert ($child.ExitCode -eq 0 -and $foundVersion -eq $version) 'Fresh shell failed CLI lookup through the installed Path entry.'
    } finally { $child.Dispose() }
    $installedCheck = Join-Path $work 'installed-self-check'
    $desktop = Start-Process "$folder/quickxl.exe" -ArgumentList @('--self-check',('"' + $installedCheck + '"')) -WindowStyle Hidden -Wait -PassThru
    Assert ($desktop.ExitCode -eq 0 -and (Get-Content -Raw "$installedCheck/result.json" | ConvertFrom-Json).passed) 'Installed desktop/worker self-check failed.'
    if ($taskRegistered) {
        Start-ScheduledTask -TaskName $taskName
        $until = (Get-Date).AddSeconds(60)
        do { Start-Sleep -Milliseconds 300 } while ((Get-Date) -lt $until -and -not (Test-Path $scheduledOutput))
        Assert (Test-Path $scheduledOutput) "Pre-upgrade scheduled CLI action failed: $((Get-ScheduledTaskInfo $taskName).LastTaskResult)"
        Write-Host "PASS: scheduled XLSX publication using $logon logon."
    }
    Install 'downgrade' @('/i',"$work/old.msi") 1603
    Install 'remove-upgraded-cli' @('/i',"$work/new.msi",'REMOVE=Cli')
    Assert (-not (Test-Path "$bin/quickexcel-scripts.vsix")) 'Removing CLI retained its VSIX payload.'
    Install 'remove' @('/x',$productCodes.new)
    Assert ((ReadReg 'Environment' $pathVariable) -eq $existing) 'Uninstall removed user-owned Path.'
    Install 'without-association' @('/i',"$work/new.msi",'ADDLOCAL=Cli')
    Assert (Test-Path "$env:LOCALAPPDATA/Programs/QuickExcelTest-$id/bin/quickxl-cli.exe") 'Default per-user install location failed.'
    Assert (Test-Path "$env:LOCALAPPDATA/Programs/QuickExcelTest-$id/quickxl.exe") 'CLI installation must include the shared desktop runtime.'
    Assert (-not (ReadReg "$state\Capabilities\FileAssociations" '.xlsq')) 'Unselected XLSQ association was registered.'
    Install 'final-remove' @('/x',$productCodes.new)
} finally {
    if ($taskRegistered) { Unregister-ScheduledTask -TaskName $taskName -Confirm:$false }
    foreach ($code in $productCodes.Values) {
        if ($installer.ProductState($code) -in @(1,5)) { Install 'cleanup' @('/x',$code) }
    }
    $envKey.DeleteValue($pathVariable,$false)
    $envKey.Dispose()
    [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($state,$false)
}
Write-Host "PASS: MSI extraction, installed payload, maintenance, upgrade, rollback and ownership. Evidence $work"
