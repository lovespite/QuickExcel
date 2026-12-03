param([Parameter(Mandatory)][string]$Vsix, [Parameter(Mandatory)][string]$Cli)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$work = Join-Path $root ('artifacts/vscode-test-' + [guid]::NewGuid().ToString('N'))
$folder = Join-Path $work 'workspace'
New-Item -ItemType Directory -Path $folder | Out-Null
$env:QE_TEST_CLI = (Resolve-Path $Cli).Path
try {
    $common = @('--user-data-dir', "$work/profile", '--extensions-dir', "$work/extensions")
    & code.cmd @common --install-extension (Resolve-Path $Vsix).Path
    if ($LASTEXITCODE) { throw 'Extension installation failed.' }
    $extension = (Get-ChildItem "$work/extensions/quickexcel.quickexcel-scripts-*" -Directory).FullName
    $exe = Join-Path (Split-Path (Get-Command code.cmd).Source) '../Code.exe'
    $argv = $common + @('--disable-updates','--disable-gpu','--disable-workspace-trust','--skip-welcome','--skip-release-notes',
        "--extensionDevelopmentPath=$extension","--extensionTestsPath=$root/QuickExcel.VSCode/test.js",$folder)
    $process = Start-Process $exe -ArgumentList ($argv | ForEach-Object { '"' + $_ + '"' }) -WindowStyle Hidden -PassThru -RedirectStandardOutput "$work/out" -RedirectStandardError "$work/err"
    if (!$process.WaitForExit(120000) -or $process.ExitCode -or !(Test-Path "$folder/passed")) {
        Get-Content "$work/err" -Tail 12
        throw "VS Code test failed. See $work/profile/logs"
    }
    Write-Host 'PASS: VSIX installation, IntelliSense, diagnostics and CLI task'
} finally {
    Remove-Item Env:QE_TEST_CLI
    if ((Test-Path "$folder/passed") -and (Resolve-Path $work).Path -eq [IO.Path]::GetFullPath($work)) {
        Remove-Item -LiteralPath $work -Recurse -Force
    }
}
