param([Parameter(Mandatory)][string]$OutputPath)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$artifacts = Join-Path $root 'artifacts'
$target = [IO.Path]::GetFullPath($OutputPath)
if (!$target.StartsWith($artifacts + '\', [StringComparison]::OrdinalIgnoreCase) -or (Test-Path $target)) {
    throw 'Expected a new VSIX path under artifacts.'
}
$stage = Join-Path $artifacts ('vsix-' + [guid]::NewGuid().ToString('N'))
$plugin = Join-Path $stage 'node_modules/quickexcel-ts-plugin'
New-Item -ItemType Directory -Path $plugin | Out-Null
Push-Location $stage
try {
    $source = Join-Path $root 'QuickExcel.VSCode'
    $manifest = Get-Content "$source/package.json" -Raw -Encoding utf8 | ConvertFrom-Json
    $manifest.version = ([xml](Get-Content "$root/QuickExcel.Desktop.Avalonia/QuickExcel.Desktop.Avalonia.csproj" -Raw)).SelectSingleNode('/Project/PropertyGroup/Version').InnerText
    $manifest | ConvertTo-Json -Depth 20 | Set-Content package.json -Encoding utf8NoBOM
    Copy-Item "$source/extension.js","$source/README.md" .
    Copy-Item "$source/plugin/*","$root/QuickExcel.Web/src/quickexcel.d.ts" $plugin
    Copy-Item "$artifacts/script-libraries/declarations.json" "$plugin/libraries.json"
    Copy-Item "$root/third_party/office-scripts-docs/NOTICE.md" 'OFFICE-SCRIPTS-NOTICE.md'
    Copy-Item "$root/tools/QuickExcel.ScriptLibraries/NOTICE.md" 'SCRIPT-LIBRARIES-NOTICE.md'
    Copy-Item "$artifacts/script-libraries/THIRD-PARTY-SCRIPT-LIBRARIES.txt" .
    # No npm install: the only dependency is the local TypeScript server plugin.
    Set-Content .vscodeignore '.vscodeignore' -Encoding ascii
    & vsce package --no-yarn --allow-missing-repository --skip-license --out $target
    if ($LASTEXITCODE) { throw 'VSIX packaging failed. Install @vscode/vsce 3.6.2.' }
    $zip = [IO.Compression.ZipFile]::OpenRead($target)
    try {
        foreach ($file in @('index.js','package.json','quickexcel.d.ts','libraries.json')) {
            if (!$zip.GetEntry("extension/node_modules/quickexcel-ts-plugin/$file")) { throw "Missing VSIX file: $file" }
        }
    } finally { $zip.Dispose() }
} finally {
    Pop-Location
    if ((Resolve-Path -LiteralPath $stage).Path -eq $stage) { Remove-Item -LiteralPath $stage -Recurse }
}
