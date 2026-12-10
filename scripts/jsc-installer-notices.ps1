function Resolve-JscSourceUrl([string]$Url) {
    $Url = $Url.Trim()
    $uri = $null
    if (-not [Uri]::TryCreate($Url, [UriKind]::Absolute, [ref]$uri) -or
        $uri.Scheme -ne 'https' -or $uri.UserInfo -or $Url -match '\s') {
        throw 'Supply -JscSourceUrl with the public HTTPS address of the exact corresponding source, including QuickExcel modifications and build scripts.'
    }
    return $Url
}

function Write-JscInstallerNotices([string]$SourceDirectory, [string]$DestinationDirectory, [string]$SourceRevision, [string]$SourceUrl) {
    $rebuildName = 'JSC-REBUILD.txt'
    $noticesName = 'JSC-THIRD-PARTY-NOTICES.txt'
    $rebuild = Get-Content -LiteralPath (Join-Path $SourceDirectory $rebuildName) -Raw
    $notices = Get-Content -LiteralPath (Join-Path $SourceDirectory $noticesName) -Raw
    $archiveReference = 'Corresponding source and QuickExcel bridge/build adjustments are supplied in JSC-CORRESPONDING-SOURCE.zip.'
    $noticeReference = 'Original source headers and additional notices are retained in the accompanying source archives.'
    if (-not $rebuild.Contains($archiveReference) -or -not $notices.Contains($noticeReference)) {
        throw 'The JSC source archive references in the release notices have changed.'
    }
    $rebuild = $rebuild.Replace($archiveReference, 'Download the corresponding source, including QuickExcel bridge/build adjustments, from the address in JSC-SOURCE.txt.')
    $notices = $notices.Replace($noticeReference, 'Original source headers and additional notices are available with the corresponding source; see JSC-SOURCE.txt.')

    New-Item -ItemType Directory -Path $DestinationDirectory -Force | Out-Null
    Set-Content -LiteralPath (Join-Path $DestinationDirectory 'JSC-SOURCE.txt') -Value $SourceUrl -Encoding utf8
    Set-Content -LiteralPath (Join-Path $DestinationDirectory $rebuildName) -Value ("QuickExcel source revision: $SourceRevision`n" + $rebuild) -NoNewline -Encoding utf8
    Set-Content -LiteralPath (Join-Path $DestinationDirectory $noticesName) -Value $notices -NoNewline -Encoding utf8
}
