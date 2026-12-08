[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
. "$PSScriptRoot\..\config.ps1"

function Get-KoboHeaders {
    return @{
        "Authorization" = "Token $KOBO_TOKEN"
        "Content-Type"  = "application/json"
    }
}

function Get-KoboAllRows([string]$AssetUid, [string[]]$Fields, [string]$QueryJson = "") {
    $fieldsParam = [uri]::EscapeDataString(($Fields | ConvertTo-Json -Compress))
    $all = New-Object System.Collections.ArrayList
    $start = 0
    $limit = 1000

    $wc = New-Object System.Net.WebClient
    $wc.Encoding = [System.Text.Encoding]::UTF8
    $wc.Headers.Add("Authorization", "Token $KOBO_TOKEN")

    while ($true) {
        $url = "https://kf.kobotoolbox.org/api/v2/assets/$AssetUid/data/?fields=$fieldsParam&limit=$limit&start=$start&format=json"
        if ($QueryJson -ne "") {
            $qParam = [uri]::EscapeDataString($QueryJson)
            $url += "&query=$qParam"
        }
        $json = $wc.DownloadString($url)
        $resp = $json | ConvertFrom-Json
        foreach ($r in $resp.results) { [void]$all.Add($r) }
        if (-not $resp.next) { break }
        $start += $limit
    }
    return @($all)
}

function Invoke-KoboBulkPatch([string]$AssetUid, [long[]]$Ids, [hashtable]$Data, [int]$ChunkSize = 100) {
    $url = "https://kf.kobotoolbox.org/api/v2/assets/$AssetUid/data/bulk/"
    $headers = Get-KoboHeaders
    $totalSuccess = 0
    $totalFail = 0

    for ($i = 0; $i -lt $Ids.Count; $i += $ChunkSize) {
        $end = [Math]::Min($i + $ChunkSize - 1, $Ids.Count - 1)
        $chunk = @($Ids[$i..$end])
        $body = @{
            payload = @{
                submission_ids = $chunk
                data = $Data
            }
        } | ConvertTo-Json -Depth 4 -Compress

        $resp = Invoke-RestMethod -Uri $url -Method Patch -Headers $headers -Body ([System.Text.Encoding]::UTF8.GetBytes($body))
        $totalSuccess += $resp.successes
        $totalFail += $resp.failures
    }
    return @{ successes = $totalSuccess; failures = $totalFail }
}
