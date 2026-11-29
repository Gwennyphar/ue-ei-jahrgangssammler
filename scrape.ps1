# Laedt Daten + Fotos von ueei-sammler.de (1990-1996, nur Deutschland) und erzeugt data\ueier.js
# Start:  powershell -ExecutionPolicy Bypass -File .\scrape.ps1
$ErrorActionPreference = 'Continue'
Set-Location $PSScriptRoot
$base = 'https://www.ueei-sammler.de/'
$nrRx = '(\d{3} \d{3}|ohne Nr\.|\?\?\? \?\?\?)'
$tailRx = '(\s+(nein|ja|Figur ja|BPZ ja))+$'
$out = [ordered]@{}
$skipped = @{}

function Clean($s) {
    $s = [regex]::Replace($s, '<[^>]+>', ' ')
    $s = [System.Net.WebUtility]::HtmlDecode($s)
    return ([regex]::Replace($s, '\s+', ' ')).Trim()
}

foreach ($y in 1990..1996) {
    $url = "$base$y/$y-spielsachen.html"
    try {
        $r = Invoke-WebRequest -Uri $url -UseBasicParsing
        $html = [Text.Encoding]::UTF8.GetString($r.RawContentStream.ToArray())
    } catch { Write-Host "$y : Fehler beim Laden ($url)"; continue }

    $series = New-Object System.Collections.ArrayList
    $cur = $null
    $blocks = [regex]::Matches($html, '(?is)<tr[\s>].*?</tr>|<li[\s>].*?</li>')
    foreach ($b in $blocks) {
        $raw = $b.Value
        $text = Clean $raw
        $m = [regex]::Match($text, $nrRx)

        if (-not $m.Success -and $text.EndsWith('BPZ') -and $text.Contains('Figur')) {
            # Serien-Kopf
            $st = @([regex]::Matches($raw, '(?is)<(?:strong|b|th)[^>]*>(.*?)</(?:strong|b|th)>') | ForEach-Object { Clean $_.Groups[1].Value } | Where-Object { $_ })
            if ($st.Count -eq 0) { continue }
            $pre = [regex]::Match($st[0], '^([A-Za-z]+)\s*\d{4}\s*-')
            if ($pre.Success -and $pre.Groups[1].Value.ToUpper() -ne 'D') {
                $skipped[$pre.Groups[1].Value] = 1; $cur = $null; continue
            }
            $name = [regex]::Replace($st[0], '^D?\d{4}\s*-\s*', '')
            $typ = ''; if ($st.Count -gt 1) { $typ = $st[1] }
            $cur = [ordered]@{ serie = $name; typ = $typ; items = (New-Object System.Collections.ArrayList) }
            [void]$series.Add($cur)
        }
        elseif ($m.Success -and $cur -ne $null) {
            $name = [regex]::Replace($text.Substring($m.Index + $m.Length).Trim(), $tailRx, '')
            $item = [ordered]@{ nr = $m.Groups[1].Value; name = $name }
            $im = [regex]::Match($raw, '(?i)<img[^>]+src="([^"]+)"')
            if ($im.Success -and $im.Groups[1].Value -notmatch 'yes\.gif|no\.gif') {
                $abs = ([Uri]::new([Uri]$base, $im.Groups[1].Value)).AbsoluteUri
                $file = [IO.Path]::GetFileName(($abs -split '\?')[0])
                $dir = "images/$y"
                New-Item -ItemType Directory -Force -Path $dir | Out-Null
                $dest = "$dir/$file"
                if (-not (Test-Path $dest)) {
                    try { Invoke-WebRequest -Uri $abs -OutFile $dest -UseBasicParsing; Start-Sleep -Milliseconds 200 }
                    catch { $dest = $null }
                }
                if ($dest) { $item['img'] = $dest }
            }
            [void]$cur.items.Add($item)
        }
    }
    $good = @($series | Where-Object { $_.items.Count -gt 0 })
    $out["$y"] = $good
    $count = ($good | ForEach-Object { $_.items.Count } | Measure-Object -Sum).Sum
    Write-Host "$y : $count Eintraege in $($good.Count) Serien"
}

New-Item -ItemType Directory -Force -Path 'data' | Out-Null
$json = $out | ConvertTo-Json -Depth 6
[IO.File]::WriteAllText((Join-Path $PSScriptRoot 'data\ueier.js'), "window.UEIER = $json;", (New-Object Text.UTF8Encoding($false)))
Write-Host "fertig. Uebersprungene Laenderkuerzel:" ($(if ($skipped.Count) { $skipped.Keys -join ', ' } else { 'keine' }))
