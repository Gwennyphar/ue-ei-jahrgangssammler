# Holt Figuren, Bemerkungen und die deutschen Beipackzettel (BPZ) aller Serien 1988-1996 von euro-kat.de
# Zuordnung ueber die Dateinamen:  D1523_0.jpg = Serie, D1523_1.jpg = Figur 1, D1523_1b.jpg = Rueckseite
# Ergebnis: data\eurokat_detail.js + Beipackzettel in images\eurokat\<Jahr>\
# Start:  powershell -ExecutionPolicy Bypass -File .\scrape_eurokat.ps1
Set-Location $PSScriptRoot
$listBase = 'https://www.euro-kat.de/JGListen/Dbis2003/'
$out = [ordered]@{}

function Get-Html($u) {
    $r = Invoke-WebRequest -Uri $u -UseBasicParsing
    $b = $r.RawContentStream.ToArray()
    $t = [Text.Encoding]::UTF8.GetString($b)
    if ($t.Contains([string][char]0xFFFD)) { $t = [Text.Encoding]::GetEncoding(28591).GetString($b) }
    return $t
}
function Clean($s) {
    $s = [regex]::Replace($s, '(?is)<(script|style).*?</\1>', ' ')
    $s = [regex]::Replace($s, '<[^>]+>', ' ')
    return ([regex]::Replace([System.Net.WebUtility]::HtmlDecode($s), '\s+', ' ')).Trim()
}
function TextLines($html) {
    $h = [regex]::Replace($html, '(?i)<br\s*/?>', "`n")
    $h = [regex]::Replace($h, '<[^>]+>', ' ')
    $h = [System.Net.WebUtility]::HtmlDecode($h)
    $l = $h -split "`n" | ForEach-Object { ([regex]::Replace($_, '\s+', ' ')).Trim() } | Where-Object { $_ }
    return ($l -join "`n")
}
function Get-Cells($row) {
    foreach ($m in [regex]::Matches($row, '(?is)<td([^>]*)>(.*?)</td>')) {
        [pscustomobject]@{ Attr = $m.Groups[1].Value; Html = $m.Groups[2].Value }
    }
}
function Get-Imgs($html) {
    foreach ($m in [regex]::Matches($html, '(?i)<img[^>]+src\s*=\s*"([^"]+)"')) { $m.Groups[1].Value }
}
function Save-Img($src, $base, $y) {
    try { $u = ([Uri]::new([Uri]$base, $src)).AbsoluteUri } catch { return $null }
    if ($u -notmatch '\.(jpe?g|png|gif)(\?|$)') { return $null }
    $dir = "images/eurokat/$y"; New-Item -ItemType Directory -Force -Path $dir | Out-Null
    $dest = "$dir/" + [IO.Path]::GetFileName(($u -split '\?')[0])
    if (-not (Test-Path $dest)) {
        try { Invoke-WebRequest -Uri $u -OutFile $dest -UseBasicParsing } catch { return $null }
    }
    return $dest
}
# Deutsche Beipackzettel: D1499_0.jpg (Vorderseite), D1514_0b.jpg (Rueckseite). NICHT: ...F.jpg, ...Fv1.JPG, ...eu.jpg
function Is-BpzDe($src) {
    $fn = [IO.Path]::GetFileNameWithoutExtension(($src -split '\?')[0])
    return ($fn -match '^D\d+_\d+b?$')
}
function Order-Bpz($l) {
    foreach ($e in @($l | Where-Object { -not $_.back })) { [ordered]@{ img = $e.img; text = 'BPZ Deutschland' } }
    foreach ($e in @($l | Where-Object { $_.back })) { [ordered]@{ img = $e.img; text = 'BPZ Rueckseite' } }
}

foreach ($yy in 88..96) {
    $y = 1900 + $yy
    $listUrl = "${listBase}D${yy}b.htm"
    try { $html = Get-Html $listUrl } catch { Write-Host "$y : Liste nicht ladbar ($listUrl)"; continue }
    $seen = @{}; $seenName = @{}; $series = New-Object System.Collections.ArrayList
    foreach ($row in [regex]::Matches($html, '(?is)<tr[^>]*>(.*?)</tr>')) {
        $name = Clean $row.Groups[1].Value
        if (-not $name) { continue }
        $lm = [regex]::Match($row.Groups[1].Value, '(?is)<a\s[^>]*href\s*=\s*"([^"]+\.html?)"')
        $abs = $null
        if ($lm.Success) { $abs = ([Uri]::new([Uri]$listUrl, $lm.Groups[1].Value)).AbsoluteUri }
        if (-not $abs -or $abs -notmatch '/n_toy/') {
            # Eintrag ohne Serienseite (nur Name in der Liste): als Serie ohne Einzelfiguren aufnehmen
            if (-not $seenName.ContainsKey($name)) {
                $seenName[$name] = 1
                [void]$series.Add([ordered]@{ serie = $name; bpz = (New-Object System.Collections.ArrayList); items = (New-Object System.Collections.ArrayList) })
            }
            continue
        }
        if ($seen.ContainsKey($abs)) { continue }
        $seen[$abs] = 1
        try { $p = Get-Html $abs } catch { Write-Host "  Fehler: $abs"; continue }
        Start-Sleep -Milliseconds 250

        # 1) Figuren: Nummer, Name, Kennung/Aufkleber, Bemerkung (+ Figurennummer aus der grauen Zeile)
        $items = New-Object System.Collections.ArrayList
        $cur = $null; $pend = 0
        foreach ($r in [regex]::Matches($p, '(?is)<tr[^>]*>(.*?)</tr>')) {
            $cells = @(Get-Cells $r.Groups[1].Value)
            if ($cells.Count -eq 0) { continue }
            $t0 = Clean $cells[0].Html
            if ($cells.Count -eq 1 -and $t0 -match '^\d{1,3}$') { $pend = [int]$t0; continue }
            if ($cells.Count -ge 2 -and $t0 -match '^(\d{3} \d{3}|\?\?\? \?\?\?)$') {
                $num = $pend; if ($num -le 0) { $num = $items.Count + 1 }; $pend = 0
                $cur = [ordered]@{ num = $num; nr = $t0; name = (Clean $cells[1].Html); info = (New-Object System.Collections.ArrayList); bem = ''; fotos = (New-Object System.Collections.ArrayList) }
                [void]$items.Add($cur); continue
            }
            if ($cur -ne $null -and $cells[0].Attr -match 'class\s*=\s*"?a' -and $cells.Count -ge 2) {
                $v = Clean $cells[1].Html
                if ($t0 -and $v) { [void]$cur.info.Add("${t0}: $v") }
                if ($cells.Count -ge 3) { $b = TextLines $cells[2].Html; if ($b) { $cur.bem = $b } }
            }
        }

        # 2) Beipackzettel: alle Bilder der Seite nach Dateiname sortieren (D<Serie>_<Figur>[b])
        $files = @{}; $seenF = @{}
        foreach ($src in (Get-Imgs $p)) {
            if (-not (Is-BpzDe $src)) { continue }
            $f = Save-Img $src $abs $y
            if (-not $f -or $seenF.ContainsKey($f)) { continue }
            $seenF[$f] = 1
            $fn = [IO.Path]::GetFileNameWithoutExtension($f)
            if ($fn -match '^D\d+_(\d+)(b?)$') {
                $n = [int]$Matches[1]; $isBack = ($Matches[2] -ne '')
                if (-not $files.ContainsKey($n)) { $files[$n] = New-Object System.Collections.ArrayList }
                [void]$files[$n].Add([pscustomobject]@{ img = $f; back = $isBack })
            }
        }
        $used = @{}
        foreach ($it in $items) {
            if ($files.ContainsKey($it.num)) { foreach ($e in (Order-Bpz $files[$it.num])) { [void]$it.fotos.Add($e) }; $used[$it.num] = 1 }
        }
        $bpz = New-Object System.Collections.ArrayList     # Serien-BPZ (_0) und nicht zuordenbare Dateien
        foreach ($n in ($files.Keys | Sort-Object)) {
            if (-not $used.ContainsKey($n)) { foreach ($e in (Order-Bpz $files[$n])) { [void]$bpz.Add($e) } }
        }
        [void]$series.Add([ordered]@{ serie = $name; bpz = $bpz; items = $items })
    }
    $out["$y"] = $series
    if ($series.Count -eq 0) { Write-Host "$y : KEINE Serien-Links gefunden in $listUrl" }
    else {
        $nf = 0; $mit = 0; $np = 0
        foreach ($s in $series) { $np += $s.bpz.Count; foreach ($i in $s.items) { $nf++; if ($i.fotos.Count -gt 0) { $mit++; $np += $i.fotos.Count } } }
        Write-Host "$y : $($series.Count) Serien, $nf Figuren ($mit mit eigenem Beipackzettel), $np Beipackzettel-Dateien"
    }
}
New-Item -ItemType Directory -Force -Path 'data' | Out-Null
$json = $out | ConvertTo-Json -Depth 8
[IO.File]::WriteAllText((Join-Path $PSScriptRoot 'data\eurokat_detail.js'), "window.EUROKAT_DETAIL = $json;", (New-Object Text.UTF8Encoding($false)))
Write-Host 'fertig.'
