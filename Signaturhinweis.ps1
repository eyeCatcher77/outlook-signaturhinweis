#Requires -Version 5.1
<#
.SYNOPSIS
    Fügt einen zeitlich begrenzten Hinweis (z. B. Betriebsferien) in Outlook-Signaturen ein
    und entfernt ihn nach Ablauf automatisch wieder.

.DESCRIPTION
    Für klassisches Outlook unter Windows. Bearbeitet die HTML-Signaturen (*.htm) unter
    %APPDATA%\Microsoft\Signatures des angemeldeten Benutzers.

    Alle Einstellungen stehen in config.json, der Hinweistext in hinweis.html (beide im
    selben Ordner wie dieses Skript). Parameter auf der Kommandozeile überschreiben die
    Werte aus der Konfiguration. Platzhalter wie {{Von}} im Hinweistext werden durch die
    Werte unter "Platzhalter" in der Konfiguration ersetzt.

    Der Hinweis wird zwischen zwei HTML-Kommentaren als Markierung eingefügt. Dadurch kann
    das Skript beliebig oft laufen:
      - vor Start:            kein Hinweis
      - von Start bis Ende:   Hinweis wird eingefügt bzw. auf den aktuellen Text gebracht
      - ab Ende:              Hinweis wird wieder entfernt

    Platzierung: Das Skript sucht in der Signatur nach einem der Ankertexte (z. B. die Zeile
    mit dem Firmennamen) und setzt den Hinweis vor oder nach diesen Absatz.

    Nicht erfasst: neues Outlook, Outlook im Web, Outlook mobil, Nur-Text- und RTF-Signaturen.

.PARAMETER Konfig
    Pfad zur Konfigurationsdatei. Standard: config.json neben dem Skript.
.PARAMETER Start
    Erster Tag, an dem der Hinweis in der Signatur steht (Format JJJJ-MM-TT).
.PARAMETER Ende
    Ab diesem Tag wird der Hinweis wieder entfernt (Format JJJJ-MM-TT).
.PARAMETER Anker
    Ankertexte, in der Reihenfolge der Priorität. Der erste, der in der Signatur gefunden
    wird, bestimmt die Position. Mehrere Texte kommagetrennt, z. B. -Anker "PartG mbB,GmbH".
.PARAMETER Einfuegen
    'Nach' (Standard) = hinter dem Absatz mit dem Ankertext, 'Vor' = davor.
.PARAMETER Position
    Rückfallposition, wenn kein Anker gefunden wird: 'Oben' oder 'Unten' in der Signatur.
    Wird nicht genutzt, wenn NurMitAnker aktiv ist.
.PARAMETER NurMitAnker
    Nur Signaturen bearbeiten, die einen der Ankertexte enthalten. Alle anderen werden
    übersprungen. Damit spielt der Dateiname der Signatur keine Rolle.
.PARAMETER Nur
    Nur Signaturen, deren Dateiname (ohne .htm) auf eines der Muster passt. Standard: alle.
.PARAMETER Ohne
    Signaturen ausschließen, deren Dateiname auf eines der Muster passt.
.PARAMETER Entfernen
    Hinweis sofort aus allen Signaturen entfernen und Autostart aufräumen.
.PARAMETER Autostart
    Kopiert Skript, Konfiguration und Hinweistext nach %LOCALAPPDATA%\<Name>\app und legt im
    Autostart-Ordner des Benutzers eine Startdatei an (keine Admin-Rechte nötig). Das Skript
    läuft dann bei jeder Anmeldung, entfernt den Hinweis ab Ende und räumt sich danach selbst auf.
.PARAMETER RoamingAus
    Schaltet die Outlook-Roaming-Signaturen für den Benutzer per Registry ab, damit Outlook
    die geänderten lokalen Dateien nicht mit der Cloud-Version überschreibt.

.EXAMPLE
    .\Signaturhinweis.ps1 -WhatIf
    Testlauf mit config.json, ändert nichts.
.EXAMPLE
    .\Signaturhinweis.ps1 -Anker "PartG mbB" -NurMitAnker
.EXAMPLE
    .\Signaturhinweis.ps1 -Entfernen

.NOTES
    Projekt:  outlook-signaturhinweis
    Lizenz:   MIT
    Die Datei muss als UTF-8 MIT BOM gespeichert sein, sonst liest Windows PowerShell 5.1
    die Umlaute falsch.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$Konfig,
    [datetime]$Start,
    [datetime]$Ende,
    [string[]]$Anker,
    [ValidateSet('Nach', 'Vor')]
    [string]$Einfuegen,
    [ValidateSet('Oben', 'Unten')]
    [string]$Position,
    [switch]$NurMitAnker,
    [string[]]$Nur,
    [string[]]$Ohne,
    [switch]$Entfernen,
    [switch]$Autostart,
    [switch]$RoamingAus
)

$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# Konfiguration laden (Kommandozeile > config.json > Standardwert)
# ---------------------------------------------------------------------------
$skriptOrdner = Split-Path -Parent $PSCommandPath
if (-not $Konfig) { $Konfig = Join-Path $skriptOrdner 'config.json' }
if (-not (Test-Path $Konfig)) { throw "Konfigurationsdatei nicht gefunden: $Konfig" }
$Konfig      = (Resolve-Path $Konfig).Path
$konfigOrdner = Split-Path -Parent $Konfig
$cfg = Get-Content -Path $Konfig -Raw -Encoding UTF8 | ConvertFrom-Json

$gebunden = $PSBoundParameters
function Get-Wert([string]$Name, $Standard) {
    if ($gebunden.ContainsKey($Name)) { return (Get-Variable -Name $Name -Scope Script).Value }
    if ($cfg.PSObject.Properties.Name -contains $Name -and $null -ne $cfg.$Name) { return $cfg.$Name }
    return $Standard
}
function ConvertTo-Liste($Wert) {
    @($Wert | ForEach-Object { "$_" -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
}
function ConvertTo-Kennung([string]$Text, [string]$Standard) {
    $t = ($Text -replace '[^A-Za-z0-9_-]', '')
    if ($t) { $t } else { $Standard }
}

$Name         = ConvertTo-Kennung (Get-Wert 'Name' 'Signaturhinweis') 'Signaturhinweis'
$Kennung      = ConvertTo-Kennung (Get-Wert 'Kennung' 'SIGNATURHINWEIS') 'SIGNATURHINWEIS'
$StartDatum   = ([datetime](Get-Wert 'Start' (Get-Date).Date)).Date
$endeWert     = Get-Wert 'Ende' $null
if (-not $endeWert) { throw "In der Konfiguration fehlt 'Ende'." }
$EndeDatum    = ([datetime]$endeWert).Date
$AnkerListe   = ConvertTo-Liste (Get-Wert 'Anker' @())
$Einfuegen    = Get-Wert 'Einfuegen' 'Nach'
$Position     = Get-Wert 'Position' 'Oben'
$NurMitAnkerAktiv = [bool](Get-Wert 'NurMitAnker' $false)
$RoamingAusAktiv  = [bool](Get-Wert 'RoamingAus' $false)
$NurListe     = ConvertTo-Liste (Get-Wert 'Nur' @('*'))
if (-not $NurListe) { $NurListe = @('*') }
$OhneListe    = ConvertTo-Liste (Get-Wert 'Ohne' @())
$Platzhalter  = if ($cfg.PSObject.Properties.Name -contains 'Platzhalter') { $cfg.Platzhalter } else { $null }
$HinweisDatei = Get-Wert 'HinweisDatei' 'hinweis.html'
if (-not [System.IO.Path]::IsPathRooted($HinweisDatei)) { $HinweisDatei = Join-Path $konfigOrdner $HinweisDatei }

if ($Einfuegen -notin 'Nach', 'Vor')  { throw "Einfuegen muss 'Nach' oder 'Vor' sein." }
if ($Position  -notin 'Oben', 'Unten') { throw "Position muss 'Oben' oder 'Unten' sein." }

# ---------------------------------------------------------------------------
$MarkeStart  = "<!--$Kennung-START-->"
$MarkeEnde   = "<!--$Kennung-ENDE-->"
$SigOrdner   = Join-Path $env:APPDATA 'Microsoft\Signatures'
$Basis       = Join-Path $env:LOCALAPPDATA $Name
$Sicherung   = Join-Path $Basis 'Sicherung'
$LogDatei    = Join-Path $Basis "$Name.log"
$AppOrdner   = Join-Path $Basis 'app'
$StartupDatei = Join-Path ([Environment]::GetFolderPath('Startup')) "$Name.cmd"

function Write-Log([string]$Text) {
    try {
        if (-not (Test-Path $Basis)) { New-Item -ItemType Directory -Path $Basis -Force | Out-Null }
        Add-Content -Path $LogDatei -Value ('{0:yyyy-MM-dd HH:mm:ss}  {1}' -f (Get-Date), $Text) -Encoding UTF8
    } catch { }
}

function ConvertTo-HtmlEntity([string]$Text) {
    $sb = New-Object System.Text.StringBuilder
    foreach ($c in $Text.ToCharArray()) {
        if ([int]$c -gt 127) { [void]$sb.Append('&#' + [int]$c + ';') } else { [void]$sb.Append($c) }
    }
    $sb.ToString()
}

# Suchmuster für einen Ankertext. Toleriert, dass Word Leerzeichen als Zeilenumbruch oder
# &nbsp; speichert und Umlaute roh, als &#228; / &#xe4; oder &auml; schreibt.
# Schlüssel = Unicode-Codepunkt (ä=228, ö=246, ü=252, Ä=196, Ö=214, Ü=220, ß=223, é=233)
$benannt = @{
    228 = 'auml'; 246 = 'ouml'; 252 = 'uuml'
    196 = 'Auml'; 214 = 'Ouml'; 220 = 'Uuml'
    223 = 'szlig'; 233 = 'eacute'
}
function New-AnkerRegex([string]$Text) {
    $woerter = foreach ($wort in ($Text.Trim() -split '\s+')) {
        $teile = foreach ($c in $wort.ToCharArray()) {
            $n = [int]$c
            if ($n -le 127) { [regex]::Escape([string]$c) }
            else {
                $alt = @([regex]::Escape([string]$c), "&#$n;", ('&#x{0:x};' -f $n))
                if ($benannt.ContainsKey($n)) { $alt += "&$($benannt[$n]);" }
                '(?:' + ($alt -join '|') + ')'
            }
        }
        $teile -join ''
    }
    [regex]::new(($woerter -join '(?:\s|&nbsp;|&#160;)+'), 'IgnoreCase')
}

# Liest eine Signaturdatei und merkt sich ihre Kodierung, damit sie unverändert
# zurückgeschrieben wird (Outlook nutzt je nach Version Windows-1252, UTF-8 oder UTF-16).
function Read-Signatur([string]$Pfad) {
    $b = [System.IO.File]::ReadAllBytes($Pfad)
    $enc = $null; $bom = 0
    if ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF) {
        $enc = New-Object System.Text.UTF8Encoding($true); $bom = 3
    } elseif ($b.Length -ge 2 -and $b[0] -eq 0xFF -and $b[1] -eq 0xFE) {
        $enc = New-Object System.Text.UnicodeEncoding($false, $true); $bom = 2
    } elseif ($b.Length -ge 2 -and $b[0] -eq 0xFE -and $b[1] -eq 0xFF) {
        $enc = New-Object System.Text.UnicodeEncoding($true, $true); $bom = 2
    } else {
        $kopf = [System.Text.Encoding]::ASCII.GetString($b, 0, [Math]::Min($b.Length, 4096))
        if ($kopf -match 'charset\s*=\s*["'']?([A-Za-z0-9_\-]+)') {
            try {
                $enc = [System.Text.Encoding]::GetEncoding($Matches[1])
                if ($enc.WebName -eq 'utf-8') { $enc = New-Object System.Text.UTF8Encoding($false) }
            } catch { $enc = $null }
        }
        if (-not $enc) { $enc = [System.Text.Encoding]::GetEncoding(1252) }
    }
    [pscustomobject]@{
        Text      = $enc.GetString($b, $bom, $b.Length - $bom)
        Kodierung = $enc
    }
}

# ---------------------------------------------------------------------------
# Vorbereitung
# ---------------------------------------------------------------------------
$heute  = (Get-Date).Date
$vorbei = $Entfernen -or ($heute -ge $EndeDatum)
$aktiv  = (-not $vorbei) -and ($heute -ge $StartDatum)

if ($aktiv -and -not (Test-Path $HinweisDatei)) { throw "Hinweistext nicht gefunden: $HinweisDatei" }
$block = ''
if ($aktiv) {
    $html  = [System.IO.File]::ReadAllText($HinweisDatei, [System.Text.Encoding]::UTF8)
    # Platzhalter wie {{Von}} durch Werte aus "Platzhalter" in der Konfiguration ersetzen
    if ($Platzhalter) {
        foreach ($p in $Platzhalter.PSObject.Properties) {
            $html = $html.Replace('{{' + $p.Name + '}}', [string]$p.Value)
        }
    }
    $offen = [regex]::Matches($html, '\{\{[^}]+\}\}') | ForEach-Object { $_.Value } | Select-Object -Unique
    if ($offen) { Write-Warning "Platzhalter ohne Wert in der Konfiguration: $($offen -join ', ')"; Write-Log "Platzhalter ohne Wert: $($offen -join ', ')" }
    $block = $MarkeStart + (ConvertTo-HtmlEntity $html) + $MarkeEnde
}
$muster       = '(?s)' + [regex]::Escape($MarkeStart) + '.*?' + [regex]::Escape($MarkeEnde)
$ankerMuster  = @($AnkerListe | ForEach-Object { New-AnkerRegex $_ })
$absatzEnde   = [regex]::new('</(?:p|div)\s*>', 'IgnoreCase')
$absatzAnfang = [regex]::new('<(?:p|div)\b[^>]*>', 'IgnoreCase, RightToLeft')

if ($RoamingAusAktiv -and -not $vorbei) {
    $reg = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Setup'
    if ($PSCmdlet.ShouldProcess($reg, 'DisableRoamingSignaturesTemporaryToggle = 1')) {
        if (-not (Test-Path $reg)) { New-Item -Path $reg -Force | Out-Null }
        New-ItemProperty -Path $reg -Name 'DisableRoamingSignaturesTemporaryToggle' -Value 1 -PropertyType DWord -Force | Out-Null
        Write-Log 'Roaming-Signaturen per Registry deaktiviert.'
    }
}

# ---------------------------------------------------------------------------
# Signaturen bearbeiten
# ---------------------------------------------------------------------------
$geaendert = 0

if (Test-Path $SigOrdner) {
    foreach ($datei in Get-ChildItem -Path $SigOrdner -Filter '*.htm' -File) {
        $name = $datei.Name
        try {
            $basisName = [System.IO.Path]::GetFileNameWithoutExtension($name)
            $passt     = [bool]($NurListe  | Where-Object { $basisName -like $_ })
            $raus      = [bool]($OhneListe | Where-Object { $basisName -like $_ })

            $sig = Read-Signatur $datei.FullName
            $alt = $sig.Text

            # Vorhandenen Hinweis immer zuerst entfernen (auch in nicht ausgewählten Signaturen),
            # damit Textänderungen greifen und nirgends etwas hängen bleibt.
            $neu = [regex]::Replace($alt, $muster, '')

            if ($aktiv -and $passt -and -not $raus) {
                $eingefuegt = $false
                $body = [regex]::Match($neu, '<body[^>]*>', 'IgnoreCase')
                $ab   = if ($body.Success) { $body.Index + $body.Length } else { 0 }

                # 1. Am ersten gefundenen Anker einfügen
                foreach ($rx in $ankerMuster) {
                    $a = $rx.Match($neu, $ab)
                    if (-not $a.Success) { continue }
                    if ($Einfuegen -eq 'Vor') {
                        $s = $absatzAnfang.Match($neu, $a.Index)
                        if ($s.Success -and $s.Index -ge $ab) { $neu = $neu.Insert($s.Index, $block); $eingefuegt = $true }
                    } else {
                        $e = $absatzEnde.Match($neu, $a.Index + $a.Length)
                        if ($e.Success) { $neu = $neu.Insert($e.Index + $e.Length, $block); $eingefuegt = $true }
                    }
                    if ($eingefuegt) { break }
                }

                # 2. Kein Anker: überspringen oder Rückfallposition
                if (-not $eingefuegt) {
                    if ($NurMitAnkerAktiv) {
                        Write-Log "Kein Anker enthalten, übersprungen: $name"
                    } else {
                        if ($Position -eq 'Oben') {
                            $m = [regex]::Match($neu, '<div\s+class=["'']?WordSection1["'']?[^>]*>', 'IgnoreCase')
                            if (-not $m.Success) { $m = $body }
                            if ($m.Success) { $neu = $neu.Insert($m.Index + $m.Length, $block); $eingefuegt = $true }
                        } else {
                            $i = $neu.LastIndexOf('</body>', [StringComparison]::OrdinalIgnoreCase)
                            if ($i -ge 0) { $neu = $neu.Insert($i, $block); $eingefuegt = $true }
                        }
                        if ($eingefuegt) { Write-Log "Kein Anker gefunden, Position '$Position': $name" }
                        else             { Write-Log "Keine Einfügestelle gefunden, übersprungen: $name" }
                    }
                }
            }

            if ($neu -ceq $alt) { continue }   # schon im gewünschten Zustand

            $aktion = if ($neu.Contains($MarkeStart)) { 'Hinweis einfügen' } else { 'Hinweis entfernen' }
            if ($PSCmdlet.ShouldProcess($datei.FullName, $aktion)) {
                if (-not (Test-Path $Sicherung)) { New-Item -ItemType Directory -Path $Sicherung -Force | Out-Null }
                $ziel = Join-Path $Sicherung $name
                if (-not (Test-Path $ziel)) { Copy-Item -Path $datei.FullName -Destination $ziel }

                [System.IO.File]::WriteAllText($datei.FullName, $neu, $sig.Kodierung)
                Write-Log "$aktion`: $name"
                $geaendert++
            }
        } catch {
            Write-Log "Fehler bei ${name}: $($_.Exception.Message)"
            Write-Warning "Fehler bei ${name}: $($_.Exception.Message)"
        }
    }
} else {
    Write-Log 'Kein Signaturordner vorhanden.'
}

Write-Host "$geaendert Signatur(en) angepasst."

# ---------------------------------------------------------------------------
# Autostart: einrichten solange der Zeitraum läuft, danach selbst aufräumen
# ---------------------------------------------------------------------------
if ($vorbei) {
    if ((Test-Path $StartupDatei) -and $PSCmdlet.ShouldProcess($StartupDatei, 'Autostart entfernen')) {
        Remove-Item $StartupDatei -Force -ErrorAction SilentlyContinue
        Write-Log "Autostart entfernt: $StartupDatei"
    }
    if ((Test-Path $AppOrdner) -and $PSCmdlet.ShouldProcess($AppOrdner, 'Lokale Kopie entfernen')) {
        Remove-Item $AppOrdner -Recurse -Force -ErrorAction SilentlyContinue
        Write-Log "Lokale Kopie entfernt: $AppOrdner"
    }
} elseif ($Autostart) {
    if ($PSCmdlet.ShouldProcess($StartupDatei, 'Autostart einrichten')) {
        if (-not (Test-Path $AppOrdner)) { New-Item -ItemType Directory -Path $AppOrdner -Force | Out-Null }

        # Skript und Hinweistext kopieren (nicht, wenn wir schon aus der lokalen Kopie laufen)
        $zielSkript  = Join-Path $AppOrdner 'Signaturhinweis.ps1'
        $zielHinweis = Join-Path $AppOrdner 'hinweis.html'
        if ($PSCommandPath -ne $zielSkript)  { Copy-Item -Path $PSCommandPath -Destination $zielSkript -Force }
        if ($HinweisDatei -ne $zielHinweis)  { Copy-Item -Path $HinweisDatei  -Destination $zielHinweis -Force }

        # Wirksame Einstellungen (inkl. Kommandozeile) als lokale Konfiguration speichern
        $lokal = [ordered]@{
            Name         = $Name
            Kennung      = $Kennung
            Start        = $StartDatum.ToString('yyyy-MM-dd')
            Ende         = $EndeDatum.ToString('yyyy-MM-dd')
            Anker        = @($AnkerListe)
            Einfuegen    = $Einfuegen
            Position     = $Position
            NurMitAnker  = $NurMitAnkerAktiv
            Nur          = @($NurListe)
            Ohne         = @($OhneListe)
            RoamingAus   = $RoamingAusAktiv
            Platzhalter  = $Platzhalter
            HinweisDatei = 'hinweis.html'
        }
        $lokal | ConvertTo-Json -Depth 3 | Set-Content -Path (Join-Path $AppOrdner 'config.json') -Encoding UTF8

        # %LOCALAPPDATA% bleibt als Variable stehen -> keine Probleme mit Umlauten im Benutzernamen
        $pfad = "%LOCALAPPDATA%\$Name\app"
        $cmd  = "@echo off`r`n" +
                "powershell.exe -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$pfad\Signaturhinweis.ps1`" -Konfig `"$pfad\config.json`"`r`n"
        [System.IO.File]::WriteAllText($StartupDatei, $cmd, [System.Text.Encoding]::ASCII)
        Write-Log "Autostart eingerichtet: $StartupDatei"
        Write-Host 'Autostart eingerichtet (entfernt sich nach Ablauf selbst).'
    }
}
