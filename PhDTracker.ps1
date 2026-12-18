param([switch]$Minimized)
# PhD application tracker for Windows. Runs on the built-in Windows PowerShell 5.1, fully offline.
# Data is kept in applications.json in the same folder as this script.

Add-Type -AssemblyName System.Windows.Forms, System.Drawing
Add-Type @'
using System; using System.Runtime.InteropServices;
public static class PhdDpi { [DllImport("user32.dll")] public static extern bool SetProcessDPIAware(); }
'@
[void][PhdDpi]::SetProcessDPIAware()
[System.Windows.Forms.Application]::EnableVisualStyles()

$Root         = Split-Path -Parent $MyInvocation.MyCommand.Path
$DataFile     = Join-Path $Root 'applications.json'
$SettingsFile = Join-Path $Root 'settings.json'
$RingFile     = Join-Path $Root 'ring.wav'
$Launcher     = Join-Path $Root 'PhD Tracker.vbs'
$StartupLnk   = Join-Path ([Environment]::GetFolderPath('Startup')) 'PhD Tracker.lnk'
$DesktopLnk   = Join-Path ([Environment]::GetFolderPath('Desktop')) 'PhD Tracker.lnk'

$created = $false
$script:Mutex = New-Object System.Threading.Mutex($true, 'Local\PhDApplicationTracker', [ref]$created)
if (-not $created) {
    [void][System.Windows.Forms.MessageBox]::Show('PhD Tracker is already running. Look for its icon in the system tray (bottom right, near the clock).', 'PhD Tracker')
    exit
}

$g = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero); $script:DpiScale = $g.DpiX / 96; $g.Dispose()
function S([double]$n) { [int]($n * $script:DpiScale) }

$Fields   = 'id','order','prof','email','pos','uni','inst','country','type','deadline','status','link','posNotes',
            'appSent','appText','appNotes','fu1Sent','fu1Text','fu1Notes','fu2Sent','fu2Text','fu2Notes','docs','docsNotes','notes','applyVia','advDocs'
$Statuses = 'Planning','Submitted','Interview','Offer','Rejected','Withdrawn'
$Closed   = 'Offer','Rejected','Withdrawn'
$StatusSortOrder = 'Submitted','Planning','Interview','Offer','Rejected','Withdrawn'
$Types    = 'Structured PhD program','Individual PhD (supervisor-led)','Doctoral school / graduate school','Industrial PhD','Joint or cotutelle PhD','Funded research assistant (PhD)','Marie Curie doctoral network'
$DefaultDocs = 'CV','Motivation / cover letter','Transcripts','Degree certificates','Reference letters','Research proposal','Language certificate'
function RGB($r, $gg, $b) { [System.Drawing.Color]::FromArgb($r, $gg, $b) }
$StatusColor = @{
    'Planning'  = (RGB 255 244 179)   # yellow
    'Submitted' = (RGB 214 245 206)   # light green
    'Interview' = (RGB 255 214 165)   # orange
    'Offer'     = (RGB 196 222 255)   # blue
    'Rejected'  = (RGB 255 196 196)   # red
    'Withdrawn' = (RGB 222 222 222)   # grey
}
$Font     = New-Object System.Drawing.Font('Segoe UI', 10)
$Bold     = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$LinkFont = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Underline)
$Sea      = RGB 10 37 64
$Pink     = RGB 255 92 138
$LinkBlue = RGB 0 84 180
$DueRed   = RGB 200 0 40
$BlinkRed = RGB 255 110 110
$Violet   = RGB 200 150 255
$DarkOrange = RGB 255 140 0
$BlinkYellow = RGB 255 235 60
$Utf8     = New-Object System.Text.UTF8Encoding($false)
$ArrowUp  = [string][char]0x25B2
$ArrowDn  = [string][char]0x25BC

# ---------- storage ----------
function New-App { $o = [ordered]@{}; foreach ($f in $Fields) { $o[$f] = '' }; [pscustomobject]$o }
function Normalize($a) {
    $o = [ordered]@{}
    foreach ($f in $Fields) { $v = $a.$f; $o[$f] = if ($null -eq $v) { '' } else { [string]$v } }
    if (-not $o.id) { $o.id = [guid]::NewGuid().ToString() }
    if ($o.status -eq 'Applied') { $o.status = 'Submitted' }
    if (-not $o.status) { $o.status = 'Planning' }
    [pscustomobject]$o
}
function OrderKey($a) { $n = 0; if ([int]::TryParse([string]$a.order, [ref]$n)) { $n } else { [int]::MaxValue } }
function Renumber {
    $sorted = @($script:Apps | Sort-Object @{ e = { OrderKey $_ } }, @{ e = { if ($_.deadline) { $_.deadline } else { '9999' } } })
    $i = 1; foreach ($a in $sorted) { $a.order = [string]$i; $i++ }
}
function Load-Apps {
    $script:Apps = New-Object System.Collections.ArrayList
    if (-not (Test-Path $DataFile)) { return }
    try {
        $raw = [IO.File]::ReadAllText($DataFile, $Utf8)
        if ($raw.Trim()) { $parsed = ConvertFrom-Json $raw; foreach ($a in $parsed) { [void]$script:Apps.Add((Normalize $a)) } }
        Renumber
    } catch {
        [void][System.Windows.Forms.MessageBox]::Show("Could not read applications.json: $($_.Exception.Message)`n`nA backup may be in applications.json.bak.", 'PhD Tracker')
    }
}
function Save-Apps {
    try {
        $json = ConvertTo-Json -InputObject @($script:Apps.ToArray()) -Depth 4
        if ($script:Apps.Count -eq 0) { $json = '[]' }
        $tmp = "$DataFile.tmp"
        [IO.File]::WriteAllText($tmp, $json, $Utf8)
        if (Test-Path $DataFile) { Copy-Item $DataFile "$DataFile.bak" -Force }
        Move-Item $tmp $DataFile -Force
    } catch {
        [void][System.Windows.Forms.MessageBox]::Show("Could not save: $($_.Exception.Message)", 'PhD Tracker')
    }
}
function Load-Settings {
    $script:Settings = @{ ringFrom = 8; ringTo = 22; lastRing = 0; trayHint = $false }
    if (Test-Path $SettingsFile) {
        try { $s = ConvertFrom-Json ([IO.File]::ReadAllText($SettingsFile, $Utf8)); foreach ($p in $s.PSObject.Properties) { $script:Settings[$p.Name] = $p.Value } } catch {}
    }
}
function Save-Settings { try { [IO.File]::WriteAllText($SettingsFile, (ConvertTo-Json $script:Settings), $Utf8) } catch {} }

# documents are stored as lines "1|CV" (ready) or "0|Transcripts" (still needed).
# An empty field shows the standard list; "-" means the list was emptied on purpose.
function Get-Docs($a) {
    $list = @()
    if ($a.docs) {
        foreach ($line in ($a.docs -split "`r?`n")) {
            $line = $line.Trim()
            if (-not $line -or $line -eq '-') { continue }
            if ($line -match '^([01])\|(.*)$') { $list += [pscustomobject]@{ Done = ($Matches[1] -eq '1'); Name = $Matches[2] } }
            else { $list += [pscustomobject]@{ Done = $false; Name = $line } }
        }
    } else { foreach ($d in $DefaultDocs) { $list += [pscustomobject]@{ Done = $false; Name = $d } } }
    $list
}
function Get-AdvDocs($a) {
    @(foreach ($line in ([string]$a.advDocs -split "`r?`n")) { $line = $line.Trim(); if ($line -match '^([01])\|(.+)$') { [pscustomobject]@{ Done = ($Matches[1] -eq '1'); Name = $Matches[2] } } })
}
# new advert list, keeping ticks of documents already marked prepared (in either list)
function Merge-AdvDocs($a, [string[]]$names) {
    $done = @{}
    foreach ($d in @(Get-AdvDocs $a) + @(Get-Docs $a)) { if ($d.Done) { $done[($d.Name -replace '\s*\(.*\)$', '').ToLower()] = $true } }
    @(foreach ($n in $names) { $(if ($done[($n -replace '\s*\(.*\)$', '').ToLower()]) { '1' } else { '0' }) + '|' + $n }) -join "`n"
}
function Set-LangTest([string[]]$names, [string]$test) {
    $names = @($names); $hit = $false
    $out = foreach ($n in $names) { if ($n -match '^(?i)language certificate') { $hit = $true; "Language certificate ($test)" } else { $n } }
    if (-not $hit) { $out = @($out) + "Language certificate ($test)" }
    @($out)
}
function Lang-Current([string[]]$names) { foreach ($n in @($names)) { if ($n -match '^(?i)language certificate\s*\((.+)\)\s*$') { return $Matches[1] } }; '' }
function Docs-Text($a) { $d = @(Get-Docs $a); if (-not $d.Count) { return '' }; "$(@($d | Where-Object { $_.Done }).Count)/$($d.Count) ready" }

# ---------- links ----------
function Is-Url([string]$t) { [bool]($t -and ($t.Trim() -match '^https?://\S+$')) }
function Is-Email([string]$t) { [bool]($t -and ($t.Trim() -match '^[^@\s<>]+@[^@\s<>]+\.[^@\s<>]+$')) }
function Open-Target([string]$t) {
    $t = $t.Trim()
    try {
        if (Is-Url $t) { Start-Process $t }
        elseif (Is-Email $t) { Start-Process ('mailto:' + $t) }
    } catch { [void][System.Windows.Forms.MessageBox]::Show("Windows could not open: $t`n`n$($_.Exception.Message)", 'PhD Tracker') }
}

# ---------- follow-up logic ----------
function ParseD([string]$s) { [datetime]::ParseExact($s, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) }
function Get-FU($a, [int]$n) {
    if (-not $a.deadline) { return $null }
    $due  = (ParseD $a.deadline).AddDays(10 * $n)
    $sent = $a.("fu{0}Sent" -f $n)
    $today = [datetime]::Today
    $state = if ($sent) { 'Sent' } elseif ($Closed -contains $a.status) { 'Closed' } elseif ($due -lt $today) { 'Overdue' } elseif ($due -eq $today) { 'Due today' } else { 'Upcoming' }
    [pscustomobject]@{ N = $n; Due = $due; State = $state; Sent = $sent; App = $a }
}
function Is-Hot($f) { [bool]($f -and ($f.State -eq 'Overdue' -or $f.State -eq 'Due today')) }
function Get-Ringing { foreach ($a in $script:Apps) { foreach ($n in 1, 2) { $f = Get-FU $a $n; if (Is-Hot $f) { $f } } } }
function FU-Text($f) {
    if (-not $f) { return '' }
    if ($f.State -eq 'Sent') { return "Sent $($f.Sent)" }
    $d = $f.Due.ToString('yyyy-MM-dd')
    if ($f.State -eq 'Upcoming') { $left = ($f.Due - [datetime]::Today).Days; return "$d  (in $left d)" }
    if ($f.State -eq 'Overdue') { $late = ([datetime]::Today - $f.Due).Days; return "$d  OVERDUE $late d" }
    if ($f.State -eq 'Due today') { return "$d  DUE TODAY" }
    "$d  (not needed)"
}

# ---------- sound, icon, shortcuts ----------
$script:Player = $null
function Play-Ring {
    try {
        if (Test-Path $RingFile) {
            if (-not $script:Player) { $script:Player = New-Object System.Media.SoundPlayer($RingFile); $script:Player.Load() }
            $script:Player.Play()
        } else { [System.Media.SystemSounds]::Exclamation.Play() }
    } catch { [System.Media.SystemSounds]::Exclamation.Play() }
}
function Make-Icon([bool]$badge) {
    $bmp = New-Object System.Drawing.Bitmap(32, 32)
    $gr = [System.Drawing.Graphics]::FromImage($bmp)
    $gr.SmoothingMode = 'AntiAlias'
    $gr.FillRectangle((New-Object System.Drawing.SolidBrush($Sea)), 0, 0, 32, 32)
    $w = [System.Drawing.Brushes]::White
    $gr.FillPolygon($w, [System.Drawing.Point[]]@((New-Object System.Drawing.Point(16, 5)), (New-Object System.Drawing.Point(30, 12)), (New-Object System.Drawing.Point(16, 19)), (New-Object System.Drawing.Point(2, 12))))
    $gr.FillRectangle($w, 9, 15, 14, 7)
    $gr.FillRectangle($w, 26, 12, 2, 10)
    if ($badge) { $gr.FillEllipse((New-Object System.Drawing.SolidBrush($Pink)), 17, 17, 15, 15) }
    $gr.Dispose()
    [System.Drawing.Icon]::FromHandle($bmp.GetHicon())
}
$IconPlain = Make-Icon $false
$IconBadge = Make-Icon $true

function Make-Shortcut([string]$path, [string]$extra) {
    $sh = New-Object -ComObject WScript.Shell
    $l = $sh.CreateShortcut($path)
    $l.TargetPath = Join-Path $env:WINDIR 'System32\wscript.exe'
    $l.Arguments = '"' + $Launcher + '"' + $extra
    $l.WorkingDirectory = $Root
    $l.Description = 'PhD application tracker'
    $l.Save()
}

# ---------- reading a job advert (built-in, no AI) ----------
$Countries = 'Germany','Netherlands','Switzerland','Austria','Sweden','Denmark','Norway','Finland','Iceland','France','Belgium','Luxembourg',
             'United Kingdom','Ireland','Italy','Spain','Portugal','Poland','Czech Republic','Czechia','Slovakia','Hungary','Slovenia','Croatia',
             'Estonia','Latvia','Lithuania','Greece','Cyprus','Malta','Romania','Bulgaria','Serbia','Turkey','Israel','United States','USA',
             'Canada','Australia','New Zealand','Singapore','Japan','South Korea','China','Hong Kong','Taiwan','India','Qatar','Saudi Arabia','United Arab Emirates'
$IsoCountry = @{ de='Germany'; nl='Netherlands'; ch='Switzerland'; at='Austria'; se='Sweden'; dk='Denmark'; no='Norway'; fi='Finland'; is='Iceland'; fr='France'
                 be='Belgium'; lu='Luxembourg'; uk='United Kingdom'; gb='United Kingdom'; ie='Ireland'; it='Italy'; es='Spain'; pt='Portugal'; pl='Poland'
                 cz='Czech Republic'; sk='Slovakia'; hu='Hungary'; si='Slovenia'; hr='Croatia'; ee='Estonia'; lv='Latvia'; lt='Lithuania'; gr='Greece'
                 cy='Cyprus'; mt='Malta'; ro='Romania'; bg='Bulgaria'; il='Israel'; ca='Canada'; au='Australia'; nz='New Zealand'; sg='Singapore'
                 jp='Japan'; kr='South Korea'; in='India'; us='United States'; cn='China' }
$Cities = @(
    @('Berlin|M(u|\u00fc|ue)nchen|Munich|Hamburg|Heidelberg|T(u|\u00fc|ue)bingen|Freiburg|G(o|\u00f6|oe)ttingen|Bonn|K(o|\u00f6|oe)ln|Cologne|Frankfurt|Dresden|Leipzig|Aachen|Ulm|Marburg|Bielefeld|Jena|Mainz|W(u|\u00fc|ue)rzburg|Straubing|Potsdam|Konstanz|Kiel|M(u|\u00fc|ue)nster|Regensburg|Erlangen|Stuttgart|Karlsruhe|Hannover|Bremen|Gie(ss|\u00df)en|Halle|Bochum|D(u|\u00fc|ue)sseldorf|Darmstadt|Bayreuth|Osnabr(u|\u00fc|ue)ck|Rostock|Greifswald', 'Germany'),
    @('Z(u|\u00fc|ue)rich|Bern|Basel|Geneva|Gen(e|\u00e8)ve|Lausanne|Fribourg|Neuch(a|\u00e2)tel|Lugano', 'Switzerland'),
    @('Vienna|Wien|Salzburg|Graz|Innsbruck|Linz|Klosterneuburg', 'Austria'),
    @('Stockholm|Uppsala|Lund|Gothenburg|G(o|\u00f6)teborg|Ume(a|\u00e5)|Link(o|\u00f6)ping|Malm(o|\u00f6)|Alnarp|(O|\u00d6)rebro|Lule(a|\u00e5)|Chalmers|Karolinska|KTH|SLU', 'Sweden'),
    @('Helsinki|Turku|Tampere|Oulu|Kuopio|Joensuu|Jyv(a|\u00e4)skyl(a|\u00e4)|Espoo', 'Finland'),
    @('Copenhagen|K(o|\u00f8)benhavn|Aarhus|Odense|Aalborg', 'Denmark'),
    @('Oslo|Bergen|Trondheim|Troms(o|\u00f8)', 'Norway'),
    @('Amsterdam|Utrecht|Leiden|Delft|Groningen|Wageningen|Rotterdam|Nijmegen|Eindhoven|Maastricht|Twente', 'Netherlands'),
    @('Leuven|Ghent|Gent|Brussels|Antwerp|Li(e|\u00e8)ge|Louvain', 'Belgium'),
    @('Paris|Strasbourg|Lyon|Grenoble|Toulouse|Marseille|Montpellier|Bordeaux|Mulhouse|Nancy|Lille|Rennes|Nantes|Orsay|Saclay', 'France'),
    @('London|Cambridge|Oxford|Edinburgh|Manchester|Southampton|Glasgow|Bristol|Birmingham|Leeds|Sheffield|Nottingham|Norwich|York\b', 'United Kingdom'),
    @('Dublin|Cork|Galway|Limerick', 'Ireland'),
    @('Barcelona|Madrid|Valencia|Seville|Sevilla|Granada|Salamanca|Bilbao', 'Spain'),
    @('Rome|Roma|Milan|Milano|Padua|Padova|Bologna|Turin|Torino|Pisa|Naples|Napoli|Trieste|Florence|Firenze', 'Italy'),
    @('Pozna(n|\u0144)|Warsaw|Warszawa|Krak(o|\u00f3)w|Wroc(l|\u0142)aw|Gda(n|\u0144)sk|(L|\u0141)(o|\u00f3)d(z|\u017a)', 'Poland'),
    @('Prague|Praha|Brno|(C|\u010c)esk(e|\u00e9) Bud(e|\u011b)jovice', 'Czech Republic'),
    @('Lisbon|Lisboa|Porto|Coimbra|Braga', 'Portugal')
)
$DocPatterns = [ordered]@{
    'CV'                              = '\bcurriculum vitae\b|\bCV\b|\bCVs\b|\br\u00e9sum\u00e9\b|\bresume\b|\blebenslauf\b'
    'Motivation / cover letter'       = 'motivation(al)? letter|letter of (motivation|interest|intent)|cover(ing)? letter|personal letter|statement of (purpose|interest|motivation)|personal statement|research statement|motivationsschreiben|anschreiben|brief motivation'
    'Transcripts'                     = 'transcripts?\b|grade (report|sheet|list)s?|academic records?|list of (courses|grades)|zeugnisse'
    'Degree certificates'             = 'degree certificates?|diplomas?\b|copies of (your |the |issued )?(degree|certificates|study certificates)|certificates? of (your )?(degree|bachelor|master)|study certificates?'
    'Reference letters'               = 'reference letters?|letters? of (recommendation|reference)|recommendation letters?|\breferees?\b|(two|three|2|3)\s+(\w+\s+){0,4}references|reference persons?|contact (details|information) (of|for) (two|three|2|3)'
    'Research proposal'               = 'research (proposal|plan|outline|project description|concept)|project proposal|research interests? statement'
    'Language certificate'            = '\bTOEFL\b|\bIELTS\b|language (certificate|proficiency test)|proof of (english|language)|cambridge english|english (test|certificate)'
    'Publication list'                = '(list of|your) publications|publication list|publications list'
    'Master thesis or writing sample' = "master'?s?\u2019?s? thesis|writing sample|thesis (abstract|summary)|bachelor'?s?\u2019?s? (and|or).{0,30}thesis"
    'Passport copy'                   = '\bpassport\b'
    'GRE score'                       = '\bGRE\b'
}
$MonthRx = '(?:jan|feb|m(?:a|\u00e4)r|apr|ma[iy]|jun|jul|aug|sep|o[ck]t|nov|de[cz])[a-z\u00e4]*'
function Month-Num([string]$m) {
    $k = $m.ToLower().Substring(0, 3) -replace '\u00e4', 'a'
    switch ($k) { 'jan' {1} 'feb' {2} 'mar' {3} 'apr' {4} 'may' {5} 'mai' {5} 'jun' {6} 'jul' {7} 'aug' {8} 'sep' {9} 'oct' {10} 'okt' {10} 'nov' {11} 'dec' {12} 'dez' {12} default {0} }
}
# finds the first date in a piece of text, in any common format
function Find-Date([string]$s) {
    $best = $null; $bestPos = [int]::MaxValue
    $tries = @(
        @('\b(20\d\d)-(\d{1,2})-(\d{1,2})\b', 'ymd'),
        @('\b(\d{1,2})\s?[./]\s?(\d{1,2})\s?[./]\s?(20\d\d)\b', 'dmy'),
        @("(?i)\b(\d{1,2})(?:st|nd|rd|th)?\.?[\s./\-]*($MonthRx)\.?[\s,./\-]+(20\d\d)\b", 'dMy'),
        @("(?i)\b($MonthRx)\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(20\d\d)\b", 'Mdy')
    )
    foreach ($t in $tries) {
        foreach ($m in [regex]::Matches($s, $t[0])) {
            if ($m.Index -ge $bestPos) { break }
            $g = $m.Groups
            try {
                $d = switch -CaseSensitive ($t[1]) {
                    'ymd' { New-Object DateTime ([int]$g[1].Value), ([int]$g[2].Value), ([int]$g[3].Value) }
                    'dmy' { New-Object DateTime ([int]$g[3].Value), ([int]$g[2].Value), ([int]$g[1].Value) }
                    'dMy' { New-Object DateTime ([int]$g[3].Value), (Month-Num $g[2].Value), ([int]$g[1].Value) }
                    'Mdy' { New-Object DateTime ([int]$g[3].Value), (Month-Num $g[1].Value), ([int]$g[2].Value) }
                }
                $best = $d; $bestPos = $m.Index; break
            } catch {}
        }
    }
    $best
}
function Tidy([string]$s) { if (-not $s) { return '' }; (($s -replace '[\s\u00a0]+', ' ').Trim(" ,.;:-|*")) }
function Html-Text([string]$html) {
    $t = $html -replace '(?is)<(script|style|noscript|svg|head|template)\b[^>]*>.*?</\1>', ' '
    $t = $t -replace '(?i)<br\s*/?>|</(p|div|li|h\d|tr|td|th|dt|dd|section|article|ul|ol|table|label|header|footer|button|a)>', "`n"
    $t = $t -replace '<[^>]+>', ' '
    $t = [System.Net.WebUtility]::HtmlDecode($t)
    (($t -split "`n") | ForEach-Object { ($_ -replace '[\s\u00a0]+', ' ').Trim() } | Where-Object { $_ }) -join "`n"
}
function Most-Common([string[]]$items) {
    $items = @($items | ForEach-Object { Tidy $_ } | Where-Object { $_ })
    if (-not $items.Count) { return '' }
    ($items | Group-Object | Sort-Object @{ e = { $_.Count }; Descending = $true }, @{ e = { [array]::IndexOf($items, $_.Name) } } | Select-Object -First 1).Name
}
function All-Matches([string]$text, [string]$rx) { @([regex]::Matches($text, $rx) | ForEach-Object { $_.Value }) }
# value printed after a label, either on the same line ("Deadline: 1 May") or on the next line
function Label-Value([string]$t, [string]$labels) {
    $m = [regex]::Match($t, "(?im)^[\s>\-*\u2022]*(?:$labels)\s*[:\-]?\s*$\n\s*(.+)$")
    if ($m.Success) { return (Tidy $m.Groups[1].Value) }
    $m = [regex]::Match($t, "(?im)^[\s>\-*\u2022]*(?:$labels)\s*:\s*(.+)$")
    if ($m.Success) { return (Tidy $m.Groups[1].Value) }
    ''
}
function Country-Name([string]$v) {
    $v = Tidy $v; if (-not $v) { return '' }
    if ($IsoCountry.ContainsKey($v.ToLower())) { return $IsoCountry[$v.ToLower()] }
    foreach ($c in $Countries) { if ($v -match "(?i)\b$([regex]::Escape($c))\b") { if ($c -eq 'USA') { return 'United States' }; if ($c -eq 'Czechia') { return 'Czech Republic' }; return $c } }
    ''
}
function Is-PersonName([string]$s) {
    $s = Tidy ($s -replace '(?i)^(prof(essor)?\.?|dr\.?|ass\.?|assoc\.?|asst\.?|jun\.?-?prof\.?|pd|priv\.-?doz\.?|mr\.?|ms\.?|mrs\.?|rer\.?|nat\.?|ing\.?|phil\.?|habil\.?|med\.?|\s)+', '')
    if ($s.Length -lt 4 -or $s.Length -gt 45) { return $false }
    if ($s -match '[@\d:/()]') { return $false }
    if ($s -match '(?i)\b(university|universit|institute|department|faculty|school|centre|center|office|team|group|division|questions|position|application|contact|phone|email|e-mail|hr|recruit|portal|please|apply|human|resources|administration|services|laboratory|lab)\b') { return $false }
    $w = @($s -split '\s+')
    if ($w.Count -lt 2 -or $w.Count -gt 5) { return $false }
    foreach ($x in $w) { if ($x -notmatch "^(\p{Lu}[\p{L}'\-\.]*|von|van|de|der|den|di|da|du|del|la|le|el|zu|af|ter)$") { return $false } }
    $true
}

function Parse-Page([string]$html, [string]$url) {
    $get = { param($rx) if ($html -match $rx) { [System.Net.WebUtility]::HtmlDecode($Matches[1]) -replace '\s+', ' ' } else { '' } }
    $p = @{
        Title = (& $get '(?is)<title[^>]*>(.*?)</title>').Trim()
        OgTitle = (& $get '(?is)<meta[^>]+property=["'']og:title["''][^>]*content=["'']([^"'']+)').Trim()
        Site = (& $get '(?is)<meta[^>]+property=["'']og:site_name["''][^>]*content=["'']([^"'']+)').Trim()
        H1 = (Tidy ((& $get '(?is)<h1[^>]*>(.*?)</h1>') -replace '<[^>]+>', ' '))
        Text = (Html-Text $html)
        Host = ([Uri]$url).Host.ToLower()
        Mailtos = @([regex]::Matches($html, '(?i)mailto:([^"''?\s>]+)') | ForEach-Object { [Uri]::UnescapeDataString([System.Net.WebUtility]::HtmlDecode($_.Groups[1].Value)) })
        Ld = $null
    }
    # schema.org JobPosting data, which many job sites include for search engines
    foreach ($m in [regex]::Matches($html, '(?is)<script[^>]+application/ld\+json[^>]*>(.*?)</script>')) {
        try {
            $j = ConvertFrom-Json ([System.Net.WebUtility]::HtmlDecode($m.Groups[1].Value))
            $cands = @($j) + @($j | ForEach-Object { if ($_.'@graph') { $_.'@graph' } })
            foreach ($o in $cands) { if ($o -and (@($o.'@type') -contains 'JobPosting')) { $p.Ld = $o; break } }
        } catch {}
        if ($p.Ld) { break }
    }
    if ($p.Ld -and $p.Ld.description) {
        $desc = Html-Text ([System.Net.WebUtility]::HtmlDecode([string]$p.Ld.description))
        if ($desc.Length -gt $p.Text.Length / 3) { $p.Text = $p.Text + "`n" + $desc }
    }
    $p
}
function Fetch-Page([string]$url) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $r = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 30 -MaximumRedirection 8 `
        -UserAgent 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36' `
        -Headers @{ 'Accept-Language' = 'en-GB,en;q=0.9,de;q=0.6' }
    $bytes = $r.RawContentStream.ToArray()
    $html = [Text.Encoding]::UTF8.GetString($bytes)
    if ($html -match '(?i)<meta[^>]+charset=["'']?(iso-8859-1|windows-1252|latin-?1)') { $html = [Text.Encoding]::GetEncoding(1252).GetString($bytes) }
    Parse-Page $html $url
}
function Read-Advert([string]$url) { Extract-Info (Fetch-Page $url) }

function Extract-Info($p) {
    $t = $p.Text
    $ld = $p.Ld
    $info = [ordered]@{}
    $generic = '(?i)^(job offer|job|jobs|vacancy|vacancies|position|stellenangebot|stellenausschreibung|job details|job posting|careers?|open positions?)$'

    # position title
    $titleParts = @(($p.Title -split '\s+[|\u2013\u2014]\s+|\s+-\s+') | ForEach-Object { Tidy $_ } | Where-Object { $_ })
    $pos = ''
    if ($ld -and $ld.title) { $pos = Tidy ([System.Net.WebUtility]::HtmlDecode([string]$ld.title)) }
    if (-not $pos -and $p.H1 -and $p.H1 -notmatch $generic -and $p.H1.Length -le 220) { $pos = $p.H1 }
    if (-not $pos -and $p.OgTitle) { $pos = $p.OgTitle }
    if (-not $pos -and $titleParts.Count) { $pos = ($titleParts | Sort-Object Length -Descending | Select-Object -First 1) }
    if ($pos) { $info.pos = $pos }

    # emails: real addresses only, personal ones before generic ones
    $emailRx = '[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)*\.[A-Za-z]{2,}'
    $allEmails = @(@($p.Mailtos) + (All-Matches ($t -replace '\s*(\[at\]|\(at\)|&#64;)\s*', '@') $emailRx)) | ForEach-Object { $_.Trim('.', ' ') } | Where-Object { $_ -match "^$emailRx$" } | Select-Object -Unique
    $genericMail = '(?i)^(no-?reply|info|webmaster|privacy|datenschutz|support|helpdesk|admin|office|kontakt|contact|jobs?|recruit\w*|hr|personal\w*|career\w*|bewerbung\w*|applications?|apply|sekretariat|secretary|kansli|registr\w*|press|news\w*|dpo|gdpr)@|example\.|euraxess|europa\.eu|\.(png|jpe?g|gif|svg)$'
    $personal = @($allEmails | Where-Object { $_ -notmatch $genericMail })

    # professor or contact person
    $prof = ''
    # 1. a name right under a contact heading
    $ct = [regex]::Matches($t, '(?im)^[^\n]{0,60}\b(contact|questions?|further information|more information|enquiries|inquiries|supervisor|principal investigator|ansprechpartner\w*|kontakt|auskunft|fragen|project leader|group leader)\b[^\n]{0,60}$')
    foreach ($m in $ct) {
        $after = $t.Substring($m.Index + $m.Length, [Math]::Min(400, $t.Length - $m.Index - $m.Length))
        $line = Tidy $m.Value
        $sameLine = if ($line -match '[:]\s*(.+)$') { Tidy $Matches[1] } else { '' }
        foreach ($cand in @($sameLine) + @($after -split "`n" | Select-Object -First 4)) {
            $cand = Tidy (($cand -split ',|;|\s+-\s+|\s\u2013\s|\(')[0])
            if (Is-PersonName $cand) { $prof = $cand; break }
        }
        if ($prof) { break }
    }
    # 2. a titled name (Prof. / Dr. / Professor) anywhere, preferring ones near supervisor words
    $nameRx = "(?:Prof\.?\s*(?:Dr\.?\s*)?(?:(?:rer|nat|ing|phil|habil|med|techn|sc)\.\s*){0,3}(?:-?Ing\.?\s*)?|Professor\s+|Dr\.\s*(?:(?:rer|nat|ing|phil|habil|med)\.\s*){0,3}|Univ\.-Prof\.\s*(?:Dr\.\s*)?)(?:[A-Z]\.[ \t]*)?\p{Lu}[\p{L}'\-]+(?:[ \t]+\p{Lu}\.)?(?:[ \t]+(?:von|van|de|der|den|di|da|du|del|zu)?[ \t]*\p{Lu}[\p{L}'\-]+){0,2}"
    $titled = @([regex]::Matches($t, $nameRx) | ForEach-Object { Tidy $_.Value } | Where-Object { Is-PersonName $_ })
    if (-not $prof -and $titled.Count) {
        $near = $titled | Where-Object { $i = $t.IndexOf($_); $i -ge 0 -and ($t.Substring([Math]::Max(0, $i - 200), [Math]::Min(200, $i)) -match '(?i)supervis|contact|group|lab\b|led by|\bPI\b|principal investigator|questions|inquir|enquir|ansprech|betreu|leitung|head of|chair') } | Select-Object -First 1
        $prof = if ($near) { $near } else { $titled[0] }
    }
    # a title found elsewhere for the same person is added in front
    if ($prof -and $prof -notmatch '^(Prof|Dr|Professor|Univ)') {
        $last = ($prof -split '\s+')[-1]
        $full = $titled | Where-Object { $_ -match "\b$([regex]::Escape($last))$" } | Select-Object -First 1
        if ($full) { $prof = $full }
    }
    # 3. guessed from a personal email such as first.last@uni.de
    if (-not $prof -and $personal.Count) {
        $local = ($personal[0] -split '@')[0]
        if ($local -match '^([a-z]{2,})[._\-]([a-z]{2,})$') { $prof = (Get-Culture).TextInfo.ToTitleCase("$($Matches[1]) $($Matches[2])") }
    }
    if ($prof) { $info.prof = $prof }

    # best email: one that carries the professor's surname, else one near a contact heading, else the first personal one
    $email = ''
    if ($prof -and $personal.Count) {
        $last = (($prof -split '\s+')[-1]).ToLower()
        $norm = $last -replace '\u00e4', 'a' -replace '\u00f6', 'o' -replace '\u00fc', 'u' -replace '\u00e9|\u00e8', 'e' -replace '\u00df', 'ss'
        $email = $personal | Where-Object { $_.ToLower() -match [regex]::Escape($norm) -or $_.ToLower() -match [regex]::Escape(($norm -replace 'ss', 'ss')) } | Select-Object -First 1
        if (-not $email -and $last.Length -ge 3) { $email = $personal | Where-Object { ($_.ToLower() -split '@')[0] -match [regex]::Escape($last.Substring(0, 3)) } | Select-Object -First 1 }
    }
    if (-not $email -and $personal.Count) { $email = $personal[0] }
    if ($email) { $info.email = $email }

    # university
    $uniWord = '(?i)universit|college|polytechnic|politecnic|hochschule|institute of technology|\bETH\b|\bEPFL\b|\bKTH\b|\bTU\b|\bUCL\b|karolinska|chalmers|sorbonne|max planck|helmholtz|fraunhofer|leibniz|\bCNRS\b|\bINRAE?\b|\bINSERM\b'
    $uni = ''
    if ($ld -and $ld.hiringOrganization) { $n = if ($ld.hiringOrganization.name) { $ld.hiringOrganization.name } else { [string]$ld.hiringOrganization }; $uni = Tidy ([System.Net.WebUtility]::HtmlDecode([string]$n)) }
    if (-not $uni) { $uni = Label-Value $t 'organisation/company|organisation|organization|employer|hiring organi[sz]ation|university|universit\u00e4t|host institution|institution' ; if ($uni -notmatch $uniWord) { $uni = '' } }
    if (-not $uni) { $uni = $titleParts + @($p.Site) | Where-Object { $_ -and $_ -match $uniWord -and $_ -ne $pos } | Select-Object -Last 1 }
    if (-not $uni) {
        $uniRx = '(University of [A-Z][\p{L}\-]+(?:[ \t]+(?:and[ \t]+|of[ \t]+)?[A-Z][\p{L}\-]+){0,4})|((?:\p{Lu}[\p{L}\-]+[ \t]+){1,3}University(?:[ \t]+of[ \t]+(?:\p{Lu}[\p{L}\-]+)(?:[ \t]+\p{Lu}[\p{L}\-]+)?)?)|(Universit(?:\u00e4|a)t[ \t]+(?:zu[ \t]+)?\p{Lu}[\p{L}\-]+(?:[ \t\-]\p{Lu}[\p{L}\-]+){0,2})|(Universit(?:\u00e9|e)[ \t]+(?:de[ \t]+|d''|du[ \t]+|Paris[ \t\-])?\p{Lu}[\p{L}\-]+(?:[ \t]+\p{Lu}[\p{L}\-]+){0,2})|((?:Universiteit|Universitet|Uniwersytet|Universidad|Universidade|Universit\u00e0|Universitat|Universitatea|Univerzita)[ \t]+(?:\p{Ll}{1,3}[ \t]+)?\p{Lu}[\p{L}\-]+(?:[ \t]+\p{Lu}[\p{L}\-]+){0,3})|((?:ETH|EPFL|KTH|TU|Technische Universit\u00e4t|Technical University of)[ \t]+\p{Lu}[\p{L}\-]+)|\b(ETH Z(?:u|\u00fc)rich|EPFL|Karolinska Institutet|Imperial College London|Trinity College Dublin|King''s College London|University College London)\b'
        $cands = @()
        foreach ($m in [regex]::Matches($t, $uniRx)) {
            $v = Tidy ($m.Value -replace '^(?i)(the|our|at|from|of|and)\s+', '')
            if ($v -match '^(?i)(the|our|this|a)\s' -or $v -match '^(?i)(The|Our|This|Each|Every|Any|Other|Partner|Host|Home)\s+University$') { continue }
            $before = $t.Substring([Math]::Max(0, $m.Index - 120), [Math]::Min(120, $m.Index))
            if ($before -match '(?i)collaborat|together with|partners?|in cooperation|cooperation with|affiliated with|joint(ly)? with|also with') { continue }
            $cands += $v
        }
        $uni = Most-Common $cands
    }
    if ($uni -and $uni.Length -lt 25) {
        $longer = [regex]::Match($t, "$([regex]::Escape($uni))(?:[ \t]+University(?:[ \t]+of[ \t]+Technology|[ \t]+of[ \t]+\p{Lu}[\p{L}\-]+)?|[ \t]+Institutet|[ \t]+College(?:[ \t]+\p{Lu}[\p{L}\-]+)?)")
        if ($longer.Success) { $uni = Tidy $longer.Value }
    }
    if ($uni) { $info.uni = $uni }

    # institute, department or faculty
    $inst = Label-Value $t 'department|institute|institution\s*/\s*workplace|workplace|faculty\s*/\s*department|unit|research group|organi[sz]ational unit|einrichtung|fakult\u00e4t|abteilung'
    if ($inst -and ($inst -match '@' -or $inst.Length -gt 140 -or $inst -eq $uni)) { $inst = '' }
    if (-not $inst) {
        $ranked = @()
        foreach ($pair in @(@('(?:Max[- ]Planck[- ]Institute?|Fraunhofer[- ]Institute?|Leibniz[- ]Institute?|Institute|Institut|Department|Laboratory|Centre|Center|Division|Chair)[ \t]+(?:of|for|f\u00fcr|de|d'')[ \t]+(?:the[ \t]+)?\p{Lu}[\p{L}\-]+(?:[ \t]+(?:and[ \t]+|&[ \t]+|of[ \t]+|for[ \t]+|f\u00fcr[ \t]+|und[ \t]+)?\p{Lu}[\p{L}\-]+){0,5}', 1), @('\bIMPRS[\s\-][\p{L}\- ]{3,60}', 1), @('(?:Faculty|School|College)[ \t]+of[ \t]+\p{Lu}[\p{L}\-]+(?:[ \t]+(?:and[ \t]+|&[ \t]+)?\p{Lu}[\p{L}\-]+){0,4}', 2))) {
            $found = All-Matches $t $pair[0]
            $titleHit = @($found | Where-Object { ($p.Title + ' ' + $p.H1) -match [regex]::Escape((Tidy $_)) })
            if ($titleHit.Count) { $ranked += @{ v = $titleHit[0]; r = 0 } }
            $mc = Most-Common $found
            if ($mc) { $ranked += @{ v = $mc; r = $pair[1] } }
        }
        if ($ranked.Count) { $inst = Tidy (($ranked | Sort-Object { $_.r } | Select-Object -First 1).v) }
    }
    if ($inst) { $info.inst = $inst }

    # country
    $country = ''
    if ($ld -and $ld.jobLocation) {
        foreach ($loc in @($ld.jobLocation)) { $ac = $loc.address.addressCountry; if ($ac -and $ac.name) { $ac = $ac.name }; $country = Country-Name ([string]$ac); if ($country) { break } }
    }
    if (-not $country) { $country = Country-Name (Label-Value $t 'country|land|location|work location|place of work|arbeitsort|standort') }
    if (-not $country) {
        $cRx = ($Countries | ForEach-Object { [regex]::Escape($_) }) -join '|'
        $country = Country-Name (Most-Common (All-Matches $t "\b($cRx)\b"))
    }
    if (-not $country) {
        $place = (Label-Value $t 'city|location|place of work|work location|arbeitsort|standort') + ' ' + $uni + ' ' + $inst + ' ' + $p.Title
        foreach ($cc in $Cities) { if ($place -match "(?i)\b($($cc[0]))\b") { $country = $cc[1]; break } }
        if (-not $country) { foreach ($cc in $Cities) { if ($t -match "(?i)\b($($cc[0]))\b") { $country = $cc[1]; break } } }
    }
    if (-not $country) { $tld = ($p.Host -split '\.')[-1]; if ($IsoCountry.ContainsKey($tld) -and $tld -ne 'us' -and $tld -ne 'in') { $country = $IsoCountry[$tld] } }
    if ($country) { $info.country = $country }

    # deadline
    $deadline = $null
    if ($ld -and $ld.validThrough) { try { $deadline = [datetime]::Parse(([string]$ld.validThrough).Substring(0, 10), [Globalization.CultureInfo]::InvariantCulture) } catch {} }
    if (-not $deadline) {
        $dl = Label-Value $t 'application deadline|deadline for applications?|deadline|closing date|last application date|last date (for|to) appl\w+|apply by|application closing date|end of application period|bewerbungsfrist|bewerbungsschluss|bewerbungsende|ende der bewerbungsfrist|einsendeschluss|sista ans\w+dag|hakuaika p\u00e4\u00e4ttyy|date limite|fecha l\u00edmite|scadenza'
        if ($dl) { $deadline = Find-Date $dl }
    }
    if (-not $deadline) {
        $dlRx = '(?i)(application deadline|deadline|closing date|apply (?:no later than|by|before|until)|no later than|not later than|applications? (?:will be accepted|must be (?:received|submitted)|should be (?:received|submitted)|are due|close[sd]?) (?:until|by|before|on)?|last day (?:to|for) appl\w+|last application date|bewerbungsfrist|bewerbungsschluss|bis zum|sp\u00e4testens|einsendeschluss|sista ans\w+dag|date limite|fecha l\u00edmite|application[^\n.]{0,80}?\b(by|before|until))'
        foreach ($m in [regex]::Matches($t, $dlRx)) {
            $chunk = $t.Substring($m.Index, [Math]::Min(160, $t.Length - $m.Index))
            $d = Find-Date $chunk
            if ($d) { $deadline = $d; break }
        }
    }
    if (-not $deadline) {
        foreach ($m in [regex]::Matches($t, '(?i)(review(ing)? (of )?applications (will )?(start|begin)|start reviewing applications|screening (of applications )?(will )?(start|begin))')) {
            $d = Find-Date $t.Substring($m.Index, [Math]::Min(120, $t.Length - $m.Index)); if ($d) { $deadline = $d; break }
        }
    }
    if ($deadline -and $deadline.Year -ge 2000 -and $deadline.Year -le 2100) { $info.deadline = $deadline.ToString('yyyy-MM-dd') }

    # how to apply: email to the professor, an online portal, or a graduate school program
    $gs = @([regex]::Matches($t, '(?i)graduate school|doctoral school|graduate program|doctoral program|PhD program|research school|doctoral training (centre|program)|graduiertenkolleg|graduate academy|\bIMPRS\b|doctoral college|graduate college|\bCDT\b')).Count
    $em = 2 * @([regex]::Matches($t, '(?i)(send|submit|e-?mail|forward|address|direct)\b[^\n.]{0,140}?\b(to|at)\s*:?\s*[\w.\-]+@[\w.\-]+|applications? (should|must|can|are to) be (sent|e-?mailed|submitted|addressed|directed)[^\n.]{0,60}(e-?mail|@)|(by|via) e-?mail (to|at)|where to apply\s*\n\s*e-?mail|bewerbung\w*[^\n.]{0,80}(per|via) e-?mail|per e-?mail an')).Count
    $po = 2 * @([regex]::Matches($t, '(?i)apply (online|here|now|via|through|using)|(online |electronic |e-)?application (portal|system|form|platform|tool)|recruitment (portal|system)|submit (your|the)( complete| full| entire)? application (online|through|via|in|using)|applications? (must|should|can|are to) be submitted (online|through|via|in|using)|where to apply\s*\n\s*website|(unable|not able) to accept applications (by|via) e-?mail|applications? (by|via) e-?mail (will|can)( not|not)? be (accepted|considered)|online[- ]bewerbung|bewerbungsportal|login and apply|apply for (this|the) (job|position)')).Count
    if ($p.Host -match 'varbi|reachmee|jobteaser|softgarden|personio|workday|successfactors|lever\.co|greenhouse|smartrecruiters|taleo|icims|myworkdayjobs|jobs\.|stellen|career|recruit|bewerbung') { $po += 1 }
    $titleGs = ($p.Title + ' ' + $p.H1) -match '(?i)graduate school|doctoral (school|program)|IMPRS|PhD program|doctoral training|graduate program'
    $via = if ($titleGs -or $gs -ge 3) { 'Graduate school program' } elseif ($em -gt $po) { 'Email to professor' } elseif ($po -gt 0) { 'Online portal' } elseif ($em -gt 0) { 'Email to professor' } else { '' }
    if ($via) { $info.applyVia = $via }

    # program type
    $info.type = if ($t -match '(?i)marie (sk\w+[- ])?curie|\bMSCA\b|doctoral network') { 'Marie Curie doctoral network' }
                 elseif ($via -eq 'Graduate school program') { 'Doctoral school / graduate school' }
                 elseif ($t -match '(?i)industrial (phd|doctorate)|industrial partner|industry-funded phd') { 'Industrial PhD' }
                 elseif ($t -match '(?i)cotutelle|joint (phd|doctora)|double degree') { 'Joint or cotutelle PhD' }
                 elseif ($t -match '(?i)structured (phd|doctoral)') { 'Structured PhD program' }
                 else { 'Individual PhD (supervisor-led)' }

    # documents asked for
    $docs = @(foreach ($k in $DocPatterns.Keys) { if ($t -match "(?i)$($DocPatterns[$k])") { $k } })
    $tests = @(foreach ($x in 'IELTS', 'TOEFL', 'Cambridge English', 'Duolingo English Test', 'PTE Academic', 'TestDaF', 'Goethe') { if ($t -match "(?i)\b$([regex]::Escape($x))\b") { $x } })
    if ($tests.Count) { $docs = Set-LangTest $docs ($tests -join ' / ') }
    if ($docs.Count) { $info.docs = $docs }

    $info.posNotes = "Filled from the advert on $([datetime]::Today.ToString('dd MMM yyyy')). Check each field." + $(if ($via) { " How to apply: $via." } else { '' })
    $info
}

function Edit-LangTest {
    $clb = $script:AF.clb
    $names = @(for ($i = 0; $i -lt $clb.Items.Count; $i++) { [string]$clb.Items[$i] })
    $test = Ask-Text 'Language test' "Which test does this application ask for? (for example IELTS, TOEFL, or IELTS / TOEFL)" (Lang-Current $names) 'Save'
    if (-not $test) { return }
    $idx = -1; for ($i = 0; $i -lt $names.Count; $i++) { if ($names[$i] -match '^(?i)language certificate') { $idx = $i; break } }
    if ($idx -ge 0) { $clb.Items[$idx] = "Language certificate ($test)" } else { [void]$clb.Items.Add("Language certificate ($test)", $false) }
    $script:AF.touchedDocs = $true
}
function Run-Autofill {
    $af = $script:AF; $c = $af.c
    $url = $c['link'].Text.Trim()
    if (-not (Is-Url $url)) { $af.status.ForeColor = $DueRed; $af.status.Text = 'Paste a full link first (starting with https://).'; return }
    $af.status.ForeColor = $Sea; $af.status.Text = 'Reading the advert, this needs internet for a few seconds...'
    $af.f.Cursor = [System.Windows.Forms.Cursors]::WaitCursor; [System.Windows.Forms.Application]::DoEvents()
    try { $info = Read-Advert $url }
    catch {
        $af.f.Cursor = [System.Windows.Forms.Cursors]::Default
        $af.status.ForeColor = $DueRed; $af.status.Text = "Could not open the page: $($_.Exception.Message)"
        return
    }
    $af.f.Cursor = [System.Windows.Forms.Cursors]::Default
    $filled = @()
    $labels = @{ prof = 'professor'; email = 'email'; pos = 'position'; uni = 'university'; inst = 'institution'; country = 'country'; type = 'program type'; applyVia = 'how to apply'; posNotes = 'notes' }
    foreach ($k in 'prof','email','pos','uni','inst','country','type','applyVia','posNotes') {
        if ($info.Contains($k) -and $info[$k] -and -not $c[$k].Text.Trim()) { $c[$k].Text = [string]$info[$k]; if ($k -ne 'posNotes') { $filled += $labels[$k] } }
    }
    if ($info.Contains('deadline') -and $info.deadline) {
        $d = ParseD $info.deadline
        if ($d -ge $c['deadline'].MinDate -and $d -le $c['deadline'].MaxDate) { $c['deadline'].Value = $d; $filled += 'deadline' }
    }
    if ($info.Contains('docs') -and @($info.docs).Count) { $af.advDocs = @($info.docs) }
    if ($info.Contains('docs') -and -not $af.touchedDocs) {
        $af.clb.Items.Clear(); foreach ($n in $info.docs) { [void]$af.clb.Items.Add($n, $false) }; $filled += 'documents'
    }
    $missing = @('professor','email','deadline','university') | Where-Object { $filled -notcontains $_ }
    $af.status.ForeColor = $Sea
    $af.status.Text = if ($filled.Count) { "Filled: $($filled -join ', '). Please check them." + $(if ($missing) { " Not found: $($missing -join ', ')." } else { '' }) } else { 'The page did not give enough readable text. Please fill the form by hand.' }
}

# ---------- edit form ----------
function Edit-App($src) {
    $a = if ($src) { Normalize $src } else { $n = New-App; Normalize $n }
    $f = New-Object System.Windows.Forms.Form
    $f.Text = if ($src) { 'Edit application' } else { 'Add application' }
    $f.Font = $Font; $f.StartPosition = 'CenterParent'
    $wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $f.Size = New-Object System.Drawing.Size([Math]::Min((S 780), $wa.Width - 40), [Math]::Min((S 860), $wa.Height - 40))
    $f.MinimumSize = New-Object System.Drawing.Size((S 560), (S 500))
    $f.Icon = $IconPlain

    $scroll = New-Object System.Windows.Forms.Panel; $scroll.Dock = 'Fill'; $scroll.AutoScroll = $true; $scroll.Padding = New-Object System.Windows.Forms.Padding((S 12))
    $t = New-Object System.Windows.Forms.TableLayoutPanel
    $t.ColumnCount = 2; $t.Dock = 'Top'; $t.AutoSize = $true; $t.AutoSizeMode = 'GrowAndShrink'
    [void]$t.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Absolute', (S 190))))
    [void]$t.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    $scroll.Controls.Add($t)

    $c = @{}
    function AddRow([string]$label, $ctl) {
        $l = New-Object System.Windows.Forms.Label; $l.Text = $label; $l.AutoSize = $true; $l.Margin = New-Object System.Windows.Forms.Padding(0, (S 8), (S 8), 0)
        $ctl.Dock = 'Fill'; $ctl.Margin = New-Object System.Windows.Forms.Padding(0, (S 4), 0, (S 4))
        $t.Controls.Add($l); $t.Controls.Add($ctl)
    }
    function TB([string]$key, [int]$lines = 1) {
        $x = New-Object System.Windows.Forms.TextBox; $x.Text = $a.$key
        if ($lines -gt 1) { $x.Multiline = $true; $x.ScrollBars = 'Vertical'; $x.Height = (S (22 * $lines)); $x.AcceptsReturn = $true }
        $c[$key] = $x; $x
    }
    function DP([string]$key, [bool]$optional) {
        $x = New-Object System.Windows.Forms.DateTimePicker; $x.Format = 'Custom'; $x.CustomFormat = 'dd MMM yyyy'
        if ($optional) { $x.ShowCheckBox = $true }
        if ($a.$key) { $x.Value = ParseD $a.$key; $x.Checked = $true } else { $x.Value = [datetime]::Today; if ($optional) { $x.Checked = $false } }
        $c[$key] = $x; $x
    }
    function Head([string]$text) {
        $l = New-Object System.Windows.Forms.Label; $l.Text = $text; $l.Font = $Bold; $l.AutoSize = $true; $l.ForeColor = $Sea
        $l.Margin = New-Object System.Windows.Forms.Padding(0, (S 14), 0, (S 2))
        $t.Controls.Add($l); $t.SetColumnSpan($l, 2)
        $l
    }

    [void](Head 'Autofill from the advert')
    AddRow 'Advert link' (TB 'link')
    $autoRow = New-Object System.Windows.Forms.FlowLayoutPanel; $autoRow.AutoSize = $true; $autoRow.WrapContents = $true
    $autoBtn = New-Object System.Windows.Forms.Button; $autoBtn.Text = 'Autofill from link'; $autoBtn.AutoSize = $true; $autoBtn.Height = (S 32)
    $autoBtn.BackColor = (RGB 0 188 212); $autoBtn.ForeColor = 'White'; $autoBtn.FlatStyle = 'Flat'; $autoBtn.Font = $Bold
    $autoStatus = New-Object System.Windows.Forms.Label; $autoStatus.AutoSize = $true; $autoStatus.Margin = New-Object System.Windows.Forms.Padding((S 8), (S 8), 0, 0)
    $autoStatus.Text = 'Paste the advert link above, then press the button. Only empty fields are filled.'
    $autoRow.Controls.AddRange(@($autoBtn, $autoStatus))
    AddRow '' $autoRow
    [void](Head 'Position')
    AddRow 'Professor name *' (TB 'prof')
    AddRow 'Professor email' (TB 'email')
    AddRow 'Advertised position' (TB 'pos')
    AddRow 'University' (TB 'uni')
    AddRow 'Institution / institute / lab' (TB 'inst')
    AddRow 'Country' (TB 'country')
    $type = New-Object System.Windows.Forms.ComboBox; $type.DropDownStyle = 'DropDown'; $type.Items.AddRange([object[]]$Types); $type.Text = $a.type; $c['type'] = $type
    AddRow 'PhD program type' $type
    AddRow 'Application deadline *' (DP 'deadline' $false)
    $st = New-Object System.Windows.Forms.ComboBox; $st.DropDownStyle = 'DropDownList'; $st.Items.AddRange([object[]]$Statuses); $st.SelectedItem = $a.status; if ($st.SelectedIndex -lt 0) { $st.SelectedIndex = 0 }; $c['status'] = $st
    AddRow 'Status' $st
    $via = New-Object System.Windows.Forms.ComboBox; $via.DropDownStyle = 'DropDown'; $via.Items.AddRange([object[]]@('Email to professor', 'Online portal', 'Graduate school program')); $via.Text = $a.applyVia; $c['applyVia'] = $via
    AddRow 'How to apply' $via
    AddRow 'Notes on the position' (TB 'posNotes' 3)

    [void](Head 'Documents required (tick when ready)')
    $clb = New-Object System.Windows.Forms.CheckedListBox; $clb.CheckOnClick = $true; $clb.Height = (S 150); $clb.IntegralHeight = $false
    foreach ($d in (Get-Docs $a)) { [void]$clb.Items.Add($d.Name, $d.Done) }
    AddRow 'Documents' $clb
    $docRow = New-Object System.Windows.Forms.FlowLayoutPanel; $docRow.AutoSize = $true; $docRow.WrapContents = $false
    $docNew = New-Object System.Windows.Forms.TextBox; $docNew.Width = (S 260)
    $docAdd = New-Object System.Windows.Forms.Button; $docAdd.Text = 'Add'; $docAdd.AutoSize = $true
    $docDel = New-Object System.Windows.Forms.Button; $docDel.Text = 'Remove selected'; $docDel.AutoSize = $true
    $docLang = New-Object System.Windows.Forms.Button; $docLang.Text = '+ Language test (IELTS, TOEFL...)'; $docLang.AutoSize = $true; $docLang.BackColor = (RGB 255 140 0); $docLang.ForeColor = 'White'; $docLang.FlatStyle = 'Flat'
    $docRow.Controls.AddRange(@($docNew, $docAdd, $docDel, $docLang))
    AddRow 'Add a document' $docRow
    $docAdd.Add_Click({ $n = $docNew.Text.Trim(); if ($n) { [void]$clb.Items.Add($n, $false); $docNew.Clear() } }.GetNewClosure())
    $docDel.Add_Click({ if ($clb.SelectedIndex -ge 0) { $clb.Items.RemoveAt($clb.SelectedIndex) } }.GetNewClosure())
    $docLang.Add_Click({ Edit-LangTest })
    AddRow 'Notes on documents' (TB 'docsNotes' 3)

    [void](Head 'Application email')
    AddRow 'Sent on (tick when sent)' (DP 'appSent' $true)
    AddRow 'Subject and text' (TB 'appText' 5)
    AddRow 'Notes' (TB 'appNotes' 2)

    $h1 = Head 'Follow-up 1'
    AddRow 'Sent on (tick when sent)' (DP 'fu1Sent' $true)
    AddRow 'Text' (TB 'fu1Text' 5)
    AddRow 'Notes' (TB 'fu1Notes' 2)
    $h2 = Head 'Follow-up 2'
    AddRow 'Sent on (tick when sent)' (DP 'fu2Sent' $true)
    AddRow 'Text' (TB 'fu2Text' 5)
    AddRow 'Notes' (TB 'fu2Notes' 2)

    [void](Head 'General notes')
    AddRow 'Notes' (TB 'notes' 4)

    $hint = {
        $d = $c['deadline'].Value.Date
        $h1.Text = 'Follow-up 1   (due ' + $d.AddDays(10).ToString('dd MMM yyyy') + ', 10 days after the deadline)'
        $h2.Text = 'Follow-up 2   (due ' + $d.AddDays(20).ToString('dd MMM yyyy') + ', 20 days after the deadline)'
    }.GetNewClosure()
    $c['deadline'].Add_ValueChanged($hint); & $hint

    $bar = New-Object System.Windows.Forms.FlowLayoutPanel; $bar.Dock = 'Bottom'; $bar.AutoSize = $true; $bar.FlowDirection = 'RightToLeft'; $bar.Padding = New-Object System.Windows.Forms.Padding((S 8))
    function Btn([string]$text) { $b = New-Object System.Windows.Forms.Button; $b.Text = $text; $b.AutoSize = $true; $b.Height = (S 34); $b.Padding = New-Object System.Windows.Forms.Padding((S 6), 0, (S 6), 0); $bar.Controls.Add($b); $b }
    $save = Btn 'Save'; $cancel = Btn 'Cancel'
    $cp2 = Btn 'Copy follow-up 2'; $cp1 = Btn 'Copy follow-up 1'; $cpa = Btn 'Copy application'; $mail = Btn 'Open mail app'
    $f.CancelButton = $cancel
    $cancel.DialogResult = 'Cancel'

    $copy = { param($key) $txt = $c[$key].Text; if ($txt) { [System.Windows.Forms.Clipboard]::SetText($txt) } }.GetNewClosure()
    $cpa.Add_Click({ & $copy 'appText' }.GetNewClosure())
    $cp1.Add_Click({ & $copy 'fu1Text' }.GetNewClosure())
    $cp2.Add_Click({ & $copy 'fu2Text' }.GetNewClosure())
    $mail.Add_Click({
        $to = $c['email'].Text.Trim()
        if (-not $to) { [void][System.Windows.Forms.MessageBox]::Show('Add the professor email first.', 'PhD Tracker'); return }
        try { Start-Process ('mailto:' + $to) } catch { [void][System.Windows.Forms.MessageBox]::Show('No mail app is set up on this computer. The email address is: ' + $to, 'PhD Tracker') }
    }.GetNewClosure())

    $script:AF = @{ c = $c; f = $f; status = $autoStatus; clb = $clb; touchedDocs = $false }
    $clb.Add_ItemCheck({ $script:AF.touchedDocs = $true })
    $autoBtn.Add_Click({ Run-Autofill })
    $result = @{ ok = $false; docs = '' }
    $save.Add_Click({
        if (-not $c['prof'].Text.Trim()) { [void][System.Windows.Forms.MessageBox]::Show('Please enter the professor name.', 'PhD Tracker'); return }
        foreach ($k in 'prof','email','pos','uni','inst','country','link','posNotes','docsNotes','appText','appNotes','fu1Text','fu1Notes','fu2Text','fu2Notes','notes') { $a.$k = $c[$k].Text.Trim() }
        $a.type = $c['type'].Text.Trim()
        $a.applyVia = $c['applyVia'].Text.Trim()
        $a.status = [string]$c['status'].SelectedItem
        $a.deadline = $c['deadline'].Value.ToString('yyyy-MM-dd')
        foreach ($k in 'appSent','fu1Sent','fu2Sent') { $a.$k = if ($c[$k].Checked) { $c[$k].Value.ToString('yyyy-MM-dd') } else { '' } }
        $lines = for ($i = 0; $i -lt $clb.Items.Count; $i++) { $(if ($clb.GetItemChecked($i)) { '1' } else { '0' }) + '|' + [string]$clb.Items[$i] }
        $result.docs = (@($lines) -join "`n")
        $result.ok = $true
        $f.DialogResult = 'OK'; $f.Close()
    }.GetNewClosure())

    $f.Controls.Add($scroll); $f.Controls.Add($bar)
    [void]$f.ShowDialog($script:Main)
    $f.Dispose()
    if ($result.ok) {
        $a.docs = if ($result.docs) { $result.docs } else { '-' }
        if ($script:AF.advDocs) { $a.advDocs = Merge-AdvDocs $a @($script:AF.advDocs) }
        return $a
    }
    return $null
}

# ---------- main window ----------
Load-Settings
Load-Apps

$script:Main = New-Object System.Windows.Forms.Form
$Main.Text = 'PhD applications'; $Main.Font = $Font; $Main.Icon = $IconPlain
$wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$Main.Size = New-Object System.Drawing.Size([Math]::Min((S 1320), $wa.Width - 40), [Math]::Min((S 860), $wa.Height - 40)); $Main.StartPosition = 'CenterScreen'

$head = New-Object System.Windows.Forms.Panel; $head.Dock = 'Top'; $head.Height = (S 92); $head.BackColor = $Sea
$title = New-Object System.Windows.Forms.Label; $title.Text = 'PhD applications'; $title.ForeColor = 'White'
$title.Font = New-Object System.Drawing.Font('Segoe UI Light', 22); $title.AutoSize = $true; $title.Location = New-Object System.Drawing.Point((S 16), (S 6))
$summary = New-Object System.Windows.Forms.Label; $summary.ForeColor = (RGB 143 211 255); $summary.AutoSize = $true
$summary.Location = New-Object System.Drawing.Point((S 20), (S 60))
$legend = New-Object System.Windows.Forms.FlowLayoutPanel; $legend.AutoSize = $true; $legend.WrapContents = $false; $legend.BackColor = $Sea
foreach ($s in $Statuses) {
    $l = New-Object System.Windows.Forms.Label; $l.Text = $s; $l.AutoSize = $true; $l.BackColor = $StatusColor[$s]; $l.ForeColor = 'Black'
    $l.Padding = New-Object System.Windows.Forms.Padding((S 6), (S 3), (S 6), (S 3)); $l.Margin = New-Object System.Windows.Forms.Padding((S 3))
    $legend.Controls.Add($l)
}
$head.Controls.AddRange(@($title, $summary, $legend))
$placeLegend = { $legend.Location = New-Object System.Drawing.Point([Math]::Max((S 300), $head.ClientSize.Width - $legend.Width - (S 16)), (S 18)) }
$head.Add_Resize($placeLegend)

$tools = New-Object System.Windows.Forms.FlowLayoutPanel; $tools.Dock = 'Top'; $tools.AutoSize = $true; $tools.Padding = New-Object System.Windows.Forms.Padding((S 8)); $tools.WrapContents = $true
function TBtn([string]$text) { $b = New-Object System.Windows.Forms.Button; $b.Text = $text; $b.AutoSize = $true; $b.Height = (S 34); $b.Padding = New-Object System.Windows.Forms.Padding((S 6), 0, (S 6), 0); $tools.Controls.Add($b); $b }
$bAdd = TBtn 'Add application'; $bAdd.BackColor = $Pink; $bAdd.ForeColor = 'White'; $bAdd.FlatStyle = 'Flat'
$bEdit = TBtn 'Edit'
$bUp = TBtn "$ArrowUp Up"
$bDown = TBtn "$ArrowDn Down"
$bS1 = TBtn 'Mark follow-up 1 sent'
$bS2 = TBtn 'Mark follow-up 2 sent'
$bDel = TBtn 'Delete'
$arrange = New-Object System.Windows.Forms.ComboBox; $arrange.DropDownStyle = 'DropDownList'; $arrange.Width = (S 200); $arrange.Margin = New-Object System.Windows.Forms.Padding((S 8), (S 6), 0, 0)
$arrange.Items.AddRange([object[]]@('Arrange list once by...', 'Deadline (nearest first)', 'Status', 'Next follow-up', 'University')); $arrange.SelectedIndex = 0
$sortRow = New-Object System.Windows.Forms.FlowLayoutPanel; $sortRow.Dock = 'Top'; $sortRow.AutoSize = $true; $sortRow.WrapContents = $true
$sortRow.Padding = New-Object System.Windows.Forms.Padding((S 8), 0, (S 8), (S 4))
$lblSort = New-Object System.Windows.Forms.Label; $lblSort.Text = 'Sort the list:'; $lblSort.AutoSize = $true; $lblSort.Margin = New-Object System.Windows.Forms.Padding(0, (S 9), (S 4), 0); $sortRow.Controls.Add($lblSort)
function SBtn([string]$text, $color) { $b = New-Object System.Windows.Forms.Button; $b.Text = $text; $b.AutoSize = $true; $b.Height = (S 34); $b.Padding = New-Object System.Windows.Forms.Padding((S 6), 0, (S 6), 0); $b.BackColor = $color; $b.FlatStyle = 'Flat'; $sortRow.Controls.Add($b); $b }
$bSortStatus = SBtn 'By status: submitted first, then planning' (RGB 214 245 206)
$bSortDeadline = SBtn 'By deadline: nearest first' (RGB 200 150 255)
$sortRow.Controls.Add($arrange)
$lblQ = New-Object System.Windows.Forms.Label; $lblQ.Text = 'Search'; $lblQ.AutoSize = $true; $lblQ.Margin = New-Object System.Windows.Forms.Padding((S 16), (S 9), 0, 0); $tools.Controls.Add($lblQ)
$search = New-Object System.Windows.Forms.TextBox; $search.Width = (S 180); $search.Margin = New-Object System.Windows.Forms.Padding((S 4), (S 6), 0, 0); $tools.Controls.Add($search)
$filter = New-Object System.Windows.Forms.ComboBox; $filter.DropDownStyle = 'DropDownList'; $filter.Width = (S 160); $filter.Margin = New-Object System.Windows.Forms.Padding((S 8), (S 6), 0, 0)
$filter.Items.AddRange([object[]](@('All applications', 'Follow-ups due') + $Statuses)); $filter.SelectedIndex = 0; $tools.Controls.Add($filter)

$hintBar = New-Object System.Windows.Forms.Label; $hintBar.Dock = 'Top'; $hintBar.AutoSize = $false; $hintBar.Height = (S 24); $hintBar.ForeColor = (RGB 90 90 90)
$hintBar.Padding = New-Object System.Windows.Forms.Padding((S 10), (S 2), 0, 0)
$hintBar.Text = 'Click an email or link to open it. Click the arrow under Documents or Status to see the list or change the status. Double-click a row to edit. Right-click for more (move, status, mark sent, delete). Alt+Up / Alt+Down moves the selected application.'

$grid = New-Object System.Windows.Forms.DataGridView
$grid.Dock = 'Fill'; $grid.ReadOnly = $true; $grid.AllowUserToAddRows = $false; $grid.AllowUserToDeleteRows = $false
$grid.SelectionMode = 'FullRowSelect'; $grid.MultiSelect = $false; $grid.RowHeadersVisible = $false
$grid.AutoSizeColumnsMode = 'Fill'; $grid.BackgroundColor = 'White'; $grid.BorderStyle = 'None'
$grid.ColumnHeadersDefaultCellStyle.Font = $Bold; $grid.AllowUserToResizeRows = $true; $grid.AllowUserToResizeColumns = $true
$grid.RowTemplate.Height = (S 30)
$grid.DefaultCellStyle.SelectionBackColor = (RGB 40 90 150)
$cols = @(('#', 28), ('Professor', 110), ('Email', 120), ('Position', 130), ('Advert link', 110), ('University', 115), ('Institution', 100), ('Country', 75), ('Program type', 100), ('Deadline', 82), ('Follow-up 1', 140), ('Follow-up 2', 140), ('Documents', 95), ('Status', 75), ('How to apply', 95))
$grid.ColumnHeadersDefaultCellStyle.WrapMode = 'False'; $grid.ColumnHeadersHeightSizeMode = 'AutoSize'
foreach ($col in $cols) {
    $i = $grid.Columns.Add($col[0], $col[0]); $c = $grid.Columns[$i]
    $c.FillWeight = $col[1]; $c.SortMode = 'NotSortable'
    # never narrower than its title, so every heading is readable; columns can still be dragged wider
    $c.MinimumWidth = [System.Windows.Forms.TextRenderer]::MeasureText($col[0], $Bold).Width + (S 18)
}
$ColFU1 = 10; $ColFU2 = 11; $ColDocs = 12; $ColStatus = 13
$grid.Columns[$ColStatus].MinimumWidth = [System.Windows.Forms.TextRenderer]::MeasureText('Withdrawn', $Font).Width + (S 40)
$grid.Columns[$ColStatus].DefaultCellStyle.Padding = New-Object System.Windows.Forms.Padding(0, 0, (S 22), 0)
$grid.Columns[$ColStatus].ToolTipText = 'Click the arrow to change the status'
$grid.Columns[$ColDocs].MinimumWidth = [System.Windows.Forms.TextRenderer]::MeasureText('0/7 ready', $Font).Width + (S 40)
$grid.Columns[$ColDocs].DefaultCellStyle.Padding = New-Object System.Windows.Forms.Padding(0, 0, (S 22), 0)
$grid.Columns[$ColDocs].ToolTipText = 'Click the arrow to see the documents; tick the ones that are ready'
# on screen: ... Program type, Documents, Status, Deadline, Follow-up 1, Follow-up 2, How to apply
$di = 0; foreach ($colIdx in 0, 1, 2, 3, 4, 5, 6, 7, 8, $ColDocs, $ColStatus, 9, $ColFU1, $ColFU2, 14) { $grid.Columns[$colIdx].DisplayIndex = $di; $di++ }

# details pane under the list
$split = New-Object System.Windows.Forms.SplitContainer; $split.Dock = 'Fill'; $split.Orientation = 'Horizontal'; $split.FixedPanel = 'Panel2'
$split.Panel1.Controls.Add($grid)
$det = New-Object System.Windows.Forms.TableLayoutPanel; $det.Dock = 'Fill'; $det.ColumnCount = 4; $det.RowCount = 2; $det.Padding = New-Object System.Windows.Forms.Padding((S 8), (S 4), (S 8), (S 4))
[void]$det.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 24)))
[void]$det.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 24)))
[void]$det.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 22)))
[void]$det.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 30)))
[void]$det.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
[void]$det.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
function DHead([string]$text) { $l = New-Object System.Windows.Forms.Label; $l.Text = $text; $l.Font = $Bold; $l.ForeColor = $Sea; $l.AutoSize = $true; $det.Controls.Add($l); $l }
$dDocsHead = DHead 'Documents required'
$dAdvHead = DHead 'Asked for in the advert (tick when prepared)'
$dLinksHead = DHead 'Contact and links'
$dNotesHead = DHead 'Notes'
$dDocs = New-Object System.Windows.Forms.CheckedListBox; $dDocs.Dock = 'Fill'; $dDocs.CheckOnClick = $true; $dDocs.IntegralHeight = $false
$dLinks = New-Object System.Windows.Forms.FlowLayoutPanel; $dLinks.Dock = 'Fill'; $dLinks.FlowDirection = 'TopDown'; $dLinks.WrapContents = $false; $dLinks.AutoScroll = $true
$dNotes = New-Object System.Windows.Forms.TextBox; $dNotes.Dock = 'Fill'; $dNotes.Multiline = $true; $dNotes.ReadOnly = $true; $dNotes.ScrollBars = 'Vertical'; $dNotes.BackColor = 'White'
$dAdvBox = New-Object System.Windows.Forms.Panel; $dAdvBox.Dock = 'Fill'; $dAdvBox.Margin = New-Object System.Windows.Forms.Padding(0, (S 3), (S 3), (S 3))
$dAdv = New-Object System.Windows.Forms.CheckedListBox; $dAdv.Dock = 'Fill'; $dAdv.CheckOnClick = $true; $dAdv.IntegralHeight = $false
$dAdvRead = New-Object System.Windows.Forms.Button; $dAdvRead.Dock = 'Bottom'; $dAdvRead.Height = (S 32); $dAdvRead.Text = 'Read the documents from the advert link'
$dAdvRead.BackColor = (RGB 0 188 212); $dAdvRead.ForeColor = 'White'; $dAdvRead.FlatStyle = 'Flat'
$dAdvBox.Controls.Add($dAdv); $dAdvBox.Controls.Add($dAdvRead)
$det.Controls.Add($dDocs); $det.Controls.Add($dAdvBox); $det.Controls.Add($dLinks); $det.Controls.Add($dNotes)
$split.Panel2.Controls.Add($det)
$split.Panel2Collapsed = $true

$foot = New-Object System.Windows.Forms.FlowLayoutPanel; $foot.Dock = 'Bottom'; $foot.AutoSize = $true; $foot.Padding = New-Object System.Windows.Forms.Padding((S 8)); $foot.WrapContents = $true
function FLabel([string]$text) { $l = New-Object System.Windows.Forms.Label; $l.Text = $text; $l.AutoSize = $true; $l.Margin = New-Object System.Windows.Forms.Padding((S 6), (S 9), 0, 0); $foot.Controls.Add($l); $l }
function FNum([int]$v) { $n = New-Object System.Windows.Forms.NumericUpDown; $n.Minimum = 0; $n.Maximum = 23; $n.Value = $v; $n.Width = (S 55); $n.Margin = New-Object System.Windows.Forms.Padding((S 4), (S 6), 0, 0); $foot.Controls.Add($n); $n }
function FBtn([string]$text) { $b = New-Object System.Windows.Forms.Button; $b.Text = $text; $b.AutoSize = $true; $b.Height = (S 32); $b.Margin = New-Object System.Windows.Forms.Padding((S 10), (S 2), 0, 0); $foot.Controls.Add($b); $b }
[void](FLabel 'Ring between')
$nFrom = FNum ([int]$Settings.ringFrom)
[void](FLabel ':00 and')
$nTo = FNum ([int]$Settings.ringTo)
[void](FLabel ':00')
$bTest = FBtn 'Play the ring'
$chkStart = New-Object System.Windows.Forms.CheckBox; $chkStart.Text = 'Start with Windows'; $chkStart.AutoSize = $true; $chkStart.Checked = (Test-Path $StartupLnk); $chkStart.Margin = New-Object System.Windows.Forms.Padding((S 16), (S 8), 0, 0); $foot.Controls.Add($chkStart)
$bDesk = FBtn 'Add desktop shortcut'
$bCsv = FBtn 'Export to CSV'
$bFolder = FBtn 'Open data folder'
$bDocs = FBtn 'Show documents required'
$bDocs.BackColor = (RGB 0 188 212); $bDocs.ForeColor = 'White'; $bDocs.FlatStyle = 'Flat'; $bDocs.Font = $Bold

$Main.Controls.Add($split); $Main.Controls.Add($hintBar); $Main.Controls.Add($sortRow); $Main.Controls.Add($tools); $Main.Controls.Add($head); $Main.Controls.Add($foot)

function Find-App([string]$id) { foreach ($a in $script:Apps) { if ($a.id -eq $id) { return $a } }; $null }
function Selected-App {
    if ($grid.SelectedRows.Count -eq 0) { return $null }
    Find-App ([string]$grid.SelectedRows[0].Tag)
}
function Select-Id([string]$id) {
    foreach ($row in $grid.Rows) {
        if ($row.Tag -eq $id) {
            $grid.ClearSelection(); $grid.CurrentCell = $row.Cells[1]; $row.Selected = $true
            if (-not $row.Displayed) { try { $grid.FirstDisplayedScrollingRowIndex = [Math]::Max(0, $row.Index - 2) } catch {} }
            return
        }
    }
}
function Refresh-All([string]$selectId) {
    $keep = $selectId; if (-not $keep -and $grid.SelectedRows.Count) { $keep = [string]$grid.SelectedRows[0].Tag }
    $script:Filling = $true
    $script:BlinkRows = @{}
    $script:BlinkDl = @{}
    $grid.Rows.Clear()
    $q = $search.Text.Trim(); $flt = [string]$filter.SelectedItem
    $today = [datetime]::Today
    $nToday = 0; $nOver = 0; $nWeek = 0
    foreach ($a in @($script:Apps | Sort-Object @{ e = { OrderKey $_ } })) {
        $f1 = Get-FU $a 1; $f2 = Get-FU $a 2
        foreach ($f in @($f1, $f2)) {
            if (-not $f) { continue }
            if ($f.State -eq 'Due today') { $nToday++ } elseif ($f.State -eq 'Overdue') { $nOver++ }
            elseif ($f.State -eq 'Upcoming' -and ($f.Due - $today).Days -le 7) { $nWeek++ }
        }
        $hot1 = Is-Hot $f1; $hot2 = Is-Hot $f2
        if ($flt -eq 'Follow-ups due' -and -not ($hot1 -or $hot2)) { continue }
        if ($Statuses -contains $flt -and $a.status -ne $flt) { continue }
        if ($q) {
            $hay = @($a.prof, $a.email, $a.pos, $a.uni, $a.inst, $a.country, $a.type, $a.notes, $a.link) -join ' '
            if ($hay.IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        }
        $i = $grid.Rows.Add($a.order, $a.prof, $a.email, $a.pos, $a.link, $a.uni, $a.inst, $a.country, $a.type, $a.deadline, (FU-Text $f1), (FU-Text $f2), (Docs-Text $a), $a.status, $a.applyVia)
        $row = $grid.Rows[$i]; $row.Tag = $a.id
        $bg = $StatusColor[$a.status]; if ($bg) { $row.DefaultCellStyle.BackColor = $bg }
        foreach ($cell in $row.Cells) {
            $v = [string]$cell.Value
            if ((Is-Url $v) -or (Is-Email $v)) { $cell.Style.ForeColor = $LinkBlue; $cell.Style.Font = $LinkFont; $cell.ToolTipText = 'Click to open' }
        }
        if ($hot1) { $row.Cells[$ColFU1].Style.ForeColor = $DueRed; $row.Cells[$ColFU1].Style.Font = $Bold }
        if ($hot2) { $row.Cells[$ColFU2].Style.ForeColor = $DueRed; $row.Cells[$ColFU2].Style.Font = $Bold }
        # follow-up: red on the due date (and while overdue), yellow during the 2 days before
        if ($hot1 -or $hot2) { $script:BlinkRows[$i] = $BlinkRed }
        else {
            foreach ($f in @($f1, $f2)) { if ($f -and $f.State -eq 'Upcoming') { $fd = ($f.Due - $today).Days; if ($fd -ge 1 -and $fd -le 2) { $script:BlinkRows[$i] = $BlinkYellow } } }
        }
        # deadline cell: violet within 2 days, dark orange within the next week
        if ($a.deadline -and -not ($Closed -contains $a.status)) {
            $dd = ((ParseD $a.deadline) - $today).Days
            if ($dd -ge 0 -and $dd -le 2) { $script:BlinkDl[$i] = $Violet } elseif ($dd -ge 3 -and $dd -le 7) { $script:BlinkDl[$i] = $DarkOrange }
        }
    }
    $grid.ClearSelection()
    $script:Filling = $false
    if ($keep) { Select-Id $keep }
    $summary.Text = "$($script:Apps.Count) applications     $nToday follow-ups due today     $nOver overdue     $nWeek due in the next 7 days"
    Show-Details
    Update-Tray
}

function Add-LinkLabel([string]$label, [string]$target) {
    $ll = New-Object System.Windows.Forms.LinkLabel; $ll.AutoSize = $true; $ll.Text = "${label}: $target"
    $ll.LinkArea = New-Object System.Windows.Forms.LinkArea(($label.Length + 2), $target.Length)
    $ll.Tag = $target; $ll.Margin = New-Object System.Windows.Forms.Padding(0, (S 2), 0, (S 2))
    $ll.Add_LinkClicked({ param($s, $e) Open-Target ([string]$s.Tag) })
    $dLinks.Controls.Add($ll)
}
function Add-Plain([string]$text) {
    $l = New-Object System.Windows.Forms.Label; $l.AutoSize = $true; $l.Text = $text; $l.Margin = New-Object System.Windows.Forms.Padding(0, (S 2), 0, (S 2))
    $dLinks.Controls.Add($l)
}
function Show-Details {
    $was = $script:Filling; $script:Filling = $true
    $dDocs.Items.Clear(); $dAdv.Items.Clear(); $dLinks.Controls.Clear(); $dNotes.Clear()
    $a = Selected-App
    if (-not $a) {
        $dDocsHead.Text = 'Documents required'; $dAdvHead.Text = 'Asked for in the advert (tick when prepared)'; $dAdvRead.Enabled = $false; $dNotes.Text = 'Select an application to see its documents and notes here.'
        $script:Filling = $was; return
    }
    foreach ($d in (Get-Docs $a)) { [void]$dDocs.Items.Add($d.Name, $d.Done) }
    $dDocsHead.Text = "Documents required for $($a.prof)  ($(Docs-Text $a), tick when ready)"
    $adv = @(Get-AdvDocs $a)
    foreach ($d in $adv) { [void]$dAdv.Items.Add($d.Name, $d.Done) }
    $dAdvHead.Text = if ($adv.Count) { "Asked for in the advert  ($(@($adv | Where-Object { $_.Done }).Count)/$($adv.Count) prepared)" } else { 'Asked for in the advert' }
    if (-not $adv.Count) { [void]$dAdv.Items.Add($(if (Is-Url $a.link) { 'Not read yet. Press the button below.' } else { 'Add the advert link (double-click the row) to read it.' })) }
    $dAdvRead.Enabled = (Is-Url $a.link)
    if ($a.email) { if (Is-Email $a.email) { Add-LinkLabel 'Email' $a.email.Trim() } else { Add-Plain "Email: $($a.email)" } }
    foreach ($pair in @(@('Advert', $a.link), @('Position', $a.pos), @('Institution', $a.inst), @('University', $a.uni))) {
        if (Is-Url $pair[1]) { Add-LinkLabel $pair[0] $pair[1].Trim() }
    }
    if ($a.applyVia) { Add-Plain "How to apply: $($a.applyVia)" }
    Add-Plain ("Application email: " + $(if ($a.appSent) { "sent $($a.appSent)" } else { 'not sent yet' }))
    foreach ($n in 1, 2) { $f = Get-FU $a $n; if ($f) { Add-Plain ("Follow-up ${n}: " + (FU-Text $f)) } }
    $parts = @()
    foreach ($p in @(@('Position', $a.posNotes), @('Documents', $a.docsNotes), @('Application email', $a.appNotes), @('Follow-up 1', $a.fu1Notes), @('Follow-up 2', $a.fu2Notes), @('General', $a.notes))) {
        if ($p[1]) { $parts += ("[" + $p[0] + "]`r`n" + ($p[1] -replace "`r?`n", "`r`n")) }
    }
    $dNotes.Text = if ($parts.Count) { $parts -join "`r`n`r`n" } else { 'No notes yet. Double-click the row to add notes to any section.' }
    $script:Filling = $was
}

# ---------- tray ----------
$tray = New-Object System.Windows.Forms.NotifyIcon
$tray.Icon = $IconPlain; $tray.Text = 'PhD Tracker'; $tray.Visible = $true
$menu = New-Object System.Windows.Forms.ContextMenuStrip
$miOpen = $menu.Items.Add('Open PhD Tracker')
$miRing = $menu.Items.Add('Play the ring')
[void]$menu.Items.Add('-')
$miExit = $menu.Items.Add('Exit')
$tray.ContextMenuStrip = $menu

function Show-Main {
    $Main.Show(); if ($Main.WindowState -eq 'Minimized') { $Main.WindowState = 'Normal' }
    $Main.Activate(); Refresh-All
}
function Update-Tray {
    $r = @(Get-Ringing)
    if ($r.Count) { $tray.Icon = $IconBadge; $tray.Text = "PhD Tracker: $($r.Count) follow-up(s) due" }
    else { $tray.Icon = $IconPlain; $tray.Text = 'PhD Tracker: nothing due' }
}
function In-Hours {
    $h = (Get-Date).Hour; $from = [int]$script:Settings.ringFrom; $to = [int]$script:Settings.ringTo
    if ($from -le $to) { $h -ge $from -and $h -lt $to } else { $h -ge $from -or $h -lt $to }
}
function Check-Due([bool]$force) {
    $r = @(Get-Ringing)
    Update-Tray
    if ($r.Count -eq 0 -or -not (In-Hours)) { return }
    $last = [long]$script:Settings.lastRing
    if (-not $force -and ([datetime]::Now.Ticks - $last) -lt [TimeSpan]::FromHours(2).Ticks) { return }
    Play-Ring
    $lines = @($r | Select-Object -First 4 | ForEach-Object { "Follow-up $($_.N) to $($_.App.prof): $($_.State.ToLower())" })
    if ($r.Count -gt 4) { $lines += "and $($r.Count - 4) more" }
    $tray.BalloonTipTitle = 'PhD follow-up emails due'
    $tray.BalloonTipText = ($lines -join "`n") + "`nClick to open, then mark them sent."
    $tray.BalloonTipIcon = 'Warning'
    $tray.ShowBalloonTip(15000)
    $script:Settings.lastRing = [datetime]::Now.Ticks; Save-Settings
}

# ---------- actions ----------
function Do-Add {
    $n = Edit-App $null
    if ($n) {
        $max = 0; foreach ($x in $script:Apps) { $k = OrderKey $x; if ($k -ne [int]::MaxValue -and $k -gt $max) { $max = $k } }
        $n.order = [string]($max + 1)
        [void]$script:Apps.Add($n); Save-Apps; Refresh-All $n.id
    }
}
function Do-Edit {
    $a = Selected-App; if (-not $a) { return }
    $n = Edit-App $a
    if ($n) { $i = $script:Apps.IndexOf($a); $script:Apps[$i] = $n; Save-Apps; Refresh-All $n.id }
}
function Do-Delete {
    $a = Selected-App; if (-not $a) { return }
    $who = if ($a.prof) { $a.prof } else { $a.uni }
    $ans = [System.Windows.Forms.MessageBox]::Show("Delete the application to $who entirely?`n`nThe previous save stays in applications.json.bak until your next change.", 'PhD Tracker', 'YesNo', 'Warning')
    if ($ans -eq 'Yes') { $script:Apps.Remove($a); Renumber; Save-Apps; Refresh-All }
}
function Mark-Sent([int]$k) {
    $a = Selected-App
    if (-not $a) { [void][System.Windows.Forms.MessageBox]::Show('Select an application in the list first.', 'PhD Tracker'); return }
    $a.("fu{0}Sent" -f $k) = [datetime]::Today.ToString('yyyy-MM-dd')
    Save-Apps; Refresh-All $a.id
}
# moves the selected application one place (or to the top / bottom) among the rows on screen
function Move-App([string]$how) {
    $a = Selected-App; if (-not $a) { return }
    $visible = @(foreach ($row in $grid.Rows) { Find-App ([string]$row.Tag) })
    $i = [array]::IndexOf($visible, $a)
    if ($how -eq 'up' -and $i -gt 0) { $b = $visible[$i - 1]; $t = $a.order; $a.order = $b.order; $b.order = $t }
    elseif ($how -eq 'down' -and $i -ge 0 -and $i -lt $visible.Count - 1) { $b = $visible[$i + 1]; $t = $a.order; $a.order = $b.order; $b.order = $t }
    elseif ($how -eq 'top') { $a.order = '0' }
    elseif ($how -eq 'bottom') { $a.order = [string]([int]::MaxValue - 1) }
    else { return }
    Renumber; Save-Apps; Refresh-All $a.id
}
function Deadline-Key($a) {
    if (-not $a.deadline) { return '2|' }
    $today = [datetime]::Today.ToString('yyyy-MM-dd')
    if ($a.deadline -ge $today) { return '0|' + $a.deadline }
    '1|' + (99999999 - [int]($a.deadline -replace '-', ''))
}
function Arrange([string]$by, [string]$selectId) {
    $key = switch ($by) {
        'Status'         { { '{0}|{1}' -f [array]::IndexOf($StatusSortOrder, $_.status), (Deadline-Key $_) } }
        'Next follow-up' { { $f = @((Get-FU $_ 1), (Get-FU $_ 2)) | Where-Object { $_ -and $_.State -ne 'Sent' -and $_.State -ne 'Closed' } | Select-Object -First 1; if ($f) { $f.Due.ToString('yyyy-MM-dd') } else { '9999' } } }
        'University'     { { $_.uni } }
        default          { { Deadline-Key $_ } }
    }
    $sorted = @($script:Apps | Sort-Object $key)
    $i = 1; foreach ($a in $sorted) { $a.order = [string]$i; $i++ }
    Save-Apps; Refresh-All $selectId
}

# right-click menu on the list
$rowMenu = New-Object System.Windows.Forms.ContextMenuStrip
$rmEdit = $rowMenu.Items.Add('Edit')
$rmUp = $rowMenu.Items.Add("$ArrowUp Move up")
$rmDown = $rowMenu.Items.Add("$ArrowDn Move down")
$rmTop = $rowMenu.Items.Add('Move to top')
$rmBottom = $rowMenu.Items.Add('Move to bottom')
[void]$rowMenu.Items.Add('-')
$rmS1 = $rowMenu.Items.Add('Mark follow-up 1 sent')
$rmS2 = $rowMenu.Items.Add('Mark follow-up 2 sent')
$rmStatus = New-Object System.Windows.Forms.ToolStripMenuItem('Set status')
foreach ($st in $Statuses) {
    $it = $rmStatus.DropDownItems.Add($st); $it.BackColor = $StatusColor[$st]; $it.Tag = $st
    $it.Add_Click({ param($sender, $e) $a = Selected-App; if ($a) { $a.status = [string]$sender.Tag; Save-Apps; Refresh-All $a.id } })
}
[void]$rowMenu.Items.Add($rmStatus)
[void]$rowMenu.Items.Add('-')
$rmDel = $rowMenu.Items.Add('Delete this application')
$rmDel.ForeColor = $DueRed
$rowMenu.Add_Opening({ param($sender, $e) if (-not (Selected-App)) { $e.Cancel = $true } })
$grid.ContextMenuStrip = $rowMenu
$rmEdit.Add_Click({ Do-Edit })
$rmUp.Add_Click({ Move-App 'up' })
$rmDown.Add_Click({ Move-App 'down' })
$rmTop.Add_Click({ Move-App 'top' })
$rmBottom.Add_Click({ Move-App 'bottom' })
$rmS1.Add_Click({ Mark-Sent 1 })
$rmS2.Add_Click({ Mark-Sent 2 })
$rmDel.Add_Click({ Do-Delete })

# a single click on an email or link opens it; a double click edits the row
$script:Pending = $null
$clickTimer = New-Object System.Windows.Forms.Timer; $clickTimer.Interval = [System.Windows.Forms.SystemInformation]::DoubleClickTime
$clickTimer.Add_Tick({
    $clickTimer.Stop(); $p = $script:Pending; $script:Pending = $null
    if (-not $p) { return }
    if ($p.kind -eq 'docs') { if ($p.row -lt $grid.Rows.Count) { Show-DocPopup $p.row } }
    elseif ($p.kind -eq 'status') { if ($p.row -lt $grid.Rows.Count) { Show-StatusPopup $p.row } }
    else { Open-Target $p.value }
})
$grid.Add_CellClick({
    param($sender, $e)
    if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) { return }
    if ($e.ColumnIndex -eq $ColDocs) { $script:Pending = @{ kind = 'docs'; row = $e.RowIndex }; $clickTimer.Stop(); $clickTimer.Start(); return }
    if ($e.ColumnIndex -eq $ColStatus) { $script:Pending = @{ kind = 'status'; row = $e.RowIndex }; $clickTimer.Stop(); $clickTimer.Start(); return }
    $v = [string]$grid.Rows[$e.RowIndex].Cells[$e.ColumnIndex].Value
    if ((Is-Url $v) -or (Is-Email $v)) { $script:Pending = @{ kind = 'open'; value = $v }; $clickTimer.Stop(); $clickTimer.Start() }
})
$grid.Add_CellDoubleClick({ param($sender, $e) $clickTimer.Stop(); $script:Pending = $null; $docPop.Close(); if ($e.RowIndex -ge 0) { Do-Edit } })

# documents column: a box with a dropdown arrow; clicking it shows the full list, where items can be ticked
$grid.Add_CellPainting({
    param($sender, $e)
    if (($e.ColumnIndex -ne $ColDocs -and $e.ColumnIndex -ne $ColStatus) -or $e.RowIndex -lt 0) { return }
    $e.Paint($e.CellBounds, [System.Windows.Forms.DataGridViewPaintParts]::All)
    $bw = [Math]::Min((S 18), [int]($e.CellBounds.Width / 2))
    $r = New-Object System.Drawing.Rectangle(($e.CellBounds.Right - $bw - 3), ($e.CellBounds.Top + 3), $bw, ($e.CellBounds.Height - 6))
    [System.Windows.Forms.ControlPaint]::DrawComboButton($e.Graphics, $r, [System.Windows.Forms.ButtonState]::Normal)
    $e.Handled = $true
})
$docPop = New-Object System.Windows.Forms.ToolStripDropDown; $docPop.Padding = New-Object System.Windows.Forms.Padding(1); $docPop.AutoClose = $true
$popList = New-Object System.Windows.Forms.CheckedListBox; $popList.CheckOnClick = $true; $popList.BorderStyle = 'None'; $popList.IntegralHeight = $false; $popList.Font = $Font
$popPanel = New-Object System.Windows.Forms.Panel
$popAdd = New-Object System.Windows.Forms.Button; $popAdd.Dock = 'Bottom'; $popAdd.Height = (S 34); $popAdd.Text = '+   Add a document for this application'
$popAdd.BackColor = (RGB 0 188 212); $popAdd.ForeColor = 'White'; $popAdd.FlatStyle = 'Flat'; $popAdd.Font = $Bold
$popLang = New-Object System.Windows.Forms.Button; $popLang.Dock = 'Bottom'; $popLang.Height = (S 34); $popLang.Text = '+   Language test for this application (IELTS, TOEFL...)'
$popLang.BackColor = (RGB 255 140 0); $popLang.ForeColor = 'White'; $popLang.FlatStyle = 'Flat'; $popLang.Font = $Bold
$popList.Dock = 'Fill'
$popPanel.Controls.Add($popList); $popPanel.Controls.Add($popLang); $popPanel.Controls.Add($popAdd)
$popHost = New-Object System.Windows.Forms.ToolStripControlHost($popPanel); $popHost.Margin = New-Object System.Windows.Forms.Padding(0); $popHost.Padding = New-Object System.Windows.Forms.Padding(0); $popHost.AutoSize = $false
[void]$docPop.Items.Add($popHost)
# status column: the same arrow box, opening a list of statuses
$statusPop = New-Object System.Windows.Forms.ContextMenuStrip
foreach ($st in $Statuses) {
    $it = $statusPop.Items.Add($st); $it.BackColor = $StatusColor[$st]; $it.Tag = $st
    $it.Add_Click({ param($sender, $e) $a = $script:StatusApp; if ($a -and $a.status -ne [string]$sender.Tag) { $a.status = [string]$sender.Tag; Save-Apps; Refresh-All $a.id } })
}
$script:StatusApp = $null
function Show-StatusPopup([int]$rowIndex) {
    $a = Find-App ([string]$grid.Rows[$rowIndex].Tag); if (-not $a) { return }
    $script:StatusApp = $a
    foreach ($it in $statusPop.Items) { $it.Font = if ($it.Tag -eq $a.status) { $Bold } else { $Font } }
    $rect = $grid.GetCellDisplayRectangle($ColStatus, $rowIndex, $false)
    $statusPop.Show($grid, (New-Object System.Drawing.Point($rect.Left, $rect.Bottom)))
}
$script:PopApp = $null
function Ask-Text([string]$title, [string]$prompt, [string]$start = '', [string]$okText = 'Add') {
    $d = New-Object System.Windows.Forms.Form; $d.Text = $title; $d.Font = $Font; $d.Icon = $IconPlain
    $d.FormBorderStyle = 'FixedDialog'; $d.MaximizeBox = $false; $d.MinimizeBox = $false; $d.StartPosition = 'CenterParent'
    $d.ClientSize = New-Object System.Drawing.Size((S 420), (S 130))
    $l = New-Object System.Windows.Forms.Label; $l.Text = $prompt; $l.AutoSize = $true; $l.Location = New-Object System.Drawing.Point((S 12), (S 12))
    $tb = New-Object System.Windows.Forms.TextBox; $tb.Location = New-Object System.Drawing.Point((S 12), (S 40)); $tb.Width = (S 396); $tb.Text = $start
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = $okText; $ok.DialogResult = 'OK'; $ok.AutoSize = $true; $ok.Location = New-Object System.Drawing.Point((S 240), (S 82))
    $no = New-Object System.Windows.Forms.Button; $no.Text = 'Cancel'; $no.DialogResult = 'Cancel'; $no.AutoSize = $true; $no.Location = New-Object System.Drawing.Point((S 326), (S 82))
    $d.Controls.AddRange(@($l, $tb, $ok, $no)); $d.AcceptButton = $ok; $d.CancelButton = $no
    $r = $d.ShowDialog($Main); $txt = $tb.Text.Trim(); $d.Dispose()
    if ($r -eq 'OK' -and $txt) { return ($txt -replace '[\r\n|]', ' ') }
    $null
}
function Show-DocPopup([int]$rowIndex) {
    $a = Find-App ([string]$grid.Rows[$rowIndex].Tag); if (-not $a) { return }
    $script:Filling = $true
    $popList.Items.Clear()
    $docs = @(Get-Docs $a)
    foreach ($d in $docs) { [void]$popList.Items.Add($d.Name, $d.Done) }
    $script:PopApp = $a; $script:PopRow = $rowIndex; $script:PopEmpty = (-not $docs.Count)
    if ($script:PopEmpty) { [void]$popList.Items.Add('No documents listed yet. Press + below to add one.') }
    $script:Filling = $false
    $rect = $grid.GetCellDisplayRectangle($ColDocs, $rowIndex, $false)
    $w = [Math]::Max($rect.Width, (S 300))
    $h = [Math]::Min((S 340), $popList.ItemHeight * [Math]::Max(1, $popList.Items.Count) + (S 8)) + $popAdd.Height + $popLang.Height
    $popHost.Size = New-Object System.Drawing.Size($w, $h); $popPanel.Size = $popHost.Size
    $x = [Math]::Max(0, $rect.Right - $w)
    $docPop.Show($grid, (New-Object System.Drawing.Point($x, $rect.Bottom)))
}
$popAdd.Add_Click({
    $a = $script:PopApp; $row = $script:PopRow; $docPop.Close()
    if (-not $a) { return }
    $name = Ask-Text 'Add a document' "Document needed for $($a.prof):"
    if (-not $name) { return }
    $lines = @(Get-Docs $a | ForEach-Object { $(if ($_.Done) { '1' } else { '0' }) + '|' + $_.Name }) + @('0|' + $name)
    $a.docs = ($lines -join "`n"); Save-Apps
    foreach ($r in $grid.Rows) { if ($r.Tag -eq $a.id) { $r.Cells[$ColDocs].Value = (Docs-Text $a) } }
    if ((Selected-App) -eq $a) { Show-Details }
    if ($row -lt $grid.Rows.Count) { Show-DocPopup $row }
})
$popLang.Add_Click({
    $a = $script:PopApp; $row = $script:PopRow; $docPop.Close()
    if (-not $a) { return }
    $docs = @(Get-Docs $a)
    $test = Ask-Text 'Language test' "Which test does this application ask for? (for example IELTS, TOEFL, or IELTS / TOEFL)" (Lang-Current @($docs | ForEach-Object { $_.Name })) 'Save'
    if (-not $test) { return }
    $done = @{}; foreach ($d in $docs) { $done[$d.Name] = $d.Done }
    $lines = foreach ($n in (Set-LangTest @($docs | ForEach-Object { $_.Name }) $test)) { $on = $done[$n]; if (-not $on -and $n -match '^Language certificate') { $on = [bool]($docs | Where-Object { $_.Name -match '^(?i)language certificate' -and $_.Done }) }; $(if ($on) { '1' } else { '0' }) + '|' + $n }
    $a.docs = (@($lines) -join "`n"); Save-Apps
    foreach ($r in $grid.Rows) { if ($r.Tag -eq $a.id) { $r.Cells[$ColDocs].Value = (Docs-Text $a) } }
    if ((Selected-App) -eq $a) { Show-Details }
    if ($row -lt $grid.Rows.Count) { Show-DocPopup $row }
})
$popList.Add_ItemCheck({
    param($sender, $e)
    if ($script:Filling) { return }
    if (-not $script:PopApp -or $script:PopEmpty) { $e.NewValue = $e.CurrentValue; return }
    $a = $script:PopApp
    $lines = for ($i = 0; $i -lt $popList.Items.Count; $i++) {
        $on = if ($i -eq $e.Index) { $e.NewValue -eq 'Checked' } else { $popList.GetItemChecked($i) }
        $(if ($on) { '1' } else { '0' }) + '|' + [string]$popList.Items[$i]
    }
    $a.docs = (@($lines) -join "`n"); Save-Apps
    foreach ($row in $grid.Rows) { if ($row.Tag -eq $a.id) { $row.Cells[$ColDocs].Value = (Docs-Text $a) } }
    if ((Selected-App) -eq $a) { Show-Details }
})
$grid.Add_CellMouseDown({
    param($sender, $e)
    if ($e.Button -eq 'Right' -and $e.RowIndex -ge 0) {
        $grid.ClearSelection()
        $grid.CurrentCell = $grid.Rows[$e.RowIndex].Cells[[Math]::Max(0, $e.ColumnIndex)]
        $grid.Rows[$e.RowIndex].Selected = $true
    }
})
$grid.Add_CellMouseEnter({
    param($sender, $e)
    $hand = $false
    if ($e.RowIndex -ge 0 -and $e.ColumnIndex -ge 0) { $v = [string]$grid.Rows[$e.RowIndex].Cells[$e.ColumnIndex].Value; $hand = (Is-Url $v) -or (Is-Email $v) -or ($e.ColumnIndex -eq $ColDocs) -or ($e.ColumnIndex -eq $ColStatus) }
    $grid.Cursor = if ($hand) { [System.Windows.Forms.Cursors]::Hand } else { [System.Windows.Forms.Cursors]::Default }
})
$grid.Add_SelectionChanged({ if (-not $script:Filling) { Show-Details } })
$grid.Add_KeyDown({
    param($sender, $e)
    if ($e.Alt -and $e.KeyCode -eq 'Up') { Move-App 'up'; $e.Handled = $true; $e.SuppressKeyPress = $true }
    elseif ($e.Alt -and $e.KeyCode -eq 'Down') { Move-App 'down'; $e.Handled = $true; $e.SuppressKeyPress = $true }
    elseif ($e.KeyCode -eq 'Delete') { Do-Delete; $e.Handled = $true }
    elseif ($e.KeyCode -eq 'Enter') { Do-Edit; $e.Handled = $true; $e.SuppressKeyPress = $true }
})

# ticking a document in the pane under the list saves it straight away
$dAdv.Add_ItemCheck({
    param($sender, $e)
    if ($script:Filling) { return }
    $a = Selected-App
    if (-not $a -or -not (Get-AdvDocs $a).Count) { $e.NewValue = $e.CurrentValue; return }
    $lines = for ($i = 0; $i -lt $dAdv.Items.Count; $i++) {
        $on = if ($i -eq $e.Index) { $e.NewValue -eq 'Checked' } else { $dAdv.GetItemChecked($i) }
        $(if ($on) { '1' } else { '0' }) + '|' + [string]$dAdv.Items[$i]
    }
    $a.advDocs = (@($lines) -join "`n"); Save-Apps
    $adv = @(Get-AdvDocs $a)
    $dAdvHead.Text = "Asked for in the advert  ($(@($adv | Where-Object { $_.Done }).Count)/$($adv.Count) prepared)"
})
$dAdvRead.Add_Click({
    $a = Selected-App; if (-not $a -or -not (Is-Url $a.link)) { return }
    $dAdvHead.Text = 'Reading the advert, this needs internet for a few seconds...'
    $Main.Cursor = [System.Windows.Forms.Cursors]::WaitCursor; [System.Windows.Forms.Application]::DoEvents()
    try { $info = Read-Advert $a.link.Trim() }
    catch { $Main.Cursor = [System.Windows.Forms.Cursors]::Default; Show-Details; $dAdvHead.Text = "Could not open the advert: $($_.Exception.Message)"; return }
    $Main.Cursor = [System.Windows.Forms.Cursors]::Default
    if (-not $info.Contains('docs') -or -not @($info.docs).Count) { Show-Details; $dAdvHead.Text = 'No document list could be read from this advert.'; return }
    $a.advDocs = Merge-AdvDocs $a @($info.docs); Save-Apps
    Show-Details
})
$dDocs.Add_ItemCheck({
    param($sender, $e)
    if ($script:Filling) { return }
    $a = Selected-App; if (-not $a) { return }
    $lines = for ($i = 0; $i -lt $dDocs.Items.Count; $i++) {
        $on = if ($i -eq $e.Index) { $e.NewValue -eq 'Checked' } else { $dDocs.GetItemChecked($i) }
        $(if ($on) { '1' } else { '0' }) + '|' + [string]$dDocs.Items[$i]
    }
    $a.docs = (@($lines) -join "`n"); Save-Apps
    $txt = Docs-Text $a
    $dDocsHead.Text = "Documents required for $($a.prof)  ($txt, tick when ready)"
    if ($grid.SelectedRows.Count) { $grid.SelectedRows[0].Cells[$ColDocs].Value = $txt }
})

$bAdd.Add_Click({ Do-Add })
$bSortStatus.Add_Click({ $a = Selected-App; Arrange 'Status' $(if ($a) { $a.id } else { '' }) })
$bSortDeadline.Add_Click({ $a = Selected-App; Arrange 'Deadline' $(if ($a) { $a.id } else { '' }) })
$bEdit.Add_Click({ Do-Edit })
$bUp.Add_Click({ Move-App 'up' })
$bDown.Add_Click({ Move-App 'down' })
$bS1.Add_Click({ Mark-Sent 1 })
$bS2.Add_Click({ Mark-Sent 2 })
$bDel.Add_Click({ Do-Delete })
$arrange.Add_SelectedIndexChanged({
    if ($arrange.SelectedIndex -le 0) { return }
    $by = ([string]$arrange.SelectedItem) -replace ' \(.*$', ''
    $arrange.SelectedIndex = 0
    Arrange $by
})
$search.Add_TextChanged({ Refresh-All })
$filter.Add_SelectedIndexChanged({ Refresh-All })
$nFrom.Add_ValueChanged({ $script:Settings.ringFrom = [int]$nFrom.Value; Save-Settings })
$nTo.Add_ValueChanged({ $script:Settings.ringTo = [int]$nTo.Value; Save-Settings })
$bTest.Add_Click({ Play-Ring })
$chkStart.Add_CheckedChanged({
    try { if ($chkStart.Checked) { Make-Shortcut $StartupLnk ' /min' } else { Remove-Item $StartupLnk -ErrorAction SilentlyContinue } }
    catch { [void][System.Windows.Forms.MessageBox]::Show("Could not change the startup setting: $($_.Exception.Message)", 'PhD Tracker') }
})
$bDesk.Add_Click({
    try { Make-Shortcut $DesktopLnk ''; [void][System.Windows.Forms.MessageBox]::Show('A "PhD Tracker" shortcut is now on your desktop.', 'PhD Tracker') }
    catch { [void][System.Windows.Forms.MessageBox]::Show("Could not create the shortcut: $($_.Exception.Message)", 'PhD Tracker') }
})
$bFolder.Add_Click({ Start-Process explorer.exe $Root })
$bDocs.Add_Click({
    if ($split.Panel2Collapsed) {
        $split.Panel2Collapsed = $false
        try { $split.SplitterDistance = [Math]::Max((S 150), $split.Height - (S 270)) } catch {}
        $bDocs.Text = 'Hide documents required'
        if (-not (Selected-App) -and $grid.Rows.Count) { Select-Id ([string]$grid.Rows[0].Tag) }
        Show-Details
    } else { $split.Panel2Collapsed = $true; $bDocs.Text = 'Show documents required' }
})
$bCsv.Add_Click({
    $dlg = New-Object System.Windows.Forms.SaveFileDialog; $dlg.Filter = 'CSV file (*.csv)|*.csv'; $dlg.FileName = 'phd-applications.csv'
    if ($dlg.ShowDialog($Main) -eq 'OK') {
        $rows = foreach ($a in @($script:Apps | Sort-Object @{ e = { OrderKey $_ } })) {
            $f1 = Get-FU $a 1; $f2 = Get-FU $a 2
            [pscustomobject][ordered]@{
                Order = $a.order; Professor = $a.prof; Email = $a.email; Position = $a.pos; 'Advert link' = $a.link; University = $a.uni; Institution = $a.inst; Country = $a.country
                'Program type' = $a.type; Deadline = $a.deadline; Status = $a.status; 'Application sent' = $a.appSent
                'Follow-up 1 due' = $(if ($f1) { $f1.Due.ToString('yyyy-MM-dd') }); 'Follow-up 1 sent' = $a.fu1Sent
                'Follow-up 2 due' = $(if ($f2) { $f2.Due.ToString('yyyy-MM-dd') }); 'Follow-up 2 sent' = $a.fu2Sent
                'Documents ready' = (Docs-Text $a); 'Documents still needed' = ((@(Get-Docs $a) | Where-Object { -not $_.Done } | ForEach-Object { $_.Name }) -join '; ')
                'Position notes' = $a.posNotes; 'Document notes' = $a.docsNotes; 'Application notes' = $a.appNotes
                'Follow-up 1 notes' = $a.fu1Notes; 'Follow-up 2 notes' = $a.fu2Notes; 'General notes' = $a.notes
            }
        }
        @($rows) | Export-Csv -Path $dlg.FileName -NoTypeInformation -Encoding UTF8
    }
})

$tray.Add_MouseClick({ param($sender, $e) if ($e.Button -eq 'Left') { Show-Main } })
$tray.Add_BalloonTipClicked({ Show-Main; $filter.SelectedItem = 'Follow-ups due' })
$miOpen.Add_Click({ Show-Main })
$miRing.Add_Click({ Play-Ring })
$script:Exiting = $false
$miExit.Add_Click({ $script:Exiting = $true; $tray.Visible = $false; $Main.Close(); $script:Ctx.ExitThread() })
$Main.Add_FormClosing({
    param($sender, $e)
    if (-not $script:Exiting -and $e.CloseReason -eq 'UserClosing') {
        $e.Cancel = $true; $Main.Hide()
        if (-not $script:Settings.trayHint) {
            $tray.BalloonTipTitle = 'PhD Tracker is still running'
            $tray.BalloonTipText = 'It stays in the tray so reminders can ring. Right-click the icon and choose Exit to close it fully.'
            $tray.BalloonTipIcon = 'Info'; $tray.ShowBalloonTip(8000)
            $script:Settings.trayHint = $true; Save-Settings
        }
    }
})
$Main.Add_Shown({
    & $placeLegend
    Apply-GridLayout
})

# column widths and row height: the default fills the window; once the user drags a column or a row,
# those sizes are kept (settings.json) until "Reset column widths and row height" is chosen
$script:LayoutReady = $false
function Apply-GridLayout {
    $script:LayoutReady = $false
    $grid.AutoSizeColumnsMode = 'Fill'; $grid.PerformLayout()
    $w = @($grid.Columns | ForEach-Object { $_.Width })
    $saved = @(([string]$script:Settings.colWidths) -split ',' | Where-Object { $_ -match '^\d+$' } | ForEach-Object { [int]$_ })
    if ($saved.Count -eq $grid.Columns.Count) { $w = $saved }
    $grid.AutoSizeColumnsMode = 'None'
    for ($n = 0; $n -lt $grid.Columns.Count; $n++) { $grid.Columns[$n].Width = [Math]::Max($grid.Columns[$n].MinimumWidth, $w[$n]) }
    $rh = [int]$script:Settings.rowHeight; if ($rh -lt (S 20)) { $rh = (S 30) }
    $grid.RowTemplate.Height = $rh
    foreach ($r in $grid.Rows) { $r.Height = $rh }
    $script:LayoutReady = $true
}
$grid.Add_ColumnWidthChanged({
    if (-not $script:LayoutReady) { return }
    $script:Settings.colWidths = (@($grid.Columns | ForEach-Object { $_.Width }) -join ','); Save-Settings
})
$grid.Add_RowHeightChanged({
    param($sender, $e)
    if (-not $script:LayoutReady -or $script:Filling) { return }
    $script:LayoutReady = $false
    $rh = $e.Row.Height; $grid.RowTemplate.Height = $rh
    foreach ($r in $grid.Rows) { if ($r.Height -ne $rh) { $r.Height = $rh } }
    $script:Settings.rowHeight = $rh; Save-Settings
    $script:LayoutReady = $true
})
$headMenu = New-Object System.Windows.Forms.ContextMenuStrip
$hmReset = $headMenu.Items.Add('Reset column widths and row height')
$hmReset.Add_Click({ $script:Settings.colWidths = ''; $script:Settings.rowHeight = 0; Save-Settings; Apply-GridLayout })
$grid.Add_ColumnHeaderMouseClick({
    param($sender, $e)
    if ($e.Button -eq 'Right') { $headMenu.Show($grid, $grid.PointToClient([System.Windows.Forms.Cursor]::Position)) }
})

# blinking: rows with a follow-up due flash red, deadlines in the next 2 days flash violet
$script:Blink = $false
$blinkTimer = New-Object System.Windows.Forms.Timer; $blinkTimer.Interval = 700
$blinkTimer.Add_Tick({
    if (-not $Main.Visible -or $Main.WindowState -eq 'Minimized') { return }
    $script:Blink = -not $script:Blink
    foreach ($i in @($script:BlinkRows.Keys)) {
        if ($i -ge $grid.Rows.Count) { continue }
        $r = $grid.Rows[$i]
        $r.DefaultCellStyle.BackColor = if ($script:Blink) { $script:BlinkRows[$i] } else { $StatusColor[[string]$r.Cells[13].Value] }
    }
    foreach ($i in @($script:BlinkDl.Keys)) {
        if ($i -ge $grid.Rows.Count) { continue }
        $grid.Rows[$i].Cells[9].Style.BackColor = if ($script:Blink) { $script:BlinkDl[$i] } else { [System.Drawing.Color]::Empty }
    }
})
$blinkTimer.Start()

$script:Day = [datetime]::Today
$timer = New-Object System.Windows.Forms.Timer; $timer.Interval = 60000
$timer.Add_Tick({
    if ([datetime]::Today -ne $script:Day) { $script:Day = [datetime]::Today; if ($Main.Visible) { Refresh-All } }
    Check-Due $false
})
$timer.Start()

$first = New-Object System.Windows.Forms.Timer; $first.Interval = 4000
$first.Add_Tick({ $first.Stop(); Check-Due $false })
$first.Start()

$script:Filling = $false
Refresh-All
$script:Ctx = New-Object System.Windows.Forms.ApplicationContext
if (-not $Minimized) { $Main.Show() }
[System.Windows.Forms.Application]::Run($script:Ctx)

$timer.Stop(); $tray.Visible = $false; $tray.Dispose()
$script:Mutex.ReleaseMutex()
