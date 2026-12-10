<# :
@echo off
setlocal
set "CSFV_SELF=%~f0"
set "CSFV_COUNT=0"
:collect
if "%~1"=="" goto run
set /a "CSFV_COUNT+=1"
set "CSFV_FILE_%CSFV_COUNT%=%~1"
shift
goto collect
:run
powershell -NoLogo -NoProfile -ExecutionPolicy Bypass -Command "Invoke-Expression ([System.IO.File]::ReadAllText($env:CSFV_SELF, [System.Text.Encoding]::UTF8))"
if errorlevel 1 pause
exit /b
#>

# ---------------------------------------------------------------------------
#  Create Slides from Video v2.4
#
#  Drag one or more videos onto this file. The few lines above only collect
#  the dragged files and start PowerShell; everything below is PowerShell.
#
#  These are the starting values. All of them can be changed in the black
#  window every time, so there is no need to edit this file.
# ---------------------------------------------------------------------------

$SECONDS_PER_FRAME = 3        # how many seconds every picture shows
$SPLIT_INTO_FILES  = 1        # 1 = one file, 2 or more = split into that many files
$ANIMATE_PICTURES  = $false   # $true = the pictures come in moving

# ---------------------------------------------------------------------------

$ErrorActionPreference = 'Stop'
$inv = [Globalization.CultureInfo]::InvariantCulture
$version = 'v2.4'
$outFps  = 25     # the slides are repeated at a normal 25 frames a second (see Convert-Video)

$here        = Split-Path -Parent $env:CSFV_SELF
$ffmpegLocal = Join-Path $here 'ffmpeg.exe'
$ffmpeg      = $null

# Where the newest FFmpeg for Windows is published (the same build this folder comes with).
$updVersionUrl = 'https://www.gyan.dev/ffmpeg/builds/release-version'
$updZipUrl     = 'https://www.gyan.dev/ffmpeg/builds/ffmpeg-release-essentials.zip'
$updShaUrl     = 'https://www.gyan.dev/ffmpeg/builds/ffmpeg-release-essentials.zip.sha256'

# The dragged files
$files = @()
$fileCount = 0
[void][int]::TryParse("$env:CSFV_COUNT", [ref]$fileCount)
for ($i = 1; $i -le $fileCount; $i++) {
    $value = [Environment]::GetEnvironmentVariable("CSFV_FILE_$i")
    if ($value) { $files += $value }
}

# Optional, for running without the menu:  set CSFV_OPTS=split=3,anim=1,spf=2,name=abc,yes=1,nopause=1
$auto = @{}
if ($env:CSFV_OPTS) {
    foreach ($pair in $env:CSFV_OPTS.Split(',')) {
        $kv = $pair.Split('=', 2)
        if ($kv.Count -eq 2) { $auto[$kv[0].Trim()] = $kv[1].Trim() }
    }
}

function N([double]$v) { $v.ToString('0.######', $inv) }

function Set-Color([string]$color) { try { [Console]::ForegroundColor = $color } catch { } }

function Wait-Key {
    if ($auto['nopause']) { return }
    Write-Host 'Press any key to continue . . .'
    try { [void][Console]::ReadKey($true) } catch { }
}

function Stop-Script([int]$code) {
    try { [Console]::ResetColor() } catch { }
    exit $code
}

function Test-EscPressed {
    try {
        while ([Console]::KeyAvailable) {
            if ([Console]::ReadKey($true).Key -eq 'Escape') { return $true }
        }
    } catch { }
    return $false
}

function Format-Time([double]$seconds) {
    $t = [TimeSpan]::FromSeconds([Math]::Round($seconds))
    return ('{0:00}:{1:00}:{2:00}' -f [Math]::Floor($t.TotalHours), $t.Minutes, $t.Seconds)
}

# ---------------------------------------------------------------------------
#  FFmpeg: finding it, asking it about a video, and the automatic update
# ---------------------------------------------------------------------------

function Resolve-FFmpeg {
    # Use the ffmpeg.exe next to this file, so the videos can be in any folder.
    # If it's missing, fall back to an ffmpeg that's installed on the computer.
    if (Test-Path -LiteralPath $ffmpegLocal) { return $ffmpegLocal }
    $installed = Get-Command ffmpeg -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($installed) { return $installed.Source }
    return $null
}

function Invoke-FFmpegText([string[]]$arguments) {
    # Runs ffmpeg quietly and returns everything it reports.
    $psi = New-Object Diagnostics.ProcessStartInfo
    $psi.FileName = $ffmpeg
    $psi.Arguments = (($arguments | ForEach-Object { if ($_ -match '\s') { '"' + $_ + '"' } else { $_ } }) -join ' ')
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardError = $true
    $psi.StandardErrorEncoding = [Text.Encoding]::UTF8
    $process = [Diagnostics.Process]::Start($psi)
    $text = $process.StandardError.ReadToEnd()
    $process.WaitForExit()
    return $text
}

function Get-MediaInfo([string]$path) {
    # Length and picture size, as ffmpeg itself reports them.
    $info = @{ Duration = 0.0; Width = 0; Height = 0 }
    if (-not $ffmpeg) { return $info }
    try {
        $text = Invoke-FFmpegText @('-hide_banner', '-nostdin', '-i', $path)
        if ($text -match 'Duration:\s*(\d+):(\d\d):(\d\d(?:\.\d+)?)') {
            $info.Duration = [int]$Matches[1] * 3600 + [int]$Matches[2] * 60 + [double]::Parse($Matches[3], $inv)
        }
        $video = [regex]::Match($text, 'Stream #[^\r\n]*Video:[^\r\n]*?[ ,](\d{2,5})x(\d{2,5})[ ,\[\r\n]')
        if ($video.Success) {
            $info.Width = [int]$video.Groups[1].Value
            $info.Height = [int]$video.Groups[2].Value
            # A phone video filmed upright is stored sideways; ffmpeg turns it, so the size turns too.
            $turn = [regex]::Match($text, 'rotation of (-?[\d.]+) degrees')
            if ($turn.Success -and ([Math]::Abs([Math]::Round([double]::Parse($turn.Groups[1].Value, $inv))) % 180) -eq 90) {
                $info.Width = [int]$video.Groups[2].Value
                $info.Height = [int]$video.Groups[1].Value
            }
        }
    } catch { }
    return $info
}

function Get-FFmpegVersion([string]$exe) {
    if (-not $exe) { return $null }
    try {
        $first = (& $exe -version | Select-Object -First 1)
        if ("$first" -match 'ffmpeg version (\d+(?:\.\d+)*)') { return $Matches[1] }
    } catch { }
    return $null
}

function ConvertTo-Version([string]$text) {
    $parts = @($text.Split('.'))
    while ($parts.Count -lt 2) { $parts += '0' }
    return [version](($parts | Select-Object -First 4) -join '.')
}

function Start-UpdateCheck {
    # Asks for the newest version number in the background, so the menu never waits for it.
    if ($auto['noupdate']) { return $null }
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $client = New-Object Net.WebClient
        return $client.DownloadStringTaskAsync($updVersionUrl)
    } catch { return $null }
}

function Get-File([string]$url, [string]$dest) {
    # Downloads $url to $dest with a progress line. Returns $false if Esc was pressed.
    $req = [Net.HttpWebRequest]::Create($url)
    $req.Timeout = 15000
    $req.ReadWriteTimeout = 20000
    $req.UserAgent = 'CreateSlidesfromVideo'
    $resp = $req.GetResponse()
    try {
        $total = $resp.ContentLength
        $in = $resp.GetResponseStream()
        $out = [IO.File]::Create($dest)
        try {
            $buf = New-Object byte[] 131072
            $done = 0L
            $shown = -1
            while ($true) {
                $n = $in.Read($buf, 0, $buf.Length)
                if ($n -le 0) { break }
                $out.Write($buf, 0, $n)
                $done += $n
                $mb = [int]($done / 1MB)
                if ($mb -ne $shown) {
                    $shown = $mb
                    if ($total -gt 0) {
                        Write-Host -NoNewline ("`r    {0,3}%   {1} of {2} MB   " -f [int](100 * $done / $total), $mb, [int]($total / 1MB))
                    } else {
                        Write-Host -NoNewline ("`r    {0} MB   " -f $mb)
                    }
                }
                if (Test-EscPressed) { return $false }
            }
        } finally { $out.Close(); $in.Close() }
    } finally { $resp.Close(); Write-Host '' }
    return $true
}

function Update-FFmpeg($task) {
    # Any problem at all (no internet, an internet filter, a blocked download, a damaged file)
    # simply leaves the ffmpeg that is already here in place.
    if (-not $task) { return }
    $tmp = Join-Path ([IO.Path]::GetTempPath()) 'CreateSlidesfromVideo-ffmpeg-update'
    $started = $false
    try {
        $patience = 1500
        if ($auto['updatewait']) { $patience = [int]$auto['updatewait'] }
        if (-not $task.Wait($patience)) { return }
        $remote = "$($task.Result)".Trim()
        if ($remote -notmatch '^\d+(\.\d+){0,3}$') { return }
        $haveLocal = Test-Path -LiteralPath $ffmpegLocal
        $local = $null
        if ($haveLocal) {
            $local = Get-FFmpegVersion $ffmpegLocal
            if (-not $local) { return }      # an ffmpeg we cannot read the version of: leave it alone
            if ((ConvertTo-Version $remote) -le (ConvertTo-Version $local)) { return }
        }

        $started = $true
        Set-Color Yellow
        if ($haveLocal) { Write-Host "A newer ffmpeg is available: $remote (this folder has $local)." }
        else            { Write-Host "ffmpeg.exe is missing in this folder. Getting ffmpeg $remote." }
        Write-Host 'Downloading it now. This happens only once for every new version. Press Esc to skip.'

        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Recurse -Force }
        [void](New-Item -ItemType Directory -Path $tmp)
        $zip = Join-Path $tmp 'ffmpeg.zip'
        if (-not (Get-File $updZipUrl $zip)) { Write-Host 'Skipped.'; Write-Host ''; return }

        $wanted = ((New-Object Net.WebClient).DownloadString($updShaUrl)).Trim().ToLower()
        $actual = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLower()
        if ($wanted -notmatch '^[0-9a-f]{64}$' -or $wanted -ne $actual) { throw 'The downloaded file is not the original one.' }

        # ffmpeg.exe always; ffprobe.exe and ffplay.exe only if this folder already has them.
        $names = @('ffmpeg.exe')
        foreach ($extra in @('ffprobe.exe', 'ffplay.exe')) {
            if (Test-Path -LiteralPath (Join-Path $here $extra)) { $names += $extra }
        }
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $archive = [IO.Compression.ZipFile]::OpenRead($zip)
        try {
            foreach ($entry in $archive.Entries) {
                if ($entry.FullName -match '/bin/[^/]+\.exe$' -and $names -contains $entry.Name) {
                    [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, (Join-Path $tmp $entry.Name), $true)
                }
            }
        } finally { $archive.Dispose() }

        # The new one must really run on this computer before it replaces the old one.
        $newVersion = Get-FFmpegVersion (Join-Path $tmp 'ffmpeg.exe')
        if (-not $newVersion) { throw 'The new ffmpeg does not run on this computer.' }

        $moved = @()
        try {
            foreach ($name in $names) {
                $new = Join-Path $tmp $name
                if (-not (Test-Path -LiteralPath $new)) { continue }
                $target = Join-Path $here $name
                $old = "$target.old"
                if (Test-Path -LiteralPath $old) { Remove-Item -LiteralPath $old -Force }
                if (Test-Path -LiteralPath $target) { Move-Item -LiteralPath $target -Destination $old }
                $moved += $name
                Copy-Item -LiteralPath $new -Destination $target
            }
        } catch {
            foreach ($name in $moved) {       # put the old files back
                $target = Join-Path $here $name
                if (Test-Path -LiteralPath "$target.old") {
                    if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Force }
                    Move-Item -LiteralPath "$target.old" -Destination $target
                }
            }
            throw
        }
        foreach ($name in $names) {
            $old = (Join-Path $here $name) + '.old'
            if (Test-Path -LiteralPath $old) { Remove-Item -LiteralPath $old -Force -ErrorAction SilentlyContinue }
        }
        try {   # keep the note about ffmpeg in this folder true
            $about = Join-Path $here 'About ffmpeg.txt'
            if (Test-Path -LiteralPath $about) {
                $note = [IO.File]::ReadAllText($about)
                [IO.File]::WriteAllText($about, ($note -replace 'version \d+(\.\d+)*', "version $newVersion"))
            }
        } catch { }
        Set-Color Green
        Write-Host "ffmpeg was updated to $newVersion."
        Write-Host ''
    } catch {
        if ($started) {
            Set-Color Yellow
            Write-Host 'ffmpeg could not be updated. Continuing with the one that is here.'
            Write-Host ''
        }
    } finally {
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

# ---------------------------------------------------------------------------
#  [3] Typing the new file name (Hebrew letters go right to left)
# ---------------------------------------------------------------------------

function Read-FileName([string]$current) {
    # The black window cannot show Hebrew letters being typed correctly, so the name
    # is typed in a small window of its own, where right-to-left works properly.
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [Windows.Forms.Application]::EnableVisualStyles()

    $form = New-Object Windows.Forms.Form
    $form.Text = 'נאמען פונעם נייעם פייל'
    $form.Font = New-Object Drawing.Font('Segoe UI', 12)
    $form.RightToLeft = [Windows.Forms.RightToLeft]::Yes
    $form.RightToLeftLayout = $true
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.TopMost = $true
    $form.ClientSize = New-Object Drawing.Size(540, 190)

    $label = New-Object Windows.Forms.Label
    $label.Text = 'שרייב דא דעם נאמען פאר דעם נייעם פייל:'
    $label.SetBounds(20, 18, 500, 30)

    $box = New-Object Windows.Forms.TextBox
    $box.Text = $current
    $box.SetBounds(20, 56, 500, 34)

    $ok = New-Object Windows.Forms.Button
    $ok.Text = 'OK'
    $ok.DialogResult = [Windows.Forms.DialogResult]::OK
    $ok.SetBounds(20, 124, 130, 42)

    $cancel = New-Object Windows.Forms.Button
    $cancel.Text = 'Cancel'
    $cancel.DialogResult = [Windows.Forms.DialogResult]::Cancel
    $cancel.SetBounds(165, 124, 130, 42)

    $form.Controls.AddRange(@($label, $box, $ok, $cancel))
    $form.AcceptButton = $ok
    $form.CancelButton = $cancel
    $form.Add_Shown({
        $form.Activate()
        $box.Focus()
        $box.SelectAll()
        try {   # switch the keyboard to Hebrew letters for this window, if they are installed
            foreach ($lang in [Windows.Forms.InputLanguage]::InstalledInputLanguages) {
                if (@('he', 'yi') -contains $lang.Culture.TwoLetterISOLanguageName) { [Windows.Forms.InputLanguage]::CurrentInputLanguage = $lang; break }
            }
        } catch { }
    }.GetNewClosure())

    if ($auto['dialogshot']) { return $form }     # only for checking how the window looks
    $result = $form.ShowDialog()
    $text = $box.Text
    $form.Dispose()
    if ($result -ne [Windows.Forms.DialogResult]::OK) { return $null }
    return $text
}

function ConvertTo-SafeName([string]$text, [string]$extension) {
    if (-not $text) { return '' }
    $clean = $text
    foreach ($ch in [IO.Path]::GetInvalidFileNameChars()) { $clean = $clean.Replace([string]$ch, '') }
    # marks that only steer the direction of text are not part of a name
    $clean = $clean -replace '[‎‏‪-‮⁦-⁩]', ''
    $clean = $clean.Trim().TrimEnd('.').Trim()
    if ($extension -and $clean.ToLower().EndsWith($extension.ToLower())) {
        $clean = $clean.Substring(0, $clean.Length - $extension.Length).TrimEnd('.').Trim()
    }
    return $clean
}

# ---------------------------------------------------------------------------
#  [2] The pictures come in moving
# ---------------------------------------------------------------------------
#  Two copies of the slide show run together: the normal one, and one that is
#  a moment ahead. During the last moment of every picture, the copy that is
#  ahead (which already shows the next picture) is animated in on top of the
#  current picture. So the entrance starts a little BEFORE the picture's time,
#  and the new picture has fully arrived exactly on its time.

function Get-AnimFrames([double]$spf) {
    # how many frames an entrance takes: 0.8 seconds, less when the pictures change quickly
    return [int][Math]::Max(4, [Math]::Round([Math]::Min(0.8, $spf * 0.4) * $outFps))
}

function Build-AnimGraph([double]$spf, [int]$width, [int]$height, [string]$setDar) {
    $S  = N $spf
    $dF = Get-AnimFrames $spf
    $D  = N ($dF / $outFps)
    $ar = $width / $height
    if ($auto['seed']) { [void](Get-Random -SetSeed ([int]$auto['seed'])) }

    # Registers:  ld(0) how far the entrance is, 0..1     ld(1) which entrance
    #             ld(2) smooth   ld(3) bounce   ld(4) overshoot   ld(5) elastic   ld(6) wiggle
    $smooth = 'ld(2)'; $bounce = 'ld(3)'; $over = 'ld(4)'; $elastic = 'ld(5)'; $wig = 'ld(6)'

    # Moving entrances:  ox / oy = where the picture is, in screen widths / heights.
    # Growing entrances: z = its size (1 = full), ax / ay = the point it grows from.
    $moves = @()
    foreach ($e in @($smooth, $bounce, $over)) {
        $moves += @{ ox = "-(1-$e)" }                         # from the left
        $moves += @{ ox = "(1-$e)" }                          # from the right
        $moves += @{ oy = "-(1-$e)" }                         # from the top
        $moves += @{ oy = "(1-$e)" }                          # from the bottom
    }
    $moves += @{ ox = "-(1-$smooth)"; oy = "-(1-$smooth)" }   # from the four corners
    $moves += @{ ox = "(1-$smooth)";  oy = "-(1-$smooth)" }
    $moves += @{ ox = "-(1-$smooth)"; oy = "(1-$smooth)" }
    $moves += @{ ox = "(1-$smooth)";  oy = "(1-$smooth)" }
    $moves += @{ oy = "-(1-$smooth)"; ox = "0.06*$wig" }      # wiggling in
    $moves += @{ oy = "(1-$smooth)";  ox = "0.06*$wig" }
    $moves += @{ ox = "-(1-$smooth)"; oy = "0.08*$wig" }
    $moves += @{ ox = "(1-$smooth)";  oy = "0.08*$wig" }
    $moves += @{ z = $smooth;  ax = '0.5'; ay = '0.5' }       # growing from the middle
    $moves += @{ z = $over;    ax = '0.5'; ay = '0.5' }
    $moves += @{ z = $elastic; ax = '0.5'; ay = '0.5' }
    $moves += @{ z = $smooth;  ax = '0';   ay = '0' }         # growing from a corner
    $moves += @{ z = $smooth;  ax = '1';   ay = '1' }

    # Revealing entrances: a shape that spreads over the screen. Each one is a "field"
    # from 0 (uncovered first) to 1 (uncovered last).  x = ld(2), y = ld(3), both 0..1.
    $x = 'ld(2)'; $y = 'ld(3)'
    $rc = N ([Math]::Sqrt(0.25 * $ar * $ar + 0.25))
    $rk = N ([Math]::Sqrt($ar * $ar + 1))
    $a  = N $ar
    $fields = @(
        @{ f = $x },                                                             # wipes
        @{ f = "1-$x" },
        @{ f = $y },
        @{ f = "1-$y" },
        @{ f = "($x+$y)/2" },                                                    # slanted wipes
        @{ f = "(1-$x+$y)/2" },
        @{ f = "($x+1-$y)/2" },
        @{ f = "(2-$x-$y)/2" },
        @{ f = "hypot(($x-0.5)*$a,$y-0.5)/$rc" },                                # a bubble from the middle
        @{ f = "1-hypot(($x-0.5)*$a,$y-0.5)/$rc" },                              # a closing ring
        @{ f = "hypot($x*$a,1-$y)/$rk" },                                        # a bubble from a corner
        @{ f = "abs($x-0.5)*2" },                                                # doors opening
        @{ f = "abs($y-0.5)*2" },
        @{ f = "(abs($x-0.5)+abs($y-0.5))" },                                    # a diamond
        @{ f = "mod($y*7,1)"; g = 3 },                                           # blinds
        @{ f = "mod($x*10,1)"; g = 3 },
        @{ f = "mod(atan2($x-0.5,0.5-$y)/(2*PI)+1,1)"; g = 10 },                 # a clock hand
        @{ f = "(mod($x*8,1)+mod(floor($x*8)+floor($y*4.5),2))/2"; g = 5 },      # a checkerboard
        @{ f = "mod(abs(sin(floor(X/2)*12.9898+floor(Y/2)*78.233)*43758.5453),1)"; g = 3 },   # dissolving
        @{ f = '0'; g = 0 },                                                     # a soft fade
        @{ f = "hypot(mod($x*$a*3,1)-0.5,mod($y*3,1)-0.5)/0.7072"; g = 3 },      # many bubbles
        @{ f = "clip(0.8*$x+0.1+0.1*sin($y*18),0,1)" }                           # a wavy wipe
    )

    # A different order every time. The entrances are shuffled, and the show walks through
    # all of them with a step that changes every round, so every entrance comes once before
    # any of them comes back, and never in the same order.
    $fields = @($fields | Sort-Object { Get-Random })
    $moves  = @($moves  | Sort-Object { Get-Random })
    $nm = $fields.Count
    $nt = $nm + $moves.Count                 # 47, a prime number: every step visits them all
    $b  = Get-Random -Minimum 0 -Maximum $nt
    $g0 = Get-Random -Minimum 0 -Maximum ($nt - 1)
    $g  = Get-Random -Minimum 1 -Maximum ($nt - 1)

    $inWindow = "lt(mod(t+$D,$S),$D)"
    function Pre([string]$t) {
        "st(9,floor(($t+$D)/$S));st(0,mod($t+$D,$S)/$D);st(1,mod((1+mod(floor(ld(9)/$nt)*$g+$g0,$($nt - 1)))*ld(9)+$b,$nt));"
    }
    $ease = 'st(2,1-pow(1-ld(0),3));' +
            'st(3,if(lt(ld(0),0.363636),7.5625*ld(0)*ld(0),if(lt(ld(0),0.727273),7.5625*pow(ld(0)-0.545455,2)+0.75,if(lt(ld(0),0.909091),7.5625*pow(ld(0)-0.818182,2)+0.9375,7.5625*pow(ld(0)-0.954545,2)+0.984375))));' +
            'st(4,1+2.70158*pow(ld(0)-1,3)+1.70158*pow(ld(0)-1,2));' +
            'st(5,pow(2,-10*ld(0))*sin((ld(0)*10-0.75)*2.0944)+1);' +
            'st(6,sin(ld(0)*PI*6)*(1-ld(0)));'

    $sumOx = '0'; $sumOy = '0'; $sumAx = '0'; $sumAy = '0'; $sumZ = '0'
    for ($i = 0; $i -lt $moves.Count; $i++) {
        $k = $nm + $i
        $m = $moves[$i]
        if ($m.ox) { $sumOx += "+eq(ld(1),$k)*($($m.ox))" }
        if ($m.oy) { $sumOy += "+eq(ld(1),$k)*($($m.oy))" }
        if ($m.z) {
            $sumZ  += "+eq(ld(1),$k)*(($($m.z))-1)"
            $sumAx += "+eq(ld(1),$k)*$($m.ax)"
            $sumAy += "+eq(ld(1),$k)*$($m.ay)"
        }
    }
    $preT = (Pre 't') + $ease
    $zoom = "st(7,if($inWindow,max(0.02,1+$sumZ),1));"
    $scaleW = "${preT}${zoom}max(2,2*round(iw*ld(7)/2))"
    $scaleH = "${preT}${zoom}max(2,2*round(ih*ld(7)/2))"
    $posX   = "${preT}(W-w)*($sumAx)+W*($sumOx)"
    $posY   = "${preT}(H-h)*($sumAy)+H*($sumOy)"

    $chain = '1'
    for ($i = $nm - 1; $i -ge 0; $i--) {
        $fd = $fields[$i]
        $gain = 6
        if ($fd.ContainsKey('g')) { $gain = $fd.g }
        if ($gain -eq 0) { $expr = 'ld(0)' } else { $expr = "ld(0)*$($gain + 1)-$gain*($($fd.f))" }
        $chain = "if(eq(ld(1),$i),$expr,$chain)"
    }
    $mask = (Pre 'T') + "st(2,X/W);st(3,Y/H);255*clip(if(gte(ld(1),$nm),1,$chain),0,1)"

    # the spreading shapes are drawn small and enlarged, which is fast and gives them a soft edge.
    # (No colour range is named for them: naming one made ffmpeg convert the whole video to it.)
    $mw = 160
    $mh = [int][Math]::Max(2, 2 * [Math]::Round($mw * $height / $width / 2))

    # Only the frames of an entrance go through the animation. The frames in between, where
    # the picture just stands, are passed on as they are, and the two are put back in order
    # at the end. (settb here and -r on the command line keep the file at exactly $outFps pictures a second.)
    # That is most of the frames, so it saves most of the work.
    $pick = "select='$inWindow'"
    return "[0:v]format=yuv420p,fps=1/$S,fps=$outFps,split=5[s0][b1][b2][c0][m0];" +
           "[s0]select='not($inWindow)'[still];" +
           "[b1]$pick[b1w];[b2]$pick[b2w];" +
           "[c0]trim=start_frame=$dF,setpts=PTS-STARTPTS,$pick,scale=w='$scaleW':h='$scaleH':eval=frame[c];" +
           "[b1w][c]overlay=x='$posX':y='$posY':eval=frame[o];" +
           "[m0]$pick,scale=${mw}:${mh}:flags=neighbor,format=gray,geq=lum='$mask',mergeplanes=0x000000:yuv444p," +
           "scale=${width}:${height}:flags=bilinear,format=yuv420p[m];" +
           "[b2w][o][m]maskedmerge[moving];" +
           "[still][moving]interleave,settb=1/$outFps$setDar"
}

# ---------------------------------------------------------------------------
#  Making the slides of one video
# ---------------------------------------------------------------------------

function Convert-Video([string]$path, [hashtable]$choice) {
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        Set-Color Red
        Write-Host "[ERROR] File `"$path`" not found."
        Write-Host ''
        return $false
    }
    $item = Get-Item -LiteralPath $path
    Set-Color Cyan
    Write-Host "[PROCESSING] `"$($item.Name)`""
    Write-Host ''

    $spf   = $choice.Spf
    $split = $choice.Split
    $anim  = $choice.Anim

    # The slides video keeps the original format, except MPEG/DVD/TV files (they can't hold one picture
    # every few seconds), which are saved as MP4.
    $outExt = $item.Extension
    $isMpeg = @('.mpg', '.mpeg', '.vob', '.ts', '.m2ts', '.mts') -contains $item.Extension.ToLower()
    if ($isMpeg) { $outExt = '.mp4' }

    # DVD (MPEG-2) videos say 4:3 or 16:9 in their headers, and it can change: a DVD often starts with a few
    # 4:3 frames before a 16:9 film. ffmpeg keeps the first one for the whole video, which squeezes the picture.
    # So read the headers of the first 30 seconds and use the last one (2 = 4:3, 3 = 16:9, 4 = 2.21:1).
    $setDar = ''
    if ($isMpeg) {
        try {
            $headers = Invoke-FFmpegText @('-hide_banner', '-nostdin', '-t', '30', '-i', $path, '-map', '0:v:0', '-c', 'copy', '-bsf:v', 'trace_headers', '-f', 'null', '-')
            if ($headers.Contains('profile_and_level_indication')) {
                $found = [regex]::Matches($headers, 'aspect_ratio_information[^=\r\n]*=\s*(\d+)')
                if ($found.Count -gt 0) {
                    switch ($found[$found.Count - 1].Groups[1].Value) {
                        '2' { $setDar = ',setdar=4/3' }
                        '3' { $setDar = ',setdar=16/9' }
                        '4' { $setDar = ',setdar=221/100' }
                    }
                }
            }
        } catch { }
    }

    $info = Get-MediaInfo $path
    if ($split -gt 1 -and $info.Duration -le 0) {
        Set-Color Yellow
        Write-Host 'The length of this video could not be read, so it will not be split.'
        Set-Color Cyan
        $split = 1
    }
    if ($anim -and ($info.Width -le 0 -or $info.Height -le 0)) {
        Set-Color Yellow
        Write-Host 'The picture size of this video could not be read, so the pictures will come in without moving.'
        Set-Color Cyan
        $anim = $false
    }
    if ($anim -and ($spf * $outFps) -lt ((Get-AnimFrames $spf) + 3)) {
        Set-Color Yellow
        Write-Host 'The pictures change too quickly to come in moving, so they will come in without moving.'
        Set-Color Cyan
        $anim = $false
    }

    $base = $item.BaseName + '_slide'
    if ($choice.Name) { $base = $choice.Name }

    $parts = @()
    if ($split -gt 1) {
        # Every file starts exactly on a picture change, and is cut out of the video together
        # with its sound, so every file has the sound that belongs to its own pictures.
        $partLen = [Math]::Max(1, [Math]::Round(($info.Duration / $split) / $spf)) * $spf
        $count = [int][Math]::Min($split, [Math]::Ceiling(($info.Duration - 0.05) / $partLen))
        $digits = "$count".Length
        for ($i = 0; $i -lt $count; $i++) {
            $part = @{ Start = $i * $partLen; Length = 0.0 }
            if ($i -lt $count - 1) { $part.Length = $partLen }
            $part.File = Join-Path $item.DirectoryName ('{0}_{1}{2}' -f $base, ($i + 1).ToString("D$digits"), $outExt)
            $parts += $part
        }
    } else {
        $parts += @{ Start = 0.0; Length = 0.0; File = (Join-Path $item.DirectoryName ($base + $outExt)) }
    }
    foreach ($part in $parts) {
        if ($part.File -eq $item.FullName) {
            Set-Color Red
            Write-Host '[ERROR] The new file cannot have the same name as the video itself. Choose another name.'
            Write-Host ''
            return $false
        }
    }

    $graph = $null
    if ($anim) { $graph = Build-AnimGraph $spf $info.Width $info.Height $setDar }

    # Keep one frame every $spf seconds (the fps filter works it out from the video's own timing),
    # then repeat it at a normal 25 frames a second. With only one frame every few seconds, Windows Media Player
    # skips the first slides and shows nothing for about 6 seconds. The repeats cost almost nothing in size.
    # Each slide starts with a keyframe and there are no B-frames, so the first slide shows at 0 and you can jump to any slide.
    $framesPerSlide = [int][Math]::Max(1, [Math]::Round($outFps * $spf))
    $index = 0
    foreach ($part in $parts) {
        $index++
        if ($parts.Count -gt 1) { Write-Host "    File $index of $($parts.Count): `"$(Split-Path -Leaf $part.File)`"" }

        # Jumping into the middle of an MPEG/DVD file lands inside a piece of sound, and ffmpeg reports
        # a few harmless sound errors about that piece. They would only worry people, so they are not shown.
        $logLevel = 'error'
        if ($isMpeg -and $part.Start -gt 0) { $logLevel = 'fatal' }
        $ffArgs = @('-hide_banner', '-loglevel', $logLevel, '-stats')
        if ($auto['yes']) { $ffArgs += '-y' }
        if ($part.Start -gt 0)  { $ffArgs += @('-ss', (N $part.Start)) }
        if ($part.Length -gt 0) { $ffArgs += @('-t', (N $part.Length)) }
        $ffArgs += @('-i', $item.FullName)
        if ($anim) {
            $ffArgs += @('-filter_complex', $graph, '-r', "$outFps")
            if ($part.Length -gt 0) { $ffArgs += @('-t', (N $part.Length)) }
        } else {
            $ffArgs += @('-vf', "fps=1/$(N $spf),fps=$outFps$setDar")
        }
        # Nearly every frame is a copy of the one before, so the quick preset costs no quality here.
        # crf 21 with it gives about the same picture quality and file size as ffmpeg's defaults, in less time.
        $ffArgs += @('-preset', 'veryfast', '-crf', '21')
        $ffArgs += @('-bf', '0', '-g', "$framesPerSlide", '-force_key_frames', "expr:gte(t,n_forced*$(N $spf))", $part.File)

        & $ffmpeg @ffArgs | Out-Host
        if ($LASTEXITCODE -ne 0) {
            Set-Color Red
            Write-Host "[ERROR] Failed to create slides for `"$($item.Name)`"."
            Write-Host ''
            return $false
        }
    }

    Set-Color Green
    if ($parts.Count -gt 1) {
        Write-Host "[SUCCESS] `"$($item.Name)`" - saved as $($parts.Count) files, `"$(Split-Path -Leaf $parts[0].File)`" to `"$(Split-Path -Leaf $parts[$parts.Count - 1].File)`""
    } else {
        Write-Host "[SUCCESS] `"$($item.Name)`" - saved as `"$(Split-Path -Leaf $parts[0].File)`""
    }
    Write-Host ''
    return $true
}

# ---------------------------------------------------------------------------
#  Start
# ---------------------------------------------------------------------------

try { $Host.UI.RawUI.WindowTitle = "Create Slides from Video $version" } catch { }

try {
    $ffmpeg = Resolve-FFmpeg
    $updateTask = Start-UpdateCheck

    # If no files provided as arguments
    if ($files.Count -eq 0) {
        Set-Color Yellow
        Write-Host 'ERROR: No video file specified.'
        Write-Host ''
        Write-Host 'Drag and drop one or more video files onto this file.'
        Write-Host ''
        Wait-Key
        Stop-Script 1
    }

    $choice = @{ Spf = [double]$SECONDS_PER_FRAME; Split = [int]$SPLIT_INTO_FILES; Anim = [bool]$ANIMATE_PICTURES; Name = '' }
    if ($choice.Spf -lt 0.2) { $choice.Spf = 3.0 }
    if ($choice.Split -lt 1) { $choice.Split = 1 }

    $one = $null
    $oneExt = ''
    $oneInfo = @{ Duration = 0.0 }
    if ($files.Count -eq 1 -and (Test-Path -LiteralPath $files[0] -PathType Leaf)) {
        $one = Get-Item -LiteralPath $files[0]
        $oneExt = $one.Extension
        if (@('.mpg', '.mpeg', '.vob', '.ts', '.m2ts', '.mts') -contains $oneExt.ToLower()) { $oneExt = '.mp4' }
        $oneInfo = Get-MediaInfo $one.FullName
    }

    if ($auto.Count -gt 0) {
        if ($auto['split']) { $choice.Split = [int]$auto['split'] }
        if ($auto['anim'])  { $choice.Anim = ($auto['anim'] -eq '1') }
        if ($auto['spf'])   { $choice.Spf = [double]::Parse($auto['spf'], $inv) }
        if ($auto['name'] -and $one) { $choice.Name = ConvertTo-SafeName $auto['name'] $oneExt }
    } else {
        $message = ''
        while ($true) {
            Clear-Host
            Set-Color Cyan
            Write-Host '========================================================='
            Write-Host "    Create Slides from Video $version"
            Write-Host '========================================================='
            Write-Host ''
            if ($one) {
                Write-Host "    Video:  $($one.Name)"
                if ($oneInfo.Duration -gt 0) { Write-Host "    Length: $(Format-Time $oneInfo.Duration)" }
            } else {
                Write-Host "    Videos: $($files.Count) files"
            }
            Write-Host ''
            if ($choice.Split -gt 1) {
                $each = ''
                if ($oneInfo.Duration -gt 0) { $each = "  (about $(Format-Time ($oneInfo.Duration / $choice.Split)) each)" }
                Write-Host "    [1]  Split into several files ......  $($choice.Split) files$each"
            } else {
                Write-Host '    [1]  Split into several files ......  No, one file'
            }
            if ($choice.Anim) { Write-Host '    [2]  Pictures come in moving .......  YES, every picture in a different way' }
            else              { Write-Host '    [2]  Pictures come in moving .......  No' }
            if (-not $one)        { Write-Host '    [3]  Name of the new file ..........  the name of each video + _slide' }
            elseif ($choice.Name) { Write-Host "    [3]  Name of the new file ..........  $($choice.Name)$oneExt" }
            else                  { Write-Host "    [3]  Name of the new file ..........  $($one.BaseName)_slide$oneExt" }
            Write-Host "    [4]  Seconds for every picture .....  $(N $choice.Spf)"
            Write-Host ''
            Write-Host '    Press ENTER to start,  or 1 / 2 / 3 / 4 to change something.   (Esc = close)'
            if ($message) {
                Write-Host ''
                Set-Color Yellow
                Write-Host "    $message"
                Set-Color Cyan
            }
            $message = ''

            $key = [Console]::ReadKey($true)
            if ($key.Key -eq 'Enter') { break }
            if ($key.Key -eq 'Escape') { Stop-Script 0 }

            switch ($key.KeyChar) {
                '1' {
                    Write-Host ''
                    $answer = "$(Read-Host '    Into how many files? (1 = do not split)')".Trim()
                    $count = 0
                    if ([int]::TryParse($answer, [ref]$count) -and $count -ge 1 -and $count -le 99) { $choice.Split = $count }
                    elseif ($answer) { $message = 'Please type a number from 1 to 99.' }
                }
                '2' { $choice.Anim = -not $choice.Anim }
                '3' {
                    if (-not $one) { $message = 'A new name can be given only when one video is dragged.' }
                    else {
                        $shown = $choice.Name
                        if (-not $shown) { $shown = $one.BaseName + '_slide' }
                        $typed = Read-FileName $shown
                        if ($null -ne $typed) { $choice.Name = ConvertTo-SafeName $typed $oneExt }
                    }
                }
                '4' {
                    Write-Host ''
                    $answer = "$(Read-Host '    Seconds for every picture (for example 3, 2, 1.5 or 1)')".Trim()
                    $value = 0.0
                    if ([double]::TryParse($answer.Replace(',', '.'), [Globalization.NumberStyles]::Float, $inv, [ref]$value) -and $value -ge 0.2 -and $value -le 3600) {
                        $choice.Spf = [Math]::Round($value, 3)
                    } elseif ($answer) { $message = 'Please type a number of seconds, for example 3 or 1.5.' }
                }
            }
        }
    }

    try { if ($auto.Count -eq 0) { Clear-Host } } catch { }
    Update-FFmpeg $updateTask
    $ffmpeg = Resolve-FFmpeg
    if (-not $ffmpeg) {
        Set-Color Red
        Write-Host 'ERROR: ffmpeg.exe was not found.'
        Write-Host 'Keep ffmpeg.exe in the same folder as this file.'
        Write-Host ''
        Wait-Key
        Stop-Script 1
    }

    Set-Color Cyan
    Write-Host '========================================================='
    Write-Host "    Create Slides from Video $version"
    Write-Host "    Each frame shows for $(N $choice.Spf) seconds"
    if ($choice.Split -gt 1) { Write-Host "    Each video is split into $($choice.Split) files" }
    if ($choice.Anim)        { Write-Host '    The pictures come in moving' }
    Write-Host '========================================================='
    Write-Host ''

    # Process each file provided as argument
    $success = 0
    foreach ($file in $files) {
        if (Convert-Video $file $choice) { $success++ }
    }

    Set-Color Green
    Write-Host ''
    Write-Host '========================================================='
    Write-Host '    PROCESSING COMPLETE'
    Write-Host "    Successfully processed $success of $($files.Count) files"
    Write-Host '========================================================='
    Write-Host ''
    Wait-Key
    Stop-Script 0
} catch {
    Set-Color Red
    Write-Host ''
    Write-Host "ERROR: $($_.Exception.Message)"
    Write-Host ''
    Wait-Key
    Stop-Script 1
}
