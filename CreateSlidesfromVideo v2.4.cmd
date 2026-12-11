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
    Stop-Estimate $sizeEstimate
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

function Format-Left([double]$seconds) {
    # the time that is left, in words: "about 12 minutes"
    if ($seconds -lt 50) { return 'less than a minute' }
    $minutes = [int][Math]::Round($seconds / 60)
    if ($minutes -le 1)  { return 'about 1 minute' }
    if ($minutes -lt 60) { return "about $minutes minutes" }
    $hours = [int][Math]::Floor($minutes / 60)
    $text = "about $hours hour"
    if ($hours -gt 1) { $text += 's' }
    if (($minutes % 60) -gt 0) { $text += " $($minutes % 60) min" }
    return $text
}

function Format-Size([double]$bytes) {
    $mb = $bytes / 1MB
    if ($mb -ge 1000) { return (($mb / 1024).ToString('0.0', $inv) + ' GB') }
    if ($mb -ge 100)  { return "$([Math]::Round($mb / 5) * 5) MB" }
    if ($mb -ge 10)   { return "$([Math]::Round($mb)) MB" }
    return ($mb.ToString('0.#', $inv) + ' MB')
}

function Join-Arguments([string[]]$arguments) {
    # One command line for Windows: quotes around every argument that has a space in it.
    return (($arguments | ForEach-Object {
        if ($_ -eq '' -or $_ -match '[\s"]') { '"' + (($_ -replace '(\\*)"', '$1$1\"') -replace '(\\+)$', '$1$1') + '"' } else { $_ }
    }) -join ' ')
}

# MPEG/DVD/TV files can't hold one picture every few seconds, so their slides are saved as MP4.
$mpegTypes = @('.mpg', '.mpeg', '.vob', '.ts', '.m2ts', '.mts')

# ---------------------------------------------------------------------------
#  FFmpeg: finding it, asking it about a video, and the automatic update
# ---------------------------------------------------------------------------

function Show-Name([string]$text) {
    # The black window writes every letter from left to right, so a Hebrew name comes out backwards.
    # This turns the Hebrew parts around, for the screen only, so the eye reads them the right way.
    # Numbers and English letters stay as they are, and a number next to Hebrew words stays on their side
    # ("part 1" in Hebrew letters still reads "part 1"). The real file names are never changed.
    $rtl = '[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC]'
    if ($text -notmatch $rtl) { return $text }
    if ($text -match '[\\/]') {      # a whole path: every folder name on its own
        return (([regex]::Split($text, '([\\/])') | ForEach-Object { if ($_.Length -gt 1) { Show-Name $_ } else { $_ } }) -join '')
    }
    $found = [regex]::Matches($text, "(?<R>$rtl\p{M}*)|(?<N>\d+(?:[.,:/]\d+)*)|(?<L>[\p{L}\p{M}]+)|(?<W>[\s\S])")
    $mirror = @{ '(' = ')'; ')' = '('; '[' = ']'; ']' = '['; '{' = '}'; '}' = '{'; '<' = '>'; '>' = '<' }
    $out = New-Object Text.StringBuilder
    $run = New-Object Collections.ArrayList
    $flush = {
        # leave the spaces and signs at both ends where they are, and turn around what is between them
        $first = 0
        $last = $run.Count - 1
        while ($first -le $last -and $run[$first].Kind -eq 'W') { $first++ }
        while ($last -ge $first -and $run[$last].Kind -eq 'W') { $last-- }
        $hebrew = $false
        for ($i = $first; $i -le $last; $i++) { if ($run[$i].Kind -eq 'R') { $hebrew = $true } }
        for ($i = 0; $i -lt $first; $i++) { [void]$out.Append($run[$i].Text) }
        if ($hebrew) {
            for ($i = $last; $i -ge $first; $i--) {
                $piece = $run[$i].Text
                if ($run[$i].Kind -eq 'W' -and $mirror.ContainsKey($piece)) { $piece = $mirror[$piece] }
                [void]$out.Append($piece)
            }
        } else {
            for ($i = $first; $i -le $last; $i++) { [void]$out.Append($run[$i].Text) }
        }
        for ($i = [Math]::Max($last + 1, $first); $i -lt $run.Count; $i++) { [void]$out.Append($run[$i].Text) }
        $run.Clear()
    }
    $before = ''
    foreach ($m in $found) {
        $kind = 'W'
        if ($m.Groups['R'].Success) { $kind = 'R' } elseif ($m.Groups['N'].Success) { $kind = 'N' } elseif ($m.Groups['L'].Success) { $kind = 'L' }
        if ($kind -eq 'N' -and $before -eq 'L') { $kind = 'L' }      # a number stuck to an English word belongs to it
        if ($kind -eq 'L') { & $flush; [void]$out.Append($m.Value) }
        else { [void]$run.Add(@{ Kind = $kind; Text = $m.Value }) }
        $before = $kind
    }
    & $flush
    return $out.ToString()
}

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
    $psi.Arguments = Join-Arguments $arguments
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

$mediaInfoKept = @{}
function Get-MediaInfoOnce([string]$path) {
    # The same answer for the same video, without asking ffmpeg again.
    if (-not $ffmpeg) { return (Get-MediaInfo $path) }
    if (-not $mediaInfoKept.ContainsKey($path)) { $mediaInfoKept[$path] = Get-MediaInfo $path }
    return $mediaInfoKept[$path]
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

    # Moving entrances: ox / oy are screen widths / heights, z is picture size.
    $moves = @()
    foreach ($axis in @('left', 'right', 'top', 'bottom')) {
        switch ($axis) {
            'left'   { $moves += @{ ox = "-(1-$smooth)" } }
            'right'  { $moves += @{ ox = "(1-$smooth)" } }
            'top'    { $moves += @{ oy = "-(1-$smooth)" } }
            'bottom' { $moves += @{ oy = "(1-$smooth)" } }
        }
    }

    # Quiet corner slides and short gliding diagonal moves.
    $moves += @{ ox = "-(1-$smooth)"; oy = "-(1-$smooth)" }
    $moves += @{ ox = "(1-$smooth)";  oy = "-(1-$smooth)" }
    $moves += @{ ox = "-(1-$smooth)"; oy = "(1-$smooth)" }
    $moves += @{ ox = "(1-$smooth)";  oy = "(1-$smooth)" }
    $moves += @{ ox = "-0.25*(1-$smooth)" }
    $moves += @{ ox = "0.25*(1-$smooth)" }
    $moves += @{ oy = "-0.25*(1-$smooth)" }
    $moves += @{ oy = "0.25*(1-$smooth)" }

    # Soft growth, always from the same size and without overshoot or rebound.
    $moves += @{ z = $smooth; ax = '0.5'; ay = '0.5' }
    $moves += @{ z = $smooth; ax = '0'; ay = '0' }
    $moves += @{ z = $smooth; ax = '1'; ay = '0' }
    $moves += @{ z = $smooth; ax = '0'; ay = '1' }
    $moves += @{ z = $smooth; ax = '1'; ay = '1' }

    # A few restrained bouncy entrances, used less often than calm slides and zooms.
    foreach ($e in @($bounce, $over)) {
        $moves += @{ ox = "-(1-$e)" }
        $moves += @{ ox = "(1-$e)" }
        $moves += @{ oy = "-(1-$e)" }
        $moves += @{ oy = "(1-$e)" }
    }
    $moves += @{ z = $elastic; ax = '0.5'; ay = '0.5' }

    # Growing out of the middle of each side, growing with a small overshoot, and sliding in on a curve.
    $moves += @{ z = $smooth; ax = '0.5'; ay = '0' }
    $moves += @{ z = $smooth; ax = '0.5'; ay = '1' }
    $moves += @{ z = $smooth; ax = '0'; ay = '0.5' }
    $moves += @{ z = $smooth; ax = '1'; ay = '0.5' }
    $moves += @{ z = $over; ax = '0.5'; ay = '0.5' }
    $moves += @{ ox = "-(1-$smooth)"; oy = "-0.3*sin($smooth*PI)" }
    $moves += @{ ox = "(1-$smooth)";  oy = "0.3*sin($smooth*PI)" }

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
        @{ f = "clip(0.8*$x+0.1+0.1*sin($y*18),0,1)" },                           # a wavy wipe
        @{ f = "clip(($x+0.5-$y)/1.5,0,1)" },                                      # opposing slant
        @{ f = "clip(($y+0.5-$x)/1.5,0,1)" },                                      # reverse slant
        @{ f = "hypot(($x-0.25)*$a,($y-0.25))/0.3535" },                           # soft iris, upper left
        @{ f = "hypot(($x-0.75)*$a,($y-0.25))/0.3535" },                           # soft iris, upper right
        @{ f = "mod($y*5,1)"; g = 4 },                                               # close-set horizontal blinds
        @{ f = "mod($x*5,1)"; g = 4 },                                               # close-set vertical blinds
        @{ f = "abs(sin($x*PI*3)+sin($y*PI*3))/2" },                                # woven reveal
        @{ f = "mod(floor($x*6)+floor($y*6),2)" },                                    # broad checker curtain
        @{ f = "0.75*mod(atan2($x-0.5,0.5-$y)/(2*PI)+1,1)+0.25*ld(0)"; g = 6 }, # clockwise with fade, from the top
        @{ f = "0.75*mod(atan2(0.5-$y,$x-0.5)/(2*PI)+1,1)+0.25*ld(0)"; g = 6 }, # clockwise with fade, from the right
        @{ f = "0.75*mod(atan2(0.5-$x,$y-0.5)/(2*PI)+1,1)+0.25*ld(0)"; g = 6 }, # clockwise with fade, from the bottom
        @{ f = "0.75*mod(atan2($y-0.5,0.5-$x)/(2*PI)+1,1)+0.25*ld(0)"; g = 6 }, # clockwise with fade, from the left
        @{ f = "hypot($x*$a,$y)/$rk" },                                            # bubbles from the other corners
        @{ f = "hypot((1-$x)*$a,$y)/$rk" },
        @{ f = "hypot((1-$x)*$a,1-$y)/$rk" },
        @{ f = "1-abs($x-0.5)*2" },                                                # doors closing
        @{ f = "1-abs($y-0.5)*2" },
        @{ f = "max(abs($x-0.5),abs($y-0.5))*2" },                                 # a growing box
        @{ f = "1-max(abs($x-0.5),abs($y-0.5))*2" },                               # a closing box
        @{ f = "min(abs($x-0.5),abs($y-0.5))*2" },                                 # a cross that widens
        @{ f = "1-clip(abs($x-0.5)+abs($y-0.5),0,1)" },                            # a closing diamond
        @{ f = "clip(hypot(($x-0.5)*$a,$y-0.5)/$rc*(1+0.35*cos(5*atan2($x-0.5,0.5-$y)))/1.35,0,1)" },   # a star
        @{ f = "mod(hypot(($x-0.5)*$a,$y-0.5)/$rc*3+atan2($y-0.5,$x-0.5)/(2*PI)+1,1)"; g = 4 },         # a spiral
        @{ f = "mod(atan2($y-0.5,$x-0.5)/(2*PI)*8+8,1)"; g = 4 },                  # sun rays
        @{ f = "mod(hypot(($x-0.5)*$a,$y-0.5)/$rc*4,1)"; g = 3 },                  # rings
        @{ f = "atan2(1-$y,$x-0.5)/PI" },                                          # a fan opening from the bottom
        @{ f = "1-atan2(1-$y,$x-0.5)/PI" },
        @{ f = "clip(0.82*$x+0.18*abs(mod($y*6,2)-1),0,1)" },                      # a zigzag wipe
        @{ f = "if(mod(floor($y*6),2),$x,1-$x)" },                                 # strips from both sides
        @{ f = "if(mod(floor($x*8),2),$y,1-$y)" },
        @{ f = "clip(0.75*floor($x*8)/7+0.25*$y,0,1)" },                           # columns dropping one after another
        @{ f = "mod(($x*$a+$y)*4,1)"; g = 3 },                                     # slanted blinds
        @{ f = "mod(abs(sin(floor($x*8)*12.9898+floor($y*5)*78.233)*43758.5453),1)"; g = 4 }            # blocks in no order
    )
    if ($auto['lastfx']) {      # only for checking: use only the newest entrances ("fields,moves")
        $want = $auto['lastfx'].Split('/')
        $fields = @($fields | Select-Object -Last ([int]$want[0]))
        $moves  = @($moves  | Select-Object -Last ([int]$want[1]))
    }

    # A different order every time. The entrances are shuffled, and the show walks through
    # all of them with a step that changes every round, so every entrance comes once before
    # any of them comes back, and never in the same order.
    $fields = @($fields | Sort-Object { Get-Random })
    $moves  = @($moves  | Sort-Object { Get-Random })
    $nm = $fields.Count
    $nt = $nm + $moves.Count                 # the step walks through every entrance once each round
    $b  = Get-Random -Minimum 0 -Maximum $nt
    $g0 = Get-Random -Minimum 0 -Maximum ($nt - 1)
    $g  = Get-Random -Minimum 1 -Maximum ($nt - 1)

    $inWindow = "lt(mod(t+$D,$S),$D)"
    function Pre([string]$t) {
        "st(9,floor(($t+$D)/$S));st(0,mod($t+$D,$S)/$D);st(1,mod((1+mod(floor(ld(9)/$nt)*$g+$g0,$($nt - 1)))*ld(9)+$b,$nt));"
    }
    # Smooth motion is the default. Bounce, overshoot, and elastic curves are used only by their few effects.
    $ease = 'st(2,if(lt(ld(0),0.5),4*ld(0)*ld(0)*ld(0),1-pow(-2*ld(0)+2,3)/2));' +
            'st(3,if(lt(ld(0),0.363636),7.5625*ld(0)*ld(0),if(lt(ld(0),0.727273),7.5625*pow(ld(0)-0.545455,2)+0.75,if(lt(ld(0),0.909091),7.5625*pow(ld(0)-0.818182,2)+0.9375,7.5625*pow(ld(0)-0.954545,2)+0.984375))));' +
            'st(4,1+1.2*pow(ld(0)-1,3)+0.8*pow(ld(0)-1,2));' +
            'st(5,pow(2,-8*ld(0))*sin((ld(0)*8-0.75)*2.0944)+1);' +
            'st(6,sin(ld(0)*PI*4)*(1-ld(0))*0.5);'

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

function Get-AnimProblem([double]$spf, [hashtable]$info) {
    # Why the pictures of this video can't come in moving, or nothing when they can.
    if ($info.Width -le 0 -or $info.Height -le 0) {
        return 'The picture size of this video could not be read, so the pictures will come in without moving.'
    }
    if (($spf * $outFps) -lt ((Get-AnimFrames $spf) + 3)) {
        return 'The pictures change too quickly to come in moving, so they will come in without moving.'
    }
    return $null
}

function Get-EncodeArgs([string]$source, [double]$start, [double]$length, [double]$spf, [string]$graph, [string]$setDar, [string]$target, [double]$readAhead = 0) {
    # What ffmpeg is told for one new file: where in the video to start, how long, and how to make the slides.
    # ($readAhead: seconds of video to read past the end, so the last picture of a short piece has a next one to bring in.)
    $list = @()
    if ($start -gt 0)  { $list += @('-ss', (N $start)) }
    if ($length -gt 0) { $list += @('-t', (N ($length + $readAhead))) }
    $list += @('-i', $source)
    if ($graph) {
        $list += @('-filter_complex', $graph, '-r', "$outFps")
        if ($length -gt 0) { $list += @('-t', (N $length)) }
    } else {
        # Keep one frame every $spf seconds (the fps filter works it out from the video's own timing),
        # then repeat it at a normal 25 frames a second. With only one frame every few seconds, Windows Media Player
        # skips the first slides and shows nothing for about 6 seconds. The repeats cost almost nothing in size.
        $list += @('-vf', "fps=1/$(N $spf),fps=$outFps$setDar")
    }
    # Nearly every frame is a copy of the one before, so the quick preset costs no quality here.
    # crf 21 with it gives about the same picture quality and file size as ffmpeg's defaults, in less time.
    $list += @('-preset', 'veryfast', '-crf', '21')
    # Each slide starts with a keyframe and there are no B-frames, so the first slide shows at 0 and you can jump to any slide.
    $framesPerSlide = [int][Math]::Max(1, [Math]::Round($outFps * $spf))
    $list += @('-bf', '0', '-g', "$framesPerSlide", '-force_key_frames', "expr:gte(t,n_forced*$(N $spf))", $target)
    return $list
}

function Invoke-Encode([string[]]$arguments, [hashtable]$progress) {
    # Runs ffmpeg for one new file. ffmpeg reports where it is twice a second. From that come two lines
    # on the screen, written over each time: how much is done and about how long is left, and under it
    # ffmpeg's own numbers (frame, fps, size, time, bitrate, speed) the way ffmpeg itself writes them.
    # (Where the screen can't be written over, as when the output goes to a file, both are on one line.)
    #   $progress: Total = seconds of video in all the files of this video, Before = seconds already done
    #              in earlier files, Part = seconds in this file, Worked = seconds of work on earlier files
    $psi = New-Object Diagnostics.ProcessStartInfo
    $psi.FileName = $ffmpeg
    $psi.Arguments = Join-Arguments $arguments
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $process = [Diagnostics.Process]::Start($psi)

    $width = 200
    try { $width = [Math]::Max(40, [Console]::BufferWidth - 1) } catch { }
    $clock = $null          # starts with the first report, so a question ffmpeg asks first is not counted
    $position = 0.0
    $shown = $false
    $twoLines = $true
    $report = @{}
    while ($null -ne ($line = $process.StandardOutput.ReadLine())) {
        $pair = $line.Split('=', 2)
        if ($pair.Count -ne 2) { continue }
        $report[$pair[0].Trim()] = $pair[1].Trim()
        if ($pair[0] -ne 'progress') { continue }

        if (-not $clock) { $clock = [Diagnostics.Stopwatch]::StartNew() }
        $worked = $progress.Worked + $clock.Elapsed.TotalSeconds
        # the number of pictures made so far (the time ffmpeg reports follows the sound, which runs ahead and jumps)
        $frames = 0.0
        if ([double]::TryParse("$($report['frame'])", [Globalization.NumberStyles]::Float, $inv, [ref]$frames)) {
            $position = [Math]::Max($position, $frames / $outFps)
        }
        if ($progress.Total -gt 0) {
            $inPart = $position
            if ($progress.Part -gt 0) { $inPart = [Math]::Min($position, $progress.Part) }
            $done = $progress.Before + $inPart
            if ($report['progress'] -eq 'end') { $done = $progress.Before + $progress.Part }
            if ($done -ge ($progress.Total - 0.5)) {
                $text = "    100%   it took $(Format-Time $worked)"
            } else {
                $left = 'working out how long is left...'
                if ($worked -ge 4 -and $done -ge 1) { $left = (Format-Left (($progress.Total - $done) * $worked / $done)) + ' left' }
                $text = '    {0,3}%   {1}' -f [int][Math]::Floor(100 * $done / $progress.Total), $left
            }
        } else {
            $text = "    $(Format-Time $position) of the video done"
        }

        # ffmpeg's own numbers
        $size = 'N/A'
        $bytes = 0.0
        if ([double]::TryParse("$($report['total_size'])", [Globalization.NumberStyles]::Float, $inv, [ref]$bytes)) { $size = "$([int][Math]::Floor($bytes / 1024))KiB" }
        $time = "$($report['out_time'])"
        if ($time -match '^(-?\d+:\d\d:\d\d\.\d\d)') { $time = $Matches[1] } elseif (-not $time) { $time = 'N/A' }
        $numbers = "    frame=$($report['frame']) fps=$($report['fps']) size=$size time=$time bitrate=$($report['bitrate']) speed=$($report['speed'])"

        if ($twoLines) {
            try {
                # back up to the first of the two lines, and write both again
                if ($shown) { [Console]::SetCursorPosition(0, [Math]::Max(0, [Console]::CursorTop - 1)) }
                else        { [Console]::SetCursorPosition(0, [Console]::CursorTop) }
                if ($text.Length -gt $width)    { $text = $text.Substring(0, $width) }
                if ($numbers.Length -gt $width) { $numbers = $numbers.Substring(0, $width) }
                Write-Host $text.PadRight($width)
                Write-Host -NoNewline $numbers.PadRight($width)
            } catch { $twoLines = $false }
        }
        if (-not $twoLines) {
            Write-Host -NoNewline ("`r" + $text.PadRight(46) + $numbers.Trim() + '   ')
        }
        $shown = $true
    }
    $process.WaitForExit()
    if ($shown) { Write-Host '' }
    if ($clock) { $progress.Worked += $clock.Elapsed.TotalSeconds }
    return $process.ExitCode
}

# ---------------------------------------------------------------------------
#  How big the new file will be
# ---------------------------------------------------------------------------
#  While the menu is on the screen, a few short pieces of the video are made into slides
#  for real, quietly. How big they come out tells how big the whole
#  new file will be. A first size shows after the first pieces and gets better with every piece.
#  Nothing waits for it: pressing Enter stops it.

$estimatePieces = 10
if ($auto['pieces']) { $estimatePieces = [int]$auto['pieces'] }
# how many of them are made at the same time: more on a computer with many cores
$estimateAtOnce = [int][Math]::Max(1, [Math]::Min(2, [Math]::Floor([Environment]::ProcessorCount / 4)))

function Get-EstimateKey([hashtable]$choice) {
    # The size depends on these two choices only; when one of them changes it is worked out again.
    return "$(N $choice.Spf)|$($choice.Anim)"
}

function Start-Estimate([hashtable]$choice) {
    $spf = [double]$choice.Spf
    $est = @{ Key = (Get-EstimateKey $choice); Spf = $spf; Jobs = @(); Next = 0; Running = @(); Videos = @(); Ready = $false; Total = 0.0; Folder = $null }
    if (-not $ffmpeg) { $est.Ready = $true; return $est }
    try {
        foreach ($file in $files) {
            if (-not (Test-Path -LiteralPath $file -PathType Leaf)) { continue }
            $info = Get-MediaInfoOnce $file
            if ($info.Duration -gt 0) { $est.Videos += @{ Path = $file; Info = $info; Bytes = 0.0; Seconds = 0.0 } }
        }
        if ($est.Videos.Count -eq 0) { $est.Ready = $true; return $est }

        # one video: $estimatePieces pieces of it. Several videos: as many pieces in all, from videos spread over the list.
        $sampled = $est.Videos
        $pieces = $estimatePieces
        if ($est.Videos.Count -gt 1) {
            $pieces = [int][Math]::Max(1, [Math]::Floor($estimatePieces / $est.Videos.Count))
            if ($est.Videos.Count -gt $estimatePieces) {
                $sampled = @(0..($estimatePieces - 1) | ForEach-Object { $est.Videos[[int][Math]::Floor($_ * $est.Videos.Count / $estimatePieces)] })
            }
        }
        # the pieces are made in the computer's folder for temporary files, and deleted right away
        $temp = [IO.Path]::GetTempPath()
        Get-ChildItem -LiteralPath $temp -Directory -Filter 'csfv-size-*' -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-1) } |
            ForEach-Object { Remove-Item -LiteralPath $_.FullName -Recurse -Force -ErrorAction SilentlyContinue }
        $est.Folder = Join-Path $temp "csfv-size-$PID"
        [void](New-Item -ItemType Directory -Force -Path $est.Folder)

        # Every piece is two pictures long and starts on a picture change, and each of its pictures
        # goes to a file of its own. Only the second one is counted: the first picture of anything
        # ffmpeg makes comes out about a tenth smaller than the ones after it, and in the real file
        # nearly every picture has pictures before it.
        # (When the pictures change faster than every 3 seconds, "a picture" here is a few of them.)
        $one = $spf * [Math]::Ceiling([Math]::Max($spf, 3) / $spf)
        $number = 0
        foreach ($video in $sampled) {
            $duration = $video.Info.Duration
            $moving = ($choice.Anim -and -not (Get-AnimProblem $spf $video.Info))
            $extension = [IO.Path]::GetExtension($video.Path)
            if ($mpegTypes -contains $extension.ToLower()) { $extension = '.mp4' }
            $count = [int][Math]::Min($pieces, [Math]::Floor($duration / (2 * $one)))
            if ($count -lt 1) {
                # a very short video: all of it, as it is
                $number++
                $est.Jobs += @{ Video = $video; Start = 0.0; Length = 0.0; Cut = 0.0; Seconds = $duration; Moving = $moving
                                Target = (Join-Path $est.Folder "$number$extension"); Counted = (Join-Path $est.Folder "$number$extension"); Process = $null }
                continue
            }
            $lastStart = [Math]::Floor(($duration - 2 * $one) / $spf) * $spf
            for ($i = 0; $i -lt $count; $i++) {
                $start = [Math]::Floor(((($i + 0.5) * $duration / $count) - 1.5 * $one) / $spf) * $spf
                $start = [Math]::Max(0, [Math]::Min($start, $lastStart))
                $number++
                $est.Jobs += @{ Video = $video; Start = $start; Length = 2 * $one; Cut = $one; Seconds = $one; Moving = $moving
                                Target = (Join-Path $est.Folder "$number-%d$extension"); Counted = (Join-Path $est.Folder "$number-1$extension"); Process = $null }
            }
        }        # The pieces are taken in a jumping order (middle, end, start...), so that already the
        # first few of them tell about the whole video and a first size can be shown early.
        $count = $est.Jobs.Count
        if ($count -gt 2) {
            $step = [int][Math]::Max(1, [Math]::Round($count * 0.38))
            while ($true) {
                $x = $step; $y = $count
                while ($y -ne 0) { $x, $y = $y, ($x % $y) }
                if ($x -eq 1) { break }
                $step++
            }
            $first = [int][Math]::Floor($count / 2)
            $est.Jobs = @(0..($count - 1) | ForEach-Object { $est.Jobs[($first + $_ * $step) % $count] })
        }
    } catch { $est.Jobs = @() }
    return $est
}

function Step-Estimate($est) {
    # Moves the work on: takes in the pieces that are ready and starts the next ones.
    # Returns $true when there is news: the size is known better, or all of it is ready.
    if (-not $est -or $est.Ready) { return $false }
    $news = $false
    try {
        $still = @()
        foreach ($job in $est.Running) {
            if (-not $job.Process.HasExited) { $still += $job; continue }
            if ($job.Process.ExitCode -eq 0 -and (Test-Path -LiteralPath $job.Counted)) {
                $job.Video.Bytes += (Get-Item -LiteralPath $job.Counted).Length
                $job.Video.Seconds += $job.Seconds
                $news = $true
            }
            Remove-Item -Path ($job.Target -replace '%d', '*') -Force -ErrorAction SilentlyContinue
        }
        $est.Running = $still
        # the first piece is made alone, so that a first size shows as soon as possible
        $atOnce = $estimateAtOnce
        if ($est.Total -le 0) { $atOnce = 1 }
        while ($est.Next -lt $est.Jobs.Count -and $est.Running.Count -lt $atOnce) {
            $job = $est.Jobs[$est.Next]
            $est.Next++
            # Every piece gets its own order of entrances: some kinds take much more room than others,
            # and the real video has all of them.
            $graph = $null
            $readAhead = 0.0
            if ($job.Moving) {
                $graph = Build-AnimGraph $est.Spf $job.Video.Info.Width $job.Video.Info.Height ''
                $readAhead = $est.Spf
            }
            $psi = New-Object Diagnostics.ProcessStartInfo
            $psi.FileName = $ffmpeg
            $list = @('-hide_banner', '-loglevel', 'quiet', '-nostdin', '-y')
            $list += Get-EncodeArgs $job.Video.Path $job.Start $job.Length $est.Spf $graph '' $job.Target $readAhead
            if ($job.Cut -gt 0) {
                # every picture to a file of its own: these go just before the name of the new file
                $list = $list[0..($list.Count - 2)] + @('-f', 'segment', '-segment_time', (N $job.Cut), '-reset_timestamps', '1', $job.Target)
            }
            $psi.Arguments = Join-Arguments $list
            $psi.UseShellExecute = $false
            $psi.CreateNoWindow = $true
            $job.Process = [Diagnostics.Process]::Start($psi)
            try { $job.Process.PriorityClass = 'BelowNormal' } catch { }
            $est.Running += $job
        }
    } catch { Stop-Estimate $est; return $true }

    if ($news) {
        # A video that was not tried yet gets the average of the ones that were.
        $bytes = 0.0; $seconds = 0.0; $total = 0.0
        foreach ($video in $est.Videos) { $bytes += $video.Bytes; $seconds += $video.Seconds }
        if ($seconds -gt 0) {
            foreach ($video in $est.Videos) {
                $rate = $bytes / $seconds
                if ($video.Seconds -gt 0) { $rate = $video.Bytes / $video.Seconds }
                $total += $rate * $video.Info.Duration
            }
        }
        $est.Total = $total
    }
    if ($est.Running.Count -eq 0) {
        $est.Ready = $true
        if ($est.Folder) { Remove-Item -LiteralPath $est.Folder -Recurse -Force -ErrorAction SilentlyContinue }
        return $true
    }
    return $news
}

function Stop-Estimate($est) {
    if (-not $est) { return }
    foreach ($job in $est.Running) {
        try {
            if ($job.Process -and -not $job.Process.HasExited) {
                $job.Process.Kill()
                [void]$job.Process.WaitForExit(5000)
            }
        } catch { }
    }
    $est.Running = @()
    $est.Next = $est.Jobs.Count
    $est.Ready = $true
    if ($est.Folder) { Remove-Item -LiteralPath $est.Folder -Recurse -Force -ErrorAction SilentlyContinue }
}

function Get-SizeText($est, [int]$split) {
    # The words for the menu, or nothing when the size is not known.
    if (-not $est) { return $null }
    if ($est.Total -le 0) {
        if ($est.Ready) { return $null }
        return 'working it out...'
    }
    if ($est.Videos.Count -gt 1) { $text = "about $(Format-Size $est.Total) all together" }
    elseif ($split -gt 1)        { $text = "about $(Format-Size ($est.Total / $split)) each  ($(Format-Size $est.Total) together)" }
    else                         { $text = "about $(Format-Size $est.Total)" }
    if (-not $est.Ready) { $text += '   (still checking...)' }
    return $text
}

function Write-OverLine([int]$row, [string]$text) {
    # Writes over one line of the screen and puts the cursor back where it was. $false when that can't be done.
    if ($row -lt 0) { return $false }
    try {
        $left = [Console]::CursorLeft
        $top = [Console]::CursorTop
        $width = [Math]::Max(20, [Console]::BufferWidth - 1)
        if ($text.Length -gt $width) { $text = $text.Substring(0, $width) }
        [Console]::SetCursorPosition(0, $row)
        [Console]::Write($text.PadRight($width))
        [Console]::SetCursorPosition($left, $top)
        return $true
    } catch { return $false }
}

function Convert-Video([string]$path, [hashtable]$choice) {
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        Set-Color Red
        Write-Host "[ERROR] File `"$(Show-Name $path)`" not found."
        Write-Host ''
        return $false
    }
    $item = Get-Item -LiteralPath $path
    Set-Color Cyan
    Write-Host "[PROCESSING] `"$(Show-Name $item.Name)`""
    Write-Host ''

    $spf   = $choice.Spf
    $split = $choice.Split
    $anim  = $choice.Anim

    # The slides video keeps the original format, except MPEG/DVD/TV files (they can't hold one picture
    # every few seconds), which are saved as MP4.
    $outExt = $item.Extension
    $isMpeg = $mpegTypes -contains $item.Extension.ToLower()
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

    $info = Get-MediaInfoOnce $path
    if ($split -gt 1 -and $info.Duration -le 0) {
        Set-Color Yellow
        Write-Host 'The length of this video could not be read, so it will not be split.'
        Set-Color Cyan
        $split = 1
    }
    if ($anim) {
        $problem = Get-AnimProblem $spf $info
        if ($problem) {
            Set-Color Yellow
            Write-Host $problem
            Set-Color Cyan
            $anim = $false
        }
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

    # How far the work is, for the line that shows how much is left (see Invoke-Encode).
    $progress = @{ Total = [double]$info.Duration; Before = 0.0; Part = 0.0; Worked = 0.0 }
    $index = 0
    foreach ($part in $parts) {
        $index++
        if ($parts.Count -gt 1) { Write-Host "    File $index of $($parts.Count): `"$(Show-Name (Split-Path -Leaf $part.File))`"" }

        # Jumping into the middle of an MPEG/DVD file lands inside a piece of sound, and ffmpeg reports
        # a few harmless sound errors about that piece. They would only worry people, so they are not shown.
        $logLevel = 'error'
        if ($isMpeg -and $part.Start -gt 0) { $logLevel = 'fatal' }
        $ffArgs = @('-hide_banner', '-loglevel', $logLevel, '-nostats', '-progress', 'pipe:1')
        if ($auto['yes']) { $ffArgs += '-y' }
        $ffArgs += Get-EncodeArgs $item.FullName $part.Start $part.Length $spf $graph $setDar $part.File

        $progress.Part = $part.Length
        if ($part.Length -le 0) { $progress.Part = [Math]::Max(0, $progress.Total - $part.Start) }
        $exitCode = Invoke-Encode $ffArgs $progress
        $progress.Before += $progress.Part
        if ($exitCode -ne 0) {
            Set-Color Red
            Write-Host "[ERROR] Failed to create slides for `"$(Show-Name $item.Name)`"."
            Write-Host ''
            return $false
        }
    }
    Set-Color Green
    if ($parts.Count -gt 1) {
        Write-Host "[SUCCESS] `"$(Show-Name $item.Name)`" - saved as $($parts.Count) files, `"$(Show-Name (Split-Path -Leaf $parts[0].File))`" to `"$(Show-Name (Split-Path -Leaf $parts[$parts.Count - 1].File))`""
    } else {
        Write-Host "[SUCCESS] `"$(Show-Name $item.Name)`" - saved as `"$(Show-Name (Split-Path -Leaf $parts[0].File))`""
    }
    Write-Host ''
    return $true
}

# ---------------------------------------------------------------------------
#  Start
# ---------------------------------------------------------------------------

try { $Host.UI.RawUI.WindowTitle = "Create Slides from Video $version" } catch { }

$sizeEstimate = $null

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
        if ($mpegTypes -contains $oneExt.ToLower()) { $oneExt = '.mp4' }
        $oneInfo = Get-MediaInfoOnce $files[0]
    }

    if ($auto.Count -gt 0) {
        if ($auto['split']) { $choice.Split = [int]$auto['split'] }
        if ($auto['anim'])  { $choice.Anim = ($auto['anim'] -eq '1') }
        if ($auto['spf'])   { $choice.Spf = [double]::Parse($auto['spf'], $inv) }
        if ($auto['name'] -and $one) { $choice.Name = ConvertTo-SafeName $auto['name'] $oneExt }
        if ($auto['estimate']) {
            $sizeEstimate = Start-Estimate $choice
            while (-not $sizeEstimate.Ready) { if (-not (Step-Estimate $sizeEstimate)) { Start-Sleep -Milliseconds 50 } }
        }
    } else {
        $message = ''
        while ($true) {
            # The size is worked out in the background while this menu is shown (see Start-Estimate).
            if (-not $sizeEstimate -or $sizeEstimate.Key -ne (Get-EstimateKey $choice)) {
                Stop-Estimate $sizeEstimate
                $sizeEstimate = Start-Estimate $choice
            }
            Clear-Host
            Set-Color Cyan
            Write-Host '========================================================='
            Write-Host "    Create Slides from Video $version"
            Write-Host '========================================================='
            Write-Host ''
            if ($one) {
                Write-Host "    Video:  $(Show-Name $one.Name)"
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
            elseif ($choice.Name) { Write-Host "    [3]  Name of the new file ..........  $(Show-Name ($choice.Name + $oneExt))" }
            else                  { Write-Host "    [3]  Name of the new file ..........  $(Show-Name ($one.BaseName + '_slide' + $oneExt))" }
            Write-Host "    [4]  Seconds for every picture .....  $(N $choice.Spf)"
            $sizeLabel = '         Size when it is done ..........  '
            $sizeText = Get-SizeText $sizeEstimate $choice.Split
            $sizeRow = -1
            if ($sizeText) {
                Write-Host ''
                try { $sizeRow = [Console]::CursorTop } catch { }
                Write-Host ($sizeLabel + $sizeText)
            }
            Write-Host ''
            Write-Host '    Press ENTER to start,  or 1 / 2 / 3 / 4 to change something.   (Esc = close)'
            if ($message) {
                Write-Host ''
                Set-Color Yellow
                Write-Host "    $message"
                Set-Color Cyan
            }
            $shownMessage = $message
            $message = ''

            # Wait for a key. When the size is known better meanwhile, it is written over the old one
            # (or, when that can't be done, the whole menu is drawn again).
            $key = $null
            $drawAgain = $false
            while (-not $key -and -not $drawAgain) {
                if ([Console]::KeyAvailable) { $key = [Console]::ReadKey($true) }
                elseif (Step-Estimate $sizeEstimate) {
                    $sizeText = Get-SizeText $sizeEstimate $choice.Split
                    if (-not $sizeText -or -not (Write-OverLine $sizeRow ($sizeLabel + $sizeText))) { $drawAgain = $true }
                }
                else { Start-Sleep -Milliseconds 60 }
            }
            if (-not $key) { $message = $shownMessage; continue }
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

    # The size is not worked on any more from here (and ffmpeg.exe must be free for the update).
    Stop-Estimate $sizeEstimate
    $sizeText = Get-SizeText $sizeEstimate $choice.Split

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
    if ($sizeText)           { Write-Host "    Size when it is done: $sizeText" }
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
