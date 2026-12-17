# FreeShow - PowerPoint host (Windows)
# One long-running process that controls PowerPoint through COM.
# Protocol: one JSON object per line.
#   in : {"id":1,"cmd":"open","path":"C:\\deck.pptx"}
#   out: {"id":1,"ok":true,"result":{...}}  or  {"id":1,"ok":false,"error":"..."}
#   out: {"event":"state","data":{...}}  (pushed whenever the slideshow state changes)
#   out: {"event":"thumbnail","data":{"index":1,"path":"..."}}
# Commands: open, start, next, previous, goto, first, last, blank, unblank, stop, close, state, info, thumbnails, quit

$ErrorActionPreference = 'Stop'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding = $utf8
$stdout = New-Object System.IO.StreamWriter([Console]::OpenStandardOutput(), $utf8)
$stdout.AutoFlush = $true
$stdin = New-Object System.IO.StreamReader([Console]::OpenStandardInput(), $utf8)

Add-Type -TypeDefinition @"
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public static class FsWin {
    public delegate bool EnumProc(IntPtr h, IntPtr p);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr p);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    // returns "hwnd|title" of visible top-level windows with the given class, owned by the given process id (0 = any)
    public static string[] Find(string cls, uint pid) {
        List<string> list = new List<string>();
        EnumWindows(delegate (IntPtr h, IntPtr p) {
            if (!IsWindowVisible(h)) return true;
            StringBuilder c = new StringBuilder(256); GetClassName(h, c, 256);
            if (c.ToString() != cls) return true;
            uint wp; GetWindowThreadProcessId(h, out wp);
            if (pid != 0 && wp != pid) return true;
            StringBuilder t = new StringBuilder(512); GetWindowText(h, t, 512);
            list.Add(h.ToInt64().ToString() + "|" + t.ToString());
            return true;
        }, IntPtr.Zero);
        return list.ToArray();
    }
    public static uint Pid(long hwnd) { uint pid; GetWindowThreadProcessId(new IntPtr(hwnd), out pid); return pid; }
    [DllImport("user32.dll")] static extern IntPtr SendMessageTimeout(IntPtr h, uint msg, IntPtr w, IntPtr l, uint flags, uint timeout, out IntPtr result);
    // tell a window it is the active one (WM_ACTIVATE, WA_ACTIVE) without taking focus from the window that has it
    public static void MarkActive(long hwnd) { IntPtr r; SendMessageTimeout(new IntPtr(hwnd), 0x0006, new IntPtr(1), IntPtr.Zero, 0x0002, 500, out r); }
}
"@

$script:app = $null
$script:pres = $null
$script:openedByUs = $false
$script:appStartedByUs = $false
$script:lastState = ''
$script:lastPosition = 0
$script:thumbQueue = New-Object System.Collections.Queue
$script:thumbDir = ''
$script:thumbWidth = 960

function Send($obj) { $stdout.WriteLine(($obj | ConvertTo-Json -Compress -Depth 6)) }
function SendEvent($name, $data) { Send ([ordered]@{ event = $name; data = $data }) }

function Get-App {
    if ($script:app) {
        if ((Get-AppStatus) -ne 'gone') { return $script:app }
        $script:app = $null; $script:pres = $null; $script:appStartedByUs = $false
    }
    try { $script:app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') }
    catch {
        $script:app = New-Object -ComObject PowerPoint.Application
        $script:appStartedByUs = $true
    }
    return $script:app
}

function Get-Show {
    if (-not $script:pres) { return $null }
    try {
        $w = $script:pres.SlideShowWindow
        if ($w) { return $w }
    } catch { }
    return $null
}

function Find-ShowWindow {
    # the slideshow window has class "screenClass"; SlideShowWindow.HWND is unreliable (often 0)
    $appPid = 0
    try { $appPid = [FsWin]::Pid([long]$script:app.HWND) } catch { }
    $wins = [FsWin]::Find('screenClass', [uint32]$appPid)
    if ($wins.Count -eq 0 -and $appPid -ne 0) { $wins = [FsWin]::Find('screenClass', 0) }
    if ($wins.Count -eq 0) { return $null }
    $name = ''
    try { $name = $script:pres.Name } catch { }
    foreach ($w in $wins) {
        $parts = $w.Split('|', 2)
        if ($name -and $parts[1].Contains($name)) { return $parts[0] }
    }
    return $wins[0].Split('|', 2)[0]
}

function Get-AppStatus {
    # 'ok', 'blocked' or 'gone'.
    # While PowerPoint shows a modal dialog it rejects COM calls (RPC_E_CALL_REJECTED / RETRYLATER); after it crashed or was ended
    # every call fails. PowerShell's COM adapter turns a failed property read into $null WITHOUT an error, so ask through
    # InvokeMember, which does throw.
    if (-not $script:app) { return 'gone' }
    try {
        [void][System.__ComObject].InvokeMember('Version', [Reflection.BindingFlags]::GetProperty, $null, $script:app, $null)
        return 'ok'
    } catch {
        $e = $_.Exception
        if ($e.InnerException) { $e = $e.InnerException }
        if ($e.HResult -eq -2147418111 -or $e.HResult -eq -2147417846) { return 'blocked' } # 0x80010001, 0x8001010A
        return 'gone' # e.g. 0x800706BA RPC server unavailable, 0x80010108 disconnected
    }
}

function Test-Blocked { return ((Get-AppStatus) -eq 'blocked') }

function Read-State {
    $s = [ordered]@{ state = 'closed'; position = 0; slides = 0; clickIndex = 0; clickCount = 0; transitioning = $false; hwnd = $null; name = ''; blocked = $false }
    if (-not $script:pres) { return $s }
    $status = Get-AppStatus
    if ($status -eq 'gone') {
        # PowerPoint crashed or was ended: forget it (a new start launches or finds a PowerPoint again)
        $script:pres = $null
        $script:app = $null
        $script:appStartedByUs = $false
        $script:thumbQueue.Clear()
        return $s
    }
    if ($status -eq 'blocked') {
        # keep reporting the last known state, flagged, instead of the empty values the rejected calls would give
        if ($script:lastGood) { $s = [ordered]@{}; foreach ($k in $script:lastGood.Keys) { $s[$k] = $script:lastGood[$k] } }
        $s.blocked = $true
        return $s
    }
    try {
        $s.slides = [int]$script:pres.Slides.Count
        $s.name = [string]$script:pres.Name
        $s.state = 'editing'
    } catch {
        $script:pres = $null
        return $s
    }
    $show = Get-Show
    if (-not $show) { return $s }
    $v = $show.View
    $st = [int]$v.State
    # ppSlideShowRunning=1, Paused=2, BlackScreen=3, WhiteScreen=4, Done=5
    if ($st -eq 2) {
        # PowerPoint pauses the show when its window is not the active one (FreeShow has the focus), and pauses it again
        # at once after State = 1: video and animations then only move when we poll. Telling the show window it is
        # active (no focus change) keeps it running.
        try { $hwnd = Find-ShowWindow; if ($hwnd) { [FsWin]::MarkActive([long]$hwnd) } } catch { }
        try { $v.State = 1; $st = 1 } catch { }
    }
    $s.state = switch ($st) { 1 { 'running' } 3 { 'black' } 4 { 'white' } 5 { 'ended' } default { 'running' } }
    $pos = 0
    try { $pos = [int]$v.Slide.SlideIndex } catch { $pos = 0 }
    if ($pos -le 0) { try { $pos = [int]$v.CurrentShowPosition } catch { $pos = 0 } }
    if ($st -eq 5) { $pos = $s.slides }
    if ($pos -le 0 -or $pos -gt $s.slides) {
        # position reads 0 while a transition plays
        $s.transitioning = $true
        $pos = $script:lastPosition
    } else { $script:lastPosition = $pos }
    $s.position = $pos
    try { $s.clickIndex = [int]$v.GetClickIndex(); $s.clickCount = [int]$v.GetClickCount() } catch { }
    $s.hwnd = Find-ShowWindow
    $script:lastGood = $s
    return $s
}

function Push-State {
    $s = Read-State
    $json = ($s | ConvertTo-Json -Compress)
    if ($json -ne $script:lastState) {
        $script:lastState = $json
        SendEvent 'state' $s
    }
    return $s
}

function Get-Info {
    $titles = @(); $notes = @(); $hidden = @()
    foreach ($slide in $script:pres.Slides) {
        $title = ''
        try {
            foreach ($sh in $slide.Shapes.Placeholders) {
                $t = [int]$sh.PlaceholderFormat.Type
                if (($t -eq 1 -or $t -eq 3) -and $sh.HasTextFrame -and $sh.TextFrame.HasText) { $title = ($sh.TextFrame.TextRange.Text -replace '\s+', ' ').Trim(); break }
            }
        } catch { }
        $note = ''
        try {
            foreach ($sh in $slide.NotesPage.Shapes.Placeholders) {
                if ([int]$sh.PlaceholderFormat.Type -eq 2 -and $sh.HasTextFrame -and $sh.TextFrame.HasText) { $note = $sh.TextFrame.TextRange.Text.Trim(); break }
            }
        } catch { }
        $titles += $title; $notes += $note
        $hidden += [bool]([int]$slide.SlideShowTransition.Hidden -ne 0)
    }
    return [ordered]@{
        titles = $titles; notes = $notes; hidden = $hidden
        width = [double]$script:pres.PageSetup.SlideWidth; height = [double]$script:pres.PageSetup.SlideHeight
    }
}

function Export-NextThumbnail {
    if ($script:thumbQueue.Count -eq 0 -or -not $script:pres) { return }
    $i = $script:thumbQueue.Dequeue()
    try {
        $w = $script:thumbWidth
        $h = [int]([math]::Round($w * $script:pres.PageSetup.SlideHeight / $script:pres.PageSetup.SlideWidth))
        $file = Join-Path $script:thumbDir ("slide-{0}.png" -f $i)
        $script:pres.Slides.Item($i).Export($file, 'PNG', $w, $h)
        SendEvent 'thumbnail' ([ordered]@{ index = $i; path = $file })
    } catch {
        SendEvent 'thumbnail' ([ordered]@{ index = $i; path = $null; error = $_.Exception.Message })
    }
}

function Invoke-Command($req) {
    $cmd = [string]$req.cmd
    switch ($cmd) {
        'open' {
            $path = [IO.Path]::GetFullPath([string]$req.path)
            $a = Get-App
            $script:pres = $null
            foreach ($p in $a.Presentations) { if ($p.FullName -ieq $path) { $script:pres = $p; break } }
            # a presentation without any window can only be one an earlier host opened (FreeShow closed without stopping): ours to close
            $script:openedByUs = $false
            if ($script:pres) { try { $script:openedByUs = ([int]$script:pres.Windows.Count -eq 0) } catch { } }
            if (-not $script:pres) {
                $readOnly = if ($req.readOnly -eq $false) { 0 } else { -1 }
                # Open(FileName, ReadOnly, Untitled, WithWindow): no editing window, so PowerPoint does not cover FreeShow
                $script:pres = $a.Presentations.Open($path, $readOnly, 0, 0)
                $script:openedByUs = $true
            }
            $script:lastPosition = 0
            $info = Get-Info
            return [ordered]@{ slides = [int]$script:pres.Slides.Count; info = $info; openedByUs = $script:openedByUs }
        }
        'start' {
            if (-not $script:pres) { throw 'no presentation open' }
            $from = [math]::Max(1, [int]$req.slide)
            $existing = Get-Show
            if ($existing) {
                # A show of this presentation is still running (e.g. FreeShow was closed without stopping it).
                # Reuse it: exiting it would make PowerPoint close a windowless presentation right away.
                $v = $existing.View
                $v.GotoSlide($from)
                if ([int]$v.State -ne 1) { try { $v.State = 1 } catch { } }
            } else {
                # only change settings that differ, and keep an unchanged presentation marked as saved
                # (a deck the user has open for editing must not ask to save because FreeShow presented it)
                $wasSaved = $false
                try { $wasSaved = ([int]$script:pres.Saved -ne 0) } catch { }
                $set = $script:pres.SlideShowSettings
                try { if ([int]$set.ShowPresenterView -ne 0) { $set.ShowPresenterView = 0 } } catch { }
                try { if ([int]$set.RangeType -ne 1) { $set.RangeType = 1 } } catch { } # ppShowAll
                [void]$set.Run()
                if ($wasSaved) { try { $script:pres.Saved = -1 } catch { } }
                if ($from -gt 1) { try { $script:pres.SlideShowWindow.View.GotoSlide($from) } catch { } }
            }
            $hwnd = $null
            for ($n = 0; $n -lt 40 -and -not $hwnd; $n++) { Start-Sleep -Milliseconds 100; $hwnd = Find-ShowWindow }
            return Read-State
        }
        { $_ -in 'next', 'previous', 'first', 'last', 'goto', 'blank', 'unblank', 'stop' } {
            if (Test-Blocked) { throw 'PowerPoint is not responding (a dialog may be open in PowerPoint)' }
            $show = Get-Show
            if (-not $show) { throw 'no running slideshow' }
            $v = $show.View
            $st = [int]$v.State
            switch ($cmd) {
                'next' {
                    # do not step past the end into PowerPoint's black "end of slide show" screen
                    $s = Read-State
                    if ($st -eq 5) { break }
                    if ($s.position -ge $s.slides -and $s.clickIndex -ge $s.clickCount -and -not $s.transitioning -and $req.allowEnd -ne $true) { break }
                    if ($st -eq 3 -or $st -eq 4) { $v.State = 1 }
                    $v.Next()
                }
                'previous' { if ($st -eq 3 -or $st -eq 4) { $v.State = 1 }; $v.Previous() }
                'first' { $v.First() }
                'last' { $v.Last() }
                'goto' { $v.GotoSlide([int]$req.index) }
                'blank' { $v.State = if ($req.white) { 4 } else { 3 } }
                'unblank' { $v.State = 1 }
                'stop' { $v.Exit() }
            }
            Start-Sleep -Milliseconds 30
            return Push-State
        }
        'close' {
            $s = Get-Show
            if ($s) { try { $s.View.Exit() } catch { } }
            if ($script:pres -and $script:openedByUs) { try { $script:pres.Saved = -1; $script:pres.Close() } catch { } }
            if ($script:pres) { try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($script:pres) } catch { } }
            $script:pres = $null
            $script:thumbQueue.Clear()
            if ($script:app -and $script:appStartedByUs) {
                # we started PowerPoint (hidden): quit it when nothing else is open, and drop our COM references so the process can exit
                $quit = $false
                try { if ($script:app.Presentations.Count -eq 0) { $script:app.Quit(); $quit = $true } } catch { }
                if ($quit) {
                    try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($script:app) } catch { }
                    $script:app = $null
                    $script:appStartedByUs = $false
                }
            }
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
            $script:lastState = ''
            $script:lastGood = $null
            return Push-State
        }
        'state' { return Read-State }
        'info' { if (-not $script:pres) { throw 'no presentation open' }; return Get-Info }
        'thumbnails' {
            if (-not $script:pres) { throw 'no presentation open' }
            $script:thumbDir = [string]$req.dir
            if ($req.width) { $script:thumbWidth = [int]$req.width }
            New-Item -ItemType Directory -Force -Path $script:thumbDir | Out-Null
            $script:thumbQueue.Clear()
            $count = [int]$script:pres.Slides.Count
            # export the slides around the current one first
            $cur = [math]::Max(1, $script:lastPosition)
            $order = @($cur, ($cur + 1), ($cur + 2)) + (1..$count)
            $seen = @{}
            foreach ($i in $order) { if ($i -ge 1 -and $i -le $count -and -not $seen.ContainsKey($i)) { $seen[$i] = $true; $script:thumbQueue.Enqueue($i) } }
            return [ordered]@{ queued = $script:thumbQueue.Count; dir = $script:thumbDir }
        }
        'ping' { return 'pong' }
        default { throw "unknown command: $cmd" }
    }
}

SendEvent 'ready' ([ordered]@{ pid = $PID })

$readTask = $stdin.ReadLineAsync()
while ($true) {
    if (-not $readTask.Wait(150)) {
        # idle: push state changes and export thumbnails in the background
        # also once after the presentation was lost (PowerPoint crashed or closed it during a command), so FreeShow hears it closed
        if ($script:pres -or ($script:lastState -and $script:lastState -notmatch '"state":"closed"')) {
            $s = $null
            try { $s = Push-State } catch { }
            if ($s -and -not $s.blocked -and $script:thumbQueue.Count -gt 0) { Export-NextThumbnail }
        }
        continue
    }
    $line = $readTask.Result
    if ($null -eq $line) { break }
    $readTask = $stdin.ReadLineAsync()
    if (-not $line.Trim()) { continue }
    $req = $null
    try { $req = $line | ConvertFrom-Json } catch { Send ([ordered]@{ id = $null; ok = $false; error = "bad json" }); continue }
    if ($req.cmd -eq 'quit') { Send ([ordered]@{ id = $req.id; ok = $true; result = $null }); break }
    try {
        $result = Invoke-Command $req
        Send ([ordered]@{ id = $req.id; ok = $true; result = $result })
    } catch {
        Send ([ordered]@{ id = $req.id; ok = $false; error = $_.Exception.Message })
    }
}

# FreeShow closed (or asked us to quit): do not leave a hidden, windowless presentation open in PowerPoint
if ($script:pres) { try { [void](Invoke-Command ([pscustomobject]@{ cmd = 'close' })) } catch { } }
