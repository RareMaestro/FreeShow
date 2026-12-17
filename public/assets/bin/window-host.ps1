# FreeShow - generic window host (Windows)
# Controls any presentation program by sending it keys: the user picks the slideshow window, FreeShow captures it.
# Same protocol as powerpoint-host.ps1 (one JSON object per line):
#   in : {"id":1,"cmd":"attach","hwnd":"123456","mode":"post"}
#   out: {"id":1,"ok":true,"result":{...}}  or  {"id":1,"ok":false,"error":"..."}
#   out: {"event":"state","data":{...}}  (pushed when the window closes or its title changes)
# Commands: attach, next, previous, first, last, goto, blank, unblank, stop, close, state, quit
# Key modes: "post" sends the keys to the window in the background (no focus change; most programs accept this),
#            "focus" brings the window to the front for a moment, types the key, and gives the focus back.

$ErrorActionPreference = 'Stop'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding = $utf8
$stdout = New-Object System.IO.StreamWriter([Console]::OpenStandardOutput(), $utf8)
$stdout.AutoFlush = $true
$stdin = New-Object System.IO.StreamReader([Console]::OpenStandardInput(), $utf8)

Add-Type -TypeDefinition @"
using System;
using System.Text;
using System.Threading;
using System.Runtime.InteropServices;
public static class FsKeys {
    [DllImport("user32.dll")] static extern bool IsWindow(IntPtr h);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern bool IsIconic(IntPtr h);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] static extern uint MapVirtualKey(uint code, uint type);
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr h);
    [DllImport("user32.dll")] static extern bool AttachThreadInput(uint a, uint b, bool attach);
    [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);

    [StructLayout(LayoutKind.Sequential)]
    struct RECT { public int Left, Top, Right, Bottom; }
    [StructLayout(LayoutKind.Sequential)]
    struct GUITHREADINFO {
        public int cbSize; public int flags; public IntPtr hwndActive; public IntPtr hwndFocus; public IntPtr hwndCapture;
        public IntPtr hwndMenuOwner; public IntPtr hwndMoveSize; public IntPtr hwndCaret; public RECT rcCaret;
    }
    [DllImport("user32.dll")] static extern bool GetGUIThreadInfo(uint thread, ref GUITHREADINFO info);

    const uint WM_KEYDOWN = 0x0100, WM_KEYUP = 0x0101, KEYEVENTF_EXTENDEDKEY = 0x1, KEYEVENTF_KEYUP = 0x2;

    public static bool Exists(long hwnd) { IntPtr h = new IntPtr(hwnd); return IsWindow(h) && IsWindowVisible(h); }
    public static bool Minimized(long hwnd) { return IsIconic(new IntPtr(hwnd)); }
    public static string Title(long hwnd) { StringBuilder t = new StringBuilder(512); GetWindowText(new IntPtr(hwnd), t, 512); return t.ToString(); }
    public static uint Pid(long hwnd) { uint pid; GetWindowThreadProcessId(new IntPtr(hwnd), out pid); return pid; }

    static bool Extended(uint vk) {
        // arrows, Home/End, PageUp/PageDown, Insert/Delete
        return (vk >= 0x21 && vk <= 0x28) || vk == 0x2D || vk == 0x2E;
    }

    // keyboard messages go to the window with the keyboard focus inside the program's thread (often a child window)
    static IntPtr Target(IntPtr h) {
        uint pid; uint thread = GetWindowThreadProcessId(h, out pid);
        GUITHREADINFO info = new GUITHREADINFO(); info.cbSize = Marshal.SizeOf(info);
        if (GetGUIThreadInfo(thread, ref info) && info.hwndFocus != IntPtr.Zero) return info.hwndFocus;
        return h;
    }

    public static void Post(long hwnd, uint vk) {
        IntPtr h = Target(new IntPtr(hwnd));
        uint scan = MapVirtualKey(vk, 0);
        long l = 1 | ((long)scan << 16) | (Extended(vk) ? (1L << 24) : 0);
        PostMessage(h, WM_KEYDOWN, new IntPtr(vk), new IntPtr(l));
        Thread.Sleep(15);
        PostMessage(h, WM_KEYUP, new IntPtr(vk), new IntPtr(l | (1L << 30) | (1L << 31)));
    }

    static bool Activate(IntPtr h) {
        IntPtr fg = GetForegroundWindow();
        if (fg == h) return true;
        uint pid; uint fgThread = GetWindowThreadProcessId(fg, out pid);
        uint me = GetCurrentThreadId();
        // Windows only lets the process that has the foreground change it: share its input state for a moment
        bool attached = fgThread != 0 && fgThread != me && AttachThreadInput(me, fgThread, true);
        BringWindowToTop(h);
        bool ok = SetForegroundWindow(h);
        if (attached) AttachThreadInput(me, fgThread, false);
        return ok || GetForegroundWindow() == h;
    }

    // type the keys with the window in front, then give the focus back to the window that had it (FreeShow)
    public static bool Focus(long hwnd, uint[] keys) {
        IntPtr h = new IntPtr(hwnd);
        IntPtr previous = GetForegroundWindow();
        if (!Activate(h)) return false;
        Thread.Sleep(40);
        foreach (uint vk in keys) {
            byte scan = (byte)MapVirtualKey(vk, 0);
            uint ext = Extended(vk) ? KEYEVENTF_EXTENDEDKEY : 0;
            keybd_event((byte)vk, scan, ext, UIntPtr.Zero);
            Thread.Sleep(15);
            keybd_event((byte)vk, scan, ext | KEYEVENTF_KEYUP, UIntPtr.Zero);
            Thread.Sleep(15);
        }
        Thread.Sleep(40);
        if (previous != IntPtr.Zero && previous != h) Activate(previous);
        return true;
    }
}
"@

# virtual keys
$VK = @{ right = 0x27; left = 0x25; home = 0x24; end = 0x23; enter = 0x0D; b = 0x42 }

$script:hwnd = 0
$script:mode = 'post'
$script:blanked = $false
$script:lastState = ''

function Send($obj) { $stdout.WriteLine(($obj | ConvertTo-Json -Compress -Depth 6)) }
function SendEvent($name, $data) { Send ([ordered]@{ event = $name; data = $data }) }

function Read-State {
    $s = [ordered]@{ state = 'closed'; position = 0; slides = 0; clickIndex = 0; clickCount = 0; transitioning = $false; hwnd = $null; name = ''; blocked = $false }
    if (-not $script:hwnd) { return $s }
    if (-not [FsKeys]::Exists($script:hwnd)) {
        # the program closed its slideshow window
        $script:hwnd = 0
        $script:blanked = $false
        return $s
    }
    $s.state = if ($script:blanked) { 'black' } else { 'running' }
    $s.hwnd = [string]$script:hwnd
    $s.name = [FsKeys]::Title($script:hwnd)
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

function Send-Keys([uint32[]]$keys) {
    if (-not $script:hwnd -or -not [FsKeys]::Exists($script:hwnd)) { throw 'the window is closed' }
    if ($script:mode -eq 'focus') {
        if (-not [FsKeys]::Focus($script:hwnd, $keys)) { throw 'could not bring the window to the front' }
    } else {
        foreach ($k in $keys) { [FsKeys]::Post($script:hwnd, $k) }
    }
}

function Invoke-Command($req) {
    $cmd = [string]$req.cmd
    if ($req.mode) { $script:mode = if ([string]$req.mode -eq 'focus') { 'focus' } else { 'post' } }
    switch ($cmd) {
        'attach' {
            $h = [long]$req.hwnd
            if (-not [FsKeys]::Exists($h)) { throw 'window not found' }
            $script:hwnd = $h
            $script:blanked = $false
            $script:lastState = ''
            return Push-State
        }
        { $_ -in 'next', 'previous', 'first', 'last', 'goto', 'blank', 'unblank' } {
            switch ($cmd) {
                'next' { Send-Keys @($VK.right) }
                'previous' { Send-Keys @($VK.left) }
                'first' { Send-Keys @($VK.home) }
                'last' { Send-Keys @($VK.end) }
                # slide number + Enter: PowerPoint, LibreOffice, Keynote, Google Slides and most PDF viewers in full screen
                'goto' {
                    $keys = @()
                    foreach ($c in ([string][int]$req.index).ToCharArray()) { $keys += [uint32](0x30 + [int][string]$c) }
                    Send-Keys ($keys + @($VK.enter))
                }
                # "B" toggles a black screen in most presentation programs
                'blank' { if (-not $script:blanked) { Send-Keys @($VK.b); $script:blanked = $true } }
                'unblank' { if ($script:blanked) { Send-Keys @($VK.b); $script:blanked = $false } }
            }
            return Push-State
        }
        { $_ -in 'stop', 'close' } {
            # the program and its slideshow belong to the user: only let go of the window
            if ($script:blanked -and $script:hwnd -and [FsKeys]::Exists($script:hwnd)) { try { Send-Keys @($VK.b) } catch { } }
            $script:hwnd = 0
            $script:blanked = $false
            return Push-State
        }
        'state' { return Read-State }
        'ping' { return 'pong' }
        default { throw "unknown command: $cmd" }
    }
}

SendEvent 'ready' ([ordered]@{ pid = $PID })

$readTask = $stdin.ReadLineAsync()
while ($true) {
    if (-not $readTask.Wait(250)) {
        if ($script:hwnd) { try { [void](Push-State) } catch { } }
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
