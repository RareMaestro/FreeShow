# FreeShow - LibreOffice Impress host
# One long-running process that controls LibreOffice Impress through UNO.
# Run it with LibreOffice's own Python (it ships the "uno" module), e.g. on Windows "<LibreOffice>/program/python.exe".
# Protocol (same as powerpoint-host.ps1): one JSON object per line.
#   in:  {"id": 1, "cmd": "next", ...args}
#   out: {"id": 1, "ok": true, "result": ...} | {"id": 1, "ok": false, "error": "..."}
#   events: {"event": "ready" | "state" | "thumbnail", "data": ...}
# Arguments: --soffice <path to soffice> --profile <folder for a separate LibreOffice user profile>
# A separate profile keeps the user's own LibreOffice (settings, open documents) out of it.

import json
import os
import queue
import subprocess
import sys
import threading
import time

import uno
from com.sun.star.beans import PropertyValue

IS_WINDOWS = sys.platform == "win32"


def arg(name, default=""):
    if name in sys.argv:
        i = sys.argv.index(name)
        if i + 1 < len(sys.argv):
            return sys.argv[i + 1]
    return default


SOFFICE = arg("--soffice", "soffice")
PROFILE = arg("--profile", "")
PIPE = "freeshow_impress_%d" % os.getpid()
THUMBNAIL_QUIET_TIME = 2.5  # seconds without a command or slide change before a thumbnail is exported
OPEN_TIMEOUT = 60

stdout = open(sys.stdout.fileno(), "w", encoding="utf-8", newline="\n", closefd=False)
stdout_lock = threading.Lock()


def send(obj):
    with stdout_lock:
        try:
            stdout.write(json.dumps(obj, ensure_ascii=False) + "\n")
            stdout.flush()
        except (OSError, ValueError):
            pass  # FreeShow is gone: keep going, so LibreOffice still gets closed


def send_event(name, data):
    send({"event": name, "data": data})


def prop(name, value):
    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


# ---- windows (Windows only: the slideshow window handle is used for capture) ----

if IS_WINDOWS:
    import ctypes
    import ctypes.wintypes as wt

    user32 = ctypes.windll.user32
    _EnumWindowsProc = ctypes.WINFUNCTYPE(ctypes.c_bool, wt.HWND, wt.LPARAM)

    def process_windows(pid):
        found = []

        def callback(hwnd, _):
            owner = wt.DWORD()
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(owner))
            if owner.value == pid and user32.IsWindowVisible(hwnd):
                title = ctypes.create_unicode_buffer(512)
                cls = ctypes.create_unicode_buffer(64)
                user32.GetWindowTextW(hwnd, title, 512)
                user32.GetClassNameW(hwnd, cls, 64)
                found.append((int(hwnd), cls.value, title.value, bool(user32.IsIconic(hwnd))))
            return True

        user32.EnumWindows(_EnumWindowsProc(callback), 0)
        return found

    def office_processes():
        # [(pid, exe name, command line)] of running LibreOffice processes
        script = "Get-CimInstance Win32_Process -Filter \"Name='soffice.bin' OR Name='soffice.exe'\" | ForEach-Object { '{0}|{1}|{2}' -f $_.ProcessId,$_.Name,$_.CommandLine }"
        try:
            out = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script], capture_output=True, text=True, timeout=20, creationflags=0x08000000).stdout
        except Exception:
            return []
        found = []
        for line in out.splitlines():
            parts = line.strip().split("|", 2)
            if len(parts) == 3 and parts[0].isdigit():
                found.append((int(parts[0]), parts[1].lower(), parts[2]))
        return found

else:

    def process_windows(pid):
        return []

    def office_processes():
        try:
            out = subprocess.run(["ps", "-eo", "pid=,comm=,args="], capture_output=True, text=True, timeout=20).stdout
        except Exception:
            return []
        found = []
        for line in out.splitlines():
            parts = line.strip().split(None, 2)
            if len(parts) == 3 and parts[0].isdigit() and "soffice" in parts[1].lower():
                found.append((int(parts[0]), parts[1].lower(), parts[2]))
        return found


def call_with_timeout(fn, seconds):
    # UNO calls can block for minutes while LibreOffice shuts down: returns True if fn finished in time
    worker = threading.Thread(target=fn, daemon=True)
    worker.start()
    worker.join(seconds)
    return not worker.is_alive()


def kill_process(pid):
    try:
        if IS_WINDOWS:
            subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True, timeout=10, creationflags=0x08000000)
        else:
            os.kill(pid, 9)
    except Exception:
        pass


class Impress:
    def __init__(self):
        self.proc = None
        self.office_pid = 0
        self.office_lookup = 0
        self.launches = 0
        self.pipe = PIPE
        self.ctx = None
        self.desktop = None
        self.doc = None
        self.path = ""
        self.read_only = True
        self.blanked = 0  # 0, 3 = black, 4 = white (same numbers as PowerPoint)
        self.last_state = ""
        self.last_position = 0
        self.thumb_queue = []
        self.thumb_dir = ""
        self.thumb_width = 960
        self.last_change = 0  # time of the last command or slide change
        self.hwnd = None

    # ---- office process ----

    def connected(self):
        if self.ctx is None:
            return False
        try:
            self.desktop.getComponents()
            return True
        except Exception:
            self.ctx = None
            self.desktop = None
            self.doc = None
            return False

    def close_leftovers(self):
        # A LibreOffice that an earlier FreeShow session started (FreeShow crashed or restarted quickly) still holds
        # FreeShow's profile: a new start would hand its request to that instance and hang. Only instances with
        # FreeShow's pipe name are touched, never the user's own LibreOffice.
        leftovers = [pid for pid, _, cmd in office_processes() if "freeshow_impress_" in cmd]
        for pid in leftovers:
            kill_process(pid)
        if leftovers:
            for _ in range(50):
                if not any("freeshow_impress_" in cmd for _, _, cmd in office_processes()):
                    break
                time.sleep(0.1)
        if PROFILE:
            # a killed instance leaves the profile locked; no FreeShow instance runs now, so the lock is stale
            try:
                os.remove(os.path.join(PROFILE, ".lock"))
            except OSError:
                pass
            # after a crash LibreOffice opens a "Crash Report" dialog at the next start, which blocks loading
            crash = os.path.join(PROFILE, "crash")
            if os.path.isdir(crash):
                for name in os.listdir(crash):
                    try:
                        os.remove(os.path.join(crash, name))
                    except OSError:
                        pass

    def run_soffice(self, args):
        env = dict(os.environ)
        if PROFILE:
            # As an environment variable, not -env:UserInstallation: the first start with a new profile makes LibreOffice
            # restart itself, and the restarted process forgets -env: arguments (it would use the user's own profile).
            env["UserInstallation"] = uno.systemPathToFileUrl(os.path.abspath(PROFILE))
        # Skia on the GPU (Vulkan): the captured slideshow window froze on its first frame in FreeShow.
        # Without Skia some slides were not drawn at all. Skia in software mode draws everything and captures fine.
        env["SAL_SKIA"] = "raster"
        flags = 0x08000000 if IS_WINDOWS else 0  # CREATE_NO_WINDOW (only hides a console)
        return subprocess.Popen([SOFFICE] + args, env=env, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=flags)

    def file_args(self, path, read_only):
        return (["--view"] if read_only else []) + [path]

    def launch(self, open_args=None):
        self.close_leftovers()
        self.launches += 1
        self.pipe = "%s_%d" % (PIPE, self.launches)  # a new name per launch: never reach an instance that is still shutting down
        self.office_pid = 0
        self.office_lookup = 0
        args = ["--accept=pipe,name=%s;urp;StarOffice.ComponentContext" % self.pipe, "--norestore", "--nologo", "--nodefault", "--nolockcheck"]
        self.proc = self.run_soffice(args + (open_args or []))

    def uses_own_profile(self):
        if not PROFILE:
            return True
        try:
            subst = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.util.PathSubstitution", self.ctx)
            user = subst.getSubstituteVariableValue("$(user)")  # file URL of <profile>/user
            expected = uno.systemPathToFileUrl(os.path.join(os.path.abspath(PROFILE), "user"))
            return user.rstrip("/").lower() == expected.rstrip("/").lower()
        except Exception:
            return False

    def connect(self, open_args=None):
        if self.connected():
            return
        # the first start with a new profile took up to ~100 s in testing (LibreOffice sets the profile up and restarts)
        new_profile = bool(PROFILE) and not os.path.isfile(os.path.join(PROFILE, "user", "registrymodifications.xcu"))
        start_timeout = 240 if new_profile else 60
        # a fresh instance every time: an old one that lost its connection is shutting down
        self.launch(open_args)

        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        started = time.time()
        while True:
            try:
                self.ctx = resolver.resolve("uno:pipe,name=%s;urp;StarOffice.ComponentContext" % self.pipe)
                break
            except Exception:
                if time.time() - started > start_timeout:
                    raise Exception("LibreOffice did not start")
                time.sleep(0.25)
        self.desktop = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", self.ctx)
        if not self.uses_own_profile():
            # never change the user's own LibreOffice settings
            self.shutdown_office()
            raise Exception("LibreOffice did not use FreeShow's own profile")
        self.configure()

    def configure(self):
        # only touches FreeShow's own profile (checked in connect)
        provider = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.configuration.ConfigurationProvider", self.ctx)

        def set_config(path, name, value):
            try:
                access = provider.createInstanceWithArguments("com.sun.star.configuration.ConfigurationUpdateAccess", (prop("nodepath", path),))
                access.setPropertyValue(name, value)
                access.commitChanges()
            except Exception:
                pass

        set_config("/org.openoffice.Office.Impress/Misc/Start", "EnablePresenterScreen", False)  # the console would cover FreeShow
        set_config("/org.openoffice.Office.Common/Misc", "ShowTipOfTheDay", False)
        set_config("/org.openoffice.Office.Common/Misc", "CrashReport", False)  # no crash dialog at the next start

    def shutdown_office(self):
        desktop = self.desktop

        def terminate():
            try:
                desktop.terminate()
            except Exception:
                pass  # the connection drops while LibreOffice exits

        if desktop is not None:
            call_with_timeout(terminate, 5)
        self.ctx = None
        self.desktop = None
        self.doc = None
        # LibreOffice sometimes hangs while it exits: wait a moment, then end it (only our own instance, found by pipe name)
        for _ in range(30):
            if not any((self.pipe + ";") in cmd for _, _, cmd in office_processes()):
                break
            time.sleep(0.1)
        else:
            for pid, _, cmd in office_processes():
                if (self.pipe + ";") in cmd:
                    kill_process(pid)
        self.proc = None
        self.office_pid = 0

    def kill_office(self):
        for pid, _, cmd in office_processes():
            if (self.pipe + ";") in cmd:
                kill_process(pid)
        self.ctx = None
        self.desktop = None
        self.doc = None
        self.proc = None
        self.office_pid = 0

    def find_office_pid(self):
        if self.office_pid or not self.proc or time.time() - self.office_lookup < 2:
            return self.office_pid
        self.office_lookup = time.time()
        # the process that owns the windows: soffice.bin on Windows (started by soffice.exe), found by our pipe name
        for pid, name, cmd in office_processes():
            if (self.pipe + ";") in cmd and name != "soffice.exe":
                self.office_pid = pid
        return self.office_pid

    def find_show_window(self):
        for hwnd, cls, title, _ in process_windows(self.find_office_pid()):
            # "Presenting: <name>" in English; other languages translate the prefix, so match the class
            if cls == "SALTMPSUBFRAME" and title:
                return str(hwnd)
        return None

    def minimize_editor(self):
        # the editing window must be visible for the slideshow to start; move it out of the way afterwards
        if IS_WINDOWS:
            for hwnd, cls, _, iconic in process_windows(self.find_office_pid()):
                if cls == "SALFRAME" and not iconic:
                    user32.ShowWindowAsync(hwnd, 7)  # SW_SHOWMINNOACTIVE; async: never wait on LibreOffice's UI thread
            return
        try:
            self.doc.CurrentController.Frame.ContainerWindow.IsMinimized = True
        except Exception:
            pass

    # ---- document ----

    def doc_alive(self):
        if self.doc is None:
            return False
        try:
            self.doc.DrawPages.getCount()
            return True
        except Exception:
            self.doc = None
            return False

    def controller(self):
        if not self.doc_alive():
            return None
        try:
            ctrl = self.doc.Presentation.getController()
            if ctrl is not None and ctrl.isRunning():
                return ctrl
        except Exception:
            pass
        return None

    def find_document(self, url):
        components = self.desktop.getComponents().createEnumeration()
        while components.hasMoreElements():
            component = components.nextElement()
            try:
                if hasattr(component, "DrawPages") and component.getURL().lower() == url.lower():
                    return component
            except Exception:
                pass
        return None

    def open(self, path, read_only=True):
        path = os.path.abspath(path)
        if not os.path.isfile(path):
            raise Exception("file not found: " + path)
        if self.doc_alive() and self.path.lower() == path.lower():
            return self.result_open()
        url = uno.systemPathToFileUrl(path)
        previous = self.doc if self.doc_alive() else None

        # LibreOffice opens the file from its command line, not through loadComponentFromURL: that call crashed
        # LibreOffice 25.8 in about half of the loads (also for a new empty document), the command line never did.
        # A running instance gets the file from a second soffice call (same profile), which forwards it.
        if self.connected():
            self.run_soffice(self.file_args(path, read_only))
        else:
            self.connect(self.file_args(path, read_only))
        started = time.time()
        doc = None
        while doc is None:
            if time.time() - started > OPEN_TIMEOUT:
                raise Exception("LibreOffice did not open the presentation")
            if self.proc and self.proc.poll() is not None and not self.connected():
                raise Exception("LibreOffice closed while opening the presentation")
            try:
                doc = self.find_document(url)
            except Exception:
                doc = None
            if doc is None:
                time.sleep(0.1)

        if previous is not None:
            # close the old deck after the new one is open: LibreOffice exits when its last document closes
            self.doc = previous
            self.close_doc(keep_office=True)
        self.doc = doc
        self.path = path
        self.read_only = read_only
        self.last_position = 0
        self.minimize_editor()
        return self.result_open()

    def result_open(self):
        return {"slides": self.doc.DrawPages.getCount(), "info": self.info(), "openedByUs": True}

    def info(self):
        titles, notes, hidden = [], [], []
        pages = self.doc.DrawPages
        for i in range(pages.getCount()):
            page = pages.getByIndex(i)
            title = ""
            for j in range(page.getCount()):
                shape = page.getByIndex(j)
                if shape.ShapeType == "com.sun.star.presentation.TitleTextShape":
                    title = " ".join(shape.getString().split())
                    break
            note = ""
            try:
                notes_page = page.NotesPage
                for j in range(notes_page.getCount()):
                    shape = notes_page.getByIndex(j)
                    if shape.ShapeType == "com.sun.star.presentation.NotesShape":
                        note = shape.getString().strip()
                        break
            except Exception:
                pass
            titles.append(title)
            notes.append(note)
            hidden.append(not bool(getattr(page, "Visible", True)))
        first = pages.getByIndex(0)
        return {"titles": titles, "notes": notes, "hidden": hidden, "width": float(first.Width), "height": float(first.Height)}

    def start(self, slide=1):
        if not self.doc_alive():
            raise Exception("no presentation open")
        ctrl = self.controller()
        if ctrl is None:
            pres = self.doc.Presentation
            pres.IsFullScreen = True
            pres.IsAlwaysOnTop = False
            try:
                pres.IsEndless = False
            except Exception:
                pass
            pres.start()
            for _ in range(100):
                ctrl = self.controller()
                if ctrl is not None:
                    break
                time.sleep(0.1)
            if ctrl is None:
                raise Exception("the slideshow did not start")
        self.blanked = 0
        self.last_change = time.monotonic()
        if slide and int(slide) > 1:
            ctrl.gotoSlideIndex(int(slide) - 1)
        self.hwnd = None
        for _ in range(40):
            self.hwnd = self.find_show_window()
            if self.hwnd:
                break
            time.sleep(0.1)
        self.minimize_editor()
        return self.read_state()

    def other_documents(self):
        try:
            components = self.desktop.getComponents().createEnumeration()
            count = 0
            while components.hasMoreElements():
                if components.nextElement() != self.doc:
                    count += 1
            return count
        except Exception:
            return 0

    def close_doc(self, keep_office=False):
        doc = self.doc
        last = {"value": False}

        def close():
            if doc is not None and self.read_only:
                try:
                    # the slideshow and the image export mark the deck as changed: LibreOffice would ask to save it
                    doc.setModified(False)
                except Exception:
                    pass
            if self.controller():
                try:
                    doc.Presentation.end()
                except Exception:
                    pass
            if doc is not None and self.connected():
                if keep_office or self.other_documents():
                    try:
                        doc.close(True)
                    except Exception:
                        pass
                else:
                    last["value"] = True

        if doc is not None and not call_with_timeout(close, 10):
            # LibreOffice hung or crashed (its crash handler can keep the process alive for minutes)
            self.kill_office()
        elif last["value"]:
            # LibreOffice exits when its last document closes (--nodefault): shut it down directly
            self.shutdown_office()
        self.doc = None
        self.path = ""
        self.hwnd = None
        self.blanked = 0
        self.thumb_queue = []
        # closed on purpose: no "closed" state push from the idle loop
        self.last_state = ""

    # ---- state ----

    def read_state(self):
        s = {"state": "closed", "position": 0, "slides": 0, "clickIndex": 0, "clickCount": 0, "transitioning": False, "hwnd": None, "name": "", "blocked": False}
        if not self.doc_alive():
            return s
        s["slides"] = self.doc.DrawPages.getCount()
        s["name"] = os.path.basename(self.path)
        s["state"] = "editing"
        ctrl = self.controller()
        if ctrl is None:
            return s
        index = ctrl.getCurrentSlideIndex()
        if 0 <= index < s["slides"]:
            if self.last_position != index + 1:
                self.last_change = time.monotonic()  # also when the slide advanced by itself
            self.last_position = index + 1
        else:
            s["transitioning"] = True
        s["position"] = self.last_position
        if self.blanked == 3:
            s["state"] = "black"
        elif self.blanked == 4:
            s["state"] = "white"
        elif ctrl.isPaused():
            # LibreOffice's "click to exit" screen after the last slide (FreeShow does not pause otherwise)
            s["state"] = "ended"
        else:
            s["state"] = "running"
        if not self.hwnd:
            self.hwnd = self.find_show_window()
        s["hwnd"] = self.hwnd
        return s

    def push_state(self):
        s = self.read_state()
        text = json.dumps(s, sort_keys=True)
        if text != self.last_state:
            self.last_state = text
            send_event("state", s)
        return s

    # ---- control ----

    def control(self, cmd, req):
        self.last_change = time.monotonic()
        ctrl = self.controller()
        if ctrl is None:
            raise Exception("no running slideshow")
        if cmd == "next":
            if self.blanked:
                self.unblank(ctrl)
            at_last = ctrl.getNextSlideIndex() < 0
            ctrl.gotoNextEffect()
            if at_last and not req.get("allowEnd"):
                # past the last effect of the last slide LibreOffice shows its end screen: return to the slide
                time.sleep(0.15)
                if ctrl.isPaused():
                    ctrl.resume()
        elif cmd == "previous":
            if self.blanked:
                self.unblank(ctrl)
            ctrl.gotoPreviousEffect()
        elif cmd == "first":
            ctrl.gotoFirstSlide()
        elif cmd == "last":
            ctrl.gotoLastSlide()
        elif cmd == "goto":
            index = int(req.get("index") or 1)
            ctrl.gotoSlideIndex(max(0, index - 1))
        elif cmd == "blank":
            white = bool(req.get("white"))
            ctrl.blankScreen(0xFFFFFF if white else 0x000000)
            self.blanked = 4 if white else 3
        elif cmd == "unblank":
            self.unblank(ctrl)
        elif cmd == "stop":
            self.doc.Presentation.end()
        time.sleep(0.03)
        return self.push_state()

    def unblank(self, ctrl):
        ctrl.resume()
        self.blanked = 0

    # ---- thumbnails ----

    def queue_thumbnails(self, folder, width):
        if not self.doc_alive():
            raise Exception("no presentation open")
        self.thumb_dir = folder
        if width:
            self.thumb_width = int(width)
        os.makedirs(folder, exist_ok=True)
        count = self.doc.DrawPages.getCount()
        current = max(1, self.last_position)
        order = [current, current + 1, current + 2] + list(range(1, count + 1))
        seen = set()
        self.thumb_queue = []
        for i in order:
            if 1 <= i <= count and i not in seen:
                seen.add(i)
                self.thumb_queue.append(i)
        return {"queued": len(self.thumb_queue), "dir": folder}

    def export_next_thumbnail(self):
        if not self.thumb_queue or not self.doc_alive():
            return
        # LibreOffice can crash when it exports an image during a slide change: wait until the slideshow is quiet
        if time.monotonic() - self.last_change < THUMBNAIL_QUIET_TIME:
            return
        i = self.thumb_queue.pop(0)
        path = os.path.join(self.thumb_dir, "slide-%d.png" % i)
        try:
            page = self.doc.DrawPages.getByIndex(i - 1)
            width = self.thumb_width
            height = int(round(width * page.Height / page.Width))
            export = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.drawing.GraphicExportFilter", self.ctx)
            export.setSourceDocument(page)
            filter_data = uno.Any("[]com.sun.star.beans.PropertyValue", (prop("PixelWidth", width), prop("PixelHeight", height)))
            export.filter((prop("URL", uno.systemPathToFileUrl(path)), prop("MediaType", "image/png"), prop("FilterData", filter_data)))
            send_event("thumbnail", {"index": i, "path": path})
        except Exception as err:
            send_event("thumbnail", {"index": i, "path": None, "error": str(err)})

    # ---- shutdown ----

    def quit(self):
        self.close_doc()
        if self.desktop is not None or self.proc:
            self.shutdown_office()


def handle(impress, req):
    cmd = str(req.get("cmd", ""))
    if cmd == "open":
        return impress.open(req.get("path", ""), req.get("readOnly", True) is not False)
    if cmd == "start":
        return impress.start(req.get("slide") or 1)
    if cmd in ("next", "previous", "first", "last", "goto", "blank", "unblank", "stop"):
        return impress.control(cmd, req)
    if cmd == "close":
        impress.close_doc()
        impress.last_state = ""
        return impress.push_state()
    if cmd == "state":
        return impress.read_state()
    if cmd == "info":
        if not impress.doc_alive():
            raise Exception("no presentation open")
        return impress.info()
    if cmd == "thumbnails":
        return impress.queue_thumbnails(str(req.get("dir", "")), req.get("width"))
    if cmd == "ping":
        return "pong"
    raise Exception("unknown command: " + cmd)


def main():
    lines = queue.Queue()

    def reader():
        # UTF-8 whatever the system code page is (file paths with accents)
        for line in open(sys.stdin.fileno(), encoding="utf-8", closefd=False):
            lines.put(line)
        lines.put(None)

    threading.Thread(target=reader, daemon=True).start()
    impress = Impress()
    send_event("ready", {"pid": os.getpid()})

    while True:
        try:
            line = lines.get(timeout=0.15)
        except queue.Empty:
            # idle: push state changes and export thumbnails in the background
            # also once after the document was lost (LibreOffice crashed during a command), so FreeShow hears it closed
            if impress.doc is not None or (impress.last_state and '"state": "closed"' not in impress.last_state):
                try:
                    impress.push_state()
                except Exception:
                    pass
                impress.export_next_thumbnail()
            continue
        if line is None:
            break
        line = line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
        except Exception:
            send({"id": None, "ok": False, "error": "bad json"})
            continue
        if req.get("cmd") == "quit":
            send({"id": req.get("id"), "ok": True, "result": None})
            break
        try:
            send({"id": req.get("id"), "ok": True, "result": handle(impress, req)})
        except Exception as err:
            send({"id": req.get("id"), "ok": False, "error": str(err) or type(err).__name__})

    # FreeShow closed (or asked us to quit): do not leave LibreOffice running
    impress.quit()


if __name__ == "__main__":
    main()
