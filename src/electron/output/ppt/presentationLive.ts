// External presentation programs with live control: PowerPoint (Windows, COM) and LibreOffice Impress (UNO).
// Keeps the live state (position, slideshow window capture id, slide images for "next slide" previews)
// and sends it to the frontend. One presentation runs at a time.

import { app } from "electron"
import crypto from "crypto"
import fs from "fs"
import path from "path"
import { getMainWindow } from "../.."
import { ToMain } from "../../../types/IPC/ToMain"
import type { PresentationLiveState, PresentationProvider } from "../../../types/Presentation"
import { getStore } from "../../data/store"
import { getThumbnailFolderPath } from "../../data/thumbnails"
import { sendToMain } from "../../IPC/main"
import { OutputHelper } from "../OutputHelper"
import { getSofficePath } from "./pptToPdf"
import type { HostConfig, HostPresentationInfo, HostState } from "./PresentationHost"
import { hostScriptPath, PresentationHost } from "./PresentationHost"

const THUMBNAIL_WIDTH = 960

const providers: { [key in PresentationProvider]: () => HostConfig } = {
    powerpoint: () => ({
        name: "PowerPoint",
        command: () => ({ file: "powershell.exe", args: ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", hostScriptPath("powerpoint-host.ps1")] }),
        // a modal dialog in PowerPoint blocks every COM call
        timeouts: { slow: 6000, dead: 45000 },
        quitTimeout: 1500
    }),
    libreoffice: () => ({
        name: "LibreOffice",
        command: () => ({
            file: getLibreOfficePython(),
            args: [hostScriptPath("libreoffice-host.py"), "--soffice", getSofficePath(), "--profile", path.join(app.getPath("userData"), "libreoffice")],
            env: { PYTHONIOENCODING: "utf-8", PYTHONDONTWRITEBYTECODE: "1" }
        }),
        timeouts: { slow: 6000, dead: 45000 },
        // LibreOffice takes ~6 s to start, up to ~100 s the first time (new profile)
        commandTimeouts: { open: { slow: 240000, dead: 300000 }, start: { slow: 20000, dead: 60000 }, close: { slow: 20000, dead: 60000 } },
        quitTimeout: 20000
    })
}

// the "uno" module comes with LibreOffice's own Python (Windows, macOS); Linux packages it for the system Python
function getLibreOfficePython() {
    if (process.platform === "win32") return path.join(path.dirname(getSofficePath()), "python.exe")
    if (process.platform === "darwin") return "/Applications/LibreOffice.app/Contents/Resources/python"
    return "python3"
}

export function isLibreOfficeLiveAvailable() {
    // the slideshow window is captured by its window handle, which is Windows only for now
    if (process.platform !== "win32") return false
    const python = getLibreOfficePython()
    return fs.existsSync(getSofficePath()) && fs.existsSync(python)
}

const hosts: { [key in PresentationProvider]?: PresentationHost } = {}
let provider: PresentationProvider = "powerpoint"
let currentPath = ""
let session = 0
let info: HostPresentationInfo | null = null
let live: PresentationLiveState = emptyState()
// busy = requests time out (hostBusy) or the program rejects calls because a dialog is open (blocked)
let hostBusy = false
let blocked = false

function emptyState(): PresentationLiveState {
    return { provider, status: "closed", position: 0, slides: 0, clickIndex: 0, clickCount: 0, transitioning: false, windowId: null, thumbnails: [], hidden: [], aspectRatio: 16 / 9, busy: false }
}

function getHost(id: PresentationProvider) {
    const existing = hosts[id]
    if (existing) return existing

    const host = new PresentationHost(providers[id]())
    // events of a host that is not the current provider (still closing its presentation) are ignored
    host.onEvent((msg) => {
        if (id !== provider) return
        if (msg.event === "state") applyState(msg.data)
        else if (msg.event === "thumbnail") {
            if (!msg.data.path) return
            const thumbnails = [...live.thumbnails]
            thumbnails[msg.data.index - 1] = msg.data.path
            update({ thumbnails })
        }
    })
    host.onBusy((busy) => {
        if (id !== provider) return
        hostBusy = busy
        update({ busy: hostBusy || blocked })
    })
    hosts[id] = host
    return host
}

function applyState(state: HostState) {
    if (!state) return
    blocked = !!state.blocked
    const windowId = state.hwnd ? `window:${state.hwnd}:0` : null
    update({
        busy: hostBusy || blocked,
        status: state.state,
        position: state.position || live.position,
        slides: state.slides || live.slides,
        clickIndex: state.clickIndex,
        clickCount: state.clickCount,
        transitioning: state.transitioning,
        windowId: state.state === "closed" || state.state === "editing" ? null : windowId || live.windowId
    })
}

function update(changes: Partial<PresentationLiveState>) {
    live = { ...live, ...changes }
    send()
}

function send() {
    if (!currentPath) return
    sendToMain(ToMain.PRESENTATION_STATE, {
        id: currentPath,
        // "stat" + "info" keep the existing frontend parts (slide counter in the output preview) working
        stat: { state: live.status === "running" ? "viewing" : live.status, position: live.position, slides: live.slides },
        info: { titles: info?.titles || [], notes: info?.notes || [] },
        live
    })
}

function thumbnailFolder(filePath: string) {
    let stamp = ""
    try {
        stamp = fs.statSync(filePath).mtimeMs.toString()
    } catch {
        // ignore
    }
    const hash = crypto
        .createHash("sha1")
        .update(provider + filePath + stamp)
        .digest("hex")
        .slice(0, 16)
    return path.join(getThumbnailFolderPath(), "presentations", hash)
}

// existing exported images of an unchanged file can be shown at once
function cachedThumbnails(folder: string, slides: number) {
    const list: (string | null)[] = []
    for (let i = 1; i <= slides; i++) {
        const file = path.join(folder, `slide-${i}.png`)
        list.push(fs.existsSync(file) ? file : null)
    }
    return list
}

export async function startLivePresentation(id: PresentationProvider, filePath: string, slide = 1) {
    // another program is showing a presentation: close it
    if (currentPath && provider !== id) hosts[provider]?.request("close").catch((err) => console.warn("Closing presentation:", (err as Error).message))

    provider = id
    const host = getHost(id)
    session++
    currentPath = filePath
    info = null
    hostBusy = false
    blocked = false
    live = emptyState()
    update({ status: "opening" })

    try {
        const opened = await host.request<{ slides: number; info: HostPresentationInfo }>("open", { path: filePath, readOnly: true })
        info = opened.info

        const folder = thumbnailFolder(filePath)
        const cached = cachedThumbnails(folder, opened.slides)
        update({ slides: opened.slides, hidden: info.hidden || [], aspectRatio: info.width && info.height ? info.width / info.height : 16 / 9, thumbnails: cached })

        const state = await host.request<HostState>("start", { slide })
        applyState(state)
        refocusFreeShow()

        if (cached.some((a) => !a)) await host.request("thumbnails", { dir: folder, width: THUMBNAIL_WIDTH })
    } catch (err) {
        console.error(`${host.name}:`, err)
        update({ status: "error", error: (err as Error).message })
        sendToMain(ToMain.ALERT, `${host.name}: ${(err as Error).message}`)
    }
}

export async function controlLivePresentation(action: string, index?: number) {
    const host = hosts[provider]
    if (!host?.running || !currentPath) return

    try {
        if (action === "stop") {
            const stoppedSession = session
            await host.request("close")
            // a new presentation may have been started meanwhile (also the same file again)
            if (session !== stoppedSession) return
            update({ status: "closed", windowId: null })
            currentPath = ""
            live = emptyState()
            return
        }

        const state = await host.request<HostState>(action, action === "goto" ? { index } : {})
        applyState(state)
    } catch (err) {
        console.warn(`${host.name} control:`, (err as Error).message)
        if ((err as Error).message.includes("not responding")) {
            blocked = true
            update({ busy: true })
        }
    }
}

export function isLivePresentationActive() {
    return !!currentPath
}

export function stopPresentationHosts() {
    Object.values(hosts).forEach((host) => host?.stop())
    Object.keys(hosts).forEach((key) => delete hosts[key as PresentationProvider])
    currentPath = ""
}

// the slideshow window takes the focus (and covers output windows) when it starts
function refocusFreeShow() {
    setTimeout(() => {
        // stage displays first, so an audience output sharing their screen ends up on top
        const outputs = OutputHelper.getAllOutputs().filter((output) => output.window && !output.window.isDestroyed() && output.window.isVisible())
        const outputSettings = (getStore("SETTINGS") as { outputs?: { [id: string]: { stageOutput?: string } } }).outputs || {}
        const isStage = (id: string) => !!outputSettings[id]?.stageOutput
        outputs.sort((a, b) => Number(isStage(b.id)) - Number(isStage(a.id))).forEach((output) => output.window.moveTop())

        const main = getMainWindow()
        if (!main) return
        main.setAlwaysOnTop(true)
        main.focus()
        main.setAlwaysOnTop(false)
    }, 300)
}
