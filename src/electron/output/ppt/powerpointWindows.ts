// PowerPoint on Windows: live control + slideshow window capture id + slide images for "next slide" previews

import crypto from "crypto"
import fs from "fs"
import path from "path"
import { getMainWindow } from "../.."
import { ToMain } from "../../../types/IPC/ToMain"
import type { PresentationLiveState } from "../../../types/Presentation"
import { getThumbnailFolderPath } from "../../data/thumbnails"
import { sendToMain } from "../../IPC/main"
import { getStore } from "../../data/store"
import { OutputHelper } from "../OutputHelper"
import type { PowerPointInfo, PowerPointState } from "./PowerPointHost"
import { PowerPointHost } from "./PowerPointHost"

const THUMBNAIL_WIDTH = 960

let host: PowerPointHost | null = null
let currentPath = ""
let session = 0
let info: PowerPointInfo | null = null
let live: PresentationLiveState = emptyState()
// busy = requests time out (hostBusy) or PowerPoint rejects calls because a dialog is open (blocked)
let hostBusy = false
let blocked = false

function emptyState(): PresentationLiveState {
    return { provider: "powerpoint", status: "closed", position: 0, slides: 0, clickIndex: 0, clickCount: 0, transitioning: false, windowId: null, thumbnails: [], hidden: [], aspectRatio: 16 / 9, busy: false }
}

function getHost() {
    if (host) return host

    host = new PowerPointHost()
    host.onEvent((msg) => {
        if (msg.event === "state") applyState(msg.data)
        else if (msg.event === "thumbnail") {
            if (!msg.data.path) return
            const thumbnails = [...live.thumbnails]
            thumbnails[msg.data.index - 1] = msg.data.path
            update({ thumbnails })
        }
    })
    host.onBusy((busy) => {
        hostBusy = busy
        update({ busy: hostBusy || blocked })
    })
    return host
}

function applyState(state: PowerPointState) {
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
        .update(filePath + stamp)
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

export async function startPowerPoint(filePath: string, slide = 1) {
    const ppt = getHost()
    session++
    currentPath = filePath
    info = null
    live = emptyState()
    update({ status: "opening" })

    try {
        const opened = await ppt.request<{ slides: number; info: PowerPointInfo }>("open", { path: filePath, readOnly: true })
        info = opened.info

        const folder = thumbnailFolder(filePath)
        const cached = cachedThumbnails(folder, opened.slides)
        update({ slides: opened.slides, hidden: info.hidden || [], aspectRatio: info.width && info.height ? info.width / info.height : 16 / 9, thumbnails: cached })

        const state = await ppt.request<PowerPointState>("start", { slide })
        applyState(state)
        refocusFreeShow()

        if (cached.some((a) => !a)) await ppt.request("thumbnails", { dir: folder, width: THUMBNAIL_WIDTH })
    } catch (err) {
        console.error("PowerPoint:", err)
        update({ status: "error", error: (err as Error).message })
        sendToMain(ToMain.ALERT, "PowerPoint: " + (err as Error).message)
    }
}

export async function controlPowerPoint(action: string, index?: number) {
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

        const state = await host.request<PowerPointState>(action, action === "goto" ? { index } : {})
        applyState(state)
    } catch (err) {
        console.warn("PowerPoint control:", (err as Error).message)
        if ((err as Error).message.includes("not responding")) {
            blocked = true
            update({ busy: true })
        }
    }
}

export function isPowerPointActive() {
    return !!currentPath
}

export function stopPowerPointHost() {
    host?.stop()
    host = null
    currentPath = ""
}

// PowerPoint's slideshow window takes the focus (and covers output windows) when it starts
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
