// One long-running helper process that controls an external presentation program, JSON lines over stdin/stdout.
// Hosts: public/assets/bin/powerpoint-host.ps1 (PowerPoint through COM, Windows) and
// public/assets/bin/libreoffice-host.py (LibreOffice Impress through UNO, run by LibreOffice's own Python).
// Compared to the per-command connectors of the "slideshow" package: commands take ~50 ms, the state is pushed
// on change (no 5 s polling), and slide images are exported for "next slide" previews.

import type { ChildProcessWithoutNullStreams } from "child_process"
import { spawn } from "child_process"
import { app } from "electron"
import path from "path"
import readline from "readline"

export interface HostState {
    state: "closed" | "editing" | "running" | "black" | "white" | "ended"
    position: number
    slides: number
    clickIndex: number
    clickCount: number
    transitioning: boolean
    hwnd: string | null
    name: string
    // the program rejects calls (a dialog is open); the other values are the last known ones
    blocked?: boolean
}

export interface HostPresentationInfo {
    titles: string[]
    notes: string[]
    hidden: boolean[]
    width: number
    height: number
}

type HostEvent = { event: "ready"; data: { pid: number } } | { event: "state"; data: HostState } | { event: "thumbnail"; data: { index: number; path: string | null; error?: string } }
type Listener = (event: HostEvent) => void

interface Timeouts {
    /** show the "not responding" warning after this */
    slow: number
    /** give up on the host process after this */
    dead: number
}

export interface HostConfig {
    /** program name for messages */
    name: string
    command: () => { file: string; args: string[]; env?: NodeJS.ProcessEnv }
    timeouts: Timeouts
    /** commands that take longer (LibreOffice starts slowly) */
    commandTimeouts?: { [cmd: string]: Timeouts }
    /** time the host gets to close the program when FreeShow stops it */
    quitTimeout: number
}

export function hostScriptPath(fileName: string) {
    return path.join(app.getAppPath(), "public", "assets", "bin", fileName).replace(`app.asar${path.sep}`, `app.asar.unpacked${path.sep}`)
}

export class PresentationHost {
    private child: ChildProcessWithoutNullStreams | null = null
    private nextId = 1
    private pending = new Map<number, { resolve: (value: any) => void; reject: (err: Error) => void; slow: NodeJS.Timeout; dead: NodeJS.Timeout }>()
    private slowRequests = new Set<number>()
    private listeners: Listener[] = []
    private busyListeners: ((busy: boolean) => void)[] = []
    private busy = false

    constructor(private config: HostConfig) {}

    get name() {
        return this.config.name
    }

    get running() {
        return !!this.child && this.child.exitCode === null
    }

    onEvent(listener: Listener) {
        this.listeners.push(listener)
    }

    /** true while the program does not answer (usually a dialog is open in it) */
    onBusy(listener: (busy: boolean) => void) {
        this.busyListeners.push(listener)
    }

    start() {
        if (this.running) return
        const { file, args, env } = this.config.command()
        const child = spawn(file, args, { windowsHide: true, env: env ? { ...process.env, ...env } : process.env })
        this.child = child

        readline.createInterface({ input: child.stdout }).on("line", (line) => this.receive(line))
        child.stderr.on("data", (data) => console.warn(`${this.name} host:`, data.toString().trim()))
        child.on("exit", (code) => {
            if (this.child === child) this.child = null
            this.rejectAll(new Error(`${this.name} host exited (${code})`))
        })
        child.on("error", (err) => {
            console.error(`${this.name} host could not start:`, err)
            if (this.child === child) this.child = null
            this.rejectAll(err)
        })
    }

    request<T = any>(cmd: string, args: { [key: string]: any } = {}): Promise<T> {
        this.start()
        const child = this.child
        if (!child) return Promise.reject(new Error(`${this.name} host is not running`))

        const timeouts = this.config.commandTimeouts?.[cmd] || this.config.timeouts
        const id = this.nextId++
        return new Promise<T>((resolve, reject) => {
            const slow = setTimeout(() => {
                this.slowRequests.add(id)
                this.setBusy(true)
            }, timeouts.slow)
            const dead = setTimeout(() => {
                // the host is stuck in a call to the program: restart it
                this.pending.delete(id)
                this.slowRequests.delete(id)
                reject(new Error(`${this.name} did not respond`))
                this.stop()
            }, timeouts.dead)
            this.pending.set(id, { resolve, reject, slow, dead })
            child.stdin.write(JSON.stringify({ id, cmd, ...args }) + "\n")
        })
    }

    stop() {
        const child = this.child
        if (!child) return
        this.child = null
        try {
            child.stdin.write(JSON.stringify({ id: 0, cmd: "quit" }) + "\n")
        } catch {
            // ignore
        }
        setTimeout(() => {
            if (child.exitCode === null) child.kill()
        }, this.config.quitTimeout)
        this.rejectAll(new Error(`${this.name} host stopped`))
    }

    private receive(line: string) {
        let msg: any
        try {
            msg = JSON.parse(line)
        } catch {
            return
        }

        if (msg.event) {
            this.listeners.forEach((listener) => listener(msg as HostEvent))
            return
        }

        const request = this.pending.get(msg.id)
        if (!request) return
        this.pending.delete(msg.id)
        this.slowRequests.delete(msg.id)
        clearTimeout(request.slow)
        clearTimeout(request.dead)
        if (!this.slowRequests.size) this.setBusy(false)

        if (msg.ok) request.resolve(msg.result)
        else request.reject(new Error(msg.error || `${this.name} error`))
    }

    private setBusy(busy: boolean) {
        if (this.busy === busy) return
        this.busy = busy
        this.busyListeners.forEach((listener) => listener(busy))
    }

    private rejectAll(err: Error) {
        this.pending.forEach((request) => {
            clearTimeout(request.slow)
            clearTimeout(request.dead)
            request.reject(err)
        })
        this.pending.clear()
        this.slowRequests.clear()
        this.setBusy(false)
    }
}
