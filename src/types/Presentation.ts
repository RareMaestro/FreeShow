// Live state of an external presentation program (PowerPoint, LibreOffice, or any other program's window) controlled by FreeShow
export type PresentationProvider = "powerpoint" | "libreoffice" | "window"

/** what a provider can do: PowerPoint/LibreOffice everything, "window" (any program) only capture + keys */
export interface PresentationCapabilities {
    /** slide count, current position, titles/notes */
    slides: boolean
    /** exported slide images (next slide preview, slide strip) */
    thumbnails: boolean
    /** next/previous/goto/black can be sent to the program */
    control: boolean
    /** the user picks the slideshow window */
    chooseWindow: boolean
}

export interface PresentationLiveState {
    provider: PresentationProvider
    capabilities: PresentationCapabilities
    /** closed | opening | choosing (pick a window) | editing | running | black | white | ended | error */
    status: string
    position: number
    slides: number
    /** animation steps on the current slide */
    clickIndex: number
    clickCount: number
    transitioning: boolean
    /** desktop capture id of the slideshow window ("window:<hwnd>:0") */
    windowId: string | null
    /** title of the captured window */
    windowName?: string
    /** exported slide images, index 0 = slide 1 */
    thumbnails: (string | null)[]
    hidden: boolean[]
    aspectRatio: number
    /** the program does not respond (e.g. a dialog is open in it) */
    busy: boolean
    /** "window" provider: how keys reach the program */
    keyMode?: PresentationKeyMode
    error?: string
}

/** post = keys sent to the window in the background; focus = the window is brought to the front for each key */
export type PresentationKeyMode = "post" | "focus"

export type PresentationAction = "next" | "previous" | "first" | "last" | "goto" | "blank" | "unblank" | "stop" | "attach" | "detach" | "open_file"
