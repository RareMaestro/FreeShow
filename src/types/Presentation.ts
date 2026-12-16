// Live state of an external presentation program (PowerPoint, LibreOffice) controlled by FreeShow
export type PresentationProvider = "powerpoint" | "libreoffice"

export interface PresentationLiveState {
    provider: PresentationProvider
    /** closed | opening | editing | running | black | white | ended | error */
    status: string
    position: number
    slides: number
    /** animation steps on the current slide */
    clickIndex: number
    clickCount: number
    transitioning: boolean
    /** desktop capture id of the slideshow window ("window:<hwnd>:0") */
    windowId: string | null
    /** exported slide images, index 0 = slide 1 */
    thumbnails: (string | null)[]
    hidden: boolean[]
    aspectRatio: number
    /** the program does not respond (e.g. a dialog is open in it) */
    busy: boolean
    error?: string
}

export type PresentationAction = "next" | "previous" | "first" | "last" | "goto" | "blank" | "unblank" | "stop"
