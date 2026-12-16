// Stage items for an external presentation program (PowerPoint, LibreOffice) shown on an output
import type { OutSlide } from "../../../../types/Show"
import type { PresentationLiveState } from "../../../../types/Presentation"

/** live state of the presentation on this output slide, if it is one */
export function getPresentationLive(currentSlide: OutSlide | null | undefined, presentationData: any): PresentationLiveState | null {
    if (currentSlide?.type !== "ppt" || !presentationData?.live) return null
    if (presentationData.id !== currentSlide.id) return null
    return presentationData.live
}

/** slide number (1-based) at an offset from the current slide, skipping hidden slides; 0 = before the start / past the end */
export function getPresentationSlideNumber(live: PresentationLiveState, offset: number) {
    const count = live.slides || 0
    let slide = live.status === "ended" ? count + 1 : live.position || 1
    if (!offset) return slide >= 1 && slide <= count ? slide : 0

    const step = offset > 0 ? 1 : -1
    let remaining = Math.abs(offset)
    while (remaining > 0) {
        slide += step
        if (slide < 1 || slide > count) return 0
        if (!live.hidden?.[slide - 1]) remaining--
    }
    return slide
}
