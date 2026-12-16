<script lang="ts">
    import type { OutSlide } from "../../../../types/Show"
    import { presentationData, showsCache } from "../../../stores"
    import { getLayoutRef } from "../../helpers/show"
    import { getStageTextLayoutOffset } from "../stage"
    import { getPresentationLive, getPresentationSlideNumber } from "./presentation"

    export let currentSlide: OutSlide
    export let slideOffset = 0
    export let autoSize = 100

    $: showRef = currentSlide ? getLayoutRef(currentSlide.id) : []

    $: slideIndex = currentSlide && currentSlide.index !== undefined && currentSlide.id !== "temp" ? currentSlide.index : null
    $: customOffset = getStageTextLayoutOffset(showRef, slideOffset, slideIndex)

    $: slideId = customOffset !== null && currentSlide ? showRef[customOffset]?.id || null : null
    $: slide = currentSlide && slideId ? $showsCache[currentSlide.id].slides[slideId] : null
    $: showNotes = slide?.notes ? slide.notes.replaceAll("\n", "<br>") : ""

    // external presentation (PowerPoint, LibreOffice): notes come from the program, as plain text
    $: presentation = getPresentationLive(currentSlide, $presentationData)
    $: presentationSlide = presentation ? getPresentationSlideNumber(presentation, slideOffset) : 0
    $: presentationNotes = presentationSlide ? escapeHTML($presentationData.info?.notes?.[presentationSlide - 1] || "").replace(/\r\n|\r|\n/g, "<br>") : ""

    $: notes = presentation ? presentationNotes : showNotes

    function escapeHTML(text: string) {
        return String(text).replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;")
    }
</script>

{#if slide || presentation}
    <div class="autoFontSize" style="font-size: {autoSize}px;">
        {@html notes}
    </div>
{/if}

<style>
    div {
        font-size: 100px;
        height: 100%;
        display: flex;
        align-items: center;
        justify-content: center;
    }
</style>
