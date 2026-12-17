<script lang="ts">
    // A slide of an external presentation (PowerPoint, LibreOffice, any window): offset 0 = the live slideshow window, other offsets = slide images
    import type { OutSlide } from "../../../../types/Show"
    import type { StageItem } from "../../../../types/Stage"
    import { presentationData } from "../../../stores"
    import { translateText } from "../../../utils/language"
    import Icon from "../../helpers/Icon.svelte"
    import { encodeFilePath } from "../../helpers/media"
    import Window from "../../output/Window.svelte"
    import { getPresentationLive, getPresentationSlideNumber } from "./presentation"

    export let currentSlide: OutSlide | null
    export let stageItem: StageItem
    export let slideOffset = 0
    export let edit = false

    $: live = getPresentationLive(currentSlide, $presentationData)
    $: slideNumber = live ? getPresentationSlideNumber(live, slideOffset) : 0
    $: image = live && slideNumber ? live.thumbnails?.[slideNumber - 1] || "" : ""
    $: liveWindow = live && slideOffset === 0 && stageItem.presentation?.liveVideo !== false ? currentSlide?.screen?.id || live.windowId || "" : ""
    // "Other program" (any window) has no slide list: only the live window can be shown
    $: hasSlides = live?.capabilities?.slides !== false
    $: ended = !!live && hasSlides && !slideNumber && slideOffset > 0
    $: blanked = live?.status === "black" || live?.status === "white"
</script>

<div class="presentation_slide">
    {#if !live}
        {#if edit}
            <div class="placeholder">
                <Icon id="ppt" size={4} white />
                <p>{translateText("items.presentation_slide")}{slideOffset ? ` ${slideOffset > 0 ? "+" : ""}${slideOffset}` : ""}</p>
            </div>
        {/if}
    {:else if liveWindow}
        <Window id={liveWindow} style="width: 100%;height: 100%;object-fit: contain;" />
    {:else if image}
        <img src={encodeFilePath(image)} alt="Slide {slideNumber}" draggable={false} />
    {:else if ended}
        <p class="text">{translateText("presentation_control.end_of_show")}</p>
    {:else if slideNumber && hasSlides}
        <p class="text">{slideNumber}</p>
    {/if}

    {#if live && slideOffset === 0 && blanked}
        <div class="blanked" style="background-color: {live.status === 'white' ? 'white' : 'black'};"></div>
    {/if}

    {#if live && hasSlides && slideNumber && stageItem.presentation?.showNumber}
        <div class="number">{slideNumber} / {live.slides}</div>
    {/if}
</div>

<style>
    .presentation_slide {
        position: relative;
        width: 100%;
        height: 100%;
        display: flex;
        align-items: center;
        justify-content: center;
        overflow: hidden;
    }

    img {
        width: 100%;
        height: 100%;
        object-fit: contain;
    }

    .text {
        font-size: 60px;
        opacity: 0.7;
    }

    .placeholder {
        display: flex;
        flex-direction: column;
        align-items: center;
        gap: 10px;
        font-size: 50px;
        opacity: 0.5;
    }

    .blanked {
        position: absolute;
        inset: 0;
    }

    .number {
        position: absolute;
        bottom: 10px;
        left: 50%;
        transform: translateX(-50%);
        font-size: 36px;
        padding: 2px 14px;
        border-radius: 12px;
        background-color: rgba(0, 0, 0, 0.6);
    }
</style>
