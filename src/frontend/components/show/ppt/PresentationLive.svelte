<script lang="ts">
    // Presenter view for an external presentation program (PowerPoint on Windows, LibreOffice):
    // live capture of the slideshow window, next slide preview, controls, and a slide strip to jump to any slide.
    import { afterUpdate } from "svelte"
    import { Main } from "../../../../types/IPC/Main"
    import type { PresentationKeyMode, PresentationLiveState } from "../../../../types/Presentation"
    import { sendMain } from "../../../IPC/main"
    import { outLocked, special } from "../../../stores"
    import { translateText } from "../../../utils/language"
    import Icon from "../../helpers/Icon.svelte"
    import { encodeFilePath } from "../../helpers/media"
    import Button from "../../inputs/Button.svelte"
    import { clearSlide } from "../../output/clear"
    import Window from "../../output/Window.svelte"
    import Center from "../../system/Center.svelte"

    export let live: PresentationLiveState
    export let titles: string[] = []
    export let notes: string[] = []

    function control(action: string, index?: number) {
        if ($outLocked) return
        // clearing the output also stops the presentation (see helpers/output.ts)
        if (action === "stop") return clearSlide()
        sendMain(Main.PRESENTATION_CONTROL, { action, index, keyMode: isWindow ? keyMode : undefined })
    }

    // "Other program" (any window): no slide list or images, keys are sent to the window
    $: caps = live.capabilities || { slides: true, thumbnails: true, control: true, chooseWindow: false }
    $: isWindow = caps.chooseWindow
    $: keyMode = ($special.presentationKeyMode || "post") as PresentationKeyMode
    function setKeyMode(mode: PresentationKeyMode) {
        special.update((a) => {
            a.presentationKeyMode = mode
            return a
        })
    }
    let gotoValue = ""
    function gotoSlide() {
        const index = parseInt(gotoValue)
        if (index > 0) control("goto", index)
        gotoValue = ""
    }

    $: position = live.position || 1
    $: ended = live.status === "ended"
    $: blanked = live.status === "black" || live.status === "white"
    $: moreClicks = live.clickIndex < live.clickCount
    $: nextSlide = getNextSlide(position, live.slides, live.hidden)
    $: nextImage = nextSlide ? live.thumbnails[nextSlide - 1] : null
    $: aspect = live.aspectRatio || 16 / 9

    function getNextSlide(current: number, count: number, hidden: boolean[]) {
        for (let i = current + 1; i <= count; i++) {
            if (!hidden?.[i - 1]) return i
        }
        return 0
    }

    // keep the current slide visible in the strip
    let strip: HTMLDivElement | undefined
    let scrolledTo = 0
    afterUpdate(() => {
        if (!strip || scrolledTo === position) return
        scrolledTo = position
        const elem = strip.querySelector<HTMLElement>(`[data-slide="${position}"]`)
        elem?.scrollIntoView({ behavior: "smooth", block: "nearest", inline: "center" })
    })
</script>

<div class="live">
    {#if live.busy}
        <div class="warning">
            <Icon id="warning" right white />
            {translateText("presentation_control.not_responding")}
        </div>
    {/if}

    <div class="main">
        <div class="current">
            {#if caps.slides}
                <p class="label">{translateText("presentation_control.current")}: {position} / {live.slides}{live.transitioning ? " …" : ""}</p>
            {:else}
                <p class="label">{translateText("presentation_control.current")}: {live.windowName || ""}</p>
            {/if}
            <div class="frame" style="aspect-ratio: {aspect};">
                {#if live.windowId}
                    <Window id={live.windowId} class="media" style="width: 100%;height: 100%;pointer-events: none;position: absolute;object-fit: contain;" />
                {:else}
                    <Center faded>{translateText("presentation_control.waiting_window")}</Center>
                {/if}
                {#if blanked}
                    <div class="blanked">{translateText("presentation_control.black_screen")}</div>
                {/if}
            </div>
        </div>

        <div class="side">
            {#if caps.slides}
                <p class="label">{translateText("presentation_control.next")}{nextSlide ? `: ${nextSlide}` : ""}</p>
                <div class="frame small" style="aspect-ratio: {aspect};">
                    {#if ended || (!nextSlide && !moreClicks)}
                        <Center faded>{translateText("presentation_control.end_of_show")}</Center>
                    {:else if nextImage}
                        <img src={encodeFilePath(nextImage)} alt="Slide {nextSlide}" draggable={false} />
                    {:else if nextSlide}
                        <Center faded>{nextSlide}</Center>
                    {/if}
                </div>
            {/if}

            {#if isWindow}
                <Button on:click={() => control("detach")} dark>
                    <Icon id="swap" right />
                    {translateText("presentation_control.change_window")}
                </Button>
            {/if}

            {#if !caps.control}
                <p class="hint">{translateText("presentation_control.no_control")}</p>
            {:else}
                <div class="buttons">
                    <Button on:click={() => control("previous")} title={translateText("media.previous")} dark center>
                        <Icon id="previous" size={1.6} white />
                    </Button>
                    <Button on:click={() => control("next")} title={translateText("media.next")} dark center disabled={ended}>
                        <Icon id="next" size={1.6} white />
                    </Button>
                    <Button on:click={() => control(blanked ? "unblank" : "blank")} title={translateText("presentation_control.black_screen")} active={blanked} dark center>
                        <Icon id="screen" size={1.2} white={!blanked} />
                    </Button>
                    <Button on:click={() => control("stop")} title={translateText("media.stop")} dark center redHover>
                        <Icon id="stop" size={1.2} white />
                    </Button>
                </div>

                {#if isWindow}
                    <form class="goto" on:submit|preventDefault={gotoSlide}>
                        <input type="number" min="1" placeholder={translateText("presentation_control.go_to_slide")} bind:value={gotoValue} />
                        <Button dark center title={translateText("presentation_control.go_to_slide")}>
                            <Icon id="next" white />
                        </Button>
                    </form>

                    <div class="keymode">
                        <p class="label"><Icon id="keyboard" right />{translateText("presentation_control.key_mode")}</p>
                        <div class="buttons">
                            <Button on:click={() => setKeyMode("post")} active={keyMode === "post"} dark center>{translateText("presentation_control.key_mode_post")}</Button>
                            <Button on:click={() => setKeyMode("focus")} active={keyMode === "focus"} dark center>{translateText("presentation_control.key_mode_focus")}</Button>
                        </div>
                        <p class="hint">{translateText("presentation_control.key_mode_tip")}</p>
                    </div>
                {/if}
            {/if}

            {#if moreClicks && !ended}
                <p class="click">{translateText("presentation_control.next_animation", null, [String(live.clickIndex + 1), String(live.clickCount)])}</p>
            {/if}

            {#if titles[position - 1] || notes[position - 1]}
                <div class="notes">
                    {#if titles[position - 1]}<b>{titles[position - 1]}</b>{/if}
                    {#if notes[position - 1]}<p>{notes[position - 1]}</p>{/if}
                </div>
            {/if}
        </div>
    </div>

    <div class="strip" class:none={!caps.slides} bind:this={strip}>
        {#each Array(caps.slides ? live.slides : 0) as _, i}
            {@const index = i + 1}
            <button class="thumb" class:active={index === position} class:hidden={live.hidden?.[i]} data-slide={index} style="aspect-ratio: {aspect};" on:click={() => control("goto", index)}>
                {#if live.thumbnails[i]}
                    <img src={encodeFilePath(live.thumbnails[i] || "")} alt="Slide {index}" draggable={false} loading="lazy" />
                {/if}
                <span class="number">{index}{live.hidden?.[i] ? ` (${translateText("presentation_control.hidden_slide")})` : ""}</span>
            </button>
        {/each}
    </div>
</div>

<style>
    .live {
        display: flex;
        flex-direction: column;
        width: 100%;
        height: 100%;
        overflow: hidden;
    }

    .warning {
        display: flex;
        align-items: center;
        padding: 6px 10px;
        background-color: rgb(170 70 0 / 0.8);
    }

    .main {
        display: flex;
        flex: 1;
        gap: 10px;
        padding: 10px;
        min-height: 0;
    }

    .current {
        display: flex;
        flex-direction: column;
        flex: 3;
        min-width: 0;
        min-height: 0;
    }
    .side {
        display: flex;
        flex-direction: column;
        flex: 1.3;
        gap: 6px;
        min-width: 0;
        overflow-y: auto;
    }

    .label {
        opacity: 0.7;
        font-size: 0.85em;
        padding-bottom: 4px;
    }
    .click {
        font-size: 0.85em;
        color: var(--secondary);
    }
    .hint {
        font-size: 0.8em;
        opacity: 0.7;
        white-space: normal;
    }

    .goto {
        display: flex;
        gap: 4px;
    }
    .goto input {
        flex: 1;
        min-width: 0;
        padding: 6px 8px;
        border: none;
        background-color: var(--primary-darker);
        color: var(--text);
        font-family: inherit;
        font-size: inherit;
    }

    .keymode {
        display: flex;
        flex-direction: column;
        gap: 4px;
        margin-top: 6px;
    }
    .keymode .label {
        display: flex;
        align-items: center;
    }

    .frame {
        position: relative;
        max-width: 100%;
        max-height: 100%;
        background-color: black;
        overflow: hidden;
    }
    .current .frame {
        flex: 1;
        margin: 0 auto;
    }
    .frame img {
        width: 100%;
        height: 100%;
        object-fit: contain;
    }

    .blanked {
        position: absolute;
        inset: 0;
        display: flex;
        align-items: center;
        justify-content: center;
        background-color: rgb(0 0 0 / 0.75);
        font-weight: bold;
    }

    .buttons {
        display: flex;
        gap: 4px;
    }
    .buttons :global(button) {
        flex: 1;
        padding: 8px;
    }

    .notes {
        font-size: 0.85em;
        white-space: pre-wrap;
        overflow-y: auto;
        background-color: var(--primary-darker);
        padding: 6px 8px;
    }

    .strip {
        display: flex;
        gap: 6px;
        padding: 6px 10px 10px;
        overflow-x: auto;
        height: 22%;
        min-height: 70px;
        max-height: 140px;
        background-color: var(--primary-darkest);
    }
    .strip.none {
        display: none;
    }
    .thumb {
        position: relative;
        height: 100%;
        flex-shrink: 0;
        padding: 0;
        border: 2px solid transparent;
        background-color: black;
        cursor: pointer;
        color: inherit;
        font-family: inherit;
    }
    .thumb:hover {
        filter: brightness(1.15);
    }
    .thumb.active {
        border-color: var(--secondary);
    }
    .thumb.hidden {
        opacity: 0.45;
    }
    .thumb img {
        width: 100%;
        height: 100%;
        object-fit: contain;
    }
    .thumb .number {
        position: absolute;
        bottom: 0;
        left: 0;
        padding: 0 5px;
        font-size: 0.75em;
        background-color: rgb(0 0 0 / 0.6);
    }
</style>
