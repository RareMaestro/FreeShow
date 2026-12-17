<script lang="ts">
    // "Other program": the user starts the slideshow in any program and picks its window here.
    // The pick is saved in the project item (like the old window capture), so it is picked again next time.
    import { onDestroy, onMount } from "svelte"
    import { Main } from "../../../../types/IPC/Main"
    import { requestMain, sendMain } from "../../../IPC/main"
    import { activeProject, outLocked, outputs, projects, special } from "../../../stores"
    import { translateText } from "../../../utils/language"
    import Icon from "../../helpers/Icon.svelte"
    import Button from "../../inputs/Button.svelte"
    import Window from "../../output/Window.svelte"
    import Center from "../../system/Center.svelte"

    export let path: string

    type CaptureWindow = { name: string; id: string }
    let windows: CaptureWindow[] = []
    let loaded = false

    $: savedName = $projects[$activeProject || ""]?.shows?.find((a) => a.id === path)?.data?.screenName as string | undefined

    let refreshTimer: NodeJS.Timeout | null = null
    onMount(refresh)
    onDestroy(() => {
        if (refreshTimer) clearTimeout(refreshTimer)
    })

    // the list is refreshed while the picker is open, so a slideshow window started meanwhile shows up
    async function refresh() {
        if (refreshTimer) clearTimeout(refreshTimer)
        const list: CaptureWindow[] = (await requestMain(Main.GET_WINDOWS)) || []
        // FreeShow's own windows (main window, outputs) are no slideshow
        const ownNames = Object.values($outputs).map((a) => a.name)
        windows = list.filter((a) => a.name && !a.name.startsWith("FreeShow") && !ownNames.includes(a.name))
        loaded = true

        const saved = savedName ? windows.find((a) => a.name === savedName) : null
        if (saved) return pick(saved, false)

        refreshTimer = setTimeout(refresh, 2500)
    }

    function pick(window: CaptureWindow, save = true) {
        if ($outLocked) return
        if (refreshTimer) clearTimeout(refreshTimer)

        if (save) {
            projects.update((a) => {
                const item = a[$activeProject || ""]?.shows?.find((a) => a.id === path)
                if (item) item.data = { ...(item.data || {}), screenName: window.name }
                return a
            })
        }

        sendMain(Main.PRESENTATION_CONTROL, { action: "attach", windowId: window.id, windowName: window.name, keyMode: $special.presentationKeyMode || "post" })
    }

    function openFile() {
        sendMain(Main.PRESENTATION_CONTROL, { action: "open_file" })
    }
</script>

<div class="picker">
    <div class="top">
        <p>{translateText("presentation_control.other_program_hint")}</p>
        <Button on:click={openFile} dark>
            <Icon id="launch" right />
            {translateText("presentation_control.open_file")}
        </Button>
        <Button on:click={refresh} title={translateText("presentation_control.refresh_windows")} dark>
            <Icon id="refresh" />
        </Button>
    </div>

    {#if !loaded}
        <Center faded>{translateText("remote.loading")}</Center>
    {:else if !windows.length}
        <Center faded>{translateText("presentation_control.no_windows")}</Center>
    {:else}
        <div class="list">
            {#each windows as window (window.id)}
                <button class="window" on:click={() => pick(window)} title={window.name}>
                    <div class="preview">
                        <Window id={window.id} class="media" style="width: 100%;height: 100%;pointer-events: none;position: absolute;object-fit: contain;" />
                    </div>
                    <p>{window.name}</p>
                </button>
            {/each}
        </div>
    {/if}
</div>

<style>
    .picker {
        display: flex;
        flex-direction: column;
        width: 100%;
        height: 100%;
        overflow: hidden;
    }

    .top {
        display: flex;
        align-items: center;
        gap: 8px;
        padding: 8px 10px;
        background-color: var(--primary-darkest);
    }
    .top p {
        flex: 1;
        white-space: normal;
    }

    .list {
        display: grid;
        grid-template-columns: repeat(auto-fill, minmax(260px, 1fr));
        gap: 10px;
        padding: 10px;
        overflow-y: auto;
    }

    .window {
        display: flex;
        flex-direction: column;
        padding: 0;
        border: 2px solid transparent;
        background-color: var(--primary-darker);
        color: inherit;
        font-family: inherit;
        cursor: pointer;
    }
    .window:hover,
    .window:focus-visible {
        border-color: var(--secondary);
    }

    .preview {
        position: relative;
        width: 100%;
        aspect-ratio: 16 / 9;
        background-color: black;
    }

    .window p {
        padding: 4px 6px;
        overflow: hidden;
        text-overflow: ellipsis;
        white-space: nowrap;
        text-align: start;
    }
</style>
