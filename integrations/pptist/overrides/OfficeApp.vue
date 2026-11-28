<!-- SPDX-License-Identifier: AGPL-3.0-only -->
<template>
  <main class="office-presentation" :aria-busy="busy" :inert="busy">
    <div v-if="failure" class="office-frame-error" role="alert">{{ failure }}</div>
    <template v-if="loaded">
      <Screen v-if="readOnly || screening" />
      <Editor v-else />
    </template>
    <div v-else class="office-frame-loading" role="status">正在打开演示文稿…</div>
    <a v-if="loaded && (readOnly || screening)" class="office-source-link" href="./source.tar.gz" download>PPTist 源码 / AGPL-3.0</a>
  </main>
</template>

<script lang="ts" setup>
import { nextTick, onBeforeUnmount, onMounted, ref, watch } from 'vue'
import { storeToRefs } from 'pinia'
import { useMainStore, useScreenStore, useSlidesStore, useSnapshotStore } from '@/store'
import { db } from '@/utils/database'
import useImport from '@/hooks/useImport'
import useExport from '@/hooks/useExport'
import type { Slide, SlideTheme } from '@/types/slides'
import { CHANNEL, acceptsMessage, canonicalSnapshot } from './office-protocol.mjs'
import Editor from './views/Editor/index.vue'
import Screen from './views/Screen/index.vue'

const token = new URLSearchParams(location.hash.slice(1)).get('token') ?? ''
const slidesStore = useSlidesStore()
const mainStore = useMainStore()
const screenStore = useScreenStore()
const historyStore = useSnapshotStore()
const { screening } = storeToRefs(screenStore)
const { importPPTXFile } = useImport()
const { exportPPTX } = useExport()
const loaded = ref(false)
const readOnly = ref(true)
const busy = ref(false)
const failure = ref('')
let suppressed = 0
let lastSent = ''
let disposed = false
let queue = Promise.resolve()

const send = (message: Record<string, unknown>, transfer: Transferable[] = []) => {
  if (!disposed && window.parent !== window) window.parent.postMessage({ channel: CHANNEL, token, ...message }, location.origin, transfer)
}

const snapshot = () => canonicalSnapshot({
  title: slidesStore.title, slides: slidesStore.slides, theme: slidesStore.theme,
  viewportSize: slidesStore.viewportSize, viewportRatio: slidesStore.viewportRatio,
})

const resetHistory = async () => {
  await db.snapshots.clear()
  historyStore.setSnapshotCursor(-1)
  historyStore.setSnapshotLength(0)
  await historyStore.initSnapshotDatabase()
}

const load = async (input: unknown, viewer: boolean) => {
  const value = canonicalSnapshot(input)
  readOnly.value = viewer
  mainStore.setActiveElementIdList([])
  slidesStore.setTheme(value.theme as SlideTheme)
  slidesStore.setViewportSize(value.viewportSize)
  slidesStore.setViewportRatio(value.viewportRatio)
  slidesStore.setTitle(value.title)
  slidesStore.updateSlideIndex(0)
  slidesStore.setSlides(value.slides as Slide[])
  screenStore.setScreening(viewer)
  loaded.value = true
  await nextTick()
  await resetHistory()
}

const receive = (event: MessageEvent) => {
  if (!acceptsMessage(event, window.parent, location.origin, token)) return
  const request = event.data
  queue = queue.then(async () => {
    if (disposed) return
    const active = document.activeElement
    if (active instanceof HTMLElement) active.blur()
    await nextTick()
    if (disposed) return
    busy.value = true
    suppressed++
    try {
      if (request.type === 'load') await load(request.snapshot, request.readOnly === true)
      else {
        if (!loaded.value) throw new Error('演示文稿尚未就绪。')
        if (request.type === 'import') {
          if (readOnly.value) throw new Error('当前文件为只读，不能导入内容。')
          if (!(request.file instanceof File) || !/\.pptx$/iu.test(request.file.name) || request.file.size > 25 * 1024 * 1024) {
            throw new Error('请选择不超过 25 MiB 的 PPTX 文件。')
          }
          const previous = snapshot()
          try {
            await importPPTXFile([request.file], { cover: true })
            snapshot()
            await resetHistory()
          } catch (error) {
            await load(previous, false)
            throw error
          }
        }
        else if (request.type === 'title') slidesStore.setTitle(String(request.title ?? ''))
        else if (request.type === 'export') {
          snapshot()
          const bytes = await exportPPTX(slidesStore.slides, false, false, true)
          if (!(bytes instanceof ArrayBuffer)) throw new Error('导出未能生成 PPTX 文件。')
          send({ id: request.id, type: 'result', bytes }, [bytes])
          return
        }
      }
      await nextTick()
      const value = snapshot()
      lastSent = JSON.stringify(value)
      failure.value = ''
      send({ id: request.id, type: 'result', snapshot: value })
    } catch (error) {
      const message = error instanceof Error ? error.message : '演示文稿操作未能完成。'
      failure.value = message
      send({ id: request.id, type: 'result', error: message })
    } finally { suppressed--; busy.value = false }
  })
}

const blockBusyKeys = (event: KeyboardEvent) => {
  if (busy.value) { event.preventDefault(); event.stopImmediatePropagation() }
}

watch(() => [slidesStore.slides, slidesStore.theme, slidesStore.viewportSize, slidesStore.viewportRatio, slidesStore.title], async () => {
  await nextTick()
  if (!loaded.value || suppressed || readOnly.value || disposed) return
  try {
    const value = snapshot()
    const signature = JSON.stringify(value)
    if (signature === lastSent) return
    lastSent = signature
    failure.value = ''
    send({ type: 'changed', snapshot: value })
  } catch (error) { failure.value = error instanceof Error ? error.message : '此内容暂不支持保存。' }
}, { deep: true, flush: 'post' })

onMounted(() => {
  if (window.parent === window || token.length < 16) { failure.value = '请从工作台打开演示文稿。'; return }
  window.addEventListener('message', receive)
  window.addEventListener('keydown', blockBusyKeys, true)
  send({ type: 'ready' })
})
onBeforeUnmount(() => { disposed = true; window.removeEventListener('message', receive); window.removeEventListener('keydown', blockBusyKeys, true); db.close() })
</script>

<style lang="scss">
#app, .office-presentation { height: 100%; }
.office-frame-loading { display: grid; place-items: center; height: 100%; color: #68707d; }
.office-presentation { font-family: -apple-system, BlinkMacSystemFont, 'Microsoft YaHei', sans-serif; }
.office-source-link { position: fixed; right: 12px; bottom: 8px; z-index: 9998; color: #777; background: #ffffffdc; padding: 3px 6px; font-size: 10px; }
.office-frame-error { position: fixed; bottom: 0; left: 0; right: 0; z-index: 9999; padding: 9px 15px; color: #9b3427; background: #fff2e9; font-size: 13px; }
</style>
