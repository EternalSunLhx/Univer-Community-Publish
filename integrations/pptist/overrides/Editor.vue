<!-- SPDX-License-Identifier: AGPL-3.0-only -->
<template>
  <div class="pptist-editor">
    <EditorHeader class="layout-header" />
    <div class="layout-content">
      <Thumbnails class="layout-content-left" />
      <div class="layout-content-center">
        <CanvasTool class="center-top" />
        <Canvas class="center-body" :style="{ height: `calc(100% - ${remarkHeight + 40}px)` }" />
        <Remark class="center-bottom" v-model:height="remarkHeight" :style="{ height: `${remarkHeight}px` }" />
      </div>
      <Toolbar class="layout-content-right" />
    </div>
  </div>
  <SelectPanel v-if="showSelectPanel" />
  <SearchPanel v-if="showSearchPanel" />
  <NotesPanel v-if="showNotesPanel" />
  <MarkupPanel v-if="showMarkupPanel" />
  <SymbolPanel v-if="showSymbolPanel" />
  <ChartDataEditorDialog />
  <LatexEditorDialog />
</template>
<script lang="ts" setup>
import { ref } from 'vue'
import { storeToRefs } from 'pinia'
import { useMainStore } from '@/store'
import useGlobalHotkey from '@/hooks/useGlobalHotkey'
import usePasteEvent from '@/hooks/usePasteEvent'
import EditorHeader from './EditorHeader/index.vue'
import Canvas from './Canvas/index.vue'
import CanvasTool from './CanvasTool/index.vue'
import Thumbnails from './Thumbnails/index.vue'
import Toolbar from './Toolbar/index.vue'
import Remark from './Remark/index.vue'
import ChartDataEditorDialog from './ChartDataEditorDialog.vue'
import LatexEditorDialog from './LatexEditorDialog.vue'
import SelectPanel from './SelectPanel.vue'
import SearchPanel from './SearchPanel.vue'
import NotesPanel from './NotesPanel.vue'
import SymbolPanel from './SymbolPanel.vue'
import MarkupPanel from './MarkupPanel.vue'
const { showSelectPanel, showSearchPanel, showNotesPanel, showSymbolPanel, showMarkupPanel } = storeToRefs(useMainStore())
const remarkHeight = ref(40)
useGlobalHotkey()
usePasteEvent()
</script>
<style lang="scss" scoped>
.pptist-editor { height: 100%; }
.layout-header { height: 40px; }
.layout-content { height: calc(100% - 40px); display: flex; }
.layout-content-left { width: 160px; height: 100%; flex-shrink: 0; }
.layout-content-center { width: calc(100% - 160px - 260px); .center-top { height: 40px; } }
.layout-content-right { width: 260px; height: 100%; }
</style>
