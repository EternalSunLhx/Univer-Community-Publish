<!-- SPDX-License-Identifier: AGPL-3.0-only -->
<template>
  <header class="office-ppt-header">
    <span>演示编辑</span><span class="header-spacer"></span>
    <button type="button" @click="enterScreeningFromStart()">从头放映</button>
    <button type="button" @click="enterScreening()">从当前页放映</button>
    <a href="./source.tar.gz" download>源码 / AGPL-3.0</a>
    <a href="./THIRD-PARTY-NOTICES.txt" target="_blank" rel="noopener noreferrer">第三方许可</a>
    <a href="https://github.com/pipipi-pikachu/PPTist" target="_blank" rel="noopener noreferrer">PPTist © pipipi-pikachu</a>
  </header>
</template>
<script lang="ts" setup>
import useScreening from '@/hooks/useScreening'
const { enterScreening, enterScreeningFromStart } = useScreening()
</script>
<style lang="scss" scoped>
.office-ppt-header { display: flex; align-items: center; gap: 14px; padding: 0 14px; border-bottom: 1px solid #e4e7ed; font-size: 12px; }
.header-spacer { flex: 1; }
button { border: 0; background: transparent; font: inherit; cursor: pointer; color: #9e4935; }
a { color: #727985; text-decoration: none; }
</style>
