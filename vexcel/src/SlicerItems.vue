<script setup lang="ts">
import { ref } from 'vue'
import { t } from '@voffice/shared'
import type { SlicerSelection } from './engine/slicers'

const props = defineProps<{state:SlicerSelection}>()
const emit = defineEmits<{apply:[indexes:number[]]}>()
const selected = ref(props.state.selected.slice())
</script>

<template>
  <form @submit.prevent="emit('apply',selected)">
    <div class="choices">
      <label v-for="(name,i) in state.labels" :key="i"><input v-model="selected" type="checkbox" :value="i"> {{ name }}</label>
    </div>
    <button type="button" class="btn" @click="selected = state.labels.map((_,i) => i)">{{ t('Select All') }}</button>
    <button class="btn" :disabled="!selected.length">{{ t('Apply and refresh on open') }}</button>
  </form>
</template>

<style scoped>
.choices { max-height: 180px; overflow: auto; }
.choices label { display: block; }
</style>
