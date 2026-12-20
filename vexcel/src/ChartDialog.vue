<script setup lang="ts">
import { ref } from 'vue'
import { VoDialog, t } from '@voffice/shared'
import type { Chart, Sheet } from './engine/model'
import { chartRange } from './engine/charts'

const props = defineProps<{ chart: Chart; index: number; sheet: Sheet }>()
const emit = defineEmits<{ close: []; apply: [title: string, type: Chart['type'], chart:Chart]; remove: [] }>()
const title = ref(props.chart.title || '')
const type = ref(props.chart.type)
const range = ref(''), error = ref(false)
function apply() {
  try {
    const chart = range.value.trim() ? chartRange(props.sheet,props.chart,range.value) : props.chart
    emit('apply',title.value,type.value,chart)
  } catch (e) {
    if (!(e instanceof RangeError)) throw e
    error.value = true
  }
}
</script>

<template>
  <VoDialog :title="t('Chart')" :width="360" @close="emit('close')">
    <label>{{ t('Chart Title') }} <input v-model="title" @keydown.enter="apply" /></label>
    <template v-if="!chart.part || chart.rangeEditable">
      <p><label>{{ t('New data range') }} <input v-model="range" placeholder="A1:B10" @keydown.enter="apply" /></label></p>
      <p>{{ t('Include headers and categories on this sheet. Leave blank to keep the current data.') }}</p>
      <p v-if="chart.part">{{ t('Required data columns') }}: {{ chart.series.length }}</p>
      <p v-if="error" role="alert">{{ t('Check the range and number of columns.') }}</p>
    </template>
    <p v-if="!chart.part"><label>{{ t('Chart Type') }} <select v-model="type">
      <option value="bar">{{ t('Clustered Column') }}</option><option value="line">{{ t('Line') }}</option>
    </select></label></p>
    <template #foot>
      <button v-if="!chart.part && index >= 0" class="btn" @click="emit('remove')">{{ t('Delete') }}</button>
      <button class="btn primary" @click="apply">{{ t('OK') }}</button>
      <button class="btn" @click="emit('close')">{{ t('Cancel') }}</button>
    </template>
  </VoDialog>
</template>
