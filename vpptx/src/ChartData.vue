<script setup lang="ts">
import { computed, ref } from 'vue'
import { VoDialog, t } from '@voffice/shared'
import type { ChartPreview } from './engine/charts'

const props = defineProps<{chart:ChartPreview; shared:boolean}>()
const emit = defineEmits<{close:[]; apply:[values:number[][],order:number[]]}>()
const order = ref(props.chart.series.map((_,i) => i))
function move(i:number,delta:number) {
  const [item] = order.value.splice(i,1)
  order.value.splice(i+delta,0,item)
}
const columns = ref(props.chart.series.map(s => s.values.map(String)))
const rows = Math.max(...columns.value.map(c => c.length))
const valid = computed(() => columns.value.every(c => c.every(v => v.trim() && Number.isFinite(Number(v)))))
function apply() {
  if (valid.value) emit('apply',columns.value.map(c => c.map(Number)),order.value)
}
</script>

<template>
  <VoDialog :title="t('Edit Chart Data')" :width="540" @close="emit('close')">
    <p v-if="shared">{{ t('Changes apply to every slide sharing this chart.') }}</p>
    <div class="values">
      <table>
        <thead><tr><th>{{ t('Category') }}</th><th v-for="(j,k) in order" :key="j">{{ chart.series[j].name || j+1 }}
          <div v-if="chart.reorderable">
            <button class="btn" :disabled="!k" :aria-label="t('Move series left')" @click="move(k,-1)">←</button>
            <button class="btn" :disabled="k === order.length-1" :aria-label="t('Move series right')" @click="move(k,1)">→</button>
          </div>
        </th></tr></thead>
        <tbody><tr v-for="i in rows" :key="i">
          <th>{{ chart.categories[i-1] || i }}</th>
          <td v-for="j in order" :key="j">
            <input v-if="i <= columns[j].length" v-model="columns[j][i-1]" :aria-label="`${chart.series[j].name || j+1}: ${chart.categories[i-1] || i}`" @keydown.enter="apply">
          </td>
        </tr></tbody>
      </table>
    </div>
    <p v-if="!valid" role="alert">{{ t('Enter a number in each cell.') }}</p>
    <template #foot>
      <button class="btn primary" :disabled="!valid" @click="apply">{{ t('OK') }}</button>
      <button class="btn" @click="emit('close')">{{ t('Cancel') }}</button>
    </template>
  </VoDialog>
</template>

<style scoped>
.values { overflow:auto; max-height:50vh; }
.values input { width:100px; }
</style>
