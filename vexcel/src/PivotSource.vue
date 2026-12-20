<script setup lang="ts">
import { ref, watch } from 'vue'
import { t } from '@voffice/shared'
import type { Report, Workbook } from './engine/model'
import { pivotSummary } from './engine/pivots'

const props = defineProps<{report:Report; workbook:Workbook; readonly?:boolean}>()
const emit = defineEmits<{change:[range:string,operation:string|undefined,rebuild:boolean]}>()
const rebuild = ref(false)
const range = ref(props.report.source ?? '')
const operation = ref(props.report.summary?.operation)
const operations = {sum:t('Sum'),count:t('Count'),countNums:t('Count Numbers'),average:t('Average'),min:t('Minimum'),max:t('Maximum')}
const rows = ref<ReturnType<typeof pivotSummary>>()
const limit = ref(100), failed = ref(false)
function refresh() {
  const summary = props.report.summary
  if (!summary || !operation.value) return
  rows.value = pivotSummary(props.workbook,{...props.report,source:range.value.trim(),summary:{...summary,operation:operation.value}})
  failed.value = !rows.value
  limit.value = 100
}
watch([range,operation],() => { rows.value = undefined; failed.value = false })
</script>

<template>
  <p v-if="report.refreshOnLoad">{{ t('Refresh on open is enabled for this cache.') }}</p>
  <form v-if="!readonly" @submit.prevent="emit('change',range,operation,rebuild)">
    <label>{{ t('Source range') }} <input v-model="range" /></label>
    <p v-if="report.summary"><label>{{ t('Summarize values by') }} <select v-model="operation">
      <option v-for="(label,key) in operations" :key="key" :value="key">{{ label }}</option>
    </select></label></p>
    <p v-if="report.cacheLabels"><label><input v-model="rebuild" type="checkbox"> {{ t('Save a snapshot of the source in the pivot cache') }}</label></p>
    <button class="btn" :disabled="!range.trim()">{{ t('Apply and refresh on open') }}</button>
    <p>{{ t('The range applies to all PivotTables sharing this cache. Keep the same headers. The calculation applies only to this PivotTable.') }}</p>
  </form>
  <template v-if="report.summary">
    <button class="btn" @click="refresh">{{ t('Recalculate source summary') }}</button>
    <p v-if="failed" role="alert">{{ t('Check the source headers, range and cell errors.') }}</p>
    <template v-if="rows">
      <p>{{ t('Local preview only. Slicers and filters are ignored.') }}</p>
      <table>
        <thead><tr><th>{{ report.fields?.[report.summary.row] }}</th><th>{{ operation }} · {{ report.fields?.[report.summary.value] }}</th></tr></thead>
        <tbody><tr v-for="(row,i) in rows.slice(0,limit)" :key="i"><td>{{ row.label || t('(Blanks)') }}</td><td>{{ row.value ?? '—' }}</td></tr></tbody>
      </table>
      <button v-if="rows.length > limit" class="btn" @click="limit += 100">{{ t('Show More') }}</button>
    </template>
  </template>
</template>

<style scoped>
table { width:100%; text-align:left; }
td:last-child, th:last-child { text-align:right; }
input:not([type=checkbox]) { width:100px; }
</style>
