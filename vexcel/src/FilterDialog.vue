<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { VoDialog, t } from '@voffice/shared'
import { colName, type Sheet, type CfRange, type FilterColumn } from './engine/model'
import { filterValue } from './engine/filter'

const props = defineProps<{ sheet: Sheet; range: CfRange; initial: number }>()
const emit = defineEmits<{ close: []; apply: [col: number, criterion?: FilterColumn]; remove: [] }>()
const column = ref(props.initial)
const query = ref('')
const selected = ref(new Set<string>())
const limit = ref(200)
const collator = new Intl.Collator(undefined, { numeric: true })
const options = computed(() => {
  const values = new Map<string, string>()
  for (let r = props.range.r1 + 1; r <= props.range.r2; r++) {
    const v = filterValue(props.sheet, r, column.value)
    if (!values.has(v.toUpperCase())) values.set(v.toUpperCase(), v)
  }
  return [...values.values()].sort(collator.compare)
})
const visible = computed(() => {
  const text = query.value.toUpperCase()
  return text ? options.value.filter(v => v.toUpperCase().includes(text)) : options.value
})
const checked = computed(() => visible.value.filter(v => selected.value.has(v)).length)
function selectVisible(on: boolean) {
  for (const v of visible.value) {
    if (on) selected.value.add(v); else selected.value.delete(v)
  }
}
watch([query, column], () => { limit.value = 200 })
const current = computed(() => props.sheet.autoFilter?.cols.find(c => c.col === column.value - props.range.c1))
const operators = ['equal','notEqual','greaterThan','greaterThanOrEqual','lessThan','lessThanOrEqual']
const labels = ['=', '≠', '>', '≥', '<', '≤']
const custom = ref(false), operator = ref('equal'), value = ref('')
const second = ref(false), and = ref(true), operator2 = ref('equal'), value2 = ref('')
watch(column, () => {
  query.value = ''
  const c = current.value, tests = c?.custom?.list ?? []
  custom.value = !!tests.length
  operator.value = tests[0]?.op ?? 'equal'; value.value = tests[0]?.val ?? ''
  second.value = tests.length > 1; and.value = !!c?.custom?.and
  operator2.value = tests[1]?.op ?? 'equal'; value2.value = tests[1]?.val ?? ''
  const allowed = new Set(c?.values?.map(v => v.toUpperCase()))
  selected.value = new Set(options.value.filter(v => !c?.values || (v ? allowed.has(v.toUpperCase()) : c.blank)))
}, { immediate: true })
function apply() {
  const col = column.value - props.range.c1
  const hiddenButton = current.value?.hiddenButton
  if (custom.value) {
    const list = [{ op: operator.value, val: value.value }]
    if (second.value) list.push({ op: operator2.value, val: value2.value })
    emit('apply', col, { col, hiddenButton, custom: { and: second.value && and.value, list } })
  } else if (selected.value.size === options.value.length) emit('apply', col, hiddenButton ? { col, hiddenButton } : undefined)
  else emit('apply', col, { col, hiddenButton, values: [...selected.value].filter(Boolean), blank: selected.value.has('') })
}
</script>

<template>
  <VoDialog :title="t('Filter')" :width="390" @close="emit('close')">
    <div class="filter-fields">
      <select v-model="column" :aria-label="t('Column')">
        <option v-for="i in range.c2 - range.c1 + 1" :key="i" :value="range.c1 + i - 1">
          {{ colName(range.c1 + i - 1) }} — {{ filterValue(sheet, range.r1, range.c1 + i - 1) }}
        </option>
      </select>
      <label><input type="checkbox" v-model="custom" /> {{ t('Custom Filter') }}</label>
      <template v-if="custom">
        <div><select v-model="operator" :aria-label="t('Operator')"><option v-for="(op, i) in operators" :key="op" :value="op">{{ labels[i] }}</option></select>
          <input v-model="value" :aria-label="t('Value')" /></div>
        <label><input type="checkbox" v-model="second" /> {{ t('Second condition') }}</label>
        <div v-if="second"><select v-model="and" :aria-label="t('Combine conditions')"><option :value="true">{{ t('And') }}</option><option :value="false">{{ t('Or') }}</option></select>
          <select v-model="operator2" :aria-label="t('Second operator')"><option v-for="(op, i) in operators" :key="op" :value="op">{{ labels[i] }}</option></select>
          <input v-model="value2" :aria-label="t('Second value')" /></div>
      </template>
      <template v-else>
        <input type="search" v-model="query" :placeholder="t('Search')" />
        <label><input type="checkbox" :checked="checked > 0 && checked === visible.length" :indeterminate="checked > 0 && checked < visible.length" @change="selectVisible(($event.target as HTMLInputElement).checked)" /> {{ query ? t('Select All Search Results') : t('Select All') }}</label>
        <div class="values">
          <label v-for="v in visible.slice(0, limit)" :key="v"><input type="checkbox" v-model="selected" :value="v" /> {{ v || t('(Blanks)') }}</label>
          <button v-if="visible.length > limit" class="btn" @click="limit += 200">{{ t('Show More') }}</button>
        </div>
      </template>
    </div>
    <template #foot>
      <button v-if="sheet.autoFilter" class="btn" @click="emit('remove')">{{ t('Remove Filter') }}</button>
      <button class="btn primary" :disabled="!custom && !selected.size" @click="apply">{{ t('OK') }}</button>
      <button class="btn" @click="emit('close')">{{ t('Cancel') }}</button>
    </template>
  </VoDialog>
</template>

<style scoped>
.filter-fields { display:grid; gap:8px; }
.filter-fields select { min-width:0; }
.values { max-height:220px; overflow:auto; border:1px solid var(--field-border); padding:4px; }
.values label { display:block; overflow-wrap:anywhere; }
</style>
