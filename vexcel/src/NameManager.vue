<script setup lang="ts">
import { computed, ref } from 'vue'
import { VoDialog, t } from '@voffice/shared'
import { type DefinedName, type Workbook, colName } from './engine/model'
import { parseFormula } from './engine/formula'
import { validName } from './engine/calc'
import { normSel, type Sel } from './engine/grid'

const props = defineProps<{ workbook: Workbook; selection: Sel }>()
const emit = defineEmits<{ close: []; change: [index: number, entry?: DefinedName] }>()
const entries = computed(() => props.workbook.names.map((item, index) => ({ item, index }))
  .filter(({ item }) => !item.hidden && !/^_xl(?:nm|fn)\./i.test(item.name)))
const index = ref(-1)
const name = ref(''), formula = ref(''), comment = ref(''), error = ref('')
const scope = ref(-1)
function select(i: number) {
  index.value = i
  const item = props.workbook.names[i]
  const range = normSel(props.selection)
  const cell = (r: number, c: number) => `$${colName(c)}$${r + 1}`
  const first = cell(range.r1, range.c1), last = cell(range.r2, range.c2)
  const sheet = props.workbook.sheets[props.workbook.active].name.replace(/'/g, "''")
  name.value = item?.name ?? ''
  scope.value = item?.scope ?? -1
  formula.value = '=' + (item?.ref ?? `'${sheet}'!${first}${first === last ? '' : ':' + last}`)
  comment.value = item?.comment ?? ''
  error.value = ''
}
select(-1)
function apply() {
  const key = name.value.trim(), expression = formula.value.trim().replace(/^=/, '')
  const local = scope.value < 0 ? undefined : scope.value
  const old = props.workbook.names[index.value]
  if (key !== old?.name) {
    if (!validName(key)) {
      error.value = t('Enter a valid name that is not a cell reference.'); return
    }
    if (old?.name.toLowerCase() !== key.toLowerCase() && props.workbook.names.some(n => (old || n.scope === local) && n.name.toLowerCase() === key.toLowerCase())) {
      error.value = t('This name is already in use.'); return
    }
  }
  try { parseFormula(expression) } catch { error.value = t('Check the formula in Refers to.'); return }
  emit('change', index.value, { name: key, scope: local, ref: expression, comment: comment.value || undefined })
}
</script>

<template>
  <VoDialog :title="t('Name Manager')" :width="460" @close="emit('close')">
    <div class="names">
      <select :aria-label="t('Defined Names')" :value="index" @change="select(+($event.target as HTMLSelectElement).value)">
        <option :value="-1">{{ t('New Name') }}</option>
        <option v-for="{ item, index: i } in entries" :key="i" :value="i">{{ item.name }} — {{ item.scope == null ? t('Workbook') : workbook.sheets[item.scope]?.name }}</option>
      </select>
      <label>{{ t('Name') }}<input v-model="name" /></label>
      <label>{{ t('Scope') }}<select v-model="scope" :disabled="index >= 0">
        <option :value="-1">{{ t('Workbook') }}</option>
        <option v-for="(s, i) in workbook.sheets" :key="i" :value="i">{{ s.name }}</option>
      </select></label>
      <label>{{ t('Refers to') }}<input v-model="formula" /></label>
      <label>{{ t('Comment') }}<input v-model="comment" /></label>
      <span v-if="error" role="alert">{{ error }}</span>
    </div>
    <template #foot>
      <button v-if="index >= 0" class="btn" @click="emit('change', index)">{{ t('Delete') }}</button>
      <button class="btn primary" @click="apply">{{ t('OK') }}</button>
      <button class="btn" @click="emit('close')">{{ t('Cancel') }}</button>
    </template>
  </VoDialog>
</template>

<style scoped>
.names { display: grid; gap: 8px; }
.names label { display: grid; grid-template-columns: 100px minmax(0, 1fr); align-items: center; }
.names select, .names input { min-width: 0; width: 100%; }
</style>
