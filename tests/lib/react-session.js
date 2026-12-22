import { createElement, createRef } from 'react'
import { createRoot } from 'react-dom/client'
import { RWord } from '@voffice/rword'
import { RExcel } from '@voffice/rexcel'
import { RPptx } from '@voffice/rpptx'
import '@voffice/rword/styles'
import '@voffice/react-shared/styles'

const root = createRoot(document.getElementById('root'))
window.mountEditor = kind => {
  const ref = createRef()
  window.api = () => ref.current
  window.pending = null
  window.failures = []
  window.prompts = []
  window.confirm = message => { prompts.push(message); return false }
  root.render(createElement({ word: RWord, excel: RExcel, pptx: RPptx }[kind], {
    ref, onError: error => failures.push(error.message),
    onSave: () => new Promise((resolve, reject) => { window.pending = { resolve, reject } }),
  }))
}
window.raceOpen = async ext => {
  const blob = await api().getBlob()
  const slow = new File([blob], `slow.${ext}`)
  let release
  slow.arrayBuffer = () => new Promise(resolve => { release = () => resolve(blob.arrayBuffer()) })
  const first = api().open(slow)
  await api().open(new File([blob], `latest.${ext}`))
  release()
  await first
  await new Promise(requestAnimationFrame)
  await new Promise(requestAnimationFrame)
  return api().name
}
