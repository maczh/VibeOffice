/* Headless engine API (no DOM): model + preset geometry + PPTX read/write + static render. */
export * from './engine/model'
export { setEntrance, type Entrance } from './engine/animations'
export { newTable } from './engine/tables'
export { canEditChart, type ChartPreview } from './engine/charts'
export * from './engine/shapes'
export * from './engine/render'
export * from './engine/pptx-read'
export * from './engine/pptx-write'
