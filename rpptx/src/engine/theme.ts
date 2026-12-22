import type { El } from '@voffice/react-shared'

const child = (el: El | undefined, name: string) => el?.children.find(c => c.localName === name)
const clamp = (n: number) => Math.max(0, Math.min(1, n))

function toLinear(c: number) {
  return c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4
}

function toSrgb(c: number) {
  return c <= 0.0031308 ? c * 12.92 : 1.055 * c ** (1 / 2.4) - 0.055
}

function shiftHue([r, g, b]: number[], name: string, value: number) {
  const high = Math.max(r, g, b), low = Math.min(r, g, b), span = high - low
  if (!span) return [r, g, b]
  const sector = high === r ? (g - b) / span + (g < b ? 6 : 0)
    : high === g ? 2 + (b - r) / span : 4 + (r - g) / span
  const hue = sector / 6
  const angle = name === 'hueMod' ? hue * value : name === 'hueOff' ? hue + value : value
  return hueChannels(angle, low, high)
}

function hueChannels(angle: number, low: number, high: number) {
  const span = high - low
  const h = angle % 1 + (angle % 1 < 0 ? 1 : 0)
  return [h + 1 / 3, h, h - 1 / 3].map(x => {
    if (x < 0) x++
    if (x > 1) x--
    if (x < 1 / 6) return low + span * 6 * x
    if (x < 1 / 2) return high
    if (x < 2 / 3) return low + span * (2 / 3 - x) * 6
    return low
  })
}

function transform(base: string, effects: El[]) {
  let channels = [1, 3, 5].map(i => parseInt(base.slice(i, i + 2), 16) / 255)
  for (const effect of effects) {
    const name = effect.localName
    if (name === 'inv') {
      channels = channels.map(c => 1 - c)
      continue
    }
    if (name === 'comp') {
      channels = shiftHue(channels, 'hueOff', 0.5)
      continue
    }
    if (name === 'gray') {
      const [r, g, b] = channels
      channels.fill(0.299 * r + 0.587 * g + 0.114 * b)
      continue
    }
    const raw = effect.getAttribute('val')
    if (!raw) continue
    const amount = name === 'hue' || name === 'hueOff' ? Number(raw) / 21600000
      : ratio(raw)
    if (!Number.isFinite(amount)) continue
    if (name === 'hue' || name === 'hueMod' || name === 'hueOff') {
      channels = shiftHue(channels, name, amount)
    } else if (name === 'shade' || name === 'tint') {
      const white = name === 'tint' ? 1 - amount : 0
      channels = channels.map(c => toSrgb(clamp(toLinear(c) * amount + white)))
    } else if (/^(lum|sat)(Mod|Off)?$/.test(name)) {
      const low = Math.min(...channels), high = Math.max(...channels)
      const light = (low + high) / 2, range = high - low
      const saturation = range ? range / (1 - Math.abs(2 * light - 1)) : 0
      const change = (n: number) => clamp(name.endsWith('Mod') ? n * amount : name.endsWith('Off') ? n + amount : amount)
      const l = name.startsWith('lum') ? change(light) : light
      const s = name.startsWith('sat') ? change(saturation) : saturation
      const chroma = (1 - Math.abs(2 * l - 1)) * s
      channels = channels.map((c, i) => l + chroma * (range ? (c - light) / range : i ? -0.5 : 0.5))
    }
  }
  return hexColor(channels)
}

function hexColor(channels: number[]) {
  return '#' + channels.map(c => Math.round(clamp(c) * 255).toString(16).padStart(2, '0')).join('')
}

function ratio(raw: string | null) {
  return raw?.endsWith('%') ? Number(raw.slice(0, -1)) / 100 : Number(raw) / 100000
}

function stopAlpha(node?: El) {
  let alpha = 1
  for (const effect of node?.children ?? []) {
    const value = ratio(effect.getAttribute('val'))
    if (effect.localName === 'alpha') alpha = value
    if (effect.localName === 'alphaMod') alpha *= value
    if (effect.localName === 'alphaOff') alpha += value
  }
  return Math.round(clamp(alpha) * 100000)
}

const directColors = new Set(['srgbClr', 'sysClr', 'scrgbClr', 'hslClr'])
function rgb(el?: El) {
  const node = el && directColors.has(el.localName) ? el : el?.children.find(c => directColors.has(c.localName))
  if (node && (node.localName === 'scrgbClr' || node.localName === 'hslClr')) {
    const component = (name: string) => clamp(ratio(node.getAttribute(name)))
    let channels: number[]
    if (node.localName === 'scrgbClr') {
      channels = ['r', 'g', 'b'].map(key => toSrgb(component(key)))
    } else {
      const hue = Number(node.getAttribute('hue')) / 21600000
      const light = component('lum'), delta = Math.min(light, 1 - light) * component('sat')
      channels = hueChannels(hue, light - delta, light + delta)
    }
    return channels.every(Number.isFinite) ? transform(hexColor(channels), node.children) : undefined
  }
  const value = node?.getAttribute(node.localName === 'srgbClr' ? 'val' : 'lastClr')
  return node && value && /^[a-f\d]{6}$/i.test(value) ? transform('#' + value, node.children) : undefined
}

export function slideTheme(slide: El, layout?: El, master?: El, theme?: El) {
  const elements = child(theme, 'themeElements')
  const palette = child(elements, 'clrScheme')
  const fonts = child(elements, 'fontScheme')
  const mapping = child(slide, 'clrMapOvr') ?? child(layout, 'clrMapOvr')
  const overrides = child(mapping, 'overrideClrMapping')
  const colors = child(master, 'clrMap')
  const fallback = new Map([['bg1', 'lt1'], ['bg2', 'lt2'], ['tx1', 'dk1'], ['tx2', 'dk2']])
  function color(fill?: El, placeholder?: string) {
    const scheme = fill?.localName === 'schemeClr' ? fill : child(fill, 'schemeClr')
    const key = scheme?.getAttribute('val')
    if (!key) return rgb(fill)
    const slot = overrides?.getAttribute(key) ?? colors?.getAttribute(key) ?? fallback.get(key) ?? key
    const base = key === 'phClr' ? placeholder : rgb(child(palette, slot))
    return base && scheme ? transform(base, scheme.children) : base
  }
  function font(name: string) {
    if (name !== '+mj-lt' && name !== '+mn-lt') return name
    return child(child(fonts, name === '+mj-lt' ? 'majorFont' : 'minorFont'), 'latin')?.getAttribute('typeface') || name
  }
  function background(bg?: El) {
    const ref = child(bg, 'bgRef')
    const idx = Number(ref?.getAttribute('idx'))
    const list = child(child(elements, 'fmtScheme'), idx >= 1001 ? 'bgFillStyleLst' : 'fillStyleLst')
    const fill = ref ? list?.children[idx >= 1001 ? idx - 1001 : idx - 1] : child(bg, 'bgPr')?.children[0]
    if (fill?.localName === 'blipFill') return { picture: fill, fromTheme: !!ref }
    const placeholder = color(ref)
    if (fill?.localName === 'gradFill') {
      const linear = child(fill, 'lin')
      const percent = (value: string) => Math.min(100000, Math.max(0, value.endsWith('%') ? Math.round(parseFloat(value) * 1000) : Number(value)))
      const stops = (child(fill, 'gsLst')?.children ?? []).flatMap(stop => {
        const resolved = color(stop, placeholder)
        const pos = percent(stop.getAttribute('pos') ?? '0')
        const alpha = stopAlpha(stop.children[0])
        return resolved && Number.isFinite(pos + alpha) ? [{ pos, color: resolved, alpha }] : []
      }).sort((a, b) => a.pos - b.pos)
      const angle = Number(linear?.getAttribute('ang') ?? 0)
      const scaled = ['1', 'true'].includes(linear?.getAttribute('scaled') ?? '')
      const path = child(fill, 'path'), focus = child(path, 'fillToRect')
      const kind = path?.getAttribute('path')
      const edge = (key: string) => {
        const value = focus?.getAttribute(key) ?? '0'
        return value.endsWith('%') ? Math.round(parseFloat(value) * 1000) : Number(value)
      }
      if (stops.length >= 2 && Number.isFinite(angle)) return { gradient: { angle, scaled, stops,
        path: path ? {
          kind: kind === 'rect' || kind === 'shape' ? kind : 'circle',
          focus: focus ? { l: edge('l'), t: edge('t'), r: edge('r'), b: edge('b') } : undefined,
        } as const : undefined,
      } }
    }
    return { color: fill?.localName === 'solidFill' ? color(fill, placeholder) : placeholder }
  }
  function eastAsian(face: string) {
    if (face !== '+mj-ea' && face !== '+mn-ea') return { face }
    const group = child(fonts, face === '+mj-ea' ? 'majorFont' : 'minorFont')
    const scripts: Record<string, string> = {}
    for (const entry of group?.children ?? []) {
      const script = entry.getAttribute('script'), name = entry.getAttribute('typeface')
      if (script && name && ['Hans', 'Hant', 'Jpan', 'Hang'].includes(script)) scripts[script] = name
    }
    return { face, fallback: child(group, 'ea')?.getAttribute('typeface') || undefined, scripts }
  }
  return { color, font, eastAsian, background }
}

export type SlideTheme = ReturnType<typeof slideTheme>
