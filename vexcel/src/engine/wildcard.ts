// Excel wildcard syntax. Keep only the most recent star as a retry point; a run of
// stars cannot cause exponential backtracking when a workbook supplies the pattern.
export function wildcard(pattern: string) {
  const tokens: (string | null | undefined)[] = []
  const chars = Array.from(pattern.toUpperCase())
  for (let i = 0; i < chars.length; i++) {
    const ch = chars[i]
    if (ch === '~' && ['*','?','~'].includes(chars[i+1])) tokens.push(chars[++i])
    else if (ch === '*') { if (tokens.at(-1) !== null) tokens.push(null) }
    else tokens.push(ch === '?' ? undefined : ch)
  }
  return (value: string) => {
    const text = Array.from(value.toUpperCase())
    let i = 0, j = 0, star = -1, retry = 0
    while (i < text.length) {
      if (tokens[j] === null) { star = j++; retry = i }
      else if (j < tokens.length && (tokens[j] === undefined || tokens[j] === text[i])) { i++; j++ }
      else if (star >= 0) { j = star + 1; i = ++retry }
      else return false
    }
    return j === tokens.length || (j === tokens.length - 1 && tokens[j] === null)
  }
}
