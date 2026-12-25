/** Repeat the complete rendered sequence without re-encoding pages or mutating the input. */
export function collatePrintPages<T>(pages: readonly T[], copies = 1): readonly T[] {
  const count = Math.max(1, Math.min(99, Math.trunc(copies) || 1));
  if (count === 1 || !pages.length) return pages;
  const result: T[] = [];
  for (let copy = 0; copy < count; copy++) {
    for (const page of pages) result.push(page);
  }
  return result;
}
