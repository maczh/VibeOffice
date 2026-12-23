// @ts-check
import { fromPartial } from '@total-typescript/shoehorn';

/** @typedef {Parameters<typeof import('@vibeoffice/core').createLocalFonts>[0]} FontWindow */

/** @returns {FontWindow} */
export function unsupportedFontWindow() {
  return fromPartial({});
}

/**
 * @param {NonNullable<FontWindow['queryLocalFonts']>} queryLocalFonts
 * @returns {FontWindow}
 */
export function fontWindow(queryLocalFonts) {
  return fromPartial({ queryLocalFonts });
}
