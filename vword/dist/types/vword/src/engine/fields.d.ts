import type { Block } from './model';
/** Refresh only a single plain result run. The fragment may inherit xmlns:w
 * from document.xml, so parse it in a WordprocessingML context. */
export declare function updateSimpleFields(pages: Block[][], filename: string): number;
