import { type Doc, type Para } from './model';
/** Word stores the revision on the paragraph mark before the boundary. */
export declare function trackBreak(doc: Doc, p: Para, offset: number, kind: 'ins' | 'del', author: string): {
    id: string;
    offset: number;
} | undefined;
export declare function trackable(p: Para): boolean;
/** Visible offsets exclude deletions. Deleting a local insertion cancels it rather
 * than nesting revision markup. Never split a Unicode code point at a diff edge. */
export declare function trackText(doc: Doc, p: Para, text: string, author: string, end?: number): boolean;
