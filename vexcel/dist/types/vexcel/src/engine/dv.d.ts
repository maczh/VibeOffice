import { type Sheet, type Workbook, type DvRule } from './model';
export interface DvItem {
    v: string | number;
}
/** the rule covering a cell, the last one written winning, as Excel does */
export declare function dvAt(sheet: Sheet, r: number, c: number): DvRule | undefined;
/** the entries a list validation offers: a quoted "a,b,c", or the cells a formula names */
export declare function dvList(wb: Workbook, sheet: Sheet, dv: DvRule, r: number, c: number): DvItem[];
/** null when the value is allowed, otherwise the rule it breaks */
export declare function dvCheck(wb: Workbook, sheet: Sheet, r: number, c: number, v: string | number | boolean | null | undefined): DvRule | null;
/** the message Excel shows for a rejected entry */
export declare function dvMessage(dv: DvRule): string;
