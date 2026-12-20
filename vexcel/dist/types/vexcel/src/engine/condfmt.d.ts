import { type Sheet, type Workbook, type CfRule, type CfRange } from './model';
import { type Node } from './formula';
export interface CfOverlay {
    fill?: string;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    bar?: {
        fraction: number;
        color: string;
        showValue: boolean;
    };
    icon?: {
        set: string;
        index: number;
        count: number;
        showValue: boolean;
    };
}
export declare function parseSqref(s: string): CfRange[];
export declare const sqrefOf: (ranges: CfRange[]) => string;
export declare function shiftNode(n: Node, dr: number, dc: number): Node;
interface PreparedRule {
    rule: CfRule;
    asts: (Node | null)[];
    anchor: {
        r: number;
        c: number;
    };
    counts?: Map<string, number>;
    threshold?: number;
    mean?: number;
    sd?: number;
    text?: string;
    nums?: number[];
}
export interface CfCtx {
    sheet: Sheet;
    wb: Workbook;
    rules: PreparedRule[];
}
export declare function prepareCf(sheet: Sheet, wb: Workbook): CfCtx;
/** the differential style a cell picks up from the sheet's rules, highest priority first */
export declare function cfOverlay(ctx: CfCtx, r: number, c: number): CfOverlay | undefined;
export {};
