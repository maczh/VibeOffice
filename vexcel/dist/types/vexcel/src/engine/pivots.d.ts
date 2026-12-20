import { type Report, type Workbook } from './model';
/** Pivot views can share a cache across worksheets. Always update them together. */
export declare function changePivotSource(wb: Workbook, report: Report, ref: string, operation?: string, rebuild?: boolean): boolean;
/** A live, unfiltered source summary, independent of saved pivot records and slicers. */
export declare function pivotSummary(wb: Workbook, report: Report): {
    label: string;
    value: number | null;
}[] | undefined;
