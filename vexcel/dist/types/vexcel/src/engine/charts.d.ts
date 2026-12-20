import { type Package } from '@voffice/shared';
import { type Workbook, type Chart, type Sheet, type CfRange } from './model';
export declare function createChart(sheet: Sheet, range: CfRange, type: 'bar' | 'line', title: string): Chart;
export declare function chartData(wb: Workbook, sheet: Sheet, formula?: string): (string | number | boolean | null | undefined)[];
export declare function chartRange(sheet: Sheet, chart: Chart, address: string): Chart;
export declare function writeCharts(pkg: Package, owner: string, wb: Workbook, sheet: Sheet): string | undefined;
