import { type El, Package } from '@voffice/shared';
export interface ChartPreview {
    part: string;
    edited?: boolean;
    kind: 'line' | 'column';
    title: string;
    categories: string[];
    reorderable?: boolean;
    series: {
        name: string;
        values: (number | null)[];
        source: number;
    }[];
}
/** Only preview complete, unstacked caches. Never open external or embedded workbooks. */
export declare function readChart(frame: El, pkg: Package, owner: string): ChartPreview | undefined;
export declare function canEditChart(pkg: Package, chart: ChartPreview): Promise<boolean>;
export declare function writeChartData(pkg: Package, chart: ChartPreview): Promise<void>;
export declare function chartSvg(chart: ChartPreview): string;
