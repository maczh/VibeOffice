import { type Package, type El } from '@voffice/shared';
import type { Workbook, Report } from './model';
export interface SlicerSelection {
    part: string;
    pivot: string;
    cache: string;
    field: number;
    labels: string[];
    selected: number[];
    edited?: boolean;
}
/** Only bind one local row field to one tabular cache. Both stored selections
 * must agree by shared item index, independently of the display order. */
export declare function readSlicers(pkg: Package, wb: Workbook, entries: El[]): void;
export declare function selectSlicer(wb: Workbook, view: Report, indexes: number[]): boolean;
export declare function writeSlicers(pkg: Package, wb: Workbook): void;
