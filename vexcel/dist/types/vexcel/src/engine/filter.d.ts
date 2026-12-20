import { type Sheet, type AutoFilter, type FilterColumn, type CfRange } from './model';
export declare function filterValue(sheet: Sheet, row: number, col: number): string;
export declare function classifyFilteredRows(sheet: Sheet): void;
export declare function applyFilter(sheet: Sheet, filter?: AutoFilter): void;
export declare function setFilterColumn(sheet: Sheet, ref: CfRange, col: number, criterion?: FilterColumn): void;
