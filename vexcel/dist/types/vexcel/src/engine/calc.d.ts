import { type Workbook } from './model';
export declare function validName(name: string): boolean;
/** Resolve tokens before changing the definition. Reject a new spelling already in use
 * even across scopes: otherwise an existing reference can silently change its binding. */
export declare function renameDefinedName(wb: Workbook, index: number, name: string): boolean;
export declare function recalc(wb: Workbook): void;
