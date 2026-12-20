import { type El } from '@voffice/shared';
import { type Shape } from './model';
export declare function readTable(frame: El): Shape['table'];
export declare function newTable(rows: number, cols: number, slideWidth: number, slideHeight: number): Shape;
export declare function tableXml(shape: Shape, id: number): string;
