import { type El } from '@voffice/shared';
import type { Slide, Shape } from './model';
export type Entrance = 'appear' | 'fade';
export declare function setEntrance(slide: Slide, shape: Shape, effect: Entrance | undefined, position: number): boolean;
export declare function readTimingPolicy(root: El, slide: Slide): void;
export declare function writeTiming(root: El, slide: Slide): void;
