export interface RPr {
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    size?: number;
    color?: string;
    font?: string;
}
export interface Run {
    text: string;
    rPr?: RPr;
}
export interface Para {
    align?: 'left' | 'center' | 'right';
    runs: Run[];
    bullet?: boolean;
    lvl?: number;
}
export interface Fill {
    color: string;
    alpha?: number;
}
export interface Line {
    color: string;
    width?: number;
    dash?: string;
}
export interface Shape {
    placeholder?: {
        index: number;
        type: string;
    };
    chart?: import('./charts').ChartPreview;
    table?: {
        rows: string[][];
        widths: number[];
        heights: number[];
        locked: boolean;
    };
    sourceId?: number;
    id: string;
    kind: 'sp' | 'pic' | 'cxnSp' | 'graphicFrame';
    /** EMU */
    x: number;
    y: number;
    w: number;
    h: number;
    rot?: number;
    preset?: string;
    fill?: Fill | null;
    line?: Line | null;
    text?: Para[];
    image?: {
        part: string;
        rId: string;
        url: string;
    };
    raw?: string;
    name?: string;
}
export interface Slide {
    /** On-click entrances in presentation order, keyed by the original nonvisual ID. */
    entrances?: number[];
    effects?: Record<number, import('./animations').Entrance>;
    timingLocked?: boolean;
    timingTargets?: number[];
    timingEdited?: boolean;
    hasBackground?: boolean;
    layoutPart?: string;
    hidden?: boolean;
    sourceHidden?: boolean;
    transition?: 'fade' | 'push' | 'wipe' | 'other';
    transitionEdited?: boolean;
    advanceMs?: number;
    advanceClick?: boolean;
    sourceNotes?: string;
    sourceContent?: string;
    duplicateOf?: string;
    id: string;
    shapes: Shape[];
    notes?: string;
    background?: string;
    part?: string;
    raw?: string;
}
export interface Presentation {
    masters?: Record<string, {
        background?: string;
        edited?: boolean;
    }>;
    layouts?: SlideLayout[];
    slideW: number;
    slideH: number;
    slides: Slide[];
    format: string;
}
export type Bounds = Pick<Shape, 'x' | 'y' | 'w' | 'h'>;
export interface PlaceholderBox extends Bounds {
    owner?: string;
    shapeId?: number;
    edited?: boolean;
}
export declare function resizePlaceholder(pres: Presentation, box: PlaceholderBox, bounds: Bounds): boolean;
export interface SlideLayout {
    background?: string;
    hasBackground?: boolean;
    part: string;
    name: string;
    master: string;
    boxes: Record<number, PlaceholderBox>;
}
export declare function slideBackground(pres: Presentation, slide: Slide): string;
/** Inherited transforms belong to the layout; materialize them only for display. */
export declare function displayShapes(pres: Presentation, slide: Slide): Shape[];
/** Keep content visible when the destination has no corresponding placeholder. */
export declare function applySlideLayout(pres: Presentation, slide: Slide, part: string): boolean;
export declare function visibleSlide(slides: Slide[], start: number, step: 1 | -1): number;
export declare const uid: (p?: string) => string;
export declare const EMU_PER_PX: number;
export declare const px: (emu: number) => number;
export declare const emu: (pxv: number) => number;
export declare const newSlide: () => Slide;
export declare function slideContent(slide: Slide): string;
export declare const newPresentation: () => Presentation;
export declare function newTextShape(x: number, y: number, w: number, h: number, text?: string): Shape;
export declare const clonePresentation: (p: Presentation) => Presentation;
