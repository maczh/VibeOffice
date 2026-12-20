export interface CellStyle {
    font?: {
        name?: string;
        size?: number;
        bold?: boolean;
        italic?: boolean;
        underline?: boolean;
        color?: string;
    };
    fill?: string;
    border?: {
        top?: string;
        right?: string;
        bottom?: string;
        left?: string;
    };
    align?: {
        h?: 'left' | 'center' | 'right';
        v?: 'top' | 'middle' | 'bottom';
        wrap?: boolean;
    };
    numFmt?: string;
}
export interface Cell {
    /** computed value */
    v?: string | number | boolean | null;
    /** formula text without '=' */
    f?: string;
    /** cached type: n number, s string, b bool, e error */
    t?: 'n' | 's' | 'b' | 'e';
    s?: number;
}
export interface Merge {
    r1: number;
    c1: number;
    r2: number;
    c2: number;
}
/** one range of a conditional-formatting sqref */
export interface CfRange {
    r1: number;
    c1: number;
    r2: number;
    c2: number;
}
export interface CfRule {
    /** cellIs, containsText, duplicateValues, top10, aboveAverage, expression, … */
    type: string;
    operator?: string;
    /** operand / expression formula texts, without '=' */
    formulas?: string[];
    /** the text of a containsText/beginsWith/endsWith/notContains rule */
    text?: string;
    rank?: number;
    percent?: boolean;
    bottom?: boolean;
    aboveAverage?: boolean;
    equalAverage?: boolean;
    stdDev?: number;
    dxfId?: number;
    priority: number;
    stopIfTrue?: boolean;
    ranges: CfRange[];
    /** verbatim cfRule XML for rule types we do not evaluate (colorScale, dataBar, iconSet, …) */
    raw?: string;
    colorScale?: {
        cfvo: CfValue[];
        colors: string[];
    };
    dataBar?: {
        cfvo: CfValue[];
        color: string;
        showValue?: boolean;
        minLength?: number;
        maxLength?: number;
        gradient?: boolean;
    };
    iconSet?: {
        set: string;
        cfvo: CfValue[];
        reverse?: boolean;
        showValue?: boolean;
        percent?: boolean;
    };
}
export interface CfValue {
    type: string;
    value?: string;
    gte?: boolean;
}
/** a differential style: parsed for rendering, raw kept for byte-faithful write-back */
export interface Dxf {
    style?: CellStyle;
    raw?: string;
}
/** one data-validation rule. showDrop is true when the list arrow is shown (the file stores the opposite). */
export interface DvRule {
    type: string;
    operator?: string;
    /** formula texts without '=', or a quoted list ("a,b,c") */
    f1?: string;
    f2?: string;
    allowBlank?: boolean;
    showDrop?: boolean;
    showInput?: boolean;
    showError?: boolean;
    errorStyle?: string;
    promptTitle?: string;
    prompt?: string;
    errorTitle?: string;
    error?: string;
    ranges: CfRange[];
    /** an Excel 2010+ rule, written back into the x14 extension rather than dataValidations */
    x14?: boolean;
}
export interface Report {
    selection?: import('./slicers').SlicerSelection;
    part?: string;
    viewIndex?: number;
    captionEdited?: boolean;
    operationEdited?: boolean;
    kind: 'pivot' | 'slicer' | 'timeline';
    name: string;
    location?: string;
    fields?: string[];
    source?: string;
    sourceSheet?: string;
    cachePart?: string;
    cacheLabels?: string[];
    cacheSnapshot?: {
        labels: string[];
        records: [number, number][];
    };
    external?: boolean;
    refreshOnLoad?: boolean;
    sourceEdited?: boolean;
    summary?: {
        row: number;
        value: number;
        operation: string;
    };
}
export interface Sheet {
    reports?: Report[];
    name: string;
    sourcePart?: string;
    cells: Map<string, Cell>;
    merges: Merge[];
    colWidths: Map<number, number>;
    rowHeights: Map<number, number>;
    defaultColWidth: number;
    defaultRowHeight: number;
    frozen?: {
        rows: number;
        cols: number;
    };
    cf: CfRule[];
    dv: DvRule[];
    comments: Map<string, Comment>;
    sourceNotes?: ReadonlyMap<string, Comment>;
    threads: Map<string, ThreadMessage[]>;
    links: Hyperlink[];
    autoFilter?: AutoFilter;
    /** Raw tableParts element; table definitions remain owned by the source package. */
    tablePartsRaw?: string;
    /** Raw sheetProtection element retained for files whose protection is not edited here. */
    sheetProtectionRaw?: string;
    headerFooterRaw?: string;
    hiddenRows: Set<number>;
    filteredRows: Set<number>;
    hiddenCols: Set<number>;
    sheetPrRaw?: string;
    sheetViewRaw?: string;
    zoom?: number;
    showGrid?: boolean;
    showHeaders?: boolean;
    rowBreaksRaw?: string;
    colBreaksRaw?: string;
    sheetFormatRaw?: string;
    extensionsRaw?: string;
    legacyDrawingRaw?: string;
    print: PrintSettings;
    charts: Chart[];
}
export interface Chart {
    rangeEditable?: boolean;
    rangeEdited?: boolean;
    titleEdited?: boolean;
    formulaEdits?: Record<string, string>;
    part?: string;
    type: 'bar' | 'line' | 'other';
    title?: string;
    categories?: string;
    series: ChartSeries[];
    anchor: {
        r: number;
        c: number;
        r2: number;
        c2: number;
    };
}
export interface ChartSeries {
    nameRef?: string;
    name?: string;
    categories?: string;
    values?: string;
    color?: string;
}
export interface PrintSettings {
    margins: {
        left: number;
        right: number;
        top: number;
        bottom: number;
        header: number;
        footer: number;
    };
    orientation?: 'portrait' | 'landscape';
    paperSize?: number;
    scale?: number;
    fitToWidth?: number;
    fitToHeight?: number;
    horizontalCentered?: boolean;
    verticalCentered?: boolean;
    gridLines?: boolean;
    headings?: boolean;
}
export interface ThreadMessage {
    newPersonId?: string;
    id: string;
    parent?: string;
    author: string;
    text: string;
    date: string;
    resolved: boolean;
    changed?: boolean;
}
export declare function newThreadMessage(author: string, text: string): ThreadMessage | undefined;
export declare function threadReply(thread: ThreadMessage[], author: string, text: string): ThreadMessage | undefined;
export interface Comment {
    r: number;
    c: number;
    text: string;
    author?: string;
    visible?: boolean;
}
export interface Hyperlink {
    ref: CfRange;
    target?: string;
    location?: string;
    display?: string;
    tooltip?: string;
    relId?: string;
}
export interface FilterColumn {
    col: number;
    hiddenButton?: boolean;
    values?: string[];
    blank?: boolean;
    custom?: {
        and?: boolean;
        list: {
            op?: string;
            val: string;
        }[];
    };
}
export interface AutoFilter {
    unsupported?: boolean;
    sortRaw?: string;
    source?: {
        xml: string;
        criteria: string;
    };
    ref: CfRange;
    cols: FilterColumn[];
}
/** a defined name. scope is the sheet index it belongs to; omitted means the whole workbook.
 *  ref is the formula text without '=', stored the way Excel stores it (relative refs are relative to A1). */
export interface DefinedName {
    name: string;
    ref: string;
    scope?: number;
    hidden?: boolean;
    comment?: string;
}
export interface Workbook {
    externalSheets?: readonly {
        name: string;
        cells: ReadonlyMap<string, Cell>;
    }[];
    sheets: Sheet[];
    sourceStyles?: readonly string[];
    styles: CellStyle[];
    dxfs: Dxf[];
    names: DefinedName[];
    active: number;
}
export declare const colName: (c: number) => string;
export declare const colIndex: (s: string) => number;
export declare const addr: (r: number, c: number) => string;
export declare function parseAddr(a: string): {
    r: number;
    c: number;
} | null;
export declare const newSheet: (name: string) => Sheet;
export declare const newWorkbook: () => Workbook;
export declare function renameWorksheet(wb: Workbook, index: number, name: string): boolean;
export declare function removeWorksheet(wb: Workbook, index: number): void;
export declare function styleIndex(wb: Workbook, s: CellStyle): number;
export declare function getCell(sheet: Sheet, r: number, c: number): Cell | undefined;
export declare function setCell(sheet: Sheet, r: number, c: number, cell: Cell | undefined): void;
/** display text of a cell (formula results already computed) */
export declare function cellText(cell: Cell | undefined, wb: Workbook, fmt: (v: Cell['v'], f?: string) => string): string;
export declare const cloneWorkbook: (wb: Workbook) => Workbook;
