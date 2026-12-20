import type { Chart, Sheet } from './engine/model';
type __VLS_Props = {
    chart: Chart;
    index: number;
    sheet: Sheet;
};
declare const __VLS_export: import("vue").DefineComponent<__VLS_Props, {}, {}, {}, {}, import("vue").ComponentOptionsMixin, import("vue").ComponentOptionsMixin, {
    close: () => any;
    apply: (title: string, type: "line" | "bar" | "other", chart: Chart) => any;
    remove: () => any;
}, string, import("vue").PublicProps, Readonly<__VLS_Props> & Readonly<{
    onClose?: (() => any) | undefined;
    onApply?: ((title: string, type: "line" | "bar" | "other", chart: Chart) => any) | undefined;
    onRemove?: (() => any) | undefined;
}>, {}, {}, {}, {}, string, import("vue").ComponentProvideOptions, false, {}, any>;
declare const _default: typeof __VLS_export;
export default _default;
