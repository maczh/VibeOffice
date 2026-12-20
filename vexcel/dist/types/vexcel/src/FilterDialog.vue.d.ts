import { type Sheet, type CfRange, type FilterColumn } from './engine/model';
type __VLS_Props = {
    sheet: Sheet;
    range: CfRange;
    initial: number;
};
declare const __VLS_export: import("vue").DefineComponent<__VLS_Props, {}, {}, {}, {}, import("vue").ComponentOptionsMixin, import("vue").ComponentOptionsMixin, {
    close: () => any;
    apply: (col: number, criterion?: FilterColumn | undefined) => any;
    remove: () => any;
}, string, import("vue").PublicProps, Readonly<__VLS_Props> & Readonly<{
    onClose?: (() => any) | undefined;
    onApply?: ((col: number, criterion?: FilterColumn | undefined) => any) | undefined;
    onRemove?: (() => any) | undefined;
}>, {}, {}, {}, {}, string, import("vue").ComponentProvideOptions, false, {}, any>;
declare const _default: typeof __VLS_export;
export default _default;
