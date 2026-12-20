import { type DefinedName, type Workbook } from './engine/model';
import { type Sel } from './engine/grid';
type __VLS_Props = {
    workbook: Workbook;
    selection: Sel;
};
declare const __VLS_export: import("vue").DefineComponent<__VLS_Props, {}, {}, {}, {}, import("vue").ComponentOptionsMixin, import("vue").ComponentOptionsMixin, {
    close: () => any;
    change: (index: number, entry?: DefinedName | undefined) => any;
}, string, import("vue").PublicProps, Readonly<__VLS_Props> & Readonly<{
    onClose?: (() => any) | undefined;
    onChange?: ((index: number, entry?: DefinedName | undefined) => any) | undefined;
}>, {}, {}, {}, {}, string, import("vue").ComponentProvideOptions, false, {}, any>;
declare const _default: typeof __VLS_export;
export default _default;
