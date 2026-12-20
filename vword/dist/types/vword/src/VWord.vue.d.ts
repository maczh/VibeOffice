import { type Look, type OnlineSource, type OfficeApi } from '@voffice/shared';
type __VLS_Props = {
    src?: string | File | Blob | OnlineSource;
    fileName?: string;
    look?: Look;
    readonly?: boolean;
};
declare const __VLS_export: import("vue").DefineComponent<__VLS_Props, OfficeApi, {}, {}, {}, import("vue").ComponentOptionsMixin, import("vue").ComponentOptionsMixin, {
    save: (blob: Blob, name: string) => any;
    change: (dirty: boolean) => any;
    error: (err: Error) => any;
    ready: () => any;
    openRequest: () => any;
    saveRequest: () => any;
}, string, import("vue").PublicProps, Readonly<__VLS_Props> & Readonly<{
    onSave?: ((blob: Blob, name: string) => any) | undefined;
    onChange?: ((dirty: boolean) => any) | undefined;
    onError?: ((err: Error) => any) | undefined;
    onReady?: (() => any) | undefined;
    onOpenRequest?: (() => any) | undefined;
    onSaveRequest?: (() => any) | undefined;
}>, {}, {}, {}, {}, string, import("vue").ComponentProvideOptions, false, {}, any>;
declare const _default: typeof __VLS_export;
export default _default;
