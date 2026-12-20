import type { App } from 'vue';
import '@voffice/shared/styles';
import './styles/app.css';
import VWord from './VWord.vue';
export { VWord };
export type { OfficeApi, OfficeProps, OfficeEmits } from '@voffice/shared';
declare const _default: {
    install(app: App): void;
};
export default _default;
