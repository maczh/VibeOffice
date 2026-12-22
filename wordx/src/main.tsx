import { createRoot } from 'react-dom/client';
import { initializeSharedRuntime } from '@vibeoffice/core';
import { WordxEditor } from './index.js';

import '@vibeoffice/core/style.css';

initializeSharedRuntime();
const rootElement = document.getElementById('root');
if (!rootElement) throw new Error('Missing #root mount element');
rootElement.classList.add('vibe-editor-standalone');
createRoot(rootElement).render(<WordxEditor engine={{ url: '/wordx/' }} />);
