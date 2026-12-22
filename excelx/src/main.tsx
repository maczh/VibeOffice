import { createRoot } from 'react-dom/client';
import { initializeSharedRuntime } from '@vibeoffice/core';
import { ExcelxEditor } from './index.js';

import '@vibeoffice/core/style.css';

initializeSharedRuntime();
const rootElement = document.getElementById('root');
if (!rootElement) throw new Error('Missing #root mount element');
rootElement.classList.add('vibe-editor-standalone');
createRoot(rootElement).render(<ExcelxEditor engine={{ url: '/excelx/' }} />);
