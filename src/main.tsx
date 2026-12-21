import JSZip from 'jszip';
(globalThis as unknown as { JSZip?: unknown }).JSZip = JSZip;
import React from 'react';
import ReactDOM from 'react-dom/client';
import './styles/app.css';
import './styles/slideDeck.css';
import './styles/quickMode.css';
import './styles/advancedMatrixPpt.css';
import './styles/wordSplitInspector.css';
import { App } from './App';

const rootEl = document.getElementById('root');
if (rootEl) {
  ReactDOM.createRoot(rootEl).render(
    <React.StrictMode>
      <App />
    </React.StrictMode>
  );
}
