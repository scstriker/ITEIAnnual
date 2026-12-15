import JSZip from 'jszip';
(globalThis as unknown as { JSZip?: unknown }).JSZip = JSZip;
import React from 'react';
import ReactDOM from 'react-dom/client';
import './styles/app.css';
import { App } from './App';

const rootEl = document.getElementById('root');
if (rootEl) {
  ReactDOM.createRoot(rootEl).render(
    <React.StrictMode>
      <App />
    </React.StrictMode>
  );
}
