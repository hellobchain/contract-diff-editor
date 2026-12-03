import React from 'react';
import ReactDOM from 'react-dom/client';
import '@docx-editor.dev/core/styles/editor.css';
import './styles.css';
import { App } from './App';

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>,
);
