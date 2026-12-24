import React from 'react';
import ReactDOM from 'react-dom/client';
import OpenChecklist from './OpenChecklist';
import '@fontsource-variable/inter';
import '@fontsource-variable/jetbrains-mono';
import '../index.css';
import '../App.css';
import '../styles/shell.css';
import '../styles/forms.css';
import '../styles/public.css';

// Always light, like the shared link's page: it is a form to sign and print.
document.documentElement.setAttribute('data-theme', 'light');

ReactDOM.createRoot(document.getElementById('root')).render(
  <React.StrictMode>
    <OpenChecklist />
  </React.StrictMode>,
);
