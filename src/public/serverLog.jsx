import React from 'react';
import ReactDOM from 'react-dom/client';
import PublicServerLog from './PublicServerLog';
import '@fontsource-variable/inter';
import '../index.css';
import '../App.css';
import '../styles/shell.css';
import '../styles/forms.css';
import '../styles/public.css';

/**
 * The server log's public form: `/log/<code>`, with no sign-in. A separate
 * entry for the same reasons as `checklist.jsx` -- it carries the form and
 * nothing that leads into the portal -- and always light, like that one.
 */
document.documentElement.setAttribute('data-theme', 'light');

ReactDOM.createRoot(document.getElementById('root')).render(
  <React.StrictMode>
    <PublicServerLog />
  </React.StrictMode>,
);
