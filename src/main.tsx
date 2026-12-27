import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import './styles/liquid-glass.css';
import './styles/app.css';
import App from './App';

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <App />
  </StrictMode>
);

// Enregistrement du Service Worker PWA
if ('serviceWorker' in navigator && import.meta.env.PROD) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('/sw.js').catch(() => {
      // ignore registration error in unsupported contexts
    });
  });
}
