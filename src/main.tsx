import { createRoot } from 'react-dom/client';
import App from './App.tsx';
import { ErrorBoundary } from './components/ErrorBoundary.tsx';
import './index.css';

window.addEventListener(
  'error',
  (event) => {
    const src = event.filename ?? '';
    const stack =
      event.error instanceof Error && event.error.stack ? event.error.stack : '';
    if (
      src.startsWith('chrome-extension://') ||
      src.startsWith('moz-extension://') ||
      stack.includes('chrome-extension://') ||
      stack.includes('moz-extension://')
    ) {
      event.preventDefault();
      event.stopImmediatePropagation();
    }
  },
  true
);

createRoot(document.getElementById('root')!).render(
  <ErrorBoundary>
    <App />
  </ErrorBoundary>
);
