import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import './index.css'
import App from './App.jsx'

console.log("main.jsx executing");

window.addEventListener('error', e => console.error("Global Error:", e.error));
window.addEventListener('unhandledrejection', e => console.error("Global Promise Error:", e.reason));

const rootElement = document.getElementById('root');
try {
  createRoot(rootElement).render(
    <StrictMode>
      <App />
    </StrictMode>,
  )
  console.log("React render called successfully");
} catch (err) {
  console.error("Synchronous render error:", err);
}
