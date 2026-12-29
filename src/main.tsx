import {createRoot} from 'react-dom/client';
import {registerSW} from 'virtual:pwa-register';
import App from './App.tsx';
import './index.css';

if (import.meta.env.DEV && typeof navigator !== 'undefined' && 'serviceWorker' in navigator) {
  navigator.serviceWorker.getRegistrations().then((regs) => {
    regs.forEach((reg) => {
      reg.unregister().catch(() => {});
    });
  }).catch(() => {});
}

const UPDATE_CHECK_INTERVAL_MS = 30 * 60 * 1000;
let lastUpdateCheckAt = 0;

const updateSW = registerSW({
  immediate: true,
  onNeedRefresh() {
    window.dispatchEvent(new CustomEvent('mdsuite:pwaUpdateReady'));
  },
  onRegisteredSW(_swUrl, registration) {
    if (!registration) return;
    const triggerCheck = () => {
      if (!navigator.onLine) return;
      const now = Date.now();
      if (now - lastUpdateCheckAt < 60_000) return;
      lastUpdateCheckAt = now;
      registration.update().catch(() => {});
    };
    window.setInterval(triggerCheck, UPDATE_CHECK_INTERVAL_MS);
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') triggerCheck();
    });
    window.addEventListener('pageshow', triggerCheck);
  },
  onRegisterError() {
    // Registro SW omitido silenciosamente en entornos no compatibles
  },
});

window.addEventListener('mdsuite:applyPwaUpdate', () => {
  void updateSW(true);
});

createRoot(document.getElementById('root')!).render(<App />);
