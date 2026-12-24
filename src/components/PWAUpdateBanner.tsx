import React, {useEffect, useState} from 'react';

export const PWAUpdateBanner: React.FC = () => {
  const [ready, setReady] = useState(false);

  useEffect(() => {
    const onReady = () => setReady(true);
    window.addEventListener('mdsuite:pwaUpdateReady', onReady);
    return () => window.removeEventListener('mdsuite:pwaUpdateReady', onReady);
  }, []);

  if (!ready) return null;

  return (
    <div role="status" aria-live="polite" className="pwa-update-banner no-print">
      <span>Nueva versión lista (caché actualizado)</span>
      <div style={{display: 'flex', gap: '6px', flexShrink: 0}}>
        <button
          type="button"
          className="btn btn-pri btn-sm"
          style={{minHeight: '32px', padding: '4px 10px', fontSize: '11.5px'}}
          onClick={() => window.dispatchEvent(new CustomEvent('mdsuite:applyPwaUpdate'))}
        >
          Actualizar
        </button>
        <button
          type="button"
          className="btn btn-sec btn-sm"
          style={{minHeight: '32px', padding: '4px 8px', fontSize: '11.5px'}}
          onClick={() => setReady(false)}
          aria-label="Cerrar aviso"
        >
          ✕
        </button>
      </div>
    </div>
  );
};
