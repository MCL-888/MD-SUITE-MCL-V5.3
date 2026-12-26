import React, {useState} from 'react';
import {usePWAInstall} from '../hooks/usePWAInstall';

interface PWAInstallButtonProps {
  compact?: boolean;
}

export const PWAInstallButton: React.FC<PWAInstallButtonProps> = ({compact = false}) => {
  const {isInstallable, isInstalled, isIOS, install} = usePWAInstall();
  const [showIOSGuide, setShowIOSGuide] = useState(false);

  if (isInstalled) {
    return null;
  }

  if (isInstallable) {
    return (
      <button
        type="button"
        onClick={install}
        title="Instalar aplicación MD Suite"
        className={`pwa-install-btn${compact ? ' compact' : ''}`}
      >
        <span>📲</span>
        <span>{compact ? 'Instalar' : 'Instalar App'}</span>
      </button>
    );
  }

  if (isIOS) {
    return (
      <>
        <button
          type="button"
          onClick={() => setShowIOSGuide(true)}
          title="Agregar a Pantalla de Inicio en iOS Safari"
          className={`pwa-install-btn ios${compact ? ' compact' : ''}`}
        >
          <span>📲</span>
          <span>{compact ? 'iOS App' : 'Instalar en iOS'}</span>
        </button>

        {showIOSGuide && (
          <div className="modal-backdrop" onClick={(e) => e.target === e.currentTarget && setShowIOSGuide(false)}>
            <div className="modal-card pwa-ios-modal-card">
              <div className="sec-head">
                <h3 className="sec-title">Instalar MD Suite en iPhone / iPad</h3>
                <button type="button" className="btn btn-sec btn-sm" onClick={() => setShowIOSGuide(false)}>
                  ✕
                </button>
              </div>
              <p className="pwa-ios-desc">
                Para instalar esta aplicación y usarla sin conexión desde tu pantalla de inicio:
              </p>
              <div className="subcard pwa-ios-steps">
                <div className="pwa-ios-step">
                  1. Toca el botón <strong>Compartir</strong> (cuadro con flecha hacia arriba) en la barra de Safari.
                </div>
                <div className="pwa-ios-step">
                  2. Desplázate hacia abajo y toca <strong>Agregar a inicio</strong>.
                </div>
                <div className="pwa-ios-step">
                  3. Toca <strong>Agregar</strong> en la esquina superior derecha.
                </div>
              </div>
              <button
                type="button"
                className="btn btn-pri pwa-ios-done-btn"
                onClick={() => setShowIOSGuide(false)}
              >
                Entendido
              </button>
            </div>
          </div>
        )}
      </>
    );
  }

  return null;
};
