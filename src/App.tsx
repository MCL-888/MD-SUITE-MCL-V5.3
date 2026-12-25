/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import {useEffect} from 'react';
import {OfflineIndicator} from './components/OfflineIndicator';
import {PWAInstallButton} from './components/PWAInstallButton';
import {PWAUpdateBanner} from './components/PWAUpdateBanner';

const w = () => window as any;

const XMAS_BULBS = Array.from({length: 36}, (_, idx) => {
  const step = 40;
  const x = 20 + idx * step;
  const phase = idx % 4;
  const y = phase === 0 ? 5 : phase === 1 || phase === 3 ? 11 : 13.5;
  const palette = ['gold', 'red', 'green', 'cyan'] as const;
  return {x, y, color: palette[idx % 4], anim: `xmas-twinkle-${(idx % 4) + 1}`};
});

function ChristmasGarland() {
  const wirePath =
    'M0,2 ' +
    Array.from({length: 9}, (_, i) => {
      const x1 = i * 160 + 80;
      const x2 = (i + 1) * 160;
      return `Q${x1},16 ${x2},2`;
    }).join(' ');
  return (
    <div className="xmas-garland" aria-hidden="true">
      <svg
        className="xmas-garland-svg"
        viewBox="0 0 1440 24"
        preserveAspectRatio="xMidYMin slice"
      >
        <path d={wirePath} className="xmas-wire" fill="none" strokeWidth="1.25" />
        {XMAS_BULBS.map((b, i) => (
          <g key={i} className={`xmas-bulb xmas-bulb-${b.color} ${b.anim}`}>
            <rect x={b.x - 1.5} y={b.y - 3.6} width="3" height="3.2" rx="0.8" className="xmas-socket" />
            <circle cx={b.x} cy={b.y + 1.8} r="5.5" className="xmas-halo" />
            <ellipse cx={b.x} cy={b.y + 1.6} rx="2.7" ry="3.4" className="xmas-glass" />
          </g>
        ))}
      </svg>
    </div>
  );
}

function ChristmasHat({idPrefix = 'app'}: {idPrefix?: string}) {
  const redId = `xhatRed_${idPrefix}`;
  const foldId = `xhatFold_${idPrefix}`;
  const furId = `xhatFur_${idPrefix}`;
  const pomId = `xhatPom_${idPrefix}`;
  return (
    <svg className="xmas-hat" viewBox="0 0 64 52" aria-hidden="true">
      <defs>
        <linearGradient id={redId} x1="18%" y1="10%" x2="82%" y2="95%">
          <stop offset="0%" stopColor="#F87171" />
          <stop offset="42%" stopColor="#DC2626" />
          <stop offset="100%" stopColor="#881337" />
        </linearGradient>
        <linearGradient id={foldId} x1="0%" y1="0%" x2="100%" y2="100%">
          <stop offset="0%" stopColor="#B91C1C" />
          <stop offset="100%" stopColor="#7F1D1D" />
        </linearGradient>
        <linearGradient id={furId} x1="0%" y1="0%" x2="0%" y2="100%">
          <stop offset="0%" stopColor="#FFFFFF" />
          <stop offset="68%" stopColor="#F1F5F9" />
          <stop offset="100%" stopColor="#CBD5E1" />
        </linearGradient>
        <radialGradient id={pomId} cx="35%" cy="32%" r="68%">
          <stop offset="0%" stopColor="#FFFFFF" />
          <stop offset="65%" stopColor="#F1F5F9" />
          <stop offset="100%" stopColor="#CBD5E1" />
        </radialGradient>
      </defs>
      {/* Sombra suave sobre la esquina del emblema */}
      <ellipse cx="25" cy="43.5" rx="18" ry="3.2" fill="rgba(2,6,23,0.34)" />
      {/* Cuerpo principal del gorro */}
      <path
        d="M10 34 C12 18, 22 7, 36 8 C41 8.4, 44 12, 41 19 C39 24, 39 29, 40 34 Z"
        fill={`url(#${redId})`}
      />
      {/* Brillo de terciopelo en el lomo del gorro */}
      <path
        d="M14.5 31 C16.5 19, 24 11, 34.5 11.2 C27 13.5, 20.5 21, 18.5 31 Z"
        fill="rgba(255,255,255,0.22)"
      />
      {/* Pliegue interior y punta colgante animada con pompón */}
      <g className="xmas-hat-pom">
        <path
          d="M34 10 C42 9, 50 13, 53 22 C49 23.5, 45 22, 41 18 C39 15.5, 36 12.5, 34 10 Z"
          fill={`url(#${foldId})`}
        />
        <path
          d="M35.5 11.5 C42 11.2, 47.5 14.5, 50.5 20.5"
          fill="none"
          stroke="rgba(255,255,255,0.2)"
          strokeWidth="1.4"
          strokeLinecap="round"
        />
        <circle cx="53.5" cy="23.5" r="5.6" fill={`url(#${pomId})`} stroke="rgba(148,163,184,0.35)" strokeWidth="0.7" />
        <circle cx="51.7" cy="21.6" r="1.7" fill="#FFFFFF" opacity="0.85" />
        <path
          className="xmas-hat-spark"
          d="M57.5 11 L58.3 13.2 L60.5 14 L58.3 14.8 L57.5 17 L56.7 14.8 L54.5 14 L56.7 13.2 Z"
          fill="#FDE047"
        />
      </g>
      {/* Borde afelpado mullido */}
      <path
        d="M6.5 37.5 C5 33.5, 8.5 30.5, 13.5 31.5 C16.5 29.2, 22 29.2, 25.5 31 C29.5 29.2, 35 29.5, 38 31.5 C42.5 31, 45.2 34.5, 43.5 38.2 C42.5 41.2, 38.5 42.6, 33.5 42.2 C29 43.2, 22.5 43.2, 17.5 42.2 C11.5 42.8, 7.5 41, 6.5 37.5 Z"
        fill={`url(#${furId})`}
        stroke="rgba(148,163,184,0.38)"
        strokeWidth="0.8"
      />
      <path
        d="M10.5 34.2 C16 32.5, 32 32.5, 39.5 34.2"
        fill="none"
        stroke="#FFFFFF"
        strokeWidth="1.4"
        strokeLinecap="round"
        opacity="0.85"
      />
    </svg>
  );
}

export default function App() {
  useEffect(() => {
    void import('./mdSuiteEngine').then(({initMdSuite}) => {
      initMdSuite();
    });
  }, []);

  return (
    <>
      {/* ==================== 1. LOGIN / ACTIVATION / DEMO GATE ==================== */}
      <div id="loginGate" className="login-wrap hidden">
        <div className="login-col">
          <div className="hero-navy">
            <div className="xmas-sparkles" aria-hidden="true"></div>
            <div className="md-badge hero-logo">
              MD
              <ChristmasHat idPrefix="login" />
            </div>
            <div style={{flex: 1, minWidth: 0}}>
              <div className="head-font" style={{fontSize: '22px', fontWeight: 800, letterSpacing: '.5px'}}>
                MD SUITE MCL V5.3
              </div>
              <div style={{fontSize: '12.5px', color: '#93C5FD', fontWeight: 500}}>
                Refacciones MD · Acceso y Activación Local
              </div>
            </div>
            <PWAInstallButton compact />
            <button
              type="button"
              className="icon-circle-btn"
              onClick={() => w().toggleThemeQuick?.()}
              title="Cambiar tema"
            >
              🌓
            </button>
          </div>

          {/* Sign In Card */}
          <div id="loginSignInCard" className="card">
            <div className="sec-head">
              <h2 className="sec-title">Iniciar Sesión</h2>
              <span id="loginStatusBadge" className="badge b-ok">
                Master / Demo
              </span>
            </div>
            <p id="loginSubtitle" style={{fontSize: '12.5px', color: 'var(--muted)', margin: '0 0 12px 0'}}></p>

            <label className="field-lbl">Usuario (Ej. AMACAL o MDUS-001)</label>
            <input
              id="loginUser"
              className="inp"
              type="text"
              placeholder="AMACAL o MDUS-001"
              style={{marginBottom: '10px'}}
            />

            <label className="field-lbl">PIN (4 a 8 dígitos)</label>
            <div className="row-gap" style={{marginBottom: '14px'}}>
              <input
                id="loginPin"
                className="inp"
                type="password"
                inputMode="numeric"
                maxLength={8}
                placeholder="••••"
                onKeyDown={(e) => {
                  if (e.key === 'Enter') w().submitLogin?.();
                }}
              />
              <button
                className="btn btn-sec btn-sm"
                style={{flex: '0 0 auto', minHeight: '42px'}}
                type="button"
                onClick={() => w().togglePinVis?.('loginPin')}
              >
                👁️
              </button>
            </div>

            <button
              type="button"
              className="btn btn-pri"
              style={{width: '100%', marginBottom: '8px'}}
              onClick={() => w().submitLogin?.()}
            >
              Entrar a MD SUITE MCL V5.3
            </button>
            <div className="grid-2">
              <button type="button" className="btn btn-sec" onClick={() => w().startDemoSession?.()}>
                ▶ Modo Demo (2h)
              </button>
              <button type="button" className="btn btn-sec" onClick={() => w().switchLoginView?.(true)}>
                🔑 Activar Llave
              </button>
            </div>
          </div>

          {/* Initial Activation Card */}
          <div id="loginActivateCard" className="card cyan hidden">
            <div className="sec-head">
              <h2 className="sec-title">1. Registro y Activación Inicial</h2>
              <span className="badge b-info">1.ª vez</span>
            </div>
            <p style={{fontSize: '12.5px', color: 'var(--muted)', margin: '0 0 10px 0'}}>
              Completa tu Nombre completo, Correo electrónico y Usuario. Solicita tu llave al 9616996331 o correo
              alberto.macalb@gmail.com y luego ingrésala aquí junto con tu PIN.
            </p>

            <label className="field-lbl">Nombre completo</label>
            <input
              id="actFullName"
              className="inp"
              type="text"
              placeholder="Ej. Juan Pérez López"
              style={{marginBottom: '8px'}}
            />

            <label className="field-lbl">Correo electrónico</label>
            <input
              id="actEmail"
              className="inp"
              type="email"
              placeholder="correo@ejemplo.com"
              style={{marginBottom: '8px'}}
            />

            <label className="field-lbl">Usuario (código o identificador)</label>
            <input
              id="actUsername"
              className="inp"
              type="text"
              placeholder="Ej. MDUS-001"
              style={{marginBottom: '8px'}}
            />

            <label className="field-lbl">Asesor asignado (como aparece en Avance Diario)</label>
            <input
              id="actAdvisor"
              className="inp"
              type="text"
              placeholder="Ej. ALBERTO, ERICK, LIDIA..."
              style={{marginBottom: '8px', textTransform: 'uppercase'}}
            />

            <div className="grid-2" style={{marginBottom: '10px'}}>
              <button type="button" className="btn btn-green btn-sm" onClick={() => w().shareActivationRequest?.()}>
                📤 Compartir Solicitud
              </button>
              <button type="button" className="btn btn-sec btn-sm" onClick={() => w().emailActivationRequest?.()}>
                ✉️ Solicitar Correo
              </button>
            </div>

            <label className="field-lbl">Llave de activación</label>
            <input
              id="actKey"
              className="inp mono"
              type="text"
              placeholder="Ej. MD-XXXX-XXXX"
              style={{marginBottom: '8px', textTransform: 'uppercase'}}
            />

            <div className="grid-2" style={{marginBottom: '12px'}}>
              <div>
                <label className="field-lbl">Crea tu PIN</label>
                <input
                  id="actPin1"
                  className="inp"
                  type="password"
                  inputMode="numeric"
                  maxLength={8}
                  placeholder="4-8 dígitos"
                />
              </div>
              <div>
                <label className="field-lbl">Confirmar PIN</label>
                <input
                  id="actPin2"
                  className="inp"
                  type="password"
                  inputMode="numeric"
                  maxLength={8}
                  placeholder="Confirmar"
                />
              </div>
            </div>

            <button
              type="button"
              className="btn btn-pri"
              style={{width: '100%', marginBottom: '8px'}}
              onClick={() => w().completeActivation?.()}
            >
              🔑 Activar Aplicación y Guardar PIN
            </button>
            <div className="grid-2">
              <button type="button" className="btn btn-sec" onClick={() => w().startDemoSession?.()}>
                Probar Demo (2h)
              </button>
              <button type="button" className="btn btn-sec" onClick={() => w().switchLoginView?.(false)}>
                Volver a Login
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* ==================== 2. MAIN APPLICATION SHELL ==================== */}
      <div id="mainApp" className="app-shell hidden">
        <header className="topbar">
          <div className="xmas-sparkles" aria-hidden="true"></div>
          <div className="brand-row">
            <div className="md-badge">
              MD
              <ChristmasHat idPrefix="top" />
            </div>
            <div style={{minWidth: 0}}>
              <div className="brand-title">MD SUITE MCL V5.3</div>
              <div className="brand-subrow">
                <span id="topUserBadge" className="user-pill">
                  Local
                </span>
                <span className="secure-pill hide-wide">🛡️ Local · Seguro</span>
              </div>
            </div>
          </div>
          <div className="topbar-actions">
            <PWAInstallButton compact />
            <span className="secure-pill show-wide">🛡️ Local · Seguro</span>
            <button
              type="button"
              className="clients-pill"
              onClick={() => w().selectTab?.('clientes')}
              title="Ir a Clientes"
            >
              <span className="dot"></span>
              <span id="topClientsCount">3</span>
              <span className="show-wide" style={{fontWeight: 600, color: '#DBEAFE'}}>
                clientes
              </span>
            </button>
            <button
              type="button"
              id="soundToggleBtn"
              className="icon-circle-btn"
              onClick={() => w().toggleSoundQuick?.()}
              title="Activar o silenciar sonidos"
            >
              🔊
            </button>
            <button
              type="button"
              id="themeToggleBtn"
              className="icon-circle-btn"
              onClick={() => w().toggleThemeQuick?.()}
              title="Cambiar tema claro u oscuro"
            >
              🌙
            </button>
            <button
              type="button"
              className="icon-circle-btn"
              onClick={() => w().openAppInfoModal?.()}
              title="Información de la aplicación"
            >
              ⋮
            </button>
          </div>
        </header>

        <div className="main-body">
          <ChristmasGarland />
          <aside id="navRail" className="nav-rail"></aside>
          <main id="tabContent" className="content-scroll"></main>
        </div>

        <nav id="navBar" className="nav-bar"></nav>
      </div>

      {/* ==================== 3. MODALS & TOAST ==================== */}
      <div
        id="modalRoot"
        className="modal-backdrop hidden"
        onClick={(e) => {
          if (e.target === e.currentTarget) w().closeModal?.();
        }}
      >
        <div id="modalBody" className="modal-card"></div>
      </div>
      <div
        id="welcomeOverlay"
        className="welcome-overlay hidden"
        role="dialog"
        aria-modal="true"
        aria-labelledby="welcomeTitle"
        onClick={(e) => {
          if (e.target === e.currentTarget) w().dismissWelcomeCard?.();
        }}
      >
        <div id="welcomeCard" className="welcome-card">
          <div className="welcome-bar" />
          <div className="xmas-sparkles" aria-hidden="true"></div>
          <button
            type="button"
            className="welcome-close"
            onClick={() => w().dismissWelcomeCard?.()}
            aria-label="Cerrar bienvenida"
          >
            ✕
          </button>
          <div className="welcome-head">
            <div className="md-badge welcome-badge">
              MD
              <ChristmasHat idPrefix="welcome" />
            </div>
            <div className="welcome-meta">
              <span id="welcomeRolePill" className="welcome-pill">
                Sesión Iniciada
              </span>
              <h2 id="welcomeTitle" className="welcome-title">
                ¡Bienvenido!
              </h2>
              <p id="welcomeSub" className="welcome-sub">
                Refacciones MD · Todo listo para operar
              </p>
            </div>
          </div>
          <div className="welcome-footer">
            <button
              type="button"
              className="btn btn-pri btn-sm"
              onClick={() => w().dismissWelcomeCard?.()}
            >
              Cerrar
            </button>
          </div>
          <div className="welcome-progress">
            <div id="welcomeProgressFill" className="welcome-progress-fill" />
          </div>
        </div>
      </div>
      <div id="toastEl" className="toast hidden"></div>
      <OfflineIndicator />
      <PWAUpdateBanner />
    </>
  );
}
