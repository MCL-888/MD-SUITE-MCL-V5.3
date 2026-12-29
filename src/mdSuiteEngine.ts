/* ============================================================================
   MD SUITE MCL V5.3 - MOTOR LOCAL / OFFLINE PARA NAVEGADOR Y PWA iOS SAFARI
============================================================================ */

import {
  buildFallbackDocFromText,
  consumeAndroidWidgetAction,
  copyRichHtmlToClipboard,
  dataUrlToFileSync,
  downloadBlobUniversal,
  formatShortDateEs,
  generateShareExcelBlob,
  generateSharePdfBlob,
  loadXlsxLib,
  openOutlookCompose,
  renderSharePngDataUrl,
  shareFileWithFallback,
  shareTextWithFallback,
  syncAndroidExpressInventory,
  updateAndroidVentasWidget,
  type ShareDocPayload,
} from './shareDocument';
import {
  ASESOR_MONTH_NAMES,
  ASESOR_STATUS_META,
  ASESOR_STATUS_ORDER,
  buildAsesorAppsScriptCode,
  buildAsesorExcelWorkbook,
  normalizeAsesorStatus,
  statusLabelFromKey,
  type AsesorExcelPayloadRow,
  type AsesorLedgerRow,
  type AsesorStatus,
} from './asesorHelpers';
import {
  getSoundPrefs,
  playButtonClickSound,
  playTabSwitchSound,
  playUploadErrorSound,
  playUploadSuccessSound,
  setSoundPrefs,
  type SoundPrefs,
} from './soundEffects';
import {
  TASK_CATEGORY_META,
  TASK_CATEGORY_ORDER,
  TASK_PRIORITY_META,
  TASK_PRIORITY_ORDER,
  TASK_STATUS_META,
  TASK_STATUS_ORDER,
  buildJornadaClipboardText,
  classifyTaskForJornada,
  countBusinessDaysOverdue,
  getNextMondayISO,
  getNextMxBusinessDayISO,
  getWeekRangeISO,
  isTaskOpen,
  isTaskOverdue,
  normalizeTaskCategory,
  normalizeTaskPriority,
  normalizeTaskStatus,
  sortTasksByPriorityAndDue,
  type AsesorTask,
  type AsesorTaskCategory,
  type AsesorTaskLinkType,
  type AsesorTaskPriority,
  type AsesorTaskStatus,
} from './asesorTasksHelper';
import {
  getNotifFiredMap,
  getNotificationPermissionState,
  getNotifPrefs,
  isAndroidNative,
  isMxBusinessDay,
  markNotifFired,
  requestNotificationPermission,
  saveNotifPrefs,
  scheduleAndroidBusinessNotifications,
  sendSystemNotification,
  type NotificationPermissionState,
  type NotificationPrefs,
} from './notificationsHelper';

let initialized = false;

export function initMdSuite() {
  if (initialized) {
    applyTheme();
    renderAuthOrApp();
    return;
  }
  initialized = true;

  // ---------- Constantes y Claves de Almacenamiento Local ----------
  const ADMIN_MASTER_USER = 'AMACAL';
  const ADMIN_MASTER_PIN = '9937';
  const ADMIN_MASTER_KEY = 'MD-ADMIN-9937';
  const ADMIN_CONTACT_EMAIL = 'alberto.macalb@gmail.com';
  const DEMO_DURATION_MS = 2 * 60 * 60 * 1000;

  const DRIVE_SYNC_URL = 'https://script.google.com/macros/s/AKfycbxqKIJv0mdC0AOSP_Abxt4gS11h8sEYzuxD2ZWGrxfBi8AIt66pOstsCwH7HMiHYk8_/exec';
  const DRIVE_SYNC_TOKEN = 'MD2027D';
  const DRIVE_FILE_MAP: Array<{apiKey: 'existencia' | 'cxc' | 'guias' | 'avance' | 'finanzas'; target: 'ex' | 'cob' | 'env' | 'ven' | 'fin'; label: string; aliases?: string[]}> = [
    {apiKey: 'existencia', target: 'ex', label: 'Existencias'},
    {apiKey: 'cxc', target: 'cob', label: 'Cobranza'},
    {apiKey: 'guias', target: 'env', label: 'Envíos'},
    {apiKey: 'avance', target: 'ven', label: 'Avance'},
    {apiKey: 'finanzas', target: 'fin', label: 'Corte de Finanzas', aliases: ['corte', 'corteFinanzas', 'corte_finanzas', 'pagos']},
  ];

  const LS_KEYS = {
    AUTH: 'md5_auth_profile',
    MDUS_SEQ: 'md5_mdus_seq',
    THEME: 'md5_theme_mode',
    CLIENTS: 'md5_clients',
    INVENTORY: 'md5_inventory',
    RECEIVABLES: 'md5_receivables',
    SHIPMENTS: 'md5_shipments',
    SALES: 'md5_sales',
    DESGLOSE: 'md5_sales_desglose',
    FINANZAS: 'md5_finanzas_corte',
    META: 'md5_metadata',
    DRIVE_MODS: 'md5_drive_mod_dates',
    WORKSPACE: 'md5_workspace_snapshot',
    MAIL_LOG: 'md5_mail_dispatch_log',
    MAIL_LOG_META: 'md5_mail_dispatch_meta',
    ASESOR_LEDGER: 'md5_asesor_ledger',
    ASESOR_LEDGER_META: 'md5_asesor_ledger_meta',
    ASESOR_TASKS: 'md5_asesor_tasks',
    ASESOR_TASKS_META: 'md5_asesor_tasks_meta',
  };
  let isDriveSyncing = false;
  let isMailLogSyncing = false;
  let isClientsSyncing = false;
  let isAsesorCloudSyncing = false;
  let isTasksCloudSyncing = false;

  // ---------- Datos Iniciales Precargados (3 Clientes de Ejemplo + Muestras) ----------
  const DEFAULT_CLIENTS = (
    [
      ['C900001', 'REFACCIONARIA EJEMPLO CENTRO', 'REFACCIONARIA', 'ESTADO DEMO', 'ZONA CENTRO', 48500],
      ['C900002', 'MOTOS Y SERVICIOS DEL SUR', 'DEALER', 'ESTADO DEMO', 'ZONA SUR', 82300],
      ['C900003', 'TALLER DEMO EXPRESS', 'CSA', 'ESTADO DEMO', 'ZONA NORTE', 26400],
    ] as [string, string, string, string, string, number][]
  ).map(([code, name, clientType, state, municipality, monthlyAvg]) => ({
    code,
    name,
    clientType,
    state,
    municipality,
    monthlyAvg,
  }));

  const SAMPLE_INVENTORY = (
    [
      ['01160508', 'ARANDELA BLOQUEO', 348, 2.1],
      ['01160717', 'SEGURO DE BLOQUEO', 14, 2.1],
      ['01170111', 'BALERO DE BOLAS', 62, 73.61],
      ['01190205', 'ARANDELA PRESION', 70, 1.4],
      ['03100335', 'BALERO DE AGUJAS', 238, 32.33],
      ['03170109', 'PERNO', 15, 5.0],
      ['14151021', 'RETEN DE ACEITE 30 X 17 X 6', 6, 12.88],
      ['15161069', 'GOMAS', 81, 4.83],
      ['16151066', 'TUERCA DE RAYO', 15915, 3.22],
      ['18201044', 'FOCO 12V 10W R 10W', 32, 13.19],
      ['20201029', 'FOCO 12V 21/5W', 26, 20.24],
      ['22151106', 'TAMBOR DE FRENO RE175 Y RE205', 46, 653.24],
    ] as [string, string, number, number][]
  ).map(([code, description, available, listPrice]) => ({code, description, available, listPrice}));

  const SAMPLE_RECEIVABLES = [
    {serie: 'ENTREFAC', docNumber: '900101', clientCode: 'C900001', clientName: 'REFACCIONARIA EJEMPLO CENTRO', amount: 4850.5, docDate: '2026-12-01', dueDate: '15/12/2026', reference: 'EJEMPLO-001', docClass: 'Entregas', advisor: 'Asesor Demo', proforma: '', extraCols: {}},
    {serie: 'ENTREFAC', docNumber: '900102', clientCode: 'C900002', clientName: 'MOTOS Y SERVICIOS DEL SUR', amount: 12340.0, docDate: '2026-12-05', dueDate: '20/12/2026', reference: 'EJEMPLO-002', docClass: 'Entregas', advisor: 'Asesor Demo', proforma: '', extraCols: {}},
    {serie: 'ENTREFAC', docNumber: '900103', clientCode: 'C900003', clientName: 'TALLER DEMO EXPRESS', amount: 1920.75, docDate: '2026-12-10', dueDate: '24/12/2026', reference: 'EJEMPLO-003', docClass: 'Entregas', advisor: 'Asesor Demo', proforma: '', extraCols: {}},
  ];

  const SAMPLE_SHIPMENTS = [
    {carrier: 'PAQUETE EXPRESS', guide: 'DEMO0100001', tracking: '000100000001', shipDate: '2026-12-10', clientCode: 'C900001', clientName: 'REFACCIONARIA EJEMPLO CENTRO', reference: 'PL-9001 E-900101', status: 'EN RUTA', boxes: '2', recipient: 'REFACCIONARIA EJEMPLO CENTRO', extraCols: {}},
    {carrier: 'PAQUETE EXPRESS', guide: 'DEMO0100002', tracking: '000100000002', shipDate: '2026-12-11', clientCode: 'C900002', clientName: 'MOTOS Y SERVICIOS DEL SUR', reference: 'PL-9002 E-900102', status: 'EN RUTA', boxes: '4', recipient: 'MOTOS Y SERVICIOS DEL SUR', extraCols: {}},
    {carrier: 'PAQUETE EXPRESS', guide: 'DEMO0100003', tracking: '000100000003', shipDate: '2026-12-12', clientCode: 'C900003', clientName: 'TALLER DEMO EXPRESS', reference: 'PL-9003 E-900103', status: 'ENTREGADO', boxes: '1', recipient: 'TALLER DEMO EXPRESS', extraCols: {}},
  ];

  const SAMPLE_SALES = (
    [
      ['C900001', 'REFACCIONARIA EJEMPLO CENTRO', 'SUCURSAL CENTRO', 28000, 6200, 8400, 5900, 48500, 21400, 4800, 5200, 3100, 34500, 41200, 34500, 0],
      ['C900002', 'MOTOS Y SERVICIOS DEL SUR', 'SUCURSAL SUR', 46500, 10200, 14100, 11500, 82300, 38900, 8100, 9400, 6200, 62600, 74500, 68100, 5500],
      ['C900003', 'TALLER DEMO EXPRESS', 'SUCURSAL NORTE', 15200, 3400, 4600, 3200, 26400, 14100, 2900, 3100, 1800, 21900, 25000, 21900, 0],
    ] as [string, string, string, number, number, number, number, number, number, number, number, number, number, number, number, number][]
  ).map(([clientCode, clientName, branch, oRef, oMan, oDes, oLub, oTot, rRef, rMan, rDes, rLub, rTot, pIng, pPrep, pNoPag]) => ({
    clientCode,
    clientName,
    branch,
    oRef,
    oMan,
    oDes,
    oLub,
    oTot,
    rRef,
    rMan,
    rDes,
    rLub,
    rTot,
    pIng,
    pPrep,
    pNoPag,
    extraCols: {},
  }));

  // ---------- Estado Global en Memoria + Persistencia Local ----------
  const State: any = {
    tab: 'asesor',
    themeMode: localStorage.getItem(LS_KEYS.THEME) || 'AUTO',
    asesorSub: 'JORNADA',
    asesorMonth: '',
    asesorFilterStatus: 'ALL',
    asesorSearch: '',
    asesorLedger: [] as AsesorLedgerRow[],
    asesorMeta: {
      seq: 1,
      lastCloudSyncAt: '',
      lastCloudStatus: '',
      sheetUrl: '',
      lastBackupAt: '',
      pendingSync: false,
    },
    asesorTasks: [] as AsesorTask[],
    asesorTasksMeta: {
      seq: 1,
      lastCloudSyncAt: '',
      pendingSync: false,
    },
    asesorTaskHorizon: 'SEMANA',
    asesorTaskCat: 'ALL',
    asesorTaskPrio: 'ALL',
    asesorTaskLink: 'ALL',
    asesorTaskSearch: '',
    jornadaCat: 'ALL',
    jornadaShowDone: false,
    auth: {activated: false, loggedIn: false, isDemo: false, demoExpiresAt: 0, fullName: '', email: '', username: '', advisorName: '', pinHash: '', activationKey: ''},
    mdusSeq: 1,
    clients: [],
    inventory: [],
    receivables: [],
    shipments: [],
    sales: [],
    desglose: [],
    finanzas: [],
    meta: {},

    exSub: 'CONSULTA',
    exExpressQ: '',
    exSingleCli: '',
    exSingleDisc: '',
    exSingleQ: '',
    exSingleList: [],
    exBatchCli: '',
    exBatchDisc: '',
    exBatchText: '',
    batchRes: null,
    pubQ: '',
    pubName: '',
    pubPhone: '',
    pubComments: '',
    pubCart: new Map(),

    cobSub: 'FILTRO',
    cobPeriod: 'DAY',
    cobDays: [],
    cobStart: '',
    cobEnd: '',
    cobMonth: '',
    cobSerie: 'ENTREFAC',
    cobSearch: '',
    cobAfterDoc: '',
    cobSort: 'ANTIGUEDAD',
    cobRes: null,
    cobExtraSheets: [],
    cobSelectedKeys: new Set<string>(),
    mailPayMode: 'SINGLE',
    mailSourceMode: 'CLIENT',
    mailFilterCli: '',
    mailDocQuery: '',
    mailDocSerie: 'ALL',
    mailSelectedKeys: new Set<string>(),
    mailPaste: '',
    mailRes: null,
    mailLog: [],
    mailLogMeta: {seq: 1, lastBackupAt: '', lastBackupStatus: '', pendingSync: false, lastPayMethod: 'Transferencia'},
    mailLogFilterMonth: 'ALL',
    mailLogFilterDate: '',
    mailLogFilterClient: '',
    mailLogFilterDoc: '',
    mailLogFilterFin: 'ALL',
    finAlertsFilter: 'UNCONFIRMED',
    finAlertsSearch: '',
    mailLogDayReportDate: '',
    mailLogOpen: true,

    envSub: 'BUSQUEDA',
    envAlertsFilter: 'MISSING',
    envAlertsSearch: '',
    envPeriod: 'DAY',
    envCarrier: 'ALL',
    envDate: '',
    envMonth: '',
    envSearch: '',
    envApplied: false,
    envGroups: [],

    venSub: 'MAIN',
    venQ: '',
    venType: 'ALL',
    venAmt: 'ALL',
    venOp: 'LT',
    venCustomVal: '',
    venExpanded: new Set(),
    dgCli: 'ALL',
    dgCat: 'ALL',
    dgState: 'ALL',
    dgSort: 'TOTAL',
    dgDesc: true,
    dgExpand: false,
    dgExpanded: new Set(),

    cliMode: 'NONE',
    cliType: 'ALL',
    cliState: 'ALL',
    cliLevel: 'ALL',
  };

  let demoTimerId: any = null;

  // ---------- Utilidades Generales y Formateo ----------
  const norm = (s: any) => String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
  const esc = (s: any) => String(s || '').replace(/[&<>"']/g, (c) => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c] || c));
  const money = (n: any) => '$' + (Number.isFinite(+n) ? +n : 0).toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2});
  const numVal = (v: any) => {
    const n = parseFloat(String(v ?? '').replace(/[^0-9.\-]/g, ''));
    return Number.isFinite(n) ? n : 0;
  };
  const pctInt = (r: number, o: number) => (o > 0 ? Math.round((r / o) * 100) : 0);
  const todayISO = () => {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  };
  const currentYM = () => todayISO().slice(0, 7);
  let _lastTodayISO = todayISO();
  function syncDefaultDates(force = false) {
    const t = todayISO();
    const ym = currentYM();
    const dayChanged = t !== _lastTodayISO;
    if (force || dayChanged || !State.cobStart) State.cobStart = t;
    if (force || dayChanged || !State.cobEnd) State.cobEnd = t;
    if (force || dayChanged || !State.cobMonth) State.cobMonth = ym;
    if (force || dayChanged || !State.envDate) State.envDate = t;
    if (force || dayChanged || !State.envMonth) State.envMonth = ym;
    if (dayChanged) _lastTodayISO = t;
  }
  const nowStamp = () => new Date().toLocaleString('es-MX');

  function excelDateToISO(raw: any) {
    if (raw === null || raw === undefined || raw === '') return '';
    if (raw instanceof Date && !isNaN(raw.getTime())) return raw.toISOString().slice(0, 10);
    const s = String(raw).trim();
    const n = Number(s);
    if (!isNaN(n) && n > 20000 && n < 90000) {
      const dt = new Date(Math.round((n - 25569) * 86400 * 1000));
      if (!isNaN(dt.getTime())) return dt.toISOString().slice(0, 10);
    }
    const iso = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (iso) {
      const y = iso[1], m = iso[2].padStart(2, '0'), d = iso[3].padStart(2, '0');
      if (+m >= 1 && +m <= 12 && +d >= 1 && +d <= 31) return `${y}-${m}-${d}`;
    }
    const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
    if (dmy) {
      const d = dmy[1].padStart(2, '0'), m = dmy[2].padStart(2, '0'), y = dmy[3];
      if (+m >= 1 && +m <= 12 && +d >= 1 && +d <= 31) return `${y}-${m}-${d}`;
    }
    const dmy2 = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2})(?:\s|$)/);
    if (dmy2) {
      const d = dmy2[1].padStart(2, '0'), m = dmy2[2].padStart(2, '0'), y = `20${dmy2[3]}`;
      if (+m >= 1 && +m <= 12 && +d >= 1 && +d <= 31) return `${y}-${m}-${d}`;
    }
    return s.slice(0, 10);
  }
  function formatDMY(raw: any) {
    const iso = excelDateToISO(raw);
    const m = iso.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    return m ? `${m[3]}/${m[2]}/${m[1]}` : iso;
  }
  function parseReportDateFromText(rawText: string): string {
    const s = String(rawText || '').trim();
    if (!s) return '';
    const months: Record<string, string> = {
      ene: '01', enero: '01', jan: '01',
      feb: '02', febrero: '02',
      mar: '03', marzo: '03',
      abr: '04', abril: '04', apr: '04',
      may: '05', mayo: '05',
      jun: '06', junio: '06',
      jul: '07', julio: '07',
      ago: '08', agosto: '08', aug: '08',
      sep: '09', sept: '09', septiembre: '09', setiembre: '09',
      oct: '10', octubre: '10',
      nov: '11', noviembre: '11',
      dic: '12', diciembre: '12', dec: '12',
    };
    // 1) YYYY-MM-DD or YYYY/MM/DD
    const iso = s.match(/\b(20\d{2}|19\d{2})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})\b/);
    if (iso) {
      const m = parseInt(iso[2], 10);
      const d = parseInt(iso[3], 10);
      if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
        return `${String(d).padStart(2, '0')}/${String(m).padStart(2, '0')}/${iso[1]}`;
      }
    }
    // 2) DD/MM/YYYY or DD-MM-YYYY or DD/MM/YY
    const dmy = s.match(/\b(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})\b/);
    if (dmy) {
      let d = parseInt(dmy[1], 10);
      let m = parseInt(dmy[2], 10);
      let y = dmy[3];
      if (y.length === 2) y = (parseInt(y, 10) < 70 ? '20' : '19') + y;
      if (m > 12 && d <= 12) {
        const tmp = d;
        d = m;
        m = tmp;
      }
      if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
        return `${String(d).padStart(2, '0')}/${String(m).padStart(2, '0')}/${y}`;
      }
    }
    // 3) 11 dic 2026 / 11 de diciembre de 2026 / 11-dic-26
    const txtDM = s
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .match(/\b(\d{1,2})\s*(?:de\s+|[\-\/\s\.])+([a-z]{3,12})(?:\s*(?:de\s+|del\s+|[\-\/\s\.])+(\d{2,4}))?\b/);
    if (txtDM && months[txtDM[2]]) {
      const d = parseInt(txtDM[1], 10);
      let y = txtDM[3] || String(new Date().getFullYear());
      if (y.length === 2) y = (parseInt(y, 10) < 70 ? '20' : '19') + y;
      if (d >= 1 && d <= 31) {
        return `${String(d).padStart(2, '0')}/${months[txtDM[2]]}/${y}`;
      }
    }
    // 4) Compact YYYYMMDD or DDMMYYYY in filenames
    const compYmd = s.match(/\b(20\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])\b/);
    if (compYmd) return `${compYmd[3]}/${compYmd[2]}/${compYmd[1]}`;
    const compDmy = s.match(/\b(0[1-9]|[12]\d|3[01])(0[1-9]|1[0-2])(20\d{2})\b/);
    if (compDmy) return `${compDmy[1]}/${compDmy[2]}/${compDmy[3]}`;
    return '';
  }
  function extractVentasReportDate(wb: any, depSheetName: string, hIdx: number, fileName: string, xlsxLib?: any): string {
    const candidates: {dmy: string; score: number}[] = [];
    const sheetOrder = [depSheetName, ...wb.SheetNames.filter((n: string) => n !== depSheetName)];
    sheetOrder.forEach((sName: string, sIdx: number) => {
      const ws = wb.Sheets[sName];
      if (!ws || !ws['!ref'] || !xlsxLib?.utils) return;
      const range = xlsxLib.utils.decode_range(ws['!ref']);
      const maxR = sIdx === 0 ? Math.min(range.e.r, Math.max(hIdx + 1, 6)) : Math.min(range.e.r, 6);
      const maxC = Math.min(range.e.c, 35);
      for (let r = range.s.r; r <= maxR; r++) {
        let rowHasKw = false;
        for (let c = range.s.c; c <= maxC; c++) {
          const cell = ws[xlsxLib.utils.encode_cell({r, c})];
          if (!cell) continue;
          const rawTxt = String(cell.w ?? cell.v ?? '');
          if (/(fecha|reporte|corte|avance|dia|día|periodo|al\s+\d)/i.test(rawTxt)) {
            rowHasKw = true;
          }
        }
        for (let c = range.s.c; c <= maxC; c++) {
          const cell = ws[xlsxLib.utils.encode_cell({r, c})];
          if (!cell) continue;
          let dmy = '';
          const wStr = String(cell.w ?? '').trim();
          if (cell.t === 'd' && cell.v instanceof Date && !isNaN(cell.v.getTime())) {
            dmy = formatDMY(cell.v);
          } else if (cell.t === 'n' && typeof cell.v === 'number' && cell.v > 36526 && cell.v < 73050 && !/\$/.test(wStr)) {
            const zStr = String(cell.z || '');
            if (/[dy]/i.test(zStr) || /[\/\-]/.test(wStr) || /(ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic|jan|apr|aug|dec)/i.test(wStr)) {
              dmy = formatDMY(cell.v);
            }
          } else {
            dmy = parseReportDateFromText(wStr || String(cell.v ?? ''));
          }
          if (dmy) {
            const cellKw = /(fecha|reporte|corte|avance|al\s+\d)/i.test(String(cell.w ?? cell.v ?? ''));
            const score = (sIdx === 0 ? 100 : 50) + (rowHasKw ? 30 : 0) + (cellKw ? 20 : 0) - r * 2;
            candidates.push({dmy, score});
          }
        }
      }
    });
    if (candidates.length) {
      candidates.sort((a, b) => b.score - a.score);
      return candidates[0].dmy;
    }
    const fromName = parseReportDateFromText(fileName);
    if (fromName) return fromName;
    if (wb.Props?.ModifiedDate) {
      const fromProp = formatDMY(wb.Props.ModifiedDate);
      if (/^\d{2}\/\d{2}\/\d{4}$/.test(fromProp)) return fromProp;
    }
    return formatDMY(todayISO());
  }
  function getVentasReportDate() {
    return State.meta.venReportDate || formatDMY(todayISO());
  }
  function normalizeClientCode(raw: any) {
    const c = String(raw || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
    if (!c) return '';
    if (/^C\d+$/.test(c)) return 'C' + c.slice(1).padStart(6, '0');
    if (/^\d+$/.test(c)) return 'C' + c.padStart(6, '0');
    return c;
  }
  const toast: ((msg: string, durationMs?: number) => void) & {_t?: any} = (msg: string, durationMs = 2800) => {
    const el = document.getElementById('toastEl');
    if (!el) return;
    el.textContent = msg;
    el.classList.remove('hidden');
    clearTimeout(toast._t);
    toast._t = setTimeout(() => el.classList.add('hidden'), durationMs);
  };

  // ---------- Seguridad y Autenticación (Exacto a AuthSecurityManager) ----------
  function normalizeMdUserCode(raw: any) {
    const s = String(raw || '').trim().toUpperCase();
    if (!s) return '';
    if (s === ADMIN_MASTER_USER || s === 'DEMO') return s;
    const m1 = s.match(/^MDUS[-_\s]*(\d+)$/);
    if (m1) return 'MDUS-' + String(Math.max(1, parseInt(m1[1], 10) || 1)).padStart(3, '0');
    const m2 = s.match(/^(\d+)$/);
    if (m2) return 'MDUS-' + String(Math.max(1, parseInt(m2[1], 10) || 1)).padStart(3, '0');
    return s;
  }
  function legacyCompatHash(str: string) {
    let h1 = 0x811c9dc5 >>> 0;
    let h2 = 0x01000193 >>> 0;
    for (let i = 0; i < str.length; i++) {
      const ch = str.charCodeAt(i);
      h1 = Math.imul((h1 ^ ch) >>> 0, 0x01000193) >>> 0;
      h2 = (Math.imul(h2, 31) + ch + i * 17) >>> 0;
    }
    return (h1.toString(16).padStart(8, '0') + h2.toString(16).padStart(8, '0')).toUpperCase();
  }
  function normalizeAdvisorKey(raw: any): string {
    return String(raw || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toUpperCase()
      .replace(/\s+/g, ' ')
      .trim();
  }
  function resolveActiveAdvisor(): string {
    if (State.auth?.isDemo) return '';
    if (normalizeMdUserCode(State.auth?.username) === ADMIN_MASTER_USER) return 'ALBERTO';
    return normalizeAdvisorKey(State.auth?.advisorName);
  }
  function formatActiveAdvisorLabel(): string {
    if (State.auth?.isDemo) return 'Demo';
    const adv = resolveActiveAdvisor();
    if (normalizeMdUserCode(State.auth?.username) === ADMIN_MASTER_USER) return 'ALBERTO (Alberto Macal Blanco)';
    return adv || 'Sin definir';
  }
  function matchesAdvisorName(rowAdvisor: any, targetAdvisor: string): boolean {
    const r = normalizeAdvisorKey(rowAdvisor);
    const t = normalizeAdvisorKey(targetAdvisor);
    if (!r || !t) return false;
    if (r === t) return true;
    const rFirst = r.split(' ')[0];
    const tFirst = t.split(' ')[0];
    if (r.includes(' ') && r.startsWith(t + ' ')) return true;
    if (t.includes(' ') && r === tFirst && r.length >= 3) return true;
    if (t.includes(' ') && r.includes(' ') && rFirst === tFirst && r.includes('MACAL') && t.includes('MACAL')) return true;
    return false;
  }
  function computeActivationKey(fullName: string, email: string, username: string, advisorName = '') {
    const u = normalizeMdUserCode(username);
    const adv = normalizeAdvisorKey(advisorName);
    const seed = adv
      ? `${norm(fullName)}|${norm(email)}|${u}|${adv}|REFACCIONES_MD_2026`
      : `${norm(fullName)}|${norm(email)}|${u}|REFACCIONES_MD_2026`;
    const raw = legacyCompatHash(seed);
    return `MD-${raw.slice(0, 4)}-${raw.slice(4, 8)}`;
  }
  function isValidActivationKey(entered: string, fullName: string, email: string, username: string, advisorName = '') {
    const c = String(entered || '').trim().toUpperCase();
    if (!c) return false;
    return c === computeActivationKey(fullName, email, username, advisorName) || c === ADMIN_MASTER_KEY;
  }
  async function hashPinSecure(pin: string) {
    const clean = String(pin || '').trim();
    const saltBytes = new Uint8Array(16);
    if (window.crypto && crypto.getRandomValues) crypto.getRandomValues(saltBytes);
    else for (let i = 0; i < 16; i++) saltBytes[i] = Math.floor(Math.random() * 256);
    const saltHex = Array.from(saltBytes, (b) => b.toString(16).padStart(2, '0')).join('');
    if (window.crypto && crypto.subtle) {
      const enc = new TextEncoder();
      const key = await crypto.subtle.importKey('raw', enc.encode(clean), 'PBKDF2', false, ['deriveBits']);
      const bits = await crypto.subtle.deriveBits({name: 'PBKDF2', salt: saltBytes, iterations: 100000, hash: 'SHA-256'}, key, 256);
      const hashHex = Array.from(new Uint8Array(bits), (b) => b.toString(16).padStart(2, '0')).join('');
      return `PBKDF2$${saltHex}$${hashHex}`;
    }
    return `COMPAT$${saltHex}$${legacyCompatHash(saltHex + '|' + clean)}`;
  }
  async function verifyPinSecure(pin: string, stored: string) {
    const clean = String(pin || '').trim();
    if (!clean || !stored) return false;
    const parts = stored.split('$');
    if (parts.length !== 3) return false;
    if (parts[0] === 'PBKDF2' && window.crypto && crypto.subtle) {
      const matches = parts[1].match(/.{2}/g);
      if (!matches) return false;
      const saltBytes = new Uint8Array(matches.map((h) => parseInt(h, 16)));
      const enc = new TextEncoder();
      const key = await crypto.subtle.importKey('raw', enc.encode(clean), 'PBKDF2', false, ['deriveBits']);
      const bits = await crypto.subtle.deriveBits({name: 'PBKDF2', salt: saltBytes, iterations: 100000, hash: 'SHA-256'}, key, 256);
      const hashHex = Array.from(new Uint8Array(bits), (b) => b.toString(16).padStart(2, '0')).join('');
      return hashHex === parts[2];
    }
    if (parts[0] === 'COMPAT') return legacyCompatHash(parts[1] + '|' + clean) === parts[2];
    return false;
  }
  function activeUserSignature() {
    if (State.auth.isDemo) return 'MODO DEMO (2h)';
    if (State.auth.username) return State.auth.fullName ? `${State.auth.fullName} (${State.auth.username})` : State.auth.username;
    return 'Alberto Macal';
  }
  function cleanFilenameToken(val: any, fallback = 'GENERAL', maxLen = 36) {
    const cleaned = String(val || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toUpperCase()
      .replace(/[^A-Z0-9\-]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, maxLen)
      .replace(/^_+|_+$/g, '');
    return cleaned || fallback;
  }
  function activeUserCode() {
    if (State.auth.isDemo) return 'DEMO';
    if (State.auth.username) return cleanFilenameToken(State.auth.username, 'MD', 24);
    return 'LOCAL';
  }
  function buildDocFilename(docType: string, account = 'GENERAL', dateInput?: any) {
    const tipo = cleanFilenameToken(docType, 'DOC', 8);
    const cuenta = cleanFilenameToken(account, 'GENERAL', 36);
    const fecha = formatShortDateEs(dateInput);
    const usuario = activeUserCode();
    return `${tipo}_${cuenta}_${fecha}_MD_${usuario}`;
  }

  // ---------- Persistencia LocalStorage ----------
  function buildDesgloseFallback(salesRows: any[], clientsList: any[]) {
    const cMap = new Map(clientsList.map((c) => [c.code.toUpperCase(), c]));
    return salesRows.map((r) => {
      const cm = cMap.get(r.clientCode.toUpperCase());
      return {
        clientCode: r.clientCode,
        clientName: r.clientName,
        branch: r.branch,
        state: (cm && cm.state) || 'SIN ESTADO',
        bgp2w: r.rRef || 0,
        bgp3w: r.rMan || 0,
        advance: r.rDes || 0,
        bgo: r.rLub || 0,
      };
    });
  }
  const VALID_WORKSPACE_TABS = new Set(['asesor', 'existencias', 'cobranza', 'envios', 'ventas', 'clientes', 'cargas']);
  let _wsSaveTimer: any = null;
  let _wsBooting = false;
  let _lastTabScrollTop = 0;
  let _pendingRestoreScrollTop = 0;
  let _lastExSingleWinCount = 0;
  let _lastVenWinCount = 0;

  function cleanupTransientWindowCaches(leavingTab?: string) {
    const win = window as any;
    if (!leavingTab || leavingTab === 'existencias') {
      for (let i = 0; i < _lastExSingleWinCount; i++) {
        delete win['_exMsg_' + i];
        delete win['_exDoc_' + i];
      }
      _lastExSingleWinCount = 0;
      delete win._exExpMsg;
      delete win._exExpDoc;
      delete win._exListMsg;
      delete win._exListDoc;
    }
    if (!leavingTab || leavingTab === 'ventas') {
      for (let i = 0; i < _lastVenWinCount; i++) {
        delete win['_venWa_' + i];
        delete win['_venDoc_' + i];
      }
      _lastVenWinCount = 0;
      delete win._venAllWa;
      delete win._venAllDoc;
      delete win._venGroupsCache;
      delete win._dgWa;
      delete win._dgDoc;
      Object.keys(win).forEach((k) => {
        if (k.startsWith('_venBrWa_') || k.startsWith('_venBrDoc_')) delete win[k];
      });
    }
    if (!leavingTab || leavingTab === 'clientes') {
      delete win._cliShare;
      delete win._cliShareDoc;
    }
  }

  function resetTransientWorkspaceState(clearPersisted = false) {
    State.tab = 'existencias';
    State.exSub = 'CONSULTA';
    State.exExpressQ = '';
    State.exSingleCli = '';
    State.exSingleDisc = '';
    State.exSingleQ = '';
    State.exSingleList = [];
    State.exBatchCli = '';
    State.exBatchDisc = '';
    State.exBatchText = '';
    State.batchRes = null;
    State.pubQ = '';
    State.pubName = '';
    State.pubPhone = '';
    State.pubComments = '';
    State.pubCart = new Map();
    State.cobSub = 'FILTRO';
    State.cobPeriod = 'DAY';
    State.cobDays = [];
    State.cobStart = todayISO();
    State.cobEnd = todayISO();
    State.cobMonth = currentYM();
    State.cobSerie = 'ENTREFAC';
    State.cobSearch = '';
    State.cobAfterDoc = '';
    State.cobSort = 'ANTIGUEDAD';
    State.cobRes = null;
    State.cobExtraSheets = [];
    State.cobSelectedKeys = new Set<string>();
    State.mailPayMode = 'SINGLE';
    State.mailSourceMode = 'CLIENT';
    State.mailFilterCli = '';
    State.mailDocQuery = '';
    State.mailDocSerie = 'ALL';
    State.mailSelectedKeys = new Set<string>();
    State.mailPaste = '';
    State.mailRes = null;
    State.envPeriod = 'DAY';
    State.envCarrier = 'ALL';
    State.envDate = todayISO();
    State.envMonth = currentYM();
    State.envSearch = '';
    State.envApplied = false;
    State.envGroups = [];
    State.venSub = 'MAIN';
    State.venQ = '';
    State.venType = 'ALL';
    State.venAmt = 'ALL';
    State.venOp = 'LT';
    State.venCustomVal = '';
    State.venExpanded = new Set();
    State.dgCli = 'ALL';
    State.dgCat = 'ALL';
    State.dgState = 'ALL';
    State.dgSort = 'TOTAL';
    State.dgDesc = true;
    State.dgExpand = false;
    State.dgExpanded = new Set();
    State.cliMode = 'NONE';
    State.cliType = 'ALL';
    State.cliState = 'ALL';
    State.cliLevel = 'ALL';
    _lastTabScrollTop = 0;
    _pendingRestoreScrollTop = 0;
    cleanupTransientWindowCaches();
    if (clearPersisted) {
      if (_wsSaveTimer !== null) {
        clearTimeout(_wsSaveTimer);
        _wsSaveTimer = null;
      }
      try {
        localStorage.removeItem(LS_KEYS.WORKSPACE);
      } catch {}
    }
  }

  function buildWorkspaceSnapshotPayload() {
    const tc = document.getElementById('tabContent');
    const scrollTop = tc ? tc.scrollTop : _lastTabScrollTop;
    if (tc) _lastTabScrollTop = tc.scrollTop;
    return {
      v: 1,
      savedAt: Date.now(),
      tab: VALID_WORKSPACE_TABS.has(State.tab) ? State.tab : 'asesor',
      asesorSub: State.asesorSub || 'JORNADA',
      asesorMonth: State.asesorMonth || '',
      asesorFilterStatus: State.asesorFilterStatus || 'ALL',
      asesorSearch: State.asesorSearch || '',
      scrollTop: Math.max(0, Math.round(scrollTop || 0)),
      exSub: State.exSub,
      exExpressQ: State.exExpressQ,
      exSingleCli: State.exSingleCli,
      exSingleDisc: State.exSingleDisc,
      exSingleQ: State.exSingleQ,
      exSingleList: Array.isArray(State.exSingleList) ? State.exSingleList.slice(0, 150) : [],
      exBatchCli: State.exBatchCli,
      exBatchDisc: State.exBatchDisc,
      exBatchText: State.exBatchText,
      exBatchRan: !!State.batchRes,
      pubQ: State.pubQ,
      pubName: State.pubName,
      pubPhone: State.pubPhone,
      pubComments: State.pubComments,
      pubCart: State.pubCart instanceof Map ? Array.from(State.pubCart.entries()).slice(0, 150) : [],
      cobSub: State.cobSub,
      cobPeriod: State.cobPeriod,
      cobDays: Array.isArray(State.cobDays) ? State.cobDays.slice(0, 12) : [],
      cobStart: State.cobStart,
      cobEnd: State.cobEnd,
      cobMonth: State.cobMonth,
      cobSerie: State.cobSerie,
      cobSearch: State.cobSearch,
      cobAfterDoc: State.cobAfterDoc,
      cobSort: State.cobSort,
      cobRan: !!State.cobRes,
      cobExtraSheets: Array.isArray(State.cobExtraSheets) ? State.cobExtraSheets.slice(0, 8) : [],
      cobSelectedKeys: State.cobSelectedKeys instanceof Set ? Array.from(State.cobSelectedKeys).slice(0, 1500) : [],
      mailPayMode: State.mailPayMode,
      mailSourceMode: State.mailSourceMode,
      mailFilterCli: State.mailFilterCli,
      mailDocQuery: State.mailDocQuery,
      mailDocSerie: State.mailDocSerie,
      mailSelectedKeys: State.mailSelectedKeys instanceof Set ? Array.from(State.mailSelectedKeys).slice(0, 1500) : [],
      mailPaste: State.mailPaste,
      mailRan: !!State.mailRes,
      envSub: State.envSub,
      envAlertsFilter: State.envAlertsFilter,
      envAlertsSearch: State.envAlertsSearch,
      envPeriod: State.envPeriod,
      envCarrier: State.envCarrier,
      envDate: State.envDate,
      envMonth: State.envMonth,
      envSearch: State.envSearch,
      envApplied: !!State.envApplied,
      venSub: State.venSub,
      venQ: State.venQ,
      venType: State.venType,
      venAmt: State.venAmt,
      venOp: State.venOp,
      venCustomVal: State.venCustomVal,
      venExpanded: State.venExpanded instanceof Set ? Array.from(State.venExpanded).slice(0, 500) : [],
      dgCli: State.dgCli,
      dgCat: State.dgCat,
      dgState: State.dgState,
      dgSort: State.dgSort,
      dgDesc: !!State.dgDesc,
      dgExpand: !!State.dgExpand,
      dgExpanded: State.dgExpanded instanceof Set ? Array.from(State.dgExpanded).slice(0, 500) : [],
      cliMode: State.cliMode,
      cliType: State.cliType,
      cliState: State.cliState,
      cliLevel: State.cliLevel,
    };
  }

  let _lastWorkspaceJson = '';
  function saveWorkspaceSnapshotNow() {
    if (_wsSaveTimer !== null) {
      clearTimeout(_wsSaveTimer);
      _wsSaveTimer = null;
    }
    if (_wsBooting || !isSessionValid()) return;
    try {
      const payload = buildWorkspaceSnapshotPayload();
      const serialized = JSON.stringify(payload);
      if (serialized === _lastWorkspaceJson) return;
      try {
        localStorage.setItem(LS_KEYS.WORKSPACE, serialized);
        _lastWorkspaceJson = serialized;
      } catch {
        payload.cobExtraSheets = [];
        const compact = JSON.stringify(payload);
        localStorage.setItem(LS_KEYS.WORKSPACE, compact);
        _lastWorkspaceJson = compact;
      }
    } catch {
      // Ignore silent background save errors
    }
  }

  function scheduleWorkspaceSave(delayMs = 240) {
    if (_wsBooting || !isSessionValid()) return;
    if (_wsSaveTimer !== null) clearTimeout(_wsSaveTimer);
    _wsSaveTimer = setTimeout(() => {
      _wsSaveTimer = null;
      saveWorkspaceSnapshotNow();
    }, delayMs);
  }

  function restoreWorkspaceSnapshot() {
    _wsBooting = true;
    try {
      const raw = localStorage.getItem(LS_KEYS.WORKSPACE);
      if (!raw) return;
      const ws = JSON.parse(raw);
      if (!ws || typeof ws !== 'object') return;
      if (typeof ws.tab === 'string' && VALID_WORKSPACE_TABS.has(ws.tab)) State.tab = ws.tab;
      if (typeof ws.asesorSub === 'string' && ['JORNADA', 'TAREAS'].includes(ws.asesorSub)) State.asesorSub = ws.asesorSub;
      else if (ws.asesorSub === 'CONTROL') State.asesorSub = 'JORNADA';
      if (typeof ws.asesorMonth === 'string' && /^\d{4}-\d{2}$/.test(ws.asesorMonth)) State.asesorMonth = ws.asesorMonth;
      if (typeof ws.asesorFilterStatus === 'string') State.asesorFilterStatus = ws.asesorFilterStatus;
      if (typeof ws.asesorSearch === 'string') State.asesorSearch = ws.asesorSearch;
      if (typeof ws.scrollTop === 'number' && Number.isFinite(ws.scrollTop)) {
        _pendingRestoreScrollTop = Math.max(0, ws.scrollTop);
        _lastTabScrollTop = _pendingRestoreScrollTop;
      }
      if (['CONSULTA', 'EXPRESS', 'LOTE', 'PUBLICO'].includes(ws.exSub)) State.exSub = ws.exSub;
      if (typeof ws.exExpressQ === 'string') State.exExpressQ = ws.exExpressQ;
      if (typeof ws.exSingleCli === 'string') State.exSingleCli = ws.exSingleCli;
      if (typeof ws.exSingleDisc === 'string' || typeof ws.exSingleDisc === 'number') State.exSingleDisc = String(ws.exSingleDisc);
      if (typeof ws.exSingleQ === 'string') State.exSingleQ = ws.exSingleQ;
      if (Array.isArray(ws.exSingleList)) State.exSingleList = ws.exSingleList;
      if (typeof ws.exBatchCli === 'string') State.exBatchCli = ws.exBatchCli;
      if (typeof ws.exBatchDisc === 'string' || typeof ws.exBatchDisc === 'number') State.exBatchDisc = String(ws.exBatchDisc);
      if (typeof ws.exBatchText === 'string') State.exBatchText = ws.exBatchText;
      if (typeof ws.pubQ === 'string') State.pubQ = ws.pubQ;
      if (typeof ws.pubName === 'string') State.pubName = ws.pubName;
      if (typeof ws.pubPhone === 'string') State.pubPhone = ws.pubPhone;
      if (typeof ws.pubComments === 'string') State.pubComments = ws.pubComments;
      if (Array.isArray(ws.pubCart)) {
        State.pubCart = new Map(ws.pubCart.filter((e: any) => Array.isArray(e) && e.length === 2));
      }
      if (['FILTRO', 'CORREO', 'CONTROL', 'ALERTAS'].includes(ws.cobSub)) State.cobSub = ws.cobSub;
      if (['ALL', 'DAY', 'MONTH'].includes(ws.cobPeriod)) State.cobPeriod = ws.cobPeriod;
      if (Array.isArray(ws.cobDays)) State.cobDays = ws.cobDays.filter((x: any) => typeof x === 'string');
      if (typeof ws.cobStart === 'string' && ws.cobStart) State.cobStart = ws.cobStart;
      if (typeof ws.cobEnd === 'string' && ws.cobEnd) State.cobEnd = ws.cobEnd;
      if (typeof ws.cobMonth === 'string' && ws.cobMonth) State.cobMonth = ws.cobMonth;
      if (typeof ws.cobSerie === 'string') State.cobSerie = ws.cobSerie;
      if (typeof ws.cobSearch === 'string') State.cobSearch = ws.cobSearch;
      if (typeof ws.cobAfterDoc === 'string') State.cobAfterDoc = ws.cobAfterDoc;
      if (['ANTIGUEDAD', 'CLIENTE', 'ALFABETICO'].includes(ws.cobSort)) State.cobSort = ws.cobSort;
      if (Array.isArray(ws.cobExtraSheets)) State.cobExtraSheets = ws.cobExtraSheets;
      if (Array.isArray(ws.cobSelectedKeys)) State.cobSelectedKeys = new Set(ws.cobSelectedKeys.filter((x: any) => typeof x === 'string'));
      if (['SINGLE', 'PER_DOC'].includes(ws.mailPayMode)) State.mailPayMode = ws.mailPayMode;
      if (['CLIENT', 'DOCS', 'MANUAL'].includes(ws.mailSourceMode)) State.mailSourceMode = ws.mailSourceMode;
      if (typeof ws.mailFilterCli === 'string') State.mailFilterCli = ws.mailFilterCli;
      if (typeof ws.mailDocQuery === 'string') State.mailDocQuery = ws.mailDocQuery;
      if (typeof ws.mailDocSerie === 'string') State.mailDocSerie = ws.mailDocSerie;
      if (Array.isArray(ws.mailSelectedKeys)) State.mailSelectedKeys = new Set(ws.mailSelectedKeys.filter((x: any) => typeof x === 'string'));
      if (typeof ws.mailPaste === 'string') State.mailPaste = ws.mailPaste;
      if (['BUSQUEDA', 'ALERTAS'].includes(ws.envSub)) State.envSub = ws.envSub;
      if (['MISSING', 'OVERDUE_48', 'WARN_24_48', 'PENDING_24', 'DONE', 'ALL'].includes(ws.envAlertsFilter)) State.envAlertsFilter = ws.envAlertsFilter;
      if (typeof ws.envAlertsSearch === 'string') State.envAlertsSearch = ws.envAlertsSearch;
      if (['ALL', 'DAY', 'MONTH'].includes(ws.envPeriod)) State.envPeriod = ws.envPeriod;
      if (typeof ws.envCarrier === 'string') State.envCarrier = ws.envCarrier;
      if (typeof ws.envDate === 'string' && ws.envDate) State.envDate = ws.envDate;
      if (typeof ws.envMonth === 'string' && ws.envMonth) State.envMonth = ws.envMonth;
      if (typeof ws.envSearch === 'string') State.envSearch = ws.envSearch;
      if (['MAIN', 'DESGLOSE'].includes(ws.venSub)) State.venSub = ws.venSub;
      if (typeof ws.venQ === 'string') State.venQ = ws.venQ;
      if (typeof ws.venType === 'string') State.venType = ws.venType;
      if (typeof ws.venAmt === 'string') State.venAmt = ws.venAmt;
      if (typeof ws.venOp === 'string') State.venOp = ws.venOp;
      if (typeof ws.venCustomVal === 'string' || typeof ws.venCustomVal === 'number') State.venCustomVal = String(ws.venCustomVal);
      if (Array.isArray(ws.venExpanded)) State.venExpanded = new Set(ws.venExpanded.filter((x: any) => typeof x === 'string'));
      if (typeof ws.dgCli === 'string') State.dgCli = ws.dgCli;
      if (typeof ws.dgCat === 'string') State.dgCat = ws.dgCat;
      if (typeof ws.dgState === 'string') State.dgState = ws.dgState;
      if (typeof ws.dgSort === 'string') State.dgSort = ws.dgSort;
      if (typeof ws.dgDesc === 'boolean') State.dgDesc = ws.dgDesc;
      if (typeof ws.dgExpand === 'boolean') State.dgExpand = ws.dgExpand;
      if (Array.isArray(ws.dgExpanded)) State.dgExpanded = new Set(ws.dgExpanded.filter((x: any) => typeof x === 'string'));
      if (['NONE', 'TOP', 'TYPE', 'GEO', 'LEVELS'].includes(ws.cliMode)) State.cliMode = ws.cliMode;
      if (typeof ws.cliType === 'string') State.cliType = ws.cliType;
      if (typeof ws.cliState === 'string') State.cliState = ws.cliState;
      if (typeof ws.cliLevel === 'string') State.cliLevel = ws.cliLevel;

      if (ws.exBatchRan && String(State.exBatchText || '').trim()) {
        processBatchQuote(true);
      }
      if (ws.cobRan) {
        runCobFilter(true);
      }
      if (ws.mailRan && String(State.mailPaste || '').trim()) {
        buildMailTable(false, false, true);
      }
      if (ws.envApplied) {
        applyEnvFilter(true);
      }
    } catch {
      // Ignore corrupt workspace snapshot and fall back cleanly
    } finally {
      try {
        const sp = new URLSearchParams(window.location.search);
        const qTab = String(sp.get('tab') || '').trim().toLowerCase();
        if (qTab && VALID_WORKSPACE_TABS.has(qTab)) {
          State.tab = qTab;
          sp.delete('tab');
          const nextSearch = sp.toString();
          window.history.replaceState(null, '', window.location.pathname + (nextSearch ? `?${nextSearch}` : '') + window.location.hash);
        }
      } catch {
        // Ignore invalid URL query params
      }
      _wsBooting = false;
    }
  }

  function loadLocalData() {
    const readJ = (k: string, def: any) => {
      try {
        const v = localStorage.getItem(k);
        return v ? JSON.parse(v) : def;
      } catch {
        return def;
      }
    };
    State.auth = readJ(LS_KEYS.AUTH, State.auth);
    State.mdusSeq = parseInt(localStorage.getItem(LS_KEYS.MDUS_SEQ) || '1', 10) || 1;
    const savedClients = readJ(LS_KEYS.CLIENTS, null);
    const savedMeta = readJ(LS_KEYS.META, null);
    const hasStaleDefault63 =
      Array.isArray(savedClients) &&
      savedClients.length === 63 &&
      (!savedMeta?.cliUpdated || String(savedMeta.cliUpdated).includes('63'));
    State.clients = hasStaleDefault63 || !Array.isArray(savedClients) ? [...DEFAULT_CLIENTS] : savedClients;
    State.inventory = readJ(LS_KEYS.INVENTORY, null) || [...SAMPLE_INVENTORY];
    State.receivables = hasStaleDefault63 || !readJ(LS_KEYS.RECEIVABLES, null) ? [...SAMPLE_RECEIVABLES] : readJ(LS_KEYS.RECEIVABLES, null);
    State.shipments = hasStaleDefault63 || !readJ(LS_KEYS.SHIPMENTS, null) ? [...SAMPLE_SHIPMENTS] : readJ(LS_KEYS.SHIPMENTS, null);
    State.sales = hasStaleDefault63 || !readJ(LS_KEYS.SALES, null) ? [...SAMPLE_SALES] : readJ(LS_KEYS.SALES, null);
    State.desglose =
      hasStaleDefault63 || !readJ(LS_KEYS.DESGLOSE, null)
        ? buildDesgloseFallback(State.sales, State.clients)
        : readJ(LS_KEYS.DESGLOSE, null);
    const savedFin = readJ(LS_KEYS.FINANZAS, []);
    State.finanzas = Array.isArray(savedFin) ? savedFin : [];
    State.meta = savedMeta || {
      exMeta: 'Muestra (12 cód.) · Sube tu .xlsx cada 2 días',
      exActStamp: '',
      cobMeta: 'Muestra cargada · Sube tu Excel diario',
      envMeta: 'Muestra cargada · Sube reporte diario (último semestre)',
      venMeta: 'Muestra cargada · Sube Avance Diario .xlsx',
      finMeta: 'Sin corte de finanzas cargado',
      venPeriodLabel: 'Muestra / Base',
      venReportDate: '',
      exHub: 'Muestra inicial (12 códigos)',
      cobHub: 'Muestra inicial (3 documentos)',
      envHub: 'Muestra inicial (3 guías)',
      venHub: 'Muestra inicial (3 sucursales)',
      finHub: 'Sin carga (Drive o manual)',
      cliUpdated: `Precargada (${State.clients.length} clientes de ejemplo)`,
      cliLastAdded: '—',
      detCob: [],
      detEnv: [],
      detVen: [],
      autoSync9amDate: '',
      autoSync9amStamp: '',
      autoSync9amCount: 0,
      autoSync9amPendingNotice: false,
    };
    if (State.meta.finHub == null) State.meta.finHub = 'Sin carga (Drive o manual)';
    if (State.meta.finMeta == null) State.meta.finMeta = 'Sin corte de finanzas cargado';
    if (State.meta.autoSync9amDate == null) State.meta.autoSync9amDate = '';
    if (State.meta.autoSync9amStamp == null) State.meta.autoSync9amStamp = '';
    if (State.meta.autoSync9amCount == null) State.meta.autoSync9amCount = 0;
    if (State.meta.autoSync9amPendingNotice == null) State.meta.autoSync9amPendingNotice = false;
    if (hasStaleDefault63) {
      State.meta.cliUpdated = `Precargada (${State.clients.length} clientes de ejemplo)`;
      saveKey(LS_KEYS.CLIENTS, State.clients);
      saveKey(LS_KEYS.RECEIVABLES, State.receivables);
      saveKey(LS_KEYS.SHIPMENTS, State.shipments);
      saveKey(LS_KEYS.SALES, State.sales);
      saveKey(LS_KEYS.DESGLOSE, State.desglose);
      saveKey(LS_KEYS.META, State.meta);
    }
    const savedMailLog = readJ(LS_KEYS.MAIL_LOG, []);
    State.mailLog = Array.isArray(savedMailLog) ? savedMailLog : [];
    const savedMailLogMeta = readJ(LS_KEYS.MAIL_LOG_META, null);
    State.mailLogMeta = {
      seq: 1,
      lastBackupAt: '',
      lastBackupStatus: '',
      pendingSync: false,
      lastPayMethod: 'Transferencia',
      ...(savedMailLogMeta && typeof savedMailLogMeta === 'object' ? savedMailLogMeta : {}),
    };
    const savedAsesorLedger = readJ(LS_KEYS.ASESOR_LEDGER, []);
    State.asesorLedger = Array.isArray(savedAsesorLedger) ? savedAsesorLedger : [];
    const savedAsesorMeta = readJ(LS_KEYS.ASESOR_LEDGER_META, null);
    State.asesorMeta = {
      seq: 1,
      lastCloudSyncAt: '',
      lastCloudStatus: '',
      sheetUrl: '',
      lastBackupAt: '',
      pendingSync: false,
      ...(savedAsesorMeta && typeof savedAsesorMeta === 'object' ? savedAsesorMeta : {}),
    };
    const savedAsesorTasks = readJ(LS_KEYS.ASESOR_TASKS, []);
    State.asesorTasks = Array.isArray(savedAsesorTasks) ? savedAsesorTasks : [];
    const savedAsesorTasksMeta = readJ(LS_KEYS.ASESOR_TASKS_META, null);
    State.asesorTasksMeta = {
      seq: 1,
      lastCloudSyncAt: '',
      pendingSync: false,
      ...(savedAsesorTasksMeta && typeof savedAsesorTasksMeta === 'object' ? savedAsesorTasksMeta : {}),
    };
    if (!State.asesorMonth || !/^\d{4}-\d{2}$/.test(State.asesorMonth)) {
      State.asesorMonth = currentYM();
    }
    syncDefaultDates(true);
    if (!State.mailLogDayReportDate) State.mailLogDayReportDate = todayISO();
    restoreWorkspaceSnapshot();
    reconcileAsesorLedger(false);
    syncAndroidWidget();
  }
  function computeGlobalVentasWidgetPayload() {
    const cSet = new Set<string>(State.clients.map((c: any) => String(c.code || '').toUpperCase()));
    let totFac = 0;
    let totObj = 0;
    for (const r of State.sales) {
      if (cSet.has(String(r.clientCode || '').toUpperCase())) {
        totFac += Number(r.rTot || 0);
        totObj += Number(r.oTot || 0);
      }
    }
    const pct = pctInt(totFac, totObj);
    const fmtWidgetMoney = (n: number) => '$' + Math.round(Number.isFinite(n) ? n : 0).toLocaleString('en-US');
    return {
      facturado: fmtWidgetMoney(totFac),
      objetivo: fmtWidgetMoney(totObj),
      avancePct: pct,
      reportDate: getVentasReportDate(),
    };
  }
  let _widgetSyncPending = false;
  let _lastExpInvRef: any = null;
  let _lastExpStamp = '';
  function syncAndroidWidget(forceExpress = false) {
    if (_widgetSyncPending) return;
    _widgetSyncPending = true;
    setTimeout(() => {
      _widgetSyncPending = false;
      void updateAndroidVentasWidget(computeGlobalVentasWidgetPayload());
      const curStamp = String(State.meta.exActStamp || (State.inventory.length ? 'Catálogo local' : 'Sin catálogo'));
      if (forceExpress || _lastExpInvRef !== State.inventory || _lastExpStamp !== curStamp) {
        _lastExpInvRef = State.inventory;
        _lastExpStamp = curStamp;
        const compactItems: [string, string, number][] = (State.inventory || [])
          .filter((it: any) => it && it.code)
          .map((it: any) => [
            String(it.code || '').trim().toUpperCase(),
            String(it.description || '').trim(),
            Math.trunc(numVal(it.available)),
          ]);
        void syncAndroidExpressInventory(compactItems, curStamp);
      }
    }, 60);
  }
  const VALID_WIDGET_TABS = new Set(['existencias', 'cobranza', 'envios', 'ventas', 'clientes', 'cargas']);
  async function applyPendingWidgetNavigation() {
    const act = await consumeAndroidWidgetAction();
    if (!act.tab || !VALID_WIDGET_TABS.has(act.tab) || !isSessionValid()) return;
    let changed = false;
    if (act.tab === 'existencias' && act.sub && ['CONSULTA', 'EXPRESS', 'LOTE', 'PUBLICO'].includes(act.sub)) {
      if (State.exSub !== act.sub) {
        State.exSub = act.sub;
        changed = true;
      }
      if (act.sub === 'EXPRESS' && act.query) {
        State.exExpressQ = act.query;
        changed = true;
      }
    }
    if (State.tab !== act.tab) {
      _pendingRestoreScrollTop = 0;
      selectTab(act.tab);
    } else if (changed) {
      renderTabContent();
    }
  }
  function saveKey(lsKey: string, val: any): boolean {
    try {
      localStorage.setItem(lsKey, JSON.stringify(val));
      return true;
    } catch (err: any) {
      const isQuota =
        err?.name === 'QuotaExceededError' ||
        err?.name === 'NS_ERROR_DOM_QUOTA_REACHED' ||
        err?.code === 22 ||
        err?.code === 1014;
      toast(
        isQuota
          ? 'Almacenamiento local lleno. Depura reportes anteriores en Cargas para liberar espacio.'
          : 'No se pudo guardar localmente en este dispositivo.',
      );
      return false;
    }
  }

  // ---------- Tema Claro / Oscuro / Auto ----------
  function isCurrentlyDark() {
    if (State.themeMode === 'DARK') return true;
    if (State.themeMode === 'LIGHT') return false;
    return !!(window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches);
  }
  function applyTheme() {
    const dark = isCurrentlyDark();
    document.documentElement.setAttribute('data-theme', dark ? 'dark' : 'light');
    document.getElementById('metaThemeColor')?.setAttribute('content', dark ? '#09172B' : '#091E3A');
    const btn = document.getElementById('themeToggleBtn');
    if (btn) btn.textContent = dark ? '☀️' : '🌙';
    updateSoundIcon();
  }
  function setThemeMode(mode: string) {
    State.themeMode = mode;
    try {
      localStorage.setItem(LS_KEYS.THEME, mode);
    } catch {}
    applyTheme();
    toast('Tema cambiado a ' + (mode === 'AUTO' ? 'Auto' : mode === 'DARK' ? 'Oscuro' : 'Claro'));
  }
  function toggleThemeQuick() {
    setThemeMode(isCurrentlyDark() ? 'LIGHT' : 'DARK');
  }
  function updateSoundIcon() {
    const prefs = getSoundPrefs();
    const sBtn = document.getElementById('soundToggleBtn');
    if (sBtn) {
      sBtn.textContent = prefs.enabled ? '🔊' : '🔇';
      sBtn.title = prefs.enabled ? 'Sonidos activados (toca para silenciar)' : 'Sonidos silenciados (toca para activar)';
    }
  }
  function toggleSoundQuick() {
    const cur = getSoundPrefs();
    const next = setSoundPrefs({enabled: !cur.enabled});
    updateSoundIcon();
    if (next.enabled) playTabSwitchSound(State.tab, true);
    toast(next.enabled ? 'Sonidos activados' : 'Sonidos silenciados');
  }
  function toggleSoundPref(key: keyof SoundPrefs) {
    const cur = getSoundPrefs();
    let next: SoundPrefs;
    if (key === 'enabled') {
      next = setSoundPrefs({enabled: !cur.enabled});
    } else {
      const nextVal = !cur[key];
      next = setSoundPrefs({
        [key]: nextVal,
        ...(nextVal && !cur.enabled ? {enabled: true} : {}),
      });
    }
    updateSoundIcon();
    if (next.enabled && next[key]) {
      if (key === 'tabSwitch') playTabSwitchSound(State.tab, true);
      else if (key === 'uploadConfirm') playUploadSuccessSound(true);
      else playButtonClickSound(true);
    }
    openAppInfoModal();
  }
  function attachButtonClickSoundListener() {
    document.addEventListener(
      'click',
      (e: MouseEvent) => {
        const target = e.target as HTMLElement | null;
        if (!target) return;
        const btn = target.closest('button, a.btn, .btn') as HTMLElement | null;
        if (!btn) return;
        if ((btn as HTMLButtonElement).disabled) return;
        if (btn.classList.contains('nav-btn') || btn.classList.contains('clients-pill') || btn.classList.contains('md-switch') || btn.id === 'soundToggleBtn') {
          return;
        }
        playButtonClickSound();
      },
      true,
    );
  }
  if (window.matchMedia) {
    window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change', () => {
      if (State.themeMode === 'AUTO') applyTheme();
    });
  }

  // ---------- Compartir Profesional: PDF + Imagen HD + Excel + Texto ----------
  let activeShareState: {
    doc: ShareDocPayload;
    pngDataUrl: string;
    pngBlob: Blob;
    pngFilename: string;
    pdfBlob: Blob;
    pdfUrl: string;
    pdfFilename: string;
    excelBlob?: Blob;
    excelUrl?: string;
    excelFilename?: string;
  } | null = null;

  async function shareViaSystemMenu(text: string, title = 'Refacciones MD', customDoc?: ShareDocPayload) {
    const doc: ShareDocPayload = customDoc
      ? {
          ...customDoc,
          text,
          userSignature: customDoc.userSignature || activeUserSignature(),
          timestamp: customDoc.timestamp || nowStamp(),
        }
      : buildFallbackDocFromText(text, title, activeUserSignature(), nowStamp());

    if (activeShareState?.pdfUrl) {
      try {
        URL.revokeObjectURL(activeShareState.pdfUrl);
      } catch (_) {}
    }
    if (activeShareState?.excelUrl) {
      try {
        URL.revokeObjectURL(activeShareState.excelUrl);
      } catch (_) {}
    }

    let png: {dataUrl: string; filename: string};
    let pngBlob: File;
    let pdf: {blob: Blob; filename: string};
    let excelRes: {blob: Blob; filename: string} | null = null;
    try {
      png = renderSharePngDataUrl(doc);
      pngBlob = dataUrlToFileSync(png.dataUrl, png.filename, 'image/png');
      pdf = await generateSharePdfBlob(doc);
      if (doc.excelSheets?.length) {
        const xlsxLib = await loadXlsxLib();
        excelRes = generateShareExcelBlob(doc, xlsxLib);
      }
    } catch (err: any) {
      toast(`No se pudo preparar el documento: ${err?.message || 'intenta de nuevo'}`);
      return;
    }
    const pdfUrl = URL.createObjectURL(pdf.blob);
    const excelUrl = excelRes ? URL.createObjectURL(excelRes.blob) : undefined;

    activeShareState = {
      doc,
      pngDataUrl: png.dataUrl,
      pngBlob,
      pngFilename: png.filename,
      pdfBlob: pdf.blob,
      pdfUrl,
      pdfFilename: pdf.filename,
      excelBlob: excelRes?.blob,
      excelUrl,
      excelFilename: excelRes?.filename,
    };

    const excelRowHtml =
      excelRes && excelUrl
        ? `<div class="grid-2" style="margin-bottom:8px">
            <button type="button" class="btn btn-purple" onclick="shareActiveExcel()">📊 Enviar Excel</button>
            <button type="button" class="btn btn-sec btn-sm" style="min-height:46px" onclick="downloadActiveExcel()">⬇️ Descargar Excel</button>
          </div>`
        : '';

    openModal(`
      <div class="sec-head">
        <div>
          <h3 class="sec-title">📤 Compartir Documento</h3>
          <div style="font-size:11.5px;color:var(--muted)">PDF multipágina${excelRes ? ', Excel (.xlsx)' : ''} e Imagen HD (2000px) optimizados</div>
        </div>
        <button class="btn btn-sec btn-sm" onclick="closeModal()">✕</button>
      </div>

      <div class="subcard" style="padding:8px;margin-bottom:10px;background:#EEF2F7">
        <img src="${png.dataUrl}" alt="Vista previa del documento" style="width:100%;display:block;border-radius:10px;border:1px solid var(--border)" />
      </div>

      <div class="grid-2" style="margin-bottom:8px">
        <button type="button" class="btn btn-pri" onclick="shareActivePdf()">📄 Enviar PDF</button>
        <button type="button" class="btn btn-green" onclick="shareActivePng()">🖼️ Enviar Imagen HD</button>
      </div>
      <div class="grid-2" style="margin-bottom:8px">
        <button type="button" class="btn btn-sec btn-sm" onclick="downloadActivePdf()">⬇️ Descargar PDF</button>
        <button type="button" class="btn btn-sec btn-sm" onclick="downloadActivePng()">⬇️ Descargar Imagen</button>
      </div>
      ${excelRowHtml}
      <div class="grid-2">
        <button type="button" class="btn btn-sec btn-sm" onclick="shareActiveText()">💬 Enviar Texto</button>
        <button type="button" class="btn btn-sec btn-sm" onclick="copyActiveShareText()">📋 Copiar Texto</button>
      </div>
    `);
  }

  async function shareActivePdf() {
    if (!activeShareState) return;
    const file = new File([activeShareState.pdfBlob], activeShareState.pdfFilename, {type: 'application/pdf'});
    await shareFileWithFallback(file, activeShareState.doc.title, toast);
  }

  async function shareActivePng() {
    if (!activeShareState) return;
    const file = new File([activeShareState.pngBlob], activeShareState.pngFilename, {type: 'image/png'});
    await shareFileWithFallback(file, activeShareState.doc.title, toast);
  }

  async function shareActiveExcel() {
    if (!activeShareState?.excelBlob || !activeShareState.excelFilename) return;
    const file = new File([activeShareState.excelBlob], activeShareState.excelFilename, {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    await shareFileWithFallback(file, activeShareState.doc.title, toast);
  }

  async function downloadActivePdf() {
    if (!activeShareState) return;
    await downloadBlobUniversal(activeShareState.pdfBlob, activeShareState.pdfFilename, activeShareState.doc.title, toast);
  }

  async function downloadActivePng() {
    if (!activeShareState) return;
    await downloadBlobUniversal(activeShareState.pngBlob, activeShareState.pngFilename, activeShareState.doc.title, toast);
  }

  async function downloadActiveExcel() {
    if (!activeShareState?.excelBlob || !activeShareState.excelFilename) return;
    await downloadBlobUniversal(activeShareState.excelBlob, activeShareState.excelFilename, activeShareState.doc.title, toast);
  }

  async function shareActiveText() {
    if (!activeShareState) return;
    const {text, title} = activeShareState.doc;
    await shareTextWithFallback(text, title, toast);
  }

  function copyActiveShareText() {
    if (!activeShareState) return;
    copyText(activeShareState.doc.text, 'Texto copiado al portapapeles');
  }
  async function copyText(text: string, msg = 'Copiado al portapapeles') {
    try {
      if (navigator.clipboard) await navigator.clipboard.writeText(text);
    } catch {
      const ta = document.createElement('textarea');
      ta.value = text;
      document.body.appendChild(ta);
      ta.select();
      document.execCommand('copy');
      ta.remove();
    }
    toast(msg);
  }

  // ---------- Control de Sesión y Login ----------
  function isSessionValid() {
    if (!State.auth.loggedIn) return false;
    if (State.auth.isDemo) return Date.now() < (State.auth.demoExpiresAt || 0);
    return State.auth.activated && !!State.auth.username;
  }
  function startDemoWatcher() {
    clearInterval(demoTimerId);
    if (!State.auth.isDemo || !State.auth.loggedIn) return;
    demoTimerId = setInterval(() => {
      if (!State.auth.isDemo || !State.auth.loggedIn) {
        clearInterval(demoTimerId);
        return;
      }
      if (Date.now() >= State.auth.demoExpiresAt) {
        State.auth.isDemo = false;
        State.auth.loggedIn = false;
        State.auth.demoExpiresAt = 0;
        saveKey(LS_KEYS.AUTH, State.auth);
        toast('El Modo Demo de 2 horas ha finalizado');
        renderAuthOrApp();
      } else {
        updateTopBar();
      }
    }, 15000);
  }
  function renderAuthOrApp() {
    const loginGate = document.getElementById('loginGate');
    const mainApp = document.getElementById('mainApp');
    if (!loginGate || !mainApp) return;
    if (!isSessionValid()) {
      mainApp.classList.add('hidden');
      loginGate.classList.remove('hidden');
      const uIn = document.getElementById('loginUser') as HTMLInputElement | null;
      if (uIn && !uIn.value && State.auth.username && State.auth.username !== 'DEMO') uIn.value = State.auth.username;
      const badgeEl = document.getElementById('loginStatusBadge');
      if (badgeEl) badgeEl.textContent = State.auth.activated && State.auth.username ? State.auth.username : 'Master / Demo';
      const subEl = document.getElementById('loginSubtitle');
      if (subEl) {
        subEl.textContent =
          State.auth.activated && State.auth.username
            ? `Usuario activado: ${State.auth.fullName} (${State.auth.username}). Ingresa tu Usuario y tu PIN, o prueba el Modo Demo por 2 horas.`
            : 'Ingresa con tu Usuario y PIN (Usuario Master AMACAL o cuenta activada MDUS), activa tu llave o usa el Modo Demo por 2 horas.';
      }
    } else {
      loginGate.classList.add('hidden');
      mainApp.classList.remove('hidden');
      updateTopBar();
      renderNavigation();
      renderTabContent();
      if (_pendingRestoreScrollTop > 0) {
        const restoreTop = _pendingRestoreScrollTop;
        _pendingRestoreScrollTop = 0;
        requestAnimationFrame(() => {
          const tc = document.getElementById('tabContent');
          if (tc) tc.scrollTop = restoreTop;
        });
      }
      startDemoWatcher();
      syncAndroidWidget();
      void applyPendingWidgetNavigation();
      showPendingMorningSyncNotice();
      void maybeRunScheduledMorningSync();
    }
  }
  function switchLoginView(showActivate: boolean) {
    document.getElementById('loginSignInCard')?.classList.toggle('hidden', showActivate);
    document.getElementById('loginActivateCard')?.classList.toggle('hidden', !showActivate);
    if (showActivate) {
      const uEl = document.getElementById('actUsername') as HTMLInputElement | null;
      if (uEl && !uEl.value) uEl.value = `MDUS-${String(State.mdusSeq).padStart(3, '0')}`;
    }
  }
  function togglePinVis(id: string) {
    const el = document.getElementById(id) as HTMLInputElement | null;
    if (el) el.type = el.type === 'password' ? 'text' : 'password';
  }
  let welcomeTimerId: any = null;
  let welcomeClosingTimerId: any = null;
  function dismissWelcomeCard() {
    clearTimeout(welcomeTimerId);
    clearTimeout(welcomeClosingTimerId);
    const overlay = document.getElementById('welcomeOverlay');
    if (!overlay || overlay.classList.contains('hidden')) return;
    overlay.classList.add('closing');
    welcomeClosingTimerId = setTimeout(() => {
      overlay.classList.add('hidden');
      overlay.classList.remove('closing');
    }, 210);
  }
  function showWelcomeCard(name: string, roleLabel: string, subtitle: string) {
    const overlay = document.getElementById('welcomeOverlay');
    if (!overlay) return;
    clearTimeout(welcomeTimerId);
    clearTimeout(welcomeClosingTimerId);
    const titleEl = document.getElementById('welcomeTitle');
    const roleEl = document.getElementById('welcomeRolePill');
    const subEl = document.getElementById('welcomeSub');
    const fillEl = document.getElementById('welcomeProgressFill');
    if (titleEl) titleEl.textContent = `¡Bienvenido, ${name}!`;
    if (roleEl) roleEl.textContent = roleLabel;
    if (subEl) subEl.textContent = subtitle;
    overlay.classList.remove('closing', 'hidden');
    if (fillEl) {
      fillEl.style.animation = 'none';
      void fillEl.offsetWidth;
      fillEl.style.animation = '';
    }
    playUploadSuccessSound();
    welcomeTimerId = setTimeout(() => dismissWelcomeCard(), 2500);
  }
  async function submitLogin() {
    const normUser = normalizeMdUserCode((document.getElementById('loginUser') as HTMLInputElement)?.value);
    const pinEl = document.getElementById('loginPin') as HTMLInputElement | null;
    const pin = (pinEl?.value || '').trim();
    if (!normUser || !pin) return toast('Ingresa tu Usuario y tu PIN');
    if (normUser === ADMIN_MASTER_USER && pin === ADMIN_MASTER_PIN) {
      State.auth = {
        ...State.auth,
        activated: true,
        loggedIn: true,
        isDemo: false,
        demoExpiresAt: 0,
        username: ADMIN_MASTER_USER,
        fullName: State.auth.fullName || 'Alberto Macal Blanco',
        advisorName: 'ALBERTO',
        email: State.auth.email || ADMIN_CONTACT_EMAIL,
        pinHash: await hashPinSecure(ADMIN_MASTER_PIN),
      };
      saveKey(LS_KEYS.AUTH, State.auth);
      if (pinEl) pinEl.value = '';
      renderAuthOrApp();
      showWelcomeCard(
        State.auth.fullName || ADMIN_MASTER_USER,
        'Sesión Master · AMACAL',
        'Acceso completo a Refacciones MD listo para operar.',
      );
      return;
    }
    if (!State.auth.activated || !State.auth.username) {
      return toast('Usa AMACAL con PIN 9937, activa tu llave MDUS o entra en Modo Demo');
    }
    if (normUser !== normalizeMdUserCode(State.auth.username)) {
      return toast('El usuario no coincide con el usuario registrado');
    }
    const ok = await verifyPinSecure(pin, State.auth.pinHash);
    if (!ok) return toast('PIN incorrecto');
    if (String(State.auth.pinHash || '').startsWith('COMPAT$')) {
      State.auth.pinHash = await hashPinSecure(pin);
    }
    State.auth.loggedIn = true;
    State.auth.isDemo = false;
    State.auth.demoExpiresAt = 0;
    saveKey(LS_KEYS.AUTH, State.auth);
    if (pinEl) pinEl.value = '';
    syncAndroidWidget(true);
    renderAuthOrApp();
    showWelcomeCard(
      State.auth.fullName || State.auth.username,
      `Usuario · ${State.auth.username}`,
      'Sesión local iniciada correctamente en Refacciones MD.',
    );
  }
  function startDemoSession() {
    State.clients = [...DEFAULT_CLIENTS];
    State.inventory = [...SAMPLE_INVENTORY];
    State.receivables = [...SAMPLE_RECEIVABLES];
    State.shipments = [...SAMPLE_SHIPMENTS];
    State.sales = [...SAMPLE_SALES];
    State.desglose = buildDesgloseFallback(State.sales, State.clients);
    State.meta.exMeta = 'Modo Demo · Catálogo de muestra';
    State.meta.venPeriodLabel = 'Demo (Muestra)';
    State.meta.venReportDate = formatDMY(todayISO());
    State.meta.cliUpdated = `Precargada (${State.clients.length} clientes de ejemplo)`;
    State.auth = {
      ...State.auth,
      loggedIn: true,
      isDemo: true,
      demoExpiresAt: Date.now() + DEMO_DURATION_MS,
      username: 'DEMO',
      fullName: 'Usuario Demo',
    };
    saveKey(LS_KEYS.CLIENTS, State.clients);
    saveKey(LS_KEYS.INVENTORY, State.inventory);
    saveKey(LS_KEYS.RECEIVABLES, State.receivables);
    saveKey(LS_KEYS.SHIPMENTS, State.shipments);
    saveKey(LS_KEYS.SALES, State.sales);
    saveKey(LS_KEYS.DESGLOSE, State.desglose);
    saveKey(LS_KEYS.META, State.meta);
    saveKey(LS_KEYS.AUTH, State.auth);
    resetTransientWorkspaceState(true);
    syncAndroidWidget(true);
    renderAuthOrApp();
    showWelcomeCard('Usuario Demo', 'Modo Demo · 2 horas', 'Explora la suite con los 3 clientes de ejemplo.');
  }
  function shareActivationRequest() {
    const name = (document.getElementById('actFullName') as HTMLInputElement).value.trim();
    const email = (document.getElementById('actEmail') as HTMLInputElement).value.trim();
    const uEl = document.getElementById('actUsername') as HTMLInputElement;
    const advEl = document.getElementById('actAdvisor') as HTMLInputElement | null;
    const advisor = normalizeAdvisorKey(advEl?.value || '');
    const u = normalizeMdUserCode(uEl.value) || `MDUS-${String(State.mdusSeq).padStart(3, '0')}`;
    uEl.value = u;
    if (advEl) advEl.value = advisor;
    if (!name || !email || !advisor) return toast('Completa Nombre completo, Correo, Usuario y Asesor asignado');
    const refKey = computeActivationKey(name, email, u, advisor);
    const msg = [
      '*Solicitud de Llave de Activación · Refacciones MD*',
      `Nombre completo: *${name}*`,
      `Correo electrónico: *${email}*`,
      `Usuario solicitado: *${u}*`,
      `Asesor asignado: *${advisor}*`,
      `Referencia de registro: ${refKey}`,
    ].join('\n');
    shareViaSystemMenu(msg, `Solicitud de Llave de Activación - ${u}`, {
      title: 'Solicitud de Llave de Activación',
      subtitle: 'Registro e Inicialización · Refacciones MD',
      badge: u,
      filenameBase: buildDocFilename('SOL', u),
      text: msg,
      meta: [
        {label: 'Nombre Completo', value: name},
        {label: 'Correo Electrónico', value: email},
        {label: 'Usuario Solicitado', value: u},
        {label: 'Asesor Asignado', value: advisor},
        {label: 'Referencia de Registro', value: refKey},
      ],
      note: 'Envía este documento al administrador (9616996331 / alberto.macalb@gmail.com) para recibir tu llave.',
    });
  }
  function emailActivationRequest() {
    const name = (document.getElementById('actFullName') as HTMLInputElement).value.trim();
    const email = (document.getElementById('actEmail') as HTMLInputElement).value.trim();
    const uEl = document.getElementById('actUsername') as HTMLInputElement;
    const advEl = document.getElementById('actAdvisor') as HTMLInputElement | null;
    const advisor = normalizeAdvisorKey(advEl?.value || '');
    const u = normalizeMdUserCode(uEl.value) || `MDUS-${String(State.mdusSeq).padStart(3, '0')}`;
    uEl.value = u;
    if (advEl) advEl.value = advisor;
    if (!name || !email || !advisor) return toast('Completa Nombre completo, Correo, Usuario y Asesor asignado');
    const msg = `*Solicitud de Llave de Activación · Refacciones MD*\nNombre: ${name}\nCorreo: ${email}\nUsuario: ${u}\nAsesor asignado: ${advisor}`;
    copyText(msg, 'Abriendo correo...');
    window.location.href = `mailto:${ADMIN_CONTACT_EMAIL}?subject=${encodeURIComponent('Solicitud de Llave de Activación - ' + u)}&body=${encodeURIComponent(msg)}`;
  }
  async function completeActivation() {
    const fullName = (document.getElementById('actFullName') as HTMLInputElement).value.trim();
    const email = (document.getElementById('actEmail') as HTMLInputElement).value.trim();
    const username = normalizeMdUserCode((document.getElementById('actUsername') as HTMLInputElement).value);
    const advisorName = normalizeAdvisorKey((document.getElementById('actAdvisor') as HTMLInputElement | null)?.value || '');
    const key = (document.getElementById('actKey') as HTMLInputElement).value.trim().toUpperCase();
    const p1 = (document.getElementById('actPin1') as HTMLInputElement).value.trim();
    const p2 = (document.getElementById('actPin2') as HTMLInputElement).value.trim();
    if (!fullName || !email || !username || !advisorName) return toast('Ingresa Nombre completo, Correo, Usuario y Asesor asignado');
    if (!isValidActivationKey(key, fullName, email, username, advisorName)) return toast('Llave de activación no válida para este usuario, correo y asesor');
    if (!/^\d{4,8}$/.test(p1)) return toast('El PIN debe tener entre 4 y 8 dígitos numéricos');
    if (p1 !== p2) return toast('La confirmación del PIN no coincide');
    State.auth = {
      activated: true,
      loggedIn: true,
      isDemo: false,
      demoExpiresAt: 0,
      fullName,
      email,
      username,
      advisorName,
      pinHash: await hashPinSecure(p1),
      activationKey: key,
    };
    const m = username.match(/^MDUS-(\d+)$/);
    if (m) {
      State.mdusSeq = Math.max(State.mdusSeq, parseInt(m[1], 10) + 1);
      try {
        localStorage.setItem(LS_KEYS.MDUS_SEQ, String(State.mdusSeq));
      } catch {}
    }
    saveKey(LS_KEYS.AUTH, State.auth);
    renderAuthOrApp();
    showWelcomeCard(fullName, `Activado · ${username}`, `Asesor vinculado: ${advisorName}`);
  }
  function logoutSession() {
    dismissWelcomeCard();
    clearInterval(demoTimerId);
    State.auth.loggedIn = false;
    State.auth.isDemo = false;
    State.auth.demoExpiresAt = 0;
    saveKey(LS_KEYS.AUTH, State.auth);
    resetTransientWorkspaceState(true);
    closeModal();
    toast('Sesión cerrada · Ingresa con tu Usuario y PIN');
    renderAuthOrApp();
  }

  // ---------- Navegación ----------
  const NAV_TABS = [
    {
      id: 'asesor',
      label: 'Asesor',
      svg: '<svg viewBox="0 0 24 24" aria-hidden="true"><path fill="currentColor" d="M3 13h4v8H3v-8zm7-6h4v14h-4V7zm7-4h4v18h-4V3z"/></svg>',
    },
    {
      id: 'existencias',
      label: 'Existencias',
      svg: '<svg viewBox="0 0 24 24" aria-hidden="true"><path fill="currentColor" d="M15.5,14h-0.79l-0.28,-0.27A6.471,6.471 0,0 0,16 9.5A6.5,6.5 0,1 0,9.5 16c1.61,0 3.09,-0.59 4.23,-1.57l0.27,0.28v0.79l5,4.99L20.49,19l-4.99,-5zM9.5,14C7.01,14 5,11.99 5,9.5S7.01,5 9.5,5S14,7.01 14,9.5S11.99,14 9.5,14z"/></svg>',
    },
    {
      id: 'cobranza',
      label: 'Cobranza',
      svg: '<svg viewBox="0 0 24 24" aria-hidden="true"><path fill="currentColor" d="M18,17H6v-2h12v2zM18,13H6v-2h12v2zM18,9H6V7h12v2zM3,22l1.5,-1.5L6,22l1.5,-1.5L9,22l1.5,-1.5L12,22l1.5,-1.5L15,22l1.5,-1.5L18,22l1.5,-1.5L21,22V2l-1.5,1.5L18,2l-1.5,1.5L15,2l-1.5,1.5L12,2l-1.5,1.5L9,2L7.5,3.5L6,2L4.5,3.5L3,2v20z"/></svg>',
    },
    {
      id: 'envios',
      label: 'Envíos',
      svg: '<svg viewBox="0 0 24 24" aria-hidden="true"><path fill="currentColor" d="M20,8h-3V4H3C1.9,4 1,4.9 1,6v11h2c0,1.66 1.34,3 3,3s3,-1.34 3,-3h6c0,1.66 1.34,3 3,3s3,-1.34 3,-3h2v-5L20,8zM6,18.5c-0.83,0 -1.5,-0.67 -1.5,-1.5s0.67,-1.5 1.5,-1.5s1.5,0.67 1.5,1.5S6.83,18.5 6,18.5zM19.5,9.5l1.96,2.5H17V9.5H19.5zM18,18.5c-0.83,0 -1.5,-0.67 -1.5,-1.5s0.67,-1.5 1.5,-1.5s1.5,0.67 1.5,1.5S18.83,18.5 18,18.5z"/></svg>',
    },
    {
      id: 'ventas',
      label: 'Ventas',
      svg: '<svg viewBox="0 0 24 24" aria-hidden="true"><path fill="currentColor" d="M5,9.2h3V19H5V9.2zM10.6,5h2.8v14h-2.8V5zm5.6,8H19v6h-2.8v-6z"/></svg>',
    },
    {
      id: 'clientes',
      label: 'Clientes',
      svg: '<svg viewBox="0 0 24 24" aria-hidden="true"><path fill="currentColor" d="M16,11c1.66,0 2.99,-1.34 2.99,-3S17.66,5 16,5c-1.66,0 -3,1.34 -3,3s1.34,3 3,3zM8,11c1.66,0 2.99,-1.34 2.99,-3S9.66,5 8,5C6.34,5 5,6.34 5,8s1.34,3 3,3zM8,13c-2.33,0 -7,1.17 -7,3.5V19h14v-2.5c0,-2.33 -4.67,-3.5 -7,-3.5zM16,13c-0.29,0 -0.62,0.02 -0.97,0.05c1.16,0.84 1.97,1.97 1.97,3.45V19h6v-2.5c0,-2.33 -4.67,-3.5 -7,-3.5z"/></svg>',
    },
    {
      id: 'cargas',
      label: 'Cargas',
      svg: '<svg viewBox="0 0 24 24" aria-hidden="true"><path fill="currentColor" d="M19.35,10.04A7.49,7.49 0,0 0,12 4C9.11,4 6.6,5.64 5.35,8.04A5.994,5.994 0,0 0,0 14c0,3.31 2.69,6 6,6h13c2.76,0 5,-2.24 5,-5c0,-2.64 -2.05,-4.78 -4.65,-4.96zM14,13v4h-4v-4H7l5,-5l5,5h-3z"/></svg>',
    },
  ];
  function modIconTile(tabId: string) {
    const tab = NAV_TABS.find((t) => t.id === tabId);
    return tab ? `<span class="mod-ico-tile">${tab.svg}</span>` : '';
  }
  function updateTopBar() {
    let badge = 'Local';
    if (State.auth.isDemo) {
      const rem = Math.max(0, Math.ceil((State.auth.demoExpiresAt - Date.now()) / 60000));
      badge = `DEMO · ${rem} min`;
    } else if (State.auth.username) {
      badge = State.auth.username;
    }
    const ub = document.getElementById('topUserBadge');
    if (ub) ub.textContent = badge;
    const cc = document.getElementById('topClientsCount');
    if (cc) cc.textContent = String(State.clients.length);
    updateNotificationBellBadge();
  }
  function renderNavigation() {
    const makeBtns = () =>
      NAV_TABS.map(
        (t) => `
      <button class="nav-btn ${State.tab === t.id ? 'active' : ''}" data-tab="${t.id}" onclick="selectTab('${t.id}')">
        <span class="ico">${t.svg}</span><span>${t.label}</span>
      </button>`,
      ).join('');
    const nb = document.getElementById('navBar');
    if (nb) nb.innerHTML = makeBtns();
    const nr = document.getElementById('navRail');
    if (nr) nr.innerHTML = makeBtns();
  }
  function selectTab(id: string) {
    if (State.tab !== id) {
      cleanupTransientWindowCaches(State.tab);
      playTabSwitchSound(id);
    } else {
      playButtonClickSound();
    }
    _pendingRestoreScrollTop = 0;
    _lastTabScrollTop = 0;
    State.tab = id;
    renderNavigation();
    renderTabContent();
    const tc = document.getElementById('tabContent');
    if (tc) tc.scrollTop = 0;
    scheduleWorkspaceSave(60);
  }

  // ---------- Helpers de UI Reutilizables ----------
  function clientOptionsHtml(selected = '', emptyLabel = '-- Sin cliente asignado --', emptyVal = '') {
    const sorted = [...State.clients].sort(
      (a, b) =>
        String(a.name || '').localeCompare(String(b.name || ''), 'es', {sensitivity: 'base'}) ||
        String(a.code || '').localeCompare(String(b.code || '')),
    );
    return (
      `<option value="${esc(emptyVal)}" ${selected === emptyVal ? 'selected' : ''}>${esc(emptyLabel)}</option>` +
      sorted.map((c) => `<option value="${esc(c.code)}" ${selected === c.code ? 'selected' : ''}>${esc(c.name)} · ${esc(c.code)}</option>`).join('')
    );
  }
  const DEFAULT_EXTRA_COLS = ['Sucursal'];
  function extractExtraCols(rowObj: Record<string, any>, wanted: string[]) {
    const out: Record<string, string> = {};
    const entries = Object.entries(rowObj).map(([k, v]) => [norm(k), String(v ?? '').trim()]);
    for (const w of wanted) {
      const nw = norm(w);
      if (!nw) continue;
      const hit = entries.find(([k]) => k === nw) || entries.find(([k]) => k.includes(nw));
      if (hit && hit[1] && !/^#(N\/A|N\/D)$/i.test(hit[1])) out[w] = hit[1];
    }
    return out;
  }
  function extraBadgeHtml(extra: Record<string, string>) {
    const entries = Object.entries(extra || {}).filter(([, v]) => v);
    if (!entries.length) return '';
    return `<div style="margin-top:4px"><span class="badge b-info">${esc(entries.map(([k, v]) => `${k}: ${v}`).join(' · '))}</span></div>`;
  }

  // ---------- Renderizador Principal de Pestañas ----------
  function renderTabContent() {
    syncDefaultDates(false);
    const root = document.getElementById('tabContent');
    if (!root) return;
    switch (State.tab) {
      case 'asesor':
        root.innerHTML = renderAsesor();
        break;
      case 'existencias':
        root.innerHTML = renderExistencias();
        break;
      case 'cobranza':
        root.innerHTML = renderCobranza();
        break;
      case 'envios':
        root.innerHTML = renderEnvios();
        break;
      case 'ventas':
        root.innerHTML = renderVentas();
        break;
      case 'clientes':
        root.innerHTML = renderClientes();
        break;
      case 'cargas':
        root.innerHTML = renderCargas();
        break;
    }
    scheduleWorkspaceSave();
  }

  /* ============================================================================
     0. MÓDULO ASESOR · CONTROL DE ENTREGAS ACUMULATIVO + TABLERO VISUAL
     - Nunca borra ni sobrescribe entregas previas (consecutivo fijo por Nº Doc)
     - Estatus automáticos: Nuevo -> Enviado -> Pagado -> Paquetería enviada
     - Estatus manuales: Plan Piso / Crédito, Revisar, Cancelado (respetados)
     - Tiempos hábiles: Gen.->Pago (meta 48h L-V 8-18), Conf. Finanzas->Guía (Almacén)
     - Respaldo Google Sheets (bidireccional) + snapshot diario 9:00 p.m.
  ============================================================================ */
  const ASESOR_PAY_SLA_HOURS = 48;

  function normAsesorDocKey(v: any): string {
    return String(v ?? '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
  }
  function getAsesorAdvisorName(): string {
    return String(State.auth?.advisorName || State.auth?.fullName || State.auth?.username || 'Asesor').trim();
  }
  function persistAsesorLedger(markPending = false) {
    if (markPending) State.asesorMeta.pendingSync = true;
    saveKey(LS_KEYS.ASESOR_LEDGER, State.asesorLedger);
    saveKey(LS_KEYS.ASESOR_LEDGER_META, State.asesorMeta);
  }
  function getAsesorNextSeq(): number {
    let maxSeq = Math.max(0, (Number(State.asesorMeta?.seq) || 1) - 1);
    for (const r of State.asesorLedger || []) {
      const s = Number(r?.seq) || 0;
      if (s > maxSeq) maxSeq = s;
    }
    const next = maxSeq + 1;
    State.asesorMeta.seq = next + 1;
    return next;
  }
  function getAsesorRowStartMs(docDate: string): number {
    const iso = excelDateToISO(docDate);
    if (/^\d{4}-\d{2}-\d{2}$/.test(iso)) {
      const [y, m, d] = iso.split('-').map(Number);
      return new Date(y, m - 1, d, 8, 0, 0, 0).getTime();
    }
    return NaN;
  }
  function computeAsesorPayMetrics(row: AsesorLedgerRow): {hours: number | null; overdue: boolean; label: string; cls: string} {
    const exempt = row.status === 'CANCELADO' || row.status === 'PLAN_PISO';
    const startMs = getAsesorRowStartMs(row.docDate);
    if (!Number.isFinite(startMs)) {
      return {hours: null, overdue: false, label: 'Sin fecha', cls: ''};
    }
    const endMs = row.paySentAt ? new Date(row.paySentAt).getTime() : Date.now();
    const validEndMs = Number.isFinite(endMs) ? endMs : Date.now();
    const hrs = Math.round(calcBusinessHoursBetween(startMs, validEndMs, 'FINANCE') * 10) / 10;
    const overdue = !exempt && hrs > ASESOR_PAY_SLA_HOURS && !row.paySentAt;
    const paidLate = !exempt && hrs > ASESOR_PAY_SLA_HOURS && !!row.paySentAt;
    const label = `${formatEffectiveHours(hrs)} háb.${row.paySentAt ? '' : ' (en curso)'}`;
    if (exempt) return {hours: hrs, overdue: false, label: row.status === 'PLAN_PISO' ? 'Exento · Plan Piso' : 'Cancelada', cls: ''};
    if (overdue) return {hours: hrs, overdue: true, label: `⚠️ ${formatEffectiveHours(hrs)} (>48h)`, cls: 'err'};
    if (paidLate) return {hours: hrs, overdue: false, label: `Pagado en ${formatEffectiveHours(hrs)}`, cls: 'warn'};
    if (row.paySentAt) return {hours: hrs, overdue: false, label: `Pago en ${formatEffectiveHours(hrs)}`, cls: 'ok'};
    return {hours: hrs, overdue: false, label: `En curso ${formatEffectiveHours(hrs)}`, cls: hrs >= 36 ? 'warn' : ''};
  }
  function computeAsesorGuideMetrics(row: AsesorLedgerRow): {hours: number | null; label: string; cls: string} {
    if (!row.guideDate) {
      if (row.finConfirmed) {
        const refMs = row.finConfirmAt
          ? new Date(row.finConfirmAt).getTime()
          : row.finCutDate
            ? getAsesorRowStartMs(row.finCutDate)
            : row.paySentAt
              ? new Date(row.paySentAt).getTime()
              : NaN;
        if (Number.isFinite(refMs)) {
          const hrs = Math.round(calcBusinessHoursBetween(refMs, Date.now(), 'WAREHOUSE') * 10) / 10;
          return {
            hours: hrs,
            label: `Sin guía (${formatEffectiveHours(hrs)} alm.)`,
            cls: hrs > 48 ? 'err' : hrs > 24 ? 'warn' : '',
          };
        }
      }
      return {hours: null, label: 'Pend. guía', cls: ''};
    }
    const startMs = row.finConfirmAt
      ? new Date(row.finConfirmAt).getTime()
      : row.finCutDate
        ? getAsesorRowStartMs(row.finCutDate)
        : row.paySentAt
          ? new Date(row.paySentAt).getTime()
          : NaN;
    const guideIso = excelDateToISO(row.guideDate);
    if (!Number.isFinite(startMs) || !/^\d{4}-\d{2}-\d{2}$/.test(guideIso)) {
      return {hours: null, label: `Guía ${formatDMY(row.guideDate)}`, cls: 'ok'};
    }
    const [y, m, d] = guideIso.split('-').map(Number);
    const endMs = new Date(y, m - 1, d, 18, 0, 0, 0).getTime();
    const hrs = Math.round(calcBusinessHoursBetween(startMs, Math.max(startMs, endMs), 'WAREHOUSE') * 10) / 10;
    return {
      hours: hrs,
      label: `Guía en ${formatEffectiveHours(hrs)} alm.`,
      cls: hrs > 48 ? 'err' : hrs > 24 ? 'warn' : 'ok',
    };
  }
  function advanceAutoStatus(row: AsesorLedgerRow, candidate: AsesorStatus, stampIso: string): boolean {
    if (row.statusOrigin === 'MANUAL') return false;
    const curRank = ASESOR_STATUS_META[row.status]?.autoRank || 0;
    const nextRank = ASESOR_STATUS_META[candidate]?.autoRank || 0;
    if (nextRank > curRank) {
      row.status = candidate;
      row.statusOrigin = 'AUTO';
      row.updatedAt = stampIso;
      row.editedIn = 'APP';
      return true;
    }
    return false;
  }
  function findOrCreateAsesorRowFromDoc(d: any, cMap: Map<string, string>, nowIso: string): {row: AsesorLedgerRow; isNew: boolean} | null {
    const docNum = String(d?.docNumber || '').trim();
    const docKey = normAsesorDocKey(docNum);
    if (!docKey) return null;
    const existing = (State.asesorLedger || []).find((r: AsesorLedgerRow) => r.docKey === docKey);
    const cliCode = String(d?.clientCode || '').trim().toUpperCase();
    const branch = String(d?.extraCols?.Sucursal || d?.extraCols?.SUCURSAL || '').trim();
    if (existing) {
      let changed = false;
      if (!existing.clientName && (cMap.get(cliCode) || d?.clientName)) {
        existing.clientName = cMap.get(cliCode) || String(d.clientName || '');
        changed = true;
      }
      if (!existing.branch && branch) {
        existing.branch = branch;
        changed = true;
      }
      if (!existing.reference && d?.reference) {
        existing.reference = String(d.reference).trim();
        changed = true;
      }
      if (!existing.amount && Number(d?.amount) > 0) {
        existing.amount = Number(d.amount);
        changed = true;
      }
      if (changed) existing.updatedAt = nowIso;
      return {row: existing, isNew: false};
    }
    const row: AsesorLedgerRow = {
      seq: getAsesorNextSeq(),
      docKey,
      docNumber: docNum,
      serie: String(d?.serie || '').trim().toUpperCase(),
      clientCode: cliCode,
      clientName: cMap.get(cliCode) || String(d?.clientName || cliCode || '').trim(),
      branch,
      docDate: excelDateToISO(d?.docDate || todayISO()) || todayISO(),
      amount: Number(d?.amount) || 0,
      reference: String(d?.reference || '').trim(),
      status: 'NUEVO',
      statusOrigin: 'AUTO',
      sentClientAt: '',
      paySentAt: '',
      payMethod: '',
      finConfirmed: false,
      finCutDate: '',
      finConfirmAt: '',
      factura: '',
      finRef: '',
      guide: '',
      carrier: '',
      guideDate: '',
      notes: '',
      updatedAt: nowIso,
      editedIn: 'APP',
    };
    State.asesorLedger.push(row);
    return {row, isNew: true};
  }
  function reconcileAsesorLedger(saveChanges = true): {added: number; updated: number} {
    if (!Array.isArray(State.asesorLedger)) State.asesorLedger = [];
    const nowIso = new Date().toISOString();
    const cMap = new Map<string, string>((State.clients || []).map((c: any) => [String(c.code || '').toUpperCase(), String(c.name || '')]));
    let added = 0;
    let updated = 0;

    // 1) Ingestar entregas de Por Cobrar de clientes asignados (solo anexar nuevas, nunca borrar)
    for (const d of State.receivables || []) {
      const cli = String(d?.clientCode || '').trim().toUpperCase();
      if (cMap.size > 0 && !cMap.has(cli)) continue;
      const res = findOrCreateAsesorRowFromDoc(d, cMap, nowIso);
      if (!res) continue;
      if (res.isNew) added++;
    }

    // 2) Cruzar con Concentrado de Envíos de Pago (mailLog) -> Estatus Pagado + fecha envío de pago
    const mailByDoc = new Map<string, any>();
    for (const entry of State.mailLog || []) {
      const entryIso = (() => {
        const ms = getMailLogStartMs(entry);
        return Number.isFinite(ms) ? new Date(ms).toISOString() : String(entry.updatedAt || nowIso);
      })();
      for (const it of entry.items || []) {
        const dk = normAsesorDocKey(it?.docNumber);
        if (!dk) continue;
        const prev = mailByDoc.get(dk);
        if (!prev || entryIso < prev.entryIso) {
          mailByDoc.set(dk, {entry, entryIso, item: it});
        }
      }
    }

    // 3) Cruzar con Corte de Finanzas
    const finByDoc = new Map<string, any>();
    for (const fr of State.finanzas || []) {
      const st = norm(fr?.status);
      if (/(rechaz|cancel|pendient|sin\s*confirm|no\s*acred|devuelt)/.test(st)) continue;
      const dk = normAsesorDocKey(fr?.docNumber);
      if (dk) finByDoc.set(dk, fr);
      const fk = normAsesorDocKey(fr?.factura);
      if (fk && fk !== dk) finByDoc.set(fk, fr);
    }

    // 4) Cruzar con Reporte de Envíos (Guías)
    const shipIdx = buildShipmentDeliveryIndex();

    for (const row of State.asesorLedger as AsesorLedgerRow[]) {
      let changed = false;
      const mlHit = mailByDoc.get(row.docKey);
      if (mlHit) {
        if (!row.paySentAt) {
          row.paySentAt = mlHit.entryIso;
          changed = true;
        }
        if (!row.payMethod && mlHit.entry?.payMethod) {
          row.payMethod = String(mlHit.entry.payMethod);
          changed = true;
        }
        if (mlHit.entry?.finConfirmed && !row.finConfirmed) {
          row.finConfirmed = true;
          row.finCutDate = excelDateToISO(mlHit.entry.finCutDate || '') || row.finCutDate;
          row.finConfirmAt = row.finCutDate ? new Date(getAsesorRowStartMs(row.finCutDate)).toISOString() : nowIso;
          changed = true;
        }
        if (advanceAutoStatus(row, 'PAGADO', nowIso)) changed = true;
      }

      const finHit = finByDoc.get(row.docKey) || (row.factura ? finByDoc.get(normAsesorDocKey(row.factura)) : null);
      if (finHit) {
        if (!row.finConfirmed) {
          row.finConfirmed = true;
          changed = true;
        }
        const fDate = excelDateToISO(finHit.date || '');
        if (fDate && row.finCutDate !== fDate) {
          row.finCutDate = fDate;
          row.finConfirmAt = new Date(getAsesorRowStartMs(fDate)).toISOString();
          changed = true;
        }
        if (finHit.factura && !row.factura) {
          row.factura = String(finHit.factura).trim();
          changed = true;
        }
        if (finHit.reference && !row.finRef) {
          row.finRef = String(finHit.reference).trim();
          changed = true;
        }
        if (finHit.notes && !row.notes) {
          row.notes = String(finHit.notes).trim();
          changed = true;
        }
        if (advanceAutoStatus(row, 'PAGADO', nowIso)) changed = true;
      }

      const shHit = findShipmentForDelivery(row.docNumber, row.clientCode, shipIdx);
      if (shHit) {
        const g = String(shHit.guide || '').trim();
        const cr = String(shHit.carrier || '').trim();
        const gd = excelDateToISO(shHit.shipDate || '');
        if (g && row.guide !== g) {
          row.guide = g;
          changed = true;
        }
        if (cr && row.carrier !== cr) {
          row.carrier = cr;
          changed = true;
        }
        if (gd && row.guideDate !== gd) {
          row.guideDate = gd;
          changed = true;
        }
        if (advanceAutoStatus(row, 'PAQUETERIA_ENVIADA', nowIso)) changed = true;
      }

      if (changed) {
        row.updatedAt = nowIso;
        row.editedIn = 'APP';
        updated++;
      }
    }

    if (saveChanges && (added > 0 || updated > 0)) {
      persistAsesorLedger(true);
    }
    return {added, updated};
  }
  function markAsesorDeliveriesSharedToClient(docs: any[]) {
    if (!Array.isArray(docs) || !docs.length) return;
    const nowIso = new Date().toISOString();
    const cMap = new Map<string, string>((State.clients || []).map((c: any) => [String(c.code || '').toUpperCase(), String(c.name || '')]));
    let touched = 0;
    for (const d of docs) {
      const res = findOrCreateAsesorRowFromDoc(d, cMap, nowIso);
      if (!res) continue;
      if (!res.row.sentClientAt) {
        res.row.sentClientAt = nowIso;
        touched++;
      }
      if (advanceAutoStatus(res.row, 'ENVIADO', nowIso)) touched++;
      if (res.isNew) touched++;
    }
    if (touched > 0) {
      persistAsesorLedger(true);
    }
  }
  function buildAsesorExcelRows(): AsesorExcelPayloadRow[] {
    return [...(State.asesorLedger || [])]
      .sort((a: AsesorLedgerRow, b: AsesorLedgerRow) => (a.seq || 0) - (b.seq || 0))
      .map((r: AsesorLedgerRow) => {
        const pm = computeAsesorPayMetrics(r);
        const gm = computeAsesorGuideMetrics(r);
        return {
          seq: r.seq,
          docNumber: r.docNumber,
          serie: r.serie,
          clientCode: r.clientCode,
          clientName: r.clientName,
          branch: r.branch,
          docDate: r.docDate,
          amount: Number(r.amount) || 0,
          reference: r.reference,
          statusLabel: statusLabelFromKey(r.status),
          statusOrigin: r.statusOrigin,
          sentClientAt: r.sentClientAt,
          paySentAt: r.paySentAt,
          payElapsedHours: pm.hours === null ? '' : pm.hours,
          overdue48h: pm.overdue,
          finConfirmed: !!r.finConfirmed,
          finCutDate: r.finCutDate,
          factura: r.factura,
          guide: r.guide,
          carrier: r.carrier,
          guideDate: r.guideDate,
          guideElapsedHours: gm.hours === null ? '' : gm.hours,
          notes: r.notes,
          updatedAt: r.updatedAt,
          editedIn: r.editedIn,
        };
      });
  }
  async function syncAsesorLedgerWithCloud(silent = false) {
    if (isAsesorCloudSyncing) {
      if (!silent) toast('Sincronización del tablero en curso...');
      return;
    }
    if (typeof navigator !== 'undefined' && !navigator.onLine) {
      State.asesorMeta.pendingSync = true;
      State.asesorMeta.lastCloudStatus = 'Sin conexión (cambios guardados localmente)';
      saveKey(LS_KEYS.ASESOR_LEDGER_META, State.asesorMeta);
      if (!silent) toast('Sin internet: el tablero quedó guardado localmente y pendiente de respaldo.');
      if (State.tab === 'cobranza' || State.tab === 'asesor') renderTabContent();
      return;
    }
    reconcileAsesorLedger(true);
    isAsesorCloudSyncing = true;
    if (!silent && (State.tab === 'cobranza' || State.tab === 'asesor')) renderTabContent();
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timeoutId = controller ? setTimeout(() => controller.abort(), 30000) : null;
    try {
      const payloadRows = buildAsesorExcelRows();
      const res = await fetch(DRIVE_SYNC_URL, {
        method: 'POST',
        headers: {'Content-Type': 'text/plain;charset=utf-8'},
        body: JSON.stringify({
          token: DRIVE_SYNC_TOKEN,
          action: 'syncAsesorLedger',
          rows: payloadRows,
        }),
        signal: controller?.signal,
        cache: 'no-store',
      });
      const text = await res.text();
      let data: any = null;
      try {
        data = JSON.parse(text);
      } catch {
        data = null;
      }
      if (!res.ok || !data || data.ok !== true) {
        throw new Error(data?.error || data?.message || 'Actualiza el Script de Google Drive (botón ⚙️ Script Nube)');
      }

      // Merge bidirectional cloud edits back into local ledger (never delete local rows)
      if (Array.isArray(data.rows)) {
        const localByKey = new Map<string, AsesorLedgerRow>(
          (State.asesorLedger || []).map((r: AsesorLedgerRow) => [r.docKey, r]),
        );
        let maxSeq = 0;
        for (const cr of data.rows) {
          const docKey = normAsesorDocKey(cr?.docNumber);
          if (!docKey) continue;
          const seq = Number(cr?.seq) || 0;
          if (seq > maxSeq) maxSeq = seq;
          const cloudSt = normalizeAsesorStatus(cr?.statusLabel);
          const cloudOrigin = String(cr?.statusOrigin || 'AUTO').toUpperCase() === 'MANUAL' ? 'MANUAL' : 'AUTO';
          const cloudTs = new Date(cr?.updatedAt || 0).getTime() || 0;
          const existing = localByKey.get(docKey);
          if (!existing) {
            const addedRow: AsesorLedgerRow = {
              seq: seq || maxSeq + 1,
              docKey,
              docNumber: String(cr.docNumber || '').trim(),
              serie: String(cr.serie || '').trim(),
              clientCode: String(cr.clientCode || '').trim().toUpperCase(),
              clientName: String(cr.clientName || '').trim(),
              branch: String(cr.branch || '').trim(),
              docDate: excelDateToISO(cr.docDate || '') || todayISO(),
              amount: Number(cr.amount) || 0,
              reference: String(cr.reference || '').trim(),
              status: cloudSt,
              statusOrigin: cloudOrigin,
              sentClientAt: String(cr.sentClientAt || ''),
              paySentAt: String(cr.paySentAt || ''),
              payMethod: '',
              finConfirmed: !!cr.finConfirmed,
              finCutDate: excelDateToISO(cr.finCutDate || ''),
              finConfirmAt: cr.finCutDate ? new Date(getAsesorRowStartMs(excelDateToISO(cr.finCutDate))).toISOString() : '',
              factura: String(cr.factura || '').trim(),
              finRef: '',
              guide: String(cr.guide || '').trim(),
              carrier: String(cr.carrier || '').trim(),
              guideDate: excelDateToISO(cr.guideDate || ''),
              notes: String(cr.notes || '').trim(),
              updatedAt: String(cr.updatedAt || new Date().toISOString()),
              editedIn: 'NUBE',
            };
            State.asesorLedger.push(addedRow);
            localByKey.set(docKey, addedRow);
          } else {
            const localTs = new Date(existing.updatedAt || 0).getTime() || 0;
            if (seq > 0) existing.seq = seq;
            if (cloudTs > localTs) {
              existing.status = cloudSt;
              existing.statusOrigin = cloudOrigin;
              existing.notes = String(cr.notes ?? existing.notes).trim();
              existing.factura = String(cr.factura ?? existing.factura).trim();
              existing.guide = String(cr.guide ?? existing.guide).trim();
              existing.carrier = String(cr.carrier ?? existing.carrier).trim();
              existing.guideDate = excelDateToISO(cr.guideDate || existing.guideDate);
              existing.branch = String(cr.branch ?? existing.branch).trim();
              existing.updatedAt = String(cr.updatedAt || existing.updatedAt);
              existing.editedIn = 'NUBE';
            }
          }
        }
        State.asesorMeta.seq = Math.max(Number(State.asesorMeta.seq) || 1, maxSeq + 1);
      }

      const stamp = nowStamp();
      State.asesorMeta.pendingSync = false;
      State.asesorMeta.lastCloudSyncAt = stamp;
      State.asesorMeta.lastCloudStatus = `Sincronizado · ${stamp}`;
      if (data.url) State.asesorMeta.sheetUrl = String(data.url);
      persistAsesorLedger(false);
      if (!silent) {
        playUploadSuccessSound();
        toast(`Google Sheets sincronizado (${State.asesorLedger.length} entregas · +${data.added || 0} nuevas)`);
      }
    } catch (e: any) {
      State.asesorMeta.pendingSync = true;
      const errMsg = e?.name === 'AbortError' ? 'Tiempo agotado' : e?.message || 'Error de conexión';
      State.asesorMeta.lastCloudStatus = `Pendiente (${errMsg})`;
      saveKey(LS_KEYS.ASESOR_LEDGER_META, State.asesorMeta);
      if (!silent) {
        playUploadErrorSound();
        toast(`Guardado local OK · Nube pendiente: ${errMsg}`, 4500);
      }
    } finally {
      if (timeoutId) clearTimeout(timeoutId);
      isAsesorCloudSyncing = false;
      if (State.tab === 'cobranza' || State.tab === 'asesor') renderTabContent();
    }
  }
  async function triggerAsesorBackupNow() {
    if (typeof navigator !== 'undefined' && !navigator.onLine) {
      return toast('Sin internet para crear copia de respaldo en Drive');
    }
    toast('Creando copia congelada en Drive...');
    try {
      const res = await fetch(DRIVE_SYNC_URL, {
        method: 'POST',
        headers: {'Content-Type': 'text/plain;charset=utf-8'},
        body: JSON.stringify({token: DRIVE_SYNC_TOKEN, action: 'backupAsesorNow'}),
        cache: 'no-store',
      });
      const data = await res.json().catch(() => null);
      if (!res.ok || !data?.ok) {
        throw new Error(data?.error || 'Actualiza el Script de Apps Script');
      }
      State.asesorMeta.lastBackupAt = nowStamp();
      saveKey(LS_KEYS.ASESOR_LEDGER_META, State.asesorMeta);
      playUploadSuccessSound();
      toast(`Respaldo creado: ${data.backupName}`, 4500);
      if (State.tab === 'cobranza' || State.tab === 'asesor') renderTabContent();
    } catch (e: any) {
      toast(`No se pudo crear respaldo: ${e?.message || 'revisa Script Nube'}`, 4500);
    }
  }
  async function exportAsesorExcelNow() {
    reconcileAsesorLedger(false);
    const xlsxLib = await loadXlsxLib().catch(() => null);
    if (!xlsxLib) return toast('No se pudo cargar el módulo Excel');
    const {wb, filename} = buildAsesorExcelWorkbook(
      xlsxLib,
      buildAsesorExcelRows(),
      State.asesorMonth || currentYM(),
      getAsesorAdvisorName(),
      State.asesorTasks || [],
      todayISO(),
    );
    await saveWorkbookXlsx(wb, filename, xlsxLib);
  }
  function openAsesorCloudScriptModal() {
    const code = buildAsesorAppsScriptCode(DRIVE_SYNC_TOKEN, getAsesorAdvisorName());
    (window as any)._tmpAsesorAppsScript = code;
    openModal(`
      <div class="sec-head">
        <div>
          <h3 class="sec-title">☁️ Google Sheets + Respaldo Diario 9:00 p.m.</h3>
          <div style="font-size:11.5px;color:var(--muted)">Tablero vivo + copia congelada diaria en Drive</div>
        </div>
        <button class="btn btn-sec btn-sm" onclick="closeModal()">✕</button>
      </div>
      <div style="font-size:12px;color:var(--muted);line-height:1.5;margin-bottom:8px">
        1. Abre tu proyecto de <b>Google Apps Script</b> (el mismo que ya usas para Drive).<br/>
        2. Reemplaza la función <b>doPost</b> anterior por este código (conserva tu <b>doGet</b> intacto) y guarda.<br/>
        3. Pulsa <b>Implementar → Administrar implementaciones → Editar → Nueva versión → Implementar</b>.<br/>
        4. Para activar el respaldo automático diario a las <b>9:00 p.m.</b> (incluye Entregas, Jornada y Tareas), ejecuta una sola vez <b>instalarRespaldoDiario9PM</b> desde el editor.<br/>
        5. Para recibir recordatorios por correo en días hábiles <b>10:00 a.m.</b> (clientes sin compra) y <b>6:00 p.m.</b> (envío de guías) con la app cerrada, ejecuta una sola vez <b>instalarRecordatoriosHabiles</b>.
      </div>
      <textarea class="inp mono" readonly rows="10" style="font-size:11px;line-height:1.35;margin-bottom:10px" onclick="this.select()">${esc(code)}</textarea>
      <div class="grid-2" style="margin-bottom:8px">
        <button type="button" class="btn btn-pri btn-sm" onclick="copyText(window._tmpAsesorAppsScript,'Código Apps Script copiado')">📋 Copiar Código</button>
        <button type="button" class="btn btn-green btn-sm" onclick="closeModal();syncAsesorAllCloud(false)">↻ Probar Sincronización</button>
      </div>
      <button type="button" class="btn btn-sec btn-sm" style="width:100%" onclick="triggerAsesorBackupNow()">🛡️ Crear respaldo congelado ahora</button>
      ${State.asesorMeta.sheetUrl ? `<div style="margin-top:8px;text-align:center"><a href="${esc(State.asesorMeta.sheetUrl)}" target="_blank" rel="noopener" style="font-size:12px;color:var(--primary);font-weight:700">Abrir Google Sheet en Drive ↗</a></div>` : ''}
    `);
  }
  function stepAsesorMonth(delta: number) {
    const [y, m] = String(State.asesorMonth || currentYM()).split('-').map(Number);
    const dt = new Date(y || new Date().getFullYear(), (m || 1) - 1 + delta, 1);
    State.asesorMonth = `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}`;
    renderTabContent();
  }
  function setAsesorMonthDirect(ym: string) {
    if (!/^\d{4}-\d{2}$/.test(ym)) return;
    State.asesorMonth = ym;
    renderTabContent();
  }
  function setAsesorStatusFilter(st: string) {
    State.asesorFilterStatus = State.asesorFilterStatus === st && st !== 'ALL' ? 'ALL' : st;
    renderTabContent();
  }
  function openAsesorEditModal(docKey: string) {
    const row: AsesorLedgerRow | undefined = (State.asesorLedger || []).find((r: AsesorLedgerRow) => r.docKey === docKey);
    if (!row) return toast('Entrega no encontrada');
    const pm = computeAsesorPayMetrics(row);
    const gm = computeAsesorGuideMetrics(row);
    const stMeta = ASESOR_STATUS_META[row.status];
    openModal(`
      <div class="sec-head">
        <div>
          <h3 class="sec-title">#${row.seq} · Entrega ${esc(row.docNumber)}</h3>
          <div style="font-size:12px;color:var(--muted)">${esc(row.clientName)} ${row.clientCode ? `(${esc(row.clientCode)})` : ''}</div>
        </div>
        <button class="btn btn-sec btn-sm" onclick="closeModal()">✕</button>
      </div>
      <div class="subcard" style="font-size:12px;line-height:1.5;margin-bottom:10px">
        <div style="display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap">
          <span><b>Importe:</b> ${money(row.amount)}</span>
          <span><b>Fecha Doc.:</b> ${formatDMY(row.docDate)}</span>
        </div>
        ${row.branch ? `<div><b>Sucursal:</b> ${esc(row.branch)}</div>` : ''}
        ${row.reference ? `<div><b>Referencia:</b> <span class="mono">${esc(row.reference)}</span></div>` : ''}
        <div class="divider"></div>
        <div style="display:flex;gap:6px;flex-wrap:wrap;align-items:center">
          <span class="badge ${stMeta.badgeCls}">${esc(stMeta.label)} (${row.statusOrigin})</span>
          <span class="asesor-metric-pill ${pm.cls}">⏱ ${esc(pm.label)}</span>
          <span class="asesor-metric-pill ${gm.cls}">🚚 ${esc(gm.label)}</span>
        </div>
        <div style="font-size:11px;color:var(--muted);margin-top:6px">
          ${row.sentClientAt ? `Enviado cliente: ${esc(new Date(row.sentClientAt).toLocaleString('es-MX'))} · ` : ''}
          ${row.paySentAt ? `Pago enviado: ${esc(new Date(row.paySentAt).toLocaleString('es-MX'))} · ` : ''}
          ${row.finCutDate ? `Conf. Finanzas: ${esc(formatDMY(row.finCutDate))} · ` : ''}
          ${row.factura ? `Factura: ${esc(row.factura)} · ` : ''}
          ${row.guide ? `Guía: ${esc(row.carrier)} ${esc(row.guide)}` : ''}
        </div>
      </div>

      <label class="field-lbl">Estatus operativo (cambio manual protegido)</label>
      <select id="asesorEditStatus" class="sel" style="margin-bottom:8px">
        <option value="AUTO" ${row.statusOrigin === 'AUTO' ? 'selected' : ''}>↻ Automático (${esc(stMeta.label)})</option>
        <option value="PLAN_PISO" ${row.statusOrigin === 'MANUAL' && row.status === 'PLAN_PISO' ? 'selected' : ''}>🏦 Plan Piso / Línea de Crédito</option>
        <option value="REVISAR" ${row.statusOrigin === 'MANUAL' && row.status === 'REVISAR' ? 'selected' : ''}>🔍 Revisar</option>
        <option value="CANCELADO" ${row.statusOrigin === 'MANUAL' && row.status === 'CANCELADO' ? 'selected' : ''}>⛔ Cancelado</option>
      </select>

      <div class="grid-2" style="margin-bottom:8px">
        <div>
          <label class="field-lbl">Nº Factura (opcional)</label>
          <input id="asesorEditFactura" class="inp" value="${esc(row.factura || '')}" placeholder="Ej. F-12345" />
        </div>
        <div>
          <label class="field-lbl">Sucursal (opcional)</label>
          <input id="asesorEditBranch" class="inp" value="${esc(row.branch || '')}" placeholder="Sucursal..." />
        </div>
      </div>

      <label class="field-lbl">Observaciones</label>
      <textarea id="asesorEditNotes" class="txa" style="min-height:70px;margin-bottom:10px" placeholder="Notas de seguimiento, autorización, incidencia...">${esc(row.notes || '')}</textarea>

      <div class="grid-2">
        <button type="button" class="btn btn-sec" onclick="closeModal()">Cancelar</button>
        <button type="button" class="btn btn-pri" data-key="${esc(row.docKey)}" onclick="saveAsesorEditModal(this.dataset.key)">💾 Guardar cambios</button>
      </div>
    `);
  }
  function saveAsesorEditModal(docKey: string) {
    const row: AsesorLedgerRow | undefined = (State.asesorLedger || []).find((r: AsesorLedgerRow) => r.docKey === docKey);
    if (!row) return;
    const selVal = (document.getElementById('asesorEditStatus') as HTMLSelectElement | null)?.value || 'AUTO';
    const factura = (document.getElementById('asesorEditFactura') as HTMLInputElement | null)?.value.trim() || '';
    const branch = (document.getElementById('asesorEditBranch') as HTMLInputElement | null)?.value.trim() || '';
    const notes = (document.getElementById('asesorEditNotes') as HTMLTextAreaElement | null)?.value.trim() || '';
    const nowIso = new Date().toISOString();

    if (selVal === 'AUTO') {
      row.statusOrigin = 'AUTO';
      if (row.guide) row.status = 'PAQUETERIA_ENVIADA';
      else if (row.paySentAt || row.finConfirmed) row.status = 'PAGADO';
      else if (row.sentClientAt) row.status = 'ENVIADO';
      else row.status = 'NUEVO';
    } else {
      row.statusOrigin = 'MANUAL';
      row.status = normalizeAsesorStatus(selVal);
    }
    row.factura = factura;
    row.branch = branch;
    row.notes = notes;
    row.updatedAt = nowIso;
    row.editedIn = 'APP';
    persistAsesorLedger(true);
    closeModal();
    renderTabContent();
    toast(`Entrega ${row.docNumber} actualizada (${statusLabelFromKey(row.status)})`);
    void syncAsesorLedgerWithCloud(true);
  }
  function renderAsesorListOnly() {
    const wrap = document.getElementById('asesorListWrap');
    if (!wrap) {
      renderTabContent();
      return;
    }
    wrap.innerHTML = buildAsesorListHtml();
  }
  function getAsesorMonthRows(ym: string): AsesorLedgerRow[] {
    return (State.asesorLedger || []).filter((r: AsesorLedgerRow) => String(r.docDate || '').startsWith(ym));
  }
  function buildAsesorListHtml(): string {
    const ym = State.asesorMonth || currentYM();
    const q = norm(State.asesorSearch || '');
    const f = State.asesorFilterStatus || 'ALL';
    const monthRows = getAsesorMonthRows(ym).sort((a, b) => (a.seq || 0) - (b.seq || 0));
    const filtered = monthRows.filter((r) => {
      const pm = computeAsesorPayMetrics(r);
      if (f === 'OVERDUE' && !pm.overdue) return false;
      else if (f !== 'ALL' && f !== 'OVERDUE' && r.status !== f) return false;
      if (q) {
        const hay = norm(`${r.seq} ${r.docNumber} ${r.clientCode} ${r.clientName} ${r.branch} ${r.reference} ${r.factura} ${r.guide} ${r.notes}`);
        if (!hay.includes(q)) return false;
      }
      return true;
    });
    if (!filtered.length) {
      return `<div class="empty-box" style="padding:20px">
        <b>${monthRows.length ? 'Sin entregas con ese filtro' : `Sin entregas registradas en ${ASESOR_MONTH_NAMES[(Number(ym.split('-')[1]) || 1) - 1]} ${ym.split('-')[0]}`}</b>
        <div style="font-size:12px;margin-top:4px">${monthRows.length ? 'Prueba otro filtro o limpia la búsqueda.' : 'Las entregas de Por Cobrar se irán agregando automáticamente en orden consecutivo.'}</div>
      </div>`;
    }
    const visible = filtered.slice(0, 120);
    return visible
      .map((r) => {
        const meta = ASESOR_STATUS_META[r.status];
        const pm = computeAsesorPayMetrics(r);
        const gm = computeAsesorGuideMetrics(r);
        return `<div class="asesor-row-card ${pm.overdue ? 'overdue' : ''}" data-key="${esc(r.docKey)}" onclick="openAsesorEditModal(this.dataset.key)">
          <div class="asesor-row-top">
            <div style="min-width:0;flex:1">
              <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;margin-bottom:3px">
                <span class="asesor-seq-pill">#${r.seq}</span>
                <b class="mono" style="font-size:13.5px">${esc(r.docNumber)}</b>
                <span class="badge ${meta.badgeCls}">${esc(meta.shortLabel)}</span>
                ${r.statusOrigin === 'MANUAL' ? '<span class="badge b-neutral" style="font-size:10px">Manual</span>' : ''}
                ${pm.overdue ? '<span class="badge b-err">⚠️ +48h</span>' : ''}
              </div>
              <div style="font-size:13px;font-weight:700;color:var(--text)">${esc(r.clientName)}${r.branch ? ` <span style="font-weight:500;color:var(--muted)">· ${esc(r.branch)}</span>` : ''}</div>
              <div style="font-size:11.5px;color:var(--muted)">${formatDMY(r.docDate)}${r.reference ? ` · Ref: ${esc(r.reference)}` : ''}</div>
            </div>
            <div style="text-align:right;flex-shrink:0">
              <div class="head-font" style="font-size:17px;font-weight:800;color:var(--text)">${money(r.amount)}</div>
              <div style="font-size:10.5px;color:var(--primary);font-weight:700;margin-top:2px">Gestionar ›</div>
            </div>
          </div>
          <div class="asesor-metrics-row">
            <span class="asesor-metric-pill ${pm.cls}">⏱ ${esc(pm.label)}</span>
            <span class="asesor-metric-pill ${gm.cls}">🚚 ${esc(gm.label)}</span>
            ${r.factura ? `<span class="asesor-metric-pill">📄 Fac. ${esc(r.factura)}</span>` : ''}
            ${r.guide ? `<span class="asesor-metric-pill">${esc(r.carrier || 'Guía')}: ${esc(r.guide)}</span>` : ''}
            ${r.notes ? `<span class="asesor-metric-pill" style="max-width:220px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">💬 ${esc(r.notes)}</span>` : ''}
          </div>
        </div>`;
      })
      .join('') + (filtered.length > visible.length ? `<div style="text-align:center;font-size:11.5px;color:var(--muted);padding:8px">Mostrando ${visible.length} de ${filtered.length}. Usa el buscador para filtrar más rápido.</div>` : '');
  }
  function renderAsesor(): string {
    const sub = ['JORNADA', 'TAREAS'].includes(State.asesorSub) ? State.asesorSub : 'JORNADA';
    const liveTasks = (State.asesorTasks || []).filter((t: AsesorTask) => !t.deleted);
    const todayIso = todayISO();
    const jCount = liveTasks.filter((t: AsesorTask) => {
      const c = classifyTaskForJornada(t, todayIso);
      return c === 'OVERDUE' || c === 'TODAY';
    }).length;
    const tOpenCount = liveTasks.filter((t: AsesorTask) => isTaskOpen(t)).length;
    const subTabsHtml = `
      <div class="seg-tabs asesor-subtabs">
        <button type="button" class="seg-tab ${sub === 'JORNADA' ? 'active' : ''}" onclick="setAsesorSubTab('JORNADA')">Jornada de Hoy${jCount ? ` <span class="asesor-tab-badge">${jCount}</span>` : ''}</button>
        <button type="button" class="seg-tab ${sub === 'TAREAS' ? 'active' : ''}" onclick="setAsesorSubTab('TAREAS')">Tareas${tOpenCount ? ` <span class="asesor-tab-badge">${tOpenCount}</span>` : ''}</button>
      </div>`;

    if (sub === 'TAREAS') return subTabsHtml + renderAsesorTareas();
    return subTabsHtml + renderAsesorJornada();
  }

  function renderAsesorControl(): string {
    reconcileAsesorLedger(false);
    const ym = State.asesorMonth || currentYM();
    const [yStr, mStr] = ym.split('-');
    const selYear = Number(yStr) || new Date().getFullYear();
    const selMonth = Number(mStr) || new Date().getMonth() + 1;
    const monthLabel = `${ASESOR_MONTH_NAMES[selMonth - 1] || selMonth} ${selYear}`;
    const monthRows = getAsesorMonthRows(ym);

    const totalCount = monthRows.length;
    const totalAmt = monthRows.reduce((s, r) => s + (Number(r.amount) || 0), 0);
    const netAmt = monthRows.filter((r) => r.status !== 'CANCELADO').reduce((s, r) => s + (Number(r.amount) || 0), 0);
    const byStatus = new Map<AsesorStatus, {count: number; amt: number}>();
    ASESOR_STATUS_ORDER.forEach((k) => byStatus.set(k, {count: 0, amt: 0}));
    let overdueCount = 0;
    let overdueAmt = 0;
    monthRows.forEach((r) => {
      const cur = byStatus.get(r.status) || {count: 0, amt: 0};
      cur.count++;
      cur.amt += Number(r.amount) || 0;
      byStatus.set(r.status, cur);
      if (computeAsesorPayMetrics(r).overdue) {
        overdueCount++;
        overdueAmt += Number(r.amount) || 0;
      }
    });

    const pag = byStatus.get('PAGADO') || {count: 0, amt: 0};
    const paq = byStatus.get('PAQUETERIA_ENVIADA') || {count: 0, amt: 0};
    const pp = byStatus.get('PLAN_PISO') || {count: 0, amt: 0};
    const canc = byStatus.get('CANCELADO') || {count: 0, amt: 0};
    const curFilter = State.asesorFilterStatus || 'ALL';

    const monthlyTotals = ASESOR_MONTH_NAMES.map((mn, idx) => {
      const key = `${selYear}-${String(idx + 1).padStart(2, '0')}`;
      const rowsM = (State.asesorLedger || []).filter(
        (r: AsesorLedgerRow) => String(r.docDate || '').startsWith(key) && r.status !== 'CANCELADO',
      );
      const amt = rowsM.reduce((s: number, r: AsesorLedgerRow) => s + (Number(r.amount) || 0), 0);
      return {key, label: mn.slice(0, 3), count: rowsM.length, amt};
    });
    const maxMonthAmt = Math.max(1, ...monthlyTotals.map((x) => x.amt));
    const yearNetAmt = monthlyTotals.reduce((s, x) => s + x.amt, 0);

    const cloudBadge = State.asesorMeta.pendingSync
      ? `<span class="badge b-warn">☁️ Pendiente sync</span>`
      : State.asesorMeta.lastCloudSyncAt
        ? `<span class="badge b-ok">☁️ ${esc(State.asesorMeta.lastCloudSyncAt)}</span>`
        : `<span class="badge b-neutral">Solo local</span>`;

    return `
      <div class="asesor-hero">
        <div style="min-width:0">
          <div class="asesor-hero-title">Centro de Control · ${esc(getAsesorAdvisorName())}</div>
          <div class="asesor-hero-sub">Base acumulativa sin borrado · ${State.asesorLedger.length} entregas históricas · Neto mes: ${money(netAmt)}</div>
        </div>
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap">
          <div class="asesor-month-step">
            <button type="button" class="asesor-month-btn" onclick="stepAsesorMonth(-1)" title="Mes anterior">‹</button>
            <div class="asesor-month-lbl">${esc(monthLabel)}</div>
            <button type="button" class="asesor-month-btn" onclick="stepAsesorMonth(1)" title="Mes siguiente">›</button>
          </div>
          ${cloudBadge}
        </div>
      </div>

      <div class="asesor-actions-bar" style="margin-bottom:12px">
        <button type="button" class="btn btn-pri btn-sm" onclick="syncAsesorAllCloud(false)" ${isAsesorCloudSyncing || isTasksCloudSyncing ? 'disabled' : ''}>
          ${isAsesorCloudSyncing || isTasksCloudSyncing ? '⏳ Sincronizando...' : '↻ Sincronizar Nube'}
        </button>
        <button type="button" class="btn btn-green btn-sm" onclick="exportAsesorExcelNow()">⬇️ Exportar Excel</button>
        <button type="button" class="btn btn-sec btn-sm" onclick="openAsesorCloudScriptModal()">⚙️ Script Nube (9 p.m.)</button>
        ${State.asesorMeta.sheetUrl ? `<a class="btn btn-sec btn-sm" href="${esc(State.asesorMeta.sheetUrl)}" target="_blank" rel="noopener">📊 Google Sheet ↗</a>` : ''}
      </div>

      <div class="asesor-kpi-grid">
        <div class="asesor-kpi" style="border-top-color:#0B5ED7" onclick="setAsesorStatusFilter('ALL')">
          <div class="asesor-kpi-lbl">Total del Mes</div>
          <div class="asesor-kpi-val">${totalCount}</div>
          <div class="asesor-kpi-amt">${money(totalAmt)}</div>
        </div>
        <div class="asesor-kpi" style="border-top-color:#16A34A" onclick="setAsesorStatusFilter('PAGADO')">
          <div class="asesor-kpi-lbl">Pagadas</div>
          <div class="asesor-kpi-val">${pag.count}</div>
          <div class="asesor-kpi-amt">${money(pag.amt)}</div>
        </div>
        <div class="asesor-kpi" style="border-top-color:#7C3AED" onclick="setAsesorStatusFilter('PAQUETERIA_ENVIADA')">
          <div class="asesor-kpi-lbl">Paq. Enviada</div>
          <div class="asesor-kpi-val">${paq.count}</div>
          <div class="asesor-kpi-amt">${money(paq.amt)}</div>
        </div>
        <div class="asesor-kpi" style="border-top-color:#0891B2" onclick="setAsesorStatusFilter('PLAN_PISO')">
          <div class="asesor-kpi-lbl">Plan Piso / Créd.</div>
          <div class="asesor-kpi-val">${pp.count}</div>
          <div class="asesor-kpi-amt">${money(pp.amt)}</div>
        </div>
        <div class="asesor-kpi" style="border-top-color:#DC2626" onclick="setAsesorStatusFilter('OVERDUE')">
          <div class="asesor-kpi-lbl">Vencidas &gt;48h</div>
          <div class="asesor-kpi-val" style="color:${overdueCount ? 'var(--red-text)' : 'var(--text)'}">${overdueCount}</div>
          <div class="asesor-kpi-amt">${money(overdueAmt)}</div>
        </div>
        <div class="asesor-kpi" style="border-top-color:#64748B" onclick="setAsesorStatusFilter('CANCELADO')">
          <div class="asesor-kpi-lbl">Canceladas</div>
          <div class="asesor-kpi-val">${canc.count}</div>
          <div class="asesor-kpi-amt">${money(canc.amt)}</div>
        </div>
      </div>

      <div class="split-50" style="margin-bottom:12px">
        <div class="card" style="border-left-color:#0F766E;margin-bottom:0">
          <div class="sec-head" style="margin-bottom:8px">
            <h3 class="sec-title">Distribución por Estatus</h3>
            <span class="badge b-neutral">Toca para filtrar</span>
          </div>
          ${ASESOR_STATUS_ORDER.map((k) => {
            const meta = ASESOR_STATUS_META[k];
            const st = byStatus.get(k) || {count: 0, amt: 0};
            const pct = totalAmt > 0 ? Math.min(100, (st.amt / totalAmt) * 100) : 0;
            return `<div class="asesor-bar-row ${curFilter === k ? 'active' : ''}" onclick="setAsesorStatusFilter('${k}')">
              <div class="asesor-bar-name">${esc(meta.shortLabel)}</div>
              <div class="asesor-bar-track"><div class="asesor-bar-fill" style="width:${pct.toFixed(1)}%;background:${meta.barColor}"></div></div>
              <div class="asesor-bar-stat">${st.count} · ${pct.toFixed(0)}%</div>
            </div>`;
          }).join('')}
        </div>

        <div class="card cyan" style="margin-bottom:0">
          <div class="sec-head" style="margin-bottom:4px">
            <h3 class="sec-title">Evolución Mensual ${selYear}</h3>
            <span class="badge b-info">${money(yearNetAmt)}</span>
          </div>
          <div style="font-size:11px;color:var(--muted)">Venta neta (sin canceladas) · Toca un mes para abrirlo</div>
          <div class="asesor-month-chart">
            ${monthlyTotals
              .map((m) => {
                const h = m.amt > 0 ? Math.max(8, (m.amt / maxMonthAmt) * 100) : 3;
                return `<button type="button" class="asesor-mcol ${m.key === ym ? 'active' : ''}" onclick="setAsesorMonthDirect('${m.key}')" title="${esc(m.label)} ${selYear}: ${money(m.amt)} (${m.count} ent.)">
                  <div class="asesor-mcol-track"><div class="asesor-mcol-bar" style="height:${h.toFixed(1)}%"></div></div>
                  <span class="asesor-mcol-lbl">${esc(m.label)}</span>
                </button>`;
              })
              .join('')}
          </div>
        </div>
      </div>

      <div class="card" style="border-left-color:#0B5ED7">
        <div class="sec-head" style="margin-bottom:8px">
          <h3 class="sec-title">Bitácora Consecutiva de Entregas (${totalCount})</h3>
          ${curFilter !== 'ALL' ? `<button type="button" class="btn btn-sec btn-sm" onclick="setAsesorStatusFilter('ALL')">Ver todas</button>` : ''}
        </div>
        <div class="row-gap" style="margin-bottom:8px">
          <input class="inp" type="search" placeholder="Buscar por Nº doc., cliente, sucursal, factura o guía..." value="${esc(State.asesorSearch || '')}" oninput="State.asesorSearch=this.value;renderAsesorListOnly()" />
        </div>
        <div class="chip-scroll" style="margin-bottom:10px">
          <button type="button" class="chip ${curFilter === 'ALL' ? 'active' : ''}" onclick="setAsesorStatusFilter('ALL')">Todas</button>
          <button type="button" class="chip ${curFilter === 'OVERDUE' ? 'active' : ''}" onclick="setAsesorStatusFilter('OVERDUE')">⚠️ +48h (${overdueCount})</button>
          ${ASESOR_STATUS_ORDER.map((k) => {
            const st = byStatus.get(k) || {count: 0, amt: 0};
            return `<button type="button" class="chip ${curFilter === k ? 'active' : ''}" onclick="setAsesorStatusFilter('${k}')">${esc(ASESOR_STATUS_META[k].shortLabel)} (${st.count})</button>`;
          }).join('')}
        </div>
        <div id="asesorListWrap">${buildAsesorListHtml()}</div>
      </div>
    `;
  }

  /* ============================================================================
     0B. ASESOR · JORNADA DE HOY Y TAREAS (Clientes & Motodrive + Sync Nube 9 p.m.)
  ============================================================================ */
  function setAsesorSubTab(sub: 'JORNADA' | 'TAREAS') {
    if (!['JORNADA', 'TAREAS'].includes(sub)) return;
    State.asesorSub = sub;
    saveWorkspaceSnapshotNow();
    renderTabContent();
  }

  function persistAsesorTasks(markPending = true) {
    if (markPending) State.asesorTasksMeta.pendingSync = true;
    saveKey(LS_KEYS.ASESOR_TASKS, State.asesorTasks);
    saveKey(LS_KEYS.ASESOR_TASKS_META, State.asesorTasksMeta);
    updateNotificationBellBadge();
  }

  async function syncAsesorTasksWithCloud(silent = true) {
    if (isTasksCloudSyncing) return;
    if (typeof navigator !== 'undefined' && !navigator.onLine) {
      State.asesorTasksMeta.pendingSync = true;
      saveKey(LS_KEYS.ASESOR_TASKS_META, State.asesorTasksMeta);
      if (!silent) toast('Sin internet: tus tareas quedaron guardadas localmente y pendientes de respaldo.');
      return;
    }
    isTasksCloudSyncing = true;
    if (!silent && State.tab === 'asesor') renderTabContent();
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timeoutId = controller ? setTimeout(() => controller.abort(), 30000) : null;
    try {
      const res = await fetch(DRIVE_SYNC_URL, {
        method: 'POST',
        headers: {'Content-Type': 'text/plain;charset=utf-8'},
        body: JSON.stringify({
          token: DRIVE_SYNC_TOKEN,
          action: 'syncAsesorTasks',
          tasks: State.asesorTasks || [],
        }),
        signal: controller?.signal,
        cache: 'no-store',
      });
      const text = await res.text();
      let data: any = null;
      try {
        data = JSON.parse(text);
      } catch {
        data = null;
      }
      if (!res.ok || !data || data.ok !== true) {
        throw new Error(data?.error || data?.message || 'Actualiza el Script de Google Drive (botón ⚙️ Script Nube)');
      }
      if (Array.isArray(data.tasks)) {
        const localById = new Map<string, AsesorTask>((State.asesorTasks || []).map((t: AsesorTask) => [t.id, t]));
        let maxSeq = Number(State.asesorTasksMeta.seq) || 1;
        for (const ct of data.tasks) {
          const id = String(ct?.id || '').trim();
          if (!id) continue;
          const seq = Number(ct?.seq) || 0;
          if (seq >= maxSeq) maxSeq = seq + 1;
          const cloudTs = new Date(ct?.updatedAt || 0).getTime() || 0;
          const normalized: AsesorTask = {
            id,
            seq: seq || maxSeq++,
            linkType: String(ct.linkType || 'CLIENTE').toUpperCase() === 'MOTODRIVE' ? 'MOTODRIVE' : 'CLIENTE',
            clientCode: String(ct.clientCode || '').trim().toUpperCase(),
            clientName: String(ct.clientName || '').trim(),
            category: normalizeTaskCategory(ct.category),
            title: String(ct.title || '').trim(),
            notes: String(ct.notes || '').trim(),
            priority: normalizeTaskPriority(ct.priority),
            status: normalizeTaskStatus(ct.status),
            dueDate: excelDateToISO(ct.dueDate || '') || todayISO(),
            createdAt: String(ct.createdAt || new Date().toISOString()),
            completedAt: String(ct.completedAt || ''),
            updatedAt: String(ct.updatedAt || new Date().toISOString()),
            editedIn: String(ct.editedIn || 'NUBE').toUpperCase() === 'NUBE' ? 'NUBE' : 'APP',
            deleted: !!ct.deleted,
          };
          const existing = localById.get(id);
          if (!existing) {
            State.asesorTasks.push(normalized);
            localById.set(id, normalized);
          } else {
            const localTs = new Date(existing.updatedAt || 0).getTime() || 0;
            if (seq > 0) existing.seq = seq;
            if (cloudTs > localTs) {
              Object.assign(existing, normalized);
            }
          }
        }
        State.asesorTasksMeta.seq = maxSeq;
      }
      const stamp = nowStamp();
      State.asesorTasksMeta.pendingSync = false;
      State.asesorTasksMeta.lastCloudSyncAt = stamp;
      if (data.url && !State.asesorMeta.sheetUrl) {
        State.asesorMeta.sheetUrl = String(data.url);
        saveKey(LS_KEYS.ASESOR_LEDGER_META, State.asesorMeta);
      }
      persistAsesorTasks(false);
      if (!silent) {
        const liveCnt = (State.asesorTasks || []).filter((t: AsesorTask) => !t.deleted).length;
        toast(`Tareas sincronizadas con Google Sheets (${liveCnt} registros)`);
      }
    } catch (e: any) {
      State.asesorTasksMeta.pendingSync = true;
      saveKey(LS_KEYS.ASESOR_TASKS_META, State.asesorTasksMeta);
      if (!silent) {
        const errMsg = e?.name === 'AbortError' ? 'Tiempo agotado' : e?.message || 'Error de conexión';
        toast(`Tareas guardadas localmente · Nube pendiente: ${errMsg}`, 4500);
      }
    } finally {
      if (timeoutId) clearTimeout(timeoutId);
      isTasksCloudSyncing = false;
      if (State.tab === 'asesor') renderTabContent();
    }
  }

  async function syncAsesorAllCloud(silent = false) {
    await syncAsesorLedgerWithCloud(silent);
    await syncAsesorTasksWithCloud(silent);
  }

  function renderTaskCardHtml(t: AsesorTask, todayIso: string, context: 'JORNADA' | 'TAREAS'): string {
    const cat = TASK_CATEGORY_META[t.category] || TASK_CATEGORY_META.OTRO;
    const prio = TASK_PRIORITY_META[t.priority] || TASK_PRIORITY_META.MEDIA;
    const st = TASK_STATUS_META[t.status] || TASK_STATUS_META.PENDIENTE;
    const overdue = isTaskOverdue(t, todayIso);
    const done = t.status === 'COMPLETADA';
    const delayDays = overdue ? countBusinessDaysOverdue(t.dueDate, todayIso) : 0;
    const who = t.linkType === 'MOTODRIVE' ? '🏍️ Motodrive' : `🏢 ${t.clientName || t.clientCode || 'Cliente'}`;
    const cardTone = done ? 'done' : overdue ? 'overdue' : t.priority === 'ALTA' ? 'prio-high' : t.priority === 'MEDIA' ? 'prio-med' : 'prio-low';

    return `
      <div class="task-card ${cardTone}">
        <div class="task-card-top">
          <button type="button" class="task-check-btn ${done ? 'checked' : ''}" onclick="toggleAsesorTaskDone('${esc(t.id)}')" title="${done ? 'Reabrir tarea' : 'Marcar como completada'}" aria-label="${done ? 'Reabrir tarea' : 'Completar tarea'}">
            ${done ? '✓' : ''}
          </button>
          <div class="task-card-main" onclick="openAsesorTaskModal('${esc(t.id)}','${context}')">
            <div class="task-card-badges">
              <span class="badge ${cat.badgeCls}">${cat.icon} ${esc(cat.shortLabel)}</span>
              <span class="badge ${prio.badgeCls}">${esc(prio.label)}</span>
              ${overdue ? `<span class="badge b-err">⚠️ ${delayDays > 0 ? `${delayDays} d. háb. atraso` : 'Vencida'}</span>` : `<span class="badge ${st.badgeCls}">${esc(st.label)}</span>`}
            </div>
            <div class="task-card-title ${done ? 'strike' : ''}">${esc(t.title)}</div>
            <div class="task-card-sub">
              <span>${esc(who)}</span>
              <span>· 📅 ${formatDMY(t.dueDate)}</span>
            </div>
            ${t.notes ? `<div class="task-card-notes">${esc(t.notes)}</div>` : ''}
          </div>
        </div>
        <div class="task-card-actions">
          ${!done ? `<button type="button" class="btn btn-sec btn-xs" onclick="rescheduleAsesorTaskTomorrow('${esc(t.id)}')">↪ Mañana hábil</button>` : ''}
          <button type="button" class="btn btn-sec btn-xs" onclick="openAsesorTaskModal('${esc(t.id)}','${context}')">✏️ Editar</button>
          <button type="button" class="btn btn-sec btn-xs task-del-btn" onclick="deleteAsesorTaskConfirm('${esc(t.id)}')">🗑️</button>
        </div>
      </div>`;
  }

  function renderAsesorJornada(): string {
    const todayIso = todayISO();
    const live: AsesorTask[] = (State.asesorTasks || []).filter((t: AsesorTask) => !t.deleted).sort(sortTasksByPriorityAndDue);
    const catFilter = State.jornadaCat || 'ALL';
    const matchesCat = (t: AsesorTask) => catFilter === 'ALL' || t.category === catFilter;

    const allOverdue = live.filter((t: AsesorTask) => classifyTaskForJornada(t, todayIso) === 'OVERDUE');
    const allToday = live.filter((t: AsesorTask) => classifyTaskForJornada(t, todayIso) === 'TODAY');
    const allDoneToday = live.filter((t: AsesorTask) => classifyTaskForJornada(t, todayIso) === 'DONE_TODAY');
    const highCount = [...allOverdue, ...allToday].filter((t) => t.priority === 'ALTA').length;

    const overdue = allOverdue.filter(matchesCat);
    const todayList = allToday.filter(matchesCat);
    const doneToday = allDoneToday.filter(matchesCat);

    const totalWork = allOverdue.length + allToday.length + allDoneToday.length;
    const progressPct = totalWork > 0 ? Math.round((allDoneToday.length / totalWork) * 100) : 0;

    const cloudBadge = State.asesorTasksMeta.pendingSync
      ? `<span class="badge b-warn">☁️ Pendiente sync</span>`
      : State.asesorTasksMeta.lastCloudSyncAt
        ? `<span class="badge b-ok">☁️ ${esc(State.asesorTasksMeta.lastCloudSyncAt)}</span>`
        : `<span class="badge b-neutral">Solo local</span>`;

    return `
      <div class="asesor-hero">
        <div style="min-width:0">
          <div class="asesor-hero-title">Jornada de Hoy · ${formatDMY(todayIso)}</div>
          <div class="asesor-hero-sub">${allDoneToday.length} de ${totalWork} actividades cerradas hoy (${progressPct}%) · Arrastre automático de vencidas</div>
          <div class="jornada-progress-track"><div class="jornada-progress-fill" style="width:${progressPct}%"></div></div>
        </div>
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap">
          ${cloudBadge}
        </div>
      </div>

      <div class="asesor-actions-bar" style="margin-bottom:12px">
        <button type="button" class="btn btn-pri btn-sm" onclick="openAsesorTaskModal('','JORNADA')">+ Nueva actividad hoy</button>
        <button type="button" class="btn btn-sec btn-sm" onclick="copyJornadaSummary()">📋 Copiar resumen</button>
        <button type="button" class="btn btn-green btn-sm" onclick="exportAsesorExcelNow()">⬇️ Exportar Excel</button>
        <button type="button" class="btn btn-sec btn-sm" onclick="syncAsesorAllCloud(false)" ${isAsesorCloudSyncing || isTasksCloudSyncing ? 'disabled' : ''}>${isTasksCloudSyncing ? '⏳ Sincronizando...' : '↻ Nube'}</button>
      </div>

      <div class="asesor-kpi-grid jornada-kpi-grid">
        <div class="asesor-kpi" style="border-top-color:#DC2626">
          <div class="asesor-kpi-lbl">Vencidas (arrastre)</div>
          <div class="asesor-kpi-val" style="color:${allOverdue.length ? 'var(--red-text)' : 'var(--text)'}">${allOverdue.length}</div>
        </div>
        <div class="asesor-kpi" style="border-top-color:#0B5ED7">
          <div class="asesor-kpi-lbl">Para hoy</div>
          <div class="asesor-kpi-val">${allToday.length}</div>
        </div>
        <div class="asesor-kpi" style="border-top-color:#16A34A">
          <div class="asesor-kpi-lbl">Completadas hoy</div>
          <div class="asesor-kpi-val" style="color:var(--green-text)">${allDoneToday.length}</div>
        </div>
        <div class="asesor-kpi" style="border-top-color:#D97706">
          <div class="asesor-kpi-lbl">Prioridad alta</div>
          <div class="asesor-kpi-val" style="color:${highCount ? 'var(--amber-text)' : 'var(--text)'}">${highCount}</div>
        </div>
      </div>

      <div class="chip-scroll" style="margin-bottom:10px">
        <button type="button" class="chip ${catFilter === 'ALL' ? 'active' : ''}" onclick="State.jornadaCat='ALL';renderTabContent()">Todas (${allOverdue.length + allToday.length})</button>
        ${TASK_CATEGORY_ORDER.map((k) => {
          const m = TASK_CATEGORY_META[k];
          const cnt = [...allOverdue, ...allToday].filter((t) => t.category === k).length;
          return `<button type="button" class="chip ${catFilter === k ? 'active' : ''}" onclick="State.jornadaCat='${k}';renderTabContent()">${m.icon} ${esc(m.shortLabel)}${cnt ? ` (${cnt})` : ''}</button>`;
        }).join('')}
      </div>

      ${overdue.length ? `
        <div class="card task-group-card overdue-group">
          <div class="sec-head" style="margin-bottom:8px">
            <h3 class="sec-title" style="color:var(--red-text)">⚠️ Vencidas de días anteriores (${overdue.length})</h3>
          </div>
          ${overdue.map((t) => renderTaskCardHtml(t, todayIso, 'JORNADA')).join('')}
        </div>` : ''}

      <div class="card" style="border-left-color:#0B5ED7">
        <div class="sec-head" style="margin-bottom:8px">
          <h3 class="sec-title">📅 Pendientes de hoy (${todayList.length})</h3>
          <button type="button" class="btn btn-sec btn-xs" onclick="openAsesorTaskModal('','JORNADA')">+ Agregar</button>
        </div>
        ${
          todayList.length
            ? todayList.map((t) => renderTaskCardHtml(t, todayIso, 'JORNADA')).join('')
            : `<div class="task-empty">No tienes actividades pendientes para hoy${catFilter !== 'ALL' ? ' en esta categoría' : ''}. Toca <b>+ Nueva actividad hoy</b> para registrar una llamada, pedido, cotización o seguimiento.</div>`
        }
      </div>

      ${allDoneToday.length ? `
        <div class="card" style="border-left-color:#16A34A">
          <button type="button" class="task-collapse-head" onclick="State.jornadaShowDone=!State.jornadaShowDone;renderTabContent()">
            <span>✅ Completadas hoy (${doneToday.length})</span>
            <span>${State.jornadaShowDone ? '▾ Ocultar' : '▸ Mostrar'}</span>
          </button>
          ${State.jornadaShowDone ? `<div style="margin-top:8px">${doneToday.map((t) => renderTaskCardHtml(t, todayIso, 'JORNADA')).join('')}</div>` : ''}
        </div>` : ''}
    `;
  }

  function filterAsesorTasksForView(live: AsesorTask[], todayIso: string): AsesorTask[] {
    const horizon = State.asesorTaskHorizon || 'SEMANA';
    const cat = State.asesorTaskCat || 'ALL';
    const prio = State.asesorTaskPrio || 'ALL';
    const link = State.asesorTaskLink || 'ALL';
    const q = norm(State.asesorTaskSearch || '');
    const week = getWeekRangeISO(todayIso);
    const monthPrefix = todayIso.slice(0, 7);

    return live
      .filter((t) => {
        if (horizon === 'VENCIDAS') {
          if (!isTaskOverdue(t, todayIso)) return false;
        } else if (horizon === 'SEMANA') {
          if (!isTaskOpen(t)) return false;
          const due = String(t.dueDate || '');
          if (!(due <= week.end)) return false; // includes overdue + rest of week
        } else if (horizon === 'MES') {
          if (!isTaskOpen(t)) return false;
          const due = String(t.dueDate || '');
          if (!(due.startsWith(monthPrefix) || due < todayIso)) return false;
        } else if (horizon === 'COMPLETADAS') {
          if (t.status !== 'COMPLETADA') return false;
        } else if (horizon === 'TODAS') {
          // show all non-deleted
        }
        if (cat !== 'ALL' && t.category !== cat) return false;
        if (prio !== 'ALL' && t.priority !== prio) return false;
        if (link !== 'ALL' && t.linkType !== link) return false;
        if (q) {
          const hay = norm(`${t.title} ${t.notes} ${t.clientName} ${t.clientCode} ${TASK_CATEGORY_META[t.category]?.label || ''} ${t.linkType}`);
          if (!hay.includes(q)) return false;
        }
        return true;
      })
      .sort(sortTasksByPriorityAndDue);
  }

  function buildAsesorTasksListHtml(): string {
    const todayIso = todayISO();
    const live = (State.asesorTasks || []).filter((t: AsesorTask) => !t.deleted);
    const rows = filterAsesorTasksForView(live, todayIso);
    if (!rows.length) {
      return `<div class="task-empty">No hay tareas que coincidan con los filtros actuales. Toca <b>+ Nueva Tarea</b> para registrar un pendiente con un cliente o con Motodrive.</div>`;
    }
    return rows.map((t) => renderTaskCardHtml(t, todayIso, 'TAREAS')).join('');
  }

  function renderAsesorTasksListOnly() {
    const el = document.getElementById('asesorTasksListWrap');
    if (el) el.innerHTML = buildAsesorTasksListHtml();
  }

  function renderAsesorTareas(): string {
    const todayIso = todayISO();
    const live: AsesorTask[] = (State.asesorTasks || []).filter((t: AsesorTask) => !t.deleted);
    const week = getWeekRangeISO(todayIso);
    const monthPrefix = todayIso.slice(0, 7);

    const openAll: AsesorTask[] = live.filter((t: AsesorTask) => isTaskOpen(t));
    const overdueAll = openAll.filter((t: AsesorTask) => isTaskOverdue(t, todayIso));
    const weekAll = openAll.filter((t: AsesorTask) => String(t.dueDate || '') <= week.end);
    const doneMonth = live.filter((t: AsesorTask) => t.status === 'COMPLETADA' && String(t.completedAt || '').startsWith(monthPrefix));

    const maxCatCnt = Math.max(1, ...TASK_CATEGORY_ORDER.map((k) => openAll.filter((t) => t.category === k).length));
    const curHorizon = State.asesorTaskHorizon || 'SEMANA';
    const curCat = State.asesorTaskCat || 'ALL';
    const curPrio = State.asesorTaskPrio || 'ALL';
    const curLink = State.asesorTaskLink || 'ALL';

    const cloudBadge = State.asesorTasksMeta.pendingSync
      ? `<span class="badge b-warn">☁️ Pendiente sync</span>`
      : State.asesorTasksMeta.lastCloudSyncAt
        ? `<span class="badge b-ok">☁️ ${esc(State.asesorTasksMeta.lastCloudSyncAt)}</span>`
        : `<span class="badge b-neutral">Solo local</span>`;

    return `
      <div class="asesor-hero">
        <div style="min-width:0">
          <div class="asesor-hero-title">Tareas y Pendientes · Clientes y Motodrive</div>
          <div class="asesor-hero-sub">${openAll.length} abiertas · ${overdueAll.length} vencidas · Semana ${formatDMY(week.start)} al ${formatDMY(week.end)}</div>
        </div>
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap">
          ${cloudBadge}
        </div>
      </div>

      <div class="asesor-actions-bar" style="margin-bottom:12px">
        <button type="button" class="btn btn-pri btn-sm" onclick="openAsesorTaskModal('','TAREAS')">+ Nueva Tarea</button>
        <button type="button" class="btn btn-sec btn-sm" onclick="syncAsesorAllCloud(false)" ${isAsesorCloudSyncing || isTasksCloudSyncing ? 'disabled' : ''}>${isTasksCloudSyncing ? '⏳ Sincronizando...' : '↻ Sincronizar Nube'}</button>
        <button type="button" class="btn btn-green btn-sm" onclick="exportAsesorExcelNow()">⬇️ Exportar Excel</button>
        <button type="button" class="btn btn-sec btn-sm" onclick="openAsesorCloudScriptModal()">⚙️ Script Nube (9 p.m.)</button>
      </div>

      <div class="asesor-kpi-grid jornada-kpi-grid">
        <div class="asesor-kpi" style="border-top-color:#0B5ED7" onclick="State.asesorTaskHorizon='TODAS';renderTabContent()">
          <div class="asesor-kpi-lbl">Activas totales</div>
          <div class="asesor-kpi-val">${openAll.length}</div>
        </div>
        <div class="asesor-kpi" style="border-top-color:#DC2626" onclick="State.asesorTaskHorizon='VENCIDAS';renderTabContent()">
          <div class="asesor-kpi-lbl">Vencidas</div>
          <div class="asesor-kpi-val" style="color:${overdueAll.length ? 'var(--red-text)' : 'var(--text)'}">${overdueAll.length}</div>
        </div>
        <div class="asesor-kpi" style="border-top-color:#0F766E" onclick="State.asesorTaskHorizon='SEMANA';renderTabContent()">
          <div class="asesor-kpi-lbl">Esta semana</div>
          <div class="asesor-kpi-val">${weekAll.length}</div>
        </div>
        <div class="asesor-kpi" style="border-top-color:#16A34A" onclick="State.asesorTaskHorizon='COMPLETADAS';renderTabContent()">
          <div class="asesor-kpi-lbl">Cerradas del mes</div>
          <div class="asesor-kpi-val" style="color:var(--green-text)">${doneMonth.length}</div>
        </div>
      </div>

      <div class="card" style="border-left-color:#0F766E">
        <div class="sec-head" style="margin-bottom:6px">
          <h3 class="sec-title">Pendientes abiertos por categoría</h3>
          ${curCat !== 'ALL' ? `<button type="button" class="btn btn-sec btn-xs" onclick="State.asesorTaskCat='ALL';renderTabContent()">Ver todas</button>` : ''}
        </div>
        <div class="task-cat-bars">
          ${TASK_CATEGORY_ORDER.map((k) => {
            const m = TASK_CATEGORY_META[k];
            const cnt = openAll.filter((t) => t.category === k).length;
            const wPct = (cnt / maxCatCnt) * 100;
            return `
              <button type="button" class="asesor-bar-row ${curCat === k ? 'active' : ''}" style="border:0;background:transparent;width:100%;text-align:left" onclick="State.asesorTaskCat='${curCat === k ? 'ALL' : k}';renderTabContent()">
                <span class="asesor-bar-name">${m.icon} ${esc(m.label)}</span>
                <span class="asesor-bar-track"><span class="asesor-bar-fill" style="width:${wPct.toFixed(1)}%;background:${m.color}"></span></span>
                <span class="asesor-bar-stat">${cnt}</span>
              </button>`;
          }).join('')}
        </div>
      </div>

      <div class="card" style="border-left-color:#0B5ED7">
        <div class="chip-scroll" style="margin-bottom:8px">
          ${[
            ['SEMANA', `Esta semana (${weekAll.length})`],
            ['MES', 'Este mes'],
            ['VENCIDAS', `⚠️ Vencidas (${overdueAll.length})`],
            ['COMPLETADAS', '✅ Completadas'],
            ['TODAS', 'Todas'],
          ]
            .map(([val, lbl]) => `<button type="button" class="chip ${curHorizon === val ? 'active' : ''}" onclick="State.asesorTaskHorizon='${val}';renderTabContent()">${lbl}</button>`)
            .join('')}
        </div>
        <div class="grid-2" style="margin-bottom:8px">
          <select class="sel" onchange="State.asesorTaskPrio=this.value;renderTabContent()">
            <option value="ALL" ${curPrio === 'ALL' ? 'selected' : ''}>Prioridad: Todas</option>
            ${TASK_PRIORITY_ORDER.map((p) => `<option value="${p}" ${curPrio === p ? 'selected' : ''}>Prioridad: ${TASK_PRIORITY_META[p].label}</option>`).join('')}
          </select>
          <select class="sel" onchange="State.asesorTaskLink=this.value;renderTabContent()">
            <option value="ALL" ${curLink === 'ALL' ? 'selected' : ''}>Vínculo: Todos</option>
            <option value="CLIENTE" ${curLink === 'CLIENTE' ? 'selected' : ''}>Solo Clientes</option>
            <option value="MOTODRIVE" ${curLink === 'MOTODRIVE' ? 'selected' : ''}>Solo Motodrive</option>
          </select>
        </div>
        <div class="row-gap" style="margin-bottom:10px">
          <input class="inp" type="search" placeholder="Buscar por título, cliente, categoría o nota..." value="${esc(State.asesorTaskSearch || '')}" oninput="State.asesorTaskSearch=this.value;renderAsesorTasksListOnly()" />
        </div>
        <div id="asesorTasksListWrap">${buildAsesorTasksListHtml()}</div>
      </div>
    `;
  }

  function openAsesorTaskModal(taskId = '', _context = 'TAREAS') {
    const existing = taskId ? (State.asesorTasks || []).find((t: AsesorTask) => t.id === taskId && !t.deleted) : null;
    const todayIso = todayISO();
    const linkType: AsesorTaskLinkType = existing ? existing.linkType : 'CLIENTE';
    const cat: AsesorTaskCategory = existing ? existing.category : 'LLAMADA';
    const prio: AsesorTaskPriority = existing ? existing.priority : 'MEDIA';
    const status: AsesorTaskStatus = existing ? existing.status : 'PENDIENTE';
    const dueDate = existing ? existing.dueDate : todayIso;
    const nextBiz = getNextMxBusinessDayISO(todayIso);
    const nextMon = getNextMondayISO(todayIso);

    openModal(`
      <div class="sec-head">
        <div>
          <h3 class="sec-title">${existing ? 'Editar Tarea' : 'Nueva Tarea / Actividad'}</h3>
          <div style="font-size:11.5px;color:var(--muted)">Se refleja en Jornada de Hoy y se respalda a las 9:00 p.m.</div>
        </div>
        <button type="button" class="btn btn-sec btn-sm" onclick="closeModal()">✕</button>
      </div>
      <input type="hidden" id="taskEditId" value="${esc(existing?.id || '')}" />

      <label class="field-lbl">Vínculo</label>
      <div class="seg-tabs" style="margin-bottom:8px">
        <button type="button" id="taskLinkBtnCli" class="seg-tab ${linkType === 'CLIENTE' ? 'active' : ''}" onclick="setTaskModalLinkType('CLIENTE')">🏢 Cliente</button>
        <button type="button" id="taskLinkBtnMd" class="seg-tab ${linkType === 'MOTODRIVE' ? 'active' : ''}" onclick="setTaskModalLinkType('MOTODRIVE')">🏍️ Motodrive</button>
      </div>
      <input type="hidden" id="taskLinkType" value="${linkType}" />

      <div id="taskClientWrap" class="${linkType === 'MOTODRIVE' ? 'hidden' : ''}" style="margin-bottom:8px">
        <label class="field-lbl">Cliente de tu cartera</label>
        <select id="taskClientSel" class="sel">${clientOptionsHtml(existing?.clientCode || '')}</select>
      </div>

      <div class="grid-2" style="margin-bottom:8px">
        <div>
          <label class="field-lbl">Categoría</label>
          <select id="taskCatSel" class="sel">
            ${TASK_CATEGORY_ORDER.map((k) => `<option value="${k}" ${cat === k ? 'selected' : ''}>${TASK_CATEGORY_META[k].icon} ${TASK_CATEGORY_META[k].label}</option>`).join('')}
          </select>
        </div>
        <div>
          <label class="field-lbl">Prioridad</label>
          <select id="taskPrioSel" class="sel">
            ${TASK_PRIORITY_ORDER.map((p) => `<option value="${p}" ${prio === p ? 'selected' : ''}>${TASK_PRIORITY_META[p].label}</option>`).join('')}
          </select>
        </div>
      </div>

      <label class="field-lbl">Título corto</label>
      <input id="taskTitleIn" class="inp" maxlength="120" placeholder="Ej. Enviar cotización de balatas o confirmar pago..." value="${esc(existing?.title || '')}" style="margin-bottom:8px" />

      <div class="grid-2" style="margin-bottom:6px">
        <div>
          <label class="field-lbl">Fecha compromiso</label>
          <input id="taskDueIn" class="inp" type="date" value="${esc(dueDate)}" />
        </div>
        <div>
          <label class="field-lbl">Estatus</label>
          <select id="taskStatusSel" class="sel">
            ${TASK_STATUS_ORDER.map((s) => `<option value="${s}" ${status === s ? 'selected' : ''}>${TASK_STATUS_META[s].label}</option>`).join('')}
          </select>
        </div>
      </div>
      <div class="chip-scroll" style="margin-bottom:8px">
        <button type="button" class="chip" onclick="document.getElementById('taskDueIn').value='${todayIso}'">Hoy</button>
        <button type="button" class="chip" onclick="document.getElementById('taskDueIn').value='${nextBiz}'">Mañana hábil</button>
        <button type="button" class="chip" onclick="document.getElementById('taskDueIn').value='${nextMon}'">Próx. lunes</button>
      </div>

      <label class="field-lbl">Notas / detalle</label>
      <textarea id="taskNotesIn" class="txa" rows="3" placeholder="Detalles de la llamada, pedido, promoción o discrepancia..." style="margin-bottom:10px">${esc(existing?.notes || '')}</textarea>

      <div id="taskModalErr" style="font-size:12px;color:var(--red-text);font-weight:700;margin-bottom:8px"></div>
      <div class="grid-2">
        <button type="button" class="btn btn-sec" onclick="closeModal()">Cancelar</button>
        <button type="button" class="btn btn-pri" onclick="saveAsesorTaskModal()">💾 Guardar</button>
      </div>
    `);
    setTimeout(() => document.getElementById('taskTitleIn')?.focus(), 60);
  }

  function setTaskModalLinkType(type: AsesorTaskLinkType) {
    const inp = document.getElementById('taskLinkType') as HTMLInputElement | null;
    if (inp) inp.value = type;
    document.getElementById('taskLinkBtnCli')?.classList.toggle('active', type === 'CLIENTE');
    document.getElementById('taskLinkBtnMd')?.classList.toggle('active', type === 'MOTODRIVE');
    document.getElementById('taskClientWrap')?.classList.toggle('hidden', type === 'MOTODRIVE');
  }

  function saveAsesorTaskModal() {
    const id = String((document.getElementById('taskEditId') as HTMLInputElement | null)?.value || '').trim();
    const linkType = (String((document.getElementById('taskLinkType') as HTMLInputElement | null)?.value || 'CLIENTE').toUpperCase() === 'MOTODRIVE'
      ? 'MOTODRIVE'
      : 'CLIENTE') as AsesorTaskLinkType;
    const clientCode = linkType === 'CLIENTE' ? String((document.getElementById('taskClientSel') as HTMLSelectElement | null)?.value || '').trim().toUpperCase() : '';
    const clientHit = linkType === 'CLIENTE' ? State.clients.find((c: any) => String(c.code || '').toUpperCase() === clientCode) : null;
    const clientName = linkType === 'MOTODRIVE' ? 'Motodrive' : String(clientHit?.name || clientCode || '').trim();
    const category = normalizeTaskCategory((document.getElementById('taskCatSel') as HTMLSelectElement | null)?.value || 'OTRO');
    const priority = normalizeTaskPriority((document.getElementById('taskPrioSel') as HTMLSelectElement | null)?.value || 'MEDIA');
    const status = normalizeTaskStatus((document.getElementById('taskStatusSel') as HTMLSelectElement | null)?.value || 'PENDIENTE');
    const title = String((document.getElementById('taskTitleIn') as HTMLInputElement | null)?.value || '').trim();
    const dueDate = String((document.getElementById('taskDueIn') as HTMLInputElement | null)?.value || todayISO()).slice(0, 10);
    const notes = String((document.getElementById('taskNotesIn') as HTMLTextAreaElement | null)?.value || '').trim();
    const errEl = document.getElementById('taskModalErr');

    if (!title) {
      if (errEl) errEl.textContent = 'Escribe un título corto para la tarea.';
      return;
    }
    if (linkType === 'CLIENTE' && !clientCode) {
      if (errEl) errEl.textContent = 'Selecciona un cliente o cambia el vínculo a Motodrive.';
      return;
    }

    const nowIso = new Date().toISOString();
    if (id) {
      const target = (State.asesorTasks || []).find((t: AsesorTask) => t.id === id);
      if (target) {
        target.linkType = linkType;
        target.clientCode = clientCode;
        target.clientName = clientName;
        target.category = category;
        target.priority = priority;
        target.status = status;
        target.title = title;
        target.dueDate = dueDate;
        target.notes = notes;
        target.completedAt = status === 'COMPLETADA' ? target.completedAt || nowIso : '';
        target.updatedAt = nowIso;
        target.editedIn = 'APP';
      }
      toast('Tarea actualizada');
    } else {
      const seq = Number(State.asesorTasksMeta.seq) || 1;
      State.asesorTasksMeta.seq = seq + 1;
      const newTask: AsesorTask = {
        id: `T-${Date.now()}-${seq}`,
        seq,
        linkType,
        clientCode,
        clientName,
        category,
        title,
        notes,
        priority,
        status,
        dueDate,
        createdAt: nowIso,
        completedAt: status === 'COMPLETADA' ? nowIso : '',
        updatedAt: nowIso,
        editedIn: 'APP',
      };
      State.asesorTasks.unshift(newTask);
      toast('Tarea guardada');
    }

    persistAsesorTasks(true);
    closeModal();
    renderTabContent();
    void syncAsesorTasksWithCloud(true);
  }

  function toggleAsesorTaskDone(taskId: string) {
    const t = (State.asesorTasks || []).find((x: AsesorTask) => x.id === taskId && !x.deleted);
    if (!t) return;
    const nowIso = new Date().toISOString();
    if (t.status === 'COMPLETADA') {
      t.status = 'PENDIENTE';
      t.completedAt = '';
      toast('Tarea reabierta');
    } else {
      t.status = 'COMPLETADA';
      t.completedAt = nowIso;
      playUploadSuccessSound();
      toast('✅ Tarea completada');
    }
    t.updatedAt = nowIso;
    t.editedIn = 'APP';
    persistAsesorTasks(true);
    renderTabContent();
    void syncAsesorTasksWithCloud(true);
  }

  function rescheduleAsesorTaskTomorrow(taskId: string) {
    const t = (State.asesorTasks || []).find((x: AsesorTask) => x.id === taskId && !x.deleted);
    if (!t) return;
    const nextBiz = getNextMxBusinessDayISO(todayISO());
    t.dueDate = nextBiz;
    t.updatedAt = new Date().toISOString();
    t.editedIn = 'APP';
    persistAsesorTasks(true);
    toast(`Reprogramada para ${formatDMY(nextBiz)}`);
    renderTabContent();
    void syncAsesorTasksWithCloud(true);
  }

  function deleteAsesorTaskConfirm(taskId: string) {
    const t = (State.asesorTasks || []).find((x: AsesorTask) => x.id === taskId && !x.deleted);
    if (!t) return;
    openModal(`
      <div class="sec-head"><h3 class="sec-title">Eliminar tarea</h3><button type="button" class="btn btn-sec btn-sm" onclick="closeModal()">✕</button></div>
      <p style="font-size:13px;color:var(--muted);margin:0 0 12px 0">¿Seguro que deseas eliminar <b>${esc(t.title)}</b>? Se reflejará también en la nube al sincronizar.</p>
      <div class="grid-2">
        <button type="button" class="btn btn-sec" onclick="closeModal()">Cancelar</button>
        <button type="button" class="btn btn-danger" onclick="deleteAsesorTaskNow('${esc(t.id)}')">Eliminar</button>
      </div>
    `);
  }

  function deleteAsesorTaskNow(taskId: string) {
    const t = (State.asesorTasks || []).find((x: AsesorTask) => x.id === taskId);
    if (!t) return closeModal();
    t.deleted = true;
    t.updatedAt = new Date().toISOString();
    t.editedIn = 'APP';
    persistAsesorTasks(true);
    closeModal();
    toast('Tarea eliminada');
    renderTabContent();
    void syncAsesorTasksWithCloud(true);
  }

  function copyJornadaSummary() {
    const todayIso = todayISO();
    const live = (State.asesorTasks || []).filter((t: AsesorTask) => !t.deleted).sort(sortTasksByPriorityAndDue);
    const overdue = live.filter((t: AsesorTask) => classifyTaskForJornada(t, todayIso) === 'OVERDUE');
    const today = live.filter((t: AsesorTask) => classifyTaskForJornada(t, todayIso) === 'TODAY');
    const done = live.filter((t: AsesorTask) => classifyTaskForJornada(t, todayIso) === 'DONE_TODAY');
    const txt = buildJornadaClipboardText(todayIso, overdue, today, done, getAsesorAdvisorName(), formatDMY);
    copyText(txt, 'Resumen de Jornada de Hoy copiado');
  }

  /* ============================================================================
     1. EXISTENCIAS (Consulta Individual, Lote 100, Link Clientes + HTML Offline)
  ============================================================================ */
  function renderExistencias() {
    const actLbl = State.meta.exActStamp ? `ACT: ${State.meta.exActStamp}` : 'ACT: No Actualizado';
    const header = `
      <div class="legend-banner mod-banner-existencias">
        <div class="mod-banner-left">${modIconTile('existencias')}<div><b>Última carga (Existencias):</b> <span style="color:var(--muted)">${esc(State.meta.exMeta || '')}</span></div></div>
        <span class="badge b-info">${esc(actLbl)}</span>
      </div>
      <div class="seg-tabs">
        <button class="seg-tab ${State.exSub === 'CONSULTA' ? 'active' : ''}" onclick="State.exSub='CONSULTA';renderTabContent()">Consulta</button>
        <button class="seg-tab ${State.exSub === 'EXPRESS' ? 'active' : ''}" onclick="State.exSub='EXPRESS';renderTabContent()">Consulta Express</button>
        <button class="seg-tab ${State.exSub === 'LOTE' ? 'active' : ''}" onclick="State.exSub='LOTE';renderTabContent()">Por Lote (100)</button>
        <button class="seg-tab ${State.exSub === 'PUBLICO' ? 'active' : ''}" onclick="State.exSub='PUBLICO';renderTabContent()">Link Clientes</button>
      </div>`;

    if (State.exSub === 'CONSULTA') {
      return (
        header +
        `<div class="split-2">
        <div class="card">
          <label class="field-lbl">Cliente para cotización (A-Z)</label>
          <select class="sel" style="margin-bottom:8px" onchange="State.exSingleCli=this.value;updateExSingleResultsOnly()">${clientOptionsHtml(State.exSingleCli)}</select>
          <label class="field-lbl">Descuento sobre precio de lista (%)</label>
          <input class="inp" type="number" step="0.5" placeholder="0 (sin descuento)" value="${esc(State.exSingleDisc)}" oninput="State.exSingleDisc=this.value;updateExSingleResultsOnly()" style="margin-bottom:8px" />
          <label class="field-lbl">Buscar código o descripción</label>
          <div class="row-gap">
            <input id="exSingleSearchInput" class="inp" type="search" placeholder="Ej. 01170111, balero, reten..." value="${esc(State.exSingleQ)}" oninput="State.exSingleQ=this.value;updateExSingleResultsOnly()" />
            <button type="button" class="btn btn-sec btn-sm" style="flex:0 0 auto;min-height:42px" onclick="clearExSingleSearch()" title="Limpiar búsqueda">✕</button>
          </div>
        </div>
        <div>
          <div id="exSingleListArea">${renderExSingleListHtml()}</div>
          <div id="exSingleResultsArea">${renderExSingleResultsHtml()}</div>
        </div>
      </div>`
      );
    }

    if (State.exSub === 'EXPRESS') {
      return (
        header +
        `<div class="split-2">
        <div class="card cyan">
          <div class="sec-head">
            <h3 class="sec-title">Consulta Express</h3>
            <span class="badge b-info">Solo disponibilidad</span>
          </div>
          <label class="field-lbl">Código de refacción</label>
          <div class="row-gap" style="margin-bottom:8px">
            <input id="exExpressSearchInput" class="inp mono" type="search" autocomplete="off" placeholder="Ej. 01170111" value="${esc(State.exExpressQ)}" oninput="State.exExpressQ=this.value;updateExExpressResultOnly()" />
            <button type="button" class="btn btn-sec btn-sm" style="flex:0 0 auto;min-height:42px" onclick="clearExExpressSearch()" title="Limpiar código">✕</button>
          </div>
          <div style="font-size:12px;color:var(--muted)">Coloca un código para ver al instante código, descripción y estatus de disponibilidad sin cliente ni descuentos.</div>
        </div>
        <div id="exExpressResultArea">${renderExExpressResultHtml()}</div>
      </div>`
      );
    }

    if (State.exSub === 'LOTE') {
      const res = State.batchRes;
      const resHtml = !res
        ? `<div class="empty-box"><b>Pega un listado de códigos y pulsa Cotizar Lote</b><div style="font-size:12px;margin-top:4px">Soporta: 01170111 2, 01160508 x5 o 14151021, 3</div></div>`
        : `
          ${res.clientLabel ? `<div class="legend-banner"><b>Cliente cotizado:</b><span>${esc(res.clientLabel)}</span></div>` : ''}
          <div class="kpi-row">
            <div class="kpi-box" style="border-top-color:var(--green)"><div class="kpi-val" style="color:var(--green-text)">${res.avail.length}</div><div class="kpi-lbl">Disponibles</div></div>
            <div class="kpi-box" style="border-top-color:var(--red)"><div class="kpi-val" style="color:var(--red-text)">${res.unavail.length}</div><div class="kpi-lbl">No disp.</div></div>
            <div class="kpi-box"><div class="kpi-val" style="color:var(--primary)">${money(res.totalCot)}</div><div class="kpi-lbl">${res.discPct > 0 ? `Cotiz (-${res.discPct}%)` : 'Cotización'}</div></div>
          </div>
          <div class="card green">
            <div class="sec-head"><h3 class="sec-title">Disponibles (${res.avail.length})</h3><span class="badge b-ok">Calculado s/ existencia</span></div>
            ${
              res.avail
                .map((a: any) => {
                  const av = getInventoryAvailability(a.stock);
                  const badgeCls = av.isLastOne ? 'b-orange' : av.isLimited || a.reqQty > a.stock ? 'b-warn' : 'b-ok';
                  return `<div class="subcard ${av.subcardClass}">
              <div style="display:flex;justify-content:space-between;gap:8px">
                <div>
                  <span class="mono" style="font-weight:800;color:var(--primary)">${esc(a.code)}</span>
                  <span class="badge ${badgeCls}">${av.isLimited ? `DISP. LIMITADA (${a.stock})` : `Stock: ${a.stock}`} (Cot: ${a.billQty})</span>
                  <div style="font-weight:700;font-size:13.5px;margin-top:3px">${esc(a.desc)}</div>
                  <div style="font-size:11.5px;color:var(--muted)">Unit c/IVA: ${money(a.unitPrice)} × ${a.billQty}</div>
                </div>
                <div class="head-font" style="font-weight:800;font-size:18px">${money(a.subtotal)}</div>
              </div>
            </div>`;
                })
                .join('') || `<div style="font-size:12.5px;color:var(--muted)">Ningún código disponible.</div>`
            }
            ${res.avail.length ? `<button class="btn btn-sec btn-sm" style="width:100%" onclick="generateBatchPng()">🖼️ Generar Imagen de Cotización</button>` : ''}
          </div>
          ${
            res.unavail.length
              ? `<div class="card amber">
            <div class="sec-head"><h3 class="sec-title">No Disponibles / Faltantes (${res.unavail.length})</h3><span class="badge b-warn">Reporte p/ Correo</span></div>
            ${res.unavail.map((u: any) => `<div class="subcard"><b class="mono" style="color:var(--primary)">${esc(u.code)}</b> · Cant: ${u.reqQty} · <span class="badge b-neutral">Stock: ${u.stock}</span><div style="font-size:12px;color:var(--muted)">${esc(u.desc)}</div></div>`).join('')}
            <button class="btn btn-pri btn-sm" style="width:100%" onclick="openUnavailMailModal()">✉️ Preparar Correo de No Disponibles</button>
          </div>`
              : ''
          }
          <div class="card purple">
            <div class="sec-head"><h3 class="sec-title">Listado Simple para Mí</h3><span class="badge b-purple">Código + Cantidad</span></div>
            <textarea class="txa mono" readonly style="min-height:74px;margin-bottom:8px">${esc(res.mySimpleListText)}</textarea>
            <div class="grid-2">
              <button class="btn btn-sec btn-sm" onclick="copyText(State.batchRes.mySimpleListText,'Listado copiado')">📋 Copiar</button>
              <button class="btn btn-purple btn-sm" onclick="shareViaSystemMenu(State.batchRes.mySimpleListText,'Listado Códigos',State.batchRes.mySimpleDoc)">📤 Compartir</button>
            </div>
          </div>
          <div class="card cyan">
            <div class="sec-head"><h3 class="sec-title">Listado Simple para Cliente</h3></div>
            <textarea class="txa mono" readonly style="min-height:94px;margin-bottom:8px">${esc(res.simpleWaText)}</textarea>
            <div class="grid-2">
              <button class="btn btn-sec btn-sm" onclick="copyText(State.batchRes.simpleWaText,'Listado simple copiado')">📋 Copiar Listado</button>
              <button class="btn btn-green btn-sm" onclick="shareViaSystemMenu(State.batchRes.simpleWaText,'Cotización · Refacciones MD',State.batchRes.clientDoc)">📤 Compartir</button>
            </div>
          </div>`;

      return (
        header +
        `<div class="split-2">
        <div class="card">
          <label class="field-lbl">Cliente para cotización (A-Z)</label>
          <select class="sel" style="margin-bottom:8px" onchange="State.exBatchCli=this.value">${clientOptionsHtml(State.exBatchCli)}</select>
          <label class="field-lbl">Descuento sobre precio de lista (%)</label>
          <input class="inp" type="number" placeholder="0 (sin descuento)" value="${esc(State.exBatchDisc)}" oninput="State.exBatchDisc=this.value" style="margin-bottom:8px" />
          <label class="field-lbl">Pega hasta 100 códigos</label>
          <textarea class="txa mono" placeholder="01170111 2&#10;01160508 x5" oninput="State.exBatchText=this.value" style="margin-bottom:10px">${esc(State.exBatchText)}</textarea>
          <div class="grid-2">
            <button class="btn btn-pri" onclick="processBatchQuote()">Cotizar Lote</button>
            <button class="btn btn-sec" onclick="State.exBatchText='';State.batchRes=null;renderTabContent()">Limpiar</button>
          </div>
        </div>
        <div>${resHtml}</div>
      </div>`
      );
    }

    const cartItems = Array.from(State.pubCart.values()) as any[];
    const orderText = buildPublicOrderText();
    return (
      header +
      `<div class="split-50">
      <div>
        <div class="card cyan">
          <div class="sec-head"><h3 class="sec-title">Catálogo Público (Sin Precios / Stock)</h3><span class="badge b-info">Link Clientes</span></div>
          <p style="font-size:12px;color:var(--muted);margin:0 0 8px 0">Exporta un HTML offline para que tus clientes armen su pedido y compartan en Imagen HD, PDF, Excel o WhatsApp.</p>
          <button class="btn btn-pri btn-sm" style="width:100%;margin-bottom:10px" onclick="downloadStandalonePublicHtml()">⬇️ Descargar HTML Público Offline</button>
          <input class="inp" type="search" placeholder="Buscar código o descripción..." value="${esc(State.pubQ)}" oninput="State.pubQ=this.value;updateExPubResultsOnly()" />
        </div>
        <div id="exPubResultsArea">${renderExPubResultsHtml()}</div>
      </div>
      <div class="card green">
        <div class="sec-head"><h3 class="sec-title">Listado de Piezas (${cartItems.length})</h3><button class="btn btn-sec btn-sm" onclick="State.pubCart.clear();renderTabContent()">Limpiar</button></div>
        ${
          cartItems.length
            ? cartItems
                .map(
                  (c: any) => `<div class="subcard ${c.isLastOne ? 'orange' : ''}" style="display:flex;justify-content:space-between;align-items:center;gap:8px">
          <div><b class="mono">${esc(c.code)}</b> · ${esc(c.desc)}<div style="font-size:11.5px;color:var(--muted)">${c.statusLabel || (c.available ? 'Disponible' : 'No disponible por el momento')}</div></div>
          <div style="display:flex;align-items:center;gap:4px">
            <button class="btn btn-sec btn-sm" data-code="${esc(c.code)}" onclick="updPublicCart(this.dataset.code,-1)">-</button>
            <b style="padding:0 6px">${c.qty}</b>
            <button class="btn btn-sec btn-sm" data-code="${esc(c.code)}" onclick="updPublicCart(this.dataset.code,1)">+</button>
          </div>
        </div>`,
                )
                .join('')
            : `<div style="font-size:12.5px;color:var(--muted);margin-bottom:8px">Aún no has agregado piezas.</div>`
        }
        <div class="grid-2" style="margin-bottom:8px">
          <input class="inp" placeholder="Tu Nombre" value="${esc(State.pubName)}" oninput="State.pubName=this.value;refreshPublicOrderPreview()" />
          <input class="inp" placeholder="Teléfono" value="${esc(State.pubPhone)}" oninput="State.pubPhone=this.value;refreshPublicOrderPreview()" />
        </div>
        <textarea class="txa" placeholder="Comentarios opcionales..." oninput="State.pubComments=this.value;refreshPublicOrderPreview()" style="min-height:56px;margin-bottom:8px">${esc(State.pubComments)}</textarea>
        <textarea id="pubOrderPreview" class="txa mono" readonly style="min-height:105px;margin-bottom:8px">${esc(orderText)}</textarea>
        <button class="btn btn-green" style="width:100%" onclick="if(!State.pubCart.size)toast('Agrega al menos una pieza');else shareViaSystemMenu(buildPublicOrderText(),'Solicitud de Refacciones',buildPublicOrderDoc())">📤 Compartir Pedido</button>
      </div>
    </div>`
    );
  }

  function getInventoryAvailability(rawQty: any) {
    const qty = Math.trunc(numVal(rawQty));
    if (qty <= 0) {
      return {
        qty,
        hasStock: false,
        isLimited: false,
        isLastOne: false,
        cardClass: 'red',
        subcardClass: '',
        badgeClass: 'b-err',
        badgeText: `NO DISP. (${qty} pzas)`,
        shortLabel: 'NO DISP.',
        shareStatus: 'NO DISPONIBLE POR EL MOMENTO',
        docBadge: 'NO DISPONIBLE',
        kpiTone: 'red' as const,
      };
    }
    if (qty === 1) {
      return {
        qty,
        hasStock: true,
        isLimited: true,
        isLastOne: true,
        cardClass: 'orange',
        subcardClass: 'orange',
        badgeClass: 'b-orange',
        badgeText: 'DISP. LIMITADA (1 pza)',
        shortLabel: 'DISP. LIMITADA (1)',
        shareStatus: 'DISPONIBILIDAD LIMITADA',
        docBadge: 'DISP. LIMITADA',
        kpiTone: 'amber' as const,
      };
    }
    if (qty <= 10) {
      return {
        qty,
        hasStock: true,
        isLimited: true,
        isLastOne: false,
        cardClass: 'amber',
        subcardClass: '',
        badgeClass: 'b-warn',
        badgeText: `DISP. LIMITADA (${qty} pzas)`,
        shortLabel: 'DISP. LIMITADA',
        shareStatus: 'DISPONIBILIDAD LIMITADA',
        docBadge: 'DISP. LIMITADA',
        kpiTone: 'amber' as const,
      };
    }
    return {
      qty,
      hasStock: true,
      isLimited: false,
      isLastOne: false,
      cardClass: 'green',
      subcardClass: '',
      badgeClass: 'b-ok',
      badgeText: `DISPONIBLE (${qty} pzas)`,
      shortLabel: 'DISPONIBLE',
      shareStatus: 'DISPONIBLE',
      docBadge: 'DISPONIBLE',
      kpiTone: 'green' as const,
    };
  }

  let _invSearchCache: {
    ref: any[];
    len: number;
    exactMap: Map<string, any>;
    entries: {item: any; upperCode: string; normHay: string}[];
  } | null = null;
  function getInventorySearchIndex() {
    const inv = Array.isArray(State.inventory) ? State.inventory : [];
    if (_invSearchCache && _invSearchCache.ref === inv && _invSearchCache.len === inv.length) {
      return _invSearchCache;
    }
    const exactMap = new Map<string, any>();
    const entries = new Array<{item: any; upperCode: string; normHay: string}>(inv.length);
    for (let i = 0; i < inv.length; i++) {
      const it = inv[i];
      const upperCode = String(it?.code || '').trim().toUpperCase();
      if (upperCode && !exactMap.has(upperCode)) exactMap.set(upperCode, it);
      entries[i] = {
        item: it,
        upperCode,
        normHay: norm((it?.code || '') + ' ' + (it?.description || '')),
      };
    }
    _invSearchCache = {ref: inv, len: inv.length, exactMap, entries};
    return _invSearchCache;
  }

  function renderExSingleResultsHtml() {
    const disc = Math.min(100, Math.max(0, numVal(State.exSingleDisc)));
    const cli = State.clients.find((c: any) => c.code === State.exSingleCli);
    const cliLbl = cli ? `${cli.code} - ${cli.name}` : '';
    const qN = norm(State.exSingleQ);
    const matches: any[] = [];
    if (qN) {
      const {entries} = getInventorySearchIndex();
      for (let i = 0; i < entries.length; i++) {
        if (entries[i].normHay.includes(qN)) {
          matches.push(entries[i].item);
          if (matches.length >= 40) break;
        }
      }
    }
    if (!qN) {
      for (let i = 0; i < _lastExSingleWinCount; i++) {
        delete (window as any)['_exMsg_' + i];
        delete (window as any)['_exDoc_' + i];
      }
      _lastExSingleWinCount = 0;
      return `<div class="empty-box"><b>Escribe un código o nombre de refacción</b><div style="font-size:12.5px;margin-top:4px">1–10 pzas: Disponibilidad limitada (1 resaltada en naranja) · &gt;10: Disponible · Cliente: ${esc(cliLbl || 'Sin cliente')}</div></div>`;
    }
    if (!matches.length) {
      for (let i = 0; i < _lastExSingleWinCount; i++) {
        delete (window as any)['_exMsg_' + i];
        delete (window as any)['_exDoc_' + i];
      }
      _lastExSingleWinCount = 0;
      return `<div class="empty-box">Sin coincidencias para "${esc(State.exSingleQ)}"</div>`;
    }
    for (let i = matches.length; i < _lastExSingleWinCount; i++) {
      delete (window as any)['_exMsg_' + i];
      delete (window as any)['_exDoc_' + i];
    }
    _lastExSingleWinCount = matches.length;
    return matches
      .map((it: any, idx: number) => {
        const av = getInventoryAvailability(it.available);
        const descP = it.listPrice * ((100 - disc) / 100);
        const ivaP = descP * 1.16;
        const inList = State.exSingleList.some((x: any) => x.code === it.code);
        const msg = [
          '*Consulta de refacción Refacciones MD*',
          ...(cliLbl ? [`Cliente: *${cliLbl}*`] : []),
          `Código: *${it.code}*`,
          `Descripción: ${it.description}`,
          disc > 0
            ? `Descuento: *${disc}%*\nPrecio c/desc. (s/IVA): *${money(descP)}*\nPrecio c/desc. e IVA (16%): *${money(ivaP)}*`
            : `Precio c/IVA (16%): *${money(ivaP)}*`,
          `Estatus: *${av.shareStatus}*`,
        ].join('\n');
        (window as any)['_exMsg_' + idx] = msg;
        (window as any)['_exDoc_' + idx] = {
          title: 'Cotización de Refacción',
          subtitle: cliLbl || 'Consulta Individual de Disponibilidad y Precio',
          badge: av.docBadge,
          filenameBase: buildDocFilename('COT', cli ? cli.code : it.code),
          text: msg,
          meta: [
            ...(cliLbl ? [{label: 'Cliente', value: cliLbl}] : []),
            {label: 'Código', value: it.code},
            {label: 'Estatus', value: av.shareStatus},
          ],
          kpis: [
            ...(disc > 0 ? [{label: 'Descuento', value: `${disc}%`, tone: 'cyan' as const}] : []),
            {label: 'Precio s/IVA', value: money(descP), tone: 'primary' as const},
            {label: 'Precio c/IVA (16%)', value: money(ivaP), tone: av.kpiTone},
          ],
          columns: [
            {header: 'Código', align: 'left', widthWeight: 22, mono: true},
            {header: 'Descripción', align: 'left', widthWeight: 42},
            {header: 'Precio s/IVA', align: 'right', widthWeight: 18},
            {header: 'Precio c/IVA', align: 'right', widthWeight: 18},
          ],
          rows: [[it.code, it.description, money(descP), money(ivaP)]],
          note: 'Precios calculados con IVA del 16% incluido. Las existencias pueden variar sin previo aviso.',
        } satisfies ShareDocPayload;
        return `<div class="card ${av.cardClass}">
      <div style="display:flex;justify-content:space-between;gap:8px;align-items:flex-start">
        <div>
          <div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap">
            <span class="mono" style="font-weight:800;color:var(--primary)">${esc(it.code)}</span>
            <span class="badge ${av.badgeClass}">${av.badgeText}</span>
          </div>
          <div style="font-weight:700;margin:4px 0">${esc(it.description)}</div>
          <div style="font-size:12px;color:var(--muted)">P. Lista: ${money(it.listPrice)} → c/IVA (16%): ${money(ivaP)}</div>
        </div>
        <div class="head-font" style="font-weight:800;font-size:20px">${money(disc > 0 ? descP : ivaP)}</div>
      </div>
      <div class="grid-2" style="margin-top:10px">
        <button class="btn btn-sec btn-sm" onclick="copyText(window['_exMsg_${idx}'],'Texto copiado')">📋 Copiar p/ Cliente</button>
        <button class="btn btn-green btn-sm" data-code="${esc(it.code)}" onclick="shareViaSystemMenu(window['_exMsg_${idx}'],'Consulta · '+this.dataset.code,window['_exDoc_${idx}'])">📤 Compartir Cliente</button>
      </div>
      <button class="btn ${inList ? 'btn-sec' : 'btn-pri'} btn-sm" style="width:100%;margin-top:6px" data-code="${esc(it.code)}" onclick="toggleExSingleListItem(this.dataset.code)">
        ${inList ? '✓ En listado de consulta (Quitar)' : '+ Agregar a listado de consulta'}
      </button>
    </div>`;
      })
      .join('');
  }
  function renderExSingleListHtml() {
    if (!State.exSingleList.length) return '';
    const disc = Math.min(100, Math.max(0, numVal(State.exSingleDisc)));
    const cli = State.clients.find((c: any) => c.code === State.exSingleCli);
    const cliLbl = cli ? `${cli.code} - ${cli.name}` : '';
    const invMap = new Map(State.inventory.map((it: any) => [String(it.code || '').toUpperCase(), it]));

    const items = State.exSingleList.map((saved: any) => {
      const live: any = invMap.get(String(saved.code || '').toUpperCase()) || saved;
      const av = getInventoryAvailability(live.available);
      const descP = numVal(live.listPrice) * ((100 - disc) / 100);
      const ivaP = descP * 1.16;
      return {it: live, av, ok: av.hasStock, descP, ivaP};
    });

    const availCount = items.filter((x: any) => x.av.hasStock).length;
    const unavailCount = items.length - availCount;

    const msgLines = [
      '*Consulta de refacciones · Refacciones MD*',
      ...(cliLbl ? [`Cliente: *${cliLbl}*`] : []),
      ...(disc > 0 ? [`Descuento aplicado: *${disc}%*`] : []),
      `Piezas consultadas: *${items.length}*`,
      '',
      ...items.map((x: any, idx: number) => {
        const priceInfo =
          disc > 0
            ? `P. c/desc. (s/IVA): *${money(x.descP)}* · c/IVA (16%): *${money(x.ivaP)}*`
            : `Precio c/IVA (16%): *${money(x.ivaP)}*`;
        return `${idx + 1}. *${x.it.code}* — ${x.it.description}\n   ${priceInfo} · *${x.av.shareStatus}*`;
      }),
    ];
    const listMsg = msgLines.join('\n');
    (window as any)._exListMsg = listMsg;
    (window as any)._exListDoc = {
      title: 'Cotización de Refacciones',
      subtitle: cliLbl || 'Consulta Múltiple de Disponibilidad y Precio Unitario',
      badge: `${items.length} ${items.length === 1 ? 'código' : 'códigos'}`,
      filenameBase: buildDocFilename('COT', cli ? cli.code : 'GENERAL'),
      text: listMsg,
      meta: [
        ...(cliLbl ? [{label: 'Cliente', value: cliLbl}] : []),
        ...(disc > 0 ? [{label: 'Descuento', value: `${disc}%`}] : []),
        {label: 'Total consultado', value: `${items.length} pieza${items.length === 1 ? '' : 's'}`},
      ],
      kpis: [
        {label: 'Consultados', value: String(items.length), tone: 'primary'},
        {label: 'Disponibles', value: String(availCount), tone: 'green'},
        {label: 'No disponibles', value: String(unavailCount), tone: unavailCount > 0 ? 'amber' : 'cyan'},
      ],
      columns: [
        {header: 'Código', align: 'left', widthWeight: 18, mono: true},
        {header: 'Descripción', align: 'left', widthWeight: 36},
        {header: 'Estatus', align: 'center', widthWeight: 16},
        {header: 'P. s/IVA', align: 'right', widthWeight: 15},
        {header: 'P. c/IVA', align: 'right', widthWeight: 15},
      ],
      rows: items.map((x: any) => [
        x.it.code,
        x.it.description,
        x.av.docBadge,
        money(x.descP),
        money(x.ivaP),
      ]),
      note: 'Precios unitarios expresados en MXN (incluye referencia s/IVA y c/IVA 16%). Las existencias pueden variar sin previo aviso.',
    } satisfies ShareDocPayload;

    return `<div class="card cyan">
      <div class="sec-head">
        <h3 class="sec-title">Listado de Consulta (${items.length})</h3>
        <button type="button" class="btn btn-sec btn-sm" onclick="clearExSingleList()">Limpiar</button>
      </div>
      ${
        cliLbl || disc > 0
          ? `<div style="font-size:11.5px;color:var(--muted);margin-bottom:8px">${cliLbl ? `Cliente: <b>${esc(cliLbl)}</b>` : ''}${cliLbl && disc > 0 ? ' · ' : ''}${disc > 0 ? `Desc.: <b>${disc}%</b>` : ''}</div>`
          : ''
      }
      ${items
        .map(
          (x: any) => `<div class="subcard ${x.av.subcardClass}" style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px">
        <div style="min-width:0;flex:1">
          <div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap">
            <span class="mono" style="font-weight:800;color:var(--primary)">${esc(x.it.code)}</span>
            <span class="badge ${x.av.badgeClass}">${x.av.shortLabel}</span>
          </div>
          <div style="font-weight:700;font-size:13px;margin-top:2px">${esc(x.it.description)}</div>
          <div style="font-size:11.5px;color:var(--muted);margin-top:2px">Unit s/IVA: ${money(x.descP)} · <b>c/IVA: ${money(x.ivaP)}</b></div>
        </div>
        <button type="button" class="btn btn-sec btn-sm" style="flex-shrink:0;min-height:32px;padding:4px 9px" data-code="${esc(x.it.code)}" onclick="removeExSingleListItem(this.dataset.code)" title="Quitar código">✕</button>
      </div>`,
        )
        .join('')}
      <div class="grid-2" style="margin-top:10px">
        <button type="button" class="btn btn-sec btn-sm" onclick="copyText(window._exListMsg,'Listado copiado')">📋 Copiar Listado</button>
        <button type="button" class="btn btn-green btn-sm" onclick="shareViaSystemMenu(window._exListMsg,'Consulta de Refacciones (${items.length})',window._exListDoc)">📤 Compartir Listado</button>
      </div>
    </div>`;
  }
  function toggleExSingleListItem(code: string) {
    const clean = String(code || '').trim().toUpperCase();
    const idx = State.exSingleList.findIndex((x: any) => String(x.code || '').toUpperCase() === clean);
    if (idx >= 0) {
      State.exSingleList.splice(idx, 1);
      toast(`Quitado de consulta: ${clean}`);
    } else {
      const it = State.inventory.find((x: any) => String(x.code || '').toUpperCase() === clean);
      if (!it) return;
      State.exSingleList.push({...it});
      toast(`Agregado a consulta: ${clean} (${State.exSingleList.length})`);
    }
    updateExSingleResultsOnly();
  }
  function removeExSingleListItem(code: string) {
    const clean = String(code || '').trim().toUpperCase();
    State.exSingleList = State.exSingleList.filter((x: any) => String(x.code || '').toUpperCase() !== clean);
    updateExSingleResultsOnly();
  }
  function clearExSingleList() {
    State.exSingleList = [];
    updateExSingleResultsOnly();
    toast('Listado de consulta limpiado');
  }
  function clearExSingleSearch() {
    State.exSingleQ = '';
    const inp = document.getElementById('exSingleSearchInput') as HTMLInputElement | null;
    if (inp) {
      inp.value = '';
      inp.focus();
    }
    updateExSingleResultsOnly();
  }
  function updateExSingleResultsOnly() {
    const listEl = document.getElementById('exSingleListArea');
    const resEl = document.getElementById('exSingleResultsArea');
    if (listEl) listEl.innerHTML = renderExSingleListHtml();
    if (resEl) resEl.innerHTML = renderExSingleResultsHtml();
    if (!listEl && !resEl) renderTabContent();
    else scheduleWorkspaceSave();
  }
  function renderExExpressResultHtml() {
    const qRaw = String(State.exExpressQ || '').trim().toUpperCase().replace(/\s+/g, '');
    if (!qRaw) {
      return `<div class="empty-box"><b>Escribe o pega un código</b><div style="font-size:12.5px;margin-top:4px">Coincidencia instantánea al escribir · Muestra únicamente código, descripción y disponibilidad</div></div>`;
    }
    const {exactMap, entries} = getInventorySearchIndex();
    const exact = exactMap.get(qRaw) || null;
    const prefixMatches: any[] = [];
    const subMatches: any[] = [];
    if (!exact) {
      for (let i = 0; i < entries.length; i++) {
        const entry = entries[i];
        if (entry.upperCode.startsWith(qRaw)) {
          if (prefixMatches.length < 6) prefixMatches.push(entry.item);
        } else if (!prefixMatches.length && entry.upperCode.includes(qRaw)) {
          if (subMatches.length < 6) subMatches.push(entry.item);
        }
      }
    }
    const candidates = exact ? [exact] : prefixMatches.length ? prefixMatches : subMatches;
    if (!candidates.length) {
      return `<div class="card red">
        <div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap">
          <span class="mono" style="font-weight:800;color:var(--primary)">${esc(qRaw)}</span>
          <span class="badge b-err">NO LOCALIZADO</span>
        </div>
        <div style="font-size:12.5px;color:var(--muted);margin-top:6px">No se encontró ningún código coincidente en el inventario actual.</div>
      </div>`;
    }
    const it = candidates[0];
    const extraCodes = exact ? [] : candidates.slice(1, 6);
    const av = getInventoryAvailability(it.available);
    const msg = [
      '*Consulta Express · Refacciones MD*',
      `Código: *${it.code}*`,
      `Descripción: ${it.description}`,
      `Estatus: *${av.shareStatus}*`,
    ].join('\n');
    (window as any)._exExpMsg = msg;
    (window as any)._exExpDoc = {
      title: 'Consulta Express de Disponibilidad',
      subtitle: 'Disponibilidad de Refacción · Refacciones MD',
      badge: av.docBadge,
      filenameBase: buildDocFilename('EXP', it.code),
      text: msg,
      meta: [
        {label: 'Código', value: it.code},
        {label: 'Estatus', value: av.shareStatus},
      ],
      kpis: [
        {label: 'Código', value: it.code, tone: 'primary'},
        {label: 'Disponibilidad', value: av.docBadge, tone: av.kpiTone},
      ],
      columns: [
        {header: 'Código', align: 'left', widthWeight: 24, mono: true},
        {header: 'Descripción', align: 'left', widthWeight: 52},
        {header: 'Disponibilidad', align: 'center', widthWeight: 24},
      ],
      rows: [[it.code, it.description, av.shareStatus]],
      note: State.meta.exActStamp
        ? `Actualización de inventario: ${State.meta.exActStamp}. Las existencias pueden variar sin previo aviso.`
        : 'Las existencias pueden variar sin previo aviso.',
    } satisfies ShareDocPayload;

    const suggestionsHtml = extraCodes.length
      ? `<div style="margin-top:8px;padding-top:8px;border-top:1px dashed var(--border)">
          <div style="font-size:11px;font-weight:700;color:var(--muted);margin-bottom:5px">OTROS CÓDIGOS COINCIDENTES:</div>
          <div class="chip-scroll" style="margin-bottom:0">
            ${extraCodes.map((c: any) => `<button type="button" class="btn btn-sec btn-sm mono" style="min-height:30px;padding:4px 9px;font-size:11.5px" data-code="${esc(c.code)}" onclick="pickExExpressCode(this.dataset.code)">${esc(c.code)}</button>`).join('')}
          </div>
        </div>`
      : '';

    return `<div class="card ${av.cardClass}">
      <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
        <span class="mono" style="font-weight:800;font-size:16px;color:var(--primary)">${esc(it.code)}</span>
        <span class="badge ${av.badgeClass}">${esc(av.docBadge)}</span>
      </div>
      <div style="font-weight:700;font-size:15px;margin:6px 0 4px 0">${esc(it.description)}</div>
      <div style="font-size:12.5px;color:var(--muted)">Estatus: <b>${esc(av.shareStatus)}</b></div>
      <div class="grid-2" style="margin-top:10px">
        <button type="button" class="btn btn-sec btn-sm" onclick="copyText(window._exExpMsg,'Consulta copiada')">📋 Copiar</button>
        <button type="button" class="btn btn-green btn-sm" data-code="${esc(it.code)}" onclick="shareViaSystemMenu(window._exExpMsg,'Consulta Express · '+this.dataset.code,window._exExpDoc)">📤 Compartir</button>
      </div>
      ${suggestionsHtml}
    </div>`;
  }
  function updateExExpressResultOnly() {
    const el = document.getElementById('exExpressResultArea');
    if (el) {
      el.innerHTML = renderExExpressResultHtml();
      scheduleWorkspaceSave();
    } else {
      renderTabContent();
    }
  }
  function pickExExpressCode(code: string) {
    State.exExpressQ = String(code || '').trim().toUpperCase();
    const inp = document.getElementById('exExpressSearchInput') as HTMLInputElement | null;
    if (inp) inp.value = State.exExpressQ;
    updateExExpressResultOnly();
  }
  function clearExExpressSearch() {
    State.exExpressQ = '';
    const inp = document.getElementById('exExpressSearchInput') as HTMLInputElement | null;
    if (inp) {
      inp.value = '';
      inp.focus();
    }
    updateExExpressResultOnly();
  }
  function renderExPubResultsHtml() {
    const pq = norm(State.pubQ);
    const pubMatches: any[] = [];
    if (pq) {
      const {entries} = getInventorySearchIndex();
      for (let i = 0; i < entries.length; i++) {
        if (entries[i].normHay.includes(pq)) {
          pubMatches.push(entries[i].item);
          if (pubMatches.length >= 30) break;
        }
      }
    }
    return pubMatches
      .map((it: any) => {
        const av = getInventoryAvailability(it.available);
        return `<div class="card ${av.cardClass}">
        <div style="display:flex;justify-content:space-between;align-items:center;gap:8px">
          <div><span class="mono" style="font-weight:800;color:var(--primary)">${esc(it.code)}</span> <span class="badge ${av.badgeClass}">${av.isLimited ? 'DISP. LIMITADA' : av.hasStock ? 'DISPONIBLE' : 'NO DISP.'}</span><div style="font-weight:700;margin-top:3px">${esc(it.description)}</div></div>
          <button class="btn btn-pri btn-sm" data-code="${esc(it.code)}" onclick="addToPublicCart(this.dataset.code)">+ Sumar</button>
        </div>
      </div>`;
      })
      .join('');
  }
  function updateExPubResultsOnly() {
    const el = document.getElementById('exPubResultsArea');
    if (el) {
      el.innerHTML = renderExPubResultsHtml();
      scheduleWorkspaceSave();
    } else {
      renderTabContent();
    }
  }

  function processBatchQuote(silent = false) {
    const lines = State.exBatchText.split(/\r?\n/).map((s: string) => s.trim()).filter(Boolean).slice(0, 100);
    if (!lines.length) {
      if (!silent) toast('Pega al menos un código');
      return;
    }
    const disc = Math.min(100, Math.max(0, numVal(State.exBatchDisc)));
    const discFactor = (100 - disc) / 100;
    const invMap = new Map(State.inventory.map((i: any) => [i.code.toUpperCase(), i]));
    const cli = State.clients.find((c: any) => c.code === State.exBatchCli);
    const cliLbl = cli ? `${cli.code} - ${cli.name}` : '';
    const agg = new Map<string, number>();
    for (const line of lines) {
      const clean = line.replace(/[,;\t]+/g, ' ').trim();
      const mx = clean.match(/^([A-Za-z0-9\-]+)\s*[xX*]\s*(\d+)$/);
      const msp = clean.match(/^([A-Za-z0-9\-]+)\s+(\d+)$/);
      let code: string;
      let qty = 1;
      if (mx) {
        code = mx[1].toUpperCase();
        qty = Math.max(1, parseInt(mx[2], 10) || 1);
      } else if (msp) {
        code = msp[1].toUpperCase();
        qty = Math.max(1, parseInt(msp[2], 10) || 1);
      } else {
        code = clean.split(/\s+/)[0].toUpperCase();
      }
      agg.set(code, (agg.get(code) || 0) + qty);
    }
    const avail: any[] = [];
    const unavail: any[] = [];
    const availWa: string[] = [];
    const unavailWa: string[] = [];
    let totalCot = 0;
    for (const [code, reqQty] of agg.entries()) {
      const it: any = invMap.get(code);
      const stock = it ? it.available : 0;
      const listPrice = it ? it.listPrice : 0;
      const discountedPrice = listPrice * discFactor;
      const unitPrice = discountedPrice * 1.16;
      const desc = it ? it.description : 'No disponible';
      if (it && stock >= 1) {
        const av = getInventoryAvailability(stock);
        const billQty = Math.min(reqQty, stock);
        const missingQty = Math.max(0, reqQty - stock);
        const sub = billQty * unitPrice;
        totalCot += sub;
        avail.push({code, desc, reqQty, stock, billQty, missingQty, listPrice, discountedPrice, unitPrice, discPct: disc, subtotal: sub});
        availWa.push(`${code} - ${desc} - ${av.shareStatus} - Precio c/IVA: ${money(unitPrice)}`);
        if (missingQty > 0) {
          unavail.push({code, desc, reqQty: missingQty, stock, partial: true});
          unavailWa.push(`${code} - ${desc} - NO DISPONIBLE (Faltan ${missingQty})`);
        }
      } else {
        unavail.push({code, desc, reqQty, stock, partial: false});
        unavailWa.push(`${code}${desc !== 'No disponible' ? ' - ' + desc : ''} - NO DISPONIBLE`);
      }
    }
    const ordered = [...availWa, ...unavailWa].map((l, i) => `${i + 1}. ${l}`).join('\n');
    const simpleWaText = `*Revisión de códigos Refacciones MD${disc > 0 ? ` (Desc. ${disc}% sobre precio lista)` : ''}*${cliLbl ? `\nCliente: *${cliLbl}*` : ''}\n\n${ordered}\n\nPrecios calculados con descuento e IVA del 16% incluido. Las existencias pueden variar.`;
    const mySimpleListText = (avail.length ? avail.map((a) => `${a.code} ${a.billQty}`) : Array.from(agg.entries()).map(([k, v]) => `${k} ${v}`)).join('\n');

    const clientDocRows: string[][] = [
      ...avail.map((a, idx) => {
        const av = getInventoryAvailability(a.stock);
        return [
          String(idx + 1),
          a.code,
          a.desc,
          String(a.billQty),
          money(a.unitPrice),
          money(a.subtotal),
          a.missingQty > 0 ? `${av.docBadge} (Faltan ${a.missingQty})` : av.docBadge,
        ];
      }),
      ...unavail
        .filter((u) => !u.partial)
        .map((u, idx) => [
          String(avail.length + idx + 1),
          u.code,
          u.desc,
          String(u.reqQty),
          '—',
          '—',
          'NO DISPONIBLE',
        ]),
    ];

    const clientDoc: ShareDocPayload = {
      title: 'Cotización por Lote de Refacciones',
      subtitle: cliLbl || 'Cliente General · Refacciones MD',
      badge: disc > 0 ? `DESC. ${disc}%` : 'COTIZACIÓN',
      filenameBase: buildDocFilename('COT', cli ? cli.code : 'GENERAL'),
      text: simpleWaText,
      meta: [
        {label: 'Cliente', value: cliLbl || 'Cliente General'},
        {label: 'Condición', value: disc > 0 ? `${disc}% de descuento + IVA (16%)` : 'Precio Lista + IVA (16%)'},
      ],
      kpis: [
        {label: 'Disponibles', value: String(avail.length), tone: 'green'},
        {label: 'No Disp.', value: String(unavail.length), tone: unavail.length ? 'amber' : 'cyan'},
        {label: 'Total Cotizado', value: money(totalCot), tone: 'primary'},
      ],
      columns: [
        {header: '#', align: 'center', widthWeight: 6},
        {header: 'Código', align: 'left', widthWeight: 16, mono: true},
        {header: 'Descripción', align: 'left', widthWeight: 32},
        {header: 'Cant.', align: 'center', widthWeight: 8},
        {header: 'Unit c/IVA', align: 'right', widthWeight: 13},
        {header: 'Subtotal', align: 'right', widthWeight: 13},
        {header: 'Estatus', align: 'center', widthWeight: 12},
      ],
      rows: clientDocRows,
      totalRow: {label: 'Total Cotización (IVA 16% Incluido)', value: money(totalCot)},
      note: 'Precios calculados con descuento e IVA del 16% incluido. Las existencias pueden variar al momento de surtir.',
    };

    const mySimpleDoc: ShareDocPayload = {
      title: 'Listado Interno de Códigos',
      subtitle: cliLbl || 'Pedido / Surtido Interno',
      badge: `${avail.length || agg.size} CÓDIGOS`,
      filenameBase: buildDocFilename('COT', cli ? `${cli.code}_LISTADO` : 'LISTADO'),
      text: mySimpleListText,
      meta: cliLbl ? [{label: 'Cliente', value: cliLbl}] : undefined,
      columns: [
        {header: '#', align: 'center', widthWeight: 10},
        {header: 'Código', align: 'left', widthWeight: 25, mono: true},
        {header: 'Descripción', align: 'left', widthWeight: 45},
        {header: 'Cant.', align: 'center', widthWeight: 10},
        {header: 'Stock', align: 'center', widthWeight: 10},
      ],
      rows: avail.length
        ? avail.map((a, idx) => [String(idx + 1), a.code, a.desc, String(a.billQty), String(a.stock)])
        : Array.from(agg.entries()).map(([k, v], idx) => [String(idx + 1), k, 'Código solicitado', String(v), '—']),
    };

    State.batchRes = {clientLabel: cliLbl, discPct: disc, totalCot, avail, unavail, simpleWaText, mySimpleListText, clientDoc, mySimpleDoc};
    if (!silent) renderTabContent();
  }
  function addToPublicCart(code: string) {
    const it = State.inventory.find((i: any) => i.code === code);
    if (!it) return;
    const av = getInventoryAvailability(it.available);
    const cur = State.pubCart.get(code);
    State.pubCart.set(code, {
      code: it.code,
      desc: it.description,
      qty: (cur ? cur.qty : 0) + 1,
      available: av.hasStock,
      isLastOne: av.isLastOne,
      statusLabel: av.isLimited ? 'Disponibilidad limitada' : av.hasStock ? 'Disponible' : 'No disponible por el momento',
      docStatus: av.docBadge,
    });
    toast(`Agregado: ${it.code}`);
    renderTabContent();
  }
  function updPublicCart(code: string, d: number) {
    const cur = State.pubCart.get(code);
    if (!cur) return;
    if (cur.qty + d <= 0) State.pubCart.delete(code);
    else cur.qty += d;
    renderTabContent();
  }
  function refreshPublicOrderPreview() {
    const el = document.getElementById('pubOrderPreview') as HTMLTextAreaElement | null;
    if (el) el.value = buildPublicOrderText();
  }
  function buildPublicOrderText() {
    const items = Array.from(State.pubCart.values()) as any[];
    return [
      '*Solicitud de Refacciones - Refacciones MD*',
      `Fecha y hora de solicitud: ${nowStamp()}`,
      ...(State.pubName.trim() ? [`Nombre: ${State.pubName.trim()}`] : []),
      ...(State.pubPhone.trim() ? [`Contacto: ${State.pubPhone.trim()}`] : []),
      '',
      ...(items.length
        ? items.map((x, i) => `${i + 1}. Código: *${x.code}* · ${x.desc} | Cant: *${x.qty}* | ${x.statusLabel || (x.available ? 'Disponible' : 'No disponible por el momento')}`)
        : ['(Sin piezas agregadas)']),
      ...(State.pubComments.trim() ? ['', `Comentarios: ${State.pubComments.trim()}`] : []),
      '',
      State.meta.exActStamp ? `ACT: ${State.meta.exActStamp}` : 'ACT: No Actualizado',
    ].join('\n');
  }
  function buildPublicOrderDoc(): ShareDocPayload {
    const items = Array.from(State.pubCart.values()) as any[];
    const totalPiezas = items.reduce((s, x) => s + x.qty, 0);
    return {
      title: 'Solicitud de Refacciones',
      subtitle: 'Pedido Levantado desde Catálogo de Clientes',
      badge: `${items.length} PARTIDAS`,
      filenameBase: buildDocFilename('PED', State.pubName.trim() || State.pubPhone.trim() || 'GENERAL'),
      text: buildPublicOrderText(),
      meta: [
        {label: 'Cliente / Solicitante', value: State.pubName.trim() || 'No especificado'},
        {label: 'Teléfono de Contacto', value: State.pubPhone.trim() || 'No especificado'},
        ...(State.pubComments.trim() ? [{label: 'Comentarios', value: State.pubComments.trim()}] : []),
      ],
      kpis: [
        {label: 'Códigos', value: String(items.length), tone: 'primary'},
        {label: 'Total Piezas', value: String(totalPiezas), tone: 'cyan'},
      ],
      columns: [
        {header: '#', align: 'center', widthWeight: 8},
        {header: 'Código', align: 'left', widthWeight: 20, mono: true},
        {header: 'Descripción', align: 'left', widthWeight: 42},
        {header: 'Cant.', align: 'center', widthWeight: 10},
        {header: 'Estatus', align: 'center', widthWeight: 20},
      ],
      rows: items.map((x, i) => [String(i + 1), x.code, x.desc, String(x.qty), x.docStatus || (x.available ? 'DISPONIBLE' : 'NO DISPONIBLE')]),
      note: State.meta.exActStamp ? `Actualización de inventario: ${State.meta.exActStamp}` : 'Inventario sujeto a confirmación.',
      excelSheets: [
        {
          name: 'Pedido',
          rows: [
            ['SOLICITUD DE REFACCIONES · REFACCIONES MD'],
            ['Fecha y hora', nowStamp()],
            ['Cliente / Solicitante', State.pubName.trim() || 'No especificado'],
            ['Teléfono de Contacto', State.pubPhone.trim() || 'No especificado'],
            ...(State.pubComments.trim() ? [['Comentarios', State.pubComments.trim()]] : []),
            [],
            ['#', 'Código', 'Descripción', 'Cant.', 'Estatus'],
            ...items.map((x, i) => [i + 1, x.code, x.desc, x.qty, x.docStatus || (x.available ? 'DISPONIBLE' : 'NO DISPONIBLE')]),
          ],
        },
      ],
    };
  }
  function openUnavailMailModal() {
    const r = State.batchRes;
    if (!r || !r.unavail.length) return;
    const body =
      `Buen día,\n\nComparto el listado de códigos no disponibles / faltantes:\n\n` +
      r.unavail.map((u: any, i: number) => `${i + 1}. ${u.code} · ${u.desc} | Solicitado: ${u.reqQty} | Stock: ${u.stock}`).join('\n') +
      `\n\nGenerado por: ${activeUserSignature()}`;
    (window as any)._unavailBody = body;
    openModal(`
      <div class="sec-head"><h3 class="sec-title">Correo de No Disponibles</h3><button class="btn btn-sec btn-sm" onclick="closeModal()">✕</button></div>
      <textarea class="txa mono" readonly style="min-height:170px;margin-bottom:10px">${esc(body)}</textarea>
      <div class="grid-2">
        <button class="btn btn-sec" onclick="copyText(window._unavailBody,'Correo copiado')">📋 Copiar</button>
        <a class="btn btn-pri" href="mailto:?subject=${encodeURIComponent('Códigos No Disponibles · Refacciones MD')}&body=${encodeURIComponent(body)}">✉️ Enviar Correo</a>
      </div>`);
  }
  function generateBatchPng() {
    const r = State.batchRes;
    if (!r) return;
    shareViaSystemMenu(r.simpleWaText, 'Cotización · Refacciones MD', r.clientDoc);
  }
  function downloadStandalonePublicHtml() {
    // Nivel sin exponer precios ni stock exacto: 0 = No disp, 1 = Disp. limitada (exactamente 1 en naranja), 2 = Disp. limitada (2-10), 3 = Disponible (>10)
    const rows = State.inventory.map((it: any) => {
      const q = Math.trunc(numVal(it.available));
      const tier = q <= 0 ? 0 : q === 1 ? 1 : q <= 10 ? 2 : 3;
      return [String(it.code || ''), String(it.description || ''), tier];
    });
    const actText = State.meta.exActStamp ? `ACT: ${State.meta.exActStamp}` : 'ACT: No Actualizado';
    const darkNow = isCurrentlyDark();

    const html = `<!doctype html>
<html lang="es" data-theme="${darkNow ? 'dark' : 'light'}">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no,viewport-fit=cover"/>
<title>Catálogo Público · Refacciones MD</title>
<link rel="preconnect" href="https://fonts.googleapis.com"/>
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin/>
<link href="https://fonts.googleapis.com/css2?family=Barlow+Semi+Condensed:wght@600;700;800&family=Barlow:wght@400;500;600;700&display=swap" rel="stylesheet"/>
<style>
:root{
  --bg:#EEF2F7;--surface:#FFFFFF;--surface-subtle:#F6F8FB;--navy:#091E3A;--primary:#0B5ED7;--cyan:#0096C7;--cyan-soft:#E0F2FE;
  --border:#D8E2EE;--text:#10223B;--muted:#5A6E89;--red:#DC2626;--red-text:#DC2626;--red-bg:#FEE2E2;
  --amber:#D97706;--amber-text:#92400E;--amber-bg:#FEF3C7;--orange:#EA580C;--orange-text:#C2410C;--orange-bg:#FFEDD5;
  --orange-card:#FFF7ED;--orange-border:rgba(234,88,12,.48);--green:#16A34A;--green-text:#15803D;--green-bg:#DCFCE7;
  --purple:#6D28D9;--radius:15px;--font-head:'Barlow Semi Condensed',system-ui,-apple-system,sans-serif;--font-body:'Barlow',system-ui,-apple-system,sans-serif;
}
html[data-theme="dark"]{
  --bg:#060E1C;--surface:#0C1C33;--surface-subtle:#102544;--navy:#09172B;--primary:#3B82F6;--cyan:#38BDF8;--cyan-soft:#0C314D;
  --border:#1D375A;--text:#EAF2FF;--muted:#97ACC9;--red-text:#F87171;--red-bg:#3B1215;--amber-text:#FBBF24;--amber-bg:#382807;
  --orange:#F97316;--orange-text:#FB923C;--orange-bg:#431407;--orange-card:#271206;--orange-border:rgba(249,115,22,.5);
  --green-text:#4ADE80;--green-bg:#113322;
}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
html,body{height:100%;margin:0;padding:0;background:var(--bg);color:var(--text);font-family:var(--font-body);-webkit-font-smoothing:antialiased}
button,input,textarea{font-family:inherit;color:inherit}
.hidden{display:none !important}
.mono{font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace}
.head-font{font-family:var(--font-head)}
.app-shell{display:flex;flex-direction:column;min-height:100dvh}
.topbar{
  position:relative;background:var(--navy);color:#fff;padding:calc(env(safe-area-inset-top) + 10px) 14px 10px 14px;
  border-bottom:1px solid rgba(255,255,255,.12);display:flex;align-items:center;justify-content:space-between;gap:10px;
}
.brand-row{display:flex;align-items:center;gap:10px;min-width:0}
.md-badge{
  position:relative;overflow:visible;width:40px;height:40px;border-radius:11px;flex-shrink:0;
  background:linear-gradient(135deg,#0B5ED7,#00B4D8);display:grid;place-items:center;
  font-family:var(--font-head);font-weight:800;font-size:19px;color:#fff;box-shadow:0 4px 12px rgba(11,94,215,.35);
}
.brand-title{font-family:var(--font-head);font-weight:800;font-size:18px;letter-spacing:.4px;line-height:1.1;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.brand-sub{font-size:11px;color:#93C5FD;font-weight:600;margin-top:2px}
.topbar-actions{display:flex;align-items:center;gap:6px;flex-shrink:0}
.icon-btn{
  width:38px;height:38px;border-radius:50%;display:grid;place-items:center;cursor:pointer;
  background:transparent;border:1px solid rgba(255,255,255,.22);color:#E2E8F0;font-size:16px;
}
.main-body{position:relative;flex:1;padding:14px;max-width:1180px;width:100%;margin:0 auto}
.split-50{display:grid;grid-template-columns:1fr 1fr;gap:14px;align-items:start}
@media(max-width:740px){.split-50{grid-template-columns:1fr;gap:10px}}
.card{background:var(--surface);border:1px solid var(--border);border-left:6px solid var(--primary);border-radius:var(--radius);padding:14px;margin-bottom:10px}
.card.cyan{border-left-color:var(--cyan)}.card.green{border-left-color:var(--green)}.card.amber{border-left-color:var(--amber)}.card.red{border-left-color:var(--red)}
.card.orange{border-left-color:var(--orange);background:var(--orange-card);border-color:var(--orange-border);border-left-width:6px}
.subcard{background:var(--surface-subtle);border:1px solid var(--border);border-radius:12px;padding:10px 12px;margin-bottom:8px}
.subcard.orange{background:var(--orange-card);border-color:var(--orange-border)}
.sec-head{display:flex;align-items:center;justify-content:space-between;gap:8px;margin-bottom:8px;flex-wrap:wrap}
.sec-title{font-family:var(--font-head);font-weight:700;font-size:17px;margin:0}
.badge{display:inline-flex;align-items:center;padding:3px 9px;border-radius:999px;font-size:11px;font-weight:700;white-space:nowrap}
.b-ok{background:var(--green-bg);color:var(--green-text)}.b-warn{background:var(--amber-bg);color:var(--amber-text)}
.b-orange{background:var(--orange-bg);color:var(--orange-text);border:1px solid var(--orange-border)}
.b-err{background:var(--red-bg);color:var(--red-text)}.b-info{background:var(--cyan-soft);color:var(--primary)}
.inp,.txa{width:100%;background:var(--surface-subtle);border:1.5px solid var(--border);border-radius:12px;padding:10px 12px;font-size:14px;outline:none}
.inp:focus,.txa:focus{border-color:var(--primary);background:var(--surface)}
.txa{min-height:76px;resize:vertical}
.row-gap{display:flex;gap:8px;align-items:center}.row-gap>*{flex:1}
.grid-2{display:grid;grid-template-columns:1fr 1fr;gap:8px}
.btn{display:inline-flex;align-items:center;justify-content:center;gap:6px;min-height:44px;padding:8px 14px;border-radius:12px;border:0;font-size:13.5px;font-weight:700;cursor:pointer;text-decoration:none}
.btn-sm{min-height:36px;padding:5px 10px;font-size:12px;border-radius:10px}
.btn-pri{background:var(--primary);color:#fff}.btn-green{background:var(--green);color:#fff}.btn-purple{background:var(--purple);color:#fff}
.btn-sec{background:var(--surface-subtle);color:var(--text);border:1.5px solid var(--border)}
.empty-box{background:var(--surface);border:1px dashed var(--border);border-radius:var(--radius);padding:24px 16px;text-align:center;color:var(--muted)}
.modal-backdrop{position:fixed;inset:0;background:rgba(2,8,20,.65);backdrop-filter:blur(3px);display:flex;align-items:center;justify-content:center;padding:14px;z-index:90}
.modal-card{width:100%;max-width:540px;max-height:88dvh;overflow-y:auto;background:var(--surface);border:1px solid var(--border);border-radius:18px;padding:18px;box-shadow:0 20px 50px rgba(0,0,0,.35)}
.toast{position:fixed;left:50%;bottom:20px;transform:translateX(-50%);background:var(--navy);color:#fff;padding:10px 16px;border-radius:999px;font-size:13px;font-weight:700;border:1px solid rgba(56,189,248,.4);box-shadow:0 10px 25px rgba(0,0,0,.3);z-index:120;max-width:90vw;text-align:center}
</style>
</head>
<body>
<div class="app-shell">
  <header class="topbar">
    <div class="brand-row">
      <div class="md-badge">MD</div>
      <div style="min-width:0">
        <div class="brand-title">REFACCIONES MD · Catálogo de Clientes</div>
        <div class="brand-sub">${esc(actText)} · Consulta y Armado de Pedido</div>
      </div>
    </div>
    <div class="topbar-actions">
      <button type="button" id="themeBtn" class="icon-btn" onclick="toggleTheme()" title="Tema claro/oscuro">${darkNow ? '☀️' : '🌙'}</button>
    </div>
  </header>
  <main class="main-body">
    <div class="split-50" style="margin-top:4px">
      <div>
        <div class="card cyan">
          <div class="sec-head"><h2 class="sec-title">Catálogo Público (Sin Precios / Stock)</h2><span class="badge b-info">${rows.length} artículos</span></div>
          <p style="font-size:12px;color:var(--muted);margin:0 0 8px 0">Busca tus códigos, súmalos a tu listado y comparte tu pedido en Imagen HD, PDF, Excel o WhatsApp.</p>
          <div class="row-gap">
            <input id="q" class="inp" type="search" placeholder="Buscar código o descripción..." oninput="renderSearch()" />
            <button type="button" class="btn btn-sec btn-sm" style="flex:0 0 auto;min-height:42px" onclick="document.getElementById('q').value='';renderSearch()" title="Limpiar">✕</button>
          </div>
        </div>
        <div id="resultsArea"><div class="empty-box"><b>Escribe un código o nombre de refacción</b><div style="font-size:12px;margin-top:4px">1–10 pzas: Disponibilidad limitada (1 resaltada en naranja) · &gt;10: Disponible</div></div></div>
      </div>
      <div class="card green">
        <div class="sec-head"><h2 class="sec-title">Listado de Piezas (<span id="cartCount">0</span>)</h2><button type="button" class="btn btn-sec btn-sm" onclick="clearCart()">Limpiar</button></div>
        <div id="cartItemsArea"><div style="font-size:12.5px;color:var(--muted);margin-bottom:8px">Aún no has agregado piezas.</div></div>
        <div class="grid-2" style="margin-bottom:8px">
          <input id="cliName" class="inp" placeholder="Tu Nombre" oninput="refreshOrderPreview()" />
          <input id="cliPhone" class="inp" placeholder="Teléfono" oninput="refreshOrderPreview()" />
        </div>
        <textarea id="cliComments" class="txa" placeholder="Comentarios opcionales..." oninput="refreshOrderPreview()" style="min-height:56px;margin-bottom:8px"></textarea>
        <textarea id="orderPreview" class="txa mono" readonly style="min-height:105px;margin-bottom:8px"></textarea>
        <button type="button" class="btn btn-green" style="width:100%" onclick="openShareModal()">📤 Compartir Pedido</button>
      </div>
    </div>
  </main>
</div>
<div id="modalRoot" class="modal-backdrop hidden" onclick="if(event.target===this)closeShareModal()"><div id="modalBody" class="modal-card"></div></div>
<div id="toastEl" class="toast hidden"></div>
<script>
const EX=${JSON.stringify(rows).replace(/</g, '\\u003c')};
const ACT_TEXT=${JSON.stringify(actText).replace(/</g, '\\u003c')};
const CART=new Map();
let SHARE_STATE=null;
function norm(s){return String(s||'').toLowerCase().normalize('NFD').replace(/[\\u0300-\\u036f]/g,'').trim();}
const EX_HAY=EX.map(function(x){return norm(x[0]+' '+x[1]);});
function esc(s){return String(s||'').replace(/[&<>"']/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]||c;});}
function toast(msg){const el=document.getElementById('toastEl');el.textContent=msg;el.classList.remove('hidden');clearTimeout(window._tId);window._tId=setTimeout(function(){el.classList.add('hidden');},2800);}
function toggleTheme(){
  const cur=document.documentElement.getAttribute('data-theme')==='dark'?'light':'dark';
  document.documentElement.setAttribute('data-theme',cur);
  document.getElementById('themeBtn').textContent=cur==='dark'?'☀️':'🌙';
}
function tierInfo(t){
  if(t===0)return{card:'red',sub:'',badge:'b-err',label:'NO DISP.',status:'No disponible por el momento',doc:'NO DISPONIBLE'};
  if(t===1)return{card:'orange',sub:'orange',badge:'b-orange',label:'DISP. LIMITADA',status:'Disponibilidad limitada',doc:'DISP. LIMITADA'};
  if(t===2)return{card:'amber',sub:'',badge:'b-warn',label:'DISP. LIMITADA',status:'Disponibilidad limitada',doc:'DISP. LIMITADA'};
  return{card:'green',sub:'',badge:'b-ok',label:'DISPONIBLE',status:'Disponible',doc:'DISPONIBLE'};
}
function renderSearch(){
  const q=norm(document.getElementById('q').value);
  const out=document.getElementById('resultsArea');
  if(!q){out.innerHTML='<div class="empty-box"><b>Escribe un código o nombre de refacción</b><div style="font-size:12px;margin-top:4px">1–10 pzas: Disponibilidad limitada (1 resaltada en naranja) · &gt;10: Disponible</div></div>';return;}
  const hits=[];
  for(var i=0;i<EX.length;i++){
    if(EX_HAY[i].indexOf(q)>=0){hits.push(EX[i]);if(hits.length>=30)break;}
  }
  if(!hits.length){out.innerHTML='<div class="empty-box">Sin coincidencias para "'+esc(document.getElementById('q').value)+'"</div>';return;}
  out.innerHTML=hits.map(function(x){
    const ti=tierInfo(x[2]);
    return '<div class="card '+ti.card+'"><div style="display:flex;justify-content:space-between;align-items:center;gap:8px"><div><span class="mono" style="font-weight:800;color:var(--primary)">'+esc(x[0])+'</span> <span class="badge '+ti.badge+'">'+ti.label+'</span><div style="font-weight:700;margin-top:3px">'+esc(x[1])+'</div></div><button type="button" class="btn btn-pri btn-sm" data-code="'+esc(x[0])+'" onclick="addToCart(this.dataset.code)">+ Sumar</button></div></div>';
  }).join('');
}
function addToCart(code){
  const item=EX.find(function(x){return x[0]===code;});
  if(!item)return;
  const cur=CART.get(code);
  CART.set(code,{code:item[0],desc:item[1],tier:item[2],qty:(cur?cur.qty:0)+1});
  toast('Agregado: '+item[0]);
  renderCart();
}
function updCart(code,d){
  const cur=CART.get(code);if(!cur)return;
  if(cur.qty+d<=0)CART.delete(code);else cur.qty+=d;
  renderCart();
}
function clearCart(){CART.clear();renderCart();}
function buildOrderText(){
  const items=Array.from(CART.values());
  const nm=(document.getElementById('cliName').value||'').trim();
  const ph=(document.getElementById('cliPhone').value||'').trim();
  const cm=(document.getElementById('cliComments').value||'').trim();
  const lines=['*Solicitud de Refacciones - Refacciones MD*','Fecha y hora de solicitud: '+new Date().toLocaleString('es-MX')];
  if(nm)lines.push('Nombre: '+nm);
  if(ph)lines.push('Contacto: '+ph);
  lines.push('');
  if(items.length){
    items.forEach(function(x,i){const ti=tierInfo(x.tier);lines.push((i+1)+'. Código: *'+x.code+'* · '+x.desc+' | Cant: *'+x.qty+'* | '+ti.status);});
  }else{lines.push('(Sin piezas agregadas)');}
  if(cm){lines.push('');lines.push('Comentarios: '+cm);}
  lines.push('');lines.push(ACT_TEXT);
  return lines.join('\\n');
}
function refreshOrderPreview(){document.getElementById('orderPreview').value=buildOrderText();}
function renderCart(){
  const items=Array.from(CART.values());
  document.getElementById('cartCount').textContent=String(items.length);
  const box=document.getElementById('cartItemsArea');
  if(!items.length){box.innerHTML='<div style="font-size:12.5px;color:var(--muted);margin-bottom:8px">Aún no has agregado piezas.</div>';}
  else{
    box.innerHTML=items.map(function(c){
      const ti=tierInfo(c.tier);
      return '<div class="subcard '+ti.sub+'" style="display:flex;justify-content:space-between;align-items:center;gap:8px"><div><b class="mono">'+esc(c.code)+'</b> · '+esc(c.desc)+'<div style="font-size:11.5px;color:var(--muted)">'+ti.status+'</div></div><div style="display:flex;align-items:center;gap:4px"><button type="button" class="btn btn-sec btn-sm" data-code="'+esc(c.code)+'" onclick="updCart(this.dataset.code,-1)">-</button><b style="padding:0 6px">'+c.qty+'</b><button type="button" class="btn btn-sec btn-sm" data-code="'+esc(c.code)+'" onclick="updCart(this.dataset.code,1)">+</button></div></div>';
    }).join('');
  }
  refreshOrderPreview();
}
renderCart();

function sanitizeFile(b){return String(b||'PED_GENERAL').normalize('NFD').replace(/[\\u0300-\\u036f]/g,'').replace(/[^A-Za-z0-9_\\-]+/g,'_').replace(/^_+|_+$/g,'').slice(0,120)||'PED_GENERAL';}
function shortDateEs(){const M=['ENE','FEB','MAR','ABR','MAY','JUN','JUL','AGO','SEP','OCT','NOV','DIC'],d=new Date();return String(d.getDate()).padStart(2,'0')+M[d.getMonth()]+String(d.getFullYear()).slice(-2);}
function rrect(ctx,x,y,w,h,r){
  const a=Array.isArray(r)?r:[r,r,r,r];
  ctx.beginPath();ctx.moveTo(x+a[0],y);ctx.lineTo(x+w-a[1],y);ctx.quadraticCurveTo(x+w,y,x+w,y+a[1]);
  ctx.lineTo(x+w,y+h-a[2]);ctx.quadraticCurveTo(x+w,y+h,x+w-a[2],y+h);ctx.lineTo(x+a[3],y+h);
  ctx.quadraticCurveTo(x,y+h,x,y+h-a[3]);ctx.lineTo(x,y+a[0]);ctx.quadraticCurveTo(x,y,x+a[0],y);ctx.closePath();
}
function wrapTxt(ctx,txt,mw){
  const out=[];String(txt||'').split(/\\r?\\n/).forEach(function(p){
    const words=p.trim().split(/\\s+/).filter(Boolean);if(!words.length){out.push('');return;}
    let cur='';words.forEach(function(w){const cand=cur?cur+' '+w:w;if(ctx.measureText(cand).width<=mw)cur=cand;else{if(cur)out.push(cur);cur=w;}});
    if(cur)out.push(cur);
  });return out.length?out:[''];
}
function renderHdPng(doc){
  const W=1000,SC=2,OP=28,CX=OP,CW=W-OP*2,IP=28,IX=CX+IP,IW=CW-IP*2;
  const mc=document.createElement('canvas');mc.width=W;mc.height=100;const mctx=mc.getContext('2d');
  const FH='"Barlow Semi Condensed","Segoe UI",Arial,sans-serif',FB='"Barlow","Segoe UI",Arial,sans-serif',FM='ui-monospace,SFMono-Regular,Menlo,Consolas,monospace';
  const cols=[{h:'#',a:'center',w:8},{h:'Código',a:'left',w:20,m:1},{h:'Descripción',a:'left',w:42},{h:'Cant.',a:'center',w:10},{h:'Estatus',a:'center',w:20}];
  const tw=cols.reduce(function(s,c){return s+c.w;},0);
  const cws=cols.map(function(c){return (c.w/tw)*IW;});
  const rowLayouts=doc.rows.map(function(row){
    let ml=1;const wc=cols.map(function(c,ci){mctx.font=c.m?'700 13px '+FM:'600 13.5px '+FB;const ls=wrapTxt(mctx,row[ci],Math.max(24,cws[ci]-18));if(ls.length>ml)ml=ls.length;return ls;});
    return{wc:wc,h:Math.max(38,ml*18+18)};
  });
  const metaPairs=[];for(let i=0;i<doc.meta.length;i+=2)metaPairs.push([doc.meta[i],doc.meta[i+1]||null]);
  const metaCW=(IW-44)/2;
  const metaPH=metaPairs.map(function(p){mctx.font='700 14px '+FB;const la=wrapTxt(mctx,p[0].v,metaCW),lb=p[1]?wrapTxt(mctx,p[1].v,metaCW):[];return 20+Math.max(la.length,lb.length)*19;});
  const metaH=metaPairs.length?24+metaPH.reduce(function(s,h){return s+h;},0)+(metaPairs.length-1)*10:0;
  const headerH=104,kpiH=76,tblH=38+rowLayouts.reduce(function(s,r){return s+r.h;},0);
  mctx.font='600 12.5px '+FB;const noteLs=wrapTxt(mctx,doc.note,IW-28),noteH=noteLs.length*18+20;
  const cardH=headerH+20+(metaH?metaH+14:0)+kpiH+14+tblH+14+noteH+12+54;
  const totalH=OP*2+cardH;
  const cv=document.createElement('canvas');cv.width=W*SC;cv.height=totalH*SC;const ctx=cv.getContext('2d');ctx.scale(SC,SC);
  ctx.fillStyle='#EEF2F7';ctx.fillRect(0,0,W,totalH);
  ctx.save();ctx.shadowColor='rgba(9,30,58,0.12)';ctx.shadowBlur=22;ctx.shadowOffsetY=8;rrect(ctx,CX,OP,CW,cardH,20);ctx.fillStyle='#FFFFFF';ctx.fill();ctx.restore();
  rrect(ctx,CX,OP,CW,cardH,20);ctx.strokeStyle='#CBD5E1';ctx.lineWidth=1.5;ctx.stroke();
  rrect(ctx,CX,OP,CW,headerH,[20,20,0,0]);ctx.fillStyle='#091E3A';ctx.fill();
  const bx=IX,by=OP+22,g=ctx.createLinearGradient(bx,by,bx+54,by+54);g.addColorStop(0,'#0B5ED7');g.addColorStop(1,'#00B4D8');
  rrect(ctx,bx,by,54,54,13);ctx.fillStyle=g;ctx.fill();
  ctx.fillStyle='#FFFFFF';ctx.font='800 24px '+FH;ctx.textAlign='center';ctx.textBaseline='middle';ctx.fillText('MD',bx+27,by+28);
  ctx.textAlign='left';ctx.textBaseline='alphabetic';
  ctx.fillStyle='#38BDF8';ctx.font='800 12px '+FB;ctx.fillText('REFACCIONES MD  ·  CATÁLOGO DE CLIENTES',bx+70,OP+34);
  ctx.fillStyle='#FFFFFF';ctx.font='800 26px '+FH;ctx.fillText(doc.title,bx+70,OP+62);
  ctx.fillStyle='#CBD5E1';ctx.font='500 14px '+FB;ctx.fillText(doc.subtitle,bx+70,OP+84);
  ctx.font='800 12.5px '+FB;const pw=Math.min(200,ctx.measureText(doc.badge).width+26),px=CX+CW-IP-pw,py=OP+24;
  rrect(ctx,px,py,pw,30,15);ctx.fillStyle='rgba(56,189,248,0.2)';ctx.fill();ctx.strokeStyle='rgba(56,189,248,0.55)';ctx.lineWidth=1;ctx.stroke();
  ctx.fillStyle='#7DD3FC';ctx.textAlign='center';ctx.textBaseline='middle';ctx.fillText(doc.badge,px+pw/2,py+15.5);ctx.textBaseline='alphabetic';
  let y=OP+headerH+20;
  if(metaH){
    rrect(ctx,IX,y,IW,metaH,12);ctx.fillStyle='#F6F8FB';ctx.fill();ctx.strokeStyle='#D8E2EE';ctx.stroke();
    rrect(ctx,IX,y,6,metaH,[12,0,0,12]);ctx.fillStyle='#0B5ED7';ctx.fill();
    let my=y+14;
    metaPairs.forEach(function(p,idx){
      const dm=function(it,ix){ctx.textAlign='left';ctx.fillStyle='#5A6E89';ctx.font='800 10.5px '+FB;ctx.fillText(it.l.toUpperCase(),ix,my+10);ctx.fillStyle='#10223B';ctx.font='700 14px '+FB;wrapTxt(ctx,it.v,metaCW).forEach(function(vl,li){ctx.fillText(vl,ix,my+27+li*19);});};
      dm(p[0],IX+18);if(p[1])dm(p[1],IX+26+metaCW);my+=metaPH[idx]+10;
    });
    y+=metaH+14;
  }
  const kw=(IW-12)/2;
  doc.kpis.forEach(function(k,i){
    const kx=IX+i*(kw+12);rrect(ctx,kx,y,kw,kpiH,12);ctx.fillStyle='#FFFFFF';ctx.fill();ctx.strokeStyle='#D8E2EE';ctx.lineWidth=1.2;ctx.stroke();
    rrect(ctx,kx,y,kw,5,[12,12,0,0]);ctx.fillStyle=k.c;ctx.fill();
    ctx.textAlign='center';ctx.fillStyle=k.c;ctx.font='800 22px '+FH;ctx.fillText(k.v,kx+kw/2,y+40);
    ctx.fillStyle='#5A6E89';ctx.font='700 11.5px '+FB;ctx.fillText(k.l.toUpperCase(),kx+kw/2,y+60);
  });
  y+=kpiH+14;
  rrect(ctx,IX,y,IW,38,[10,10,0,0]);ctx.fillStyle='#091E3A';ctx.fill();
  let cx=IX;ctx.fillStyle='#FFFFFF';ctx.font='800 12px '+FB;ctx.textBaseline='middle';
  cols.forEach(function(c,ci){const cw=cws[ci];ctx.textAlign=c.a;const tx=c.a==='right'?cx+cw-10:c.a==='center'?cx+cw/2:cx+10;ctx.fillText(c.h.toUpperCase(),tx,y+20);cx+=cw;});
  ctx.textBaseline='alphabetic';y+=38;
  rowLayouts.forEach(function(rl,ri){
    ctx.fillStyle=ri%2===0?'#FFFFFF':'#F8FAFC';ctx.fillRect(IX,y,IW,rl.h);
    ctx.strokeStyle='#E2E8F0';ctx.lineWidth=1;ctx.strokeRect(IX,y,IW,rl.h);
    let rx=IX;
    cols.forEach(function(c,ci){
      const cw=cws[ci],ls=rl.wc[ci],raw=String(doc.rows[ri][ci]||'');
      let col='#10223B';
      if(/disponible/i.test(raw)&&!/no disponible/i.test(raw))col='#15803D';
      else if(/limitada/i.test(raw))col='#C2410C';
      else if(/no disp/i.test(raw))col='#DC2626';
      else if(c.m)col='#0847A6';
      ctx.fillStyle=col;ctx.font=c.m?'700 13px '+FM:'600 13.5px '+FB;ctx.textAlign=c.a;
      const tx=c.a==='right'?rx+cw-10:c.a==='center'?rx+cw/2:rx+10,sy=y+(rl.h-(ls.length-1)*18)/2+4;
      ls.forEach(function(ln,li){ctx.fillText(ln,tx,sy+li*18);});rx+=cw;
    });
    y+=rl.h;
  });
  y+=14;
  rrect(ctx,IX,y,IW,noteH,10);ctx.fillStyle='#FEF3C7';ctx.fill();ctx.strokeStyle='#FCD34D';ctx.stroke();
  ctx.textAlign='left';ctx.fillStyle='#92400E';ctx.font='600 12.5px '+FB;
  noteLs.forEach(function(nl,li){ctx.fillText(nl,IX+14,y+21+li*18);});
  y+=noteH+12;
  ctx.strokeStyle='#D8E2EE';ctx.beginPath();ctx.moveTo(IX,y+4);ctx.lineTo(IX+IW,y+4);ctx.stroke();
  ctx.fillStyle='#5A6E89';ctx.font='600 11.5px '+FB;ctx.textAlign='left';ctx.fillText('Generado: '+doc.stamp,IX,y+25);
  ctx.textAlign='right';ctx.font='700 11.5px '+FB;ctx.fillText('Refacciones MD · Catálogo Público',IX+IW,y+25);
  return cv.toDataURL('image/png',1.0);
}

function pdfCleanStr(s){
  return String(s||'').replace(/[—–]/g,'-').replace(/[·•]/g,'-').replace(/[^\\x20-\\xFF]/g,'').replace(/\\\\/g,'\\\\\\\\').replace(/\\(/g,'\\\\(').replace(/\\)/g,'\\\\)');
}
function pdfSplit(s,maxCh){
  const words=String(s||'').split(/\\s+/).filter(Boolean);if(!words.length)return[''];
  const ls=[];let cur='';
  words.forEach(function(w){const c=cur?cur+' '+w:w;if(c.length<=maxCh)cur=c;else{if(cur)ls.push(cur);while(w.length>maxCh){ls.push(w.slice(0,maxCh));w=w.slice(maxCh);}cur=w;}});
  if(cur)ls.push(cur);return ls;
}
function buildPdfBlob(doc){
  const PW=612,PH=792,M=38,CW=PW-M*2;
  const pages=[];let curOps=[];
  function pushPage(){curOps=[];pages.push(curOps);}
  function rectFill(x,yTop,w,h,r,g,b){curOps.push((r/255).toFixed(3)+' '+(g/255).toFixed(3)+' '+(b/255).toFixed(3)+' rg '+x.toFixed(1)+' '+(PH-yTop-h).toFixed(1)+' '+w.toFixed(1)+' '+h.toFixed(1)+' re f');}
  function rectStroke(x,yTop,w,h,r,g,b){curOps.push((r/255).toFixed(3)+' '+(g/255).toFixed(3)+' '+(b/255).toFixed(3)+' RG 0.6 w '+x.toFixed(1)+' '+(PH-yTop-h).toFixed(1)+' '+w.toFixed(1)+' '+h.toFixed(1)+' re S');}
  function drawText(x,yTop,txt,font,sz,r,g,b){
    curOps.push('BT /'+font+' '+sz+' Tf '+(r/255).toFixed(3)+' '+(g/255).toFixed(3)+' '+(b/255).toFixed(3)+' rg '+x.toFixed(1)+' '+(PH-yTop).toFixed(1)+' Td ('+pdfCleanStr(txt)+') Tj ET');
  }
  pushPage();
  rectFill(M,M,CW,64,9,30,58);
  rectFill(M+12,M+12,36,36,11,94,215);
  drawText(M+21,M+35,'MD','F2',14,255,255,255);
  drawText(M+58,M+22,'REFACCIONES MD  -  CATALOGO DE CLIENTES','F2',8,56,189,248);
  drawText(M+58,M+39,doc.title,'F2',14,255,255,255);
  drawText(M+58,M+53,doc.subtitle+'  |  '+doc.badge,'F1',9,203,213,225);
  let y=M+76;
  rectFill(M,y,CW,46,246,248,251);rectStroke(M,y,CW,46,216,226,238);rectFill(M,y,4,46,11,94,215);
  doc.meta.slice(0,3).forEach(function(m,i){
    const mx=M+12+(i%2)*(CW/2),my=y+(i>=2?34:16);
    drawText(mx,my,m.l.toUpperCase()+': '+m.v.slice(0,42),'F2',8.5,16,34,59);
  });
  y+=58;
  const kw=(CW-10)/2;
  doc.kpis.forEach(function(k,i){
    const kx=M+i*(kw+10);rectFill(kx,y,kw,42,255,255,255);rectStroke(kx,y,kw,42,216,226,238);rectFill(kx,y,kw,4,11,94,215);
    drawText(kx+14,y+22,k.v,'F2',14,11,94,215);drawText(kx+14,y+35,k.l.toUpperCase(),'F2',7.5,90,110,137);
  });
  y+=54;
  const colW=[34,98,232,48,124],colX=[M,M+34,M+132,M+364,M+412],colH=['#','CODIGO','DESCRIPCION','CANT.','ESTATUS'];
  function drawTblHead(){
    rectFill(M,y,CW,22,9,30,58);
    colH.forEach(function(h,ci){drawText(colX[ci]+6,y+15,h,'F2',8,255,255,255);});
    y+=22;
  }
  drawTblHead();
  doc.rows.forEach(function(row,ri){
    const descLs=pdfSplit(row[2],40);
    const rh=Math.max(20,descLs.length*11+8);
    if(y+rh>PH-55){pushPage();y=M;drawTblHead();}
    if(ri%2===1)rectFill(M,y,CW,rh,248,250,252);
    rectStroke(M,y,CW,rh,226,232,240);
    drawText(colX[0]+8,y+14,row[0],'F1',8.5,16,34,59);
    drawText(colX[1]+6,y+14,row[1],'F3',8.5,8,71,166);
    descLs.forEach(function(dl,li){drawText(colX[2]+6,y+13+li*11,dl,'F1',8.5,16,34,59);});
    drawText(colX[3]+12,y+14,row[3],'F2',8.5,16,34,59);
    const st=String(row[4]||'');
    const cr=/no disp/i.test(st)?[220,38,38]:/limitada/i.test(st)?[194,65,12]:[21,128,61];
    drawText(colX[4]+6,y+14,st,'F2',8,cr[0],cr[1],cr[2]);
    y+=rh;
  });
  y+=12;
  if(y+26>PH-48){pushPage();y=M;}
  rectFill(M,y,CW,24,254,243,199);rectStroke(M,y,CW,24,252,211,77);
  drawText(M+10,y+15,doc.note,'F1',8,146,64,14);
  const totalP=pages.length;
  const pageStreams=pages.map(function(ops,pi){
    const fOps=ops.slice();
    fOps.push('0.847 0.886 0.933 RG 0.6 w '+M+' 34 m '+(PW-M)+' 34 l S');
    fOps.push('BT /F1 7.5 Tf 0.35 0.43 0.53 rg '+M+' 22 Td ('+pdfCleanStr('Generado: '+doc.stamp+'  -  Refacciones MD  -  Pagina '+(pi+1)+' de '+totalP)+') Tj ET');
    return fOps.join('\\n');
  });
  const objs=[];
  objs.push('<< /Type /Catalog /Pages 2 0 R >>');
  const pageObjIds=pageStreams.map(function(_,i){return 6+i*2;});
  objs.push('<< /Type /Pages /Kids ['+pageObjIds.map(function(id){return id+' 0 R';}).join(' ')+'] /Count '+totalP+' >>');
  objs.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>');
  objs.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>');
  objs.push('<< /Type /Font /Subtype /Type1 /BaseFont /Courier-Bold /Encoding /WinAnsiEncoding >>');
  pageStreams.forEach(function(st,i){
    const cId=7+i*2;
    objs.push('<< /Type /Page /Parent 2 0 R /MediaBox [0 0 '+PW+' '+PH+'] /Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 5 0 R >> >> /Contents '+cId+' 0 R >>');
    objs.push('<< /Length '+st.length+' >>\\nstream\\n'+st+'\\nendstream');
  });
  let pdf='%PDF-1.4\\n';const offs=[0];
  objs.forEach(function(o,idx){offs.push(pdf.length);pdf+=(idx+1)+' 0 obj\\n'+o+'\\nendobj\\n';});
  const xrefPos=pdf.length;
  pdf+='xref\\n0 '+(objs.length+1)+'\\n0000000000 65535 f \\n';
  for(let i=1;i<=objs.length;i++){pdf+=String(offs[i]).padStart(10,'0')+' 00000 n \\n';}
  pdf+='trailer\\n<< /Size '+(objs.length+1)+' /Root 1 0 R >>\\nstartxref\\n'+xrefPos+'\\n%%EOF';
  const bytes=new Uint8Array(pdf.length);for(let i=0;i<pdf.length;i++)bytes[i]=pdf.charCodeAt(i)&0xFF;
  return new Blob([bytes],{type:'application/pdf'});
}

function buildXlsxBlob(sheetName,aoa){
  const enc=new TextEncoder();
  const xe=function(s){return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');};
  const cl=function(n){let s='';while(n>=0){s=String.fromCharCode(65+(n%26))+s;n=Math.floor(n/26)-1;}return s;};
  const rowsXml=aoa.map(function(row,ri){
    return '<row r="'+(ri+1)+'">'+row.map(function(v,ci){
      const ref=cl(ci)+(ri+1);
      if(typeof v==='number'&&Number.isFinite(v))return '<c r="'+ref+'"><v>'+v+'</v></c>';
      return '<c r="'+ref+'" t="inlineStr"><is><t xml:space="preserve">'+xe(v)+'</t></is></c>';
    }).join('')+'</row>';
  }).join('');
  const sn=xe(String(sheetName||'Pedido').replace(/[\\\\\\/?*\\[\\]:]/g,'_').slice(0,31)||'Pedido');
  const files=[
    ['[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'],
    ['_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ['xl/workbook.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="'+sn+'" sheetId="1" r:id="rId1"/></sheets></workbook>'],
    ['xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'],
    ['xl/worksheets/sheet1.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+rowsXml+'</sheetData></worksheet>']
  ];
  const ct=new Uint32Array(256);for(let i=0;i<256;i++){let c=i;for(let k=0;k<8;k++)c=(c&1)?(0xEDB88320^(c>>>1)):(c>>>1);ct[i]=c>>>0;}
  const crc32=function(u){let c=0xFFFFFFFF;for(let i=0;i<u.length;i++)c=ct[(c^u[i])&0xFF]^(c>>>8);return(c^0xFFFFFFFF)>>>0;};
  const locs=[],cens=[];let off=0;
  files.forEach(function(f){
    const nb=enc.encode(f[0]),db=enc.encode(f[1]),crc=crc32(db);
    const lh=new Uint8Array(30+nb.length),lv=new DataView(lh.buffer);
    lv.setUint32(0,0x04034b50,true);lv.setUint16(4,20,true);lv.setUint16(6,0x0800,true);
    lv.setUint32(14,crc,true);lv.setUint32(18,db.length,true);lv.setUint32(22,db.length,true);lv.setUint16(26,nb.length,true);lh.set(nb,30);
    locs.push(lh,db);
    const ch=new Uint8Array(46+nb.length),cv=new DataView(ch.buffer);
    cv.setUint32(0,0x02014b50,true);cv.setUint16(4,20,true);cv.setUint16(6,20,true);cv.setUint16(8,0x0800,true);
    cv.setUint32(16,crc,true);cv.setUint32(20,db.length,true);cv.setUint32(24,db.length,true);cv.setUint16(28,nb.length,true);cv.setUint32(42,off,true);ch.set(nb,46);
    cens.push(ch);off+=lh.length+db.length;
  });
  const cdSz=cens.reduce(function(s,a){return s+a.length;},0);
  const eocd=new Uint8Array(22),ev=new DataView(eocd.buffer);
  ev.setUint32(0,0x06054b50,true);ev.setUint16(8,files.length,true);ev.setUint16(10,files.length,true);ev.setUint32(12,cdSz,true);ev.setUint32(16,off,true);
  const out=new Uint8Array(off+cdSz+22);let p=0;
  locs.concat(cens,[eocd]).forEach(function(part){out.set(part,p);p+=part.length;});
  return new Blob([out],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}

async function shareFileOrDownload(file,title){
  if(navigator.share&&(!navigator.canShare||navigator.canShare({files:[file]}))){
    try{await navigator.share({title:title,files:[file]});return;}catch(e){if(e&&e.name==='AbortError')return;}
  }
  const u=URL.createObjectURL(file),a=document.createElement('a');a.href=u;a.download=file.name;a.style.display='none';document.body.appendChild(a);a.click();a.remove();
  setTimeout(function(){URL.revokeObjectURL(u);},60000);
  toast(file.name+' descargado — listo para enviar');
}
function openShareModal(){
  if(!CART.size)return toast('Agrega al menos una pieza');
  const items=Array.from(CART.values());
  const nm=(document.getElementById('cliName').value||'').trim()||'No especificado';
  const ph=(document.getElementById('cliPhone').value||'').trim()||'No especificado';
  const cm=(document.getElementById('cliComments').value||'').trim();
  const totalPzas=items.reduce(function(s,x){return s+x.qty;},0);
  const acctTok=sanitizeFile(nm==='No especificado'?(ph==='No especificado'?'GENERAL':ph):nm).toUpperCase().slice(0,36)||'GENERAL';
  const base='PED_'+acctTok+'_'+shortDateEs()+'_MD_CLIENTE';
  const stamp=new Date().toLocaleString('es-MX');
  const doc={
    title:'Solicitud de Refacciones',
    subtitle:'Pedido Levantado desde Catálogo de Clientes',
    badge:items.length+' PARTIDAS',
    stamp:stamp,
    text:buildOrderText(),
    meta:[{l:'Cliente / Solicitante',v:nm},{l:'Teléfono de Contacto',v:ph}].concat(cm?[{l:'Comentarios',v:cm}]:[]),
    kpis:[{l:'Códigos',v:String(items.length),c:'#0B5ED7'},{l:'Total Piezas',v:String(totalPzas),c:'#0096C7'}],
    rows:items.map(function(x,i){return [String(i+1),x.code,x.desc,String(x.qty),tierInfo(x.tier).doc];}),
    note:'Actualización de inventario: '+ACT_TEXT+'. Existencias sujetas a confirmación.'
  };
  closeShareModal();
  const pngUrl=renderHdPng(doc);
  const pdfBlob=buildPdfBlob(doc),pdfUrl=URL.createObjectURL(pdfBlob);
  const aoa=[['SOLICITUD DE REFACCIONES · REFACCIONES MD'],['Fecha y hora',stamp],['Cliente / Solicitante',nm],['Teléfono',ph]].concat(cm?[['Comentarios',cm]]:[]).concat([[],['#','Código','Descripción','Cant.','Estatus']],items.map(function(x,i){return [i+1,x.code,x.desc,x.qty,tierInfo(x.tier).doc];}));
  const xlsxBlob=buildXlsxBlob('Pedido',aoa),xlsxUrl=URL.createObjectURL(xlsxBlob);
  SHARE_STATE={doc:doc,pngUrl:pngUrl,pngName:base+'.png',pdfBlob:pdfBlob,pdfUrl:pdfUrl,pdfName:base+'.pdf',xlsxBlob:xlsxBlob,xlsxUrl:xlsxUrl,xlsxName:base+'.xlsx'};
  document.getElementById('modalBody').innerHTML=
    '<div class="sec-head"><div><h3 class="sec-title">📤 Compartir Documento</h3><div style="font-size:11.5px;color:var(--muted)">PDF multipágina, Excel (.xlsx) e Imagen HD (2000px)</div></div><button type="button" class="btn btn-sec btn-sm" onclick="closeShareModal()">✕</button></div>'+
    '<div class="subcard" style="padding:8px;margin-bottom:10px;background:#EEF2F7"><img src="'+pngUrl+'" alt="Vista previa" style="width:100%;display:block;border-radius:10px;border:1px solid var(--border)"/></div>'+
    '<div class="grid-2" style="margin-bottom:8px"><button type="button" class="btn btn-pri" onclick="sharePdf()">📄 Enviar PDF</button><button type="button" class="btn btn-green" onclick="sharePng()">🖼️ Enviar Imagen HD</button></div>'+
    '<div class="grid-2" style="margin-bottom:8px"><a class="btn btn-sec btn-sm" download="'+esc(SHARE_STATE.pdfName)+'" href="'+pdfUrl+'">⬇️ Descargar PDF</a><a class="btn btn-sec btn-sm" download="'+esc(SHARE_STATE.pngName)+'" href="'+pngUrl+'">⬇️ Descargar Imagen</a></div>'+
    '<div class="grid-2" style="margin-bottom:8px"><button type="button" class="btn btn-purple" onclick="shareXlsx()">📊 Enviar Excel</button><a class="btn btn-sec btn-sm" style="min-height:44px" download="'+esc(SHARE_STATE.xlsxName)+'" href="'+xlsxUrl+'">⬇️ Descargar Excel</a></div>'+
    '<div class="grid-2"><button type="button" class="btn btn-sec btn-sm" onclick="shareTxt()">💬 Enviar Texto</button><button type="button" class="btn btn-sec btn-sm" onclick="copyTxt()">📋 Copiar Texto</button></div>';
  document.getElementById('modalRoot').classList.remove('hidden');
}
function closeShareModal(){
  document.getElementById('modalRoot').classList.add('hidden');
  if(SHARE_STATE){try{URL.revokeObjectURL(SHARE_STATE.pdfUrl);}catch(_){}try{URL.revokeObjectURL(SHARE_STATE.xlsxUrl);}catch(_){}}
  SHARE_STATE=null;
}
async function sharePdf(){if(SHARE_STATE)await shareFileOrDownload(new File([SHARE_STATE.pdfBlob],SHARE_STATE.pdfName,{type:'application/pdf'}),SHARE_STATE.doc.title);}
async function sharePng(){if(!SHARE_STATE)return;const r=await fetch(SHARE_STATE.pngUrl);const b=await r.blob();await shareFileOrDownload(new File([b],SHARE_STATE.pngName,{type:'image/png'}),SHARE_STATE.doc.title);}
async function shareXlsx(){if(SHARE_STATE)await shareFileOrDownload(new File([SHARE_STATE.xlsxBlob],SHARE_STATE.xlsxName,{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),SHARE_STATE.doc.title);}
async function shareTxt(){
  if(!SHARE_STATE)return;const t=SHARE_STATE.doc.text;
  try{if(navigator.clipboard)await navigator.clipboard.writeText(t);}catch(_){}
  if(navigator.share){try{await navigator.share({title:SHARE_STATE.doc.title,text:t});return;}catch(e){if(e&&e.name==='AbortError')return;}}
  toast('Texto copiado al portapapeles (listo para WhatsApp/Correo)');
}
async function copyTxt(){
  if(!SHARE_STATE)return;const t=SHARE_STATE.doc.text;
  try{if(navigator.clipboard)await navigator.clipboard.writeText(t);}catch(_){const ta=document.createElement('textarea');ta.value=t;document.body.appendChild(ta);ta.select();document.execCommand('copy');ta.remove();}
  toast('Texto copiado al portapapeles');
}
<\/script>
</body>
</html>`;
    downloadBlob(html, 'text/html', `Catalogo_Publico_RefaccionesMD_${todayISO()}.html`);
  }

  /* ============================================================================
     2. COBRANZA (Filtro Documentos + Concentrado XLSX + Tabla para Correo)
  ============================================================================ */
  function renderCobranza() {
    const overdueBadgeCount = (State.mailLog || []).filter((e: any) => getMailLogFinanceSla(e).overdue).length;
    const alertsBadge = overdueBadgeCount
      ? ` <span style="display:inline-block;margin-left:4px;padding:1px 6px;border-radius:999px;font-size:10.5px;font-weight:800;line-height:1.25;background:${State.cobSub === 'ALERTAS' ? '#fff' : 'var(--red-bg)'};color:var(--red-text)">${overdueBadgeCount}</span>`
      : '';
    const controlOverdueCount = (State.asesorLedger || []).filter((r: AsesorLedgerRow) => computeAsesorPayMetrics(r).overdue).length;
    const controlBadge = controlOverdueCount
      ? ` <span style="display:inline-block;margin-left:4px;padding:1px 6px;border-radius:999px;font-size:10.5px;font-weight:800;line-height:1.25;background:${State.cobSub === 'CONTROL' ? '#fff' : 'var(--red-bg)'};color:var(--red-text)">${controlOverdueCount}</span>`
      : '';
    const header = `
      <div class="legend-banner mod-banner-cobranza"><div class="mod-banner-left">${modIconTile('cobranza')}<div><b>Última carga (Cobranza):</b> <span style="color:var(--muted)">${esc(State.meta.cobMeta || '')}</span></div></div><span class="badge b-purple">Cobranza</span></div>
      <div class="seg-tabs cob-subtabs">
        <button class="seg-tab ${State.cobSub === 'FILTRO' ? 'active' : ''}" onclick="State.cobSub='FILTRO';saveWorkspaceSnapshotNow();renderTabContent()">Documentos por Cobrar</button>
        <button class="seg-tab ${State.cobSub === 'CORREO' ? 'active' : ''}" onclick="State.cobSub='CORREO';saveWorkspaceSnapshotNow();renderTabContent()">Tabla para Correo</button>
        <button class="seg-tab ${State.cobSub === 'CONTROL' ? 'active' : ''}" onclick="State.cobSub='CONTROL';saveWorkspaceSnapshotNow();renderTabContent()">Control de Entregas${controlBadge}</button>
        <button class="seg-tab ${State.cobSub === 'ALERTAS' ? 'active' : ''}" onclick="State.cobSub='ALERTAS';saveWorkspaceSnapshotNow();renderTabContent()">Alertas Finanzas${alertsBadge}</button>
      </div>`;

    if (State.cobSub === 'CONTROL') {
      return header + renderAsesorControl();
    }

    if (State.cobSub === 'ALERTAS') {
      return header + `<div id="finAlertsArea">${renderFinanceAlertsPanelHtml()}</div>`;
    }

    if (State.cobSub === 'FILTRO') {
      syncDefaultDates(false);
      const periodBlock =
        State.cobPeriod === 'ALL'
          ? ''
          : State.cobPeriod === 'DAY'
            ? `
        <div class="cob-filter-grid" style="margin-bottom:8px">
          <div><label class="field-lbl">Inicio</label><input class="inp" type="date" value="${esc(State.cobStart)}" onchange="State.cobStart=this.value||todayISO()"/></div>
          <div><label class="field-lbl">Fin</label><input class="inp" type="date" value="${esc(State.cobEnd)}" onchange="State.cobEnd=this.value||todayISO()"/></div>
        </div>
        <button class="btn btn-sec btn-sm" style="width:100%;margin-bottom:6px" onclick="addCobDays()">+ Agregar Día / Rango (máx. 6)</button>
        <div class="chip-scroll">${State.cobDays.map((d: string) => `<button class="chip active" data-day="${esc(d)}" onclick="State.cobDays=State.cobDays.filter(x=>x!==this.dataset.day);renderTabContent()">${formatDMY(d)} ✕</button>`).join('')}</div>
      `
            : `<div style="margin-bottom:8px"><label class="field-lbl">Mes (YYYY-MM)</label><input class="inp" type="month" value="${esc(State.cobMonth)}" onchange="State.cobMonth=this.value||currentYM()"/></div>`;

      const res = State.cobRes;
      const selDocs = getSelectedCobDocs(State.receivables);
      const selInView = res && res.allFiltered.length ? getSelectedCobDocs(res.allFiltered).length : 0;
      const selSummary = selDocs.length ? buildCobGroupedSummary(selDocs) : null;
      const allSelected = !!(res && res.allFiltered.length && selInView === res.allFiltered.length);

      const selBarHtml =
        res && res.allFiltered.length
          ? `<div class="cob-sel-toolbar">
              <div><b>Selección de entregas:</b> <span style="color:var(--primary);font-weight:800">${selInView}</span> de ${res.allFiltered.length}${selDocs.length > selInView ? ` <span style="color:var(--muted)">(${selDocs.length} acum.)</span>` : ''}</div>
              <div style="display:flex;gap:6px;flex-wrap:wrap">
                <button type="button" class="btn btn-sec btn-sm" onclick="selectAllCobDocs(${!allSelected}, true)">${allSelected ? '☐ Quitar vista' : '☑ Seleccionar todo'}</button>
                ${selDocs.length ? `<button type="button" class="btn btn-sec btn-sm" onclick="selectAllCobDocs(false)">✕ Limpiar</button>` : ''}
              </div>
            </div>`
          : '';

      const selExportCardHtml =
        selSummary
          ? `<div class="card purple">
              <div class="sec-head" style="margin-bottom:4px">
                <div>
                  <h3 class="sec-title">EXPORTACIÓN SELECCIONADA</h3>
                  <div style="font-size:11.5px;color:var(--muted)">${selSummary.totalDocs} ${selSummary.totalDocs === 1 ? 'entrega' : 'entregas'} · ${selSummary.groups.length} ${selSummary.groups.length === 1 ? 'cliente' : 'clientes'}</div>
                </div>
                <span class="badge b-ok">Total: ${money(selSummary.totalAmount)}</span>
              </div>
              ${
                selSummary.totalDocs > 1
                  ? `<div class="cob-sel-preview">
                      ${selSummary.groups
                        .map(
                          (g: any) => `<div class="cob-sel-preview-row">
                            <div style="min-width:0"><span class="mono" style="font-weight:800;color:var(--primary)">${esc(g.code)}</span> · <span style="font-weight:600">${esc(g.name)}</span> <span style="color:var(--muted)">(${g.docs.length} ${g.docs.length === 1 ? 'doc' : 'docs'})</span></div>
                            <b class="num" style="white-space:nowrap">${money(g.total)}</b>
                          </div>`,
                        )
                        .join('')}
                    </div>`
                  : ''
              }
              <div class="grid-3">
                <button type="button" class="btn btn-sec btn-sm" onclick="exportCobSelectedXlsx()">⬇️ .xlsx</button>
                <button type="button" class="btn btn-pri btn-sm" onclick="openCobSelectedMailModal()">📊 Correo</button>
                <button type="button" class="btn btn-green btn-sm" onclick="shareCobSelected()">📤 Compartir</button>
              </div>
            </div>`
          : '';

      const resHtml = !res
        ? `${selExportCardHtml}<div class="empty-box">Configura tus filtros y pulsa <b>Aplicar Filtro y Generar</b>.</div>`
        : !res.allFiltered.length
          ? `${selExportCardHtml}<div class="empty-box"><div>${res.afterDocNum !== null ? `No hay entregas <b>ENTREFAC</b> posteriores a <b class="mono">${res.afterDocNum}</b> para tus clientes con ese filtro.` : 'No hay documentos para tus clientes con ese filtro.'}</div>${State.cobPeriod !== 'ALL' ? `<button type="button" class="btn btn-sec btn-sm" style="margin-top:8px" onclick="State.cobPeriod='ALL';runCobFilter()">Buscar en Todas las Fechas (TODO)</button>` : ''}</div>`
          : `
          ${res.afterDocNum !== null ? `<div style="display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;margin-bottom:8px;padding:7px 11px;border-radius:10px;background:rgba(56,189,248,.12);border:1px solid rgba(56,189,248,.35);font-size:12px"><span>🔎 Solo <b>ENTREFAC</b> posteriores a <b class="mono">${res.afterDocNum}</b></span>${res.maxFolio !== null ? `<span class="badge b-ok mono">Última: ${res.maxFolio}</span>` : ''}</div>` : ''}
          <div class="kpi-row">
            <div class="kpi-box"><div class="kpi-val">${res.grouped.length}</div><div class="kpi-lbl">Clientes</div></div>
            <div class="kpi-box" style="border-top-color:var(--cyan)"><div class="kpi-val">${res.allFiltered.length}</div><div class="kpi-lbl">Documentos</div></div>
            <div class="kpi-box" style="border-top-color:var(--green)"><div class="kpi-val" style="color:var(--primary)">${money(res.totalAmount)}</div><div class="kpi-lbl">Total</div></div>
          </div>
          <div class="grid-2" style="margin-bottom:8px">
            <button class="btn btn-sec btn-sm" onclick="exportCobConcentradoXlsx()">⬇️ Concentrado .xlsx</button>
            <button class="btn btn-pri btn-sm" onclick="addCobExtraSheet()">+ Hoja Nueva</button>
          </div>
          ${State.cobExtraSheets.length ? `<div class="chip-scroll">${State.cobExtraSheets.map((s: any, i: number) => `<button class="chip active" data-idx="${i}" onclick="State.cobExtraSheets.splice(Number(this.dataset.idx),1);renderTabContent()">${esc(s.tabName)} ✕</button>`).join('')}</div>` : ''}
          <div class="grid-2" style="margin-bottom:8px">
            <button class="btn btn-pri btn-sm" onclick="openCobMailTableModal(-1)">📊 Tabla p/ Correo</button>
            <button class="btn btn-green btn-sm" onclick="shareViaSystemMenu(State.cobRes.allWaText,'Documentos por cobrar',State.cobRes.allDoc)">📤 Compartir Listado</button>
          </div>
          <div class="subcard" style="padding:8px 10px;margin-bottom:8px">
            <div class="field-lbl" style="margin-bottom:5px">Ordenar resultado por</div>
            <div class="seg-tabs" style="margin:0">
              <button type="button" class="seg-tab ${(State.cobSort || 'ANTIGUEDAD') === 'ANTIGUEDAD' ? 'active' : ''}" onclick="State.cobSort='ANTIGUEDAD';runCobFilter()">Antigüedad</button>
              <button type="button" class="seg-tab ${State.cobSort === 'CLIENTE' ? 'active' : ''}" onclick="State.cobSort='CLIENTE';runCobFilter()">Por cliente</button>
              <button type="button" class="seg-tab ${State.cobSort === 'ALFABETICO' ? 'active' : ''}" onclick="State.cobSort='ALFABETICO';runCobFilter()">Alfabético</button>
            </div>
          </div>
          ${selBarHtml}
          ${selExportCardHtml}
          ${res.grouped
            .map((g: any, gi: number) => {
              const clientSelCount = g.docs.filter((d: any) => State.cobSelectedKeys.has(cobDocKey(d))).length;
              const cliBtnCls = clientSelCount === g.docs.length ? 'all' : clientSelCount > 0 ? 'part' : '';
              const cliBtnLabel =
                clientSelCount === g.docs.length
                  ? `✓ ${g.docs.length}/${g.docs.length}`
                  : clientSelCount > 0
                    ? `☑ ${clientSelCount}/${g.docs.length}`
                    : `☐ Seleccionar`;
              return `<div class="card">
            <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px">
              <div style="min-width:0">
                <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap">
                  <span class="mono" style="font-weight:800;color:var(--primary)">${esc(g.code)}</span>
                  <button type="button" class="cob-cli-chk-btn ${cliBtnCls}" onclick="toggleCobClientSelection(${gi})">${cliBtnLabel}</button>
                </div>
                <div style="font-weight:700;margin-top:2px">${esc(g.name)}</div>
                <div style="font-size:11.5px;color:var(--muted)">${g.docs.length} doc(s) · Más antiguo a más nuevo</div>
              </div>
              <div class="head-font" style="font-weight:800;font-size:20px;color:var(--primary);white-space:nowrap">${money(g.total)}</div>
            </div>
            ${g.docs
              .map((d: any) => {
                const dKey = cobDocKey(d);
                const isSel = State.cobSelectedKeys.has(dKey);
                return `<div class="divider"></div><label class="cob-doc-row ${isSel ? 'selected' : ''}">
              <div class="cob-doc-left">
                <input type="checkbox" class="cob-chk" ${isSel ? 'checked' : ''} data-key="${esc(dKey)}" onchange="toggleCobDocSelection(this.dataset.key)"/>
                <div style="min-width:0">
                  <div><b>${esc(d.docNumber)}</b> <span style="font-size:11px;color:var(--muted)">(${esc(d.serie)})</span> <span style="font-size:12px;color:var(--muted)">· ${formatDMY(d.docDate)}</span></div>
                  ${d.reference ? `<div class="mono" style="font-size:11.5px;color:${/^MDVOR/i.test(d.reference) ? 'var(--mdvor);font-weight:800' : 'var(--muted)'}">${/^MDVOR/i.test(d.reference) ? esc(d.reference) : 'Ref: ' + esc(d.reference)}</div>` : ''}
                  ${extraBadgeHtml(d.extraCols)}
                </div>
              </div>
              <b class="num" style="white-space:nowrap">${money(d.amount)}</b>
            </label>`;
              })
              .join('')}
            <div class="grid-2" style="margin-top:10px">
              <button class="btn btn-sec btn-sm" onclick="openCobMailTableModal(${gi})">📊 Tabla</button>
              <button class="btn btn-green btn-sm" data-code="${esc(g.code)}" onclick="shareViaSystemMenu(State.cobRes.grouped[${gi}].waText,'Cobranza · '+this.dataset.code,State.cobRes.grouped[${gi}].doc)">📤 Compartir</button>
            </div>
          </div>`;
            })
            .join('')}
          <div class="card">
            <div class="sec-head" style="margin-bottom:6px">
              <div>
                <h3 class="sec-title">LISTADO SIMPLE (ENTREGA Y CLIENTE)</h3>
                <div style="font-size:11.5px;color:var(--muted)">Texto simple listo para copiar y pegar</div>
              </div>
              <span class="badge b-neutral">${res.allFiltered.length} ${res.allFiltered.length === 1 ? 'fila' : 'filas'}</span>
            </div>
            <textarea class="inp mono" readonly rows="${Math.min(14, Math.max(3, res.allFiltered.length))}" onclick="this.select()" style="resize:vertical;line-height:1.45;font-size:12px;margin-bottom:8px">${esc(res.simpleListText || buildSimpleDeliveryListText(res.allFiltered))}</textarea>
            <button type="button" class="btn btn-pri btn-sm" style="width:100%" onclick="copyCobSimpleList('FILTER')">📋 Copiar Listado Simple</button>
          </div>`;

      return (
        header +
        `<div class="split-2">
        <div class="card purple">
          <div class="seg-tabs">
            <button class="seg-tab ${State.cobPeriod === 'ALL' ? 'active' : ''}" onclick="State.cobPeriod='ALL';renderTabContent()">TODO</button>
            <button class="seg-tab ${State.cobPeriod === 'DAY' ? 'active' : ''}" onclick="State.cobPeriod='DAY';State.cobStart=todayISO();State.cobEnd=todayISO();renderTabContent()">POR DÍA</button>
            <button class="seg-tab ${State.cobPeriod === 'MONTH' ? 'active' : ''}" onclick="State.cobPeriod='MONTH';State.cobMonth=State.cobMonth||currentYM();renderTabContent()">POR MES</button>
          </div>
          ${periodBlock}
          <div class="cob-filter-grid" style="margin-bottom:10px">
            <div><label class="field-lbl">Serie</label>
              <select class="sel" onchange="State.cobSerie=this.value">
                ${['ENTREFAC', 'ALL', 'ENTREGA', 'ENTKTM'].map((s) => `<option value="${s}" ${State.cobSerie === s ? 'selected' : ''}>${s === 'ALL' ? 'Todas' : s}</option>`).join('')}
              </select>
            </div>
            <div><label class="field-lbl">Cliente / Entrega</label><input class="inp" placeholder="Cód, Nombre o Nº Doc" value="${esc(State.cobSearch)}" oninput="State.cobSearch=this.value"/></div>
          </div>
          <div style="margin-bottom:10px">
            <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;margin-bottom:4px">
              <label class="field-lbl" style="margin:0">Después de entrega Nº <span style="font-weight:500;color:var(--muted)">(solo ENTREFAC)</span></label>
              ${String(State.cobAfterDoc || '').trim() ? `<button type="button" style="font-size:11px;font-weight:700;color:var(--primary);background:none;border:0;padding:0;cursor:pointer" onclick="State.cobAfterDoc='';if(State.cobRes){runCobFilter()}else{renderTabContent()}">Limpiar corte</button>` : ''}
            </div>
            <input id="cobAfterDocInp" class="inp mono" type="text" inputmode="numeric" pattern="[0-9]*" placeholder="Ej. 900105 (muestra solo posteriores)" value="${esc(State.cobAfterDoc || '')}" oninput="State.cobAfterDoc=this.value.replace(/[^0-9]/g,'');this.value=State.cobAfterDoc"/>
          </div>
          <button class="btn btn-pri" style="width:100%" onclick="runCobFilter()">Aplicar Filtro y Generar</button>
        </div>
        <div>${resHtml}</div>
      </div>`
      );
    }

    const hasPaste = !!String(State.mailPaste || '').trim();
    const selSummaryBar = `<div id="mailSummaryBarArea">${renderMailSummaryBarHtml()}</div>`;

    let mailSourcePanel = '';
    if (State.mailSourceMode === 'CLIENT') {
      mailSourcePanel = `
        <label class="field-lbl">Filtrar por Cliente (A-Z)</label>
        <select class="sel" style="margin-bottom:8px" onchange="State.mailFilterCli=this.value;preserveScrollRender()">${clientOptionsHtml(State.mailFilterCli, '-- Selecciona un cliente --', '')}</select>
        ${selSummaryBar}
        ${renderMailClientPickHtml()}`;
    } else if (State.mailSourceMode === 'DOCS') {
      mailSourcePanel = `
        <div class="grid-2" style="margin-bottom:8px">
          <div>
            <label class="field-lbl">Buscar entrega(s) / cliente</label>
            <input id="mailDocSearchInput" class="inp" type="search" placeholder="Nº doc, ref. o cliente (coma para varios)" value="${esc(State.mailDocQuery)}" oninput="State.mailDocQuery=this.value;updateMailDocSearchOnly()" />
          </div>
          <div>
            <label class="field-lbl">Serie</label>
            <select class="sel" onchange="State.mailDocSerie=this.value;updateMailDocSearchOnly()">
              ${['ALL', 'ENTREFAC', 'ENTREGA', 'ENTKTM'].map((s) => `<option value="${s}" ${State.mailDocSerie === s ? 'selected' : ''}>${s === 'ALL' ? 'Todas' : s}</option>`).join('')}
            </select>
          </div>
        </div>
        ${selSummaryBar}
        <div id="mailDocPickArea">${renderMailDocPickHtml()}</div>`;
    } else {
      mailSourcePanel = `
        <div class="md-outlined-field ${hasPaste ? 'has-val' : ''}">
          <span class="md-outlined-lbl">Pega las filas desde Excel (tabuladas)</span>
          <textarea class="md-outlined-txa" placeholder="Pega las filas desde Excel (tabuladas)" oninput="State.mailPaste=this.value;this.parentElement?.classList.toggle('has-val',!!this.value.trim())">${esc(State.mailPaste)}</textarea>
        </div>
        <div class="grid-2">
          <button class="btn btn-pri" onclick="buildMailTable()">Generar Tabla</button>
          <button class="btn btn-sec" onclick="clearMailSelection()">Limpiar</button>
        </div>`;
    }

    return (
      header +
      `
      <div class="card purple">
        <div class="sec-head" style="margin-bottom:4px">
          <h3 class="sec-title">TABLA LIMPIA PARA OUTLOOK / GMAIL</h3>
          <span class="badge b-info">Sin Fecha vencimiento</span>
        </div>
        <p style="font-size:12.5px;color:var(--muted);margin:0 0 10px 0;line-height:1.4">
          Filtra del listado de cobranza por cliente o entregas para llenar y generar la tabla automáticamente, o usa selección manual desde Excel.
        </p>
        <label class="field-lbl">Origen de filas</label>
        <div class="seg-tabs" style="margin-bottom:10px">
          <button type="button" class="seg-tab ${State.mailSourceMode === 'CLIENT' ? 'active' : ''}" onclick="State.mailSourceMode='CLIENT';preserveScrollRender()">Por Cliente</button>
          <button type="button" class="seg-tab ${State.mailSourceMode === 'DOCS' ? 'active' : ''}" onclick="State.mailSourceMode='DOCS';preserveScrollRender()">Por Entregas</button>
          <button type="button" class="seg-tab ${State.mailSourceMode === 'MANUAL' ? 'active' : ''}" onclick="State.mailSourceMode='MANUAL';preserveScrollRender()">Selección Manual</button>
        </div>
        <label class="field-lbl">Modalidad de pago</label>
        <div class="seg-tabs">
          <button type="button" class="seg-tab ${State.mailPayMode === 'SINGLE' ? 'active' : ''}" onclick="State.mailPayMode='SINGLE';if(State.mailPaste)buildMailTable(true);else preserveScrollRender()">Un solo pago (varias entregas)</button>
          <button type="button" class="seg-tab ${State.mailPayMode === 'PER_DOC' ? 'active' : ''}" onclick="State.mailPayMode='PER_DOC';if(State.mailPaste)buildMailTable(true);else preserveScrollRender()">Un pago por cada entrega</button>
        </div>
        ${mailSourcePanel}
      </div>
      <div id="mailPreviewArea">${renderMailPreviewHtml()}</div>
      <div id="mailLogArea">${renderMailLogPanelHtml()}</div>`
    );
  }

  function cobDocKey(d: any): string {
    return `${String(d.serie || '').trim()}|${String(d.docNumber || '').trim()}|${String(d.clientCode || '').trim()}|${String(d.docDate || '').trim()}|${Number(d.amount || 0).toFixed(2)}`;
  }
  function getSelectedCobDocs(allDocs: any[]): any[] {
    if (!State.cobSelectedKeys || !State.cobSelectedKeys.size) return [];
    return allDocs.filter((d: any) => State.cobSelectedKeys.has(cobDocKey(d)));
  }
  function preserveScrollRender() {
    const scrollEl = document.getElementById('tabContent');
    const prevTop = scrollEl ? scrollEl.scrollTop : 0;
    renderTabContent();
    if (scrollEl) scrollEl.scrollTop = prevTop;
  }
  function toggleCobDocSelection(key: string) {
    if (!key) return;
    if (State.cobSelectedKeys.has(key)) State.cobSelectedKeys.delete(key);
    else State.cobSelectedKeys.add(key);
    preserveScrollRender();
  }
  function toggleCobClientSelection(grpIdx: number) {
    const g = State.cobRes?.grouped?.[grpIdx];
    if (!g || !g.docs?.length) return;
    const keys = g.docs.map((d: any) => cobDocKey(d));
    const allSelected = keys.every((k: string) => State.cobSelectedKeys.has(k));
    keys.forEach((k: string) => {
      if (allSelected) State.cobSelectedKeys.delete(k);
      else State.cobSelectedKeys.add(k);
    });
    preserveScrollRender();
  }
  function selectAllCobDocs(selectAll: boolean, viewOnly = false) {
    if (!selectAll) {
      if (viewOnly && State.cobRes?.allFiltered?.length) {
        State.cobRes.allFiltered.forEach((d: any) => State.cobSelectedKeys.delete(cobDocKey(d)));
      } else {
        State.cobSelectedKeys.clear();
      }
      preserveScrollRender();
      return;
    }
    if (!State.cobRes || !State.cobRes.allFiltered?.length) return;
    State.cobRes.allFiltered.forEach((d: any) => State.cobSelectedKeys.add(cobDocKey(d)));
    preserveScrollRender();
  }
  function buildCobGroupedSummary(docs: any[]) {
    const cMap = new Map<string, string>(State.clients.map((c: any) => [c.code.toUpperCase(), c.name]));
    const sorted = [...docs].sort(
      (a: any, b: any) =>
        (a.clientCode || '').localeCompare(b.clientCode || '') ||
        (a.docDate || '9999').localeCompare(b.docDate || '9999') ||
        (a.docNumber || '').localeCompare(b.docNumber || ''),
    );
    const gMap = new Map<string, any[]>();
    sorted.forEach((d: any) => {
      if (!gMap.has(d.clientCode)) gMap.set(d.clientCode, []);
      gMap.get(d.clientCode)!.push(d);
    });
    const groups = Array.from(gMap.entries()).map(([code, gDocs]) => ({
      code,
      name: cMap.get(code) || gDocs[0]?.clientName || '',
      docs: gDocs,
      total: gDocs.reduce((s: number, d: any) => s + Number(d.amount || 0), 0),
    }));
    const totalDocs = sorted.length;
    const totalAmount = groups.reduce((s, g) => s + g.total, 0);
    const isMultiClient = groups.length > 1;
    const isMultiDoc = totalDocs > 1;

    const mailHdrs = ['Código de cliente', 'Nombre del cliente', 'Serie', 'Nº documento', 'Fecha de documento', 'Importe', 'Referencia'];
    const thStyle = 'background-color:#091E3A;color:#FFFFFF;padding:8px 10px;border:1px solid #1D375A;font-family:Arial,sans-serif;font-size:12px;font-weight:700;white-space:nowrap;';
    const tdStyle = 'padding:7px 10px;border:1px solid #CBD5E1;font-family:Arial,sans-serif;font-size:12px;color:#10223B;white-space:nowrap;';
    const previewHeadersHtml = mailHdrs
      .map((h, i) => {
        const cls = [i === 0 || i === 4 ? 'th-clip' : '', i === 5 ? 'num' : ''].filter(Boolean).join(' ');
        return `<th${cls ? ` class="${cls}"` : ''} title="${esc(h)}">${esc(h)}</th>`;
      })
      .join('');

    const previewBodyParts: string[] = [];
    const emailBodyParts: string[] = [];
    const plainLines: string[] = [mailHdrs.join('\t')];
    const mailRows: string[][] = [];
    const mailExcelRows: any[][] = [];
    const shareRows: string[][] = [];

    const detailAoA: any[][] = [
      ['Exportación Seleccionada de Documentos de Entrega'],
      [`Clientes: ${groups.length} · Entregas seleccionadas: ${totalDocs} · Total General: ${money(totalAmount)}`],
      [],
      ['Código de cliente', 'Nombre del cliente', 'Serie', 'Nº documento', 'Fecha de documento', 'Fecha de vencimiento', 'Importe', 'Referencia', 'Clase de documento', 'Asesor', 'Proforma'],
    ];
    const summaryAoA: any[][] = [
      ['Resumen Agrupado por Cliente (Entregas Seleccionadas)'],
      [`Total Clientes: ${groups.length} · Total Entregas: ${totalDocs}`],
      [],
      ['Código de cliente', 'Nombre del cliente', 'Documentos de entrega', 'Cant. Entregas', 'Total por Cobrar'],
    ];

    let rowStripe = 0;
    groups.forEach((g) => {
      g.docs.forEach((d: any) => {
        const docFmtDate = formatDMY(d.docDate);
        const rowArr = [g.code, g.name, d.serie, d.docNumber, docFmtDate, money(d.amount), d.reference || ''];
        mailRows.push(rowArr);
        mailExcelRows.push([g.code, g.name, d.serie, d.docNumber, docFmtDate, d.amount, d.reference || '']);
        shareRows.push([d.serie, d.docNumber, `${g.code} · ${g.name}`, docFmtDate, d.reference || '—', money(d.amount)]);

        previewBodyParts.push(`<tr>${rowArr.map((c, ci) => `<td class="${ci === 5 ? 'num' : ''}">${esc(c)}</td>`).join('')}</tr>`);
        const isEven = rowStripe % 2 === 1;
        const rowBgHex = isEven ? '#F6F8FB' : '#FFFFFF';
        const rowBg = `background-color:${rowBgHex};`;
        rowStripe++;
        emailBodyParts.push(
          `<tr bgcolor="${rowBgHex}">${rowArr
            .map((c, ci) => `<td bgcolor="${rowBgHex}" style="${tdStyle}${rowBg}${ci === 5 ? 'text-align:right;font-weight:600;' : 'text-align:left;'}">${esc(c)}</td>`)
            .join('')}</tr>`,
        );
        plainLines.push(rowArr.join('\t'));

        detailAoA.push([
          g.code,
          g.name,
          d.serie,
          d.docNumber,
          docFmtDate,
          d.dueDate,
          d.amount,
          d.reference,
          d.docClass,
          d.advisor,
          d.proforma,
        ]);
      });

      if (isMultiClient) {
        const subLbl = `SUBTOTAL ${g.code} (${g.docs.length} ${g.docs.length === 1 ? 'entrega' : 'entregas'})`;
        previewBodyParts.push(
          `<tr class="md-sub-row"><td colspan="5" class="num">${esc(subLbl)}</td><td class="num">${money(g.total)}</td><td>${esc(g.name)}</td></tr>`,
        );
        emailBodyParts.push(
          `<tr bgcolor="#E0F2FE"><td colspan="5" bgcolor="#E0F2FE" style="${tdStyle}background-color:#E0F2FE;color:#0847A6;font-weight:700;text-align:right;">${esc(subLbl)}</td><td bgcolor="#E0F2FE" style="${tdStyle}background-color:#E0F2FE;color:#0847A6;font-weight:700;text-align:right;">${money(g.total)}</td><td bgcolor="#E0F2FE" style="${tdStyle}background-color:#E0F2FE;color:#0847A6;">${esc(g.name)}</td></tr>`,
        );
        plainLines.push(`\t\t\t\t${subLbl}\t${money(g.total)}\t${g.name}`);
        shareRows.push(['—', `SUBTOTAL (${g.docs.length})`, `${g.code} · ${g.name}`, '', 'Agrupado', money(g.total)]);
        detailAoA.push(['', '', '', subLbl, '', '', g.total, g.name]);
      }

      summaryAoA.push([g.code, g.name, g.docs.map((d: any) => `${d.serie} ${d.docNumber}`).join(', '), g.docs.length, g.total]);
    });

    const footerLabel = isMultiClient
      ? `TOTAL GENERAL (${totalDocs} ${totalDocs === 1 ? 'ENTREGA' : 'ENTREGAS'} · ${groups.length} CLIENTES)`
      : isMultiDoc
        ? `TOTAL AGRUPADO (${totalDocs} ENTREGAS)`
        : 'TOTAL ENTREGA SELECCIONADA';

    detailAoA.push(['', '', '', footerLabel, '', '', totalAmount]);
    detailAoA.push([], [`Generado: ${nowStamp()} · Usuario: ${activeUserSignature()}`]);
    summaryAoA.push(['', 'TOTAL GENERAL', '', totalDocs, totalAmount]);
    summaryAoA.push([], [`Generado: ${nowStamp()} · Usuario: ${activeUserSignature()}`]);
    plainLines.push(`\t\t\t\t${footerLabel}\t${money(totalAmount)}`);

    const previewHtmlTable = `<table class="md-table md-mail-table"><thead><tr>${previewHeadersHtml}</tr></thead><tbody>${previewBodyParts.join('')}</tbody><tfoot><tr><td colspan="5" class="num">${esc(footerLabel)}</td><td class="num">${money(totalAmount)}</td><td></td></tr></tfoot></table>`;
    const emailHtmlTable = `<table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:12px;border:1px solid #1D375A;"><thead><tr bgcolor="#091E3A">${mailHdrs.map((h, i) => `<th bgcolor="#091E3A" style="${thStyle}text-align:${i === 5 ? 'right' : 'left'};">${esc(h)}</th>`).join('')}</tr></thead><tbody>${emailBodyParts.join('')}</tbody><tfoot><tr bgcolor="#E0F2FE"><td colspan="5" bgcolor="#E0F2FE" style="${tdStyle}background-color:#E0F2FE;font-weight:800;text-align:right;">${esc(footerLabel)}</td><td bgcolor="#E0F2FE" style="${tdStyle}background-color:#E0F2FE;font-weight:800;text-align:right;">${money(totalAmount)}</td><td bgcolor="#E0F2FE" style="${tdStyle}background-color:#E0F2FE;"></td></tr></tfoot></table>`;
    const plainText = plainLines.join('\n');

    const isMultiSel = totalDocs > 1;
    const waText =
      (isMultiSel
        ? 'Estimado cliente, sus pedidos ya se encuentran surtidos, empacados y listos para despacho 📦🚚. Le comparto el detalle de las entregas:\n\n'
        : 'Estimado cliente, su pedido ya se encuentra surtido, empacado y listo para despacho 📦🚚. Le comparto el detalle de la entrega:\n\n') +
      `*${isMultiSel ? 'Entregas seleccionadas por cobrar' : 'Entrega seleccionada por cobrar'} · Refacciones MD*\n` +
      `Clientes: *${groups.length}* · Total (${totalDocs} ${totalDocs === 1 ? 'documento' : 'documentos'}): *${money(totalAmount)}*\n\n` +
      groups
        .map((g) => {
          const head = `*${g.code} - ${g.name}*`;
          const lines = g.docs
            .map((d: any) => `• ${d.serie} *${d.docNumber}* (${formatDMY(d.docDate)}${d.reference ? ` | Ref: ${d.reference}` : ''}): *${money(d.amount)}*`)
            .join('\n');
          const sub = isMultiClient || g.docs.length > 1 ? `\nSubtotal cliente (${g.docs.length} ${g.docs.length === 1 ? 'documento' : 'documentos'}): *${money(g.total)}*` : '';
          return `${head}\n${lines}${sub}`;
        })
        .join('\n\n') +
      '\n\nQuedo atento a su comprobante de pago 💳 para validación de Finanzas y agilizar la salida de su mercancía.';

    const excelSheets: {name: string; rows: any[][]}[] = [{name: 'Detalle Agrupado', rows: detailAoA}];
    if (isMultiDoc) excelSheets.push({name: 'Resumen por Cliente', rows: summaryAoA});

    const singleCli = groups.length === 1 ? groups[0] : null;
    const doc: ShareDocPayload = {
      title: totalDocs === 1 ? 'Documento de Entrega por Cobrar' : 'Entregas Seleccionadas por Cobrar',
      subtitle: singleCli ? `${singleCli.code} · ${singleCli.name}` : `${groups.length} clientes · ${totalDocs} entregas agrupadas`,
      badge: `${totalDocs} ${totalDocs === 1 ? 'ENTREGA' : 'ENTREGAS'}`,
      filenameBase: buildDocFilename('COB', singleCli ? `${singleCli.code}_SEL` : 'SELECCION'),
      text: waText,
      meta: [
        {label: 'Selección', value: singleCli ? `${singleCli.code} - ${singleCli.name}` : `${groups.length} clientes agrupados`},
        {label: 'Entregas incluidas', value: String(totalDocs)},
      ],
      kpis: [
        {label: 'Clientes', value: String(groups.length), tone: 'primary'},
        {label: 'Entregas', value: String(totalDocs), tone: 'cyan'},
        {label: 'Total General', value: money(totalAmount), tone: 'green'},
      ],
      columns: [
        {header: 'Serie', align: 'left', widthWeight: 13},
        {header: 'Nº Doc', align: 'left', widthWeight: 14, mono: true},
        {header: 'Cliente', align: 'left', widthWeight: 33},
        {header: 'Fecha', align: 'center', widthWeight: 13},
        {header: 'Referencia', align: 'left', widthWeight: 13, mono: true},
        {header: 'Importe', align: 'right', widthWeight: 14},
      ],
      rows: shareRows,
      totalRow: {label: footerLabel, value: money(totalAmount)},
      note: isMultiClient ? 'Documentos agrupados por cliente con subtotal individual y total general.' : 'Documentos seleccionados ordenados cronológicamente.',
      excelSheets,
    };

    const pasteLines = sorted.map((d: any) =>
      [d.clientCode, cMap.get(d.clientCode) || d.clientName, d.serie, d.docNumber, formatDMY(d.docDate), money(d.amount), d.reference || ''].join('\t'),
    );
    const simpleListText = buildSimpleDeliveryListText(sorted);

    return {
      groups,
      sorted,
      totalDocs,
      totalAmount,
      isMultiClient,
      isMultiDoc,
      detailAoA,
      summaryAoA,
      excelSheets,
      previewHtmlTable,
      emailHtmlTable,
      plainText,
      footerLabel,
      mailRes: {
        rows: mailRows,
        excelRows: mailExcelRows,
        footerLabel,
        total: totalAmount,
        htmlTable: previewHtmlTable,
        emailHtmlTable,
        plainText,
        simpleListText,
        hdrs: mailHdrs,
      },
      pasteText: pasteLines.join('\n'),
      waText,
      doc,
    };
  }
  async function exportCobSelectedXlsx() {
    const selDocs = getSelectedCobDocs(State.receivables);
    if (!selDocs.length) return toast('Selecciona al menos un documento de entrega');
    const summary = buildCobGroupedSummary(selDocs);
    const xlsxLib = await loadXlsxLib().catch(() => null);
    if (!xlsxLib) return toast('No se pudo cargar el módulo Excel');
    const wb = xlsxLib.utils.book_new();
    summary.excelSheets.forEach((sh) => {
      xlsxLib.utils.book_append_sheet(wb, xlsxLib.utils.aoa_to_sheet(sh.rows), sh.name.slice(0, 31));
    });
    const suffix = summary.groups.length === 1 ? `${summary.groups[0].code}_SEL` : 'SELECCION';
    await saveWorkbookXlsx(wb, `${buildDocFilename('COB', suffix)}.xlsx`, xlsxLib);
  }
  function openCobSelectedMailModal() {
    const selDocs = getSelectedCobDocs(State.receivables);
    if (!selDocs.length) return toast('Selecciona al menos un documento de entrega');
    const summary = buildCobGroupedSummary(selDocs);
    (window as any)._tmpMailHtml = summary.emailHtmlTable;
    (window as any)._tmpMailPlain = summary.plainText;
    (window as any)._tmpMailRes = summary.mailRes;
    openModal(`<div class="sec-head">
        <div>
          <h3 class="sec-title">Tabla p/ Correo · Selección (${summary.totalDocs})</h3>
          <div style="font-size:11.5px;color:var(--muted)">${summary.groups.length} ${summary.groups.length === 1 ? 'cliente' : 'clientes'} · Total ${money(summary.totalAmount)}</div>
        </div>
        <button class="btn btn-sec btn-sm" onclick="closeModal()">✕</button>
      </div>
      <div class="tbl-wrap" style="margin-bottom:10px">${summary.previewHtmlTable}</div>
      <div class="grid-2" style="margin-bottom:8px">
        <button class="btn btn-pri btn-sm" onclick="copyHtmlTable(window._tmpMailPlain, window._tmpMailHtml)">📋 Copiar p/ Correo</button>
        <button class="btn btn-sec btn-sm" onclick="exportCobSelectedXlsx()">⬇️ Guardar .xlsx</button>
      </div>
      <div class="grid-2">
        <button type="button" class="btn btn-purple btn-sm" onclick="sendMailTableToOutlook(window._tmpMailRes)">✉️ Enviar Outlook</button>
        <button type="button" class="btn btn-sec btn-sm" onclick="sendCobSelectionToMailTab()">📝 Tabla p/ Correo</button>
      </div>`);
  }
  function sendCobSelectionToMailTab() {
    const selDocs = getSelectedCobDocs(State.receivables);
    if (!selDocs.length) return toast('Selecciona al menos un documento');
    const summary = buildCobGroupedSummary(selDocs);
    State.mailSelectedKeys = new Set(selDocs.map((d: any) => cobDocKey(d)));
    State.mailPaste = summary.pasteText;
    State.mailRes = summary.mailRes;
    State.cobSub = 'CORREO';
    closeModal();
    renderTabContent();
    toast(`${summary.totalDocs} entrega(s) cargadas en Tabla para Correo`);
  }
  function getSelectedMailDocs(): any[] {
    if (!State.mailSelectedKeys || !State.mailSelectedKeys.size) return [];
    const cMap = new Map<string, string>(State.clients.map((c: any) => [c.code.toUpperCase(), c.name]));
    return State.receivables
      .filter((d: any) => cMap.has(d.clientCode) && State.mailSelectedKeys.has(cobDocKey(d)))
      .sort(
        (a: any, b: any) =>
          (a.clientCode || '').localeCompare(b.clientCode || '') ||
          (a.docDate || '9999').localeCompare(b.docDate || '9999') ||
          (a.docNumber || '').localeCompare(b.docNumber || ''),
      );
  }
  function getFilteredMailClientDocs(): any[] {
    if (!State.mailFilterCli) return [];
    return State.receivables
      .filter((d: any) => d.clientCode === State.mailFilterCli)
      .sort((a: any, b: any) => (a.docDate || '9999').localeCompare(b.docDate || '9999') || (a.docNumber || '').localeCompare(b.docNumber || ''));
  }
  function getFilteredMailSearchDocs(): any[] {
    const cMap = new Map<string, string>(State.clients.map((c: any) => [c.code.toUpperCase(), c.name]));
    const rawSearch = String(State.mailDocQuery || '').trim();
    const tokens =
      rawSearch.includes(',') || rawSearch.includes(';')
        ? rawSearch.split(/[,;]+/).map((t) => norm(t)).filter(Boolean)
        : rawSearch
          ? [norm(rawSearch)]
          : [];
    return State.receivables
      .filter((d: any) => {
        if (!cMap.has(d.clientCode)) return false;
        if (State.mailDocSerie !== 'ALL' && String(d.serie || '').toUpperCase() !== State.mailDocSerie) return false;
        if (tokens.length) {
          const hay = norm(`${d.docNumber} ${d.serie} ${d.clientCode} ${cMap.get(d.clientCode) || d.clientName} ${d.reference || ''}`);
          if (!tokens.some((tok) => hay.includes(tok))) return false;
        }
        return true;
      })
      .sort((a: any, b: any) => (a.docDate || '9999').localeCompare(b.docDate || '9999') || (a.docNumber || '').localeCompare(b.docNumber || ''));
  }
  function renderMailClientPickHtml(): string {
    if (!State.receivables.length) {
      return `<div class="empty-box" style="padding:18px">Carga primero el reporte Por Cobrar para seleccionar entregas aquí, o usa <b>Selección Manual</b>.</div>`;
    }
    if (!State.mailFilterCli) {
      return `<div class="empty-box" style="padding:18px">Selecciona un cliente arriba para ver y marcar sus entregas pendientes.</div>`;
    }
    const docs = getFilteredMailClientDocs();
    if (!docs.length) {
      return `<div class="empty-box" style="padding:18px">Este cliente no tiene entregas pendientes en el listado de cobranza cargado.</div>`;
    }
    const selCount = docs.filter((d: any) => State.mailSelectedKeys.has(cobDocKey(d))).length;
    const allMarked = selCount === docs.length;
    return `
      <div class="cob-sel-toolbar" style="margin-bottom:6px">
        <div><b>Entregas del cliente:</b> <span style="color:var(--primary);font-weight:800">${selCount}</span> de ${docs.length}</div>
        <button type="button" class="btn btn-sec btn-sm" onclick="toggleMailSelectList('CLIENT')">${allMarked ? '☐ Desmarcar cliente' : '☑ Marcar todas'}</button>
      </div>
      <div class="cob-mail-pick-list">
        ${docs
          .map((d: any) => {
            const key = cobDocKey(d);
            const isSel = State.mailSelectedKeys.has(key);
            return `<label class="cob-doc-row ${isSel ? 'selected' : ''}">
              <div class="cob-doc-left">
                <input type="checkbox" class="cob-chk" ${isSel ? 'checked' : ''} data-key="${esc(key)}" onchange="toggleMailDocSelection(this.dataset.key)" />
                <div style="min-width:0">
                  <div><b>${esc(d.docNumber)}</b> <span style="font-size:11px;color:var(--muted)">(${esc(d.serie)})</span> <span style="font-size:11.5px;color:var(--muted)">· ${formatDMY(d.docDate)}</span></div>
                  ${d.reference ? `<div class="mono" style="font-size:11px;color:var(--muted)">Ref: ${esc(d.reference)}</div>` : ''}
                </div>
              </div>
              <b class="num" style="white-space:nowrap">${money(d.amount)}</b>
            </label>`;
          })
          .join('')}
      </div>`;
  }
  function renderMailDocPickHtml(): string {
    if (!State.receivables.length) {
      return `<div class="empty-box" style="padding:18px">Carga primero el reporte Por Cobrar para filtrar entregas aquí, o usa <b>Selección Manual</b>.</div>`;
    }
    const cMap = new Map<string, string>(State.clients.map((c: any) => [c.code.toUpperCase(), c.name]));
    const docs = getFilteredMailSearchDocs();
    if (!docs.length) {
      return `<div class="empty-box" style="padding:18px">No se encontraron entregas con ese filtro.</div>`;
    }
    const vis = docs.slice(0, 60);
    const visSel = vis.filter((d: any) => State.mailSelectedKeys.has(cobDocKey(d))).length;
    const allVis = visSel === vis.length;
    return `
      <div class="cob-sel-toolbar" style="margin-bottom:6px">
        <div><b>Entregas encontradas:</b> ${docs.length}${docs.length > 60 ? ' (mostrando 60)' : ''} · <span style="color:var(--primary);font-weight:800">${visSel} marcadas</span></div>
        <button type="button" class="btn btn-sec btn-sm" onclick="toggleMailSelectList('DOCS')">${allVis ? '☐ Quitar visibles' : '☑ Marcar visibles'}</button>
      </div>
      <div class="cob-mail-pick-list">
        ${vis
          .map((d: any) => {
            const key = cobDocKey(d);
            const isSel = State.mailSelectedKeys.has(key);
            const cName = cMap.get(d.clientCode) || d.clientName;
            return `<label class="cob-doc-row ${isSel ? 'selected' : ''}">
              <div class="cob-doc-left">
                <input type="checkbox" class="cob-chk" ${isSel ? 'checked' : ''} data-key="${esc(key)}" onchange="toggleMailDocSelection(this.dataset.key, true)" />
                <div style="min-width:0">
                  <div><b>${esc(d.docNumber)}</b> <span style="font-size:11px;color:var(--muted)">(${esc(d.serie)}) · ${formatDMY(d.docDate)}</span></div>
                  <div style="font-size:11.5px;font-weight:600;color:var(--text)">${esc(cName)} <span class="mono" style="color:var(--muted)">(${esc(d.clientCode)})</span></div>
                  ${d.reference ? `<div class="mono" style="font-size:11px;color:var(--muted)">Ref: ${esc(d.reference)}</div>` : ''}
                </div>
              </div>
              <b class="num" style="white-space:nowrap">${money(d.amount)}</b>
            </label>`;
          })
          .join('')}
      </div>`;
  }
  function renderMailSummaryBarHtml(): string {
    const mailSelDocs = getSelectedMailDocs();
    if (!mailSelDocs.length || State.mailSourceMode === 'MANUAL') return '';
    const mailSelTotal = mailSelDocs.reduce((s: number, d: any) => s + Number(d.amount || 0), 0);
    return `<div class="cob-mail-summary-bar">
      <div><b>Entregas marcadas:</b> <span style="color:var(--primary);font-weight:800">${mailSelDocs.length}</span> · <b>${money(mailSelTotal)}</b></div>
      <button type="button" class="btn btn-sec btn-sm" onclick="clearMailSelection()">✕ Limpiar</button>
    </div>`;
  }
  function renderMailPreviewHtml(): string {
    const mr = State.mailRes;
    if (!mr) return '';
    const simpleListText =
      mr.simpleListText ||
      (mr.rows || [])
        .map((r: string[]) => {
          const doc = String(r[3] || '').trim();
          const cli = String(r[1] || r[0] || '').trim();
          return doc && cli ? `${doc} - ${cli}` : doc || cli;
        })
        .filter(Boolean)
        .join('\n');
    return `<div class="card green">
      <div class="sec-head"><h3 class="sec-title">VISTA PREVIA (${mr.rows.length} ${mr.rows.length === 1 ? 'FILA' : 'FILAS'})</h3><span class="badge b-ok">Total: ${money(mr.total)}</span></div>
      <div class="tbl-wrap" style="margin-bottom:10px">${mr.htmlTable}</div>
      <div class="grid-2" style="margin-bottom:8px">
        <button class="btn btn-pri btn-sm" onclick="copyHtmlTable(State.mailRes.plainText, State.mailRes.emailHtmlTable || State.mailRes.htmlTable)">📋 Copiar p/ Correo</button>
        <button class="btn btn-sec btn-sm" onclick="exportMailTableXlsx()">⬇️ Guardar .xlsx</button>
      </div>
      <div class="grid-2">
        <button type="button" class="btn btn-purple btn-sm" onclick="sendMailTableToOutlook()">✉️ Enviar por Outlook</button>
        <button type="button" class="btn btn-sec btn-sm" onclick="sendMailTableImageToOutlook()">🖼️ Outlook (Tabla HD)</button>
      </div>
    </div>
    <div class="card">
      <div class="sec-head" style="margin-bottom:6px">
        <div>
          <h3 class="sec-title">LISTADO SIMPLE (ENTREGA Y CLIENTE)</h3>
          <div style="font-size:11.5px;color:var(--muted)">Texto simple listo para copiar y pegar</div>
        </div>
        <span class="badge b-neutral">${mr.rows.length} ${mr.rows.length === 1 ? 'fila' : 'filas'}</span>
      </div>
      <textarea class="inp mono" readonly rows="${Math.min(12, Math.max(3, mr.rows.length))}" onclick="this.select()" style="resize:vertical;line-height:1.45;font-size:12px;margin-bottom:8px">${esc(simpleListText)}</textarea>
      <button type="button" class="btn btn-pri btn-sm" style="width:100%" onclick="copyCobSimpleList('MAIL')">📋 Copiar Listado Simple</button>
    </div>`;
  }
  function syncMailFromSelectedKeys(keepFocus = false) {
    const cMap = new Map<string, string>(State.clients.map((c: any) => [c.code.toUpperCase(), c.name]));
    const docs = getSelectedMailDocs();
    State.mailPaste = docs
      .map((d: any) => [d.clientCode, cMap.get(d.clientCode) || d.clientName, d.serie, d.docNumber, formatDMY(d.docDate), money(d.amount), d.reference || ''].join('\t'))
      .join('\n');
    if (docs.length) {
      buildMailTable(true, keepFocus);
    } else {
      State.mailRes = null;
      if (keepFocus) {
        const bar = document.getElementById('mailSummaryBarArea');
        const area = document.getElementById('mailDocPickArea');
        const prev = document.getElementById('mailPreviewArea');
        if (bar) bar.innerHTML = renderMailSummaryBarHtml();
        if (area) area.innerHTML = renderMailDocPickHtml();
        if (prev) prev.innerHTML = '';
      } else {
        preserveScrollRender();
      }
    }
  }
  function toggleMailDocSelection(key: string, keepFocus = false) {
    if (!key) return;
    if (State.mailSelectedKeys.has(key)) State.mailSelectedKeys.delete(key);
    else State.mailSelectedKeys.add(key);
    syncMailFromSelectedKeys(keepFocus);
  }
  function toggleMailSelectList(scope: 'CLIENT' | 'DOCS') {
    const docs = scope === 'CLIENT' ? getFilteredMailClientDocs() : getFilteredMailSearchDocs().slice(0, 60);
    if (!docs.length) return;
    const keys = docs.map((d: any) => cobDocKey(d));
    const allMarked = keys.every((k: string) => State.mailSelectedKeys.has(k));
    keys.forEach((k: string) => {
      if (allMarked) State.mailSelectedKeys.delete(k);
      else State.mailSelectedKeys.add(k);
    });
    syncMailFromSelectedKeys(scope === 'DOCS');
  }
  function clearMailSelection() {
    State.mailSelectedKeys.clear();
    State.mailPaste = '';
    State.mailRes = null;
    preserveScrollRender();
  }
  function updateMailDocSearchOnly() {
    const area = document.getElementById('mailDocPickArea');
    if (area) {
      area.innerHTML = renderMailDocPickHtml();
      scheduleWorkspaceSave();
    } else {
      preserveScrollRender();
    }
  }
  function shareCobSelected() {
    const selDocs = getSelectedCobDocs(State.receivables);
    if (!selDocs.length) return toast('Selecciona al menos un documento de entrega');
    markAsesorDeliveriesSharedToClient(selDocs);
    const summary = buildCobGroupedSummary(selDocs);
    const title = summary.groups.length === 1 ? `Cobranza · ${summary.groups[0].code}` : `Cobranza · ${summary.totalDocs} entregas`;
    shareViaSystemMenu(summary.waText, title, summary.doc);
  }
  function addCobDays() {
    const a = State.cobStart;
    const b = State.cobEnd || a;
    if (!a) return toast('Selecciona una fecha');
    const d1 = new Date(a + 'T00:00:00');
    const d2 = new Date(b + 'T00:00:00');
    if (isNaN(d1.getTime()) || isNaN(d2.getTime())) return toast('Fecha inválida');
    const from = d1 <= d2 ? d1 : d2;
    const to = d1 <= d2 ? d2 : d1;
    const diff = Math.round((to.getTime() - from.getTime()) / 86400000) + 1;
    if (diff > 6) return toast('El rango máximo permitido es de 6 días');
    const set = new Set<string>(State.cobDays);
    for (let i = 0; i < diff; i++) {
      const cur = new Date(from.getFullYear(), from.getMonth(), from.getDate() + i);
      const dt = `${cur.getFullYear()}-${String(cur.getMonth() + 1).padStart(2, '0')}-${String(cur.getDate()).padStart(2, '0')}`;
      if (!set.has(dt) && set.size >= 6) return toast('Máximo 6 días permitidos');
      set.add(dt);
    }
    State.cobDays = Array.from(set).sort();
    renderTabContent();
  }
  function buildSimpleDeliveryListText(rows: any[]): string {
    const cMap = new Map<string, string>(State.clients.map((c: any) => [c.code.toUpperCase(), c.name]));
    return (rows || [])
      .map((r: any) => {
        const doc = String(r.docNumber || '').trim();
        const cli = String(cMap.get(String(r.clientCode || '').toUpperCase()) || r.clientName || r.clientCode || '').trim();
        return doc && cli ? `${doc} - ${cli}` : doc || cli;
      })
      .filter(Boolean)
      .join('\n');
  }
  function copyCobSimpleList(source: 'FILTER' | 'MAIL' = 'FILTER') {
    let text = '';
    if (source === 'MAIL' && State.mailRes) {
      text =
        State.mailRes.simpleListText ||
        (State.mailRes.rows || [])
          .map((r: string[]) => {
            const doc = String(r[3] || '').trim();
            const cli = String(r[1] || r[0] || '').trim();
            return doc && cli ? `${doc} - ${cli}` : doc || cli;
          })
          .filter(Boolean)
          .join('\n');
    } else if (State.cobRes) {
      text = State.cobRes.simpleListText || buildSimpleDeliveryListText(State.cobRes.allFiltered || []);
    }
    if (!text) return toast('No hay entregas para copiar');
    copyText(text, 'Listado simple copiado al portapapeles');
  }
  function parseEntrefacFolio(docNumber: any): number | null {
    const cleaned = String(docNumber ?? '').trim().replace(/,/g, '');
    if (!/^\d+$/.test(cleaned)) return null;
    const n = Number(cleaned);
    return Number.isSafeInteger(n) ? n : null;
  }
  function runCobFilter(silent = false) {
    const cMap = new Map<string, string>(State.clients.map((c: any) => [c.code.toUpperCase(), c.name]));
    const rawSearch = String(State.cobSearch || '').trim();
    const searchTokens = rawSearch.includes(',') || rawSearch.includes(';')
      ? rawSearch.split(/[,;]+/).map((t) => norm(t)).filter(Boolean)
      : rawSearch ? [norm(rawSearch)] : [];
    const rawAfter = String(State.cobAfterDoc || '').trim().replace(/[^0-9]/g, '');
    const afterDocNum = rawAfter ? parseEntrefacFolio(rawAfter) : null;
    let switchedToEntrefac = false;
    if (afterDocNum !== null && State.cobSerie !== 'ENTREFAC') {
      State.cobSerie = 'ENTREFAC';
      switchedToEntrefac = true;
    }
    const effectiveSerie = afterDocNum !== null ? 'ENTREFAC' : State.cobSerie;
    const days = new Set<string>(State.cobDays);
    if (State.cobPeriod === 'DAY' && !days.size && State.cobStart) days.add(State.cobStart);
    const sortMode: 'ANTIGUEDAD' | 'CLIENTE' | 'ALFABETICO' = ['ANTIGUEDAD', 'CLIENTE', 'ALFABETICO'].includes(State.cobSort) ? State.cobSort : 'ANTIGUEDAD';
    const cmpDocDateFolio = (a: any, b: any) => {
      const dCmp = (a.docDate || '9999').localeCompare(b.docDate || '9999');
      if (dCmp !== 0) return dCmp;
      const na = parseEntrefacFolio(a.docNumber);
      const nb = parseEntrefacFolio(b.docNumber);
      if (na !== null && nb !== null && na !== nb) return na - nb;
      return String(a.docNumber || '').localeCompare(String(b.docNumber || ''));
    };
    const filtered = State.receivables
      .filter((r: any) => {
        if (!cMap.has(r.clientCode)) return false;
        if (effectiveSerie !== 'ALL' && String(r.serie || '').trim().toUpperCase() !== effectiveSerie) return false;
        if (afterDocNum !== null) {
          const fNum = parseEntrefacFolio(r.docNumber);
          if (fNum === null || fNum <= afterDocNum) return false;
        }
        if (State.cobPeriod === 'DAY' && days.size && !days.has(r.docDate)) return false;
        if (State.cobPeriod === 'MONTH' && State.cobMonth && !r.docDate.startsWith(State.cobMonth)) return false;
        if (searchTokens.length) {
          const hay = norm(`${r.clientCode} ${r.clientName} ${cMap.get(r.clientCode) || ''} ${r.docNumber} ${r.reference || ''}`);
          if (!searchTokens.some((tok) => hay.includes(tok))) return false;
        }
        return true;
      })
      .sort((a: any, b: any) => {
        if (sortMode === 'CLIENTE') {
          const cCmp = String(a.clientCode || '').localeCompare(String(b.clientCode || ''));
          if (cCmp !== 0) return cCmp;
          return cmpDocDateFolio(a, b);
        }
        if (sortMode === 'ALFABETICO') {
          const na = String(cMap.get(a.clientCode) || a.clientName || '');
          const nb = String(cMap.get(b.clientCode) || b.clientName || '');
          const nCmp = na.localeCompare(nb, 'es', {sensitivity: 'base'});
          if (nCmp !== 0) return nCmp;
          return cmpDocDateFolio(a, b);
        }
        return cmpDocDateFolio(a, b);
      });
    const maxFolio = filtered.reduce((mx: number | null, r: any) => {
      const f = parseEntrefacFolio(r.docNumber);
      if (f === null) return mx;
      return mx === null || f > mx ? f : mx;
    }, null);

    const validKeys = new Set<string>(State.receivables.map((d: any) => cobDocKey(d)));
    State.cobSelectedKeys.forEach((k: string) => {
      if (!validKeys.has(k)) State.cobSelectedKeys.delete(k);
    });

    const gMap = new Map<string, any[]>();
    filtered.forEach((r: any) => {
      if (!gMap.has(r.clientCode)) gMap.set(r.clientCode, []);
      gMap.get(r.clientCode)!.push(r);
    });
    const basePeriodLabel = State.cobPeriod === 'ALL' ? 'Todas las fechas' : State.cobPeriod === 'MONTH' ? State.cobMonth : Array.from(days).map(formatDMY).join(', ');
    const periodLabel = afterDocNum !== null ? `${basePeriodLabel} · > ${afterDocNum}` : basePeriodLabel;
    const grouped = Array.from(gMap.entries()).map(([code, docs]) => {
      docs.sort(cmpDocDateFolio);
      const total = docs.reduce((s, d) => s + d.amount, 0);
      const name = cMap.get(code) || docs[0].clientName;
      const isMultiCliDocs = docs.length > 1;
      const waText =
        (isMultiCliDocs
          ? 'Estimado cliente, sus pedidos ya se encuentran surtidos, empacados y listos para despacho 📦🚚. Le comparto el detalle de las entregas:\n\n'
          : 'Estimado cliente, su pedido ya se encuentra surtido, empacado y listo para despacho 📦🚚. Le comparto el detalle de la entrega:\n\n') +
        `*${isMultiCliDocs ? 'Estado de entregas por cobrar' : 'Estado de entrega por cobrar'} · Refacciones MD*\nCliente: *${code} - ${name}*\nTotal (${docs.length} ${docs.length === 1 ? 'documento' : 'documentos'}): *${money(total)}*\n\n` +
        docs.map((d) => `• ${d.serie} *${d.docNumber}* (${formatDMY(d.docDate)}${d.reference ? ` | Ref: ${d.reference}` : ''}): *${money(d.amount)}*`).join('\n') +
        '\n\nQuedo atento a su comprobante de pago 💳 para validación de Finanzas y agilizar la salida de su mercancía.';
      const doc: ShareDocPayload = {
        title: 'Estado de Entregas por Cobrar',
        subtitle: `${code} · ${name}`,
        badge: `${docs.length} DOC(S)`,
        filenameBase: buildDocFilename('COB', code),
        text: waText,
        meta: [
          {label: 'Cliente', value: `${code} - ${name}`},
          {label: 'Período Consultado', value: periodLabel},
        ],
        kpis: [
          {label: 'Documentos', value: String(docs.length), tone: 'cyan'},
          {label: 'Total por Cobrar', value: money(total), tone: 'primary'},
        ],
        columns: [
          {header: 'Serie', align: 'left', widthWeight: 14},
          {header: 'Nº Doc', align: 'left', widthWeight: 15, mono: true},
          {header: 'Fecha', align: 'center', widthWeight: 15},
          {header: 'Referencia', align: 'left', widthWeight: 36, mono: true},
          {header: 'Importe', align: 'right', widthWeight: 20},
        ],
        rows: docs.map((d) => [d.serie, d.docNumber, formatDMY(d.docDate), d.reference || '—', money(d.amount)]),
        totalRow: {label: 'Total Saldo por Cobrar', value: money(total)},
        note: 'Ordenado del documento más antiguo al más reciente.',
      };
      return {code, name, docs, total, waText, doc};
    });
    const totalAmount = filtered.reduce((s: number, d: any) => s + d.amount, 0);
    const allWaText =
      `*Documentos por cobrar Refacciones MD (${periodLabel})*\nTotal: ${money(totalAmount)}\n\n` +
      filtered.map((r: any) => `${r.docNumber} | ${cMap.get(r.clientCode) || r.clientName} | ${money(r.amount)}`).join('\n');
    const allDoc: ShareDocPayload = {
      title: 'Concentrado de Documentos por Cobrar',
      subtitle: `Filtro: ${periodLabel} · Serie: ${effectiveSerie === 'ALL' ? 'Todas' : effectiveSerie}`,
      badge: `${filtered.length} DOCS`,
      filenameBase: buildDocFilename('COB', 'GENERAL'),
      text: allWaText,
      meta: [
        {label: 'Período', value: periodLabel},
        {label: 'Serie', value: effectiveSerie === 'ALL' ? 'Todas' : effectiveSerie},
      ],
      kpis: [
        {label: 'Clientes', value: String(grouped.length), tone: 'primary'},
        {label: 'Documentos', value: String(filtered.length), tone: 'cyan'},
        {label: 'Total General', value: money(totalAmount), tone: 'green'},
      ],
      columns: [
        {header: 'Serie', align: 'left', widthWeight: 13},
        {header: 'Entrega', align: 'left', widthWeight: 13, mono: true},
        {header: 'Cliente', align: 'left', widthWeight: 34},
        {header: 'Fecha', align: 'center', widthWeight: 13},
        {header: 'Referencia', align: 'left', widthWeight: 13, mono: true},
        {header: 'Monto', align: 'right', widthWeight: 14},
      ],
      rows: filtered.map((r: any) => [
        r.serie,
        r.docNumber,
        `${r.clientCode} · ${cMap.get(r.clientCode) || r.clientName}`,
        formatDMY(r.docDate),
        r.reference || '—',
        money(r.amount),
      ]),
      totalRow: {label: `Total General (${filtered.length} documentos)`, value: money(totalAmount)},
    };
    const simpleListText = buildSimpleDeliveryListText(filtered);
    State.cobRes = {grouped, allFiltered: filtered, totalAmount, periodLabel, allWaText, allDoc, simpleListText, afterDocNum, maxFolio};
    if (!silent) {
      renderTabContent();
      if (switchedToEntrefac) toast(`Corte aplicado en serie ENTREFAC (> ${afterDocNum})`);
    }
  }
  function addCobExtraSheet() {
    if (!State.cobRes || !State.cobRes.allFiltered.length) return toast('Aplica un filtro primero');
    const tabName = ('Día ' + (State.cobDays[0] || todayISO())).slice(0, 31);
    State.cobExtraSheets = State.cobExtraSheets.filter((s: any) => s.tabName !== tabName).concat([{tabName, rows: [...State.cobRes.allFiltered]}]);
    toast(`Agregado en hoja nueva: "${tabName}"`);
    renderTabContent();
  }
  async function exportCobConcentradoXlsx() {
    const base = State.cobRes && State.cobRes.allFiltered.length ? State.cobRes.allFiltered : State.receivables;
    if (!base.length) return toast('Sin documentos para exportar');
    const xlsxLib = await loadXlsxLib().catch(() => null);
    if (!xlsxLib) return toast('No se pudo cargar el módulo Excel');
    const wb = xlsxLib.utils.book_new();
    const toAoA = (rows: any[], title: string) => {
      const aoa: any[][] = [[title], [], ['Código de cliente', 'Nombre del cliente', 'Serie', 'Nº documento', 'Fecha de documento', 'Fecha de vencimiento', 'Importe', 'Referencia', 'Clase de documento', 'Asesor', 'Proforma']];
      let gt = 0;
      rows.forEach((d) => {
        gt += d.amount;
        aoa.push([d.clientCode, d.clientName, d.serie, d.docNumber, formatDMY(d.docDate), d.dueDate, d.amount, d.reference, d.docClass, d.advisor, d.proforma]);
      });
      aoa.push(['', '', '', 'TOTAL GENERAL', '', '', gt]);
      aoa.push([], [`Generado: ${nowStamp()} · Usuario: ${activeUserSignature()}`]);
      return aoa;
    };
    xlsxLib.utils.book_append_sheet(wb, xlsxLib.utils.aoa_to_sheet(toAoA(base, 'Concentrado Por Cobrar')), 'Concentrado');
    State.cobExtraSheets.forEach((s: any) => xlsxLib.utils.book_append_sheet(wb, xlsxLib.utils.aoa_to_sheet(toAoA(s.rows, s.tabName)), s.tabName));
    await saveWorkbookXlsx(wb, `${buildDocFilename('COB', 'GENERAL')}.xlsx`, xlsxLib);
  }
  function openCobMailTableModal(grpIdx: number) {
    const rows = grpIdx === -1 ? State.cobRes.allFiltered : State.cobRes.grouped[grpIdx].docs;
    const lbl = grpIdx === -1 ? 'Concentrado' : State.cobRes.grouped[grpIdx].code;
    const summary = buildCobGroupedSummary(rows);
    (window as any)._tmpMailHtml = summary.emailHtmlTable;
    (window as any)._tmpMailPlain = summary.plainText;
    (window as any)._tmpMailRes = summary.mailRes;
    openModal(`<div class="sec-head"><h3 class="sec-title">Tabla para Correo · ${esc(lbl)}</h3><button class="btn btn-sec btn-sm" onclick="closeModal()">✕</button></div>
      <div class="tbl-wrap" style="margin-bottom:10px">${summary.previewHtmlTable}</div>
      <div class="grid-2">
        <button class="btn btn-pri btn-sm" onclick="copyHtmlTable(window._tmpMailPlain, window._tmpMailHtml)">📋 Copiar Tabla</button>
        <button type="button" class="btn btn-purple btn-sm" onclick="sendMailTableToOutlook(window._tmpMailRes)">✉️ Enviar Outlook</button>
      </div>`);
  }
  function buildMailTable(keepScroll = false, keepFocus = false, silent = false) {
    const rawLines = String(State.mailPaste || '')
      .trim()
      .split(/\r?\n/)
      .map((l) => l.trimEnd())
      .filter((l) => l.trim().length > 0);
    if (!rawLines.length) {
      if (!silent) toast('Pega las filas primero');
      return;
    }

    const parsedCols: string[][] = [];
    for (const line of rawLines) {
      const cols = line.includes('\t') ? line.split('\t') : line.split(/\s{2,}/);
      const cleaned = cols.map((c) => c.trim());
      if (
        cleaned.length === 1 &&
        parsedCols.length > 0 &&
        !/^C\d+/i.test(cleaned[0]) &&
        !norm(cleaned[0]).includes('codigo')
      ) {
        const prev = parsedCols[parsedCols.length - 1];
        if (prev.length >= 7 && !prev[prev.length - 1]) {
          prev[prev.length - 1] = cleaned[0];
          continue;
        }
        if (prev.length === 7 && /^[\$\-\d,.]+$/.test(prev[6])) {
          prev.push(cleaned[0]);
          continue;
        }
      }
      if (cleaned.some(Boolean)) parsedCols.push(cleaned);
    }
    if (!parsedCols.length) {
      if (!silent) toast('Pega las filas primero');
      return;
    }

    const firstCell = norm(parsedCols[0][0]);
    const data = firstCell.includes('codigo de cliente') || firstCell === 'codigo' ? parsedCols.slice(1) : parsedCols;
    if (!data.length) {
      if (!silent) toast('No se encontraron filas de datos');
      return;
    }

    const hdrs = ['Código de cliente', 'Nombre del cliente', 'Serie', 'Nº documento', 'Fecha de documento', 'Importe', 'Referencia'];
    let sum = 0;
    const excelRows: any[][] = [];
    const rows = data.map((r: string[]) => {
      let impRaw = r[6];
      let refRaw = r[7];
      if (r.length <= 7) {
        const c5 = String(r[5] || '').trim();
        const looksLikeAmt = /^\$|\.\d{2}$/.test(c5) && !/^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}$/.test(c5);
        if (looksLikeAmt) {
          impRaw = c5;
          refRaw = r[6];
        } else if (r.length === 7 && !impRaw && r[5]) {
          impRaw = r[5];
          refRaw = r[6];
        }
      }
      const imp = numVal(impRaw || '0');
      sum += imp;
      const code = (r[0] || '').trim();
      const name = (r[1] || '').trim();
      const serie = (r[2] || '').trim();
      const docNum = (r[3] || '').trim();
      const docDate = (r[4] || '').trim();
      const ref = (refRaw || '').trim();
      excelRows.push([code, name, serie, docNum, docDate, imp, ref]);
      return [code, name, serie, docNum, docDate, money(imp), ref];
    });

    const previewBodyHtml = rows
      .map((r: string[], ri: number) => {
        const tr = `<tr>${r.map((c, ci) => `<td class="${ci === 5 ? 'num' : ''}">${esc(c)}</td>`).join('')}</tr>`;
        const sub =
          State.mailPayMode === 'PER_DOC'
            ? `<tr class="md-sub-row"><td colspan="5" class="num">SUBTOTAL ENTREGA ${esc(r[3] || String(ri + 1))}</td><td class="num">${esc(r[5])}</td><td></td></tr>`
            : '';
        return tr + sub;
      })
      .join('');

    const fLbl = State.mailPayMode === 'PER_DOC' ? `TOTAL GENERAL (${rows.length} PAGOS)` : 'TOTAL UN SOLO PAGO';
    const previewHeadersHtml = hdrs
      .map((h, i) => {
        const cls = [i === 0 || i === 4 ? 'th-clip' : '', i === 5 ? 'num' : ''].filter(Boolean).join(' ');
        return `<th${cls ? ` class="${cls}"` : ''} title="${esc(h)}">${esc(h)}</th>`;
      })
      .join('');
    const htmlTable = `<table class="md-table md-mail-table"><thead><tr>${previewHeadersHtml}</tr></thead><tbody>${previewBodyHtml}</tbody><tfoot><tr><td colspan="5" class="num">${fLbl}</td><td class="num">${money(sum)}</td><td></td></tr></tfoot></table>`;

    const thStyle = 'background-color:#091E3A;color:#FFFFFF;padding:8px 10px;border:1px solid #1D375A;font-family:Arial,sans-serif;font-size:12px;font-weight:700;white-space:nowrap;';
    const tdStyle = 'padding:7px 10px;border:1px solid #CBD5E1;font-family:Arial,sans-serif;font-size:12px;color:#10223B;white-space:nowrap;';
    const emailBodyHtml = rows
      .map((r: string[], ri: number) => {
        const rowBgHex = ri % 2 === 1 ? '#F6F8FB' : '#FFFFFF';
        const rowBg = `background-color:${rowBgHex};`;
        const tr = `<tr bgcolor="${rowBgHex}">${r.map((c, ci) => `<td bgcolor="${rowBgHex}" style="${tdStyle}${rowBg}${ci === 5 ? 'text-align:right;font-weight:600;' : 'text-align:left;'}">${esc(c)}</td>`).join('')}</tr>`;
        const sub =
          State.mailPayMode === 'PER_DOC'
            ? `<tr bgcolor="#E0F2FE"><td colspan="5" bgcolor="#E0F2FE" style="${tdStyle}background-color:#E0F2FE;color:#0847A6;font-weight:700;text-align:right;">SUBTOTAL ENTREGA ${esc(r[3] || String(ri + 1))}</td><td bgcolor="#E0F2FE" style="${tdStyle}background-color:#E0F2FE;color:#0847A6;font-weight:700;text-align:right;">${esc(r[5])}</td><td bgcolor="#E0F2FE" style="${tdStyle}background-color:#E0F2FE;"></td></tr>`
            : '';
        return tr + sub;
      })
      .join('');
    const emailHtmlTable = `<table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:12px;border:1px solid #1D375A;"><thead><tr bgcolor="#091E3A">${hdrs.map((h, i) => `<th bgcolor="#091E3A" style="${thStyle}text-align:${i === 5 ? 'right' : 'left'};">${esc(h)}</th>`).join('')}</tr></thead><tbody>${emailBodyHtml}</tbody><tfoot><tr bgcolor="#E0F2FE"><td colspan="5" bgcolor="#E0F2FE" style="${tdStyle}background-color:#E0F2FE;font-weight:800;text-align:right;">${fLbl}</td><td bgcolor="#E0F2FE" style="${tdStyle}background-color:#E0F2FE;font-weight:800;text-align:right;">${money(sum)}</td><td bgcolor="#E0F2FE" style="${tdStyle}background-color:#E0F2FE;"></td></tr></tfoot></table>`;

    const plainText = [hdrs.join('\t'), ...rows.map((r: string[]) => r.join('\t')), `\t\t\t\t${fLbl}\t${money(sum)}`].join('\n');
    const simpleListText = rows
      .map((r: string[]) => {
        const doc = String(r[3] || '').trim();
        const cli = String(r[1] || r[0] || '').trim();
        return doc && cli ? `${doc} - ${cli}` : doc || cli;
      })
      .filter(Boolean)
      .join('\n');
    State.mailRes = {rows, excelRows, footerLabel: fLbl, total: sum, htmlTable, emailHtmlTable, plainText, simpleListText, hdrs};
    if (silent) return;
    if (keepFocus) {
      const bar = document.getElementById('mailSummaryBarArea');
      const area = document.getElementById('mailDocPickArea');
      const prev = document.getElementById('mailPreviewArea');
      if (bar) bar.innerHTML = renderMailSummaryBarHtml();
      if (area) area.innerHTML = renderMailDocPickHtml();
      if (prev) prev.innerHTML = renderMailPreviewHtml();
      scheduleWorkspaceSave();
    } else if (keepScroll) {
      preserveScrollRender();
    } else {
      renderTabContent();
    }
  }
  async function copyHtmlTable(plain: string, html: string) {
    const copied = await copyRichHtmlToClipboard(html, plain);
    if (copied === 'html') return toast('Tabla HTML copiada con formato — pégala en tu correo');
    copyText(plain, 'Tabla copiada al portapapeles');
  }
  function buildOutlookSubject(mr: any) {
    const clients = Array.from(
      new Set<string>(
        (mr.rows || [])
          .map((r: string[]) => `${r[0] || ''} ${r[1] || ''}`.trim())
          .filter(Boolean),
      ),
    );
    const cliTag = clients.length === 1 ? clients[0] : clients.length > 1 ? `${clients.length} clientes` : 'Documentos';
    return `Comprobante de pago · Validación y facturación (${cliTag} · ${mr.rows.length} ${mr.rows.length === 1 ? 'doc' : 'docs'} · ${money(mr.total)})`;
  }
  function buildOutlookIntro(mr: any) {
    const clients = Array.from(
      new Set<string>(
        (mr.rows || [])
          .map((r: string[]) => `${r[0] || ''} ${r[1] || ''}`.trim())
          .filter(Boolean),
      ),
    );
    const clientSegment =
      clients.length === 1
        ? `del cliente ${clients[0]} `
        : clients.length > 1
          ? `de los clientes ${clients.join(', ')} `
          : '';
    const line = `Adjunto comprobante de pago ${clientSegment}para la validación y facturación de los siguientes documentos:`;
    return {
      introPlain: `Buen día\n\n${line}\n\n`,
      introImagePlain: `Buen día\n\n${line}`,
      introOnlyHtml: `<div style="font-family:Arial,sans-serif;font-size:13px;color:#10223B;line-height:1.5;"><p style="margin:0 0 12px 0;">Buen día</p><p style="margin:0 0 14px 0;">${esc(line)}</p></div>`,
    };
  }
  const MAIL_PAY_METHODS = ['Transferencia', 'Efectivo', 'T/E', 'Otra'] as const;

  function computeMailLogTotal(entry: any): number {
    return (entry?.items || []).reduce((s: number, it: any) => s + (Number(it?.amount) || 0), 0);
  }
  function formatMailPayMethod(entry: any): string {
    const base = String(entry?.payMethod || 'Transferencia').trim();
    const note = String(entry?.payMethodNote || '').trim();
    return base === 'Otra' && note ? `Otra (${note})` : base;
  }
  function mailPayBadgeClass(method: string): string {
    const m = String(method || '').toLowerCase();
    if (m.includes('transfer')) return 'b-info';
    if (m.includes('efectivo')) return 'b-ok';
    if (m.includes('t/e')) return 'b-purple';
    return 'b-warn';
  }
  function nextMailLogId(): string {
    let seq = Math.max(1, Number(State.mailLogMeta?.seq) || 1);
    const existing = new Set((State.mailLog || []).map((e: any) => e.id));
    let id = `ENV-${String(seq).padStart(4, '0')}`;
    while (existing.has(id)) {
      seq++;
      id = `ENV-${String(seq).padStart(4, '0')}`;
    }
    State.mailLogMeta.seq = seq + 1;
    return id;
  }
  function persistMailLog(markPending = true) {
    if (markPending) State.mailLogMeta.pendingSync = true;
    saveKey(LS_KEYS.MAIL_LOG, State.mailLog);
    saveKey(LS_KEYS.MAIL_LOG_META, State.mailLogMeta);
  }
  function refreshMailLogAreaOnly() {
    const el = document.getElementById('mailLogArea');
    if (el) el.innerHTML = renderMailLogPanelHtml();
    if (document.getElementById('finAlertsArea') || document.getElementById('envAlertsArea')) {
      renderTabContent();
    }
  }
  function refreshMailLogListOnly() {
    const listWrap = document.getElementById('mailLogListArea');
    if (!listWrap) {
      refreshMailLogAreaOnly();
      return;
    }
    const {filtered, fDocs, fTotal, hasFilters, listHtml} = buildMailLogDynamicData();
    const kpiEnv = document.getElementById('mailLogKpiEnv');
    const kpiDocs = document.getElementById('mailLogKpiDocs');
    const kpiTot = document.getElementById('mailLogKpiTot');
    const clearWrap = document.getElementById('mailLogClearBtnWrap');
    if (kpiEnv) kpiEnv.textContent = String(filtered.length);
    if (kpiDocs) kpiDocs.textContent = String(fDocs);
    if (kpiTot) kpiTot.textContent = money(fTotal);
    if (clearWrap) {
      clearWrap.innerHTML = hasFilters
        ? `<button type="button" class="btn btn-sec btn-sm" style="width:100%;margin-bottom:8px" onclick="clearMailLogFilters()">✕ Limpiar filtros del concentrado</button>`
        : '';
    }
    listWrap.innerHTML = listHtml;
  }
  function extractMailResItems(mr: any): any[] {
    const exRows = Array.isArray(mr?.excelRows) ? mr.excelRows : [];
    const txRows = Array.isArray(mr?.rows) ? mr.rows : [];
    const count = Math.max(exRows.length, txRows.length);
    const items: any[] = [];
    for (let i = 0; i < count; i++) {
      const er = exRows[i];
      const tr = txRows[i];
      const src = er || tr || [];
      items.push({
        clientCode: String(src[0] ?? '').trim(),
        clientName: String(src[1] ?? '').trim(),
        serie: String(src[2] ?? '').trim(),
        docNumber: String(src[3] ?? '').trim(),
        docDate: String(src[4] ?? '').trim(),
        amount: typeof er?.[5] === 'number' ? er[5] : numVal(src[5]),
        reference: String(src[6] ?? '').trim(),
      });
    }
    return items;
  }
  function recordMailDispatch(mr: any, payMethod: string, payMethodNote: string, notes: string) {
    const items = extractMailResItems(mr);
    if (!items.length) return null;
    const now = new Date();
    const date = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
    const time = `${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
    const validMethod = MAIL_PAY_METHODS.includes(payMethod as any) ? payMethod : 'Transferencia';
    const entry = {
      id: nextMailLogId(),
      date,
      time,
      user: State.auth?.username || State.auth?.fullName || 'Usuario',
      payMethod: validMethod,
      payMethodNote: validMethod === 'Otra' ? String(payMethodNote || '').trim() : '',
      payMode: State.mailPayMode === 'PER_DOC' ? 'PER_DOC' : 'SINGLE',
      notes: String(notes || '').trim(),
      driveSynced: false,
      updatedAt: now.toISOString(),
      items,
    };
    State.mailLogMeta.lastPayMethod = validMethod;
    State.mailLog.unshift(entry);
    persistMailLog(true);
    reconcileAsesorLedger(true);
    refreshMailLogAreaOnly();
    void backupMailLogToDrive(true);
    void syncAsesorLedgerWithCloud(true);
    return entry;
  }
  const FINANCE_SLA_HOURS = 24;
  const WAREHOUSE_OPTIMAL_HOURS = 24;
  const WAREHOUSE_ALERT_HOURS = 48;
  const mxHolidayCache = new Map<number, Set<string>>();

  function pad2(n: number): string {
    return String(n).padStart(2, '0');
  }
  function nthMondayISO(year: number, month0: number, nth: number): string {
    const first = new Date(year, month0, 1);
    const offset = (8 - first.getDay()) % 7;
    const day = 1 + offset + (nth - 1) * 7;
    return `${year}-${pad2(month0 + 1)}-${pad2(day)}`;
  }
  function getMexicoOfficialHolidays(year: number): Set<string> {
    const cached = mxHolidayCache.get(year);
    if (cached) return cached;
    const s = new Set<string>([
      `${year}-01-01`, // Año Nuevo
      nthMondayISO(year, 1, 1), // 1er lunes de febrero (Constitución)
      nthMondayISO(year, 2, 3), // 3er lunes de marzo (Benito Juárez)
      `${year}-05-01`, // Día del Trabajo
      `${year}-09-16`, // Día de la Independencia
      nthMondayISO(year, 10, 3), // 3er lunes de noviembre (Revolución)
      `${year}-12-25`, // Navidad
    ]);
    if (year >= 2024 && (year - 2024) % 6 === 0) {
      s.add(`${year}-10-01`); // Transmisión del Poder Ejecutivo Federal
    }
    mxHolidayCache.set(year, s);
    return s;
  }
  function calcBusinessHoursBetween(startMs: number, endMs: number, schedule: 'FINANCE' | 'WAREHOUSE'): number {
    if (!Number.isFinite(startMs) || !Number.isFinite(endMs) || endMs <= startMs) return 0;
    let totalMs = 0;
    const cursor = new Date(startMs);
    cursor.setHours(0, 0, 0, 0);
    const endDay = new Date(endMs);
    endDay.setHours(0, 0, 0, 0);
    let guard = 0;
    while (cursor.getTime() <= endDay.getTime() && guard < 3660) {
      guard++;
      const y = cursor.getFullYear();
      const m = cursor.getMonth();
      const d = cursor.getDate();
      const dow = cursor.getDay();
      if (dow >= 1 && dow <= 5) {
        const iso = `${y}-${pad2(m + 1)}-${pad2(d)}`;
        if (!getMexicoOfficialHolidays(y).has(iso)) {
          const endHour = schedule === 'WAREHOUSE' && dow === 5 ? 14 : 18;
          const winStart = new Date(y, m, d, 8, 0, 0, 0).getTime();
          const winEnd = new Date(y, m, d, endHour, 0, 0, 0).getTime();
          const ovStart = Math.max(startMs, winStart);
          const ovEnd = Math.min(endMs, winEnd);
          if (ovEnd > ovStart) totalMs += ovEnd - ovStart;
        }
      }
      cursor.setDate(d + 1);
    }
    return totalMs / 3600000;
  }
  function formatEffectiveHours(hrs: number): string {
    if (!Number.isFinite(hrs) || hrs <= 0) return '0h';
    if (hrs < 1) return `${Math.max(1, Math.round(hrs * 60))}m`;
    const rounded = Math.round(hrs * 10) / 10;
    return Number.isInteger(rounded) ? `${rounded}h` : `${rounded.toFixed(1)}h`;
  }
  function getMailLogStartMs(e: any): number {
    const dStr = String(e?.date || '').trim();
    const tStr = String(e?.time || '').trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(dStr)) {
      const [y, m, d] = dStr.split('-').map(Number);
      const tm = tStr.match(/^(\d{1,2}):(\d{2})/);
      const hh = tm ? Number(tm[1]) : 8;
      const mm = tm ? Number(tm[2]) : 0;
      return new Date(y, m - 1, d, hh, mm, 0, 0).getTime();
    }
    if (e?.updatedAt) return new Date(e.updatedAt).getTime();
    return NaN;
  }
  function getMailLogElapsedHours(e: any, schedule: 'FINANCE' | 'WAREHOUSE' = 'FINANCE', endMsOverride?: number): {hours: number; label: string} {
    const startMs = getMailLogStartMs(e);
    const endMs = endMsOverride !== undefined ? endMsOverride : Date.now();
    const hrs = calcBusinessHoursBetween(startMs, endMs, schedule);
    return {hours: hrs, label: `${formatEffectiveHours(hrs)} háb.`};
  }
  function getMailLogFinanceSla(e: any): {
    status: 'CONFIRMED' | 'OVERDUE' | 'PENDING';
    overdue: boolean;
    hours: number;
    hoursLabel: string;
    badgeCls: string;
    badgeText: string;
    excelText: string;
  } {
    const {hours, label} = getMailLogElapsedHours(e, 'FINANCE');
    if (e?.finConfirmed) {
      return {
        status: 'CONFIRMED',
        overdue: false,
        hours,
        hoursLabel: label,
        badgeCls: 'b-ok',
        badgeText: '✓ Finanzas',
        excelText: 'Confirmado',
      };
    }
    if (hours >= FINANCE_SLA_HOURS) {
      return {
        status: 'OVERDUE',
        overdue: true,
        hours,
        hoursLabel: label,
        badgeCls: 'b-err',
        badgeText: `⚠️ +${label} sin confirmar`,
        excelText: 'ALERTA +24h háb.',
      };
    }
    return {
      status: 'PENDING',
      overdue: false,
      hours,
      hoursLabel: label,
      badgeCls: 'b-warn',
      badgeText: `⏳ Pend. (${label})`,
      excelText: 'Pendiente (<24h háb.)',
    };
  }
  function copyOverdueFinanceFollowUp(entryId = '') {
    const list = (State.mailLog || []).filter((e: any) => {
      if (entryId && e.id !== entryId) return false;
      return getMailLogFinanceSla(e).overdue;
    });
    if (!list.length) return toast('No hay envíos pendientes con más de 24 h hábiles');
    const lines = [
      '*Seguimiento de Confirmación de Pago · Finanzas (+24h hábiles)*',
      `Asesor: ${formatActiveAdvisorLabel()}`,
      `Horario considerado: L–V 8:00 a 18:00 (excluye festivos oficiales)`,
      `Fecha revisión: ${nowStamp()}`,
      '',
      ...list.map((e: any, idx: number) => {
        const items = Array.isArray(e.items) ? e.items : [];
        const sla = getMailLogFinanceSla(e);
        const tot = computeMailLogTotal(e);
        const cli = Array.from(new Set(items.map((it: any) => `${it.clientCode} ${it.clientName}`.trim()).filter(Boolean))).join(', ');
        const docs = items.map((it: any) => String(it.docNumber || '').trim()).filter(Boolean).join(', ');
        return `${idx + 1}. *${e.id}* (${formatDMY(e.date)} ${e.time || ''} · ${sla.hoursLabel}) — ${cli} | Entregas: *${docs}* | *${money(tot)}* (${formatMailPayMethod(e)})`;
      }),
      '',
      'Favor de apoyarnos confirmando la acreditación para dar seguimiento y liberación del embarque.',
    ];
    copyText(lines.join('\n'), entryId ? `Seguimiento de ${entryId} copiado` : `Seguimiento de ${list.length} envío(s) +24h háb. copiado`);
  }

  interface ShipmentDeliveryRange {
    min: number;
    max: number;
    clientCode: string;
    shipment: any;
  }
  interface ShipmentDeliveryIndex {
    exactMap: Map<string, any>;
    ranges: ShipmentDeliveryRange[];
  }
  function extractDeliveryRefsFromText(raw: any): {exact: string[]; ranges: Array<{min: number; max: number}>} {
    const exactSet = new Set<string>();
    const ranges: Array<{min: number; max: number}> = [];
    const txt = String(raw ?? '').toUpperCase().replace(/\u00a0/g, ' ').trim();
    if (!txt) return {exact: [], ranges};
    // Omitir prefijos PL-xxxxxx (picking list) para evitar cruces erróneos con folios de entrega
    const cleaned = txt.replace(/\bPL[-\s]*\d+\b/g, ' ');
    const rangeRe = /\bE[-\s]*(\d{5,8})\s*[-–]\s*(\d{5,8})\b/g;
    let rm: RegExpExecArray | null;
    while ((rm = rangeRe.exec(cleaned)) !== null) {
      const a = Number(rm[1]);
      const b = Number(rm[2]);
      exactSet.add(rm[1]);
      exactSet.add(rm[2]);
      if (Number.isFinite(a) && Number.isFinite(b) && b > a && b - a <= 25) {
        ranges.push({min: a, max: b});
      }
    }
    const numRe = /\b(\d{5,8})\b/g;
    let nm: RegExpExecArray | null;
    while ((nm = numRe.exec(cleaned)) !== null) {
      exactSet.add(nm[1]);
    }
    return {exact: Array.from(exactSet), ranges};
  }
  let _cachedDelivIdxRef: {src: any[] | null; len: number; stamp: string; idx: ShipmentDeliveryIndex | null} = {
    src: null,
    len: -1,
    stamp: '',
    idx: null,
  };
  function buildShipmentDeliveryIndex(shipments?: any[]): ShipmentDeliveryIndex {
    const list = Array.isArray(shipments) ? shipments : Array.isArray(State.shipments) ? State.shipments : [];
    const useCache = !shipments;
    const stamp = String(State.meta?.envMeta || '');
    if (useCache && _cachedDelivIdxRef.idx && _cachedDelivIdxRef.src === list && _cachedDelivIdxRef.len === list.length && _cachedDelivIdxRef.stamp === stamp) {
      return _cachedDelivIdxRef.idx;
    }
    const exactMap = new Map<string, any>();
    const ranges: ShipmentDeliveryRange[] = [];
    const putBest = (key: string, sh: any) => {
      const prev = exactMap.get(key);
      if (!prev) {
        exactMap.set(key, sh);
        return;
      }
      const prevDt = excelDateToISO(prev.shipDate || '');
      const curDt = excelDateToISO(sh.shipDate || '');
      if (curDt && (!prevDt || curDt >= prevDt)) exactMap.set(key, sh);
    };
    list.forEach((sh: any) => {
      const rawRef = String(sh.deliveryRef || '').trim() || String(sh.reference || '').trim();
      if (!rawRef) return;
      const {exact, ranges: rs} = extractDeliveryRefsFromText(rawRef);
      exact.forEach((tok) => putBest(tok, sh));
      const cli = String(sh.clientCode || '').trim().toUpperCase();
      rs.forEach((rg) => ranges.push({min: rg.min, max: rg.max, clientCode: cli, shipment: sh}));
    });
    const built = {exactMap, ranges};
    if (useCache) {
      _cachedDelivIdxRef = {src: list, len: list.length, stamp, idx: built};
    }
    return built;
  }
  function findShipmentForDelivery(docNumber: any, clientCode: any, idx: ShipmentDeliveryIndex): any | null {
    const raw = String(docNumber ?? '').trim().toUpperCase();
    const digitsOnly = raw.replace(/[^0-9]/g, '');
    if (digitsOnly) {
      const hit = idx.exactMap.get(digitsOnly);
      if (hit) return hit;
    }
    const cleanAlpha = raw.replace(/[^A-Z0-9]/g, '');
    if (cleanAlpha) {
      const hit = idx.exactMap.get(cleanAlpha);
      if (hit) return hit;
    }
    if (/^\d{5,8}$/.test(digitsOnly)) {
      const n = Number(digitsOnly);
      const cli = String(clientCode || '').trim().toUpperCase();
      for (const rg of idx.ranges) {
        if (n >= rg.min && n <= rg.max && (!cli || !rg.clientCode || rg.clientCode === cli)) {
          return rg.shipment;
        }
      }
    }
    return null;
  }
  function getShipReportEndMs(shipIso: string): number {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(shipIso)) return Date.now();
    const [y, m, d] = shipIso.split('-').map(Number);
    const dt = new Date(y, m - 1, d, 0, 0, 0, 0);
    const endHour = dt.getDay() === 5 ? 14 : 18;
    return new Date(y, m - 1, d, endHour, 0, 0, 0).getTime();
  }
  function getMailLogGuideSla(e: any, index?: ShipmentDeliveryIndex) {
    const idx = index || buildShipmentDeliveryIndex();
    const items = Array.isArray(e?.items) ? e.items : [];
    const matchedItems: Array<{docNumber: string; guide: string; carrier: string; shipDate: string}> = [];
    const missingItems: Array<{docNumber: string; clientName: string}> = [];
    items.forEach((it: any) => {
      const doc = String(it.docNumber || '').trim();
      if (!doc) return;
      const sh = findShipmentForDelivery(doc, it.clientCode, idx);
      if (sh) {
        matchedItems.push({
          docNumber: doc,
          guide: String(sh.guide || sh.tracking || '').trim(),
          carrier: String(sh.carrier || '').trim(),
          shipDate: excelDateToISO(sh.shipDate || ''),
        });
      } else {
        missingItems.push({docNumber: doc, clientName: String(it.clientName || '').trim()});
      }
    });
    const totalDocs = matchedItems.length + missingItems.length;
    const allMatched = totalDocs > 0 && missingItems.length === 0;
    const someMatched = matchedItems.length > 0 && missingItems.length > 0;
    const latestShipDate = matchedItems.reduce((acc, m) => (m.shipDate && m.shipDate > acc ? m.shipDate : acc), '');
    const endMs = allMatched && latestShipDate ? getShipReportEndMs(latestShipDate) : undefined;
    const {hours, label} = getMailLogElapsedHours(e, 'WAREHOUSE', endMs);

    if (allMatched) {
      return {
        status: 'DONE' as const,
        overdue: false,
        warning: false,
        hours,
        hoursLabel: label,
        matchedItems,
        missingItems,
        totalDocs,
        someMatched: false,
        latestShipDate,
        badgeCls: 'b-ok',
        badgeText: `✓ Guía generada`,
      };
    }
    if (hours > WAREHOUSE_ALERT_HOURS) {
      return {
        status: 'OVERDUE_48' as const,
        overdue: true,
        warning: false,
        hours,
        hoursLabel: label,
        matchedItems,
        missingItems,
        totalDocs,
        someMatched,
        latestShipDate,
        badgeCls: 'b-err',
        badgeText: `🚨 +${label} sin guía`,
      };
    }
    if (hours > WAREHOUSE_OPTIMAL_HOURS) {
      return {
        status: 'WARN_24_48' as const,
        overdue: false,
        warning: true,
        hours,
        hoursLabel: label,
        matchedItems,
        missingItems,
        totalDocs,
        someMatched,
        latestShipDate,
        badgeCls: 'b-warn',
        badgeText: `⚠️ ${label} (24–48h)`,
      };
    }
    return {
      status: 'PENDING_24' as const,
      overdue: false,
      warning: false,
      hours,
      hoursLabel: label,
      matchedItems,
      missingItems,
      totalDocs,
      someMatched,
      latestShipDate,
      badgeCls: 'b-info',
      badgeText: `⏳ ${label} (≤24h)`,
    };
  }
  function copyPendingGuidesFollowUp(entryId = '') {
    const idx = buildShipmentDeliveryIndex();
    const list = (State.mailLog || []).filter((e: any) => {
      if (!e?.finConfirmed) return false;
      if (entryId && e.id !== entryId) return false;
      const g = getMailLogGuideSla(e, idx);
      if (entryId) return g.status !== 'DONE';
      return g.status === 'OVERDUE_48' || g.status === 'WARN_24_48';
    });
    if (!list.length) return toast('No hay entregas confirmadas pendientes fuera de 24 h hábiles');
    const lines = [
      '*Seguimiento de Guías Pendientes · Almacén*',
      `Asesor: ${formatActiveAdvisorLabel()}`,
      `Horario Almacén: L–J 8:00–18:00 · Vie 8:00–14:00 (excluye festivos oficiales)`,
      `Fecha revisión: ${nowStamp()}`,
      '',
      ...list.map((e: any, i: number) => {
        const items = Array.isArray(e.items) ? e.items : [];
        const g = getMailLogGuideSla(e, idx);
        const tot = computeMailLogTotal(e);
        const cli = Array.from(new Set(items.map((it: any) => `${it.clientCode} ${it.clientName}`.trim()).filter(Boolean))).join(', ');
        const missDocs = g.missingItems.map((m) => m.docNumber).join(', ');
        const tag = g.status === 'OVERDUE_48' ? 'ALERTA +48h' : g.status === 'WARN_24_48' ? '24–48h' : '≤24h';
        return `${i + 1}. *${e.id}* [${tag} · ${g.hoursLabel}] — ${cli} | Entregas sin guía: *${missDocs}* | *${money(tot)}*`;
      }),
      '',
      'Estos pagos ya fueron confirmados por Finanzas. Favor de apoyarnos con la generación de guías en el reporte de las 6:00 p.m.',
    ];
    copyText(lines.join('\n'), entryId ? `Seguimiento de guía ${entryId} copiado` : `Seguimiento de ${list.length} pedido(s) sin guía copiado`);
  }
  function getFilteredMailLogEntries(): any[] {
    const fMonth = String(State.mailLogFilterMonth || 'ALL').trim();
    const fDate = String(State.mailLogFilterDate || '').trim();
    const fCli = norm(State.mailLogFilterClient || '');
    const fDoc = norm(State.mailLogFilterDoc || '');
    const fFin = String(State.mailLogFilterFin || 'ALL').toUpperCase();
    return (State.mailLog || [])
      .filter((e: any) => {
        const eDate = String(e.date || '');
        const eMonth = eDate.slice(0, 7);
        if (fMonth && fMonth !== 'ALL' && eMonth !== fMonth) return false;
        if (fDate && eDate !== fDate) return false;
        if (fCli) {
          const hitCli = (e.items || []).some((it: any) => norm(`${it.clientCode} ${it.clientName}`).includes(fCli));
          if (!hitCli) return false;
        }
        if (fDoc) {
          const hitDoc = (e.items || []).some((it: any) => norm(`${it.docNumber} ${it.reference} ${it.serie}`).includes(fDoc)) || norm(e.id).includes(fDoc);
          if (!hitDoc) return false;
        }
        if (fFin && fFin !== 'ALL') {
          const sla = getMailLogFinanceSla(e);
          if (sla.status !== fFin) return false;
        }
        return true;
      })
      .sort((a: any, b: any) => `${b.date || ''} ${b.time || ''} ${b.id || ''}`.localeCompare(`${a.date || ''} ${a.time || ''} ${a.id || ''}`));
  }
  function buildMailLogWorkbook(xlsxLib: any) {
    const wb = xlsxLib.utils.book_new();
    const entries = [...(State.mailLog || [])].sort((a: any, b: any) =>
      `${a.date || ''} ${a.time || ''} ${a.id || ''}`.localeCompare(`${b.date || ''} ${b.time || ''} ${b.id || ''}`),
    );
    const resumenHdr = [
      'ID Envío',
      'Fecha',
      'Hora',
      'Mes',
      'Usuario',
      'Método de Pago',
      'Detalle Método',
      'Modalidad',
      'Clientes',
      'Entregas',
      'No. Docs',
      'Total',
      'Notas',
      'Respaldo Drive',
      'Confirmación Finanzas',
      'Horas Transcurridas',
      'Fecha Corte Finanzas',
      'Ref. Finanzas',
    ];
    const resumenRows: any[][] = [resumenHdr];
    const detalleHdr = [
      'ID Envío',
      'Fecha',
      'Hora',
      'Mes',
      'Usuario',
      'Método de Pago',
      'Detalle Método',
      'Modalidad',
      'Código Cliente',
      'Cliente',
      'Serie',
      'Entrega',
      'Fecha Doc.',
      'Importe',
      'Referencia',
      'Notas Envío',
      'Confirmación Finanzas',
      'Horas Transcurridas',
      'Fecha Corte Finanzas',
      'Ref. Finanzas',
    ];
    const detalleRows: any[][] = [detalleHdr];
    let grandTotal = 0;

    entries.forEach((e: any) => {
      const items = Array.isArray(e.items) ? e.items : [];
      const tot = computeMailLogTotal(e);
      grandTotal += tot;
      const eDate = String(e.date || '');
      const eMonth = eDate.slice(0, 7);
      const modeLbl = e.payMode === 'PER_DOC' ? 'Un pago por entrega' : 'Un solo pago';
      const clientsLabel = Array.from(new Set(items.map((it: any) => `${it.clientCode} ${it.clientName}`.trim()).filter(Boolean))).join(', ');
      const docsLabel = items.map((it: any) => String(it.docNumber || '').trim()).filter(Boolean).join(', ');
      const sla = getMailLogFinanceSla(e);
      resumenRows.push([
        e.id || '',
        eDate,
        e.time || '',
        eMonth,
        e.user || '',
        e.payMethod || 'Transferencia',
        e.payMethodNote || '',
        modeLbl,
        clientsLabel,
        docsLabel,
        items.length,
        tot,
        e.notes || '',
        e.driveSynced ? 'Respaldado' : 'Pendiente',
        sla.excelText,
        sla.hours,
        e.finCutDate || '',
        e.finRef || '',
      ]);
      items.forEach((it: any) => {
        detalleRows.push([
          e.id || '',
          eDate,
          e.time || '',
          eMonth,
          e.user || '',
          e.payMethod || 'Transferencia',
          e.payMethodNote || '',
          modeLbl,
          it.clientCode || '',
          it.clientName || '',
          it.serie || '',
          it.docNumber || '',
          it.docDate || '',
          Number(it.amount) || 0,
          it.reference || '',
          e.notes || '',
          sla.excelText,
          sla.hours,
          e.finCutDate || '',
          e.finRef || '',
        ]);
      });
    });

    const wsResumen = xlsxLib.utils.aoa_to_sheet(resumenRows);
    wsResumen['!autofilter'] = {ref: `A1:R${Math.max(1, resumenRows.length)}`};
    wsResumen['!cols'] = [
      {wch: 11}, {wch: 12}, {wch: 8}, {wch: 9}, {wch: 12}, {wch: 15}, {wch: 16},
      {wch: 19}, {wch: 30}, {wch: 24}, {wch: 9}, {wch: 14}, {wch: 24}, {wch: 14},
      {wch: 19}, {wch: 13}, {wch: 16}, {wch: 18},
    ];
    const wsDetalle = xlsxLib.utils.aoa_to_sheet(detalleRows);
    wsDetalle['!autofilter'] = {ref: `A1:T${Math.max(1, detalleRows.length)}`};
    wsDetalle['!cols'] = [
      {wch: 11}, {wch: 12}, {wch: 8}, {wch: 9}, {wch: 12}, {wch: 15}, {wch: 16},
      {wch: 19}, {wch: 12}, {wch: 28}, {wch: 11}, {wch: 12}, {wch: 12}, {wch: 14},
      {wch: 18}, {wch: 24}, {wch: 19}, {wch: 13}, {wch: 16}, {wch: 18},
    ];
    xlsxLib.utils.book_append_sheet(wb, wsResumen, 'Resumen');
    xlsxLib.utils.book_append_sheet(wb, wsDetalle, 'Detalle');

    return {
      wb,
      filename: 'Concentrado_Envios_Correo_MD.xlsx',
      resumenCount: entries.length,
      detalleCount: detalleRows.length - 1,
      totalAmount: grandTotal,
    };
  }
  async function exportMailLogXlsx() {
    if (!State.mailLog?.length) return toast('Aún no hay envíos registrados en el concentrado');
    const xlsxLib = await loadXlsxLib().catch(() => null);
    if (!xlsxLib) return toast('No se pudo cargar el módulo Excel');
    const {wb, filename} = buildMailLogWorkbook(xlsxLib);
    await saveWorkbookXlsx(wb, filename, xlsxLib);
  }
  async function backupMailLogToDrive(silent = false) {
    if (isMailLogSyncing) {
      if (!silent) toast('Respaldo en Drive en curso...');
      return;
    }
    if (!State.mailLog?.length) {
      if (!silent) toast('No hay envíos registrados para respaldar');
      return;
    }
    if (typeof navigator !== 'undefined' && !navigator.onLine) {
      State.mailLogMeta.pendingSync = true;
      State.mailLogMeta.lastBackupStatus = 'Sin conexión (pendiente de respaldo)';
      saveKey(LS_KEYS.MAIL_LOG_META, State.mailLogMeta);
      refreshMailLogAreaOnly();
      if (!silent) toast('Sin internet: el envío quedó guardado localmente y pendiente de respaldo.');
      return;
    }
    isMailLogSyncing = true;
    refreshMailLogAreaOnly();
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timeoutId = controller ? setTimeout(() => controller.abort(), 30000) : null;
    try {
      const xlsxLib = await loadXlsxLib().catch(() => null);
      if (!xlsxLib) throw new Error('Módulo Excel no disponible');
      const {wb, filename, resumenCount, detalleCount, totalAmount} = buildMailLogWorkbook(xlsxLib);
      const base64 = xlsxLib.write(wb, {bookType: 'xlsx', type: 'base64'});
      const res = await fetch(DRIVE_SYNC_URL, {
        method: 'POST',
        headers: {'Content-Type': 'text/plain;charset=utf-8'},
        body: JSON.stringify({
          token: DRIVE_SYNC_TOKEN,
          action: 'uploadMailLog',
          filename,
          mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          base64,
          updatedAt: new Date().toISOString(),
          resumenCount,
          detalleCount,
          totalAmount,
        }),
        signal: controller?.signal,
        cache: 'no-store',
      });
      const text = await res.text();
      let data: any = null;
      try {
        data = JSON.parse(text);
      } catch {
        data = null;
      }
      if (!res.ok || !data || data.ok !== true) {
        const msg = data?.error || data?.message || 'Falta activar doPost en Google Apps Script';
        throw new Error(msg);
      }
      const stamp = nowStamp();
      State.mailLog.forEach((e: any) => {
        e.driveSynced = true;
      });
      State.mailLogMeta.pendingSync = false;
      State.mailLogMeta.lastBackupAt = stamp;
      State.mailLogMeta.lastBackupStatus = `Respaldado · ${stamp}`;
      persistMailLog(false);
      if (!silent) toast('Concentrado respaldado en Google Drive');
    } catch (e: any) {
      State.mailLogMeta.pendingSync = true;
      const errMsg = e?.name === 'AbortError' ? 'Tiempo agotado al conectar con Drive' : e?.message || 'No se pudo respaldar';
      State.mailLogMeta.lastBackupStatus = `Pendiente (${errMsg})`;
      saveKey(LS_KEYS.MAIL_LOG_META, State.mailLogMeta);
      if (!silent) toast(`Guardado local OK · Respaldo Drive pendiente: ${errMsg}`);
    } finally {
      if (timeoutId) clearTimeout(timeoutId);
      isMailLogSyncing = false;
      refreshMailLogAreaOnly();
    }
  }
  function openMailLogDriveScriptModal() {
    openAsesorCloudScriptModal();
  }
  function openEditMailLogModal(entryId: string) {
    const entry = (State.mailLog || []).find((e: any) => e.id === entryId);
    if (!entry) return toast('No se encontró el envío');
    const itemsHtml = (entry.items || [])
      .map(
        (it: any, idx: number) => `<div class="subcard mail-edit-item" data-idx="${idx}" style="padding:8px 10px">
          <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;margin-bottom:6px">
            <b style="font-size:12px;color:var(--primary)">Entrega #${idx + 1}</b>
            ${entry.items.length > 1 ? `<button type="button" class="btn btn-danger btn-sm" style="min-height:28px;padding:2px 8px;font-size:11px" onclick="this.closest('.mail-edit-item').remove()">✕ Quitar</button>` : ''}
          </div>
          <div class="cob-filter-grid" style="margin-bottom:6px">
            <div><label class="field-lbl">Cód. Cliente</label><input class="inp me-cli-code" value="${esc(it.clientCode)}" /></div>
            <div><label class="field-lbl">Cliente</label><input class="inp me-cli-name" value="${esc(it.clientName)}" /></div>
          </div>
          <div class="cob-filter-grid" style="margin-bottom:6px">
            <div><label class="field-lbl">Serie</label><input class="inp me-serie" value="${esc(it.serie)}" /></div>
            <div><label class="field-lbl">Entrega</label><input class="inp me-doc" value="${esc(it.docNumber)}" /></div>
          </div>
          <div class="cob-filter-grid">
            <div><label class="field-lbl">Fecha Doc.</label><input class="inp me-doc-date" value="${esc(it.docDate)}" /></div>
            <div><label class="field-lbl">Importe</label><input class="inp me-amount" type="number" step="0.01" value="${esc(it.amount)}" /></div>
            <div><label class="field-lbl">Referencia</label><input class="inp me-ref" value="${esc(it.reference)}" /></div>
          </div>
        </div>`,
      )
      .join('');
    openModal(`
      <div class="sec-head">
        <div>
          <h3 class="sec-title">✏️ Editar Envío ${esc(entry.id)}</h3>
          <div style="font-size:11.5px;color:var(--muted)">Los cambios se actualizan en el histórico y Drive</div>
        </div>
        <button class="btn btn-sec btn-sm" onclick="closeModal()">✕</button>
      </div>
      <div class="cob-filter-grid" style="margin-bottom:8px">
        <div><label class="field-lbl">Fecha Envío</label><input id="mlEditDate" class="inp" type="date" value="${esc(entry.date)}" /></div>
        <div><label class="field-lbl">Hora</label><input id="mlEditTime" class="inp" type="time" value="${esc(entry.time)}" /></div>
      </div>
      <div class="cob-filter-grid" style="margin-bottom:8px">
        <div>
          <label class="field-lbl">Método de Pago</label>
          <select id="mlEditMethod" class="sel" onchange="document.getElementById('mlEditOtherWrap')?.classList.toggle('hidden',this.value!=='Otra')">
            ${MAIL_PAY_METHODS.map((m) => `<option value="${m}" ${entry.payMethod === m ? 'selected' : ''}>${m}</option>`).join('')}
          </select>
        </div>
        <div>
          <label class="field-lbl">Modalidad</label>
          <select id="mlEditMode" class="sel">
            <option value="SINGLE" ${entry.payMode !== 'PER_DOC' ? 'selected' : ''}>Un solo pago</option>
            <option value="PER_DOC" ${entry.payMode === 'PER_DOC' ? 'selected' : ''}>Un pago por entrega</option>
          </select>
        </div>
      </div>
      <div id="mlEditOtherWrap" class="${entry.payMethod === 'Otra' ? '' : 'hidden'}" style="margin-bottom:8px">
        <label class="field-lbl">Especificar otro método</label>
        <input id="mlEditMethodNote" class="inp" placeholder="Ej. Cheque, Nota de crédito..." value="${esc(entry.payMethodNote || '')}" />
      </div>
      <div style="margin-bottom:10px">
        <label class="field-lbl">Notas del envío</label>
        <input id="mlEditNotes" class="inp" placeholder="Observaciones opcionales..." value="${esc(entry.notes || '')}" />
      </div>
      <label class="field-lbl">Entregas incluidas</label>
      <div id="mlEditItemsWrap" style="max-height:240px;overflow-y:auto;margin-bottom:10px">${itemsHtml}</div>
      <div class="grid-2">
        <button type="button" class="btn btn-sec" onclick="closeModal()">Cancelar</button>
        <button type="button" class="btn btn-pri" data-id="${esc(entry.id)}" onclick="saveEditedMailLogEntry(this.dataset.id)">💾 Guardar Cambios</button>
      </div>`);
  }
  function saveEditedMailLogEntry(entryId: string) {
    const entry = (State.mailLog || []).find((e: any) => e.id === entryId);
    if (!entry) return closeModal();
    const date = (document.getElementById('mlEditDate') as HTMLInputElement)?.value || entry.date;
    const time = (document.getElementById('mlEditTime') as HTMLInputElement)?.value || entry.time;
    const payMethod = (document.getElementById('mlEditMethod') as HTMLSelectElement)?.value || entry.payMethod;
    const payMode = (document.getElementById('mlEditMode') as HTMLSelectElement)?.value || entry.payMode;
    const payMethodNote = (document.getElementById('mlEditMethodNote') as HTMLInputElement)?.value?.trim() || '';
    const notes = (document.getElementById('mlEditNotes') as HTMLInputElement)?.value?.trim() || '';
    const nodes = Array.from(document.querySelectorAll('#mlEditItemsWrap .mail-edit-item'));
    const nextItems = nodes.map((node) => ({
      clientCode: (node.querySelector('.me-cli-code') as HTMLInputElement)?.value?.trim() || '',
      clientName: (node.querySelector('.me-cli-name') as HTMLInputElement)?.value?.trim() || '',
      serie: (node.querySelector('.me-serie') as HTMLInputElement)?.value?.trim() || '',
      docNumber: (node.querySelector('.me-doc') as HTMLInputElement)?.value?.trim() || '',
      docDate: (node.querySelector('.me-doc-date') as HTMLInputElement)?.value?.trim() || '',
      amount: numVal((node.querySelector('.me-amount') as HTMLInputElement)?.value || '0'),
      reference: (node.querySelector('.me-ref') as HTMLInputElement)?.value?.trim() || '',
    }));
    if (!nextItems.length) return toast('El envío debe conservar al menos una entrega');
    entry.date = date;
    entry.time = time;
    entry.payMethod = MAIL_PAY_METHODS.includes(payMethod as any) ? payMethod : 'Transferencia';
    entry.payMethodNote = entry.payMethod === 'Otra' ? payMethodNote : '';
    entry.payMode = payMode === 'PER_DOC' ? 'PER_DOC' : 'SINGLE';
    entry.notes = notes;
    entry.items = nextItems;
    entry.driveSynced = false;
    entry.updatedAt = new Date().toISOString();
    persistMailLog(true);
    closeModal();
    refreshMailLogAreaOnly();
    toast(`Envío ${entry.id} actualizado`);
    void backupMailLogToDrive(true);
  }
  function confirmDeleteMailLogEntry(entryId: string) {
    const entry = (State.mailLog || []).find((e: any) => e.id === entryId);
    if (!entry) return;
    openModal(`
      <div class="sec-head"><h3 class="sec-title">🗑️ Eliminar envío ${esc(entry.id)}</h3><button class="btn btn-sec btn-sm" onclick="closeModal()">✕</button></div>
      <p style="font-size:12.5px;color:var(--muted);margin:0 0 12px 0">
        Se eliminará este registro del ${esc(formatDMY(entry.date))} (${money(computeMailLogTotal(entry))}) del concentrado histórico. Esta acción también actualizará el respaldo en Drive.
      </p>
      <div class="grid-2">
        <button type="button" class="btn btn-sec" onclick="closeModal()">Cancelar</button>
        <button type="button" class="btn btn-danger" data-id="${esc(entry.id)}" onclick="deleteMailLogEntry(this.dataset.id)">Eliminar</button>
      </div>`);
  }
  function deleteMailLogEntry(entryId: string) {
    State.mailLog = (State.mailLog || []).filter((e: any) => e.id !== entryId);
    persistMailLog(true);
    closeModal();
    refreshMailLogAreaOnly();
    toast(`Envío ${entryId} eliminado`);
    if (State.mailLog.length) void backupMailLogToDrive(true);
  }
  function clearMailLogFilters() {
    State.mailLogFilterMonth = 'ALL';
    State.mailLogFilterDate = '';
    State.mailLogFilterClient = '';
    State.mailLogFilterDoc = '';
    State.mailLogFilterFin = 'ALL';
    refreshMailLogAreaOnly();
  }
  function openMailLogDailyClosureModal() {
    const targetDate = String(State.mailLogDayReportDate || todayISO()).trim() || todayISO();
    const dayEntries = (State.mailLog || [])
      .filter((e: any) => e.date === targetDate)
      .sort((a: any, b: any) => `${a.time || ''} ${a.id || ''}`.localeCompare(`${b.time || ''} ${b.id || ''}`));
    if (!dayEntries.length) {
      return toast(`No hay pagos enviados registrados el ${formatDMY(targetDate)}`);
    }
    const totalsByMethod: Record<string, number> = {Transferencia: 0, Efectivo: 0, 'T/E': 0, Otra: 0};
    let grandTotal = 0;
    let totalDocs = 0;
    const rows: string[][] = [];
    const excelDetailRows: any[][] = [];
    const waLines: string[] = [`*Cierre Diario de Pagos Enviados · ${formatDMY(targetDate)}*`];

    dayEntries.forEach((e: any) => {
      const eTot = computeMailLogTotal(e);
      const methodKey = MAIL_PAY_METHODS.includes(e.payMethod) ? e.payMethod : 'Otra';
      totalsByMethod[methodKey] = (totalsByMethod[methodKey] || 0) + eTot;
      grandTotal += eTot;
      const items = Array.isArray(e.items) ? e.items : [];
      totalDocs += items.length;
      const methodLbl = formatMailPayMethod(e);
      const clientsShort = Array.from(new Set(items.map((it: any) => it.clientName || it.clientCode).filter(Boolean))).join(', ');
      const docsShort = items.map((it: any) => it.docNumber).filter(Boolean).join(', ');
      rows.push([
        e.id || '',
        e.time || '',
        methodLbl,
        clientsShort || '—',
        docsShort || `${items.length} doc(s)`,
        money(eTot),
      ]);
      waLines.push(`• *${e.id}* (${e.time || ''}) · ${methodLbl} · ${clientsShort} · Doc: ${docsShort} · *${money(eTot)}*`);
      items.forEach((it: any) => {
        excelDetailRows.push([
          e.id || '',
          e.date || targetDate,
          e.time || '',
          e.user || '',
          methodLbl,
          e.payMode === 'PER_DOC' ? 'Un pago por entrega' : 'Un solo pago',
          it.clientCode || '',
          it.clientName || '',
          it.serie || '',
          it.docNumber || '',
          it.docDate || '',
          Number(it.amount) || 0,
          it.reference || '',
          e.notes || '',
        ]);
      });
    });

    waLines.push('');
    waLines.push(`Transferencia: ${money(totalsByMethod.Transferencia)} | Efectivo: ${money(totalsByMethod.Efectivo)}`);
    waLines.push(`T/E: ${money(totalsByMethod['T/E'])} | Otra: ${money(totalsByMethod.Otra)}`);
    waLines.push(`*Total del Día (${dayEntries.length} envíos / ${totalDocs} docs): ${money(grandTotal)}*`);

    const doc: ShareDocPayload = {
      title: 'Cierre Diario · Pagos Enviados por Correo',
      subtitle: `Fecha: ${formatDMY(targetDate)} · ${dayEntries.length} ${dayEntries.length === 1 ? 'envío' : 'envíos'} · ${totalDocs} ${totalDocs === 1 ? 'entrega' : 'entregas'}`,
      badge: formatDMY(targetDate),
      reportDate: formatDMY(targetDate),
      filenameBase: buildDocFilename('COB', 'CIERRE_CORREOS', formatDMY(targetDate)),
      text: waLines.join('\n'),
      userSignature: activeUserSignature(),
      timestamp: nowStamp(),
      meta: [
        {label: 'Fecha de Cierre', value: formatDMY(targetDate)},
        {label: 'Generado por', value: activeUserSignature()},
      ],
      kpis: [
        {label: 'Transferencia', value: money(totalsByMethod.Transferencia), tone: 'primary'},
        {label: 'Efectivo', value: money(totalsByMethod.Efectivo), tone: 'green'},
        {label: 'T/E', value: money(totalsByMethod['T/E']), tone: 'purple'},
        {label: 'Otra', value: money(totalsByMethod.Otra), tone: 'amber'},
      ],
      columns: [
        {header: 'ID', align: 'left', widthWeight: 12, mono: true},
        {header: 'Hora', align: 'center', widthWeight: 9},
        {header: 'Método', align: 'left', widthWeight: 16},
        {header: 'Cliente(s)', align: 'left', widthWeight: 28},
        {header: 'Entrega(s)', align: 'left', widthWeight: 19, mono: true},
        {header: 'Total', align: 'right', widthWeight: 16},
      ],
      rows,
      totalRow: {label: `TOTAL DEL DÍA (${dayEntries.length} envíos · ${totalDocs} docs)`, value: money(grandTotal)},
      note: 'Incluye únicamente los envíos realizados mediante "Enviar por Outlook".',
      excelSheets: [
        {
          name: 'Cierre_Resumen',
          rows: [
            ['Cierre Diario · Pagos Enviados por Correo', `Fecha: ${formatDMY(targetDate)}`],
            [],
            ['ID Envío', 'Hora', 'Método de Pago', 'Cliente(s)', 'Entrega(s)', 'Total'],
            ...rows.map((r, i) => [r[0], r[1], r[2], r[3], r[4], computeMailLogTotal(dayEntries[i])]),
            ['', '', '', '', 'TOTAL DEL DÍA', grandTotal],
          ],
        },
        {
          name: 'Cierre_Detalle',
          rows: [
            ['ID Envío', 'Fecha', 'Hora', 'Usuario', 'Método de Pago', 'Modalidad', 'Cód. Cliente', 'Cliente', 'Serie', 'Entrega', 'Fecha Doc.', 'Importe', 'Referencia', 'Notas'],
            ...excelDetailRows,
          ],
        },
      ],
    };
    shareViaSystemMenu(waLines.join('\n'), `Cierre Diario Pagos · ${formatDMY(targetDate)}`, doc);
  }
  function buildMailLogDynamicData() {
    const all: any[] = State.mailLog || [];
    const filtered = getFilteredMailLogEntries();
    const fDocs = filtered.reduce((s: number, e: any) => s + (e.items?.length || 0), 0);
    const fTotal = filtered.reduce((s: number, e: any) => s + computeMailLogTotal(e), 0);
    const hasFilters = !!(
      (State.mailLogFilterMonth && State.mailLogFilterMonth !== 'ALL') ||
      State.mailLogFilterDate ||
      String(State.mailLogFilterClient || '').trim() ||
      String(State.mailLogFilterDoc || '').trim() ||
      (State.mailLogFilterFin && State.mailLogFilterFin !== 'ALL')
    );
    const listHtml = !filtered.length
      ? `<div class="empty-box" style="padding:18px 12px">${all.length ? 'Sin envíos que coincidan con los filtros.' : 'Aún no hay envíos registrados. Se guardan automáticamente al usar <b>Enviar por Outlook</b>.'}</div>`
      : filtered
          .map((e: any) => {
            const items = Array.isArray(e.items) ? e.items : [];
            const tot = computeMailLogTotal(e);
            const sla = getMailLogFinanceSla(e);
            const cliSummary = Array.from(new Set(items.map((it: any) => `${it.clientCode} ${it.clientName}`.trim()).filter(Boolean))).join(', ');
            const docsSummary = items.map((it: any) => String(it.docNumber || '').trim()).filter(Boolean).join(', ');
            return `<div class="subcard" style="padding:10px 11px${sla.overdue ? ';border-color:var(--red-text)' : ''}">
              <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px;flex-wrap:wrap">
                <div style="min-width:0;flex:1">
                  <div style="display:flex;align-items:center;gap:5px;flex-wrap:wrap;margin-bottom:3px">
                    <span class="mono" style="font-weight:800;color:var(--primary);font-size:12px">${esc(e.id)}</span>
                    <span class="badge ${mailPayBadgeClass(e.payMethod)}">${esc(formatMailPayMethod(e))}</span>
                    <span class="badge b-neutral">${e.payMode === 'PER_DOC' ? 'Por entrega' : '1 pago'}</span>
                    <span class="badge ${sla.badgeCls}">${esc(sla.badgeText)}</span>
                    <span style="font-size:11px;color:var(--muted)">${e.driveSynced ? '☁️' : '⏳'}</span>
                  </div>
                  <div style="font-size:12.5px;font-weight:700;word-break:break-word">${esc(cliSummary || 'Sin cliente')}</div>
                  <div style="font-size:11.5px;color:var(--muted)">${esc(formatDMY(e.date))} · ${esc(e.time || '')} · ${esc(e.user || '')} · ${items.length} ${items.length === 1 ? 'doc' : 'docs'}${docsSummary ? ` · <span class="mono">${esc(docsSummary)}</span>` : ''}</div>
                  ${e.finConfirmed && (e.finCutDate || e.finRef) ? `<div style="font-size:11px;color:var(--green-text);font-weight:700;margin-top:2px">Confirmado en corte Finanzas${e.finCutDate ? ` · ${esc(formatDMY(e.finCutDate))}` : ''}${e.finRef ? ` · Ref: ${esc(e.finRef)}` : ''}</div>` : ''}
                  ${sla.overdue ? `<div style="font-size:11px;color:var(--red-text);font-weight:700;margin-top:2px">Fuera del plazo de 24 h: dar seguimiento con Finanzas</div>` : ''}
                  ${e.notes ? `<div style="font-size:11.5px;color:var(--text);margin-top:3px">📝 ${esc(e.notes)}</div>` : ''}
                </div>
                <div style="text-align:right;flex-shrink:0">
                  <div class="head-font" style="font-weight:800;font-size:17px;color:var(--primary);white-space:nowrap">${money(tot)}</div>
                  <div style="display:flex;gap:5px;justify-content:flex-end;margin-top:5px;flex-wrap:wrap">
                    ${sla.overdue ? `<button type="button" class="btn btn-sec btn-sm" style="min-height:30px;padding:3px 8px;font-size:11px;border-color:var(--red-text);color:var(--red-text)" data-id="${esc(e.id)}" onclick="copyOverdueFinanceFollowUp(this.dataset.id)">📩 Seguimiento</button>` : ''}
                    <button type="button" class="btn btn-sec btn-sm" style="min-height:30px;padding:3px 8px;font-size:11px" data-id="${esc(e.id)}" onclick="openEditMailLogModal(this.dataset.id)">✏️ Editar</button>
                    <button type="button" class="btn btn-danger btn-sm" style="min-height:30px;padding:3px 8px;font-size:11px" data-id="${esc(e.id)}" onclick="confirmDeleteMailLogEntry(this.dataset.id)">🗑️</button>
                  </div>
                </div>
              </div>
            </div>`;
          })
          .join('');
    return {all, filtered, fDocs, fTotal, hasFilters, listHtml};
  }
  function renderMailLogPanelHtml(): string {
    const {all, filtered, fDocs, fTotal, hasFilters, listHtml} = buildMailLogDynamicData();
    const months = Array.from(new Set<string>(all.map((e: any) => String(e.date || '').slice(0, 7)).filter(Boolean))).sort().reverse();
    const dayDate = State.mailLogDayReportDate || todayISO();
    const dayCount = all.filter((e: any) => e.date === dayDate).length;
    const overdueEntries = all.filter((e: any) => getMailLogFinanceSla(e).overdue);
    const pendingEntries = all.filter((e: any) => getMailLogFinanceSla(e).status === 'PENDING');
    const confirmedEntries = all.filter((e: any) => e.finConfirmed);
    const overdueTotal = overdueEntries.reduce((s: number, e: any) => s + computeMailLogTotal(e), 0);
    const finFilter = String(State.mailLogFilterFin || 'ALL').toUpperCase();
    const syncBadge = isMailLogSyncing
      ? `<span class="badge b-warn">⏳ Respaldando...</span>`
      : State.mailLogMeta?.pendingSync
        ? `<span class="badge b-warn">Drive pendiente</span>`
        : State.mailLogMeta?.lastBackupAt
          ? `<span class="badge b-ok">☁️ Drive OK</span>`
          : `<span class="badge b-neutral">Sin respaldo aún</span>`;

    const overdueAlertBanner = overdueEntries.length
      ? `<div class="subcard" style="background:var(--red-bg);border-color:var(--red-text);margin-bottom:10px;padding:9px 11px">
          <div style="font-size:12.5px;font-weight:800;color:var(--red-text);margin-bottom:4px">
            🚨 ${overdueEntries.length} ${overdueEntries.length === 1 ? 'envío con más de 24 h' : 'envíos con más de 24 h'} sin confirmar por Finanzas · ${money(overdueTotal)}
          </div>
          <div class="grid-2" style="margin-top:6px">
            <button type="button" class="btn btn-sec btn-sm" style="min-height:30px;font-size:11px;border-color:var(--red-text);color:var(--red-text)" onclick="State.mailLogOpen=true;State.mailLogFilterFin='OVERDUE';refreshMailLogAreaOnly()">Ver vencidos (+24h)</button>
            <button type="button" class="btn btn-pri btn-sm" style="min-height:30px;font-size:11px" onclick="copyOverdueFinanceFollowUp()">📋 Copiar seguimiento</button>
          </div>
        </div>`
      : '';

    return `<div class="card cyan">
      <div class="sec-head" style="margin-bottom:6px">
        <div style="min-width:0">
          <h3 class="sec-title">CONCENTRADO DE ENVÍOS POR OUTLOOK</h3>
          <div style="font-size:11.5px;color:var(--muted)">Histórico único editable · ${esc(State.mailLogMeta?.lastBackupStatus || 'Local · listo para respaldar en Drive')}</div>
        </div>
        <div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap">
          ${overdueEntries.length ? `<span class="badge b-err">🚨 ${overdueEntries.length} +24h</span>` : ''}
          ${syncBadge}
          <button type="button" class="btn btn-sec btn-sm" style="min-height:30px;padding:3px 9px;font-size:11px" onclick="State.mailLogOpen=!State.mailLogOpen;refreshMailLogAreaOnly()">${State.mailLogOpen ? 'Ocultar' : `Ver (${all.length})`}</button>
        </div>
      </div>
      ${overdueAlertBanner}
      ${
        !State.mailLogOpen
          ? ''
          : `
      <div class="kpi-row">
        <div class="kpi-box kpi-blue"><div id="mailLogKpiEnv" class="kpi-val">${filtered.length}</div><div class="kpi-lbl">Envíos</div></div>
        <div class="kpi-box kpi-cyan"><div id="mailLogKpiDocs" class="kpi-val">${fDocs}</div><div class="kpi-lbl">Entregas</div></div>
        <div class="kpi-box kpi-green"><div id="mailLogKpiTot" class="kpi-val" style="font-size:15px">${money(fTotal)}</div><div class="kpi-lbl">Total</div></div>
      </div>
      <div class="chip-scroll" style="margin-bottom:8px">
        <button type="button" class="chip ${finFilter === 'ALL' ? 'active' : ''}" onclick="State.mailLogFilterFin='ALL';refreshMailLogAreaOnly()">Todos (${all.length})</button>
        <button type="button" class="chip ${finFilter === 'OVERDUE' ? 'active' : ''}" onclick="State.mailLogFilterFin='OVERDUE';refreshMailLogAreaOnly()">⚠️ +24h (${overdueEntries.length})</button>
        <button type="button" class="chip ${finFilter === 'PENDING' ? 'active' : ''}" onclick="State.mailLogFilterFin='PENDING';refreshMailLogAreaOnly()">⏳ En tiempo (${pendingEntries.length})</button>
        <button type="button" class="chip ${finFilter === 'CONFIRMED' ? 'active' : ''}" onclick="State.mailLogFilterFin='CONFIRMED';refreshMailLogAreaOnly()">✓ Confirmados (${confirmedEntries.length})</button>
      </div>
      <div class="subcard" style="border-color:var(--cyan);margin-bottom:10px">
        <label class="field-lbl" style="margin-bottom:6px">Cierre del Día (PDF / Imagen HD)</label>
        <div class="cob-filter-grid">
          <input class="inp" type="date" value="${esc(dayDate)}" onchange="State.mailLogDayReportDate=this.value||todayISO();refreshMailLogAreaOnly()" />
          <button type="button" class="btn btn-green btn-sm" onclick="openMailLogDailyClosureModal()">📊 Generar Cierre (${dayCount})</button>
        </div>
      </div>
      <div class="grid-3" style="margin-bottom:10px">
        <button type="button" class="btn btn-pri btn-sm" onclick="exportMailLogXlsx()">⬇️ Excel Único</button>
        <button type="button" class="btn btn-sec btn-sm" onclick="backupMailLogToDrive(false)" ${isMailLogSyncing ? 'disabled' : ''}>☁️ Respaldar</button>
        <button type="button" class="btn btn-sec btn-sm" onclick="openMailLogDriveScriptModal()">⚙️ Script Drive</button>
      </div>
      <div class="cob-filter-grid" style="margin-bottom:8px">
        <div>
          <label class="field-lbl">Mes</label>
          <select class="sel" onchange="State.mailLogFilterMonth=this.value;refreshMailLogAreaOnly()">
            <option value="ALL" ${State.mailLogFilterMonth === 'ALL' ? 'selected' : ''}>Todos los meses</option>
            ${months.map((m) => `<option value="${esc(m)}" ${State.mailLogFilterMonth === m ? 'selected' : ''}>${esc(m)}</option>`).join('')}
          </select>
        </div>
        <div>
          <label class="field-lbl">Fecha exacta</label>
          <input class="inp" type="date" value="${esc(State.mailLogFilterDate)}" onchange="State.mailLogFilterDate=this.value;refreshMailLogAreaOnly()" />
        </div>
        <div>
          <label class="field-lbl">Cliente</label>
          <input class="inp" type="search" placeholder="Código o nombre" value="${esc(State.mailLogFilterClient)}" oninput="State.mailLogFilterClient=this.value;refreshMailLogListOnly()" />
        </div>
        <div>
          <label class="field-lbl">Entrega</label>
          <input class="inp" type="search" placeholder="Nº doc o ref." value="${esc(State.mailLogFilterDoc)}" oninput="State.mailLogFilterDoc=this.value;refreshMailLogListOnly()" />
        </div>
      </div>
      <div id="mailLogClearBtnWrap">${hasFilters ? `<button type="button" class="btn btn-sec btn-sm" style="width:100%;margin-bottom:8px" onclick="clearMailLogFilters()">✕ Limpiar filtros del concentrado</button>` : ''}</div>
      <div id="mailLogListArea">${listHtml}</div>`
      }
    </div>`;
  }

  function buildFinanceAlertsDynamicData() {
    const all: any[] = Array.isArray(State.mailLog) ? State.mailLog : [];
    const filter = String(State.finAlertsFilter || 'UNCONFIRMED').toUpperCase();
    const q = norm(State.finAlertsSearch || '');

    const enriched = all.map((e: any) => ({
      e,
      sla: getMailLogFinanceSla(e),
      total: computeMailLogTotal(e),
      items: Array.isArray(e.items) ? e.items : [],
    }));
    const overdueList = enriched.filter((x) => x.sla.status === 'OVERDUE');
    const pendingList = enriched.filter((x) => x.sla.status === 'PENDING');
    const confirmedList = enriched.filter((x) => x.sla.status === 'CONFIRMED');
    const unconfirmedList = enriched.filter((x) => x.sla.status !== 'CONFIRMED');

    const statusRank = (s: string) => (s === 'OVERDUE' ? 0 : s === 'PENDING' ? 1 : 2);
    const filtered = enriched
      .filter(({e, sla, items}) => {
        if (filter === 'UNCONFIRMED' && sla.status === 'CONFIRMED') return false;
        if (filter === 'OVERDUE' && sla.status !== 'OVERDUE') return false;
        if (filter === 'PENDING' && sla.status !== 'PENDING') return false;
        if (filter === 'CONFIRMED' && sla.status !== 'CONFIRMED') return false;
        if (q) {
          const hay = norm(
            `${e.id} ${e.user || ''} ${e.notes || ''} ${items.map((it: any) => `${it.clientCode} ${it.clientName} ${it.docNumber} ${it.reference}`).join(' ')}`,
          );
          if (!hay.includes(q)) return false;
        }
        return true;
      })
      .sort((a, b) => {
        const ra = statusRank(a.sla.status);
        const rb = statusRank(b.sla.status);
        if (ra !== rb) return ra - rb;
        if (a.sla.status === 'OVERDUE') return b.sla.hours - a.sla.hours;
        if (a.sla.status === 'PENDING') return b.sla.hours - a.sla.hours;
        return `${b.e.date || ''} ${b.e.time || ''} ${b.e.id || ''}`.localeCompare(`${a.e.date || ''} ${a.e.time || ''} ${a.e.id || ''}`);
      });

    const filteredTotal = filtered.reduce((s, x) => s + x.total, 0);
    const overdueTotal = overdueList.reduce((s, x) => s + x.total, 0);
    const pendingTotal = pendingList.reduce((s, x) => s + x.total, 0);
    const confirmedTotal = confirmedList.reduce((s, x) => s + x.total, 0);

    const listHtml = !all.length
      ? `<div class="empty-box" style="padding:22px 14px">
          <div style="font-size:13.5px;font-weight:700;margin-bottom:4px">Aún no hay pagos enviados para cruzar</div>
          <div style="font-size:12px;color:var(--muted)">Los pagos se registran automáticamente al enviar desde <b>Tabla para Correo → Enviar por Outlook</b> y se cruzan contra el <b>Corte de Finanzas</b>.</div>
        </div>`
      : !filtered.length
        ? `<div class="empty-box" style="padding:20px 14px">${
            q
              ? 'No hay envíos que coincidan con tu búsqueda.'
              : filter === 'UNCONFIRMED' || filter === 'OVERDUE'
                ? '✅ Sin pagos pendientes de confirmar fuera de rango. Todo está al día con Finanzas.'
                : 'No hay registros en este filtro.'
          }</div>`
        : filtered
            .map(({e, sla, total, items}) => {
              const cliSummary = Array.from(new Set(items.map((it: any) => `${it.clientCode} ${it.clientName}`.trim()).filter(Boolean))).join(', ');
              const docsSummary = items.map((it: any) => String(it.docNumber || '').trim()).filter(Boolean).join(', ');
              const remHours = Math.max(0, Math.round((FINANCE_SLA_HOURS - sla.hours) * 10) / 10);
              const borderStyle =
                sla.status === 'OVERDUE'
                  ? ';border-color:var(--red-text);background:var(--red-bg)'
                  : sla.status === 'PENDING'
                    ? ';border-color:var(--amber, #f59e0b)'
                    : '';
              return `<div class="subcard" style="padding:11px 12px${borderStyle}">
                <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:10px;flex-wrap:wrap">
                  <div style="min-width:0;flex:1">
                    <div style="display:flex;align-items:center;gap:5px;flex-wrap:wrap;margin-bottom:4px">
                      <span class="mono" style="font-weight:800;color:var(--primary);font-size:12px">${esc(e.id)}</span>
                      <span class="badge ${sla.badgeCls}">${esc(sla.badgeText)}</span>
                      <span class="badge ${mailPayBadgeClass(e.payMethod)}">${esc(formatMailPayMethod(e))}</span>
                    </div>
                    <div style="font-size:13px;font-weight:700;word-break:break-word">${esc(cliSummary || 'Sin cliente')}</div>
                    <div style="font-size:11.5px;color:var(--muted);margin-top:2px">${esc(formatDMY(e.date))} · ${esc(e.time || '')} · ${esc(e.user || '')} · ${items.length} ${items.length === 1 ? 'entrega' : 'entregas'}${docsSummary ? ` · <span class="mono">${esc(docsSummary)}</span>` : ''}</div>
                    ${
                      sla.status === 'OVERDUE'
                        ? `<div style="font-size:11.5px;color:var(--red-text);font-weight:700;margin-top:4px">Fuera del plazo de 24 h hábiles (${esc(sla.hoursLabel)}): dar seguimiento con Finanzas.</div>`
                        : sla.status === 'PENDING'
                          ? `<div style="font-size:11.5px;color:var(--muted);margin-top:4px">En tiempo: restan aprox. <b>${formatEffectiveHours(remHours)} háb.</b> para cumplir el límite de 24 h.</div>`
                          : `<div style="font-size:11.5px;color:var(--green-text);font-weight:700;margin-top:4px">Confirmado en corte Finanzas${e.finCutDate ? ` · ${esc(formatDMY(e.finCutDate))}` : ''}${e.finRef ? ` · Ref: ${esc(e.finRef)}` : ''}</div>`
                    }
                    ${e.notes ? `<div style="font-size:11.5px;color:var(--text);margin-top:3px">📝 ${esc(e.notes)}</div>` : ''}
                  </div>
                  <div style="text-align:right;flex-shrink:0">
                    <div class="head-font" style="font-weight:800;font-size:17px;color:${sla.overdue ? 'var(--red-text)' : 'var(--primary)'};white-space:nowrap">${money(total)}</div>
                    <div style="display:flex;gap:5px;justify-content:flex-end;margin-top:6px;flex-wrap:wrap">
                      ${
                        sla.overdue
                          ? `<button type="button" class="btn btn-sec btn-sm" style="min-height:30px;padding:3px 9px;font-size:11px;border-color:var(--red-text);color:var(--red-text)" data-id="${esc(e.id)}" onclick="copyOverdueFinanceFollowUp(this.dataset.id)">📩 Seguimiento</button>`
                          : ''
                      }
                      <button type="button" class="btn btn-sec btn-sm" style="min-height:30px;padding:3px 8px;font-size:11px" data-id="${esc(e.id)}" onclick="openEditMailLogModal(this.dataset.id)">✏️ Editar</button>
                    </div>
                  </div>
                </div>
              </div>`;
            })
            .join('');

    return {
      all,
      overdueList,
      pendingList,
      confirmedList,
      unconfirmedList,
      filtered,
      filteredTotal,
      overdueTotal,
      pendingTotal,
      confirmedTotal,
      listHtml,
    };
  }
  function refreshFinAlertsAreaOnly() {
    const el = document.getElementById('finAlertsArea');
    if (el) el.innerHTML = renderFinanceAlertsPanelHtml();
  }
  function refreshFinAlertsListOnly() {
    const listWrap = document.getElementById('finAlertsListWrap');
    if (!listWrap) {
      refreshFinAlertsAreaOnly();
      return;
    }
    const {filtered, filteredTotal, listHtml} = buildFinanceAlertsDynamicData();
    const metaEl = document.getElementById('finAlertsSummaryLine');
    if (metaEl) {
      metaEl.textContent = `${filtered.length} ${filtered.length === 1 ? 'envío mostrado' : 'envíos mostrados'} · ${money(filteredTotal)}`;
    }
    const clearBtn = document.getElementById('finAlertsClearSearchBtn');
    if (clearBtn) {
      clearBtn.classList.toggle('hidden', !String(State.finAlertsSearch || '').trim());
    }
    listWrap.innerHTML = listHtml;
  }
  function clearFinAlertsSearch() {
    State.finAlertsSearch = '';
    refreshFinAlertsAreaOnly();
  }
  function renderFinanceAlertsPanelHtml(): string {
    const {
      all,
      overdueList,
      pendingList,
      confirmedList,
      unconfirmedList,
      filtered,
      filteredTotal,
      overdueTotal,
      pendingTotal,
      confirmedTotal,
      listHtml,
    } = buildFinanceAlertsDynamicData();
    const filter = String(State.finAlertsFilter || 'UNCONFIRMED').toUpperCase();
    const finLoaded = Array.isArray(State.finanzas) && State.finanzas.length > 0;

    return `<div class="card ${overdueList.length ? 'amber' : 'green'}">
      <div class="sec-head" style="margin-bottom:8px">
        <div style="min-width:0">
          <h3 class="sec-title">ALERTAS DE CONFIRMACIÓN · FINANZAS</h3>
          <div style="font-size:11.5px;color:var(--muted)">SLA ideal: <b>${FINANCE_SLA_HOURS} h hábiles</b> (L–V 8:00–18:00 · excl. festivos) · ${esc(State.meta.finMeta || 'Sin corte de finanzas cargado')}</div>
        </div>
        ${overdueList.length ? `<span class="badge b-err">🚨 ${overdueList.length} +24h</span>` : `<span class="badge b-ok">✓ Al día</span>`}
      </div>
      ${
        !finLoaded
          ? `<div class="subcard" style="background:var(--amber-bg, var(--surface-subtle));border-color:var(--amber, #f59e0b);margin-bottom:10px;padding:9px 11px;font-size:12px">
              Aún no se ha cargado un archivo de <b>Corte de Finanzas</b>. Sincroniza desde Drive o súbelo en el módulo <b>Cargas</b> para cruzar confirmaciones.
            </div>`
          : ''
      }
      <div class="kpi-row" style="margin-bottom:10px">
        <div class="kpi-box" style="border-color:${overdueList.length ? 'var(--red-text)' : 'var(--border)'}">
          <div class="kpi-val" style="color:${overdueList.length ? 'var(--red-text)' : 'var(--muted)'}">${overdueList.length}</div>
          <div class="kpi-lbl">Vencidos (+24h)</div>
          <div style="font-size:11px;font-weight:700;color:var(--muted);margin-top:2px">${money(overdueTotal)}</div>
        </div>
        <div class="kpi-box kpi-cyan">
          <div class="kpi-val">${pendingList.length}</div>
          <div class="kpi-lbl">En tiempo (&lt;24h)</div>
          <div style="font-size:11px;font-weight:700;color:var(--muted);margin-top:2px">${money(pendingTotal)}</div>
        </div>
        <div class="kpi-box kpi-green">
          <div class="kpi-val">${confirmedList.length}</div>
          <div class="kpi-lbl">Confirmados</div>
          <div style="font-size:11px;font-weight:700;color:var(--muted);margin-top:2px">${money(confirmedTotal)}</div>
        </div>
      </div>
      <div class="grid-2" style="margin-bottom:10px">
        <button type="button" class="btn btn-sec btn-sm" onclick="syncFromDrive(false)">🔄 Actualizar corte (Drive)</button>
        <button type="button" class="btn btn-pri btn-sm" onclick="copyOverdueFinanceFollowUp()" ${overdueList.length ? '' : 'disabled'}>📋 Copiar seguimiento (+24h)</button>
      </div>
      <div class="chip-scroll" style="margin-bottom:8px">
        <button type="button" class="chip ${filter === 'UNCONFIRMED' ? 'active' : ''}" onclick="State.finAlertsFilter='UNCONFIRMED';refreshFinAlertsAreaOnly()">Sin confirmar (${unconfirmedList.length})</button>
        <button type="button" class="chip ${filter === 'OVERDUE' ? 'active' : ''}" onclick="State.finAlertsFilter='OVERDUE';refreshFinAlertsAreaOnly()">⚠️ +24h (${overdueList.length})</button>
        <button type="button" class="chip ${filter === 'PENDING' ? 'active' : ''}" onclick="State.finAlertsFilter='PENDING';refreshFinAlertsAreaOnly()">⏳ &lt;24h (${pendingList.length})</button>
        <button type="button" class="chip ${filter === 'CONFIRMED' ? 'active' : ''}" onclick="State.finAlertsFilter='CONFIRMED';refreshFinAlertsAreaOnly()">✓ Confirmados (${confirmedList.length})</button>
        <button type="button" class="chip ${filter === 'ALL' ? 'active' : ''}" onclick="State.finAlertsFilter='ALL';refreshFinAlertsAreaOnly()">Todos (${all.length})</button>
      </div>
      <div style="display:flex;gap:6px;align-items:center;margin-bottom:8px">
        <input class="inp" type="search" placeholder="Buscar por cliente, entrega o ID envío..." value="${esc(State.finAlertsSearch || '')}" oninput="State.finAlertsSearch=this.value;refreshFinAlertsListOnly()" />
        <button id="finAlertsClearSearchBtn" type="button" class="btn btn-sec btn-sm ${String(State.finAlertsSearch || '').trim() ? '' : 'hidden'}" style="flex-shrink:0" onclick="clearFinAlertsSearch()">Limpiar</button>
      </div>
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:8px;flex-wrap:wrap">
        <div id="finAlertsSummaryLine" style="font-size:11.5px;font-weight:700;color:var(--muted)">${filtered.length} ${filtered.length === 1 ? 'envío mostrado' : 'envíos mostrados'} · ${money(filteredTotal)}</div>
        <button type="button" class="btn btn-sec btn-sm" style="min-height:28px;padding:2px 9px;font-size:11px" onclick="exportMailLogXlsx()">⬇️ Exportar concentrado</button>
      </div>
      <div id="finAlertsListWrap">${listHtml}</div>
    </div>`;
  }

  async function launchOutlookHtmlMode(customMailRes?: any, webTarget: 'office' | 'live' | 'share' = 'office', shouldRecord = false) {
    const mr = customMailRes || State.mailRes;
    if (!mr || !mr.rows?.length) return toast('Genera la tabla primero');
    const payMethod = (document.getElementById('outlookPayMethodSel') as HTMLSelectElement)?.value || State.mailLogMeta?.lastPayMethod || 'Transferencia';
    const payMethodNote = (document.getElementById('outlookPayMethodNote') as HTMLInputElement)?.value?.trim() || '';
    const notes = (document.getElementById('outlookDispatchNotes') as HTMLInputElement)?.value?.trim() || '';
    if (shouldRecord) {
      recordMailDispatch(mr, payMethod, payMethodNote, notes);
    }
    closeModal();

    const {introPlain, introOnlyHtml} = buildOutlookIntro(mr);
    const tableHtml = mr.emailHtmlTable || mr.htmlTable || '';
    const subject = buildOutlookSubject(mr);

    await openOutlookCompose({
      subject,
      plainBody: introPlain,
      htmlBody: introOnlyHtml,
      clipboardPlain: mr.plainText || introPlain,
      clipboardHtml: tableHtml || introOnlyHtml,
      preferHtmlIntent: false,
      webTarget,
      feedbackToast: toast,
    });
  }
  async function sendMailTableToOutlook(customMailRes?: any) {
    const mr = customMailRes || State.mailRes;
    if (!mr || !mr.rows?.length) return toast('Genera la tabla primero');
    (window as any)._tmpOutlookMr = mr;

    const subject = buildOutlookSubject(mr);
    const defMethod = State.mailLogMeta?.lastPayMethod || 'Transferencia';
    const isMobileUa = /android|iPad|iPhone|iPod/i.test(navigator.userAgent || '');
    const extraBtns = isMobileUa
      ? `<div class="grid-2">
          <button type="button" class="btn btn-sec btn-sm" onclick="sendMailTableImageFromModal(window._tmpOutlookMr)">🖼️ Enviar Tabla HD</button>
          <button type="button" class="btn btn-sec btn-sm" onclick="launchOutlookHtmlMode(window._tmpOutlookMr,'share',true)">📤 Compartir</button>
        </div>`
      : `<div class="grid-2">
          <button type="button" class="btn btn-sec btn-sm" onclick="launchOutlookHtmlMode(window._tmpOutlookMr,'live',true)">🌐 Outlook.com / Hotmail</button>
          <button type="button" class="btn btn-sec btn-sm" onclick="launchOutlookHtmlMode(window._tmpOutlookMr,'share',true)">💻 App de Correo (PC)</button>
        </div>`;

    openModal(`<div class="sec-head">
        <div>
          <h3 class="sec-title">Enviar por Microsoft Outlook</h3>
          <div style="font-size:11.5px;color:var(--muted)">${esc(subject)}</div>
        </div>
        <button class="btn btn-sec btn-sm" onclick="closeModal()">✕</button>
      </div>
      <div class="subcard" style="margin-bottom:10px">
        <div class="cob-filter-grid" style="margin-bottom:8px">
          <div>
            <label class="field-lbl">Método de pago</label>
            <select id="outlookPayMethodSel" class="sel" onchange="document.getElementById('outlookPayOtherWrap')?.classList.toggle('hidden',this.value!=='Otra')">
              ${MAIL_PAY_METHODS.map((m) => `<option value="${m}" ${defMethod === m ? 'selected' : ''}>${m}</option>`).join('')}
            </select>
          </div>
          <div>
            <label class="field-lbl">Notas (opcional)</label>
            <input id="outlookDispatchNotes" class="inp" placeholder="Folio o comentario..." />
          </div>
        </div>
        <div id="outlookPayOtherWrap" class="${defMethod === 'Otra' ? '' : 'hidden'}">
          <label class="field-lbl">Especificar otro método</label>
          <input id="outlookPayMethodNote" class="inp" placeholder="Ej. Cheque, Nota de crédito..." />
        </div>
      </div>
      <div style="display:flex;flex-direction:column;gap:8px">
        <button type="button" class="btn btn-purple" onclick="launchOutlookHtmlMode(window._tmpOutlookMr,'office',true)">
          📋 Copiar Tabla HTML y Abrir Outlook
        </button>
        <div style="font-size:11.5px;color:var(--muted);line-height:1.45;margin:0 4px">
          Se registrará automáticamente en el <b>Concentrado Histórico</b> con el método de pago seleccionado. Pega debajo de <b>"documentos:"</b>; si Outlook móvil no admite pegar tablas HTML, usa <b>Enviar Tabla HD</b>.
        </div>
        ${extraBtns}
      </div>`);
  }
  async function sendMailTableImageFromModal(customMailRes?: any) {
    const mr = customMailRes || State.mailRes;
    if (!mr || !mr.rows?.length) return toast('Genera la tabla primero');
    const payMethod = (document.getElementById('outlookPayMethodSel') as HTMLSelectElement)?.value || State.mailLogMeta?.lastPayMethod || 'Transferencia';
    const payMethodNote = (document.getElementById('outlookPayMethodNote') as HTMLInputElement)?.value?.trim() || '';
    const notes = (document.getElementById('outlookDispatchNotes') as HTMLInputElement)?.value?.trim() || '';
    recordMailDispatch(mr, payMethod, payMethodNote, notes);
    closeModal();
    await sendMailTableImageToOutlook(mr);
  }
  async function sendMailTableImageToOutlook(customMailRes?: any) {
    const mr = customMailRes || State.mailRes;
    if (!mr || !mr.rows?.length) return toast('Genera la tabla primero');

    const {introImagePlain: introPlain} = buildOutlookIntro(mr);
    const subject = buildOutlookSubject(mr);
    const clients = Array.from(
      new Set<string>(
        (mr.rows || [])
          .map((r: string[]) => `${r[0] || ''} · ${r[1] || ''}`.replace(/^ · | · $/g, '').trim())
          .filter(Boolean),
      ),
    );
    const doc: ShareDocPayload = {
      title: 'Relación de Documentos para Validación y Facturación',
      subtitle: clients.length === 1 ? clients[0] : `${clients.length} clientes · ${mr.rows.length} documentos`,
      badge: `${mr.rows.length} ${mr.rows.length === 1 ? 'DOC' : 'DOCS'}`,
      filenameBase: buildDocFilename('COB', 'TABLA_OUTLOOK'),
      text: introPlain,
      userSignature: activeUserSignature(),
      timestamp: nowStamp(),
      kpis: [
        {label: 'Documentos', value: String(mr.rows.length), tone: 'cyan'},
        {label: mr.footerLabel || 'Total', value: money(mr.total), tone: 'green'},
      ],
      columns: [
        {header: 'Código', align: 'left', widthWeight: 12, mono: true},
        {header: 'Nombre del cliente', align: 'left', widthWeight: 25},
        {header: 'Serie', align: 'left', widthWeight: 11},
        {header: 'Nº Doc', align: 'left', widthWeight: 12, mono: true},
        {header: 'Fecha Doc.', align: 'center', widthWeight: 12},
        {header: 'Importe', align: 'right', widthWeight: 13},
        {header: 'Referencia', align: 'left', widthWeight: 15, mono: true},
      ],
      rows: mr.rows,
      totalRow: {label: mr.footerLabel || 'TOTAL', value: money(mr.total)},
    };

    try {
      const png = renderSharePngDataUrl(doc);
      const pngFile = dataUrlToFileSync(png.dataUrl, png.filename, 'image/png');
      await openOutlookCompose({
        subject,
        plainBody: introPlain,
        clipboardPlain: mr.plainText || introPlain,
        clipboardHtml: mr.emailHtmlTable || mr.htmlTable || '',
        attachmentFile: pngFile,
        feedbackToast: toast,
      });
    } catch (err: any) {
      toast(`No se pudo generar la tabla para Outlook: ${err?.message || 'intenta de nuevo'}`);
    }
  }
  async function exportMailTableXlsx() {
    if (!State.mailRes) return toast('Genera la tabla primero');
    const xlsxLib = await loadXlsxLib().catch(() => null);
    if (!xlsxLib) return toast('No se pudo cargar el módulo Excel');
    const wb = xlsxLib.utils.book_new();
    const sheetRows = [
      State.mailRes.hdrs,
      ...(State.mailRes.excelRows || State.mailRes.rows),
      ['', '', '', '', State.mailRes.footerLabel || 'TOTAL', State.mailRes.total, ''],
    ];
    xlsxLib.utils.book_append_sheet(wb, xlsxLib.utils.aoa_to_sheet(sheetRows), 'TablaCorreo');
    await saveWorkbookXlsx(wb, `${buildDocFilename('COB', 'CORREO')}.xlsx`, xlsxLib);
  }

  /* ============================================================================
     3. ENVÍOS (Estrella, Estafeta, Paquete Express · Último Semestre)
  ============================================================================ */
  function buildEnvGuideAlertsDynamicData() {
    const idx = buildShipmentDeliveryIndex();
    const confirmedAll: any[] = (Array.isArray(State.mailLog) ? State.mailLog : []).filter((e: any) => !!e?.finConfirmed);
    const unconfirmedCount = (Array.isArray(State.mailLog) ? State.mailLog : []).filter((e: any) => !e?.finConfirmed).length;
    const filter = String(State.envAlertsFilter || 'MISSING').toUpperCase();
    const q = norm(State.envAlertsSearch || '');

    const enriched = confirmedAll.map((e: any) => ({
      e,
      g: getMailLogGuideSla(e, idx),
      total: computeMailLogTotal(e),
      items: Array.isArray(e.items) ? e.items : [],
    }));
    const overdueList = enriched.filter((x) => x.g.status === 'OVERDUE_48');
    const warnList = enriched.filter((x) => x.g.status === 'WARN_24_48');
    const pendingList = enriched.filter((x) => x.g.status === 'PENDING_24');
    const doneList = enriched.filter((x) => x.g.status === 'DONE');
    const missingList = enriched.filter((x) => x.g.status !== 'DONE');

    const rank = (s: string) => (s === 'OVERDUE_48' ? 0 : s === 'WARN_24_48' ? 1 : s === 'PENDING_24' ? 2 : 3);
    const filtered = enriched
      .filter(({e, g, items}) => {
        if (filter === 'MISSING' && g.status === 'DONE') return false;
        if (filter === 'OVERDUE_48' && g.status !== 'OVERDUE_48') return false;
        if (filter === 'WARN_24_48' && g.status !== 'WARN_24_48') return false;
        if (filter === 'PENDING_24' && g.status !== 'PENDING_24') return false;
        if (filter === 'DONE' && g.status !== 'DONE') return false;
        if (q) {
          const guidesTxt = g.matchedItems.map((m) => `${m.guide} ${m.carrier}`).join(' ');
          const hay = norm(
            `${e.id} ${e.user || ''} ${guidesTxt} ${items.map((it: any) => `${it.clientCode} ${it.clientName} ${it.docNumber}`).join(' ')}`,
          );
          if (!hay.includes(q)) return false;
        }
        return true;
      })
      .sort((a, b) => {
        const ra = rank(a.g.status);
        const rb = rank(b.g.status);
        if (ra !== rb) return ra - rb;
        if (a.g.status !== 'DONE') return b.g.hours - a.g.hours;
        return `${b.e.date || ''} ${b.e.time || ''} ${b.e.id || ''}`.localeCompare(`${a.e.date || ''} ${a.e.time || ''} ${a.e.id || ''}`);
      });

    const filteredTotal = filtered.reduce((s, x) => s + x.total, 0);
    const overdueTotal = overdueList.reduce((s, x) => s + x.total, 0);
    const warnTotal = warnList.reduce((s, x) => s + x.total, 0);
    const pendingTotal = pendingList.reduce((s, x) => s + x.total, 0);

    const listHtml = !confirmedAll.length
      ? `<div class="empty-box" style="padding:22px 14px">
          <div style="font-size:13.5px;font-weight:700;margin-bottom:4px">Aún no hay pagos confirmados por Finanzas para revisar</div>
          <div style="font-size:12px;color:var(--muted)">Cuando un pago de tu concentrado se confirme en el <b>Corte de Finanzas</b>, aquí se validará automáticamente si Almacén ya generó su guía.${unconfirmedCount ? `<br/>Tienes <b>${unconfirmedCount}</b> envío(s) aún pendientes de confirmación en <b>Cobranza → Alertas Finanzas</b>.` : ''}</div>
        </div>`
      : !filtered.length
        ? `<div class="empty-box" style="padding:20px 14px">${
            q
              ? 'No hay registros que coincidan con tu búsqueda.'
              : filter === 'MISSING' || filter === 'OVERDUE_48'
                ? '✅ Todas las entregas confirmadas por Finanzas ya tienen guía generada.'
                : 'No hay registros en este filtro.'
          }</div>`
        : filtered
            .map(({e, g, total, items}) => {
              const cliSummary = Array.from(new Set(items.map((it: any) => `${it.clientCode} ${it.clientName}`.trim()).filter(Boolean))).join(', ');
              const borderStyle =
                g.status === 'OVERDUE_48'
                  ? ';border-color:var(--red-text);background:var(--red-bg)'
                  : g.status === 'WARN_24_48'
                    ? ';border-color:var(--amber, #f59e0b)'
                    : '';
              const matchedHtml = g.matchedItems.length
                ? `<div style="font-size:11px;color:var(--green-text);font-weight:700;margin-top:3px">Con guía: ${g.matchedItems.map((m) => `<span class="mono">${esc(m.docNumber)}</span> → <span class="mono">${esc(m.guide)}</span>${m.carrier ? ` (${esc(m.carrier)})` : ''}`).join(' · ')}</div>`
                : '';
              const missingHtml = g.missingItems.length
                ? `<div style="font-size:11px;color:${g.overdue ? 'var(--red-text)' : 'var(--text)'};font-weight:700;margin-top:3px">Sin guía: <span class="mono">${g.missingItems.map((m) => esc(m.docNumber)).join(', ')}</span>${g.someMatched ? ` (${g.matchedItems.length}/${g.totalDocs} con guía)` : ''}</div>`
                : '';
              const statusNote =
                g.status === 'OVERDUE_48'
                  ? `<div style="font-size:11.5px;color:var(--red-text);font-weight:700;margin-top:3px">Excedió el límite de 48 h hábiles de Almacén (${esc(g.hoursLabel)}).</div>`
                  : g.status === 'WARN_24_48'
                    ? `<div style="font-size:11.5px;color:var(--muted);margin-top:3px">Superó el óptimo de 24 h hábiles (${esc(g.hoursLabel)}); restan aprox. <b>${formatEffectiveHours(Math.max(0, WAREHOUSE_ALERT_HOURS - g.hours))} háb.</b> antes de alerta.</div>`
                    : g.status === 'PENDING_24'
                      ? `<div style="font-size:11.5px;color:var(--muted);margin-top:3px">En tiempo óptimo: restan aprox. <b>${formatEffectiveHours(Math.max(0, WAREHOUSE_OPTIMAL_HOURS - g.hours))} háb.</b> para meta de 24 h.</div>`
                      : `<div style="font-size:11.5px;color:var(--green-text);font-weight:700;margin-top:3px">Completada${g.latestShipDate ? ` · reporte ${esc(formatDMY(g.latestShipDate))}` : ''} · aprox. ${esc(g.hoursLabel)}</div>`;
              return `<div class="subcard" style="padding:11px 12px${borderStyle}">
                <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:10px;flex-wrap:wrap">
                  <div style="min-width:0;flex:1">
                    <div style="display:flex;align-items:center;gap:5px;flex-wrap:wrap;margin-bottom:4px">
                      <span class="mono" style="font-weight:800;color:var(--primary);font-size:12px">${esc(e.id)}</span>
                      <span class="badge ${g.badgeCls}">${esc(g.badgeText)}</span>
                      <span class="badge b-ok">✓ Finanzas</span>
                    </div>
                    <div style="font-size:13px;font-weight:700;word-break:break-word">${esc(cliSummary || 'Sin cliente')}</div>
                    <div style="font-size:11.5px;color:var(--muted);margin-top:2px">Enviado: ${esc(formatDMY(e.date))} · ${esc(e.time || '')}${e.finCutDate ? ` · Corte Fin.: ${esc(formatDMY(e.finCutDate))}` : ''}</div>
                    ${matchedHtml}
                    ${missingHtml}
                    ${statusNote}
                  </div>
                  <div style="text-align:right;flex-shrink:0">
                    <div class="head-font" style="font-weight:800;font-size:17px;color:${g.overdue ? 'var(--red-text)' : 'var(--primary)'};white-space:nowrap">${money(total)}</div>
                    <div style="display:flex;gap:5px;justify-content:flex-end;margin-top:6px;flex-wrap:wrap">
                      ${
                        g.status !== 'DONE'
                          ? `<button type="button" class="btn btn-sec btn-sm" style="min-height:30px;padding:3px 9px;font-size:11px${g.overdue ? ';border-color:var(--red-text);color:var(--red-text)' : ''}" data-id="${esc(e.id)}" onclick="copyPendingGuidesFollowUp(this.dataset.id)">📩 Seguimiento</button>`
                          : ''
                      }
                      <button type="button" class="btn btn-sec btn-sm" style="min-height:30px;padding:3px 8px;font-size:11px" data-id="${esc(e.id)}" onclick="openEditMailLogModal(this.dataset.id)">✏️ Editar</button>
                    </div>
                  </div>
                </div>
              </div>`;
            })
            .join('');

    return {
      confirmedAll,
      unconfirmedCount,
      overdueList,
      warnList,
      pendingList,
      doneList,
      missingList,
      filtered,
      filteredTotal,
      overdueTotal,
      warnTotal,
      pendingTotal,
      listHtml,
    };
  }
  function refreshEnvAlertsAreaOnly() {
    const el = document.getElementById('envAlertsArea');
    if (el) el.innerHTML = renderEnvGuideAlertsPanelHtml();
  }
  function refreshEnvAlertsListOnly() {
    const wrap = document.getElementById('envAlertsListWrap');
    if (!wrap) {
      refreshEnvAlertsAreaOnly();
      return;
    }
    const {filtered, filteredTotal, listHtml} = buildEnvGuideAlertsDynamicData();
    const metaEl = document.getElementById('envAlertsSummaryLine');
    if (metaEl) {
      metaEl.textContent = `${filtered.length} ${filtered.length === 1 ? 'pedido mostrado' : 'pedidos mostrados'} · ${money(filteredTotal)}`;
    }
    const clearBtn = document.getElementById('envAlertsClearSearchBtn');
    if (clearBtn) {
      clearBtn.classList.toggle('hidden', !String(State.envAlertsSearch || '').trim());
    }
    wrap.innerHTML = listHtml;
  }
  function clearEnvAlertsSearch() {
    State.envAlertsSearch = '';
    refreshEnvAlertsAreaOnly();
  }
  function renderEnvGuideAlertsPanelHtml(): string {
    const {
      confirmedAll,
      unconfirmedCount,
      overdueList,
      warnList,
      pendingList,
      doneList,
      missingList,
      filtered,
      filteredTotal,
      overdueTotal,
      warnTotal,
      pendingTotal,
      listHtml,
    } = buildEnvGuideAlertsDynamicData();
    const filter = String(State.envAlertsFilter || 'MISSING').toUpperCase();
    const hasShipments = Array.isArray(State.shipments) && State.shipments.length > 0;
    const followableCount = overdueList.length + warnList.length;

    return `<div class="card ${overdueList.length ? 'amber' : doneList.length ? 'green' : 'cyan'}">
      <div class="sec-head" style="margin-bottom:8px">
        <div style="min-width:0">
          <h3 class="sec-title">ALERTAS DE GUÍAS · ALMACÉN</h3>
          <div style="font-size:11.5px;color:var(--muted)">Óptimo: <b>≤24 h</b> · Alerta: <b>&gt;48 h hábiles</b> (L–J 8–18, Vie 8–14 · excl. festivos) · Desde envío de correo</div>
        </div>
        ${overdueList.length ? `<span class="badge b-err">🚨 ${overdueList.length} +48h</span>` : warnList.length ? `<span class="badge b-warn">⚠️ ${warnList.length} 24–48h</span>` : `<span class="badge b-ok">✓ Al día</span>`}
      </div>
      ${
        !hasShipments
          ? `<div class="subcard" style="background:var(--amber-bg, var(--surface-subtle));border-color:var(--amber, #f59e0b);margin-bottom:10px;padding:9px 11px;font-size:12px">
              No hay reporte de <b>Guías</b> cargado. Sincroniza desde Drive para cruzar las entregas confirmadas por Finanzas.
            </div>`
          : ''
      }
      <div class="kpi-row" style="margin-bottom:10px">
        <div class="kpi-box" style="border-color:${overdueList.length ? 'var(--red-text)' : 'var(--border)'}">
          <div class="kpi-val" style="color:${overdueList.length ? 'var(--red-text)' : 'var(--muted)'}">${overdueList.length}</div>
          <div class="kpi-lbl">Alerta (&gt;48h)</div>
          <div style="font-size:11px;font-weight:700;color:var(--muted);margin-top:2px">${money(overdueTotal)}</div>
        </div>
        <div class="kpi-box" style="border-color:${warnList.length ? 'var(--amber, #f59e0b)' : 'var(--border)'}">
          <div class="kpi-val" style="color:${warnList.length ? 'var(--amber-text, #b45309)' : 'var(--muted)'}">${warnList.length}</div>
          <div class="kpi-lbl">24–48 h háb.</div>
          <div style="font-size:11px;font-weight:700;color:var(--muted);margin-top:2px">${money(warnTotal)}</div>
        </div>
        <div class="kpi-box kpi-cyan">
          <div class="kpi-val">${pendingList.length}</div>
          <div class="kpi-lbl">Óptimo (≤24h)</div>
          <div style="font-size:11px;font-weight:700;color:var(--muted);margin-top:2px">${money(pendingTotal)}</div>
        </div>
      </div>
      <div class="grid-2" style="margin-bottom:10px">
        <button type="button" class="btn btn-sec btn-sm" onclick="syncFromDrive(false)">🔄 Actualizar guías/corte</button>
        <button type="button" class="btn btn-pri btn-sm" onclick="copyPendingGuidesFollowUp()" ${followableCount ? '' : 'disabled'}>📋 Copiar seguimiento (${followableCount})</button>
      </div>
      <div class="chip-scroll" style="margin-bottom:8px">
        <button type="button" class="chip ${filter === 'MISSING' ? 'active' : ''}" onclick="State.envAlertsFilter='MISSING';refreshEnvAlertsAreaOnly()">Sin guía (${missingList.length})</button>
        <button type="button" class="chip ${filter === 'OVERDUE_48' ? 'active' : ''}" onclick="State.envAlertsFilter='OVERDUE_48';refreshEnvAlertsAreaOnly()">🚨 +48h (${overdueList.length})</button>
        <button type="button" class="chip ${filter === 'WARN_24_48' ? 'active' : ''}" onclick="State.envAlertsFilter='WARN_24_48';refreshEnvAlertsAreaOnly()">⚠️ 24–48h (${warnList.length})</button>
        <button type="button" class="chip ${filter === 'PENDING_24' ? 'active' : ''}" onclick="State.envAlertsFilter='PENDING_24';refreshEnvAlertsAreaOnly()">⏳ ≤24h (${pendingList.length})</button>
        <button type="button" class="chip ${filter === 'DONE' ? 'active' : ''}" onclick="State.envAlertsFilter='DONE';refreshEnvAlertsAreaOnly()">✓ Con guía (${doneList.length})</button>
        <button type="button" class="chip ${filter === 'ALL' ? 'active' : ''}" onclick="State.envAlertsFilter='ALL';refreshEnvAlertsAreaOnly()">Todos (${confirmedAll.length})</button>
      </div>
      <div style="display:flex;gap:6px;align-items:center;margin-bottom:8px">
        <input class="inp" type="search" placeholder="Buscar por cliente, entrega, guía o ID envío..." value="${esc(State.envAlertsSearch || '')}" oninput="State.envAlertsSearch=this.value;refreshEnvAlertsListOnly()" />
        <button id="envAlertsClearSearchBtn" type="button" class="btn btn-sec btn-sm ${String(State.envAlertsSearch || '').trim() ? '' : 'hidden'}" style="flex-shrink:0" onclick="clearEnvAlertsSearch()">Limpiar</button>
      </div>
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:8px;flex-wrap:wrap">
        <div id="envAlertsSummaryLine" style="font-size:11.5px;font-weight:700;color:var(--muted)">${filtered.length} ${filtered.length === 1 ? 'pedido mostrado' : 'pedidos mostrados'} · ${money(filteredTotal)}</div>
        ${unconfirmedCount ? `<span style="font-size:11px;color:var(--muted)">${unconfirmedCount} aún sin confirmar por Finanzas</span>` : ''}
      </div>
      <div id="envAlertsListWrap">${listHtml}</div>
    </div>`;
  }

  function renderEnvios() {
    syncDefaultDates(false);
    const guideIdx = buildShipmentDeliveryIndex();
    const confirmedLogs = (Array.isArray(State.mailLog) ? State.mailLog : []).filter((e: any) => !!e?.finConfirmed);
    const overdueGuidesCount = confirmedLogs.filter((e: any) => getMailLogGuideSla(e, guideIdx).status === 'OVERDUE_48').length;
    const warnGuidesCount = overdueGuidesCount ? 0 : confirmedLogs.filter((e: any) => getMailLogGuideSla(e, guideIdx).status === 'WARN_24_48').length;
    const envBadgeCount = overdueGuidesCount || warnGuidesCount;
    const envBadgeStyle = overdueGuidesCount
      ? `background:${State.envSub === 'ALERTAS' ? '#fff' : 'var(--red-bg)'};color:var(--red-text)`
      : `background:${State.envSub === 'ALERTAS' ? '#fff' : 'var(--amber-bg, var(--surface-subtle))'};color:var(--amber-text, #b45309)`;
    const envAlertsBadge = envBadgeCount
      ? ` <span style="display:inline-block;margin-left:4px;padding:1px 6px;border-radius:999px;font-size:10.5px;font-weight:800;line-height:1.25;${envBadgeStyle}">${envBadgeCount}</span>`
      : '';
    const envHeader = `
      <div class="legend-banner mod-banner-envios"><div class="mod-banner-left">${modIconTile('envios')}<div><b>Última carga (Envíos):</b> <span style="color:var(--muted)">${esc(State.meta.envMeta || '')}</span></div></div><span class="badge b-info">Envíos</span></div>
      <div class="seg-tabs">
        <button class="seg-tab ${State.envSub !== 'ALERTAS' ? 'active' : ''}" onclick="State.envSub='BUSQUEDA';renderTabContent()">Búsqueda de Guías</button>
        <button class="seg-tab ${State.envSub === 'ALERTAS' ? 'active' : ''}" onclick="State.envSub='ALERTAS';renderTabContent()">Alertas de Guías${envAlertsBadge}</button>
      </div>`;
    if (State.envSub === 'ALERTAS') {
      return envHeader + `<div id="envAlertsArea">${renderEnvGuideAlertsPanelHtml()}</div>`;
    }
    const carriers = ['ALL', ...Array.from(new Set<string>(State.shipments.map((s: any) => s.carrier))).sort()];
    const resHtml = !State.envApplied
      ? `<div class="empty-box">Presiona <b>Aplicar Filtro</b> o busca un cliente o guía.</div>`
      : !State.envGroups.length
        ? `<div class="empty-box"><div>No se encontraron guías con ese filtro (último semestre).</div>${State.envPeriod !== 'ALL' ? `<button type="button" class="btn btn-sec btn-sm" style="margin-top:8px" onclick="State.envPeriod='ALL';applyEnvFilter()">Buscar en Todas las Fechas (TODO)</button>` : ''}</div>`
        : State.envGroups
            .map(
              (g: any, gi: number) => `<div class="card cyan">
        <div class="chip-scroll">
          ${g.carriers.map((c: string) => `<span class="badge b-info">${esc(c)}</span>`).join('')}
          <span class="badge b-neutral">${esc(g.date)}</span>
          ${g.items.length > 1 ? `<span class="badge b-warn">${g.items.length} guías agrupadas</span>` : ''}
          ${g.totalBoxes > 0 ? `<span class="badge b-ok">${g.totalBoxes} cajas</span>` : ''}
        </div>
        <div style="font-weight:700;font-size:15px">${esc(g.clientCode)} · ${esc(g.clientName)}</div>
        ${g.items
          .map(
            (it: any, idx: number) => `<div class="divider"></div>
          <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px">
            <div>
              <div class="mono" style="font-weight:800;font-size:13px;color:var(--primary)">${g.items.length > 1 ? `${idx + 1}. ` : ''}Guía: ${esc(it.guide)}</div>
              ${it.destReason ? `<div style="font-size:12px;color:var(--text);margin-top:2px">Razón social destino: <b>${esc(it.destReason)}</b></div>` : ''}
              ${it.recipient ? `<div style="font-size:12px;color:var(--muted);margin-top:1px">Destinatario: <b>${esc(it.recipient)}</b></div>` : ''}
              <div style="font-size:12px;color:var(--muted);margin-top:2px">${esc(it.carrier)} · ${esc(it.reference || 'Sin ref.')}${it.boxes ? ` · ${it.boxes} caja(s)` : ''}</div>
              ${extraBadgeHtml(it.extraCols)}
            </div>
            <span class="badge b-ok">${esc(it.status)}</span>
          </div>`,
          )
          .join('')}
        <div class="grid-2" style="margin-top:10px">
          <button class="btn btn-sec btn-sm" onclick="copyText(State.envGroups[${gi}].waText,'Guía copiada')">📋 Copiar</button>
          <button class="btn btn-green btn-sm" data-code="${esc(g.clientCode)}" onclick="shareViaSystemMenu(State.envGroups[${gi}].waText,'Guía · '+this.dataset.code,State.envGroups[${gi}].doc)">📤 Compartir</button>
        </div>
      </div>`,
            )
            .join('');

    return `
      ${envHeader}
      <div class="split-2">
        <div class="card cyan">
          <div class="seg-tabs">
            <button class="seg-tab ${State.envPeriod === 'ALL' ? 'active' : ''}" onclick="State.envPeriod='ALL';renderTabContent()">TODO</button>
            <button class="seg-tab ${State.envPeriod === 'DAY' ? 'active' : ''}" onclick="State.envPeriod='DAY';State.envDate=todayISO();renderTabContent()">POR DÍA</button>
            <button class="seg-tab ${State.envPeriod === 'MONTH' ? 'active' : ''}" onclick="State.envPeriod='MONTH';State.envMonth=State.envMonth||currentYM();renderTabContent()">POR MES</button>
          </div>
          ${State.envPeriod === 'DAY' ? `<input class="inp" type="date" style="margin-bottom:8px" value="${esc(State.envDate)}" onchange="State.envDate=this.value||todayISO()"/>` : ''}
          ${State.envPeriod === 'MONTH' ? `<input class="inp" type="month" style="margin-bottom:8px" value="${esc(State.envMonth)}" onchange="State.envMonth=this.value||currentYM()"/>` : ''}
          <label class="field-lbl">Paquetería</label>
          <select class="sel" style="margin-bottom:8px" onchange="State.envCarrier=this.value">
            ${carriers.map((c) => `<option value="${esc(c)}" ${State.envCarrier === c ? 'selected' : ''}>${c === 'ALL' ? 'Todas' : esc(c)}</option>`).join('')}
          </select>
          <label class="field-lbl">Buscar cliente o guía</label>
          <input class="inp" placeholder="Código, nombre, razón social o guía..." style="margin-bottom:10px" value="${esc(State.envSearch)}" oninput="State.envSearch=this.value" onkeydown="if(event.key==='Enter')applyEnvFilter()" />
          <button class="btn btn-pri" style="width:100%" onclick="applyEnvFilter()">Aplicar Filtro</button>
        </div>
        <div>${resHtml}</div>
      </div>`;
  }
  function applyEnvFilter(silent = false) {
    const cMap = new Map<string, string>(State.clients.map((c: any) => [c.code.toUpperCase(), c.name]));
    const q = norm(State.envSearch);
    const ISO_DATE_RE = /^\d{4}-\d{2}-\d{2}$/;
    const maxDate = State.shipments.reduce((m: string, s: any) => {
      const sd = excelDateToISO(s.shipDate);
      return ISO_DATE_RE.test(sd) && sd > m ? sd : m;
    }, '');
    let cutoffDt = '0000-00-00';
    if (ISO_DATE_RE.test(maxDate)) {
      const baseDt = new Date(maxDate + 'T00:00:00');
      if (!isNaN(baseDt.getTime())) {
        baseDt.setMonth(baseDt.getMonth() - 6);
        if (!isNaN(baseDt.getTime())) cutoffDt = baseDt.toISOString().slice(0, 10);
      }
    }

    const filtered = State.shipments.filter((r: any) => {
      if (!cMap.has(r.clientCode)) return false;
      const shipIso = excelDateToISO(r.shipDate);
      if (ISO_DATE_RE.test(shipIso) && shipIso < cutoffDt) return false;
      if (State.envCarrier !== 'ALL' && r.carrier !== State.envCarrier) return false;
      if (State.envPeriod === 'DAY' && State.envDate && shipIso !== State.envDate) return false;
      if (State.envPeriod === 'MONTH' && State.envMonth && !shipIso.startsWith(State.envMonth)) return false;
      if (q) {
        const hay = norm(`${r.clientCode} ${cMap.get(r.clientCode) || r.clientName} ${r.guide} ${r.tracking} ${r.deliveryRef || ''} ${r.reference} ${r.destReason || ''} ${r.recipient || ''}`);
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    const map = new Map<string, any[]>();
    filtered.forEach((r: any) => {
      const k = `${r.clientCode}__${r.shipDate || 'SIN'}`;
      if (!map.has(k)) map.set(k, []);
      map.get(k)!.push(r);
    });

    State.envGroups = Array.from(map.values())
      .map((list: any[]) => {
        const f = list[0];
        const totalBoxes = list.reduce((s, x) => s + (parseInt(String(x.boxes).replace(/\D/g, ''), 10) || 0), 0);
        const carriers = Array.from(new Set(list.map((x) => x.carrier)));
        const recipients = Array.from(new Set(list.map((x) => x.recipient).filter(Boolean)));
        const destReasons = Array.from(new Set(list.map((x) => x.destReason).filter(Boolean)));
        const cCode = f.clientCode;
        const cName = cMap.get(cCode) || f.clientName;
        const getCarrierTrackingUrl = (carrier: string) => {
          const c = norm(carrier);
          if (c.includes('estafeta') || c.includes('etafeta')) return 'https://www.estafeta.com/Herramientas/Rastreo';
          if (c.includes('paquete') && c.includes('express')) return 'https://www.paquetexpress.com.mx/rastreo';
          if (c.includes('estrella')) return 'https://estrellablancapaqueteria.com/rastreo';
          return '';
        };
        const trackingLines = carriers
          .map((car) => {
            const url = getCarrierTrackingUrl(car);
            return url ? `🔗 Rastreo *${car}*: ${url}` : '';
          })
          .filter(Boolean);
        const isMulti = list.length > 1;
        const waText = [
          isMulti
            ? 'Estimado cliente, le comparto la información correspondiente a las guías de envío 📦 generadas para sus pedidos.'
            : 'Estimado cliente, le comparto la información correspondiente a la guía de envío 📦 generada para su pedido.',
          '',
          'A continuación, encontrará los datos de rastreo 🔍 para dar seguimiento al traslado 🚚 y entrega de su mercancía.',
          '',
          `*${isMulti ? 'Guías de envío Refacciones MD' : 'Guía de envío Refacciones MD'}*`,
          `Cliente: *${cCode} - ${cName}*`,
          ...(destReasons.length ? [`Razón social destino: *${destReasons.join(' / ')}*`] : []),
          ...(recipients.length ? [`Destinatario: *${recipients.join(' / ')}*`] : []),
          `Fecha: *${f.shipDate}*${totalBoxes ? ` · Total: *${totalBoxes} caja(s)*` : ''}`,
          '',
          ...list.map((it, i) => {
            const destTxt = [it.destReason, it.recipient].filter((v, vi, a) => v && a.indexOf(v) === vi).join(' / ');
            return `${isMulti ? `${i + 1}. ` : '• '}*${it.carrier}* | Guía: *${it.guide}*${destTxt ? ` | Destino: ${destTxt}` : ''}${it.reference ? ` | ${it.reference}` : ''}`;
          }),
          ...(trackingLines.length ? ['', ...trackingLines] : []),
        ].join('\n');
        const doc: ShareDocPayload = {
          title: list.length > 1 ? 'Guías de Envío de Refacciones' : 'Guía de Envío de Refacciones',
          subtitle: `${cCode} · ${cName}`,
          badge: carriers.join(' / '),
          filenameBase: buildDocFilename('GUI', cCode, f.shipDate || todayISO()),
          text: waText,
          meta: [
            {label: 'Cliente', value: `${cCode} - ${cName}`},
            ...(destReasons.length ? [{label: 'Razón social destino', value: destReasons.join(' / ')}] : []),
            {label: 'Fecha de Envío', value: formatDMY(f.shipDate) || 'Sin fecha'},
            ...(recipients.length ? [{label: 'Destinatario', value: recipients.join(' / ')}] : []),
            {label: 'Resumen', value: `${list.length} guía(s)${totalBoxes ? ` · ${totalBoxes} caja(s)` : ''}`},
          ],
          columns: [
            {header: 'Paquetería', align: 'left', widthWeight: 18},
            {header: 'Guía', align: 'left', widthWeight: 20, mono: true},
            {header: 'Razón social / Destinatario', align: 'left', widthWeight: 28},
            {header: 'Referencia', align: 'left', widthWeight: 16, mono: true},
            {header: 'Cajas', align: 'center', widthWeight: 8},
            {header: 'Estatus', align: 'center', widthWeight: 10},
          ],
          rows: list.map((it) => [
            it.carrier,
            it.guide,
            [it.destReason, it.recipient].filter((v, vi, a) => v && a.indexOf(v) === vi).join(' · ') || '—',
            it.reference || it.tracking || '—',
            it.boxes || '1',
            it.status || 'EN RUTA',
          ]),
        };
        return {
          clientCode: cCode,
          clientName: cName,
          destReasons,
          date: f.shipDate || 'Sin fecha',
          items: list,
          carriers,
          recipients,
          totalBoxes,
          waText,
          doc,
        };
      })
      .sort((a, b) => b.date.localeCompare(a.date) || a.clientCode.localeCompare(b.clientCode))
      .slice(0, 60);
    State.envApplied = true;
    if (!silent) renderTabContent();
  }

  /* ============================================================================
     4. VENTAS & DESGLOSE BGP / BGO
  ============================================================================ */
  function renderCategoryGridHtml(item: any) {
    const cats = [
      {name: 'Refacciones', r: item.rRef || 0, o: item.oRef || 0},
      {name: 'Mantenimiento', r: item.rMan || 0, o: item.oMan || 0},
      {name: 'Desgaste', r: item.rDes || 0, o: item.oDes || 0},
      {name: 'Lubricante', r: item.rLub || 0, o: item.oLub || 0},
    ];
    return `<div class="ven-cat-grid">${cats
      .map((c) => {
        const p = pctInt(c.r, c.o);
        const fPct = c.o > 0 ? Math.max(0, 100 - p) : 0;
        const fAmt = Math.max(0, c.o - c.r);
        const exc = c.o > 0 && c.r > c.o ? c.r - c.o : 0;
        const barCol = p >= 80 ? 'var(--green)' : p >= 40 ? 'var(--cyan)' : 'var(--amber)';
        const pctCol = p >= 80 ? 'var(--green-text)' : p >= 40 ? 'var(--primary)' : 'var(--red-text)';
        const statusLine =
          c.o <= 0 && c.r > 0
            ? `<span style="color:var(--green-text)">Sin obj. · ${money(c.r)}</span>`
            : fAmt > 0
              ? `<span style="color:var(--red-text)">Falta ${fPct}% · ${money(fAmt)}</span>`
              : exc > 0
                ? `<span style="color:var(--green-text)">Cumplido (+${money(exc)})</span>`
                : c.o > 0
                  ? `<span style="color:var(--green-text)">Meta cumplida (100%)</span>`
                  : `<span style="color:var(--muted)">Sin objetivo</span>`;
        return `<div class="ven-cat-box">
          <div class="ven-cat-head">
            <span class="ven-cat-name">${c.name}</span>
            <span class="ven-cat-pct" style="color:${pctCol}">${p}% av.</span>
          </div>
          <div class="ven-cat-nums">${money(c.r)} <span style="color:var(--muted);font-weight:500">/ ${money(c.o)}</span></div>
          <div class="progress-track" style="height:5px;margin:5px 0 3px 0"><div class="progress-fill" style="width:${Math.min(100, p)}%;background:${barCol}"></div></div>
          <div class="ven-cat-falta">${statusLine}</div>
        </div>`;
      })
      .join('')}</div>`;
  }
  function buildCategoryRowsForShare(item: any): string[][] {
    const cats = [
      ['Refacciones', item.rRef || 0, item.oRef || 0],
      ['Mantenimiento', item.rMan || 0, item.oMan || 0],
      ['Desgaste', item.rDes || 0, item.oDes || 0],
      ['Lubricante', item.rLub || 0, item.oLub || 0],
    ] as [string, number, number][];
    return cats.map(([name, r, o]) => {
      const p = pctInt(r, o);
      const falta = Math.max(0, o - r);
      return [name, money(r), money(o), `${p}%`, falta > 0 ? money(falta) : '$0.00'];
    });
  }

  function renderDesgloseGridHtml(item: any) {
    const tot = Number(item.total ?? (Number(item.bgp2w || 0) + Number(item.bgp3w || 0) + Number(item.advance || 0) + Number(item.bgo || 0)));
    const lines = [
      {name: 'BGP 2W', val: Number(item.bgp2w || 0), barCol: 'var(--primary)', textCol: 'var(--primary)'},
      {name: 'BGP 3W', val: Number(item.bgp3w || 0), barCol: 'var(--cyan)', textCol: 'var(--primary)'},
      {name: 'ADVANCE', val: Number(item.advance || 0), barCol: 'var(--amber)', textCol: 'var(--amber-text)'},
      {name: 'BGO', val: Number(item.bgo || 0), barCol: 'var(--purple)', textCol: 'var(--purple-text)'},
    ];
    return `<div class="ven-cat-grid">${lines
      .map((l) => {
        const share = tot > 0 ? Math.round((l.val / tot) * 100) : 0;
        const statusLine =
          l.val > 0
            ? `<span style="color:${l.textCol}">${share}% del total</span>`
            : `<span style="color:var(--muted)">Sin facturación</span>`;
        return `<div class="ven-cat-box">
          <div class="ven-cat-head">
            <span class="ven-cat-name">${l.name}</span>
            <span class="ven-cat-pct" style="color:${l.val > 0 ? l.textCol : 'var(--muted)'}">${share}% part.</span>
          </div>
          <div class="ven-cat-nums">${money(l.val)} <span style="color:var(--muted);font-weight:500">/ ${money(tot)}</span></div>
          <div class="progress-track" style="height:5px;margin:5px 0 3px 0"><div class="progress-fill" style="width:${Math.min(100, share)}%;background:${l.val > 0 ? l.barCol : 'var(--border)'}"></div></div>
          <div class="ven-cat-falta">${statusLine}</div>
        </div>`;
      })
      .join('')}</div>`;
  }

  function renderVentasResultsHtml() {
    const repDate = getVentasReportDate();
    const pLbl = State.meta.venPeriodLabel || repDate;
    const groups = computeVentasGroups();
    (window as any)._venGroupsCache = groups;
    const totObj = groups.reduce((s, g) => s + g.oTot, 0);
    const totFac = groups.reduce((s, g) => s + g.rTot, 0);
    const pct = pctInt(totFac, totObj);
    const faltaTot = Math.max(0, totObj - totFac);

    const allWa = [
      `*Reporte de Avance de Ventas · Fecha: ${repDate}*`,
      `Refacciones MD · Clientes mostrados: ${groups.length}${State.venType !== 'ALL' ? ` · Tipo: ${State.venType}` : ''}`,
      `Facturado: *${money(totFac)}* / Obj: ${money(totObj)} (*${pct}%*)`,
      '',
      ...groups.slice(0, 35).map((g, i) => `${i + 1}. *${g.clientCode} - ${g.clientName}*: ${money(g.rTot)} / ${money(g.oTot)} (*${pctInt(g.rTot, g.oTot)}%*)`),
    ].join('\n');
    (window as any)._venAllWa = allWa;
    (window as any)._venAllDoc = {
      title: 'Reporte de Avance de Ventas',
      subtitle: `Resumen Consolidado (${groups.length} clientes)`,
      badge: `${pct}% AVANCE`,
      reportDate: repDate,
      filenameBase: buildDocFilename('AVA', 'GENERAL', repDate),
      text: allWa,
      meta: [
        {label: 'Fecha del Reporte', value: repDate},
        {label: 'Origen / Corte', value: pLbl},
        {label: 'Tipo de Cliente', value: State.venType === 'ALL' ? 'Todos los tipos' : State.venType},
        {label: 'Clientes Filtrados', value: `${groups.length} clientes`},
      ],
      kpis: [
        {label: 'Facturado', value: money(totFac), tone: 'primary'},
        {label: 'Objetivo', value: money(totObj), tone: 'cyan'},
        {label: 'Avance Global', value: `${pct}%`, tone: pct >= 80 ? 'green' : 'amber'},
        {label: 'Falta p/ Meta', value: money(faltaTot), tone: faltaTot > 0 ? 'amber' : 'green'},
      ],
      columns: [
        {header: 'Código', align: 'left', widthWeight: 14, mono: true},
        {header: 'Cliente', align: 'left', widthWeight: 38},
        {header: 'Suc.', align: 'center', widthWeight: 8},
        {header: 'Objetivo', align: 'right', widthWeight: 15},
        {header: 'Facturado', align: 'right', widthWeight: 15},
        {header: 'Avance', align: 'right', widthWeight: 10},
      ],
      rows: groups.map((g) => [
        g.clientCode,
        g.clientName,
        String(g.branches.length),
        money(g.oTot),
        money(g.rTot),
        `${pctInt(g.rTot, g.oTot)}%`,
      ]),
      totalRow: {label: `Total Facturado (Objetivo: ${money(totObj)})`, value: money(totFac)},
    } satisfies ShareDocPayload;

    for (let i = groups.length; i < _lastVenWinCount; i++) {
      delete (window as any)['_venWa_' + i];
      delete (window as any)['_venDoc_' + i];
    }
    _lastVenWinCount = groups.length;

    return `
      <div class="kpi-row">
        <div class="kpi-box kpi-blue"><div class="kpi-val">${money(totFac)}</div><div class="kpi-lbl">FACTURADO (${groups.length})</div></div>
        <div class="kpi-box kpi-cyan"><div class="kpi-val">${money(totObj)}</div><div class="kpi-lbl">OBJETIVO</div></div>
        <div class="kpi-box kpi-green">
          <div class="kpi-val">${pct}%</div>
          <div class="kpi-lbl">AVANCE</div>
          <div class="progress-track" style="height:5px;margin-top:5px;border-color:#BBF7D0"><div class="progress-fill" style="width:${Math.min(100, pct)}%;background:#16A34A"></div></div>
        </div>
      </div>
      ${
        groups
          .map((g, gi) => {
            const gp = pctInt(g.rTot, g.oTot);
            const falta = Math.max(0, g.oTot - g.rTot);
            const faltaPct = g.oTot > 0 ? Math.max(0, 100 - gp) : 0;
            const exp = State.venExpanded.has(g.clientCode);
            const col = gp >= 80 ? 'var(--green)' : gp >= 40 ? 'var(--cyan)' : 'var(--amber)';
            const catWa = [
              `• Refacciones: *${money(g.rRef)}* / ${money(g.oRef)} (*${pctInt(g.rRef, g.oRef)}%*)`,
              `• Mantenimiento: *${money(g.rMan)}* / ${money(g.oMan)} (*${pctInt(g.rMan, g.oMan)}%*)`,
              `• Desgaste: *${money(g.rDes)}* / ${money(g.oDes)} (*${pctInt(g.rDes, g.oDes)}%*)`,
              `• Lubricante: *${money(g.rLub)}* / ${money(g.oLub)} (*${pctInt(g.rLub, g.oLub)}%*)`,
            ].join('\n');
            const brWa =
              g.branches.length > 1
                ? '\n\n*Sucursales:*\n' + g.branches.map((b: any) => `• ${b.branch}: ${money(b.rTot)} / ${money(b.oTot)} (*${pctInt(b.rTot, b.oTot)}%*)`).join('\n')
                : '';
            const wa = `*Reporte de Avance de Ventas · Fecha: ${repDate}*\nRefacciones MD (${pLbl})\nCliente: *${g.clientCode} - ${g.clientName}*\nFacturado: *${money(g.rTot)}* / Obj: ${money(g.oTot)} (*${gp}%*)\nFalta: ${money(falta)} (${faltaPct}%)\n\n${catWa}${brWa}`;
            (window as any)['_venWa_' + gi] = wa;
            (window as any)['_venDoc_' + gi] = {
              title: 'Reporte de Avance de Ventas',
              subtitle: `${g.clientCode} · ${g.clientName}`,
              badge: `${gp}% AVANCE`,
              reportDate: repDate,
              filenameBase: buildDocFilename('AVA', g.clientCode, repDate),
              text: wa,
              meta: [
                {label: 'Cliente', value: `${g.clientCode} - ${g.clientName}`},
                {label: 'Fecha del Reporte', value: repDate},
                {
                  label: 'Avance Categorías',
                  value: `Ref: ${pctInt(g.rRef, g.oRef)}% · Mant: ${pctInt(g.rMan, g.oMan)}% · Desg: ${pctInt(g.rDes, g.oDes)}% · Lub: ${pctInt(g.rLub, g.oLub)}%`,
                },
              ],
              kpis: [
                {label: 'Facturado', value: money(g.rTot), tone: 'primary'},
                {label: 'Objetivo', value: money(g.oTot), tone: 'cyan'},
                {label: 'Avance', value: `${gp}%`, tone: gp >= 80 ? 'green' : 'amber'},
                {label: 'Falta p/ Meta', value: money(falta), tone: falta > 0 ? 'amber' : 'green'},
              ],
              columns:
                g.branches.length > 1
                  ? [
                      {header: 'Sucursal', align: 'left', widthWeight: 26},
                      {header: 'Ref.', align: 'right', widthWeight: 14},
                      {header: 'Mant.', align: 'right', widthWeight: 13},
                      {header: 'Desg.', align: 'right', widthWeight: 13},
                      {header: 'Lub.', align: 'right', widthWeight: 13},
                      {header: 'Facturado', align: 'right', widthWeight: 13},
                      {header: 'Av.', align: 'right', widthWeight: 8},
                    ]
                  : [
                      {header: 'Categoría', align: 'left', widthWeight: 28},
                      {header: 'Facturado', align: 'right', widthWeight: 20},
                      {header: 'Objetivo', align: 'right', widthWeight: 20},
                      {header: 'Avance', align: 'right', widthWeight: 12},
                      {header: 'Falta', align: 'right', widthWeight: 20},
                    ],
              rows:
                g.branches.length > 1
                  ? g.branches.map((b: any) => [
                      b.branch,
                      `${money(b.rRef)} (${pctInt(b.rRef, b.oRef)}%)`,
                      `${money(b.rMan)} (${pctInt(b.rMan, b.oMan)}%)`,
                      `${money(b.rDes)} (${pctInt(b.rDes, b.oDes)}%)`,
                      `${money(b.rLub)} (${pctInt(b.rLub, b.oLub)}%)`,
                      money(b.rTot),
                      `${pctInt(b.rTot, b.oTot)}%`,
                    ])
                  : buildCategoryRowsForShare(g),
              totalRow: {label: `Total Facturado (Objetivo: ${money(g.oTot)})`, value: money(g.rTot)},
            } satisfies ShareDocPayload;

            g.branches.forEach((b: any, bi: number) => {
              const bp = pctInt(b.rTot, b.oTot);
              const bFalta = Math.max(0, b.oTot - b.rTot);
              const bFaltaPct = b.oTot > 0 ? Math.max(0, 100 - bp) : 0;
              const bWa = [
                `*Reporte de Avance de Ventas · Fecha: ${repDate}*`,
                `Cliente: *${g.clientCode} - ${g.clientName}*`,
                `Sucursal: *${b.branch}*`,
                `Facturado: *${money(b.rTot)}* / Obj: ${money(b.oTot)} (*${bp}%*)`,
                `Falta: ${money(bFalta)} (${bFaltaPct}%)`,
                '',
                `• Refacciones: *${money(b.rRef)}* / ${money(b.oRef)} (*${pctInt(b.rRef, b.oRef)}%*)`,
                `• Mantenimiento: *${money(b.rMan)}* / ${money(b.oMan)} (*${pctInt(b.rMan, b.oMan)}%*)`,
                `• Desgaste: *${money(b.rDes)}* / ${money(b.oDes)} (*${pctInt(b.rDes, b.oDes)}%*)`,
                `• Lubricante: *${money(b.rLub)}* / ${money(b.oLub)} (*${pctInt(b.rLub, b.oLub)}%*)`,
              ].join('\n');
              (window as any)[`_venBrWa_${gi}_${bi}`] = bWa;
              (window as any)[`_venBrDoc_${gi}_${bi}`] = {
                title: 'Reporte de Avance de Ventas',
                subtitle: `${g.clientCode} · ${b.branch}`,
                badge: `${bp}% AVANCE`,
                reportDate: repDate,
                filenameBase: buildDocFilename('AVA', `${g.clientCode}_${b.branch}`, repDate),
                text: bWa,
                meta: [
                  {label: 'Cliente', value: `${g.clientCode} - ${g.clientName}`},
                  {label: 'Sucursal', value: b.branch},
                  {label: 'Fecha del Reporte', value: repDate},
                ],
                kpis: [
                  {label: 'Facturado', value: money(b.rTot), tone: 'primary'},
                  {label: 'Objetivo', value: money(b.oTot), tone: 'cyan'},
                  {label: 'Avance', value: `${bp}%`, tone: bp >= 80 ? 'green' : 'amber'},
                  {label: 'Falta p/ Meta', value: money(bFalta), tone: bFalta > 0 ? 'amber' : 'green'},
                ],
                columns: [
                  {header: 'Categoría', align: 'left', widthWeight: 28},
                  {header: 'Facturado', align: 'right', widthWeight: 20},
                  {header: 'Objetivo', align: 'right', widthWeight: 20},
                  {header: 'Avance', align: 'right', widthWeight: 12},
                  {header: 'Falta', align: 'right', widthWeight: 20},
                ],
                rows: buildCategoryRowsForShare(b),
                totalRow: {label: `Total Sucursal (Objetivo: ${money(b.oTot)})`, value: money(b.rTot)},
              } satisfies ShareDocPayload;
            });

            return `<div class="card ${gp >= 80 ? 'green' : gp >= 40 ? 'cyan' : 'amber'}">
          <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px">
            <div><span class="mono" style="font-weight:800;color:var(--primary)">${esc(g.clientCode)}</span> <span class="badge b-neutral">${g.branches.length} suc.</span> <span style="font-size:11px;color:var(--muted);font-weight:600">${esc(g.clientType)}</span><div style="font-weight:700">${esc(g.clientName)}</div></div>
            <div style="text-align:right"><div class="head-font" style="font-weight:800;font-size:20px;color:var(--primary);line-height:1">${gp}%</div><div style="font-size:11.5px;font-weight:700;color:${falta > 0 ? 'var(--red-text)' : 'var(--green-text)'}">${falta > 0 ? `Falta ${faltaPct}%` : 'Meta cumplida'}</div></div>
          </div>
          <div style="display:flex;justify-content:space-between;font-size:12.5px;margin-top:6px"><span>Fact: <b>${money(g.rTot)}</b></span><span>Obj: <b>${money(g.oTot)}</b></span></div>
          <div class="progress-track" style="margin:6px 0 4px 0"><div class="progress-fill" style="width:${Math.min(100, gp)}%;background:${col}"></div></div>
          <div style="font-size:12px;font-weight:700;color:${falta > 0 ? 'var(--red-text)' : 'var(--green-text)'};margin-bottom:9px">${
            falta > 0 ? `Falta para objetivo: ${money(falta)} (${faltaPct}%)` : `Objetivo cumplido${g.oTot > 0 && g.rTot > g.oTot ? ` (+${money(g.rTot - g.oTot)})` : ''}`
          }</div>
          ${renderCategoryGridHtml(g)}
          ${
            g.branches.length > 1
              ? `<div class="grid-3">
                  <button class="btn btn-sec btn-sm" data-code="${esc(g.clientCode)}" onclick="toggleVenExp(this.dataset.code)">${exp ? 'Ocultar' : 'Ver'} Suc. (${g.branches.length})</button>
                  <button class="btn btn-pri btn-sm" onclick="exportClientVentasXlsx(${gi})">⬇️ Excel</button>
                  <button class="btn btn-green btn-sm" data-code="${esc(g.clientCode)}" onclick="shareViaSystemMenu(window['_venWa_${gi}'],'Ventas · '+this.dataset.code,window['_venDoc_${gi}'])">📤 Compartir</button>
                </div>`
              : `<div class="grid-2">
                  <button class="btn btn-pri btn-sm" onclick="exportClientVentasXlsx(${gi})">⬇️ Excel</button>
                  <button class="btn btn-green btn-sm" data-code="${esc(g.clientCode)}" onclick="shareViaSystemMenu(window['_venWa_${gi}'],'Ventas · '+this.dataset.code,window['_venDoc_${gi}'])">📤 Compartir</button>
                </div>`
          }
          ${
            exp && g.branches.length > 1
              ? `<div class="ven-branch-section">
                  <div class="ven-branch-title">DESGLOSE POR SUCURSAL (${g.branches.length})</div>
                  ${g.branches
                    .map((b: any, bi: number) => {
                      const bp = pctInt(b.rTot, b.oTot);
                      const bFalta = Math.max(0, b.oTot - b.rTot);
                      const bFaltaPct = b.oTot > 0 ? Math.max(0, 100 - bp) : 0;
                      const bCol = bp >= 80 ? 'var(--green)' : bp >= 40 ? 'var(--cyan)' : 'var(--amber)';
                      return `<div class="ven-branch-card">
                        <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px">
                          <div style="font-weight:800;font-size:13.5px">${esc(b.branch)}</div>
                          <div style="text-align:right;flex-shrink:0">
                            <div class="head-font" style="font-weight:800;font-size:16px;color:var(--primary);line-height:1">${bp}%</div>
                            <div style="font-size:11px;font-weight:700;color:${bFalta > 0 ? 'var(--red-text)' : 'var(--green-text)'}">${bFalta > 0 ? `Falta ${bFaltaPct}% (${money(bFalta)})` : 'Cumplido'}</div>
                          </div>
                        </div>
                        <div style="font-size:12px;color:var(--muted);margin:4px 0"><b>${money(b.rTot)}</b> / ${money(b.oTot)}</div>
                        <div class="progress-track" style="height:6px;margin-bottom:8px"><div class="progress-fill" style="width:${Math.min(100, bp)}%;background:${bCol}"></div></div>
                        ${renderCategoryGridHtml(b)}
                        <div class="grid-2">
                          <button class="btn btn-sec btn-sm" onclick="exportBranchVentasXlsx(${gi},${bi})">⬇️ Excel Suc.</button>
                          <button class="btn btn-green btn-sm" onclick="shareBranchReport(${gi},${bi})">📤 Compartir Suc.</button>
                        </div>
                      </div>`;
                    })
                    .join('')}
                </div>`
              : ''
          }
        </div>`;
          })
          .join('') || `<div class="empty-box">Sin clientes que coincidan con este filtro.</div>`
      }`;
  }
  function updateVentasResultsOnly() {
    const el = document.getElementById('venResultsArea');
    if (el) {
      el.innerHTML = renderVentasResultsHtml();
      scheduleWorkspaceSave();
    } else {
      renderTabContent();
    }
  }
  function shareVentasSummary() {
    if (!(window as any)._venAllDoc) renderVentasResultsHtml();
    shareViaSystemMenu((window as any)._venAllWa || '', 'Reporte de Avance de Ventas', (window as any)._venAllDoc);
  }
  function shareBranchReport(gi: number, bi: number) {
    const doc = (window as any)[`_venBrDoc_${gi}_${bi}`];
    const wa = (window as any)[`_venBrWa_${gi}_${bi}`] || '';
    if (!doc) return toast('Sucursal no encontrada');
    shareViaSystemMenu(wa, doc.subtitle || 'Reporte de Avance de Ventas', doc);
  }
  function shareDesgloseSummary() {
    if (!(window as any)._dgDoc) return toast('Sin datos de desglose');
    shareViaSystemMenu((window as any)._dgWa || '', 'Reporte de Avance de Ventas · Desglose BGP / BGO', (window as any)._dgDoc);
  }

  function renderVentas() {
    const repDate = getVentasReportDate();
    const top = `
      <div class="legend-banner mod-banner-ventas"><div class="mod-banner-left">${modIconTile('ventas')}<div><b>Reporte de Avance de Ventas:</b> <span style="color:var(--muted)">${esc(State.meta.venMeta || '')}</span></div></div><span class="badge b-info">Fecha: ${esc(repDate)}</span></div>
      <div class="seg-tabs">
        <button class="seg-tab ${State.venSub === 'MAIN' ? 'active' : ''}" onclick="State.venSub='MAIN';renderTabContent()">Avance y Reportes</button>
        <button class="seg-tab ${State.venSub === 'DESGLOSE' ? 'active' : ''}" onclick="State.venSub='DESGLOSE';renderTabContent()">Desglose BGP / BGO</button>
      </div>`;

    if (State.venSub === 'MAIN') {
      const amtOpts = [
        ['ALL', 'Todos los montos'],
        ['ZERO', 'Sin compra ($0)'],
        ['LT_5K', 'Menores a $5,000'],
        ['LT_10K', 'Menores a $10,000'],
        ['GT_50K', 'Superiores a $50,000'],
        ['CUSTOM', 'Monto personalizado'],
      ];
      const venTypes = ['ALL', ...Array.from(new Set<string>(State.clients.map((c: any) => c.clientType || 'SIN CLASIFICAR'))).sort()];
      if (State.venType !== 'ALL' && !venTypes.includes(State.venType)) State.venType = 'ALL';
      return (
        top +
        `
        <div class="card">
          <input id="venSearchInput" class="inp" placeholder="Buscar cliente o sucursal..." style="margin-bottom:8px" value="${esc(State.venQ)}" oninput="State.venQ=this.value;updateVentasResultsOnly()" />
          <div class="grid-2" style="margin-bottom:8px">
            <select class="sel" onchange="State.venAmt=this.value;renderTabContent()">${amtOpts.map(([k, l]) => `<option value="${k}" ${State.venAmt === k ? 'selected' : ''}>${l}</option>`).join('')}</select>
            <select class="sel" onchange="State.venType=this.value;renderTabContent()">${venTypes.map((t) => `<option value="${esc(t)}" ${State.venType === t ? 'selected' : ''}>${t === 'ALL' ? 'Todos los tipos' : esc(t)}</option>`).join('')}</select>
          </div>
          ${
            State.venAmt === 'CUSTOM'
              ? `<div class="grid-2" style="margin-bottom:8px">
            <select class="sel" onchange="State.venOp=this.value;updateVentasResultsOnly()">
              ${[
                ['LT', 'Menor (<)'],
                ['LTE', 'Menor/igual (≤)'],
                ['GT', 'Mayor (>)'],
                ['GTE', 'Mayor/igual (≥)'],
              ]
                .map(([k, l]) => `<option value="${k}" ${State.venOp === k ? 'selected' : ''}>${l}</option>`)
                .join('')}
            </select>
            <input id="venCustomValInput" class="inp" type="number" placeholder="Monto $" value="${esc(State.venCustomVal)}" oninput="State.venCustomVal=this.value;updateVentasResultsOnly()" />
          </div>`
              : ''
          }
          <div class="grid-2">
            <button class="btn btn-pri btn-sm" onclick="exportVentasXlsx()">⬇️ Exportar Excel</button>
            <button class="btn btn-green btn-sm" onclick="shareVentasSummary()">📤 Compartir General</button>
          </div>
        </div>
        <div id="venResultsArea">${renderVentasResultsHtml()}</div>`
      );
    }

    const dg = computeDesgloseGroups();
    (window as any)._dgGroupsCache = dg;
    const states = ['ALL', ...Array.from(new Set<string>(State.desglose.map((d: any) => d.state || 'SIN ESTADO'))).sort()];
    const sumT = dg.reduce((s, g) => s + g.total, 0);
    const sum2 = dg.reduce((s, g) => s + g.bgp2w, 0);
    const sum3 = dg.reduce((s, g) => s + g.bgp3w, 0);
    const sumA = dg.reduce((s, g) => s + g.advance, 0);
    const sumB = dg.reduce((s, g) => s + g.bgo, 0);
    const dgWa = [
      `*Reporte de Avance de Ventas · Desglose BGP / BGO · Fecha: ${repDate}*`,
      `Clientes: ${dg.length} · Total: *${money(sumT)}*`,
      `2W: ${money(sum2)} | 3W+ADV: ${money(sum3 + sumA)} | BGO: ${money(sumB)}`,
    ].join('\n');
    (window as any)._dgWa = dgWa;
    (window as any)._dgDoc = {
      title: 'Reporte de Avance de Ventas',
      subtitle: 'Desglose por Línea BGP / BGO',
      badge: `${dg.length} CLIENTES`,
      reportDate: repDate,
      filenameBase: buildDocFilename('AVA', 'BGP_BGO', repDate),
      text: dgWa,
      meta: [
        {label: 'Fecha del Reporte', value: repDate},
        {label: 'Filtro Estado', value: State.dgState === 'ALL' ? 'Todos los estados' : State.dgState},
      ],
      kpis: [
        {label: 'BGP 2W', value: money(sum2), tone: 'primary'},
        {label: '3W + ADV', value: money(sum3 + sumA), tone: 'cyan'},
        {label: 'BGO', value: money(sumB), tone: 'purple'},
        {label: 'Total', value: money(sumT), tone: 'green'},
      ],
      columns: [
        {header: 'Código', align: 'left', widthWeight: 14, mono: true},
        {header: 'Cliente', align: 'left', widthWeight: 32},
        {header: '2W', align: 'right', widthWeight: 13},
        {header: '3W', align: 'right', widthWeight: 13},
        {header: 'ADV', align: 'right', widthWeight: 13},
        {header: 'BGO', align: 'right', widthWeight: 15},
      ],
      rows: dg.map((g) => [g.clientCode, g.clientName, money(g.bgp2w), money(g.bgp3w), money(g.advance), money(g.bgo)]),
      totalRow: {label: `Total Desglose BGP / BGO (${dg.length} clientes)`, value: money(sumT)},
    } satisfies ShareDocPayload;

    return (
      top +
      `
      <div class="card purple">
        <div class="sec-head"><h3 class="sec-title">Desglose BGP / BGO</h3><span class="badge b-purple">${dg.length} clientes</span></div>
        <div class="grid-2" style="margin-bottom:8px">
          <select class="sel" onchange="State.dgCli=this.value;renderTabContent()">${clientOptionsHtml(State.dgCli, 'Todos mis clientes', 'ALL')}</select>
          <select class="sel" onchange="State.dgState=this.value;renderTabContent()">${states.map((s) => `<option value="${esc(s)}" ${State.dgState === s ? 'selected' : ''}>${s === 'ALL' ? 'Todos los estados' : esc(s)}</option>`).join('')}</select>
        </div>
        <div class="grid-2" style="margin-bottom:8px">
          <select class="sel" onchange="State.dgCat=this.value;renderTabContent()">
            ${[
              ['ALL', 'Todas'],
              ['BGP2W', 'BGP 2W'],
              ['BGP3W', 'BGP 3W'],
              ['ADVANCE', 'ADVANCE'],
              ['BGO', 'BGO'],
            ]
              .map(([k, l]) => `<option value="${k}" ${State.dgCat === k ? 'selected' : ''}>${l}</option>`)
              .join('')}
          </select>
          <button class="btn btn-sec btn-sm" onclick="State.dgDesc=!State.dgDesc;renderTabContent()">Orden: ${State.dgDesc ? 'Mayor ↓' : 'Menor ↑'}</button>
        </div>
        <label style="display:flex;align-items:center;gap:8px;font-size:13px;font-weight:600;margin-bottom:8px">
          <input type="checkbox" ${State.dgExpand ? 'checked' : ''} onchange="State.dgExpand=this.checked;if(!this.checked)State.dgExpanded.clear();renderTabContent()"/> Desglosar sucursales en todos los clientes
        </label>
        <div class="grid-2">
          <button class="btn btn-pri btn-sm" onclick="exportDesgloseXlsx()">⬇️ Exportar .xlsx</button>
          <button class="btn btn-green btn-sm" onclick="shareDesgloseSummary()">📤 Compartir Reporte</button>
        </div>
      </div>
      <div class="kpi-row">
        <div class="kpi-box"><div class="kpi-val">${money(sum2)}</div><div class="kpi-lbl">BGP 2W</div></div>
        <div class="kpi-box" style="border-top-color:var(--cyan)"><div class="kpi-val">${money(sum3 + sumA)}</div><div class="kpi-lbl">3W + ADV</div></div>
        <div class="kpi-box" style="border-top-color:var(--purple)"><div class="kpi-val" style="color:var(--purple-text)">${money(sumB)}</div><div class="kpi-lbl">BGO (${money(sumT)})</div></div>
      </div>
      ${
        dg
          .map((g, gi) => {
            const bgpTot = g.bgp2w + g.bgp3w + g.advance;
            const bgpPct = pctInt(bgpTot, g.total);
            const bgoPct = pctInt(g.bgo, g.total);
            const cortePct = sumT > 0 ? pctInt(g.total, sumT) : 0;
            const exp = State.dgExpand || State.dgExpanded.has(g.clientCode);
            const tone = g.total >= 50000 ? 'green' : bgpPct >= 50 ? 'cyan' : 'purple';
            const barCol = g.total >= 50000 ? 'var(--green)' : bgpPct >= 50 ? 'var(--cyan)' : 'var(--purple)';
            const linesList = [
              ['BGP 2W', g.bgp2w],
              ['BGP 3W', g.bgp3w],
              ['ADVANCE', g.advance],
              ['BGO', g.bgo],
            ] as [string, number][];
            const topLine = [...linesList].sort((a, b) => b[1] - a[1])[0];
            const dgCliWa = [
              `*Desglose BGP / BGO · Fecha: ${repDate}*`,
              `Cliente: *${g.clientCode} - ${g.clientName}* (${g.state})`,
              `Total: *${money(g.total)}* (${cortePct}% del filtro)`,
              '',
              `• BGP 2W: *${money(g.bgp2w)}* (${pctInt(g.bgp2w, g.total)}%)`,
              `• BGP 3W: *${money(g.bgp3w)}* (${pctInt(g.bgp3w, g.total)}%)`,
              `• ADVANCE: *${money(g.advance)}* (${pctInt(g.advance, g.total)}%)`,
              `• BGO: *${money(g.bgo)}* (${pctInt(g.bgo, g.total)}%)`,
            ].join('\n');
            (window as any)[`_dgWa_${gi}`] = dgCliWa;
            (window as any)[`_dgDoc_${gi}`] = {
              title: 'Desglose BGP / BGO por Cliente',
              subtitle: `${g.clientCode} · ${g.clientName}`,
              badge: `${cortePct}% CORTE`,
              reportDate: repDate,
              filenameBase: buildDocFilename('AVA', `BGP_BGO_${g.clientCode}`, repDate),
              text: dgCliWa,
              meta: [
                {label: 'Cliente', value: `${g.clientCode} - ${g.clientName}`},
                {label: 'Estado', value: g.state},
                {label: 'Fecha del Reporte', value: repDate},
              ],
              kpis: [
                {label: 'BGP 2W', value: money(g.bgp2w), tone: 'primary'},
                {label: 'BGP 3W', value: money(g.bgp3w), tone: 'cyan'},
                {label: 'ADVANCE', value: money(g.advance), tone: 'amber'},
                {label: 'BGO', value: money(g.bgo), tone: 'purple'},
              ],
              columns:
                g.branches.length > 1
                  ? [
                      {header: 'Sucursal', align: 'left', widthWeight: 28},
                      {header: '2W', align: 'right', widthWeight: 14},
                      {header: '3W', align: 'right', widthWeight: 14},
                      {header: 'ADV', align: 'right', widthWeight: 14},
                      {header: 'BGO', align: 'right', widthWeight: 14},
                      {header: 'Total', align: 'right', widthWeight: 16},
                    ]
                  : [
                      {header: 'Línea', align: 'left', widthWeight: 42},
                      {header: 'Facturado', align: 'right', widthWeight: 32},
                      {header: 'Participación', align: 'right', widthWeight: 26},
                    ],
              rows:
                g.branches.length > 1
                  ? g.branches.map((b: any) => {
                      const bt = b.bgp2w + b.bgp3w + b.advance + b.bgo;
                      return [b.branch, money(b.bgp2w), money(b.bgp3w), money(b.advance), money(b.bgo), money(bt)];
                    })
                  : linesList.map(([ln, lv]) => [ln, money(lv), `${pctInt(lv, g.total)}%`]),
              totalRow: {label: 'Total Desglose Cliente', value: money(g.total)},
            } satisfies ShareDocPayload;

            return `<div class="card ${tone}">
              <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px">
                <div>
                  <span class="mono" style="font-weight:800;color:var(--primary)">${esc(g.clientCode)}</span>
                  <span class="badge b-neutral">${g.branches.length} suc.</span>
                  <span style="font-size:11px;color:var(--muted);font-weight:600">${esc(g.state)}</span>
                  <div style="font-weight:700">${esc(g.clientName)}</div>
                </div>
                <div style="text-align:right">
                  <div class="head-font" style="font-weight:800;font-size:20px;color:var(--primary);line-height:1">${money(g.total)}</div>
                  <div style="font-size:11.5px;font-weight:700;color:var(--muted)">${cortePct}% del corte</div>
                </div>
              </div>
              <div style="display:flex;justify-content:space-between;font-size:12.5px;margin-top:6px"><span>BGP: <b>${money(bgpTot)}</b> (${bgpPct}%)</span><span>BGO: <b>${money(g.bgo)}</b> (${bgoPct}%)</span></div>
              <div class="progress-track" style="margin:6px 0 4px 0"><div class="progress-fill" style="width:${Math.min(100, bgpPct)}%;background:${barCol}"></div></div>
              <div style="font-size:12px;font-weight:700;color:var(--primary);margin-bottom:9px">${
                topLine[1] > 0 ? `Línea principal: ${topLine[0]} (${pctInt(topLine[1], g.total)}%)` : 'Sin movimientos en este corte'
              }</div>
              ${renderDesgloseGridHtml(g)}
              ${
                g.branches.length > 1
                  ? `<div class="grid-3">
                      <button class="btn btn-sec btn-sm" data-code="${esc(g.clientCode)}" onclick="toggleDgExp(this.dataset.code)">${exp ? 'Ocultar' : 'Ver'} Suc. (${g.branches.length})</button>
                      <button class="btn btn-pri btn-sm" onclick="exportClientDesgloseXlsx(${gi})">⬇️ Excel</button>
                      <button class="btn btn-green btn-sm" data-code="${esc(g.clientCode)}" onclick="shareViaSystemMenu(window['_dgWa_${gi}'],'Desglose · '+this.dataset.code,window['_dgDoc_${gi}'])">📤 Compartir</button>
                    </div>`
                  : `<div class="grid-2">
                      <button class="btn btn-pri btn-sm" onclick="exportClientDesgloseXlsx(${gi})">⬇️ Excel</button>
                      <button class="btn btn-green btn-sm" data-code="${esc(g.clientCode)}" onclick="shareViaSystemMenu(window['_dgWa_${gi}'],'Desglose · '+this.dataset.code,window['_dgDoc_${gi}'])">📤 Compartir</button>
                    </div>`
              }
              ${
                exp && g.branches.length > 1
                  ? `<div class="ven-branch-section">
                      <div class="ven-branch-title">DESGLOSE POR SUCURSAL (${g.branches.length})</div>
                      ${g.branches
                        .map((b: any) => {
                          const bTot = b.bgp2w + b.bgp3w + b.advance + b.bgo;
                          const bShare = pctInt(bTot, g.total);
                          const bBgp = b.bgp2w + b.bgp3w + b.advance;
                          const bBgpPct = pctInt(bBgp, bTot);
                          const bCol = bBgpPct >= 50 ? 'var(--cyan)' : 'var(--purple)';
                          return `<div class="ven-branch-card">
                            <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px">
                              <div style="font-weight:800;font-size:13.5px">${esc(b.branch)}</div>
                              <div style="text-align:right;flex-shrink:0">
                                <div class="head-font" style="font-weight:800;font-size:16px;color:var(--primary);line-height:1">${money(bTot)}</div>
                                <div style="font-size:11px;font-weight:700;color:var(--muted)">${bShare}% del cliente</div>
                              </div>
                            </div>
                            <div style="font-size:12px;color:var(--muted);margin:4px 0">BGP: <b>${money(bBgp)}</b> (${bBgpPct}%) · BGO: <b>${money(b.bgo)}</b> (${pctInt(b.bgo, bTot)}%)</div>
                            <div class="progress-track" style="height:6px;margin-bottom:8px"><div class="progress-fill" style="width:${Math.min(100, bBgpPct)}%;background:${bCol}"></div></div>
                            ${renderDesgloseGridHtml({...b, total: bTot})}
                          </div>`;
                        })
                        .join('')}
                    </div>`
                  : ''
              }
            </div>`;
          })
          .join('') || `<div class="empty-box">Sin clientes que coincidan con este filtro.</div>`
      }`
    );
  }

  function computeVentasGroups() {
    const cMap = new Map<string, any>(State.clients.map((c: any) => [c.code.toUpperCase(), c]));
    const byCli = new Map<string, any[]>();
    State.sales.forEach((r: any) => {
      if (cMap.has(r.clientCode)) {
        if (!byCli.has(r.clientCode)) byCli.set(r.clientCode, []);
        byCli.get(r.clientCode)!.push(r);
      }
    });
    const all = Array.from(byCli.entries()).map(([code, rows]) => ({
      clientCode: code,
      clientName: cMap.get(code)?.name || rows[0].clientName,
      clientType: cMap.get(code)?.clientType || rows.find((r: any) => r.clientType)?.clientType || 'SIN CLASIFICAR',
      oRef: rows.reduce((s, x) => s + (x.oRef || 0), 0),
      oMan: rows.reduce((s, x) => s + (x.oMan || 0), 0),
      oDes: rows.reduce((s, x) => s + (x.oDes || 0), 0),
      oLub: rows.reduce((s, x) => s + (x.oLub || 0), 0),
      oTot: rows.reduce((s, x) => s + x.oTot, 0),
      rTot: rows.reduce((s, x) => s + x.rTot, 0),
      rRef: rows.reduce((s, x) => s + x.rRef, 0),
      rMan: rows.reduce((s, x) => s + x.rMan, 0),
      rDes: rows.reduce((s, x) => s + x.rDes, 0),
      rLub: rows.reduce((s, x) => s + x.rLub, 0),
      branches: rows,
    }));
    if (['ZERO', 'LT_5K', 'LT_10K', 'CUSTOM'].includes(State.venAmt)) {
      State.clients.forEach((c: any) => {
        if (!byCli.has(c.code))
          all.push({
            clientCode: c.code,
            clientName: c.name,
            clientType: c.clientType || 'SIN CLASIFICAR',
            oRef: 0,
            oMan: 0,
            oDes: 0,
            oLub: 0,
            oTot: 0,
            rTot: 0,
            rRef: 0,
            rMan: 0,
            rDes: 0,
            rLub: 0,
            branches: [],
          });
      });
    }
    const q = norm(State.venQ);
    const cv = numVal(State.venCustomVal);
    return all
      .filter((g) => {
        if (State.venType !== 'ALL' && g.clientType !== State.venType) return false;
        if (q && !norm(`${g.clientCode} ${g.clientName} ${g.clientType} ${g.branches.map((b: any) => b.branch).join(' ')}`).includes(q)) return false;
        switch (State.venAmt) {
          case 'ZERO':
            return g.rTot <= 0.001;
          case 'LT_5K':
            return g.rTot < 5000;
          case 'LT_10K':
            return g.rTot < 10000;
          case 'GT_50K':
            return g.rTot > 50000;
          case 'CUSTOM':
            return State.venOp === 'LT' ? g.rTot < cv : State.venOp === 'LTE' ? g.rTot <= cv : State.venOp === 'GT' ? g.rTot > cv : g.rTot >= cv;
          default:
            return true;
        }
      })
      .sort((a, b) => b.rTot - a.rTot);
  }
  function toggleDgExp(code: string) {
    if (State.dgExpanded.has(code)) State.dgExpanded.delete(code);
    else State.dgExpanded.add(code);
    preserveScrollRender();
  }
  async function exportClientDesgloseXlsx(gi: number) {
    const groups = (window as any)._dgGroupsCache || computeDesgloseGroups();
    const g = groups[gi];
    if (!g) return toast('Cliente no encontrado');
    const xlsxLib = await loadXlsxLib().catch(() => null);
    if (!xlsxLib) return toast('No se pudo cargar el módulo Excel');
    const repDate = getVentasReportDate();
    const wb = xlsxLib.utils.book_new();
    const summaryRows = [
      ['Desglose BGP / BGO por Cliente', `Fecha del reporte: ${repDate}`],
      ['Cliente', `${g.clientCode} - ${g.clientName}`],
      [],
      ['Línea', 'Facturado', 'Participación %'],
      ['BGP 2W', g.bgp2w, `${pctInt(g.bgp2w, g.total)}%`],
      ['BGP 3W', g.bgp3w, `${pctInt(g.bgp3w, g.total)}%`],
      ['ADVANCE', g.advance, `${pctInt(g.advance, g.total)}%`],
      ['BGO', g.bgo, `${pctInt(g.bgo, g.total)}%`],
      ['TOTAL', g.total, '100%'],
    ];
    xlsxLib.utils.book_append_sheet(wb, xlsxLib.utils.aoa_to_sheet(summaryRows), 'Resumen_Lineas');
    if (g.branches?.length) {
      const brSheet = [
        ['Desglose BGP / BGO · Sucursales', `Fecha del reporte: ${repDate}`],
        [],
        ['Sucursal', 'BGP 2W', 'BGP 3W', 'ADVANCE', 'BGO', 'Total'],
        ...g.branches.map((b: any) => [b.branch, b.bgp2w, b.bgp3w, b.advance, b.bgo, b.bgp2w + b.bgp3w + b.advance + b.bgo]),
      ];
      xlsxLib.utils.book_append_sheet(wb, xlsxLib.utils.aoa_to_sheet(brSheet), 'Sucursales');
    }
    await saveWorkbookXlsx(wb, `${buildDocFilename('AVA', `BGP_BGO_${g.clientCode}`, repDate)}.xlsx`, xlsxLib);
  }
  function toggleVenExp(code: string) {
    if (State.venExpanded.has(code)) State.venExpanded.delete(code);
    else State.venExpanded.add(code);
    updateVentasResultsOnly();
  }
  async function exportVentasXlsx() {
    const xlsxLib = await loadXlsxLib().catch(() => null);
    if (!xlsxLib) return toast('No se pudo cargar el módulo Excel');
    const repDate = getVentasReportDate();
    const g = computeVentasGroups();
    const wb = xlsxLib.utils.book_new();
    const res = [
      ['Reporte de Avance de Ventas', `Fecha del reporte: ${repDate}`],
      [],
      [
        'Código', 'Cliente', 'Sucursales', 'Facturado', 'Objetivo', 'Avance %', 'Falta $',
        'Refacciones Fact.', 'Refacciones Obj.', 'Refacciones %',
        'Mantenimiento Fact.', 'Mantenimiento Obj.', 'Mantenimiento %',
        'Desgaste Fact.', 'Desgaste Obj.', 'Desgaste %',
        'Lubricante Fact.', 'Lubricante Obj.', 'Lubricante %',
      ],
      ...g.map((x) => [
        x.clientCode,
        x.clientName,
        x.branches.length,
        x.rTot,
        x.oTot,
        pctInt(x.rTot, x.oTot) + '%',
        Math.max(0, x.oTot - x.rTot),
        x.rRef, x.oRef, pctInt(x.rRef, x.oRef) + '%',
        x.rMan, x.oMan, pctInt(x.rMan, x.oMan) + '%',
        x.rDes, x.oDes, pctInt(x.rDes, x.oDes) + '%',
        x.rLub, x.oLub, pctInt(x.rLub, x.oLub) + '%',
      ]),
    ];
    xlsxLib.utils.book_append_sheet(wb, xlsxLib.utils.aoa_to_sheet(res), 'Resumen_Clientes');

    const brRows: any[][] = [
      ['Reporte de Avance de Ventas · Detalle por Sucursal', `Fecha del reporte: ${repDate}`],
      [],
      [
        'Código', 'Cliente', 'Sucursal', 'Facturado', 'Objetivo', 'Avance %', 'Falta $',
        'Refacciones Fact.', 'Refacciones Obj.', 'Refacciones %',
        'Mantenimiento Fact.', 'Mantenimiento Obj.', 'Mantenimiento %',
        'Desgaste Fact.', 'Desgaste Obj.', 'Desgaste %',
        'Lubricante Fact.', 'Lubricante Obj.', 'Lubricante %',
      ],
    ];
    g.forEach((x) => {
      x.branches.forEach((b: any) => {
        brRows.push([
          x.clientCode,
          x.clientName,
          b.branch,
          b.rTot,
          b.oTot,
          pctInt(b.rTot, b.oTot) + '%',
          Math.max(0, b.oTot - b.rTot),
          b.rRef, b.oRef, pctInt(b.rRef, b.oRef) + '%',
          b.rMan, b.oMan, pctInt(b.rMan, b.oMan) + '%',
          b.rDes, b.oDes, pctInt(b.rDes, b.oDes) + '%',
          b.rLub, b.oLub, pctInt(b.rLub, b.oLub) + '%',
        ]);
      });
    });
    xlsxLib.utils.book_append_sheet(wb, xlsxLib.utils.aoa_to_sheet(brRows), 'Detalle_Sucursales');
    await saveWorkbookXlsx(wb, `${buildDocFilename('AVA', 'GENERAL', repDate)}.xlsx`, xlsxLib);
  }
  async function exportClientVentasXlsx(gi: number) {
    const groups = (window as any)._venGroupsCache || computeVentasGroups();
    const x = groups[gi];
    if (!x) return toast('Cliente no encontrado');
    const xlsxLib = await loadXlsxLib().catch(() => null);
    if (!xlsxLib) return toast('No se pudo cargar el módulo Excel');
    const repDate = getVentasReportDate();
    const wb = xlsxLib.utils.book_new();
    const cats = [
      ['Refacciones', x.rRef, x.oRef],
      ['Mantenimiento', x.rMan, x.oMan],
      ['Desgaste', x.rDes, x.oDes],
      ['Lubricante', x.rLub, x.oLub],
    ] as [string, number, number][];
    const sheet1 = [
      ['Reporte de Avance de Ventas', `Fecha del reporte: ${repDate}`],
      ['Cliente', `${x.clientCode} - ${x.clientName}`],
      [],
      ['Categoría', 'Facturado', 'Objetivo', 'Avance %', 'Falta $'],
      ...cats.map(([n, r, o]) => [n, r, o, pctInt(r, o) + '%', Math.max(0, o - r)]),
      ['TOTAL', x.rTot, x.oTot, pctInt(x.rTot, x.oTot) + '%', Math.max(0, x.oTot - x.rTot)],
    ];
    xlsxLib.utils.book_append_sheet(wb, xlsxLib.utils.aoa_to_sheet(sheet1), 'Resumen_Categorias');
    if (x.branches.length) {
      const sheet2 = [
        ['Reporte de Avance de Ventas · Sucursales', `Fecha del reporte: ${repDate}`],
        [],
        [
          'Sucursal', 'Facturado', 'Objetivo', 'Avance %', 'Falta $',
          'Refacciones Fact.', 'Refacciones Obj.', 'Refacciones %',
          'Mantenimiento Fact.', 'Mantenimiento Obj.', 'Mantenimiento %',
          'Desgaste Fact.', 'Desgaste Obj.', 'Desgaste %',
          'Lubricante Fact.', 'Lubricante Obj.', 'Lubricante %',
        ],
        ...x.branches.map((b: any) => [
          b.branch, b.rTot, b.oTot, pctInt(b.rTot, b.oTot) + '%', Math.max(0, b.oTot - b.rTot),
          b.rRef, b.oRef, pctInt(b.rRef, b.oRef) + '%',
          b.rMan, b.oMan, pctInt(b.rMan, b.oMan) + '%',
          b.rDes, b.oDes, pctInt(b.rDes, b.oDes) + '%',
          b.rLub, b.oLub, pctInt(b.rLub, b.oLub) + '%',
        ]),
      ];
      xlsxLib.utils.book_append_sheet(wb, xlsxLib.utils.aoa_to_sheet(sheet2), 'Sucursales');
    }
    await saveWorkbookXlsx(wb, `${buildDocFilename('AVA', x.clientCode, repDate)}.xlsx`, xlsxLib);
  }
  async function exportBranchVentasXlsx(gi: number, bi: number) {
    const groups = (window as any)._venGroupsCache || computeVentasGroups();
    const x = groups[gi];
    const b = x?.branches?.[bi];
    if (!x || !b) return toast('Sucursal no encontrada');
    const xlsxLib = await loadXlsxLib().catch(() => null);
    if (!xlsxLib) return toast('No se pudo cargar el módulo Excel');
    const repDate = getVentasReportDate();
    const wb = xlsxLib.utils.book_new();
    const cats = [
      ['Refacciones', b.rRef, b.oRef],
      ['Mantenimiento', b.rMan, b.oMan],
      ['Desgaste', b.rDes, b.oDes],
      ['Lubricante', b.rLub, b.oLub],
    ] as [string, number, number][];
    const rows = [
      ['Reporte de Avance de Ventas', `Fecha del reporte: ${repDate}`],
      ['Cliente', `${x.clientCode} - ${x.clientName}`],
      ['Sucursal', b.branch],
      [],
      ['Categoría', 'Facturado', 'Objetivo', 'Avance %', 'Falta $'],
      ...cats.map(([n, r, o]) => [n, r, o, pctInt(r, o) + '%', Math.max(0, o - r)]),
      ['TOTAL SUCURSAL', b.rTot, b.oTot, pctInt(b.rTot, b.oTot) + '%', Math.max(0, b.oTot - b.rTot)],
    ];
    xlsxLib.utils.book_append_sheet(wb, xlsxLib.utils.aoa_to_sheet(rows), 'Avance_Sucursal');
    await saveWorkbookXlsx(wb, `${buildDocFilename('AVA', `${x.clientCode}_${b.branch}`, repDate)}.xlsx`, xlsxLib);
  }
  function computeDesgloseGroups() {
    const map = new Map<string, any[]>();
    State.desglose.forEach((r: any) => {
      if (State.dgCli !== 'ALL' && r.clientCode !== State.dgCli) return;
      if (State.dgState !== 'ALL' && (r.state || 'SIN ESTADO') !== State.dgState) return;
      if (!map.has(r.clientCode)) map.set(r.clientCode, []);
      map.get(r.clientCode)!.push(r);
    });
    return Array.from(map.entries())
      .map(([code, rows]) => {
        const bgp2w = rows.reduce((s, x) => s + x.bgp2w, 0);
        const bgp3w = rows.reduce((s, x) => s + x.bgp3w, 0);
        const advance = rows.reduce((s, x) => s + x.advance, 0);
        const bgo = rows.reduce((s, x) => s + x.bgo, 0);
        const total = bgp2w + bgp3w + advance + bgo;
        return {clientCode: code, clientName: rows[0].clientName, state: rows[0].state || 'SIN ESTADO', bgp2w, bgp3w, advance, bgo, total, branches: rows};
      })
      .filter((g) => State.dgCat === 'ALL' || (State.dgCat === 'BGP2W' ? g.bgp2w : State.dgCat === 'BGP3W' ? g.bgp3w : State.dgCat === 'ADVANCE' ? g.advance : g.bgo) > 0.001)
      .sort((a, b) => (State.dgDesc ? b.total - a.total : a.total - b.total));
  }
  async function exportDesgloseXlsx() {
    const xlsxLib = await loadXlsxLib().catch(() => null);
    if (!xlsxLib) return toast('No se pudo cargar el módulo Excel');
    const repDate = getVentasReportDate();
    const wb = xlsxLib.utils.book_new();
    const rows = [
      ['Reporte de Avance de Ventas · Desglose BGP / BGO', `Fecha del reporte: ${repDate}`],
      [],
      ['Código', 'Cliente', 'Estado', 'BGP 2W', 'BGP 3W', 'ADVANCE', 'BGO', 'Total'],
      ...computeDesgloseGroups().map((g) => [g.clientCode, g.clientName, g.state, g.bgp2w, g.bgp3w, g.advance, g.bgo, g.total]),
    ];
    xlsxLib.utils.book_append_sheet(wb, xlsxLib.utils.aoa_to_sheet(rows), 'Desglose_BGP_BGO');
    await saveWorkbookXlsx(wb, `${buildDocFilename('AVA', 'BGP_BGO', repDate)}.xlsx`, xlsxLib);
  }

  /* ============================================================================
     5. CLIENTES (ANÁLISIS VINCULADO A VENTAS)
  ============================================================================ */
  function renderClientes() {
    const sMap = new Map<string, any[]>();
    State.sales.forEach((s: any) => {
      if (!sMap.has(s.clientCode)) sMap.set(s.clientCode, []);
      sMap.get(s.clientCode)!.push(s);
    });
    const metrics = State.clients.map((c: any) => {
      const rows = sMap.get(c.code) || [];
      const facturado = rows.length ? rows.reduce((s, x) => s + x.rTot, 0) : c.monthlyAvg || 0;
      const objetivo = rows.length ? rows.reduce((s, x) => s + x.oTot, 0) : 0;
      return {
        client: c,
        facturado,
        objetivo,
        falta: Math.max(0, objetivo - facturado),
        pct: pctInt(facturado, objetivo),
        branches: Number(c.branchCount) || rows.length || 1,
        hasSales: rows.length > 0,
      };
    });
    const totalPort = metrics.reduce((s: number, m: any) => s + m.facturado, 0);
    const types = ['ALL', ...Array.from(new Set<string>(metrics.map((m: any) => m.client.clientType || 'SIN CLASIFICAR'))).sort()];
    if (State.cliType !== 'ALL' && !types.includes(State.cliType)) State.cliType = 'ALL';
    const states = ['ALL', ...Array.from(new Set<string>(metrics.map((m: any) => m.client.state || 'SIN ESTADO'))).sort()];
    let disp: any[] = [];
    if (State.cliMode === 'TOP') disp = metrics.filter((m: any) => m.facturado > 50000).sort((a: any, b: any) => b.facturado - a.facturado);
    else if (State.cliMode === 'TYPE') disp = metrics.filter((m: any) => State.cliType === 'ALL' || (m.client.clientType || 'SIN CLASIFICAR') === State.cliType).sort((a: any, b: any) => b.facturado - a.facturado);
    else if (State.cliMode === 'GEO') disp = metrics.filter((m: any) => State.cliState === 'ALL' || (m.client.state || 'SIN ESTADO') === State.cliState).sort((a: any, b: any) => b.facturado - a.facturado);
    else if (State.cliMode === 'LEVELS')
      disp = metrics
        .filter((m: any) => (State.cliLevel === 'ALL' ? true : State.cliLevel === 'LT5' ? m.facturado < 5000 : State.cliLevel === 'MID' ? m.facturado >= 5000 && m.facturado <= 50000 : m.facturado > 50000))
        .sort((a: any, b: any) => b.facturado - a.facturado);

    const fFact = disp.reduce((s, m) => s + m.facturado, 0);
    const sha = disp.slice(0, 40).map((m, i) => `${i + 1}. *${m.client.code} - ${m.client.name}* · ${money(m.facturado)}`).join('\n');
    const cliText = `*Análisis de Cartera · Refacciones MD*\nClientes: ${disp.length} · Total: ${money(fFact)}\n\n` + sha;
    (window as any)._cliShare = cliText;
    const cliFilterLabel =
      State.cliMode === 'TOP'
        ? 'Clientes Top (> $50,000)'
        : State.cliMode === 'TYPE'
          ? `Por Tipo: ${State.cliType === 'ALL' ? 'Todos' : State.cliType}`
          : State.cliMode === 'GEO'
            ? `Por Estado: ${State.cliState === 'ALL' ? 'Todos' : State.cliState}`
            : `Niveles de Compra: ${State.cliLevel}`;
    const dispTotObj = disp.reduce((s, m) => s + m.objetivo, 0);
    const cliReportStamp = State.meta.venReportDate ? `Corte Ventas: ${State.meta.venReportDate}` : `Fecha: ${formatDMY(todayISO())}`;
    (window as any)._cliShareDoc = {
      title: 'Análisis de Cartera de Clientes',
      subtitle: cliFilterLabel,
      badge: `${disp.length} CLIENTES`,
      reportDate: State.meta.venReportDate || undefined,
      filenameBase: buildDocFilename('CAR', 'GENERAL', State.meta.venReportDate || undefined),
      text: cliText,
      meta: [
        {label: 'Filtro Aplicado', value: cliFilterLabel},
        {label: 'Base Total', value: `${State.clients.length} clientes asignados`},
      ],
      kpis: [
        {label: 'Clientes', value: String(disp.length), tone: 'primary'},
        {label: 'Facturado', value: money(fFact), tone: 'green'},
        {label: 'Participación', value: `${pctInt(fFact, totalPort)}%`, tone: 'cyan'},
      ],
      columns: [
        {header: '#', align: 'center', widthWeight: 6},
        {header: 'Código', align: 'left', widthWeight: 13, mono: true},
        {header: 'Cliente', align: 'left', widthWeight: 32},
        {header: 'Tipo / Estado', align: 'left', widthWeight: 22},
        {header: 'Facturado', align: 'right', widthWeight: 17},
        {header: '% Cart.', align: 'right', widthWeight: 10},
      ],
      rows: disp.map((m, i) => [
        String(i + 1),
        m.client.code,
        m.client.name,
        `${m.client.clientType} · ${m.client.state}`,
        money(m.facturado),
        `${pctInt(m.facturado, totalPort)}%`,
      ]),
      totalRow: {label: `Total Cartera Filtrada (${disp.length} clientes)`, value: money(fFact)},
      excelSheets: [
        {
          name: 'Analisis_Cartera',
          rows: [
            ['Análisis de Cartera de Clientes · Refacciones MD', `Filtro: ${cliFilterLabel}`, cliReportStamp],
            [],
            ['#', 'Código', 'Cliente', 'Tipo', 'Estado', 'Municipio', 'Sucursales', 'Facturado', 'Objetivo', 'Falta $', 'Avance %', '% Cartera', 'Origen'],
            ...disp.map((m, i) => [
              i + 1,
              m.client.code,
              m.client.name,
              m.client.clientType || '',
              m.client.state || '',
              m.client.municipality || '',
              m.branches || 0,
              m.facturado,
              m.objetivo,
              m.falta,
              `${m.pct}%`,
              `${pctInt(m.facturado, totalPort)}%`,
              m.hasSales ? 'Ventas Cargadas' : 'Prom. Base',
            ]),
            ['', 'TOTAL', `${disp.length} clientes`, '', '', '', '', fFact, dispTotObj, Math.max(0, dispTotObj - fFact), `${pctInt(fFact, dispTotObj)}%`, `${pctInt(fFact, totalPort)}%`, ''],
          ],
        },
      ],
    } satisfies ShareDocPayload;

    return `
      <div class="legend-banner mod-banner-clientes"><div class="mod-banner-left">${modIconTile('clientes')}<div><b>Cartera de Clientes:</b> <span style="color:var(--muted)">${esc(State.meta.cliUpdated || 'Precargada')}</span></div></div><span class="badge b-ok">${State.clients.length} clientes</span></div>
      <div class="card green">
        <div class="sec-head"><h3 class="sec-title">Análisis de Cartera de Clientes</h3><span class="badge b-ok">${State.clients.length} clientes</span></div>
        <div class="chip-scroll">
          ${[
            ['TOP', 'Cliente Top'],
            ['TYPE', 'Por Tipo'],
            ['GEO', 'Por Estado'],
            ['LEVELS', 'Niveles Compra'],
          ]
            .map(([k, l]) => `<button class="chip ${State.cliMode === k ? 'active' : ''}" onclick="State.cliMode=State.cliMode==='${k}'?'NONE':'${k}';renderTabContent()">${l}</button>`)
            .join('')}
        </div>
        ${State.cliMode === 'TYPE' ? `<div class="chip-scroll">${types.map((t) => `<button class="chip ${State.cliType === t ? 'active' : ''}" data-type="${esc(t)}" onclick="State.cliType=this.dataset.type;renderTabContent()">${t === 'ALL' ? 'Todos' : esc(t)}</button>`).join('')}</div>` : ''}
        ${State.cliMode === 'GEO' ? `<div class="chip-scroll">${states.map((s) => `<button class="chip ${State.cliState === s ? 'active' : ''}" data-state="${esc(s)}" onclick="State.cliState=this.dataset.state;renderTabContent()">${s === 'ALL' ? 'Todos' : esc(s)}</button>`).join('')}</div>` : ''}
        ${
          State.cliMode === 'LEVELS'
            ? `<div class="chip-scroll">${[
                ['ALL', 'Todos'],
                ['LT5', '< $5,000'],
                ['MID', '$5k - $50k'],
                ['GT50', '> $50,000'],
              ]
                .map(([k, l]) => `<button class="chip ${State.cliLevel === k ? 'active' : ''}" onclick="State.cliLevel='${k}';renderTabContent()">${l}</button>`)
                .join('')}</div>`
            : ''
        }
      </div>
      ${
        State.cliMode === 'NONE'
          ? `<div class="empty-box">Selecciona un filtro de análisis arriba para consultar tu cartera vinculada con Ventas.</div>`
          : `
        <div class="kpi-row">
          <div class="kpi-box"><div class="kpi-val">${disp.length}</div><div class="kpi-lbl">Clientes</div></div>
          <div class="kpi-box" style="border-top-color:var(--green)"><div class="kpi-val" style="color:var(--green-text)">${money(fFact)}</div><div class="kpi-lbl">Facturado</div></div>
          <div class="kpi-box" style="border-top-color:var(--cyan)"><div class="kpi-val" style="color:var(--primary)">${pctInt(fFact, totalPort)}%</div><div class="kpi-lbl">Participación</div></div>
        </div>
        <button class="btn btn-green btn-sm" style="width:100%;margin-bottom:10px" onclick="shareViaSystemMenu(window._cliShare,'Análisis de Cartera',window._cliShareDoc)">📤 Compartir Análisis</button>
        ${disp
          .map(
            (m, i) => `<div class="card ${m.facturado > 50000 ? 'green' : m.facturado >= 5000 ? 'cyan' : 'amber'}">
          <div style="display:flex;justify-content:space-between;gap:8px">
            <div><b class="mono" style="color:var(--primary)">#${i + 1} · ${esc(m.client.code)}</b> <span class="badge b-info">${pctInt(m.facturado, totalPort)}% cartera</span> <span class="badge b-neutral">${m.branches} ${m.branches === 1 ? 'suc.' : 'suc.'}</span><div style="font-weight:700;margin-top:3px">${esc(m.client.name)}</div><div style="font-size:12px;color:var(--muted)">${esc(m.client.clientType)} · ${esc(m.client.state)}${m.client.municipality && m.client.municipality !== 'SIN MUNICIPIO' ? ` (${esc(m.client.municipality)})` : ''}</div></div>
            <div style="text-align:right"><div style="font-size:10px;font-weight:700;color:var(--muted)">${m.hasSales ? 'FACTURADO' : 'PROM. BASE'}</div><div class="head-font" style="font-weight:800;font-size:18px;color:var(--primary)">${money(m.facturado)}</div></div>
          </div>
        </div>`,
          )
          .join('')}`
      }`;
  }

  /* ============================================================================
     6. CARGAS (Cartera Asignada, Excel Upload, Depurar con PIN)
  ============================================================================ */
  function renderCargas() {
    const bulk = [...State.clients].sort((a, b) => a.code.localeCompare(b.code)).map((c) => `${c.code} ${c.name}`).join('\n');
    return `
      <div class="legend-banner mod-banner-cargas"><div class="mod-banner-left">${modIconTile('cargas')}<div><b>Centro de Cargas y Cartera:</b> <span style="color:var(--muted)">${State.meta.driveLastSync ? `Última sinc.: ${esc(State.meta.driveLastSync)}` : 'Procesamiento local y Drive'}</span></div></div><span class="badge b-warn">Cargas</span></div>
      <div class="split-50">
      <div class="card green">
        <div class="sec-head"><h3 class="sec-title">Cartera Asignada (Filtro Único)</h3><span class="badge b-ok">${State.clients.length} clientes</span></div>
        <div style="font-size:12px;color:var(--muted);margin-bottom:8px">Última actualización: ${esc(State.meta.cliUpdated || 'Precargada')} · Último agregado: ${esc(State.meta.cliLastAdded || '—')}</div>
        <div class="subcard" style="border-color:var(--cyan);margin-bottom:10px">
          <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:6px">
            <div style="font-size:12px"><b>Asesor vinculado:</b> <span class="mono" style="color:var(--primary);font-weight:800">${esc(formatActiveAdvisorLabel())}</span></div>
            <span class="badge b-neutral">Solo manual</span>
          </div>
          <button type="button" class="btn btn-green btn-sm" style="width:100%" onclick="syncClientsFromDriveAvance()" ${isClientsSyncing ? 'disabled' : ''}>
            ${isClientsSyncing ? '⏳ Actualizando cartera desde Avance...' : '🔄 Actualizar Cartera desde Avance (Drive)'}
          </button>
          <div style="font-size:11px;color:var(--muted);margin-top:5px">Toma código, nombre, sucursales, categoría y estado asignados a tu asesor y te muestra un resumen de cambios.</div>
        </div>
        <div class="grid-2" style="margin-bottom:8px">
          <input id="qCliCode" class="inp" placeholder="Código (Ej. C001170)" />
          <input id="qCliName" class="inp" placeholder="Nombre completo" />
        </div>
        <button class="btn btn-pri btn-sm" style="width:100%;margin-bottom:10px" onclick="appendQuickClient()">+ Anexar Cliente</button>
        <label class="field-lbl">Listado completo (se ordena ascendente al guardar)</label>
        <textarea id="bulkCliArea" class="txa mono" style="min-height:130px;margin-bottom:8px">${esc(bulk)}</textarea>
        <div class="grid-2">
          <button class="btn btn-pri btn-sm" onclick="saveBulkClients()">💾 Guardar y Ordenar</button>
          <button class="btn btn-danger btn-sm" onclick="openClearClientsPinModal()">🧹 Limpiar</button>
        </div>
      </div>

      <div>
        <div class="card amber">
          <div class="sec-head">
            <h3 class="sec-title">Centro de Carga de Reportes</h3>
            <button class="btn btn-danger btn-sm" onclick="openPurgePinModal()">🔒 Depurar</button>
          </div>
          <p style="font-size:12px;color:var(--muted);margin:0 0 10px 0">Procesamiento 100% local en tu navegador con SheetJS o sincronización desde Drive.</p>
          <div class="subcard" style="border-color:var(--cyan);margin-bottom:10px">
            <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:3px">
              <div style="font-weight:800;font-size:13px">☁️ Sincronización · Google Drive</div>
              <span class="badge b-info">Auto L–V · 9:00 a.m.</span>
            </div>
            <div style="font-size:11.5px;color:var(--muted);margin-bottom:8px">
              ${State.meta.driveLastSync ? `Última sinc.: ${esc(State.meta.driveLastSync)}` : 'Sin sincronizaciones aún.'}
              ${State.meta.autoSync9amStamp ? ` · Auto 9 a.m.: ${esc(State.meta.autoSync9amStamp)}` : ' · Se sincroniza automáticamente de lunes a viernes a partir de las 9:00 a.m.'}
            </div>
            <button class="btn btn-pri btn-sm" style="width:100%" onclick="syncFromDrive(false)" ${isDriveSyncing ? 'disabled' : ''}>
              ${isDriveSyncing ? '⏳ Sincronizando desde Drive...' : '☁️ Sincronizar ahora desde Drive'}
            </button>
          </div>
          ${(() => {
            const driveMods = getDriveModDates();
            return [
              ['1. Catálogo de Existencias (.xlsx)', 'ex', State.meta.exHub],
              ['2. Reporte Por Cobrar (.xlsx)', 'cob', State.meta.cobHub],
              ['3. Reporte de Envíos (.xlsx)', 'env', State.meta.envHub],
              ['4. Avance Diario (.xlsx)', 'ven', State.meta.venHub],
              ['5. Corte de Finanzas (.xlsx)', 'fin', State.meta.finHub],
            ]
              .map(([title, key, st]) => {
                const dMod = driveMods[key];
                const dLine = dMod ? `<div style="font-size:11px;color:var(--primary);font-weight:600;margin-top:2px">Drive mod.: ${esc(formatDriveStamp(dMod))}</div>` : '';
                return `<div class="subcard" style="display:flex;justify-content:space-between;align-items:center;gap:8px">
            <div style="min-width:0"><div style="font-weight:700;font-size:13.5px">${title}</div><div style="font-size:11.5px;color:var(--muted);overflow:hidden;text-overflow:ellipsis">${esc(st || 'Sin carga')}</div>${dLine}</div>
            <label class="btn btn-pri btn-sm" style="flex-shrink:0;cursor:pointer">📂 Subir<input type="file" accept=".xlsx,.xls,.csv" class="hidden" onchange="handleExcelUpload('${key}',this.files[0]);this.value=''"/></label>
          </div>`;
              })
              .join('');
          })()}
        </div>
      </div>
    </div>`;
  }

  function appendQuickClient() {
    const code = normalizeClientCode((document.getElementById('qCliCode') as HTMLInputElement).value);
    const name = (document.getElementById('qCliName') as HTMLInputElement).value.trim().toUpperCase();
    if (!code) return toast('Ingresa un código o número de cliente');
    if (State.clients.some((c: any) => c.code === code)) return toast(`El cliente ${code} ya existe`);
    const salesCat = State.sales.find((r: any) => String(r.clientCode || '').toUpperCase() === code && r.clientType)?.clientType;
    State.clients.push({code, name: name || `CLIENTE ${code}`, clientType: salesCat || 'SIN CLASIFICAR', state: 'SIN ESTADO', municipality: 'SIN MUNICIPIO', monthlyAvg: 0});
    State.clients.sort((a: any, b: any) => a.code.localeCompare(b.code));
    State.meta.cliLastAdded = `${code} ${name || ''}`;
    State.meta.cliUpdated = `${nowStamp()} (${State.clients.length} clientes)`;
    saveKey(LS_KEYS.CLIENTS, State.clients);
    saveKey(LS_KEYS.META, State.meta);
    updateTopBar();
    syncAndroidWidget();
    renderTabContent();
    toast(`Cliente agregado: ${code}`);
  }
  function saveBulkClients() {
    const raw = (document.getElementById('bulkCliArea') as HTMLTextAreaElement).value;
    const defMap = new Map(DEFAULT_CLIENTS.map((c) => [c.code, c]));
    const curMap = new Map(State.clients.map((c: any) => [String(c.code || '').toUpperCase(), c]));
    const salesCatMap = new Map<string, string>();
    State.sales.forEach((r: any) => {
      const cCode = String(r.clientCode || '').toUpperCase();
      const cat = String(r.clientType || '').trim().toUpperCase();
      if (cCode && cat && !salesCatMap.has(cCode)) salesCatMap.set(cCode, cat);
    });
    const map = new Map<string, any>();
    raw.split(/\r?\n/).forEach((l) => {
      const t = l.trim();
      if (!t) return;
      const m = t.match(/^([A-Za-z0-9]+)\s*(.*)$/);
      if (!m) return;
      const code = normalizeClientCode(m[1]);
      const prev: any = curMap.get(code) || defMap.get(code) || {};
      const resolvedType =
        (prev.clientType && prev.clientType !== 'SIN CLASIFICAR' ? prev.clientType : '') ||
        salesCatMap.get(code) ||
        prev.clientType ||
        'SIN CLASIFICAR';
      map.set(code, {
        code,
        name: (m[2].trim() || prev.name || `CLIENTE ${code}`).toUpperCase(),
        clientType: resolvedType,
        state: prev.state || 'SIN ESTADO',
        municipality: prev.municipality || 'SIN MUNICIPIO',
        monthlyAvg: prev.monthlyAvg || 0,
        ...(prev.branchCount ? {branchCount: Number(prev.branchCount)} : {}),
      });
    });
    State.clients = Array.from(map.values()).sort((a, b) => a.code.localeCompare(b.code));
    State.meta.cliUpdated = `${nowStamp()} (${State.clients.length} clientes)`;
    saveKey(LS_KEYS.CLIENTS, State.clients);
    saveKey(LS_KEYS.META, State.meta);
    updateTopBar();
    syncAndroidWidget();
    renderTabContent();
    toast(`Cartera guardada: ${State.clients.length} clientes`);
  }
  function openClearClientsPinModal() {
    openModal(`
      <div class="sec-head"><h3 class="sec-title">🔒 Autorizar limpieza de clientes con PIN</h3><button class="btn btn-sec btn-sm" onclick="closeModal()">✕</button></div>
      <p style="font-size:12.5px;color:var(--muted);margin:0 0 10px 0">
        Esta acción dejará en limpio todos los datos de tu cartera de clientes (0 clientes). Ingresa tu PIN de usuario para confirmar.
      </p>
      <label class="field-lbl">PIN de usuario o Administrador</label>
      <input id="clearCliPinInput" class="inp" type="password" inputmode="numeric" maxlength="8" placeholder="••••" style="margin-bottom:8px" onkeydown="if(event.key==='Enter') verifyPinAndClearClients()" />
      <div id="clearCliPinErr" style="font-size:12px;color:var(--red-text);font-weight:700;margin-bottom:10px"></div>
      <div class="grid-2">
        <button class="btn btn-sec" onclick="closeModal()">Cancelar</button>
        <button class="btn btn-danger" onclick="verifyPinAndClearClients()">🧹 Confirmar Limpieza</button>
      </div>`);
    setTimeout(() => document.getElementById('clearCliPinInput')?.focus(), 80);
  }
  async function verifyPinAndClearClients() {
    const pin = ((document.getElementById('clearCliPinInput') as HTMLInputElement)?.value || '').trim();
    const errEl = document.getElementById('clearCliPinErr');
    if (!pin) {
      if (errEl) errEl.textContent = 'Ingresa tu PIN para autorizar la limpieza';
      return;
    }
    const ok = pin === ADMIN_MASTER_PIN || (State.auth.pinHash && (await verifyPinSecure(pin, State.auth.pinHash)));
    if (!ok) {
      if (errEl) errEl.textContent = 'PIN incorrecto. No se limpió la cartera.';
      return;
    }
    State.clients = [];
    State.exSingleCli = '';
    State.exBatchCli = '';
    State.mailFilterCli = '';
    State.cobRes = null;
    State.cobSelectedKeys.clear();
    State.mailSelectedKeys.clear();
    State.mailRes = null;
    State.envApplied = false;
    State.envGroups = [];
    State.meta.cliUpdated = `Cartera limpia (${nowStamp()})`;
    State.meta.cliLastAdded = '—';
    saveKey(LS_KEYS.CLIENTS, State.clients);
    saveKey(LS_KEYS.META, State.meta);
    closeModal();
    updateTopBar();
    syncAndroidWidget();
    renderTabContent();
    toast('Cartera de clientes limpiada por completo');
  }

  // ---------- Depurar Protegido con PIN ----------
  function openPurgePinModal() {
    openModal(`
      <div class="sec-head"><h3 class="sec-title">🔒 Autorizar depuración con PIN</h3><button class="btn btn-sec btn-sm" onclick="closeModal()">✕</button></div>
      <p style="font-size:12.5px;color:var(--muted);margin:0 0 10px 0">
        Esta acción limpiará toda la información cargada de Existencias, Cobranza, Envíos y Ventas. Tu cartera de clientes permanecerá intacta.
      </p>
      <label class="field-lbl">PIN de usuario o Administrador</label>
      <input id="purgePinInput" class="inp" type="password" inputmode="numeric" maxlength="8" placeholder="••••" style="margin-bottom:8px" onkeydown="if(event.key==='Enter') verifyPinAndPurge()" />
      <div id="purgePinErr" style="font-size:12px;color:var(--red-text);font-weight:700;margin-bottom:10px"></div>
      <div class="grid-2">
        <button class="btn btn-sec" onclick="closeModal()">Cancelar</button>
        <button class="btn btn-danger" onclick="verifyPinAndPurge()">Depurar</button>
      </div>`);
    setTimeout(() => document.getElementById('purgePinInput')?.focus(), 80);
  }
  async function verifyPinAndPurge() {
    const pin = ((document.getElementById('purgePinInput') as HTMLInputElement)?.value || '').trim();
    const errEl = document.getElementById('purgePinErr');
    if (!pin) {
      if (errEl) errEl.textContent = 'Ingresa tu PIN para autorizar la depuración';
      return;
    }
    const ok = pin === ADMIN_MASTER_PIN || (State.auth.pinHash && (await verifyPinSecure(pin, State.auth.pinHash)));
    if (!ok) {
      if (errEl) errEl.textContent = 'PIN incorrecto. No se depuraron los datos.';
      return;
    }
    State.inventory = [];
    State.receivables = [];
    State.shipments = [];
    State.sales = [];
    State.desglose = [];
    State.finanzas = [];
    State.batchRes = null;
    State.exSingleList = [];
    State.cobRes = null;
    State.cobExtraSheets = [];
    State.cobSelectedKeys.clear();
    State.mailRes = null;
    State.envApplied = false;
    State.envGroups = [];
    State.pubCart.clear();
    State.meta.exMeta = 'Sin catálogo cargado';
    State.meta.exActStamp = '';
    State.meta.exHub = 'Depurado (0 códigos)';
    State.meta.cobMeta = 'Sin datos de cobranza';
    State.meta.cobHub = 'Depurado (0 documentos)';
    State.meta.envMeta = 'Sin datos de envíos';
    State.meta.envHub = 'Depurado (0 guías)';
    State.meta.venMeta = 'Sin datos de ventas';
    State.meta.venHub = 'Depurado (0 sucursales)';
    State.meta.venPeriodLabel = 'Sin carga';
    State.meta.venReportDate = '';
    State.meta.finMeta = 'Sin corte de finanzas';
    State.meta.finHub = 'Depurado (0 registros)';
    State.meta.driveLastSync = '';
    State.meta.autoSync9amDate = '';
    State.meta.autoSync9amStamp = '';
    State.meta.autoSync9amCount = 0;
    State.meta.autoSync9amPendingNotice = false;
    [LS_KEYS.INVENTORY, LS_KEYS.RECEIVABLES, LS_KEYS.SHIPMENTS, LS_KEYS.SALES, LS_KEYS.DESGLOSE, LS_KEYS.FINANZAS].forEach((k) => saveKey(k, []));
    try {
      localStorage.removeItem(LS_KEYS.DRIVE_MODS);
    } catch {}
    saveKey(LS_KEYS.META, State.meta);
    closeModal();
    syncAndroidWidget();
    renderTabContent();
    toast('Toda la información cargada fue depurada');
  }

  // ---------- Procesamiento de Excel / CSV con SheetJS ----------
  async function handleExcelUpload(target: string, file: File | undefined, opts?: {quiet?: boolean}): Promise<boolean> {
    if (!file) return false;
    const xlsxLib = await loadXlsxLib().catch(() => null);
    if (!xlsxLib) {
      if (!opts?.quiet) toast('No se pudo cargar el módulo Excel local');
      return false;
    }
    try {
      const buf = await file.arrayBuffer();
      const wb = xlsxLib.read(buf, {type: 'array'});
      const cMap = new Map<string, string>(State.clients.map((c: any) => [c.code.toUpperCase(), c.name]));
      const stamp = nowStamp();

      if (target === 'ex') {
        const ws = wb.Sheets[wb.SheetNames[0]];
        const objs = xlsxLib.utils.sheet_to_json(ws, {defval: ''});
        const rows = objs
          .map((r: any) => {
            const code = String(r['Número de artículo'] || r['Numero de articulo'] || r['Codigo'] || r['CODIGO'] || Object.values(r)[0] || '').trim().toUpperCase();
            const description = String(r['Descripción del artículo'] || r['Descripcion del articulo'] || r['Descripcion'] || Object.values(r)[1] || '').trim();
            const available = Math.trunc(numVal(r['Disponible'] ?? Object.values(r)[2]));
            const listPrice = numVal(r['Precio de lista'] ?? Object.values(r)[3]);
            return code && code !== 'NÚMERO DE ARTÍCULO' ? {code, description, available, listPrice} : null;
          })
          .filter(Boolean);
        State.inventory = rows;
        State.meta.exMeta = `${file.name} · ${rows.length} cód. · Act. ${stamp}`;
        State.meta.exActStamp = stamp;
        State.meta.exHub = `Cargado · ${file.name} (${rows.length} cód.)`;
        saveKey(LS_KEYS.INVENTORY, rows);
        saveKey(LS_KEYS.META, State.meta);
        if (!opts?.quiet) toast(`Existencias actualizadas: ${rows.length} artículos`);
      } else if (target === 'cob') {
        const sName = wb.SheetNames.find((n: string) => norm(n).includes('partidas')) || wb.SheetNames.find((n: string) => norm(n).includes('documentos')) || wb.SheetNames[0];
        const objs = xlsxLib.utils.sheet_to_json(wb.Sheets[sName], {defval: ''});
        const extraCols = DEFAULT_EXTRA_COLS;
        const rows: any[] = [];
        for (const r of objs) {
          const doc = String(r['Nº documento'] || r['N° documento'] || r['No documento'] || r['Documento'] || '').trim();
          if (!doc || /^(subtotal|total general)/i.test(doc)) continue;
          const cli = String(r['Código de cliente'] || r['Codigo de cliente'] || '').trim().toUpperCase();
          if (!cli) continue;
          const fec = excelDateToISO(r['Fecha de documento'] || r['Fecha de contabilización'] || r['Fecha de contabilizacion']);
          rows.push({
            serie: String(r['Series de documentos'] || r['Serie'] || '').trim().toUpperCase(),
            docNumber: doc,
            clientCode: cli,
            clientName: String(r['Nombre del cliente'] || r['Nombre'] || '').trim(),
            amount: numVal(r['Importe']),
            docDate: fec,
            dueDate: formatDMY(r['Fecha de vencimiento'] || fec),
            reference: String(r['Número de referencia de deudor'] || r['Referencia'] || r['Deudor'] || '').trim(),
            docClass: String(r['Clase de documento'] || 'Entregas').trim(),
            advisor: cMap.has(cli) ? 'Alberto Macal' : String(r['ASESOR'] || r['Asesor'] || '').trim(),
            proforma: String(r['PROFORMA'] || r['Proforma'] || '').trim(),
            extraCols: extractExtraCols(r, extraCols),
          });
        }
        State.receivables = rows;
        State.cobRes = null;
        State.cobSelectedKeys.clear();
        State.meta.cobMeta = `${file.name} · ${rows.length} docs · Act. ${stamp}`;
        State.meta.cobHub = `Cargado · ${file.name} (${rows.length} docs)`;
        saveKey(LS_KEYS.RECEIVABLES, rows);
        saveKey(LS_KEYS.META, State.meta);
        reconcileAsesorLedger(true);
        if (!opts?.quiet) toast(`Cobranza actualizada: ${rows.length} documentos`);
      } else if (target === 'env') {
        const rows: any[] = [];
        const extraCols = DEFAULT_EXTRA_COLS;
        const pickField = (obj: any, candidates: string[]) => {
          for (const k of candidates) {
            if (obj[k] !== undefined && String(obj[k]).trim() !== '') return String(obj[k]).trim();
          }
          const wantNorm = candidates.map((c) => norm(c));
          for (const key of Object.keys(obj || {})) {
            if (wantNorm.includes(norm(key)) && String(obj[key]).trim() !== '') return String(obj[key]).trim();
          }
          return '';
        };
        if (wb.Sheets['ESTRELLA']) {
          xlsxLib.utils.sheet_to_json(wb.Sheets['ESTRELLA'], {range: 1, defval: ''}).forEach((r: any) => {
            const cli = pickField(r, ['CODIGO DE CLIENTE ', 'CODIGO DE CLIENTE', 'Código de cliente', 'Codigo de cliente', 'ID CLIENTE']).toUpperCase();
            const guide = pickField(r, ['Guía', 'Guia', 'GUIA']);
            const recipient = pickField(r, ['Destinatario', 'DESTINATARIO']);
            const destReason = pickField(r, ['Razón social destino', 'Razon social destino', 'RAZON SOCIAL DESTINO', 'Razón Social Destino']);
            if (cMap.has(cli) && guide) {
              const ref2 = pickField(r, ['Referencia 2', 'REFERENCIA 2']);
              const ext = extractExtraCols(r, extraCols);
              const item: any = {
                carrier: 'ESTRELLA',
                guide,
                tracking: guide,
                shipDate: excelDateToISO(r['F. Documentación'] || r['F. Documentacion']),
                clientCode: cli,
                clientName: cMap.get(cli),
                deliveryRef: ref2,
                reference: `${r['Referencia 1'] || ''} ${ref2}`.trim(),
                status: String(r['Estatus'] || 'PENDIENTE'),
                boxes: String(r['Número de cajas'] || r['Cajas'] || '1'),
                recipient,
                destReason,
              };
              if (ext && Object.keys(ext).length) item.extraCols = ext;
              rows.push(item);
            }
          });
        }
        if (wb.Sheets['ETAFETA']) {
          const m = xlsxLib.utils.sheet_to_json(wb.Sheets['ETAFETA'], {header: 1, defval: ''});
          let estRefCol = 4;
          let destReasonCol = -1;
          for (let hi = 0; hi < m.length; hi++) {
            const hr = Array.isArray(m[hi]) ? m[hi].map((h: any) => norm(h)) : [];
            const refIdxFound = hr.findIndex((h: string) => h.includes('referencia') && (h.includes('item') || h.includes('ítem')));
            if (refIdxFound >= 0) {
              estRefCol = refIdxFound;
              destReasonCol = hr.findIndex((h: string) => h.includes('razon social') && h.includes('dest'));
              break;
            }
            if (destReasonCol < 0) {
              const dFound = hr.findIndex((h: string) => h.includes('razon social') && h.includes('dest'));
              if (dFound >= 0) destReasonCol = dFound;
            }
          }
          for (let i = 1; i < m.length; i++) {
            const r = m[i];
            const col33 = String(r[33] || '').trim().toUpperCase();
            const col9 = String(r[9] || '').trim().toUpperCase();
            const is26 = /^C\d+/.test(col33);
            const cli = is26 ? col33 : /^C\d+/.test(col9) ? col9 : '';
            const guide = String(r[2] || '').trim();
            const recipient = String(is26 ? r[9] : r[4] || '').trim();
            const destReason = destReasonCol >= 0 ? String(r[destReasonCol] || '').trim() : '';
            const delivRef = is26 ? String(r[estRefCol] || r[4] || '').trim() : String(r[5] || '').trim();
            if (cMap.has(cli) && guide) {
              rows.push({
                carrier: 'ESTAFETA',
                guide,
                tracking: is26 ? String(r[3] || guide) : guide,
                shipDate: excelDateToISO(is26 ? r[31] : r[3]),
                clientCode: cli,
                clientName: cMap.get(cli),
                deliveryRef: delivRef,
                reference: delivRef,
                status: 'DOCUMENTADO',
                boxes: '1',
                recipient,
                destReason,
              });
            }
          }
        }
        if (wb.Sheets['PAQUETE EXPRESS']) {
          xlsxLib.utils.sheet_to_json(wb.Sheets['PAQUETE EXPRESS'], {defval: ''}).forEach((r: any) => {
            const cli = pickField(r, ['ID CLIENTE', 'CODIGO DE CLIENTE', 'Código de cliente', 'Codigo de cliente']).toUpperCase();
            const guide = pickField(r, ['Guía', 'Guia', 'GUIA']);
            const recipient = pickField(r, ['Cliente destino', 'Destinatario', 'DESTINATARIO']);
            const destReason = pickField(r, ['Razón social destino', 'Razon social destino', 'RAZON SOCIAL DESTINO', 'Razón Social Destino']);
            const peRef = pickField(r, ['Referencia', 'REFERENCIA']);
            if (cMap.has(cli) && guide) {
              const ext = extractExtraCols(r, extraCols);
              const item: any = {
                carrier: 'PAQUETE EXPRESS',
                guide,
                tracking: String(r['Rastreo'] || guide),
                shipDate: excelDateToISO(r['Fecha emisión'] || r['Fecha emision']),
                clientCode: cli,
                clientName: cMap.get(cli),
                deliveryRef: peRef,
                reference: peRef,
                status: String(r['Entregada'] || 'EN RUTA'),
                boxes: String(r['Número de cajas'] || ''),
                recipient,
                destReason,
              };
              if (ext && Object.keys(ext).length) item.extraCols = ext;
              rows.push(item);
            }
          });
        }
        State.shipments = rows;
        State.envApplied = false;
        State.meta.envMeta = `${file.name} · ${rows.length} guías · Act. ${stamp}`;
        State.meta.envHub = `Cargado · ${file.name} (${rows.length} guías)`;
        saveKey(LS_KEYS.SHIPMENTS, rows);
        saveKey(LS_KEYS.META, State.meta);
        reconcileAsesorLedger(true);
        if (!opts?.quiet) toast(`Cargadas ${rows.length} guías de tus clientes`);
      } else if (target === 'ven') {
        const depName = wb.SheetNames.find((n: string) => norm(n).includes('dep')) || wb.SheetNames[0];
        const matrix = xlsxLib.utils.sheet_to_json(wb.Sheets[depName], {header: 1, defval: ''});
        let hIdx = matrix.findIndex((r: any[]) => r.some((c) => String(c).trim().toUpperCase() === 'CLIENT_#'));
        if (hIdx === -1) hIdx = Math.min(2, Math.max(0, matrix.length - 1));
        const hdr = matrix[hIdx] || [];
        let totIdx = hdr.findIndex((c: any) => String(c).trim().toUpperCase() === 'TOTAL FACT');
        if (totIdx === -1) totIdx = 23;
        let catIdx = hdr.findIndex((c: any) => ['categoria', 'categoria cliente', 'categoria de cliente', 'tipo cliente', 'tipo de cliente'].includes(norm(c)));
        if (catIdx === -1) {
          catIdx = hdr.findIndex((c: any) => {
            const h = norm(c);
            return h.includes('categoria') && !h.includes('producto') && !h.includes('articulo') && !h.includes('linea');
          });
        }
        const cliObjMap = new Map<string, any>(State.clients.map((c: any) => [String(c.code || '').toUpperCase(), c]));
        const cliCategoryMap = new Map<string, string>();
        const rows: any[] = [];
        for (let i = hIdx + 1; i < matrix.length; i++) {
          const r = matrix[i];
          const cli = String(r[0] || '').trim().toUpperCase();
          if (!cli || !cMap.has(cli)) continue;
          const rawCat = catIdx >= 0 ? String(r[catIdx] || '').trim().replace(/\s+/g, ' ').toUpperCase() : '';
          if (rawCat && rawCat !== '-' && !cliCategoryMap.has(cli)) {
            cliCategoryMap.set(cli, rawCat);
          }
          rows.push({
            clientCode: cli,
            clientName: cMap.get(cli) || String(r[1] || ''),
            clientType: rawCat && rawCat !== '-' ? rawCat : cliObjMap.get(cli)?.clientType || '',
            branch: String(r[2] || 'PRINCIPAL').trim() || 'PRINCIPAL',
            oRef: numVal(r[9]),
            oMan: numVal(r[10]),
            oDes: numVal(r[11]),
            oLub: numVal(r[12]),
            oTot: numVal(r[13]),
            rRef: numVal(r[15]),
            rMan: numVal(r[17]),
            rDes: numVal(r[19]),
            rLub: numVal(r[21]),
            rTot: numVal(r[totIdx]),
            pIng: numVal(r[25]),
            pPrep: numVal(r[26]),
            pNoPag: numVal(r[27]),
            extraCols: {},
          });
        }
        let clientsCatUpdated = false;
        if (cliCategoryMap.size) {
          State.clients.forEach((c: any) => {
            const cat = cliCategoryMap.get(String(c.code || '').toUpperCase());
            if (cat && c.clientType !== cat) {
              c.clientType = cat;
              clientsCatUpdated = true;
            }
          });
          if (clientsCatUpdated) {
            saveKey(LS_KEYS.CLIENTS, State.clients);
          }
        }
        const reportDate = extractVentasReportDate(wb, depName, hIdx, file.name, xlsxLib);
        State.sales = rows;
        State.desglose = buildDesgloseFallback(rows, State.clients);
        State.meta.venReportDate = reportDate;
        State.meta.venMeta = `${file.name} · ${rows.length} suc. · Reporte ${reportDate}`;
        State.meta.venHub = `Cargado · ${file.name} (${rows.length} suc. · ${reportDate})`;
        State.meta.venPeriodLabel = `Reporte: ${reportDate}`;
        saveKey(LS_KEYS.SALES, rows);
        saveKey(LS_KEYS.DESGLOSE, State.desglose);
        saveKey(LS_KEYS.META, State.meta);
        if (!opts?.quiet) toast(`Avance actualizado (${reportDate}): ${rows.length} sucursales`);
      } else if (target === 'fin') {
        const sheetName =
          wb.SheetNames.find((n: string) => /finanz|corte|pago|confir|banco|acred/i.test(norm(n))) ||
          wb.SheetNames[0];
        const matrix = xlsxLib.utils.sheet_to_json(wb.Sheets[sheetName], {header: 1, defval: ''});
        const normHdr = (v: any) =>
          norm(String(v ?? '').replace(/\u00a0/g, ' '))
            .replace(/\s+/g, ' ')
            .trim();
        let hIdx = 0;
        let bestScore = -1;
        for (let i = 0; i < Math.min(12, matrix.length); i++) {
          const row = Array.isArray(matrix[i]) ? matrix[i] : [];
          const score = row.reduce((acc: number, cell: any) => {
            const h = normHdr(cell);
            if (!h) return acc;
            if (/(entrega|documento|doc|folio|factura|cliente|codigo|importe|monto|total|pago|estatus|status|confirm|fecha|referencia|ref|deposito)/.test(h)) {
              return acc + 1;
            }
            return acc;
          }, 0);
          if (score > bestScore) {
            bestScore = score;
            hIdx = i;
          }
        }
        const hdr = (matrix[hIdx] || []).map((c: any) => normHdr(c));
        const findCol = (reList: RegExp[], excludeRe?: RegExp) => {
          for (const re of reList) {
            const idx = hdr.findIndex((h: string) => h && re.test(h) && (!excludeRe || !excludeRe.test(h)));
            if (idx >= 0) return idx;
          }
          return -1;
        };
        const notAmountOrDate = /(monto|importe|total|abono|fecha|tipo|estatus|status|observ)/;
        const docIdx = findCol(
          [/^entrega$/, /^(no\.?\s*doc|num\.?\s*doc|n[°º]?\s*doc|documento)$/, /^folio$/, /\bentrega\b/, /\bdocumento\b/, /\bfolio\b/, /^factura$/],
          notAmountOrDate,
        );
        const facturaIdx = findCol([/^factura$/, /\bfactura\b/], /(tipo|monto|importe|total|fecha)/);
        const cliCodeIdx = findCol([/(codigo|cod\.?|clave|id\s*cliente|client_?#)/]);
        const cliNameIdx = findCol([/^cliente$/, /(nombre|razon\s*social|client_?name)/, /\bcliente\b/]);
        const amtIdx = findCol([/(monto\s*de\s*la\s*entrega|monto|importe|abono)/, /\btotal\b/, /pagado/, /^pago$/]);
        const dateIdx = findCol([/(fecha\s*deposito|fecha\s*pago|fecha\s*corte|fecha\s*acred)/, /\bfecha\b/]);
        const refIdx = findCol([/(referencia|autorizacion|rastreo|spei|clave\s*rastreo|folio\s*banco|\bref\b)/, /^pagos?$/]);
        const typeIdx = findCol([/(tipo\s*de\s*factura|tipo\s*factura|\btipo\b)/]);
        const statusIdx = findCol([/(estatus|status|estado\s*pago|confirm|validac|acredit)/]);
        const obsIdx = findCol([/(observacion|notas?|comentario)/]);

        const rows: any[] = [];
        let lastClientCode = '';
        let lastClientName = '';
        let lastType = '';
        let lastDate = '';
        for (let i = hIdx + 1; i < matrix.length; i++) {
          const r = matrix[i];
          if (!Array.isArray(r) || r.every((v) => String(v ?? '').trim() === '')) continue;
          const rawDoc = docIdx >= 0 ? String(r[docIdx] ?? '').trim() : '';
          const rawFactura = facturaIdx >= 0 && facturaIdx !== docIdx ? String(r[facturaIdx] ?? '').trim() : '';
          const docNumber = rawDoc || rawFactura;
          const rawCode = cliCodeIdx >= 0 ? String(r[cliCodeIdx] ?? '').trim().toUpperCase() : '';
          const rawName = cliNameIdx >= 0 ? String(r[cliNameIdx] ?? '').trim() : '';
          const hasGroupHeader = Boolean(rawCode || rawName);
          const codeMatch = (rawCode || rawName).match(/\bC\d+\b/i);
          const rowClientCode = codeMatch ? codeMatch[0].toUpperCase() : rawCode;
          const rowClientName = rawName;
          const rowType = typeIdx >= 0 ? String(r[typeIdx] ?? '').trim().toUpperCase() : '';
          const rowDate = dateIdx >= 0 && String(r[dateIdx] ?? '').trim() !== '' ? excelDateToISO(r[dateIdx]) : '';
          const amount = amtIdx >= 0 ? numVal(r[amtIdx]) : 0;
          const rawRef = refIdx >= 0 ? String(r[refIdx] ?? '').trim() : '';
          const rawObs = obsIdx >= 0 ? String(r[obsIdx] ?? '').trim() : '';
          const rawStatus = statusIdx >= 0 ? String(r[statusIdx] ?? '').trim().toUpperCase() : '';

          if (!docNumber && !rawRef && !amount) continue;

          if (hasGroupHeader) {
            lastClientCode = rowClientCode;
            lastClientName = rowClientName;
            lastType = rowType;
            lastDate = rowDate;
          } else {
            if (rowType) lastType = rowType;
            if (rowDate) lastDate = rowDate;
          }

          const clientCode = hasGroupHeader ? rowClientCode : lastClientCode;
          const clientName = hasGroupHeader ? rowClientName : lastClientName;
          const invoiceType = rowType || lastType;
          const date = hasGroupHeader ? rowDate : rowDate || lastDate;
          const reference = rawRef || (rawFactura && rawFactura !== docNumber ? `Fac ${rawFactura}` : '');

          rows.push({
            docNumber,
            factura: rawFactura,
            clientCode,
            clientName,
            invoiceType,
            amount,
            date,
            reference,
            notes: rawObs,
            status: rawStatus || 'CONFIRMADO',
          });
        }

        // Cruzar confirmaciones con el Concentrado de Envíos por Outlook
        const normDocKey = (v: any) => String(v ?? '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
        const confirmedByDoc = new Map<string, any>();
        rows.forEach((fr) => {
          const st = norm(fr.status);
          const isRejected = /(rechaz|cancel|pendient|sin\s*confirm|no\s*acred|devuelt)/.test(st);
          if (isRejected) return;
          const dk = normDocKey(fr.docNumber);
          if (dk) confirmedByDoc.set(dk, fr);
          const fk = normDocKey(fr.factura);
          if (fk && fk !== dk) confirmedByDoc.set(fk, fr);
        });
        let matchedEntries = 0;
        if (Array.isArray(State.mailLog) && State.mailLog.length) {
          let logChanged = false;
          State.mailLog.forEach((entry: any) => {
            const items = Array.isArray(entry.items) ? entry.items : [];
            const hit = items.map((it: any) => confirmedByDoc.get(normDocKey(it.docNumber))).find(Boolean);
            if (hit) {
              matchedEntries++;
              if (!entry.finConfirmed || entry.finCutDate !== (hit.date || '') || entry.finRef !== (hit.reference || '')) {
                entry.finConfirmed = true;
                entry.finStatus = hit.status || 'CONFIRMADO';
                entry.finCutDate = hit.date || '';
                entry.finRef = hit.reference || '';
                logChanged = true;
              }
            }
          });
          if (logChanged) persistMailLog(false);
        }

        const overdueCount = (State.mailLog || []).filter((entry: any) => getMailLogFinanceSla(entry).overdue).length;
        State.finanzas = rows;
        State.meta.finMeta = `${file.name} · ${rows.length} mov. · ${matchedEntries} confirm.${overdueCount ? ` · ${overdueCount} alerta +24h` : ''} · Act. ${stamp}`;
        State.meta.finHub = `Cargado · ${file.name} (${rows.length} mov.${matchedEntries ? ` · ${matchedEntries} confirm.` : ''}${overdueCount ? ` · ⚠️ ${overdueCount} +24h` : ''})`;
        saveKey(LS_KEYS.FINANZAS, rows);
        saveKey(LS_KEYS.META, State.meta);
        reconcileAsesorLedger(true);
        if (!opts?.quiet) {
          toast(`Corte de Finanzas: ${rows.length} reg. · ${matchedEntries} confirm.${overdueCount ? ` · ⚠️ ${overdueCount} con +24h sin confirmar` : ''}`);
        }
      }
      syncAndroidWidget();
      updateNotificationBellBadge();
      void refreshAndroidScheduledNotifications();
      if (!opts?.quiet) {
        playUploadSuccessSound();
        renderTabContent();
      }
      return true;
    } catch (e: any) {
      if (!opts?.quiet) {
        playUploadErrorSound();
        toast('Error al leer archivo: ' + (e?.message || 'formato incompatible'));
      }
      return false;
    }
  }

  // ---------- Sincronización Automática con Google Drive (Apps Script) ----------
  function getDriveModDates(): Record<string, string> {
    try {
      const raw = localStorage.getItem(LS_KEYS.DRIVE_MODS);
      return raw ? JSON.parse(raw) : {};
    } catch {
      return {};
    }
  }
  function saveDriveModDates(map: Record<string, string>) {
    saveKey(LS_KEYS.DRIVE_MODS, map);
  }
  function formatDriveStamp(raw: string): string {
    const s = String(raw || '').trim();
    if (!s) return '';
    const d = new Date(s);
    return Number.isNaN(d.getTime()) ? s : d.toLocaleString('es-MX');
  }
  function base64ToFile(base64: string, filename: string): File {
    const cleanB64 = String(base64 || '')
      .replace(/^data:[^;]+;base64,/, '')
      .replace(/\s+/g, '');
    const binStr = atob(cleanB64);
    const bytes = new Uint8Array(binStr.length);
    for (let i = 0; i < binStr.length; i++) {
      bytes[i] = binStr.charCodeAt(i);
    }
    const safeName = (filename || 'reporte.xlsx').trim();
    const lower = safeName.toLowerCase();
    const mime = lower.endsWith('.csv')
      ? 'text/csv'
      : lower.endsWith('.xls')
        ? 'application/vnd.ms-excel'
        : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    return new File([bytes], safeName, {type: mime});
  }
  function buildMorningSyncMessage(count: number, stamp: string) {
    if (count > 0) {
      return `✅ Actualización automática 9:00 a.m. realizada: ${count} reporte${count === 1 ? '' : 's'} actualizado${count === 1 ? '' : 's'}${stamp ? ` (${stamp})` : ''}.`;
    }
    return `✅ Actualización automática 9:00 a.m. completada: tus reportes ya estaban al día${stamp ? ` (${stamp})` : ''}.`;
  }
  function showPendingMorningSyncNotice() {
    if (!isSessionValid() || !State.meta.autoSync9amPendingNotice) return;
    const msg = buildMorningSyncMessage(Number(State.meta.autoSync9amCount) || 0, String(State.meta.autoSync9amStamp || ''));
    State.meta.autoSync9amPendingNotice = false;
    saveKey(LS_KEYS.META, State.meta);
    toast(msg, 6000);
  }
  async function maybeRunScheduledMorningSync() {
    const now = new Date();
    const dow = now.getDay(); // 1=Lun .. 5=Vie
    if (dow < 1 || dow > 5) return;
    if (now.getHours() < 9) return;
    if (State.meta.autoSync9amDate === todayISO()) return;
    if (isSessionValid() && State.auth?.isDemo) return;
    if (isDriveSyncing) return;
    if (typeof navigator !== 'undefined' && !navigator.onLine) return;
    await syncFromDrive(true, {auto9am: true});
  }
  async function syncFromDrive(silent = false, opts?: {auto9am?: boolean}) {
    const isAuto9am = !!opts?.auto9am;
    if (isDriveSyncing) {
      if (!silent) toast('Sincronización con Drive en curso...');
      return;
    }
    if (typeof navigator !== 'undefined' && !navigator.onLine) {
      if (!silent) toast('Sin conexión a internet. Se mantienen los datos locales.');
      return;
    }
    isDriveSyncing = true;
    if (!silent && isSessionValid() && State.tab === 'cargas') {
      renderTabContent();
    }
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timeoutId = controller ? setTimeout(() => controller.abort(), 35000) : null;
    try {
      const res = await fetch(`${DRIVE_SYNC_URL}?token=${encodeURIComponent(DRIVE_SYNC_TOKEN)}`, {
        signal: controller?.signal,
        cache: 'no-store',
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      if (!data || typeof data !== 'object' || !data.archivos) {
        throw new Error(data?.error || data?.message || 'Respuesta inválida de Drive');
      }

      const savedMods = getDriveModDates();
      let updatedCount = 0;
      let skippedCount = 0;
      let failedCount = 0;

      for (const item of DRIVE_FILE_MAP) {
        let entry = data.archivos[item.apiKey];
        if (!entry && Array.isArray(item.aliases)) {
          for (const ak of item.aliases) {
            if (data.archivos[ak]) {
              entry = data.archivos[ak];
              break;
            }
          }
        }
        if (!entry || typeof entry.base64 !== 'string' || !entry.base64.trim()) continue;
        const remoteMod = String(entry.fechaModificacion || data.actualizado || '').trim();
        if (silent && remoteMod && savedMods[item.target] === remoteMod) {
          skippedCount++;
          continue;
        }
        try {
          const safeName = String(entry.nombre || `${item.apiKey}.xlsx`).replace(/[\\/]+/g, '_');
          const file = base64ToFile(entry.base64, safeName);
          const ok = await handleExcelUpload(item.target, file, {quiet: true});
          if (ok) {
            updatedCount++;
            savedMods[item.target] = remoteMod || String(data.actualizado || new Date().toISOString());
          } else {
            failedCount++;
          }
        } catch {
          failedCount++;
        }
      }

      saveDriveModDates(savedMods);
      const syncStamp = nowStamp();
      State.meta.driveLastSync = syncStamp;
      if (data.actualizado) State.meta.driveApiUpdated = String(data.actualizado);
      if (isAuto9am && failedCount === 0) {
        State.meta.autoSync9amDate = todayISO();
        State.meta.autoSync9amStamp = syncStamp;
        State.meta.autoSync9amCount = updatedCount;
        State.meta.autoSync9amPendingNotice = true;
      }
      saveKey(LS_KEYS.META, State.meta);

      isDriveSyncing = false;
      if (isAuto9am && failedCount === 0) {
        if (updatedCount > 0) void syncAsesorLedgerWithCloud(true);
        if (isSessionValid()) {
          updateTopBar();
          renderTabContent();
          if (updatedCount > 0) playUploadSuccessSound();
          showPendingMorningSyncNotice();
        }
        const syncNotifPrefs = getNotifPrefs();
        if (syncNotifPrefs.enabled && syncNotifPrefs.sync9am) {
          void sendSystemNotification({
            title: 'MD SUITE MCL V5.3',
            body: buildMorningSyncMessage(updatedCount, syncStamp),
            tag: 'md-sync-9am',
            tab: 'cargas',
          });
        }
        void refreshAndroidScheduledNotifications();
      } else if (updatedCount > 0) {
        void syncAsesorLedgerWithCloud(true);
        void refreshAndroidScheduledNotifications();
        if (!silent) playUploadSuccessSound();
        if (isSessionValid()) {
          updateTopBar();
          renderTabContent();
        }
        toast(
          silent
            ? `Drive actualizado: ${updatedCount} reporte${updatedCount === 1 ? '' : 's'}`
            : `Sincronización completa: ${updatedCount} archivo${updatedCount === 1 ? '' : 's'} actualizado${updatedCount === 1 ? '' : 's'}`,
        );
      } else if (!silent) {
        if (isSessionValid()) {
          updateTopBar();
          renderTabContent();
        }
        if (failedCount > 0) {
          playUploadErrorSound();
          toast('No se pudieron procesar los archivos descargados de Drive');
        } else {
          toast(skippedCount > 0 ? 'Los reportes ya estaban actualizados' : 'No se encontraron archivos disponibles en Drive');
        }
      }
    } catch (e: any) {
      isDriveSyncing = false;
      const isTimeout = e?.name === 'AbortError';
      if (!silent) {
        playUploadErrorSound();
        toast(isTimeout ? 'Tiempo de espera agotado al conectar con Drive. Intenta de nuevo.' : 'Error al sincronizar desde Drive: ' + (e?.message || 'sin respuesta'));
      } else {
        console.warn('Sincronización con Drive omitida:', e);
      }
    } finally {
      if (timeoutId !== null) clearTimeout(timeoutId);
      isDriveSyncing = false;
      if (!silent && isSessionValid() && State.tab === 'cargas') {
        renderTabContent();
      }
    }
  }

  function openClientsSyncReportModal(report: {
    advisor: string;
    fileName: string;
    totalRemote: number;
    added: {code: string; name: string; clientType: string; state: string; branchCount: number}[];
    updated: {code: string; name: string; diffs: string[]}[];
    unchanged: number;
    notInAvance: {code: string; name: string}[];
  }) {
    const addedHtml = report.added.length
      ? `<div class="subcard" style="border-color:var(--green);margin-bottom:8px">
          <div style="font-weight:800;font-size:12.5px;margin-bottom:5px;color:var(--green-text)">➕ Agregados (${report.added.length})</div>
          <div style="max-height:140px;overflow-y:auto;font-size:11.5px;line-height:1.45">
            ${report.added.map((c) => `<div><b class="mono">${esc(c.code)}</b> · ${esc(c.name)} <span style="color:var(--muted)">(${c.branchCount} suc.${c.clientType ? ` · ${esc(c.clientType)}` : ''}${c.state ? ` · ${esc(c.state)}` : ''})</span></div>`).join('')}
          </div>
        </div>`
      : '';
    const updatedHtml = report.updated.length
      ? `<div class="subcard" style="border-color:var(--cyan);margin-bottom:8px">
          <div style="font-weight:800;font-size:12.5px;margin-bottom:5px;color:var(--primary)">✏️ Actualizados (${report.updated.length})</div>
          <div style="max-height:160px;overflow-y:auto;font-size:11.5px;line-height:1.45">
            ${report.updated.map((c) => `<div style="margin-bottom:3px"><b class="mono">${esc(c.code)}</b> · ${esc(c.name)}<div style="color:var(--muted);padding-left:8px">${c.diffs.map((d) => esc(d)).join(' · ')}</div></div>`).join('')}
          </div>
        </div>`
      : '';
    const reviewHtml = report.notInAvance.length
      ? `<div class="subcard" style="border-color:var(--amber);margin-bottom:8px">
          <div style="font-weight:800;font-size:12.5px;margin-bottom:5px">⚠️ Conservados para revisión (${report.notInAvance.length})</div>
          <div style="font-size:11px;color:var(--muted);margin-bottom:4px">Están en tu cartera local pero ya no aparecen asignados a <b>${esc(report.advisor)}</b> en Avance Diario:</div>
          <div style="max-height:130px;overflow-y:auto;font-size:11.5px;line-height:1.45">
            ${report.notInAvance.map((c) => `<div><b class="mono">${esc(c.code)}</b> · ${esc(c.name)}</div>`).join('')}
          </div>
        </div>`
      : '';
    openModal(`
      <div class="sec-head">
        <div>
          <h3 class="sec-title">Resumen de Actualización de Cartera</h3>
          <div style="font-size:11.5px;color:var(--muted)">Asesor: <b>${esc(report.advisor)}</b> · ${esc(report.fileName)}</div>
        </div>
        <button class="btn btn-sec btn-sm" onclick="closeModal()">✕</button>
      </div>
      <div class="kpi-row" style="margin-bottom:10px">
        <div class="kpi-box kpi-green"><div class="kpi-val">${report.added.length}</div><div class="kpi-lbl">Nuevos</div></div>
        <div class="kpi-box kpi-cyan"><div class="kpi-val">${report.updated.length}</div><div class="kpi-lbl">Actualizados</div></div>
        <div class="kpi-box kpi-blue"><div class="kpi-val">${report.unchanged}</div><div class="kpi-lbl">Sin cambio</div></div>
      </div>
      ${addedHtml}
      ${updatedHtml}
      ${reviewHtml}
      ${!report.added.length && !report.updated.length && !report.notInAvance.length ? `<div class="empty-box" style="margin-bottom:10px">Tu cartera ya estaba completamente al día con <b>${report.totalRemote}</b> clientes asignados a <b>${esc(report.advisor)}</b>.</div>` : ''}
      <button type="button" class="btn btn-pri" style="width:100%" onclick="closeModal()">Entendido</button>
    `);
  }
  async function syncClientsFromDriveAvance() {
    if (isClientsSyncing) return;
    if (State.auth?.isDemo) return toast('En Modo Demo no se sincroniza la cartera desde Drive');
    const targetAdvisor = resolveActiveAdvisor();
    if (!targetAdvisor) return toast('Tu usuario no tiene un asesor asignado configurado');
    if (typeof navigator !== 'undefined' && !navigator.onLine) {
      return toast('Sin conexión a internet. Intenta nuevamente con conexión.');
    }
    isClientsSyncing = true;
    renderTabContent();
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timeoutId = controller ? setTimeout(() => controller.abort(), 35000) : null;
    try {
      const xlsxLib = await loadXlsxLib();
      const res = await fetch(`${DRIVE_SYNC_URL}?token=${encodeURIComponent(DRIVE_SYNC_TOKEN)}`, {
        signal: controller?.signal,
        cache: 'no-store',
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      const avEntry = data?.archivos?.avance;
      if (!avEntry || typeof avEntry.base64 !== 'string' || !avEntry.base64.trim()) {
        throw new Error('No se encontró el archivo Avance Diario en Drive');
      }
      const fileName = String(avEntry.nombre || 'Avance Diario.xlsx').replace(/[\\/]+/g, '_');
      const file = base64ToFile(avEntry.base64, fileName);
      const buf = await file.arrayBuffer();
      const wb = xlsxLib.read(buf, {type: 'array'});
      const depName = wb.SheetNames.find((n: string) => norm(n).includes('dep')) || wb.SheetNames[0];
      const matrix = xlsxLib.utils.sheet_to_json(wb.Sheets[depName], {header: 1, defval: ''});
      let hIdx = matrix.findIndex((r: any[]) => r.some((c) => String(c).trim().toUpperCase() === 'CLIENT_#'));
      if (hIdx === -1) hIdx = Math.min(2, Math.max(0, matrix.length - 1));
      const hdr = (matrix[hIdx] || []).map((c: any) => norm(c));
      const findCol = (preds: ((h: string) => boolean)[], fallback: number) => {
        for (const fn of preds) {
          const idx = hdr.findIndex((h: string) => fn(h));
          if (idx >= 0) return idx;
        }
        return fallback;
      };
      const codeIdx = findCol([(h) => h === 'client_#' || h === 'client#' || (h.includes('client') && h.includes('#'))], 0);
      const nameIdx = findCol([(h) => h === 'client_name' || h.includes('client_name') || h === 'nombre'], 1);
      const sucIdx = findCol([(h) => h.includes('suc sap') || h.includes('sucursal')], 2);
      const catIdx = findCol([(h) => h.includes('categoria') && !h.includes('producto') && !h.includes('articulo')], 3);
      const stateIdx = findCol([(h) => h === 'estado' || h.includes('estado')], 4);
      const advIdx = findCol([(h) => h === 'asesor' || h.includes('asesor') || h.includes('vendedor')], 5);

      const remoteMap = new Map<string, {code: string; name: string; clientType: string; state: string; branches: Set<string>; rowCount: number}>();
      for (let i = hIdx + 1; i < matrix.length; i++) {
        const r = matrix[i];
        const code = normalizeClientCode(r[codeIdx]);
        if (!code || !/^C\d+/.test(code)) continue;
        const rowAdv = String(r[advIdx] || '').trim();
        if (!matchesAdvisorName(rowAdv, targetAdvisor)) continue;
        const rawName = String(r[nameIdx] || '').trim().replace(/\s+/g, ' ').toUpperCase();
        const rawSuc = String(r[sucIdx] || '').trim().toUpperCase();
        const rawCat = String(r[catIdx] || '').trim().replace(/\s+/g, ' ').toUpperCase();
        const rawState = String(r[stateIdx] || '').trim().replace(/\s+/g, ' ').toUpperCase();
        if (!remoteMap.has(code)) {
          remoteMap.set(code, {
            code,
            name: rawName && rawName !== '-' ? rawName : '',
            clientType: rawCat && rawCat !== '-' ? rawCat : '',
            state: rawState && rawState !== '-' ? rawState : '',
            branches: new Set<string>(),
            rowCount: 0,
          });
        }
        const entry = remoteMap.get(code)!;
        entry.rowCount++;
        if (!entry.name && rawName && rawName !== '-') entry.name = rawName;
        if (!entry.clientType && rawCat && rawCat !== '-') entry.clientType = rawCat;
        if (!entry.state && rawState && rawState !== '-') entry.state = rawState;
        if (rawSuc && rawSuc !== '-') entry.branches.add(rawSuc);
      }

      if (!remoteMap.size) {
        isClientsSyncing = false;
        renderTabContent();
        return toast(`No se encontraron clientes asignados al asesor "${targetAdvisor}" en ${fileName}`);
      }

      const curMap = new Map<string, any>(State.clients.map((c: any) => [String(c.code || '').toUpperCase(), c]));
      const added: {code: string; name: string; clientType: string; state: string; branchCount: number}[] = [];
      const updated: {code: string; name: string; diffs: string[]}[] = [];
      let unchanged = 0;

      remoteMap.forEach((rem, code) => {
        const branchCount = rem.branches.size > 0 ? rem.branches.size : rem.rowCount;
        const prev = curMap.get(code);
        if (!prev) {
          const newCli = {
            code,
            name: rem.name || `CLIENTE ${code}`,
            clientType: rem.clientType || 'SIN CLASIFICAR',
            state: rem.state || 'SIN ESTADO',
            municipality: 'SIN MUNICIPIO',
            monthlyAvg: 0,
            branchCount,
          };
          curMap.set(code, newCli);
          added.push({code, name: newCli.name, clientType: newCli.clientType, state: newCli.state, branchCount});
        } else {
          const diffs: string[] = [];
          const nextName = rem.name || prev.name || `CLIENTE ${code}`;
          const nextType = rem.clientType || prev.clientType || 'SIN CLASIFICAR';
          const nextState = rem.state || prev.state || 'SIN ESTADO';
          const prevBr = Number(prev.branchCount) || 0;
          if (rem.name && prev.name !== rem.name) diffs.push(`Nombre: ${prev.name || '—'} → ${rem.name}`);
          if (rem.clientType && prev.clientType !== rem.clientType) diffs.push(`Tipo: ${prev.clientType || '—'} → ${rem.clientType}`);
          if (rem.state && prev.state !== rem.state) diffs.push(`Estado: ${prev.state || '—'} → ${rem.state}`);
          if (prevBr !== branchCount) diffs.push(`Sucursales: ${prevBr || '—'} → ${branchCount}`);
          if (diffs.length) {
            curMap.set(code, {
              ...prev,
              name: nextName,
              clientType: nextType,
              state: nextState,
              branchCount,
            });
            updated.push({code, name: nextName, diffs});
          } else {
            unchanged++;
          }
        }
      });

      const notInAvance: {code: string; name: string}[] = [];
      curMap.forEach((c: any, code: string) => {
        if (!remoteMap.has(code)) {
          notInAvance.push({code, name: String(c.name || '')});
        }
      });
      notInAvance.sort((a, b) => a.code.localeCompare(b.code));
      added.sort((a, b) => a.code.localeCompare(b.code));
      updated.sort((a, b) => a.code.localeCompare(b.code));

      State.clients = Array.from(curMap.values()).sort((a: any, b: any) => a.code.localeCompare(b.code));
      State.meta.cliUpdated = `${nowStamp()} (${State.clients.length} clientes · Avance)`;
      if (added.length) State.meta.cliLastAdded = `${added[added.length - 1].code} ${added[added.length - 1].name}`;
      saveKey(LS_KEYS.CLIENTS, State.clients);
      saveKey(LS_KEYS.META, State.meta);

      isClientsSyncing = false;
      updateTopBar();
      syncAndroidWidget();
      playUploadSuccessSound();
      renderTabContent();
      openClientsSyncReportModal({
        advisor: targetAdvisor,
        fileName,
        totalRemote: remoteMap.size,
        added,
        updated,
        unchanged,
        notInAvance,
      });
    } catch (err: any) {
      isClientsSyncing = false;
      renderTabContent();
      playUploadErrorSound();
      toast('Error al actualizar cartera: ' + (err?.name === 'AbortError' ? 'tiempo de espera agotado' : err?.message || 'intenta de nuevo'));
    } finally {
      if (timeoutId) clearTimeout(timeoutId);
    }
  }

  /* ============================================================================
     7. MODAL INFO DE APLICACIÓN, TEMA Y GENERADOR DE LLAVES (PIN 9937)
  ============================================================================ */
  function getLocalStorageUsageLabel(): string {
    try {
      let bytes = 0;
      for (let i = 0; i < localStorage.length; i++) {
        const k = localStorage.key(i);
        if (!k) continue;
        const v = localStorage.getItem(k) || '';
        bytes += (k.length + v.length) * 2;
      }
      if (bytes < 1024) return `${bytes} B`;
      if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
      return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
    } catch {
      return 'N/D';
    }
  }
  async function clearAppAssetCache() {
    try {
      if ('caches' in window) {
        const keys = await caches.keys();
        await Promise.all(keys.map((k) => caches.delete(k)));
      }
      if ('serviceWorker' in navigator) {
        const regs = await navigator.serviceWorker.getRegistrations();
        await Promise.all(regs.map((r) => r.update().catch(() => undefined)));
      }
      _cachedDelivIdxRef = {src: null, len: -1, stamp: '', idx: null};
      _lastWorkspaceJson = '';
      toast('Caché limpiado. Tus datos y reportes siguen guardados. Recargando...');
      setTimeout(() => window.location.reload(), 650);
    } catch {
      toast('No se pudo limpiar el caché en este navegador');
    }
  }
  function openAppInfoModal() {
    const nextMdus = `MDUS-${String(State.mdusSeq).padStart(3, '0')}`;
    const storageLbl = getLocalStorageUsageLabel();
    openModal(`
      <div class="sec-head"><h3 class="sec-title">INFORMACIÓN DE LA APLICACIÓN</h3><button class="btn btn-sec btn-sm" onclick="closeModal()">✕</button></div>
      <div class="subcard">
        <div style="display:flex;justify-content:space-between"><span>Nombre</span><b>MD SUITE MCL V5.3</b></div><div class="divider"></div>
        <div style="display:flex;justify-content:space-between"><span>Marca</span><b>Refacciones MD</b></div><div class="divider"></div>
        <div style="display:flex;justify-content:space-between"><span>Usuario Activo</span><b class="mono">${esc(activeUserSignature())}</b></div><div class="divider"></div>
        <div style="display:flex;justify-content:space-between"><span>Asesor Asignado</span><b>${esc(formatActiveAdvisorLabel())}</b></div><div class="divider"></div>
        <div style="display:flex;justify-content:space-between"><span>Seguridad</span><b style="color:var(--green-text)">100% Local · PBKDF2</b></div><div class="divider"></div>
        <div style="display:flex;justify-content:space-between"><span>Base Local</span><b>${State.clients.length} clientes · ${State.inventory.length} art.</b></div><div class="divider"></div>
        <div style="display:flex;justify-content:space-between"><span>Memoria Local Usada</span><b class="mono">${esc(storageLbl)}</b></div>
      </div>
      <button type="button" class="btn btn-sec btn-sm" style="width:100%;margin-bottom:10px" onclick="clearAppAssetCache()">🧹 Limpiar caché y refrescar app (conserva datos)</button>

      <div class="subcard">
        <div class="sec-head"><b class="head-font">APARIENCIA (MODO OSCURO)</b><span class="badge b-info">${State.themeMode}</span></div>
        <div class="seg-tabs" style="margin:0">
          <button class="seg-tab ${State.themeMode === 'AUTO' ? 'active' : ''}" onclick="setThemeMode('AUTO');openAppInfoModal()">Auto</button>
          <button class="seg-tab ${State.themeMode === 'LIGHT' ? 'active' : ''}" onclick="setThemeMode('LIGHT');openAppInfoModal()">Claro</button>
          <button class="seg-tab ${State.themeMode === 'DARK' ? 'active' : ''}" onclick="setThemeMode('DARK');openAppInfoModal()">Oscuro</button>
        </div>
      </div>

      ${(() => {
        const sp = getSoundPrefs();
        const mkSwitch = (key: keyof SoundPrefs, title: string, desc: string, active: boolean, disabled = false) => `
          <div class="switch-row ${disabled ? 'disabled' : ''}">
            <div class="switch-meta">
              <div class="switch-title">${title}</div>
              <div class="switch-desc">${desc}</div>
            </div>
            <button type="button" role="switch" aria-checked="${active}" class="md-switch ${active ? 'on' : ''}" onclick="toggleSoundPref('${key}')">
              <span class="md-switch-thumb"></span>
            </button>
          </div>`;
        return `<div class="subcard">
          <div class="sec-head">
            <b class="head-font">SONIDOS DE LA APLICACIÓN</b>
            <span class="badge ${sp.enabled ? 'b-ok' : 'b-neutral'}">${sp.enabled ? 'Activos' : 'Silenciados'}</span>
          </div>
          ${mkSwitch('enabled', 'Sonidos generales', 'Interruptor principal de audio en la suite', sp.enabled)}
          <div class="divider"></div>
          ${mkSwitch('buttonClicks', 'Clic en botones', 'Toque táctil suave al presionar botones', sp.buttonClicks, !sp.enabled)}
          <div class="divider"></div>
          ${mkSwitch('tabSwitch', 'Cambio de módulos', 'Tono sutil al navegar entre pestañas', sp.tabSwitch, !sp.enabled)}
          <div class="divider"></div>
          ${mkSwitch('uploadConfirm', 'Confirmación al cargar archivo', 'Acorde de aviso al subir un Excel en Cargas', sp.uploadConfirm, !sp.enabled)}
        </div>`;
      })()}

      <button type="button" class="btn btn-sec btn-sm" style="width:100%;margin-bottom:10px" onclick="openNotificationsModal()">🔔 Notificaciones y Recordatorios (9 a.m. / 10 a.m. / 6 p.m.)</button>

      <button class="btn btn-danger" style="width:100%;margin-bottom:10px" onclick="logoutSession()">🚪 Cerrar Sesión (Pedir Usuario y PIN)</button>

      <div class="subcard">
        <div class="sec-head"><b class="head-font">GENERADOR DE LLAVES (ADMIN)</b><span class="badge b-warn">PIN Admin</span></div>
        <div id="adminLockBox" class="row-gap">
          <input id="adminPinIn" class="inp" type="password" inputmode="numeric" maxlength="8" placeholder="PIN Administrador"/>
          <button class="btn btn-pri btn-sm" style="flex:0 0 auto" onclick="unlockAdminKeyGen()">🔑 Abrir</button>
        </div>
        <div id="adminKeyGenBox" class="hidden">
          <input id="genName" class="inp" placeholder="Nombre completo" style="margin-bottom:6px"/>
          <input id="genEmail" class="inp" placeholder="Correo electrónico" style="margin-bottom:6px"/>
          <input id="genUser" class="inp" value="${nextMdus}" placeholder="Usuario MDUS" style="margin-bottom:6px"/>
          <input id="genAdvisor" class="inp" placeholder="Asesor asignado en Avance (Ej. ERICK, ALBERTO)" style="margin-bottom:8px;text-transform:uppercase"/>
          <button class="btn btn-pri btn-sm" style="width:100%;margin-bottom:8px" onclick="generateAdminKeyNow()">Generar Llave de Activación</button>
          <div id="genResultBox" class="hidden card" style="margin:0"></div>
        </div>
      </div>

      <div class="subcard" style="text-align:center;background:linear-gradient(135deg,rgba(11,94,215,.12),rgba(0,180,216,.14))">
        <span class="badge b-info">CRÉDITOS DE DESARROLLO</span>
        <div class="head-font" style="font-size:20px;font-weight:800;margin-top:4px">MCL & AIS</div>
      </div>`);
  }
  function unlockAdminKeyGen() {
    if ((document.getElementById('adminPinIn') as HTMLInputElement).value.trim() !== ADMIN_MASTER_PIN) return toast('PIN de administrador incorrecto');
    document.getElementById('adminLockBox')?.classList.add('hidden');
    document.getElementById('adminKeyGenBox')?.classList.remove('hidden');
    toast('Generador de llaves desbloqueado');
  }
  function generateAdminKeyNow() {
    const n = (document.getElementById('genName') as HTMLInputElement).value.trim();
    const e = (document.getElementById('genEmail') as HTMLInputElement).value.trim();
    const u = normalizeMdUserCode((document.getElementById('genUser') as HTMLInputElement).value) || `MDUS-${String(State.mdusSeq).padStart(3, '0')}`;
    const adv = normalizeAdvisorKey((document.getElementById('genAdvisor') as HTMLInputElement | null)?.value || '');
    if (!n || !e || !u || !adv) return toast('Completa Nombre, Correo, Usuario y Asesor asignado');
    const key = computeActivationKey(n, e, u, adv);
    const m = u.match(/^MDUS-(\d+)$/);
    if (m) {
      State.mdusSeq = Math.max(State.mdusSeq, parseInt(m[1], 10) + 1);
      try {
        localStorage.setItem(LS_KEYS.MDUS_SEQ, String(State.mdusSeq));
      } catch {}
    }
    const msg = `*Llave de Activación · Refacciones MD*\nUsuario: *${u}*\nAsesor asignado: *${adv}*\nNombre: ${n}\nCorreo: ${e}\nLlave de Activación: *${key}*`;
    (window as any)._genMsg = msg;
    (window as any)._genDoc = {
      title: 'Llave de Activación Autorizada',
      subtitle: 'Credencial de Acceso · MD SUITE MCL V5.3',
      badge: u,
      filenameBase: buildDocFilename('LLA', u),
      text: msg,
      meta: [
        {label: 'Usuario Asignado', value: u},
        {label: 'Asesor Asignado', value: adv},
        {label: 'Llave de Activación', value: key},
        {label: 'Nombre Completo', value: n},
        {label: 'Correo Electrónico', value: e},
      ],
      note: 'Ingresa estos datos exactamente como aparecen aquí en la pantalla de Activación Inicial junto con tu PIN de 4 a 8 dígitos.',
    } satisfies ShareDocPayload;
    const box = document.getElementById('genResultBox');
    if (box) {
      box.classList.remove('hidden');
      box.innerHTML = `<div style="font-size:12px;color:var(--muted)">Llave generada para ${esc(u)}:</div>
        <div class="mono" style="font-size:20px;font-weight:800;color:var(--primary);margin:4px 0 8px 0">${esc(key)}</div>
        <div class="grid-2"><button class="btn btn-sec btn-sm" onclick="copyText(window._genMsg,'Llave copiada')">📋 Copiar</button>
        <button class="btn btn-green btn-sm" data-user="${esc(u)}" onclick="shareViaSystemMenu(window._genMsg,'Llave · '+this.dataset.user,window._genDoc)">📤 Compartir</button></div>`;
    }
  }

  // ---------- Modales y Descargas ----------
  function openModal(html: string) {
    const body = document.getElementById('modalBody');
    if (body) body.innerHTML = html;
    document.getElementById('modalRoot')?.classList.remove('hidden');
  }
  function closeModal() {
    document.getElementById('modalRoot')?.classList.add('hidden');
    if (activeShareState?.pdfUrl) {
      try {
        URL.revokeObjectURL(activeShareState.pdfUrl);
      } catch (_) {}
    }
    if (activeShareState?.excelUrl) {
      try {
        URL.revokeObjectURL(activeShareState.excelUrl);
      } catch (_) {}
    }
    activeShareState = null;
  }
  function downloadBlob(content: string, mime: string, filename: string) {
    void downloadBlobUniversal(new Blob([content], {type: mime}), filename, filename, toast);
  }
  async function saveWorkbookXlsx(wb: any, filename: string, xlsxLibArg?: any) {
    const xlsxLib = xlsxLibArg || (await loadXlsxLib().catch(() => null));
    if (!xlsxLib) return toast('No se pudo cargar el módulo Excel');
    const out = xlsxLib.write(wb, {bookType: 'xlsx', type: 'array'});
    const blob = new Blob([out], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    await downloadBlobUniversal(blob, filename, filename, toast);
  }

  // Exponer API global para los handlers inline del HTML original
  Object.assign(window, {
    State,
    toggleThemeQuick,
    setThemeMode,
    toggleSoundQuick,
    toggleSoundPref,
    submitLogin,
    startDemoSession,
    dismissWelcomeCard,
    switchLoginView,
    togglePinVis,
    shareActivationRequest,
    emailActivationRequest,
    completeActivation,
    logoutSession,
    selectTab,
    renderTabContent,
    processBatchQuote,
    addToPublicCart,
    updPublicCart,
    refreshPublicOrderPreview,
    buildPublicOrderText,
    openUnavailMailModal,
    generateBatchPng,
    downloadStandalonePublicHtml,
    addCobDays,
    runCobFilter,
    toggleCobDocSelection,
    toggleCobClientSelection,
    selectAllCobDocs,
    exportCobSelectedXlsx,
    openCobSelectedMailModal,
    sendCobSelectionToMailTab,
    shareCobSelected,
    addCobExtraSheet,
    exportCobConcentradoXlsx,
    openCobMailTableModal,
    copyCobSimpleList,
    buildMailTable,
    preserveScrollRender,
    toggleMailDocSelection,
    toggleMailSelectList,
    clearMailSelection,
    updateMailDocSearchOnly,
    copyHtmlTable,
    sendMailTableToOutlook,
    launchOutlookHtmlMode,
    sendMailTableImageFromModal,
    sendMailTableImageToOutlook,
    exportMailTableXlsx,
    refreshMailLogAreaOnly,
    refreshMailLogListOnly,
    exportMailLogXlsx,
    backupMailLogToDrive,
    openMailLogDriveScriptModal,
    openEditMailLogModal,
    saveEditedMailLogEntry,
    confirmDeleteMailLogEntry,
    deleteMailLogEntry,
    clearMailLogFilters,
    copyOverdueFinanceFollowUp,
    copyPendingGuidesFollowUp,
    refreshFinAlertsAreaOnly,
    refreshFinAlertsListOnly,
    clearFinAlertsSearch,
    refreshEnvAlertsAreaOnly,
    refreshEnvAlertsListOnly,
    clearEnvAlertsSearch,
    openMailLogDailyClosureModal,
    applyEnvFilter,
    updateExSingleResultsOnly,
    updateExExpressResultOnly,
    pickExExpressCode,
    clearExExpressSearch,
    toggleExSingleListItem,
    removeExSingleListItem,
    clearExSingleList,
    clearExSingleSearch,
    updateExPubResultsOnly,
    updateVentasResultsOnly,
    shareVentasSummary,
    shareBranchReport,
    shareDesgloseSummary,
    toggleVenExp,
    toggleDgExp,
    exportVentasXlsx,
    exportClientVentasXlsx,
    exportBranchVentasXlsx,
    exportDesgloseXlsx,
    exportClientDesgloseXlsx,
    appendQuickClient,
    saveBulkClients,
    openClearClientsPinModal,
    verifyPinAndClearClients,
    openPurgePinModal,
    verifyPinAndPurge,
    handleExcelUpload,
    syncFromDrive,
    syncClientsFromDriveAvance,
    syncAsesorLedgerWithCloud,
    syncAsesorTasksWithCloud,
    syncAsesorAllCloud,
    setAsesorSubTab,
    openAsesorTaskModal,
    setTaskModalLinkType,
    saveAsesorTaskModal,
    toggleAsesorTaskDone,
    rescheduleAsesorTaskTomorrow,
    deleteAsesorTaskConfirm,
    deleteAsesorTaskNow,
    renderAsesorTasksListOnly,
    copyJornadaSummary,
    triggerAsesorBackupNow,
    exportAsesorExcelNow,
    openAsesorCloudScriptModal,
    stepAsesorMonth,
    setAsesorMonthDirect,
    setAsesorStatusFilter,
    openAsesorEditModal,
    saveAsesorEditModal,
    renderAsesorListOnly,
    openNotificationsModal,
    enableSystemNotificationsNow,
    sendTestNotificationNow,
    toggleNotifPref,
    openNotifTarget,
    openAppInfoModal,
    clearAppAssetCache,
    unlockAdminKeyGen,
    generateAdminKeyNow,
    openModal,
    closeModal,
    copyText,
    shareViaSystemMenu,
    shareActivePdf,
    shareActivePng,
    shareActiveExcel,
    downloadActivePdf,
    downloadActivePng,
    downloadActiveExcel,
    shareActiveText,
    copyActiveShareText,
    buildPublicOrderDoc,
    toast,
    formatDMY,
    todayISO,
    currentYM,
  });

  // ---------- Centro de Notificaciones y Recordatorios (Días hábiles MX) ----------
  let _lastNotifPermState: NotificationPermissionState = 'default';

  function getNoPurchaseClientsInfo(): {count: number; totalClients: number; sampleNames: string[]} {
    const clients = Array.isArray(State.clients) ? State.clients : [];
    const sales = Array.isArray(State.sales) ? State.sales : [];
    if (!clients.length && !sales.length) return {count: 0, totalClients: 0, sampleNames: []};

    const boughtByCode = new Map<string, number>();
    sales.forEach((s: any) => {
      const code = String(s.clientCode || '').trim().toUpperCase();
      if (!code) return;
      const amt = Number(s.rTot ?? s.realTotal ?? 0) || 0;
      boughtByCode.set(code, (boughtByCode.get(code) || 0) + amt);
    });

    const missing: string[] = [];
    const seen = new Set<string>();
    const sourceList = clients.length ? clients : sales;
    sourceList.forEach((c: any) => {
      const code = String(c.code || c.clientCode || '').trim().toUpperCase();
      if (!code || seen.has(code)) return;
      seen.add(code);
      if ((boughtByCode.get(code) || 0) <= 0) {
        missing.push(String(c.name || c.clientName || code).trim());
      }
    });
    return {
      count: missing.length,
      totalClients: seen.size,
      sampleNames: missing.slice(0, 4),
    };
  }

  function getTodayGuidesSummary(): {todayCount: number; pendingGuidesCount: number} {
    const today = todayISO();
    const shipments = Array.isArray(State.shipments) ? State.shipments : [];
    const todayCount = shipments.filter((s: any) => String(s.shipDate || '').slice(0, 10) === today).length;
    const ledger = Array.isArray(State.asesorLedger) ? State.asesorLedger : [];
    const pendingGuidesCount = ledger.filter((r: AsesorLedgerRow) => r.status === 'PAGADO' || r.status === 'PLAN_PISO').length;
    return {todayCount, pendingGuidesCount};
  }

  function buildNotificationCenterItems(): Array<{
    id: string;
    icon: string;
    tone: 'ok' | 'warn' | 'err' | 'info';
    title: string;
    desc: string;
    tab: string;
    action?: string;
    count?: number;
  }> {
    const prefs = getNotifPrefs();
    const items: Array<{
      id: string;
      icon: string;
      tone: 'ok' | 'warn' | 'err' | 'info';
      title: string;
      desc: string;
      tab: string;
      action?: string;
      count?: number;
    }> = [];
    if (!prefs.enabled) return items;

    const today = todayISO();
    const noBuy = getNoPurchaseClientsInfo();
    const guides = getTodayGuidesSummary();
    const ledger = Array.isArray(State.asesorLedger) ? State.asesorLedger : [];
    const overdue48 = ledger.filter((r: AsesorLedgerRow) => computeAsesorPayMetrics(r).overdue).length;

    if (prefs.sync9am && State.meta.autoSync9amDate === today) {
      items.push({
        id: 'sync9am',
        icon: '🔄',
        tone: 'ok',
        title: 'Sincronización automática 9:00 a.m.',
        desc: buildMorningSyncMessage(Number(State.meta.autoSync9amCount) || 0, String(State.meta.autoSync9amStamp || '')),
        tab: 'cargas',
      });
    }

    if (prefs.noPurchase10am && noBuy.count > 0) {
      items.push({
        id: 'noPurchase10am',
        icon: '👥',
        tone: 'warn',
        title: `${noBuy.count} cliente${noBuy.count === 1 ? '' : 's'} sin compras en el mes`,
        desc: `Recordatorio L–V 10:00 a.m.${noBuy.sampleNames.length ? ` · Ej: ${noBuy.sampleNames.join(', ')}` : ''}`,
        tab: 'ventas',
        count: noBuy.count,
      });
    }

    if (prefs.guides6pm && (guides.todayCount > 0 || (isMxBusinessDay() && new Date().getHours() >= 17))) {
      items.push({
        id: 'guides6pm',
        icon: '📦',
        tone: guides.todayCount > 0 ? 'info' : 'warn',
        title:
          guides.todayCount > 0
            ? `Enviar ${guides.todayCount} guía${guides.todayCount === 1 ? '' : 's'} generada${guides.todayCount === 1 ? '' : 's'} hoy`
            : 'Recordatorio 6:00 p.m. · Enviar guías a clientes',
        desc:
          guides.todayCount > 0
            ? 'Recordatorio L–V 6:00 p.m. · Confirma que ya se compartieron a tus clientes.'
            : 'Revisa en Envíos si hay guías generadas hoy pendientes de compartir.',
        tab: 'envios',
        count: guides.todayCount || 1,
      });
    }

    if (prefs.overdue48h && overdue48 > 0) {
      items.push({
        id: 'overdue48h',
        icon: '⚠️',
        tone: 'err',
        title: `${overdue48} entrega${overdue48 === 1 ? '' : 's'} vencida${overdue48 === 1 ? '' : 's'} (+48 h sin pago)`,
        desc: 'Toca para abrir Cobranza → Control de Entregas filtrado en vencidas.',
        tab: 'cobranza',
        action: 'ASESOR_OVERDUE',
        count: overdue48,
      });
    }

    if (prefs.pendingGuides && guides.pendingGuidesCount > 0) {
      items.push({
        id: 'pendingGuides',
        icon: '🚚',
        tone: 'warn',
        title: `${guides.pendingGuidesCount} entrega${guides.pendingGuidesCount === 1 ? '' : 's'} en espera de guía`,
        desc: 'Pagadas o Plan Piso pendientes de paquetería enviada.',
        tab: 'envios',
        action: 'ENV_ALERTAS',
        count: guides.pendingGuidesCount,
      });
    }

    const tasksLive = (State.asesorTasks || []).filter((t: AsesorTask) => !t.deleted);
    const overdueTasks = tasksLive.filter((t: AsesorTask) => classifyTaskForJornada(t, today) === 'OVERDUE').length;
    const todayTasks = tasksLive.filter((t: AsesorTask) => classifyTaskForJornada(t, today) === 'TODAY').length;

    if (prefs.tasksDue && (overdueTasks > 0 || todayTasks > 0)) {
      items.push({
        id: 'tasksDue',
        icon: overdueTasks > 0 ? '🔥' : '🗓️',
        tone: overdueTasks > 0 ? 'err' : 'info',
        title: `Jornada: ${overdueTasks > 0 ? `${overdueTasks} vencida${overdueTasks === 1 ? '' : 's'} · ` : ''}${todayTasks} para hoy`,
        desc: 'Toca para abrir Asesor → Jornada de Hoy y dar seguimiento.',
        tab: 'asesor',
        action: 'ASESOR_JORNADA',
        count: overdueTasks + todayTasks,
      });
    }

    if (prefs.backupErrors && State.asesorMeta?.lastSyncError) {
      items.push({
        id: 'backupError',
        icon: '☁️',
        tone: 'err',
        title: 'Respaldo de Asesor pendiente en nube',
        desc: String(State.asesorMeta.lastSyncError).slice(0, 110),
        tab: 'asesor',
      });
    }

    return items;
  }

  function updateNotificationBellBadge() {
    const badge = document.getElementById('notifBadge');
    if (!badge) return;
    const count = buildNotificationCenterItems().filter((x) => x.tone !== 'ok').length;
    if (count > 0) {
      badge.textContent = count > 9 ? '9+' : String(count);
      badge.classList.remove('hidden');
    } else {
      badge.textContent = '0';
      badge.classList.add('hidden');
    }
  }

  async function refreshAndroidScheduledNotifications() {
    if (!isAndroidNative()) return;
    const noBuy = getNoPurchaseClientsInfo();
    const guides = getTodayGuidesSummary();
    await scheduleAndroidBusinessNotifications({
      prefs: getNotifPrefs(),
      noPurchaseCount: noBuy.count,
      todayGuidesCount: guides.todayCount,
      pendingGuidesCount: guides.pendingGuidesCount,
    });
  }

  function maybeRunScheduledReminders() {
    const prefs = getNotifPrefs();
    if (!prefs.enabled) return;
    if (!isMxBusinessDay()) return;
    if (isSessionValid() && State.auth?.isDemo) return;

    const now = new Date();
    const hr = now.getHours();
    const today = todayISO();
    const fired = getNotifFiredMap();

    // 1) Días hábiles 10:00 a.m. · Clientes sin compras en el mes
    if (prefs.noPurchase10am && hr >= 10 && fired.noPurchase10am !== today) {
      markNotifFired('noPurchase10am', today);
      const info = getNoPurchaseClientsInfo();
      const body =
        info.count > 0
          ? `Tienes ${info.count} cliente${info.count === 1 ? '' : 's'} sin compras en el mes${info.sampleNames.length ? ` (${info.sampleNames.slice(0, 3).join(', ')})` : ''}.`
          : 'Revisa en Ventas qué clientes aún no han realizado compras este mes.';
      if (isSessionValid()) toast(`👥 10:00 a.m. · ${body}`, 6500);
      void sendSystemNotification({
        title: 'MD SUITE · Clientes sin compras (10:00 a.m.)',
        body,
        tag: `md-nobuy-${today}`,
        tab: 'ventas',
      });
    }

    // 2) Días hábiles 6:00 p.m. (18:00) · Recordar enviar guías generadas a clientes
    if (prefs.guides6pm && hr >= 18 && fired.guides6pm !== today) {
      markNotifFired('guides6pm', today);
      const g = getTodayGuidesSummary();
      const body =
        g.todayCount > 0
          ? `Recuerda enviar a tus clientes las ${g.todayCount} guía${g.todayCount === 1 ? '' : 's'} generada${g.todayCount === 1 ? '' : 's'} hoy.`
          : g.pendingGuidesCount > 0
            ? `Recuerda enviar las guías generadas a tus clientes (${g.pendingGuidesCount} entrega${g.pendingGuidesCount === 1 ? '' : 's'} pagada/plan piso en seguimiento).`
            : 'Recuerda enviar las guías de paquetería generadas hoy a tus clientes.';
      if (isSessionValid()) toast(`📦 6:00 p.m. · ${body}`, 6500);
      void sendSystemNotification({
        title: 'MD SUITE · Enviar guías generadas (6:00 p.m.)',
        body,
        tag: `md-guides-${today}`,
        tab: 'envios',
      });
    }

    updateNotificationBellBadge();
  }

  function openNotifTarget(tab: string, action = '') {
    closeModal();
    if (action === 'ASESOR_OVERDUE') {
      State.cobSub = 'CONTROL';
      State.asesorFilterStatus = 'OVERDUE';
    } else if (action === 'ASESOR_JORNADA') {
      State.asesorSub = 'JORNADA';
    } else if (action === 'ENV_ALERTAS') {
      State.envSub = 'ALERTAS';
    }
    selectTab(tab || 'asesor');
  }

  async function enableSystemNotificationsNow() {
    const perm = await requestNotificationPermission();
    _lastNotifPermState = perm;
    if (perm === 'granted') {
      await refreshAndroidScheduledNotifications();
      toast('✅ Notificaciones activadas correctamente');
      void sendSystemNotification({
        title: 'MD SUITE MCL V5.3',
        body: 'Notificaciones activadas: recibirás tus recordatorios hábiles de 9:00 a.m., 10:00 a.m. y 6:00 p.m.',
        tag: 'md-notif-enabled',
        tab: 'asesor',
      });
    } else if (perm === 'denied') {
      toast('Permiso bloqueado. Habilítalo desde los ajustes del navegador o del teléfono.');
    } else if (perm === 'unsupported') {
      toast('En iOS, primero agrega la app a tu Pantalla de Inicio (Safari → Compartir).');
    }
    openNotificationsModal();
  }

  async function sendTestNotificationNow() {
    const ok = await sendSystemNotification({
      title: 'MD SUITE · Aviso de prueba',
      body: 'Las notificaciones en este dispositivo están funcionando correctamente.',
      tag: 'md-notif-test',
      tab: State.tab || 'asesor',
    });
    if (ok) {
      toast('🔔 Notificación de prueba enviada');
    } else {
      toast('Primero activa el permiso de notificaciones en este dispositivo.');
    }
  }

  function toggleNotifPref(key: keyof NotificationPrefs) {
    const cur = getNotifPrefs();
    const next = saveNotifPrefs({[key]: !cur[key]} as Partial<NotificationPrefs>);
    updateNotificationBellBadge();
    void refreshAndroidScheduledNotifications();
    if (next.enabled && key === 'enabled') {
      void refreshAndroidScheduledNotifications();
    }
    openNotificationsModal();
  }

  function renderNotificationsModalHtml(perm: NotificationPermissionState): string {
    const prefs = getNotifPrefs();
    const items = buildNotificationCenterItems();
    const permBadge =
      perm === 'granted'
        ? '<span class="badge b-ok">Activas en equipo</span>'
        : perm === 'denied'
          ? '<span class="badge b-err">Bloqueadas</span>'
          : perm === 'unsupported'
            ? '<span class="badge b-warn">Solo en app</span>'
            : '<span class="badge b-neutral">Sin permiso</span>';

    const mkSwitch = (key: keyof NotificationPrefs, title: string, desc: string, active: boolean, disabled = false) => `
      <div class="switch-row ${disabled ? 'disabled' : ''}">
        <div class="switch-meta">
          <div class="switch-title">${title}</div>
          <div class="switch-desc">${desc}</div>
        </div>
        <button type="button" role="switch" aria-checked="${active}" class="md-switch ${active ? 'on' : ''}" onclick="toggleNotifPref('${key}')">
          <span class="md-switch-thumb"></span>
        </button>
      </div>`;

    return `
      <div class="sec-head">
        <div>
          <h3 class="sec-title">🔔 NOTIFICACIONES Y RECORDATORIOS</h3>
          <div style="font-size:11.5px;color:var(--muted)">Días hábiles MX (L–V, sin festivos oficiales)</div>
        </div>
        <button type="button" class="btn btn-sec btn-sm" onclick="closeModal()">✕</button>
      </div>

      <div class="subcard notif-perm-card">
        <div class="sec-head" style="margin-bottom:6px">
          <b class="head-font">PERMISO DEL DISPOSITIVO</b>
          ${permBadge}
        </div>
        <div style="font-size:12px;color:var(--muted);line-height:1.45;margin-bottom:8px">
          ${
            perm === 'granted'
              ? isAndroidNative()
                ? 'APK Android listo: los recordatorios de 9:00 a.m., 10:00 a.m. y 6:00 p.m. están programados incluso con la app cerrada.'
                : 'Navegador / PWA habilitado para avisos del sistema vía Service Worker.'
              : perm === 'denied'
                ? 'El permiso está bloqueado en ajustes del navegador/teléfono. Habilítalo para recibir avisos del sistema.'
                : perm === 'unsupported'
                  ? 'En iPhone/iPad, las notificaciones push requieren iOS 16.4+ y agregar la app a la pantalla de inicio.'
                  : 'Activa el permiso para recibir recordatorios del sistema fuera de la barra de avisos.'
          }
        </div>
        <div class="grid-2">
          ${
            perm === 'granted'
              ? `<button type="button" class="btn btn-pri btn-sm" onclick="sendTestNotificationNow()">🔔 Probar aviso</button>`
              : `<button type="button" class="btn btn-pri btn-sm" onclick="enableSystemNotificationsNow()">✅ Activar permisos</button>`
          }
          <button type="button" class="btn btn-sec btn-sm" onclick="closeModal();openAsesorCloudScriptModal()">✉️ Avisos app cerrada</button>
        </div>
      </div>

      <div class="subcard">
        <div class="sec-head" style="margin-bottom:6px">
          <b class="head-font">ALERTAS ACTIVAS (${items.length})</b>
        </div>
        ${
          items.length
            ? items
                .map(
                  (it) => `
              <button type="button" class="notif-item tone-${it.tone}" onclick="openNotifTarget('${it.tab}','${it.action || ''}')">
                <span class="notif-item-ico">${it.icon}</span>
                <span class="notif-item-meta">
                  <span class="notif-item-title">${esc(it.title)}</span>
                  <span class="notif-item-desc">${esc(it.desc)}</span>
                </span>
                <span class="notif-item-go">›</span>
              </button>`,
                )
                .join('')
            : `<div style="font-size:12.5px;color:var(--muted);padding:6px 0">Sin alertas pendientes por ahora.</div>`
        }
      </div>

      <div class="subcard">
        <div class="sec-head" style="margin-bottom:4px">
          <b class="head-font">RECORDATORIOS PROGRAMADOS</b>
          <span class="badge ${prefs.enabled ? 'b-ok' : 'b-neutral'}">${prefs.enabled ? 'Activos' : 'Pausados'}</span>
        </div>
        ${mkSwitch('enabled', 'Notificaciones generales', 'Interruptor principal del centro de alertas', prefs.enabled)}
        <div class="divider"></div>
        ${mkSwitch('sync9am', 'L–V · 9:00 a.m. · Carga automática', 'Aviso al completar la sincronización de Drive', prefs.sync9am, !prefs.enabled)}
        <div class="divider"></div>
        ${mkSwitch('noPurchase10am', 'Días hábiles · 10:00 a.m. · Sin compras', 'Recuerda qué clientes no han comprado en el mes', prefs.noPurchase10am, !prefs.enabled)}
        <div class="divider"></div>
        ${mkSwitch('guides6pm', 'Días hábiles · 6:00 p.m. · Enviar guías', 'Recuerda enviar las guías generadas a los clientes', prefs.guides6pm, !prefs.enabled)}
        <div class="divider"></div>
        ${mkSwitch('overdue48h', 'Entregas +48 h sin pago', 'Alerta en vivo desde Cobranza → Control de Entregas', prefs.overdue48h, !prefs.enabled)}
        <div class="divider"></div>
        ${mkSwitch('pendingGuides', 'Pagadas pendientes de guía', 'Seguimiento de confirmaciones de Finanzas', prefs.pendingGuides, !prefs.enabled)}
        <div class="divider"></div>
        ${mkSwitch('tasksDue', 'Tareas y Jornada de Hoy', 'Avisa tareas vencidas y pendientes del día en Asesor', prefs.tasksDue, !prefs.enabled)}
        <div class="divider"></div>
        ${mkSwitch('backupErrors', 'Respaldos pendientes en nube', 'Avisa si falla una sincronización de Asesor', prefs.backupErrors, !prefs.enabled)}
      </div>

      <div style="font-size:11px;color:var(--muted);line-height:1.45">
        <b>Nota multiplataforma:</b> En <b>APK Android</b> las alertas de 9:00 a.m., 10:00 a.m. y 6:00 p.m. suenan aunque la app esté cerrada. En <b>iOS / Web</b> con la app cerrada, usa <i>"Avisos app cerrada"</i> para activar el correo automático desde tu Google Apps Script (<code>instalarRecordatoriosHabiles</code>).
      </div>
    `;
  }

  function openNotificationsModal() {
    openModal(renderNotificationsModalHtml(_lastNotifPermState));
    void getNotificationPermissionState().then((perm) => {
      _lastNotifPermState = perm;
      const modalBody = document.getElementById('modalBody');
      const modalRoot = document.getElementById('modalRoot');
      if (modalBody && modalRoot && !modalRoot.classList.contains('hidden') && modalBody.innerHTML.includes('NOTIFICACIONES Y RECORDATORIOS')) {
        modalBody.innerHTML = renderNotificationsModalHtml(perm);
      }
    });
  }

  // ---------- Arranque ----------
  loadLocalData();
  applyTheme();
  void getNotificationPermissionState().then((perm) => {
    _lastNotifPermState = perm;
    void refreshAndroidScheduledNotifications();
  });
  setInterval(() => {
    void maybeRunScheduledMorningSync();
    maybeRunScheduledReminders();
  }, 60 * 1000);
  attachButtonClickSoundListener();
  const tabContentEl = document.getElementById('tabContent');
  if (tabContentEl) {
    tabContentEl.addEventListener('input', () => scheduleWorkspaceSave(260), true);
    tabContentEl.addEventListener('change', () => scheduleWorkspaceSave(120), true);
    tabContentEl.addEventListener(
      'scroll',
      () => {
        _lastTabScrollTop = tabContentEl.scrollTop;
        scheduleWorkspaceSave(400);
      },
      {passive: true},
    );
  }
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'hidden') saveWorkspaceSnapshotNow();
    else if (document.visibilityState === 'visible') {
      showPendingMorningSyncNotice();
      void maybeRunScheduledMorningSync();
      maybeRunScheduledReminders();
    }
  });
  window.addEventListener('pagehide', saveWorkspaceSnapshotNow);
  window.addEventListener('beforeunload', saveWorkspaceSnapshotNow);
  window.addEventListener('blur', saveWorkspaceSnapshotNow);
  document.addEventListener('pause', saveWorkspaceSnapshotNow);
  window.addEventListener('mdsuite:saveWorkspace', saveWorkspaceSnapshotNow);
  window.addEventListener('mdsuite:widgetAction', () => {
    void applyPendingWidgetNavigation();
  });
  document.addEventListener('resume', () => {
    syncDefaultDates(false);
    void applyPendingWidgetNavigation();
    syncAndroidWidget();
    showPendingMorningSyncNotice();
    void maybeRunScheduledMorningSync();
    maybeRunScheduledReminders();
    void refreshAndroidScheduledNotifications();
  });
  renderAuthOrApp();
  void maybeRunScheduledMorningSync();
  maybeRunScheduledReminders();
}
