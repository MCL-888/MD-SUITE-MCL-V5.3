/**
 * Helpers del módulo Asesor · Control de Entregas, Estatus, Excel y Apps Script (Google Sheets + Respaldo 9:00 p.m.)
 */

export type AsesorStatus =
  | 'NUEVO'
  | 'ENVIADO'
  | 'PAGADO'
  | 'PLAN_PISO'
  | 'PAQUETERIA_ENVIADA'
  | 'REVISAR'
  | 'CANCELADO';

export interface AsesorLedgerRow {
  seq: number;
  docKey: string;
  docNumber: string;
  serie: string;
  clientCode: string;
  clientName: string;
  branch: string;
  docDate: string; // YYYY-MM-DD
  amount: number;
  reference: string;
  status: AsesorStatus;
  statusOrigin: 'AUTO' | 'MANUAL';
  sentClientAt: string; // ISO string
  paySentAt: string; // ISO string
  payMethod: string;
  finConfirmed: boolean;
  finCutDate: string; // YYYY-MM-DD
  finConfirmAt: string; // ISO string
  factura: string;
  finRef: string;
  guide: string;
  carrier: string;
  guideDate: string; // YYYY-MM-DD
  notes: string;
  updatedAt: string; // ISO string
  editedIn: 'APP' | 'NUBE';
}

export interface AsesorStatusMetaItem {
  key: AsesorStatus;
  label: string;
  shortLabel: string;
  badgeCls: string;
  barColor: string;
  autoRank: number; // >0 for auto progression
  isManual: boolean;
}

export const ASESOR_STATUS_ORDER: AsesorStatus[] = [
  'NUEVO',
  'ENVIADO',
  'PAGADO',
  'PAQUETERIA_ENVIADA',
  'PLAN_PISO',
  'REVISAR',
  'CANCELADO',
];

export const ASESOR_STATUS_META: Record<AsesorStatus, AsesorStatusMetaItem> = {
  NUEVO: {
    key: 'NUEVO',
    label: 'Nuevo',
    shortLabel: 'Nuevo',
    badgeCls: 'b-neutral',
    barColor: '#64748B',
    autoRank: 1,
    isManual: false,
  },
  ENVIADO: {
    key: 'ENVIADO',
    label: 'Enviado',
    shortLabel: 'Enviado',
    badgeCls: 'b-info',
    barColor: '#0B5ED7',
    autoRank: 2,
    isManual: false,
  },
  PAGADO: {
    key: 'PAGADO',
    label: 'Pagado',
    shortLabel: 'Pagado',
    badgeCls: 'b-ok',
    barColor: '#16A34A',
    autoRank: 3,
    isManual: false,
  },
  PAQUETERIA_ENVIADA: {
    key: 'PAQUETERIA_ENVIADA',
    label: 'Paquetería enviada',
    shortLabel: 'Paq. enviada',
    badgeCls: 'b-purple',
    barColor: '#7C3AED',
    autoRank: 4,
    isManual: false,
  },
  PLAN_PISO: {
    key: 'PLAN_PISO',
    label: 'Plan Piso / Línea de Crédito',
    shortLabel: 'Plan Piso',
    badgeCls: 'b-info',
    barColor: '#0891B2',
    autoRank: 0,
    isManual: true,
  },
  REVISAR: {
    key: 'REVISAR',
    label: 'Revisar',
    shortLabel: 'Revisar',
    badgeCls: 'b-warn',
    barColor: '#D97706',
    autoRank: 0,
    isManual: true,
  },
  CANCELADO: {
    key: 'CANCELADO',
    label: 'Cancelado',
    shortLabel: 'Cancelado',
    badgeCls: 'b-err',
    barColor: '#DC2626',
    autoRank: 0,
    isManual: true,
  },
};

export function normalizeAsesorStatus(raw: any): AsesorStatus {
  const s = String(raw || '')
    .trim()
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, '_');
  if (s === 'NUEVO') return 'NUEVO';
  if (s === 'ENVIADO') return 'ENVIADO';
  if (s === 'PAGADO' || s === 'COBRADO') return 'PAGADO';
  if (s.includes('PLAN_PISO') || s.includes('CREDITO') || s === 'PLANPISO') return 'PLAN_PISO';
  if (s.includes('PAQUETERIA')) return 'PAQUETERIA_ENVIADA';
  if (s.includes('REVIS')) return 'REVISAR';
  if (s.includes('CANCEL')) return 'CANCELADO';
  return 'NUEVO';
}

export function statusLabelFromKey(st: AsesorStatus): string {
  return ASESOR_STATUS_META[st]?.label || 'Nuevo';
}

export const ASESOR_MONTH_NAMES = [
  'Enero',
  'Febrero',
  'Marzo',
  'Abril',
  'Mayo',
  'Junio',
  'Julio',
  'Agosto',
  'Septiembre',
  'Octubre',
  'Noviembre',
  'Diciembre',
];

export const ASESOR_SHEET_HEADERS = [
  'Consecutivo',
  'Nº Documento',
  'Serie',
  'Código Cliente',
  'Cliente',
  'Sucursal',
  'Fecha Doc.',
  'Importe',
  'Referencia',
  'Estatus',
  'Origen Estatus',
  'Fecha Envío Cliente',
  'Fecha Envío Pago',
  'Horas Gen.→Pago (háb.)',
  'Vencida >48h',
  'Conf. Finanzas',
  'Fecha Conf. Finanzas',
  'Nº Factura',
  'Guía',
  'Paquetería',
  'Fecha Guía',
  'Horas Finanzas→Guía (háb.)',
  'Observaciones',
  'Última Modificación',
  'Editado En',
];

export function buildAsesorAppsScriptCode(token: string, advisorLabel = 'Asesor'): string {
  const safeToken = String(token || '').replace(/'/g, '');
  const safeAdvisor = String(advisorLabel || 'Asesor').replace(/'/g, '').trim() || 'Asesor';
  return `// =========================================================================
// MD SUITE MCL V5.3 · Google Sheets Control de Entregas + Respaldo 9:00 p.m.
// Pega este código en tu proyecto actual de Google Apps Script (sin borrar doGet).
// Luego: Implementar -> Administrar implementaciones -> Editar -> Nueva versión.
// Para activar el respaldo diario automático a las 9:00 p.m.:
//   Ejecuta UNA sola vez la función instalarRespaldoDiario9PM().
// =========================================================================

var MD_TOKEN = '${safeToken}';
var MD_BACKUP_FOLDER = 'MD_SUITE_RESPALDOS';
var MD_SNAPSHOT_FOLDER = 'Respaldos_Tablero';
var MD_SHEET_NAME = 'Control_Entregas_Asesor';
var MD_ADVISOR = '${safeAdvisor}';

function mdJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function mdGetFolder_(name, parent) {
  var src = parent || DriveApp;
  var it = src.getFoldersByName(name);
  return it.hasNext() ? it.next() : src.createFolder(name);
}

function mdGetOrCreateAsesorSheet_() {
  var folder = mdGetFolder_(MD_BACKUP_FOLDER);
  var files = folder.getFilesByName(MD_SHEET_NAME);
  var ss;
  if (files.hasNext()) {
    ss = SpreadsheetApp.openById(files.next().getId());
  } else {
    ss = SpreadsheetApp.create(MD_SHEET_NAME);
    var file = DriveApp.getFileById(ss.getId());
    folder.addFile(file);
    try { DriveApp.getRootFolder().removeFile(file); } catch (e) {}
  }

  var bd = ss.getSheetByName('BD_Entregas');
  if (!bd) {
    bd = ss.getSheets()[0];
    bd.setName('BD_Entregas');
    var headers = ${JSON.stringify(ASESOR_SHEET_HEADERS)};
    bd.getRange(1, 1, 1, headers.length).setValues([headers]);
    bd.getRange(1, 1, 1, headers.length)
      .setBackground('#091E3A')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold');
    bd.setFrozenRows(1);
    bd.getRange('H:H').setNumberFormat('$#,##0.00');
  }

  if (!ss.getSheetByName('TABLERO')) {
    var tb = ss.insertSheet('TABLERO', 0);
    mdBuildTableroSheet_(tb);
  }
  return ss;
}

function mdBuildTableroSheet_(tb) {
  var now = new Date();
  tb.getRange('A1:J1').merge().setValue('MD SUITE MCL V5.3  |  TABLERO DE CONTROL DE ENTREGAS')
    .setBackground('#091E3A').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(13);
  tb.getRange('A2:J2').merge().setValue(MD_ADVISOR.toUpperCase())
    .setBackground('#0B5ED7').setFontColor('#FFFFFF').setFontWeight('bold');
  tb.getRange('A4').setValue('MES:');
  tb.getRange('B4').setValue(now.getMonth() + 1).setBackground('#E0F2FE').setFontWeight('bold');
  tb.getRange('C4').setValue('AÑO:');
  tb.getRange('D4').setValue(now.getFullYear()).setBackground('#E0F2FE').setFontWeight('bold');
  tb.getRange('E4').setValue('HOY:');
  tb.getRange('F4').setFormula('=TODAY()').setNumberFormat('dd/mm/yyyy');
  tb.getRange('G4:J4').merge().setValue('Cambia Mes/Año en B4 y D4 para consultar cualquier periodo');

  tb.getRange('A6:D6').merge().setValue('1. RESUMEN EJECUTIVO DEL MES').setBackground('#102E56').setFontColor('#FFFFFF').setFontWeight('bold');
  tb.getRange('A7:D7').setValues([['Indicador', 'Entregas', 'Monto ($ MXN)', '% del Total']]).setFontWeight('bold').setBackground('#EEF2F7');
  tb.getRange('A8').setValue('Total Entregas del Mes');
  var dtExpr = 'IF(ISNUMBER(BD_Entregas!G2:G5000),BD_Entregas!G2:G5000,IFERROR(DATEVALUE(BD_Entregas!G2:G5000),0))';
  tb.getRange('B8').setFormula('=SUMPRODUCT((MONTH(' + dtExpr + ')=B4)*(YEAR(' + dtExpr + ')=D4)*(BD_Entregas!B2:B5000<>""))');
  tb.getRange('C8').setFormula('=SUMPRODUCT((MONTH(' + dtExpr + ')=B4)*(YEAR(' + dtExpr + ')=D4)*(BD_Entregas!B2:B5000<>"")*(IFERROR(VALUE(BD_Entregas!H2:H5000),0)))');
  tb.getRange('D8').setFormula('=IF(C8=0,0,1)');

  var kpiDefs = [
    ['Pagadas / Confirmadas', 'Pagado', 9],
    ['Paquetería enviada', 'Paquetería enviada', 10],
    ['Plan Piso / Línea de Crédito', 'Plan Piso / Línea de Crédito', 11],
    ['Canceladas', 'Cancelado', 12]
  ];
  kpiDefs.forEach(function(k) {
    tb.getRange('A' + k[2]).setValue(k[0]);
    tb.getRange('B' + k[2]).setFormula('=SUMPRODUCT((MONTH(' + dtExpr + ')=B4)*(YEAR(' + dtExpr + ')=D4)*(BD_Entregas!J2:J5000="' + k[1] + '"))');
    tb.getRange('C' + k[2]).setFormula('=SUMPRODUCT((MONTH(' + dtExpr + ')=B4)*(YEAR(' + dtExpr + ')=D4)*(BD_Entregas!J2:J5000="' + k[1] + '")*(IFERROR(VALUE(BD_Entregas!H2:H5000),0)))');
    tb.getRange('D' + k[2]).setFormula('=IF($C$8=0,0,C' + k[2] + '/$C$8)');
  });
  tb.getRange('A13').setValue('Vencidas (>48h hábiles)');
  tb.getRange('B13').setFormula('=SUMPRODUCT((MONTH(' + dtExpr + ')=B4)*(YEAR(' + dtExpr + ')=D4)*(BD_Entregas!O2:O5000="SÍ"))');
  tb.getRange('C13').setFormula('=SUMPRODUCT((MONTH(' + dtExpr + ')=B4)*(YEAR(' + dtExpr + ')=D4)*(BD_Entregas!O2:O5000="SÍ")*(IFERROR(VALUE(BD_Entregas!H2:H5000),0)))');
  tb.getRange('D13').setFormula('=IF($C$8=0,0,C13/$C$8)');
  tb.getRange('C8:C13').setNumberFormat('$#,##0.00');
  tb.getRange('D8:D13').setNumberFormat('0.0%');

  tb.getRange('A15:D15').merge().setValue('2. DESGLOSE POR ESTATUS OPERATIVO').setBackground('#102E56').setFontColor('#FFFFFF').setFontWeight('bold');
  tb.getRange('A16:D16').setValues([['Estatus', 'Entregas', 'Monto ($ MXN)', 'Participación']]).setFontWeight('bold').setBackground('#EEF2F7');
  var sts = ['Nuevo','Enviado','Pagado','Paquetería enviada','Plan Piso / Línea de Crédito','Revisar','Cancelado'];
  sts.forEach(function(st, i) {
    var r = 17 + i;
    tb.getRange('A' + r).setValue(st);
    tb.getRange('B' + r).setFormula('=SUMPRODUCT((MONTH(' + dtExpr + ')=B4)*(YEAR(' + dtExpr + ')=D4)*(BD_Entregas!J2:J5000="' + st + '"))');
    tb.getRange('C' + r).setFormula('=SUMPRODUCT((MONTH(' + dtExpr + ')=B4)*(YEAR(' + dtExpr + ')=D4)*(BD_Entregas!J2:J5000="' + st + '")*(IFERROR(VALUE(BD_Entregas!H2:H5000),0)))');
    tb.getRange('D' + r).setFormula('=IF($C$8=0,0,C' + r + '/$C$8)');
  });
  tb.getRange('C17:C23').setNumberFormat('$#,##0.00');
  tb.getRange('D17:D23').setNumberFormat('0.0%');

  tb.getRange('A25:C25').merge().setValue('3. EVOLUCIÓN MENSUAL (AÑO EN D4)').setBackground('#102E56').setFontColor('#FFFFFF').setFontWeight('bold');
  tb.getRange('A26:C26').setValues([['Mes', 'Entregas', 'Monto Neto (sin Cancelados)']]).setFontWeight('bold').setBackground('#EEF2F7');
  var meses = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'];
  meses.forEach(function(mn, i) {
    var r = 27 + i;
    tb.getRange('A' + r).setValue(mn);
    tb.getRange('B' + r).setFormula('=SUMPRODUCT((MONTH(' + dtExpr + ')=' + (i + 1) + ')*(YEAR(' + dtExpr + ')=$D$4)*(BD_Entregas!J2:J5000<>"Cancelado")*(BD_Entregas!B2:B5000<>""))');
    tb.getRange('C' + r).setFormula('=SUMPRODUCT((MONTH(' + dtExpr + ')=' + (i + 1) + ')*(YEAR(' + dtExpr + ')=$D$4)*(BD_Entregas!J2:J5000<>"Cancelado")*(IFERROR(VALUE(BD_Entregas!H2:H5000),0)))');
  });
  tb.getRange('C27:C38').setNumberFormat('$#,##0.00');

  tb.getRange('A41:J41').merge().setValue('4. BUSCADOR RÁPIDO (ESCRIBE Nº DE DOCUMENTO EN B42)').setBackground('#102E56').setFontColor('#FFFFFF').setFontWeight('bold');
  tb.getRange('A42').setValue('Nº Doc:').setFontWeight('bold');
  tb.getRange('B42').setBackground('#FEF3C7').setFontWeight('bold');
  tb.getRange('A43:J43').setValues([['Cliente','Sucursal','Fecha Doc.','Importe','Referencia','Estatus','Hrs Gen.→Pago','Nº Factura','Guía / Paq.','Observaciones']]).setFontWeight('bold').setBackground('#EEF2F7');
  var cols = ['E','F','G','H','I','J','N','R','S','W'];
  cols.forEach(function(c, i) {
    tb.getRange(44, i + 1).setFormula('=IF($B$42="","",IFERROR(INDEX(BD_Entregas!' + c + ':' + c + ',MATCH(TEXT($B$42,"@"),ARRAYFORMULA(TEXT(BD_Entregas!B:B,"@")),0)),"No encontrado"))');
  });
  tb.getRange('D44').setNumberFormat('$#,##0.00');
  tb.autoResizeColumns(1, 10);
}

function mdRowToObj_(arr) {
  return {
    seq: Number(arr[0]) || 0,
    docNumber: String(arr[1] || '').trim(),
    serie: String(arr[2] || '').trim(),
    clientCode: String(arr[3] || '').trim(),
    clientName: String(arr[4] || '').trim(),
    branch: String(arr[5] || '').trim(),
    docDate: String(arr[6] || '').trim(),
    amount: Number(arr[7]) || 0,
    reference: String(arr[8] || '').trim(),
    statusLabel: String(arr[9] || 'Nuevo').trim(),
    statusOrigin: String(arr[10] || 'AUTO').trim(),
    sentClientAt: String(arr[11] || '').trim(),
    paySentAt: String(arr[12] || '').trim(),
    payElapsedHours: arr[13] === '' ? '' : Number(arr[13]),
    overdue48h: String(arr[14] || '').trim(),
    finConfirmed: String(arr[15] || '').toUpperCase() === 'SÍ' || String(arr[15] || '').toUpperCase() === 'SI',
    finCutDate: String(arr[16] || '').trim(),
    factura: String(arr[17] || '').trim(),
    guide: String(arr[18] || '').trim(),
    carrier: String(arr[19] || '').trim(),
    guideDate: String(arr[20] || '').trim(),
    guideElapsedHours: arr[21] === '' ? '' : Number(arr[21]),
    notes: String(arr[22] || '').trim(),
    updatedAt: String(arr[23] || '').trim(),
    editedIn: String(arr[24] || 'APP').trim()
  };
}

function mdObjToRow_(o) {
  return [
    o.seq || 0,
    o.docNumber || '',
    o.serie || '',
    o.clientCode || '',
    o.clientName || '',
    o.branch || '',
    o.docDate || '',
    Number(o.amount) || 0,
    o.reference || '',
    o.statusLabel || 'Nuevo',
    o.statusOrigin || 'AUTO',
    o.sentClientAt || '',
    o.paySentAt || '',
    o.payElapsedHours === '' || o.payElapsedHours == null ? '' : Number(o.payElapsedHours),
    o.overdue48h ? 'SÍ' : 'NO',
    o.finConfirmed ? 'SÍ' : 'NO',
    o.finCutDate || '',
    o.factura || '',
    o.guide || '',
    o.carrier || '',
    o.guideDate || '',
    o.guideElapsedHours === '' || o.guideElapsedHours == null ? '' : Number(o.guideElapsedHours),
    o.notes || '',
    o.updatedAt || new Date().toISOString(),
    o.editedIn || 'APP'
  ];
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents || '{}');
    if (body.token !== MD_TOKEN) return mdJson_({ ok: false, error: 'Token invalido' });

    // 1) Respaldo de Concentrado de Envíos de Correo (.xlsx)
    if (body.action === 'uploadMailLog') {
      var folder = mdGetFolder_(MD_BACKUP_FOLDER);
      var fname = body.filename || 'Concentrado_Envios_Correo_MD.xlsx';
      var mime = body.mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      var blob = Utilities.newBlob(Utilities.base64Decode(body.base64 || ''), mime, fname);
      var files = folder.getFilesByName(fname);
      var old = files.hasNext() ? files.next() : null;
      var created = folder.createFile(blob);
      if (old) old.setTrashed(true);
      return mdJson_({ ok: true, fileId: created.getId(), url: created.getUrl(), updatedAt: new Date().toISOString() });
    }

    // 2) Sincronización bidireccional acumulativa (Control de Entregas - nunca borra filas)
    if (body.action === 'syncAsesorLedger') {
      var lock = LockService.getScriptLock();
      lock.waitLock(25000);
      try {
        var ss = mdGetOrCreateAsesorSheet_();
        var bd = ss.getSheetByName('BD_Entregas');
        var lastRow = bd.getLastRow();
        var colCount = 25;
        var existingRows = lastRow > 1 ? bd.getRange(2, 1, lastRow - 1, colCount).getValues() : [];
        var mapByDoc = {};
        var orderedKeys = [];
        var maxSeq = 0;

        existingRows.forEach(function(arr, idx) {
          var obj = mdRowToObj_(arr);
          var key = String(obj.docNumber || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
          if (!key) return;
          if (obj.seq > maxSeq) maxSeq = obj.seq;
          mapByDoc[key] = { idx: idx, obj: obj };
          orderedKeys.push(key);
        });

        var incoming = Array.isArray(body.rows) ? body.rows : [];
        var added = 0;
        var updatedFromApp = 0;
        var updatedFromCloud = 0;

        incoming.forEach(function(inc) {
          var key = String(inc.docNumber || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
          if (!key) return;
          if (!mapByDoc[key]) {
            maxSeq++;
            inc.seq = inc.seq && inc.seq > 0 ? inc.seq : maxSeq;
            if (inc.seq > maxSeq) maxSeq = inc.seq;
            var newRow = mdObjToRow_(inc);
            existingRows.push(newRow);
            mapByDoc[key] = { idx: existingRows.length - 1, obj: mdRowToObj_(newRow) };
            orderedKeys.push(key);
            added++;
          } else {
            var cur = mapByDoc[key];
            var cloudTs = new Date(cur.obj.updatedAt || 0).getTime() || 0;
            var appTs = new Date(inc.updatedAt || 0).getTime() || 0;
            if (appTs >= cloudTs) {
              inc.seq = cur.obj.seq || inc.seq;
              existingRows[cur.idx] = mdObjToRow_(inc);
              cur.obj = mdRowToObj_(existingRows[cur.idx]);
              updatedFromApp++;
            } else {
              updatedFromCloud++;
            }
          }
        });

        if (existingRows.length > 0) {
          bd.getRange(2, 1, existingRows.length, colCount).setValues(existingRows);
        }

        var merged = existingRows.map(mdRowToObj_);
        return mdJson_({
          ok: true,
          url: ss.getUrl(),
          sheetName: MD_SHEET_NAME,
          rows: merged,
          added: added,
          updatedFromApp: updatedFromApp,
          updatedFromCloud: updatedFromCloud,
          updatedAt: new Date().toISOString()
        });
      } finally {
        lock.releaseLock();
      }
    }

    // 3) Respaldo congelado manual inmediato
    if (body.action === 'backupAsesorNow') {
      var res = createDailyAsesorBackupSnapshot();
      return mdJson_(res);
    }

    return mdJson_({ ok: false, error: 'Accion no soportada' });
  } catch (err) {
    return mdJson_({ ok: false, error: String(err) });
  }
}

// Si editas cualquier celda en BD_Entregas desde la nube, se actualiza automáticamente su fecha para sincronizar con la app
function mdOnAsesorEdit(e) {
  try {
    if (!e || !e.range) return;
    var sh = e.range.getSheet();
    if (sh.getName() !== 'BD_Entregas') return;
    var row = e.range.getRow();
    var col = e.range.getColumn();
    if (row < 2 || col >= 24) return;
    if (col === 10) sh.getRange(row, 11).setValue('MANUAL');
    sh.getRange(row, 24).setValue(new Date().toISOString());
    sh.getRange(row, 25).setValue('NUBE');
  } catch (err) {}
}

// Ejecuta una copia congelada diaria dentro de MD_SUITE_RESPALDOS / Respaldos_Tablero
function createDailyAsesorBackupSnapshot() {
  var baseFolder = mdGetFolder_(MD_BACKUP_FOLDER);
  var snapFolder = mdGetFolder_(MD_SNAPSHOT_FOLDER, baseFolder);
  var ss = mdGetOrCreateAsesorSheet_();
  var srcFile = DriveApp.getFileById(ss.getId());
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'America/Mexico_City', 'yyyy-MM-dd');
  var snapName = 'Respaldo_Tablero_' + stamp;
  var existing = snapFolder.getFilesByName(snapName);
  var oldSnap = existing.hasNext() ? existing.next() : null;
  var copy = srcFile.makeCopy(snapName, snapFolder);
  if (oldSnap) oldSnap.setTrashed(true);
  return {
    ok: true,
    backupName: snapName,
    backupUrl: copy.getUrl(),
    backupAt: new Date().toISOString()
  };
}

// Ejecutar UNA sola vez desde el editor de Apps Script para programar el respaldo diario a las 9:00 p.m.
function instalarRespaldoDiario9PM() {
  var ss = mdGetOrCreateAsesorSheet_();
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    var fn = t.getHandlerFunction();
    if (fn === 'createDailyAsesorBackupSnapshot' || fn === 'mdOnAsesorEdit') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('createDailyAsesorBackupSnapshot')
    .timeBased()
    .everyDays(1)
    .atHour(21)
    .create();
  ScriptApp.newTrigger('mdOnAsesorEdit')
    .forSpreadsheet(ss)
    .onEdit()
    .create();
  return 'Respaldo diario 9:00 p.m. y detección de ediciones en la nube activados.';
}`;
}

export interface AsesorExcelPayloadRow {
  seq: number;
  docNumber: string;
  serie: string;
  clientCode: string;
  clientName: string;
  branch: string;
  docDate: string;
  amount: number;
  reference: string;
  statusLabel: string;
  statusOrigin: string;
  sentClientAt: string;
  paySentAt: string;
  payElapsedHours: number | '';
  overdue48h: boolean;
  finConfirmed: boolean;
  finCutDate: string;
  factura: string;
  guide: string;
  carrier: string;
  guideDate: string;
  guideElapsedHours: number | '';
  notes: string;
  updatedAt: string;
  editedIn: string;
}

export function buildAsesorExcelWorkbook(
  xlsxLib: any,
  allRows: AsesorExcelPayloadRow[],
  selectedMonthKey: string,
  advisorLabel: string,
) {
  const [yStr, mStr] = String(selectedMonthKey || '').split('-');
  const selYear = Number(yStr) || new Date().getFullYear();
  const selMonth = Number(mStr) || new Date().getMonth() + 1;
  const monthRows = allRows.filter((r) => String(r.docDate || '').startsWith(`${selYear}-${String(selMonth).padStart(2, '0')}`));

  const totCount = monthRows.length;
  const totAmt = monthRows.reduce((s, r) => s + Number(r.amount || 0), 0);
  const pct = (part: number) => (totAmt > 0 ? `${((part / totAmt) * 100).toFixed(1)}%` : '0.0%');

  const countByLabel = (lbl: string) => {
    const sub = monthRows.filter((r) => r.statusLabel === lbl);
    return {count: sub.length, amount: sub.reduce((s, r) => s + Number(r.amount || 0), 0)};
  };
  const overdueRows = monthRows.filter((r) => r.overdue48h);
  const overdueAmt = overdueRows.reduce((s, r) => s + Number(r.amount || 0), 0);

  const summaryAoa: any[][] = [
    ['MD SUITE MCL V5.3  |  TABLERO DE CONTROL DE ENTREGAS'],
    [String(advisorLabel || 'ASESOR').toUpperCase()],
    [],
    ['MES:', selMonth, 'AÑO:', selYear, 'PERIODO:', `${ASESOR_MONTH_NAMES[selMonth - 1] || selMonth} ${selYear}`],
    [],
    ['1. RESUMEN EJECUTIVO DEL MES'],
    ['Indicador', 'Entregas', 'Monto ($ MXN)', '% del Total'],
    ['Total Entregas del Mes', totCount, totAmt, '100.0%'],
    ['Pagado', countByLabel('Pagado').count, countByLabel('Pagado').amount, pct(countByLabel('Pagado').amount)],
    ['Paquetería enviada', countByLabel('Paquetería enviada').count, countByLabel('Paquetería enviada').amount, pct(countByLabel('Paquetería enviada').amount)],
    ['Plan Piso / Línea de Crédito', countByLabel('Plan Piso / Línea de Crédito').count, countByLabel('Plan Piso / Línea de Crédito').amount, pct(countByLabel('Plan Piso / Línea de Crédito').amount)],
    ['Vencidas (>48h hábiles)', overdueRows.length, overdueAmt, pct(overdueAmt)],
    ['Canceladas', countByLabel('Cancelado').count, countByLabel('Cancelado').amount, pct(countByLabel('Cancelado').amount)],
    [],
    ['2. DESGLOSE POR ESTATUS OPERATIVO'],
    ['Estatus', 'Entregas', 'Monto ($ MXN)', 'Participación'],
    ...ASESOR_STATUS_ORDER.map((k) => {
      const lbl = ASESOR_STATUS_META[k].label;
      const d = countByLabel(lbl);
      return [lbl, d.count, d.amount, pct(d.amount)];
    }),
    [],
    [`3. EVOLUCIÓN MENSUAL ${selYear} (NETO SIN CANCELADOS)`],
    ['Mes', 'Entregas', 'Monto Neto ($ MXN)'],
    ...ASESOR_MONTH_NAMES.map((mn, i) => {
      const prefix = `${selYear}-${String(i + 1).padStart(2, '0')}`;
      const sub = allRows.filter((r) => String(r.docDate || '').startsWith(prefix) && r.statusLabel !== 'Cancelado');
      return [mn, sub.length, sub.reduce((s, r) => s + Number(r.amount || 0), 0)];
    }),
  ];

  const bdAoa: any[][] = [
    ASESOR_SHEET_HEADERS,
    ...allRows.map((r) => [
      r.seq,
      r.docNumber,
      r.serie,
      r.clientCode,
      r.clientName,
      r.branch,
      r.docDate,
      Number(r.amount) || 0,
      r.reference,
      r.statusLabel,
      r.statusOrigin,
      r.sentClientAt,
      r.paySentAt,
      r.payElapsedHours === '' ? '' : Number(r.payElapsedHours),
      r.overdue48h ? 'SÍ' : 'NO',
      r.finConfirmed ? 'SÍ' : 'NO',
      r.finCutDate,
      r.factura,
      r.guide,
      r.carrier,
      r.guideDate,
      r.guideElapsedHours === '' ? '' : Number(r.guideElapsedHours),
      r.notes,
      r.updatedAt,
      r.editedIn,
    ]),
  ];

  const wb = xlsxLib.utils.book_new();
  const wsSummary = xlsxLib.utils.aoa_to_sheet(summaryAoa);
  wsSummary['!cols'] = [{wch: 30}, {wch: 12}, {wch: 18}, {wch: 15}, {wch: 12}, {wch: 20}];
  xlsxLib.utils.book_append_sheet(wb, wsSummary, 'TABLERO');

  const wsBd = xlsxLib.utils.aoa_to_sheet(bdAoa);
  wsBd['!cols'] = [
    {wch: 10}, {wch: 14}, {wch: 11}, {wch: 12}, {wch: 32}, {wch: 18}, {wch: 12}, {wch: 14},
    {wch: 22}, {wch: 24}, {wch: 12}, {wch: 20}, {wch: 20}, {wch: 16}, {wch: 12}, {wch: 12},
    {wch: 14}, {wch: 14}, {wch: 20}, {wch: 16}, {wch: 12}, {wch: 18}, {wch: 28}, {wch: 22}, {wch: 10},
  ];
  xlsxLib.utils.book_append_sheet(wb, wsBd, 'BD_Entregas');

  return {
    wb,
    filename: `Control_Entregas_Asesor_${selYear}-${String(selMonth).padStart(2, '0')}.xlsx`,
  };
}
