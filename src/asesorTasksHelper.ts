import {isMxBusinessDay} from './notificationsHelper';

export type AsesorTaskLinkType = 'CLIENTE' | 'MOTODRIVE';

export type AsesorTaskCategory =
  | 'COTIZACION'
  | 'PEDIDO'
  | 'COBRANZA'
  | 'LLAMADA'
  | 'ENVIO_PEDIDO'
  | 'PROMOCION'
  | 'DISCREPANCIA'
  | 'MOTODRIVE'
  | 'OTRO';

export type AsesorTaskPriority = 'ALTA' | 'MEDIA' | 'BAJA';

export type AsesorTaskStatus = 'PENDIENTE' | 'EN_PROCESO' | 'EN_ESPERA' | 'COMPLETADA' | 'CANCELADA';

export interface AsesorTask {
  id: string;
  seq: number;
  linkType: AsesorTaskLinkType;
  clientCode: string;
  clientName: string;
  category: AsesorTaskCategory;
  title: string;
  notes: string;
  priority: AsesorTaskPriority;
  status: AsesorTaskStatus;
  dueDate: string; // YYYY-MM-DD
  createdAt: string; // ISO
  completedAt: string; // ISO
  updatedAt: string; // ISO
  editedIn: 'APP' | 'NUBE';
  deleted?: boolean;
}

export interface TaskMetaItem {
  key: string;
  label: string;
  shortLabel: string;
  icon: string;
  color: string;
  badgeCls: string;
}

export const TASK_CATEGORY_ORDER: AsesorTaskCategory[] = [
  'COTIZACION',
  'PEDIDO',
  'COBRANZA',
  'LLAMADA',
  'ENVIO_PEDIDO',
  'PROMOCION',
  'DISCREPANCIA',
  'MOTODRIVE',
  'OTRO',
];

export const TASK_CATEGORY_META: Record<AsesorTaskCategory, TaskMetaItem> = {
  COTIZACION: {key: 'COTIZACION', label: 'Cotización', shortLabel: 'Cotiz.', icon: '📝', color: '#0B5ED7', badgeCls: 'b-info'},
  PEDIDO: {key: 'PEDIDO', label: 'Pedido', shortLabel: 'Pedido', icon: '🛒', color: '#0F766E', badgeCls: 'b-ok'},
  COBRANZA: {key: 'COBRANZA', label: 'Cobranza', shortLabel: 'Cobranza', icon: '💰', color: '#6D28D9', badgeCls: 'b-purple'},
  LLAMADA: {key: 'LLAMADA', label: 'Llamada', shortLabel: 'Llamada', icon: '📞', color: '#0891B2', badgeCls: 'b-info'},
  ENVIO_PEDIDO: {key: 'ENVIO_PEDIDO', label: 'Envío de pedido', shortLabel: 'Envío', icon: '🚚', color: '#0284C7', badgeCls: 'b-info'},
  PROMOCION: {key: 'PROMOCION', label: 'Promoción', shortLabel: 'Promo', icon: '📣', color: '#D97706', badgeCls: 'b-warn'},
  DISCREPANCIA: {key: 'DISCREPANCIA', label: 'Discrepancia', shortLabel: 'Discrep.', icon: '⚠️', color: '#DC2626', badgeCls: 'b-err'},
  MOTODRIVE: {key: 'MOTODRIVE', label: 'Motodrive', shortLabel: 'Motodrive', icon: '🏍️', color: '#1D4ED8', badgeCls: 'b-purple'},
  OTRO: {key: 'OTRO', label: 'Otro', shortLabel: 'Otro', icon: '📌', color: '#64748B', badgeCls: 'b-neutral'},
};

export const TASK_PRIORITY_ORDER: AsesorTaskPriority[] = ['ALTA', 'MEDIA', 'BAJA'];

export const TASK_PRIORITY_META: Record<AsesorTaskPriority, {label: string; color: string; badgeCls: string; rank: number}> = {
  ALTA: {label: 'Alta', color: '#DC2626', badgeCls: 'b-err', rank: 1},
  MEDIA: {label: 'Media', color: '#D97706', badgeCls: 'b-warn', rank: 2},
  BAJA: {label: 'Baja', color: '#64748B', badgeCls: 'b-neutral', rank: 3},
};

export const TASK_STATUS_ORDER: AsesorTaskStatus[] = [
  'PENDIENTE',
  'EN_PROCESO',
  'EN_ESPERA',
  'COMPLETADA',
  'CANCELADA',
];

export const TASK_STATUS_META: Record<AsesorTaskStatus, {label: string; badgeCls: string}> = {
  PENDIENTE: {label: 'Pendiente', badgeCls: 'b-warn'},
  EN_PROCESO: {label: 'En proceso', badgeCls: 'b-info'},
  EN_ESPERA: {label: 'En espera', badgeCls: 'b-purple'},
  COMPLETADA: {label: 'Completada', badgeCls: 'b-ok'},
  CANCELADA: {label: 'Cancelada', badgeCls: 'b-neutral'},
};

export const TASK_SHEET_HEADERS = [
  'Consecutivo',
  'ID Tarea',
  'Vínculo',
  'Código Cliente',
  'Cliente / Motodrive',
  'Categoría',
  'Título',
  'Prioridad',
  'Estatus',
  'Fecha Compromiso',
  'Fecha Creación',
  'Fecha Completada',
  'Notas',
  'Última Modificación',
  'Editado En',
  'Eliminada',
];

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

function toISODate(d: Date): string {
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

export function normalizeTaskCategory(raw: any): AsesorTaskCategory {
  const s = String(raw || '')
    .trim()
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, '_');
  if (s.includes('COTIZ')) return 'COTIZACION';
  if (s.includes('ENVIO')) return 'ENVIO_PEDIDO';
  if (s.includes('PEDID')) return 'PEDIDO';
  if (s.includes('COBR')) return 'COBRANZA';
  if (s.includes('LLAM')) return 'LLAMADA';
  if (s.includes('PROMO')) return 'PROMOCION';
  if (s.includes('DISCREP')) return 'DISCREPANCIA';
  if (s.includes('MOTO')) return 'MOTODRIVE';
  return 'OTRO';
}

export function normalizeTaskPriority(raw: any): AsesorTaskPriority {
  const s = String(raw || '').trim().toUpperCase();
  if (s.startsWith('ALT') || s === 'HIGH') return 'ALTA';
  if (s.startsWith('BAJ') || s === 'LOW') return 'BAJA';
  return 'MEDIA';
}

export function normalizeTaskStatus(raw: any): AsesorTaskStatus {
  const s = String(raw || '')
    .trim()
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, '_');
  if (s.includes('COMPLET') || s === 'DONE' || s === 'HECHA') return 'COMPLETADA';
  if (s.includes('PROCES')) return 'EN_PROCESO';
  if (s.includes('ESPER')) return 'EN_ESPERA';
  if (s.includes('CANCEL')) return 'CANCELADA';
  return 'PENDIENTE';
}

export function isTaskOpen(task: AsesorTask): boolean {
  return !task.deleted && task.status !== 'COMPLETADA' && task.status !== 'CANCELADA';
}

export function isTaskOverdue(task: AsesorTask, todayIso: string): boolean {
  if (!isTaskOpen(task)) return false;
  const due = String(task.dueDate || '').slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(due) && due < todayIso;
}

export function countBusinessDaysOverdue(dueIso: string, todayIso: string): number {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dueIso) || dueIso >= todayIso) return 0;
  const cursor = new Date(`${dueIso}T12:00:00`);
  const end = new Date(`${todayIso}T12:00:00`);
  if (Number.isNaN(cursor.getTime()) || Number.isNaN(end.getTime())) return 0;
  cursor.setDate(cursor.getDate() + 1);
  let days = 0;
  let guard = 0;
  while (cursor.getTime() <= end.getTime() && guard < 366) {
    guard++;
    if (isMxBusinessDay(cursor)) days++;
    cursor.setDate(cursor.getDate() + 1);
  }
  return days;
}

export function getNextMxBusinessDayISO(fromIso: string): string {
  const base = /^\d{4}-\d{2}-\d{2}$/.test(fromIso) ? new Date(`${fromIso}T12:00:00`) : new Date();
  base.setDate(base.getDate() + 1);
  let guard = 0;
  while (!isMxBusinessDay(base) && guard < 30) {
    guard++;
    base.setDate(base.getDate() + 1);
  }
  return toISODate(base);
}

export function getNextMondayISO(fromIso: string): string {
  const base = /^\d{4}-\d{2}-\d{2}$/.test(fromIso) ? new Date(`${fromIso}T12:00:00`) : new Date();
  const dow = base.getDay(); // 0=Dom .. 6=Sáb
  const add = dow === 0 ? 1 : 8 - dow;
  base.setDate(base.getDate() + add);
  return toISODate(base);
}

export function getWeekRangeISO(todayIso: string): {start: string; end: string} {
  const base = /^\d{4}-\d{2}-\d{2}$/.test(todayIso) ? new Date(`${todayIso}T12:00:00`) : new Date();
  const dow = base.getDay(); // 0=Dom .. 6=Sáb
  const diffToMon = dow === 0 ? -6 : 1 - dow;
  const mon = new Date(base);
  mon.setDate(base.getDate() + diffToMon);
  const sun = new Date(mon);
  sun.setDate(mon.getDate() + 6);
  return {start: toISODate(mon), end: toISODate(sun)};
}

export function classifyTaskForJornada(
  task: AsesorTask,
  todayIso: string,
): 'OVERDUE' | 'TODAY' | 'DONE_TODAY' | 'OTHER' {
  if (task.deleted) return 'OTHER';
  if (task.status === 'COMPLETADA' && String(task.completedAt || '').slice(0, 10) === todayIso) {
    return 'DONE_TODAY';
  }
  if (!isTaskOpen(task)) return 'OTHER';
  const due = String(task.dueDate || '').slice(0, 10);
  if (due && due < todayIso) return 'OVERDUE';
  if (due === todayIso) return 'TODAY';
  return 'OTHER';
}

export function sortTasksByPriorityAndDue(a: AsesorTask, b: AsesorTask): number {
  const dA = String(a.dueDate || '9999-12-31');
  const dB = String(b.dueDate || '9999-12-31');
  if (dA !== dB) return dA < dB ? -1 : 1;
  const pA = TASK_PRIORITY_META[a.priority]?.rank || 9;
  const pB = TASK_PRIORITY_META[b.priority]?.rank || 9;
  if (pA !== pB) return pA - pB;
  return (Number(a.seq) || 0) - (Number(b.seq) || 0);
}

export function buildJornadaClipboardText(
  todayIso: string,
  overdue: AsesorTask[],
  today: AsesorTask[],
  doneToday: AsesorTask[],
  advisorName: string,
  formatDMY: (iso: string) => string,
): string {
  const lines: string[] = [];
  lines.push(`*Jornada de Hoy · ${formatDMY(todayIso)}*`);
  lines.push(`Asesor: ${advisorName}`);
  lines.push(`Resumen: ${overdue.length} vencidas · ${today.length} para hoy · ${doneToday.length} completadas`);

  const fmtItem = (t: AsesorTask, prefix = '•') => {
    const cat = TASK_CATEGORY_META[t.category];
    const who = t.linkType === 'MOTODRIVE' ? 'Motodrive' : t.clientName || t.clientCode || 'Sin cliente';
    const prio = t.priority === 'ALTA' ? ' [ALTA]' : '';
    return `${prefix} ${cat.icon} *${t.title}*${prio} — ${who} (${cat.label})`;
  };

  if (overdue.length) {
    lines.push('', `*⚠️ Vencidas (${overdue.length}):*`);
    overdue.forEach((t) => {
      const delay = countBusinessDaysOverdue(t.dueDate, todayIso);
      lines.push(`${fmtItem(t, '•')} · ${delay > 0 ? `${delay} d. háb. atraso` : formatDMY(t.dueDate)}`);
    });
  }
  if (today.length) {
    lines.push('', `*📅 Pendientes de hoy (${today.length}):*`);
    today.forEach((t) => lines.push(fmtItem(t)));
  }
  if (doneToday.length) {
    lines.push('', `*✅ Completadas hoy (${doneToday.length}):*`);
    doneToday.forEach((t) => lines.push(fmtItem(t, '✓')));
  }
  return lines.join('\n');
}
