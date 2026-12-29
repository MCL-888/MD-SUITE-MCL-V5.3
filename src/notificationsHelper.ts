import {Capacitor, registerPlugin} from '@capacitor/core';

export const NOTIF_PREFS_KEY = 'md5_notif_prefs';
export const NOTIF_FIRED_KEY = 'md5_notif_fired';

export interface NotificationPrefs {
  enabled: boolean;
  sync9am: boolean;
  noPurchase10am: boolean;
  guides6pm: boolean;
  overdue48h: boolean;
  pendingGuides: boolean;
  backupErrors: boolean;
  tasksDue: boolean;
}

export const DEFAULT_NOTIF_PREFS: NotificationPrefs = {
  enabled: true,
  sync9am: true,
  noPurchase10am: true,
  guides6pm: true,
  overdue48h: true,
  pendingGuides: true,
  backupErrors: true,
  tasksDue: true,
};

export type NotificationPermissionState = 'granted' | 'denied' | 'default' | 'unsupported';

interface LocalNotificationsPluginLike {
  checkPermissions(): Promise<{display?: string}>;
  requestPermissions(): Promise<{display?: string}>;
  schedule(options: {
    notifications: Array<{
      id: number;
      title: string;
      body: string;
      schedule?: {at: Date; allowWhileIdle?: boolean};
      extra?: Record<string, any>;
    }>;
  }): Promise<void>;
  getPending?(): Promise<{notifications?: Array<{id: number}>}>;
  cancel(options: {notifications: Array<{id: number}>}): Promise<void>;
}

const LocalNotifications = registerPlugin<LocalNotificationsPluginLike>('LocalNotifications');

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

export function getMexicoOfficialHolidays(year: number): Set<string> {
  const cached = mxHolidayCache.get(year);
  if (cached) return cached;
  const s = new Set<string>([
    `${year}-01-01`, // Año Nuevo
    nthMondayISO(year, 1, 1), // Constitución
    nthMondayISO(year, 2, 3), // Benito Juárez
    `${year}-05-01`, // Día del Trabajo
    `${year}-09-16`, // Independencia
    nthMondayISO(year, 10, 3), // Revolución
    `${year}-12-25`, // Navidad
  ]);
  if (year >= 2024 && (year - 2024) % 6 === 0) {
    s.add(`${year}-10-01`); // Transmisión del Poder Ejecutivo Federal
  }
  mxHolidayCache.set(year, s);
  return s;
}

export function isMxBusinessDay(date: Date = new Date()): boolean {
  const dow = date.getDay(); // 0=Dom .. 6=Sáb
  if (dow < 1 || dow > 5) return false;
  const iso = `${date.getFullYear()}-${pad2(date.getMonth() + 1)}-${pad2(date.getDate())}`;
  return !getMexicoOfficialHolidays(date.getFullYear()).has(iso);
}

export function getUpcomingBusinessDaySlots(hour: number, minute: number, count = 10): Date[] {
  const slots: Date[] = [];
  const now = new Date();
  const cursor = new Date(now.getFullYear(), now.getMonth(), now.getDate(), hour, minute, 0, 0);
  if (cursor.getTime() <= now.getTime() + 30_000) {
    cursor.setDate(cursor.getDate() + 1);
  }
  let guard = 0;
  while (slots.length < count && guard < 90) {
    guard++;
    if (isMxBusinessDay(cursor)) {
      slots.push(new Date(cursor.getTime()));
    }
    cursor.setDate(cursor.getDate() + 1);
  }
  return slots;
}

export function getNotifPrefs(): NotificationPrefs {
  try {
    const raw = localStorage.getItem(NOTIF_PREFS_KEY);
    if (!raw) return {...DEFAULT_NOTIF_PREFS};
    const parsed = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object') return {...DEFAULT_NOTIF_PREFS};
    return {
      enabled: typeof parsed.enabled === 'boolean' ? parsed.enabled : true,
      sync9am: typeof parsed.sync9am === 'boolean' ? parsed.sync9am : true,
      noPurchase10am: typeof parsed.noPurchase10am === 'boolean' ? parsed.noPurchase10am : true,
      guides6pm: typeof parsed.guides6pm === 'boolean' ? parsed.guides6pm : true,
      overdue48h: typeof parsed.overdue48h === 'boolean' ? parsed.overdue48h : true,
      pendingGuides: typeof parsed.pendingGuides === 'boolean' ? parsed.pendingGuides : true,
      backupErrors: typeof parsed.backupErrors === 'boolean' ? parsed.backupErrors : true,
      tasksDue: typeof parsed.tasksDue === 'boolean' ? parsed.tasksDue : true,
    };
  } catch {
    return {...DEFAULT_NOTIF_PREFS};
  }
}

export function saveNotifPrefs(partial: Partial<NotificationPrefs>): NotificationPrefs {
  const next: NotificationPrefs = {...getNotifPrefs(), ...partial};
  try {
    localStorage.setItem(NOTIF_PREFS_KEY, JSON.stringify(next));
  } catch {
    // ignore storage quota
  }
  return next;
}

export function getNotifFiredMap(): Record<string, string> {
  try {
    const raw = localStorage.getItem(NOTIF_FIRED_KEY);
    const parsed = raw ? JSON.parse(raw) : {};
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

export function markNotifFired(key: string, isoDate: string): void {
  try {
    const map = getNotifFiredMap();
    map[key] = isoDate;
    localStorage.setItem(NOTIF_FIRED_KEY, JSON.stringify(map));
  } catch {
    // ignore
  }
}

export function isAndroidNative(): boolean {
  try {
    return Capacitor.isNativePlatform() && Capacitor.getPlatform() === 'android';
  } catch {
    return false;
  }
}

export async function getNotificationPermissionState(): Promise<NotificationPermissionState> {
  if (isAndroidNative()) {
    try {
      const res = await LocalNotifications.checkPermissions();
      if (res?.display === 'granted') return 'granted';
      if (res?.display === 'denied') return 'denied';
      return 'default';
    } catch {
      return 'unsupported';
    }
  }
  if (typeof Notification === 'undefined') return 'unsupported';
  if (Notification.permission === 'granted') return 'granted';
  if (Notification.permission === 'denied') return 'denied';
  return 'default';
}

export async function requestNotificationPermission(): Promise<NotificationPermissionState> {
  if (isAndroidNative()) {
    try {
      const res = await LocalNotifications.requestPermissions();
      if (res?.display === 'granted') return 'granted';
      if (res?.display === 'denied') return 'denied';
      return 'default';
    } catch {
      return 'unsupported';
    }
  }
  if (typeof Notification === 'undefined') return 'unsupported';
  try {
    const res = await Notification.requestPermission();
    if (res === 'granted') return 'granted';
    if (res === 'denied') return 'denied';
    return 'default';
  } catch {
    return 'denied';
  }
}

export async function sendSystemNotification(payload: {
  title: string;
  body: string;
  tag?: string;
  tab?: string;
}): Promise<boolean> {
  const perm = await getNotificationPermissionState();
  if (perm !== 'granted') return false;

  if (isAndroidNative()) {
    try {
      const id = 9000 + (Math.floor(Date.now() / 1000) % 900);
      await LocalNotifications.schedule({
        notifications: [
          {
            id,
            title: payload.title,
            body: payload.body,
            schedule: {at: new Date(Date.now() + 1000), allowWhileIdle: true},
            extra: {tab: payload.tab || 'asesor'},
          },
        ],
      });
      return true;
    } catch {
      return false;
    }
  }

  // Prefer Service Worker showNotification (required on Android Chrome & iOS 16.4+ PWA)
  try {
    if (typeof navigator !== 'undefined' && 'serviceWorker' in navigator) {
      const reg = await navigator.serviceWorker.getRegistration();
      if (reg && typeof reg.showNotification === 'function') {
        await reg.showNotification(payload.title, {
          body: payload.body,
          tag: payload.tag || 'md-suite-alert',
          icon: 'pwa-192x192.png',
          badge: 'pwa-192x192.png',
          data: {url: payload.tab ? `./?tab=${encodeURIComponent(payload.tab)}` : './'},
        });
        return true;
      }
    }
  } catch {
    // fallback below
  }

  try {
    if (typeof Notification !== 'undefined') {
      new Notification(payload.title, {
        body: payload.body,
        tag: payload.tag || 'md-suite-alert',
        icon: 'pwa-192x192.png',
      });
      return true;
    }
  } catch {
    // blocked by browser
  }
  return false;
}

const SCHEDULED_IDS_BASE = {
  sync9am: 3000,
  noPurchase10am: 1000,
  guides6pm: 2000,
};

export async function scheduleAndroidBusinessNotifications(options: {
  prefs: NotificationPrefs;
  noPurchaseCount: number;
  todayGuidesCount: number;
  pendingGuidesCount: number;
}): Promise<boolean> {
  if (!isAndroidNative()) return false;
  try {
    // Cancel previously scheduled recurring business-day notifications
    const toCancel: Array<{id: number}> = [];
    for (let i = 0; i < 12; i++) {
      toCancel.push({id: SCHEDULED_IDS_BASE.noPurchase10am + i});
      toCancel.push({id: SCHEDULED_IDS_BASE.guides6pm + i});
      toCancel.push({id: SCHEDULED_IDS_BASE.sync9am + i});
    }
    try {
      await LocalNotifications.cancel({notifications: toCancel});
    } catch {
      // safe if none existed
    }

    if (!options.prefs.enabled) return true;
    const perm = await getNotificationPermissionState();
    if (perm !== 'granted') return false;

    const notifications: Array<{
      id: number;
      title: string;
      body: string;
      schedule: {at: Date; allowWhileIdle: boolean};
      extra: Record<string, any>;
    }> = [];

    if (options.prefs.sync9am) {
      const slots9 = getUpcomingBusinessDaySlots(9, 0, 10);
      slots9.forEach((dt, idx) => {
        notifications.push({
          id: SCHEDULED_IDS_BASE.sync9am + idx,
          title: 'MD SUITE · Revisión 9:00 a.m.',
          body: 'Abre la app para verificar tus cargas automáticas actualizadas de hoy.',
          schedule: {at: dt, allowWhileIdle: true},
          extra: {tab: 'cargas'},
        });
      });
    }

    if (options.prefs.noPurchase10am) {
      const slots10 = getUpcomingBusinessDaySlots(10, 0, 10);
      const body10 =
        options.noPurchaseCount > 0
          ? `Tienes ${options.noPurchaseCount} cliente${options.noPurchaseCount === 1 ? '' : 's'} sin compras registradas en el mes. Revisa tu seguimiento.`
          : 'Revisa en Ventas qué clientes aún no registran compras en el mes.';
      slots10.forEach((dt, idx) => {
        notifications.push({
          id: SCHEDULED_IDS_BASE.noPurchase10am + idx,
          title: 'MD SUITE · Clientes sin compras (10:00 a.m.)',
          body: body10,
          schedule: {at: dt, allowWhileIdle: true},
          extra: {tab: 'ventas'},
        });
      });
    }

    if (options.prefs.guides6pm) {
      const slots18 = getUpcomingBusinessDaySlots(18, 0, 10);
      const body18 =
        options.todayGuidesCount > 0
          ? `Recuerda enviar las ${options.todayGuidesCount} guía${options.todayGuidesCount === 1 ? '' : 's'} generada${options.todayGuidesCount === 1 ? '' : 's'} hoy a tus clientes.`
          : options.pendingGuidesCount > 0
            ? `Recuerda enviar las guías generadas a tus clientes. Hay ${options.pendingGuidesCount} entrega${options.pendingGuidesCount === 1 ? '' : 's'} en seguimiento.`
            : 'Recuerda enviar las guías de paquetería generadas hoy a tus clientes.';
      slots18.forEach((dt, idx) => {
        notifications.push({
          id: SCHEDULED_IDS_BASE.guides6pm + idx,
          title: 'MD SUITE · Enviar guías a clientes (6:00 p.m.)',
          body: body18,
          schedule: {at: dt, allowWhileIdle: true},
          extra: {tab: 'envios'},
        });
      });
    }

    if (notifications.length > 0) {
      await LocalNotifications.schedule({notifications});
    }
    return true;
  } catch {
    return false;
  }
}
