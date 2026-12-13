import {
  AlertCircle,
  AlertTriangle,
  Archive,
  Banknote,
  BookOpenCheck,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Cloud,
  CloudOff,
  Coffee,
  Cookie,
  CupSoda,
  Download,
  Droplets,
  Eraser,
  FileJson,
  FileSpreadsheet,
  FolderOpen,
  History,
  Lock,
  LockOpen,
  LogOut,
  Mail,
  MessageCircle,
  Milk,
  Minus,
  Package,
  Palette,
  Pencil,
  Plus,
  Printer,
  RefreshCw,
  RotateCcw,
  Sandwich,
  Save,
  Search,
  ShieldCheck,
  Smartphone,
  Tags,
  Ticket,
  Trash2,
  Upload,
  UserPlus,
  Users,
  UtensilsCrossed,
  Wallet,
  X,
} from 'lucide-react';
import { AnimatePresence, motion } from 'motion/react';
import {
  CSSProperties,
  ChangeEvent,
  FormEvent,
  Fragment,
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import type * as ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';

// ============================================================================
// 1. TİPLER
// ============================================================================

export interface AuthUser {
  email: string | null;
  displayName?: string | null;
}

export interface Product {
  id: string;
  name: string;
  price: number;
  unit: string;
  previousPrice?: number;
  priceUpdatedAt?: string;
}

export interface Person {
  id: string;
  orderNo: number;
  name: string;
  phone: string;
  isArchived?: boolean;
  archivedAt?: string;
}

export interface LedgerLogEntry {
  id: string;
  timestamp: string;
  personId: string;
  productId: string;
  productName: string;
  deltaQty: number;
  unitPrice: number;
  totalAmount: number;
}

export interface PersonPeriodAccount {
  personId: string;
  carryOverBalance: number;
  quantities: Record<string, number>;
  productsTotalAmount: number;
  paidAmount: number;
  isClosed: boolean;
  closedAt?: string;
  logs: LedgerLogEntry[];
}

export interface Period {
  id: string;
  label: string;
  year: number;
  month: number;
  status: 'open' | 'closed';
  createdAt: string;
  closedAt?: string;
  accounts: Record<string, PersonPeriodAccount>;
  productsSnapshot: Product[];
}

export interface AppState {
  products: Product[];
  people: Person[];
  periods: Period[];
  activePeriodId: string;
  lastSavedAt: string;
  saveCount: number;
  rosterVersion?: number;
  catalogVersion?: number;
  authorizedEmails?: string[];
  lastWhatsAppSentByPerson?: Record<string, string>;
}

export type ActiveTab = 'ledger' | 'accounts' | 'people' | 'products' | 'history';

export interface DriveFileSummary {
  id: string;
  name: string;
  modifiedTime?: string;
}

type PendingModal =
  | { type: 'close-period' }
  | { type: 'reopen-period'; periodId: string; periodLabel: string }
  | { type: 'remove-person'; person: Person }
  | { type: 'remove-product'; product: Product }
  | { type: 'drive-enable-autosync' }
  | { type: 'drive-manual-save' }
  | { type: 'drive-new-snapshot' }
  | null;

// ============================================================================
// 2. BAŞLANGIÇ VERİLERİ VE 15'İNDEN 15'İNE DÖNEM HESAPLAMALARI
// ============================================================================

const TURKISH_MONTHS = [
  'Ocak',
  'Şubat',
  'Mart',
  'Nisan',
  'Mayıs',
  'Haziran',
  'Temmuz',
  'Ağustos',
  'Eylül',
  'Ekim',
  'Kasım',
  'Aralık',
];

const INITIAL_PRODUCTS: Product[] = [
  { id: 'prod-1', name: 'FİŞ', price: 750, unit: 'Adet' },
  { id: 'prod-2', name: 'KAVURMA', price: 150, unit: 'Porsiyon' },
  { id: 'prod-3', name: 'SUCUK', price: 120, unit: 'Porsiyon' },
  { id: 'prod-4', name: 'TOST', price: 80, unit: 'Adet' },
  { id: 'prod-5', name: 'MEYVELİ SODA', price: 25, unit: 'Şişe' },
  { id: 'prod-6', name: 'DÖNER', price: 80, unit: 'Porsiyon' },
  { id: 'prod-7', name: 'KÖFTE', price: 100, unit: 'Porsiyon' },
  { id: 'prod-8', name: 'KOLA', price: 30, unit: 'Kutu' },
  { id: 'prod-9', name: 'SU', price: 10, unit: 'Şişe' },
  { id: 'prod-10', name: 'AYRAN', price: 15, unit: 'Adet' },
  { id: 'prod-11', name: 'SADE SODA', price: 15, unit: 'Şişe' },
  { id: 'prod-12', name: 'FOTOKOPİ', price: 5, unit: 'Sayfa' },
];

const CURRENT_CATALOG_VERSION = 2;

const INITIAL_PEOPLE_DATA: { name: string; phone: string }[] = [
  { name: 'AHMET ÇELİK', phone: '5063321813' },
  { name: 'ALİ ÇATAK', phone: '5059127251' },
  { name: 'ALİ RIZA ARIK', phone: '5424390842' },
  { name: 'BEHZAT CEYLAN', phone: '5058455075' },
  { name: 'BEKİR FURKANCAN', phone: '5346735798' },
  { name: 'CANSU ERSOY', phone: '5541346754' },
  { name: 'EMİNE BİLGE ÜNSAL', phone: '5069723862' },
  { name: 'ERDİNÇ MAKAS', phone: '5544147262' },
  { name: 'FATİH KISMET', phone: '5384838025' },
  { name: 'FATİH YETİŞ', phone: '5375169300' },
  { name: 'H. OSMAN HARMANKAYA', phone: '5439136254' },
  { name: 'HAKAN CENGİZ', phone: '5372249466' },
  { name: 'İBRAHİM BUĞDAYCI', phone: '5075235418' },
  { name: 'İBRAHİM ÖNCEL', phone: '5057409798' },
  { name: 'KADİR KÜÇÜK', phone: '5335126690' },
  { name: 'KAYMAKAM', phone: '0000000000' },
  { name: 'KAYMAKAM BEY', phone: '5075504979' },
  { name: 'KEMAL AKKUŞ', phone: '5303400918' },
  { name: 'KORUMA OSMAN', phone: '5075504979' },
  { name: 'KORUMA RAMAZAN', phone: '5413272641' },
  { name: 'MEHMET KAYA', phone: '5352108318' },
  { name: 'MEHMET TÜRKOĞLU', phone: '5054018541' },
  { name: 'MEHMET YILMAZ', phone: '5353315284' },
  { name: 'MELEK İNCE', phone: '5052882223' },
  { name: 'MUSA TOKLU', phone: '5427299142' },
  { name: 'MUSTAFA HARMANKAYA', phone: '5364901915' },
  { name: 'MUSTAFA KÜÇÜK', phone: '0000000000' },
  { name: 'MUSTAFA SARI', phone: '5464841852' },
  { name: 'NAZIM ERTÜRK', phone: '5448665267' },
  { name: 'NEŞE USLU', phone: '5368529460' },
  { name: 'OĞUZ PEKGÖZ', phone: '5422364442' },
  { name: 'OKAN ESMER', phone: '5398576535' },
  { name: 'OKAN ÖZPULAT', phone: '5070856676' },
  { name: 'ÖZGE YENİLMEZ', phone: '5068803525' },
  { name: 'ÖZLEM BOSTANCI', phone: '5064929460' },
  { name: 'RAHİME ERTEN', phone: '5050246496' },
  { name: 'REMZİ TURHAN', phone: '5054560603' },
  { name: 'RIFAT KELEŞ', phone: '5453981417' },
  { name: 'SALİH AKKURT', phone: '5455283195' },
  { name: 'SEMANUR UĞURLUOĞLU', phone: '5458053039' },
  { name: 'SUZAN ÖZTÜRK', phone: '5071524374' },
  { name: 'SÜLEYMAN BİÇER', phone: '5058924027' },
  { name: 'SÜLEYMAN KIZIL', phone: '5443694043' },
  { name: 'SÜNDÜZ YALÇIN', phone: '5444376214' },
  { name: 'TUĞBA ÖZEN', phone: '5438971732' },
  { name: 'UMUT UTKU', phone: '5428984261' },
  { name: 'VEDAT ER', phone: '5457297113' },
  { name: 'YUNUS BEY', phone: '5554910223' },
];

const CURRENT_ROSTER_VERSION = 2;

function createInitialPeople(): Person[] {
  return INITIAL_PEOPLE_DATA.map((item, idx) => ({
    id: `person-${idx + 1}`,
    orderNo: idx + 1,
    name: item.name,
    phone: item.phone,
  }));
}

function createEmptyAccount(personId: string, carryOverBalance = 0): PersonPeriodAccount {
  return {
    personId,
    carryOverBalance,
    quantities: {},
    productsTotalAmount: 0,
    paidAmount: 0,
    isClosed: false,
    logs: [],
  };
}

function getNextYearMonth(year: number, month: number): { year: number; month: number } {
  if (month === 12) {
    return { year: year + 1, month: 1 };
  }
  return { year, month: month + 1 };
}

function getPeriodLabel(year: number, month: number): string {
  return `15 ${TURKISH_MONTHS[month - 1]} ${year}`;
}

function getPeriodId(year: number, month: number): string {
  return `${year}-${String(month).padStart(2, '0')}-15`;
}

function getCurrentCycleYearMonth(date: Date = new Date()): {
  year: number;
  month: number;
} {
  const year = date.getFullYear();
  const month = date.getMonth() + 1;
  const day = date.getDate();
  if (day > 15) {
    return getNextYearMonth(year, month);
  }
  return { year, month };
}

function getPeriodSortValue(period: Pick<Period, 'year' | 'month'>): number {
  return period.year * 12 + period.month;
}

function sortPeriodsChronologically(periods: Period[], descending = false): Period[] {
  return [...periods].sort((a, b) =>
    descending
      ? getPeriodSortValue(b) - getPeriodSortValue(a)
      : getPeriodSortValue(a) - getPeriodSortValue(b)
  );
}

function recalculateSubsequentCarryOvers(
  periods: Period[],
  changedPeriodId: string,
  people: Person[]
): Period[] {
  const sorted = sortPeriodsChronologically(periods, false);
  const changedIdx = sorted.findIndex((p) => p.id === changedPeriodId);
  if (changedIdx < 0 || changedIdx >= sorted.length - 1) {
    return sorted;
  }

  const updated = [...sorted];
  for (let i = changedIdx + 1; i < updated.length; i++) {
    const prevPeriod = updated[i - 1];
    const currPeriod = updated[i];
    const nextAccounts: Record<string, PersonPeriodAccount> = { ...currPeriod.accounts };

    const personIds = new Set<string>([
      ...people.map((p) => p.id),
      ...Object.keys(prevPeriod.accounts),
      ...Object.keys(currPeriod.accounts),
    ]);

    for (const personId of personIds) {
      const prevAccount = prevPeriod.accounts[personId];
      const prevTotals = getAccountTotals(prevAccount);
      const existingCurr =
        nextAccounts[personId] ?? createEmptyAccount(personId, prevTotals.remaining);
      nextAccounts[personId] = {
        ...existingCurr,
        carryOverBalance: prevTotals.remaining,
      };
    }

    updated[i] = {
      ...currPeriod,
      accounts: nextAccounts,
    };
  }

  return updated;
}

function createInitialState(): AppState {
  const now = new Date();
  const { year, month } = getCurrentCycleYearMonth(now);
  const periodId = getPeriodId(year, month);
  const people = createInitialPeople();
  const accounts: Record<string, PersonPeriodAccount> = {};

  for (const person of people) {
    accounts[person.id] = createEmptyAccount(person.id, 0);
  }

  const initialPeriod: Period = {
    id: periodId,
    label: getPeriodLabel(year, month),
    year,
    month,
    status: 'open',
    createdAt: now.toISOString(),
    accounts,
    productsSnapshot: [...INITIAL_PRODUCTS],
  };

  return {
    products: [...INITIAL_PRODUCTS],
    people,
    periods: [initialPeriod],
    activePeriodId: periodId,
    lastSavedAt: now.toISOString(),
    saveCount: 1,
    rosterVersion: CURRENT_ROSTER_VERSION,
    catalogVersion: CURRENT_CATALOG_VERSION,
    authorizedEmails: [PRIMARY_OWNER_EMAIL],
    lastWhatsAppSentByPerson: {},
  };
}

// ============================================================================
// 3. FORMATLAYICILAR VE HESAPLAMA YARDIMCILARI
// ============================================================================

function formatCurrency(amount: number): string {
  return (
    new Intl.NumberFormat('tr-TR', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    }).format(amount) + ' TL'
  );
}

function formatDateTime(iso: string): string {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return '—';
  return new Intl.DateTimeFormat('tr-TR', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
  }).format(date);
}

function normalizeTurkishPhone(rawPhone: string): string | null {
  let digits = rawPhone.replace(/\D/g, '');
  if (!digits || /^0+$/.test(digits)) return null;

  if (digits.startsWith('0090') && digits.length >= 14) {
    digits = digits.slice(2);
  }
  if (digits.length === 10 && digits.startsWith('5')) {
    return `90${digits}`;
  }
  if (digits.length === 11 && digits.startsWith('05')) {
    return `9${digits}`;
  }
  if (digits.length === 12 && digits.startsWith('905')) {
    return digits;
  }
  if (digits.length >= 10) {
    return digits;
  }
  return null;
}

function buildWhatsAppMessage(remainingBalance: number): string {
  return `Bu ayki hesabınız ${formatCurrency(remainingBalance)} tutar.`;
}

function buildWhatsAppUrl(phone: string, remainingBalance: number): string | null {
  const normalized = normalizeTurkishPhone(phone);
  if (!normalized) return null;
  const text = encodeURIComponent(buildWhatsAppMessage(remainingBalance));
  return `whatsapp://send?phone=${normalized}&text=${text}`;
}

function roundQty(value: number): number {
  if (!Number.isFinite(value)) return 0;
  return Math.round(value * 10000) / 10000;
}

function roundMoney(value: number): number {
  if (!Number.isFinite(value)) return 0;
  return Math.round(value * 100) / 100;
}

function formatQtyDisplay(qty: number): string {
  const rounded = roundQty(qty);
  return new Intl.NumberFormat('tr-TR', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 4,
  }).format(rounded);
}

function formatQtyForInput(qty: number): string {
  const rounded = roundQty(qty);
  return String(rounded).replace('.', ',');
}

function parseDecimalQtyInput(raw: string): number | null {
  const normalized = raw.trim().replace(/\s+/g, '').replace(',', '.');
  if (
    normalized === '' ||
    normalized === '.' ||
    normalized === '-' ||
    normalized === '+.'
  ) {
    return null;
  }
  const parsed = Number(normalized);
  if (!Number.isFinite(parsed) || parsed < 0) {
    return null;
  }
  return roundQty(parsed);
}

function isFisProduct(productName: string): boolean {
  const norm = normalizeProductSortText(productName);
  return /\bfis\b/.test(norm);
}

function recomputeAccountAggregatesFromLogs(logs: LedgerLogEntry[]): {
  quantities: Record<string, number>;
  productsTotalAmount: number;
} {
  const quantities: Record<string, number> = {};
  let productsTotalAmount = 0;

  for (const log of logs) {
    const nextQty = roundQty((quantities[log.productId] ?? 0) + log.deltaQty);
    if (nextQty > 0) {
      quantities[log.productId] = nextQty;
    } else {
      delete quantities[log.productId];
    }
    productsTotalAmount = roundMoney(productsTotalAmount + log.totalAmount);
  }

  return {
    quantities,
    productsTotalAmount: Math.max(0, productsTotalAmount),
  };
}

function sanitizeAccountLogs(logs: LedgerLogEntry[]): {
  logs: LedgerLogEntry[];
  changed: boolean;
} {
  if (!logs || logs.length === 0) {
    return { logs: [], changed: false };
  }

  const hasAnyNegative = logs.some((l) => l.deltaQty <= 0 || l.totalAmount < 0);
  if (!hasAnyNegative) {
    return { logs, changed: false };
  }

  // Kronolojik sırayla işleyerek eski negatif düzeltmeleri kendi pozitif girişlerinden düş;
  // karşılığı olmayan yetim negatif kayıtları tamamen temizle.
  const chronological = [...logs].sort(
    (a, b) => new Date(a.timestamp).getTime() - new Date(b.timestamp).getTime()
  );
  const cleanedChronological: LedgerLogEntry[] = [];

  for (const log of chronological) {
    if (log.deltaQty > 0 && log.totalAmount >= 0) {
      cleanedChronological.push({
        ...log,
        deltaQty: roundQty(log.deltaQty),
        totalAmount: roundMoney(log.totalAmount),
      });
      continue;
    }

    if (log.deltaQty < 0) {
      let toDeduct = Math.abs(log.deltaQty);
      for (let i = cleanedChronological.length - 1; i >= 0 && toDeduct > 0; i -= 1) {
        const prev = cleanedChronological[i];
        if (prev.productId !== log.productId || prev.deltaQty <= 0) continue;
        const take = Math.min(prev.deltaQty, toDeduct);
        const remainingQty = roundQty(prev.deltaQty - take);
        toDeduct = roundQty(toDeduct - take);
        if (remainingQty <= 0) {
          cleanedChronological.splice(i, 1);
        } else {
          cleanedChronological[i] = {
            ...prev,
            deltaQty: remainingQty,
            totalAmount: roundMoney(remainingQty * prev.unitPrice),
          };
        }
      }
    }
  }

  cleanedChronological.sort(
    (a, b) => new Date(b.timestamp).getTime() - new Date(a.timestamp).getTime()
  );

  return {
    logs: cleanedChronological,
    changed: true,
  };
}

function getAccountTotals(account?: PersonPeriodAccount): {
  carryOver: number;
  productsTotal: number;
  grossTotal: number;
  paid: number;
  remaining: number;
} {
  if (!account) {
    return {
      carryOver: 0,
      productsTotal: 0,
      grossTotal: 0,
      paid: 0,
      remaining: 0,
    };
  }
  const carryOver = roundMoney(account.carryOverBalance || 0);
  const productsTotal = roundMoney(account.productsTotalAmount || 0);
  const grossTotal = roundMoney(carryOver + productsTotal);
  const paid = roundMoney(account.paidAmount || 0);
  const remaining = roundMoney(grossTotal - paid);
  return { carryOver, productsTotal, grossTotal, paid, remaining };
}

function getLocalDateKey(dateInput: Date | string = new Date()): string {
  const date = typeof dateInput === 'string' ? new Date(dateInput) : dateInput;
  if (Number.isNaN(date.getTime())) return '';
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function getAccountTodayStats(
  account?: PersonPeriodAccount,
  todayKey: string = getLocalDateKey(new Date())
): {
  todayAmount: number;
  todayQuantities: Record<string, number>;
} {
  if (!account || !account.logs || account.logs.length === 0) {
    return { todayAmount: 0, todayQuantities: {} };
  }
  let todayAmount = 0;
  const todayQuantities: Record<string, number> = {};

  for (const log of account.logs) {
    if (getLocalDateKey(log.timestamp) === todayKey) {
      todayAmount = roundMoney(todayAmount + log.totalAmount);
      todayQuantities[log.productId] = roundQty(
        (todayQuantities[log.productId] ?? 0) + log.deltaQty
      );
    }
  }

  return { todayAmount, todayQuantities };
}

// ============================================================================
// 4. YEREL DEPOLAMA, YEDEKLEME VE EXCEL AKTARIMI
// ============================================================================

const STORAGE_KEY = 'esnaf_defteri_state_v1';
const DAILY_SESSION_KEY = 'esnaf_defteri_daily_session_v1';
const WHATSAPP_SENT_SESSION_KEY = 'esnaf_defteri_wa_sent_session_v1';
const THEME_STORAGE_KEY = 'esnaf_defteri_theme_v1';
const APP_LOGO_PATH = './assets/aistudio/image_e3d32ef4.png';
const PRIMARY_OWNER_EMAIL = 'hamza.alsac42@gmail.com';

type EntryMode = 'web' | 'mobile-whatsapp';

function detectMobileDevice(): boolean {
  if (typeof window === 'undefined') return false;
  const ua = typeof navigator !== 'undefined' ? navigator.userAgent || '' : '';
  const isMobileUa = /Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(ua);
  const isCoarsePointer =
    typeof window.matchMedia === 'function' &&
    window.matchMedia('(pointer: coarse)').matches;
  const isSmallViewport = window.innerWidth <= 768;
  return isMobileUa || (isCoarsePointer && window.innerWidth <= 1024) || isSmallViewport;
}

function loadWhatsAppSentSession(): Record<string, string> {
  try {
    const raw = localStorage.getItem(WHATSAPP_SENT_SESSION_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return {};
    const todayKey = getLocalDateKey(new Date());
    const result: Record<string, string> = {};
    let hadExpired = false;
    for (const [key, val] of Object.entries(parsed)) {
      if (typeof val === 'string') {
        if (getLocalDateKey(val) === todayKey) {
          result[key] = val;
        } else {
          hadExpired = true;
        }
      }
    }
    if (hadExpired) {
      if (Object.keys(result).length === 0) {
        localStorage.removeItem(WHATSAPP_SENT_SESSION_KEY);
      } else {
        localStorage.setItem(WHATSAPP_SENT_SESSION_KEY, JSON.stringify(result));
      }
    }
    return result;
  } catch {
    return {};
  }
}

function saveWhatsAppSentSession(map: Record<string, string>): void {
  try {
    localStorage.setItem(WHATSAPP_SENT_SESSION_KEY, JSON.stringify(map));
  } catch {
    // Ignore localStorage quota failures
  }
}

function clearWhatsAppSentSession(): void {
  try {
    localStorage.removeItem(WHATSAPP_SENT_SESSION_KEY);
  } catch {
    // Ignore localStorage errors
  }
}

interface DailySessionRecord {
  email: string;
  displayName: string | null;
  dateKey: string;
  entryMode?: EntryMode;
}

function saveDailySession(user: AuthUser, entryMode: EntryMode = 'web'): void {
  if (!user.email) return;
  try {
    const record: DailySessionRecord = {
      email: normalizeEmail(user.email),
      displayName: user.displayName ?? null,
      dateKey: getLocalDateKey(new Date()),
      entryMode,
    };
    localStorage.setItem(DAILY_SESSION_KEY, JSON.stringify(record));
  } catch {
    // Ignore localStorage quota failures
  }
}

function loadValidDailySession(
  state?: AppState | null
): { user: AuthUser; entryMode: EntryMode } | null {
  try {
    const raw = localStorage.getItem(DAILY_SESSION_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<DailySessionRecord>;
    if (!parsed.email || parsed.dateKey !== getLocalDateKey(new Date())) {
      localStorage.removeItem(DAILY_SESSION_KEY);
      return null;
    }
    if (!isEmailAuthorized(parsed.email, state ?? null)) {
      localStorage.removeItem(DAILY_SESSION_KEY);
      return null;
    }
    return {
      user: {
        email: parsed.email,
        displayName: parsed.displayName ?? null,
      },
      entryMode: parsed.entryMode === 'mobile-whatsapp' ? 'mobile-whatsapp' : 'web',
    };
  } catch {
    return null;
  }
}

function clearDailySession(): void {
  try {
    localStorage.removeItem(DAILY_SESSION_KEY);
  } catch {
    // Ignore localStorage errors
  }
}

type ThemeMotif =
  | 'filigree'
  | 'ledger'
  | 'diamond'
  | 'crosshatch'
  | 'blueprint'
  | 'dots'
  | 'tile'
  | 'chevron'
  | 'lines'
  | 'herringbone'
  | 'waves';

interface AppTheme {
  id: string;
  name: string;
  subtitle: string;
  patternLabel: string;
  fontFamily: string;
  fontLabel: string;
  motif: ThemeMotif;
  headerBg: string;
  headerPattern: string;
  headerBorder: string;
  canvasBg: string;
  canvasPattern: string;
  patternSize: string;
  surfaceHex: string;
  surfaceAltHex: string;
  cardBorderHex: string;
  accentHex: string;
  accentSoftHex: string;
  accentBorderHex: string;
  accentTextHex: string;
  logoBg: string;
  logoRing: string;
  logoFilter: string;
  swatchColors: [string, string, string];
}

const APP_THEMES: AppTheme[] = [
  {
    id: 'ha-lacivert-altin',
    name: 'HA Lacivert & Altın',
    subtitle: 'Logo uyumlu varsayılan tema',
    patternLabel: 'İnce Altın Çizgili',
    fontFamily: '"Plus Jakarta Sans", ui-sans-serif, system-ui, sans-serif',
    fontLabel: 'Plus Jakarta Sans',
    motif: 'filigree',
    headerBg: '#0b1528',
    headerPattern:
      'repeating-linear-gradient(135deg, rgba(212,175,55,0.08) 0px, rgba(212,175,55,0.08) 1px, transparent 1px, transparent 18px)',
    headerBorder: '#1e2f4f',
    canvasBg: '#f4f6fa',
    canvasPattern:
      'repeating-linear-gradient(135deg, rgba(11,21,40,0.03) 0px, rgba(11,21,40,0.03) 1px, transparent 1px, transparent 22px)',
    patternSize: '22px 22px',
    surfaceHex: '#fffefb',
    surfaceAltHex: '#f6f2e5',
    cardBorderHex: '#e2dac2',
    accentHex: '#b48618',
    accentSoftHex: '#fef9e7',
    accentBorderHex: '#e6ca7a',
    accentTextHex: '#785609',
    logoBg: '#0b1528',
    logoRing: '#d4af37',
    logoFilter: 'none',
    swatchColors: ['#0b1528', '#d4af37', '#f6f2e5'],
  },
  {
    id: 'zumrut-defter',
    name: 'Zümrüt & Krem Defter',
    subtitle: 'Klasik muhasebe defteri',
    patternLabel: 'Dikey Defter Sütunu',
    fontFamily: '"Manrope", ui-sans-serif, system-ui, sans-serif',
    fontLabel: 'Manrope',
    motif: 'ledger',
    headerBg: '#064e3b',
    headerPattern:
      'linear-gradient(90deg, rgba(255,255,255,0.06) 1px, transparent 1px)',
    headerBorder: '#065f46',
    canvasBg: '#eff6f1',
    canvasPattern:
      'linear-gradient(90deg, rgba(6,78,59,0.04) 1px, transparent 1px), linear-gradient(rgba(6,78,59,0.03) 1px, transparent 1px)',
    patternSize: '28px 28px',
    surfaceHex: '#fcfefd',
    surfaceAltHex: '#ebf5ef',
    cardBorderHex: '#c6e2d1',
    accentHex: '#047857',
    accentSoftHex: '#ecfdf5',
    accentBorderHex: '#a7f3d0',
    accentTextHex: '#065f46',
    logoBg: '#064e3b',
    logoRing: '#34d399',
    logoFilter: 'hue-rotate(92deg) saturate(1.08) brightness(1.04)',
    swatchColors: ['#064e3b', '#10b981', '#ebf5ef'],
  },
  {
    id: 'bordo-kadife',
    name: 'Bordo & Antik Pirinç',
    subtitle: 'Asil koyu yakut tonları',
    patternLabel: 'Elmas Kafes Deseni',
    fontFamily: '"Bricolage Grotesque", ui-sans-serif, system-ui, sans-serif',
    fontLabel: 'Bricolage Grotesque',
    motif: 'diamond',
    headerBg: '#4c0519',
    headerPattern:
      'repeating-linear-gradient(45deg, rgba(251,191,36,0.07) 0 1px, transparent 1px 16px), repeating-linear-gradient(-45deg, rgba(251,191,36,0.07) 0 1px, transparent 1px 16px)',
    headerBorder: '#881337',
    canvasBg: '#faf3f5',
    canvasPattern:
      'repeating-linear-gradient(45deg, rgba(136,19,55,0.035) 0 1px, transparent 1px 20px), repeating-linear-gradient(-45deg, rgba(136,19,55,0.035) 0 1px, transparent 1px 20px)',
    patternSize: '28px 28px',
    surfaceHex: '#fffcfd',
    surfaceAltHex: '#faedf1',
    cardBorderHex: '#ebcfd8',
    accentHex: '#9f1239',
    accentSoftHex: '#fff1f2',
    accentBorderHex: '#fecdd3',
    accentTextHex: '#881337',
    logoBg: '#4c0519',
    logoRing: '#f59e0b',
    logoFilter: 'hue-rotate(-45deg) saturate(1.18) brightness(1.02)',
    swatchColors: ['#4c0519', '#e11d48', '#faedf1'],
  },
  {
    id: 'bakir-atolye',
    name: 'Bakır & Kahve Atölye',
    subtitle: 'Sıcak zanaatkar dokusu',
    patternLabel: 'Keten Çapraz Doku',
    fontFamily: '"Outfit", ui-sans-serif, system-ui, sans-serif',
    fontLabel: 'Outfit',
    motif: 'crosshatch',
    headerBg: '#2c1810',
    headerPattern:
      'repeating-linear-gradient(0deg, rgba(245,158,11,0.06) 0 1px, transparent 1px 12px), repeating-linear-gradient(90deg, rgba(245,158,11,0.06) 0 1px, transparent 1px 12px)',
    headerBorder: '#4a2a1c',
    canvasBg: '#f9f4eb',
    canvasPattern:
      'repeating-linear-gradient(0deg, rgba(120,53,15,0.03) 0 1px, transparent 1px 18px), repeating-linear-gradient(90deg, rgba(120,53,15,0.03) 0 1px, transparent 1px 18px)',
    patternSize: '18px 18px',
    surfaceHex: '#fffdf9',
    surfaceAltHex: '#f6ede0',
    cardBorderHex: '#e7d5be',
    accentHex: '#b45309',
    accentSoftHex: '#fffbeb',
    accentBorderHex: '#fde68a',
    accentTextHex: '#92400e',
    logoBg: '#2c1810',
    logoRing: '#f59e0b',
    logoFilter: 'sepia(0.32) saturate(1.3) brightness(1.02)',
    swatchColors: ['#2c1810', '#d97706', '#f6ede0'],
  },
  {
    id: 'safir-mermer',
    name: 'Safir & Mimari Izgara',
    subtitle: 'Keskin kurumsal mavi',
    patternLabel: 'Mimari Plan Izgarası',
    fontFamily: '"IBM Plex Sans", ui-sans-serif, system-ui, sans-serif',
    fontLabel: 'IBM Plex Sans',
    motif: 'blueprint',
    headerBg: '#172554',
    headerPattern:
      'linear-gradient(rgba(147,197,253,0.08) 1px, transparent 1px), linear-gradient(90deg, rgba(147,197,253,0.08) 1px, transparent 1px)',
    headerBorder: '#1e3a8a',
    canvasBg: '#eef4fc',
    canvasPattern:
      'linear-gradient(rgba(29,78,216,0.04) 1px, transparent 1px), linear-gradient(90deg, rgba(29,78,216,0.04) 1px, transparent 1px)',
    patternSize: '24px 24px',
    surfaceHex: '#fcfdff',
    surfaceAltHex: '#eaf1fc',
    cardBorderHex: '#c7daf7',
    accentHex: '#1d4ed8',
    accentSoftHex: '#eff6ff',
    accentBorderHex: '#bfdbfe',
    accentTextHex: '#1e40af',
    logoBg: '#172554',
    logoRing: '#60a5fa',
    logoFilter: 'hue-rotate(15deg) saturate(1.15) brightness(1.06)',
    swatchColors: ['#172554', '#2563eb', '#eaf1fc'],
  },
  {
    id: 'antrasit-gumus',
    name: 'Antrasit & Gümüş',
    subtitle: 'Minimal metalik çelik',
    patternLabel: 'Mikro Nokta Matrisi',
    fontFamily: '"Public Sans", ui-sans-serif, system-ui, sans-serif',
    fontLabel: 'Public Sans',
    motif: 'dots',
    headerBg: '#18181b',
    headerPattern:
      'radial-gradient(rgba(255,255,255,0.12) 1px, transparent 1px)',
    headerBorder: '#27272a',
    canvasBg: '#f1f2f5',
    canvasPattern:
      'radial-gradient(rgba(24,24,27,0.08) 1px, transparent 1px)',
    patternSize: '18px 18px',
    surfaceHex: '#ffffff',
    surfaceAltHex: '#eceef2',
    cardBorderHex: '#d4d7df',
    accentHex: '#3f3f46',
    accentSoftHex: '#f4f4f5',
    accentBorderHex: '#d4d4d8',
    accentTextHex: '#27272a',
    logoBg: '#18181b',
    logoRing: '#a1a1aa',
    logoFilter: 'grayscale(0.95) contrast(1.12) brightness(1.08)',
    swatchColors: ['#18181b', '#71717a', '#eceef2'],
  },
  {
    id: 'turkuaz-cini',
    name: 'Turkuaz & Çini Mozaik',
    subtitle: 'Ferah Akdeniz serinliği',
    patternLabel: 'Geometrik Çini Kareleri',
    fontFamily: '"DM Sans", ui-sans-serif, system-ui, sans-serif',
    fontLabel: 'DM Sans',
    motif: 'tile',
    headerBg: '#0f3d3e',
    headerPattern:
      'linear-gradient(135deg, rgba(45,212,191,0.09) 25%, transparent 25%), linear-gradient(225deg, rgba(45,212,191,0.09) 25%, transparent 25%)',
    headerBorder: '#115e59',
    canvasBg: '#edf7f6',
    canvasPattern:
      'linear-gradient(135deg, rgba(15,118,110,0.035) 25%, transparent 25%), linear-gradient(225deg, rgba(15,118,110,0.035) 25%, transparent 25%)',
    patternSize: '26px 26px',
    surfaceHex: '#fbfffe',
    surfaceAltHex: '#e7f5f3',
    cardBorderHex: '#bfe4df',
    accentHex: '#0f766e',
    accentSoftHex: '#f0fdfa',
    accentBorderHex: '#99f6e4',
    accentTextHex: '#115e59',
    logoBg: '#0f3d3e',
    logoRing: '#2dd4bf',
    logoFilter: 'hue-rotate(135deg) saturate(1.1) brightness(1.05)',
    swatchColors: ['#0f3d3e', '#14b8a6', '#e7f5f3'],
  },
  {
    id: 'indigo-gece',
    name: 'İndigo & Lavanta',
    subtitle: 'Modern gece moru',
    patternLabel: 'Diyagonal Şerit Örgü',
    fontFamily: '"Sora", ui-sans-serif, system-ui, sans-serif',
    fontLabel: 'Sora',
    motif: 'chevron',
    headerBg: '#1e1b4b',
    headerPattern:
      'repeating-linear-gradient(60deg, rgba(165,180,252,0.08) 0 2px, transparent 2px 16px)',
    headerBorder: '#312e81',
    canvasBg: '#f1f1fa',
    canvasPattern:
      'repeating-linear-gradient(60deg, rgba(67,56,202,0.03) 0 1px, transparent 1px 20px)',
    patternSize: '24px 24px',
    surfaceHex: '#fdfcff',
    surfaceAltHex: '#eceefa',
    cardBorderHex: '#d0d4f4',
    accentHex: '#4338ca',
    accentSoftHex: '#eef2ff',
    accentBorderHex: '#c7d2fe',
    accentTextHex: '#3730a3',
    logoBg: '#1e1b4b',
    logoRing: '#818cf8',
    logoFilter: 'hue-rotate(-145deg) saturate(1.12) brightness(1.06)',
    swatchColors: ['#1e1b4b', '#6366f1', '#eceefa'],
  },
  {
    id: 'zeytin-tas',
    name: 'Zeytin & Doğal Taş',
    subtitle: 'Doğal mat kireçtaşı',
    patternLabel: 'Yatay Fiş Çizgileri',
    fontFamily: '"Nunito Sans", ui-sans-serif, system-ui, sans-serif',
    fontLabel: 'Nunito Sans',
    motif: 'lines',
    headerBg: '#273218',
    headerPattern:
      'repeating-linear-gradient(0deg, rgba(190,242,100,0.07) 0 1px, transparent 1px 14px)',
    headerBorder: '#3f5226',
    canvasBg: '#f4f6ee',
    canvasPattern:
      'repeating-linear-gradient(0deg, rgba(77,124,15,0.04) 0 1px, transparent 1px 26px)',
    patternSize: '26px 26px',
    surfaceHex: '#fefefb',
    surfaceAltHex: '#eff4e4',
    cardBorderHex: '#d5e1bb',
    accentHex: '#4d7c0f',
    accentSoftHex: '#f7fee7',
    accentBorderHex: '#d9f99d',
    accentTextHex: '#3f6212',
    logoBg: '#273218',
    logoRing: '#a3e635',
    logoFilter: 'hue-rotate(48deg) saturate(1.05) brightness(1.04)',
    swatchColors: ['#273218', '#65a30d', '#eff4e4'],
  },
  {
    id: 'mercan-kehribar',
    name: 'Kiremit & Kehribar',
    subtitle: 'Sıcak toprak ve güneş',
    patternLabel: 'Balıksırtı Çizgi',
    fontFamily: '"Rubik", ui-sans-serif, system-ui, sans-serif',
    fontLabel: 'Rubik',
    motif: 'herringbone',
    headerBg: '#431407',
    headerPattern:
      'repeating-linear-gradient(-45deg, rgba(251,146,60,0.08) 0 2px, transparent 2px 16px)',
    headerBorder: '#7c2d12',
    canvasBg: '#faf3ed',
    canvasPattern:
      'repeating-linear-gradient(-45deg, rgba(194,65,12,0.035) 0 1px, transparent 1px 18px)',
    patternSize: '22px 22px',
    surfaceHex: '#fffcf9',
    surfaceAltHex: '#faeee3',
    cardBorderHex: '#edd0b7',
    accentHex: '#c2410c',
    accentSoftHex: '#fff7ed',
    accentBorderHex: '#fed7aa',
    accentTextHex: '#9a3412',
    logoBg: '#431407',
    logoRing: '#fb923c',
    logoFilter: 'hue-rotate(-25deg) saturate(1.3) brightness(1.05)',
    swatchColors: ['#431407', '#ea580c', '#faeee3'],
  },
  {
    id: 'okyanus-petrol',
    name: 'Petrol & Çelik Mavisi',
    subtitle: 'Derin okyanus ve buz',
    patternLabel: 'İnce Dalga Şeritleri',
    fontFamily: '"Barlow", ui-sans-serif, system-ui, sans-serif',
    fontLabel: 'Barlow',
    motif: 'waves',
    headerBg: '#082f49',
    headerPattern:
      'repeating-linear-gradient(120deg, rgba(56,189,248,0.09) 0 1px, transparent 1px 15px)',
    headerBorder: '#0c4a6e',
    canvasBg: '#edf5fa',
    canvasPattern:
      'repeating-linear-gradient(120deg, rgba(3,105,161,0.035) 0 1px, transparent 1px 20px)',
    patternSize: '24px 24px',
    surfaceHex: '#fbfdff',
    surfaceAltHex: '#e7f3fa',
    cardBorderHex: '#c0dff1',
    accentHex: '#0369a1',
    accentSoftHex: '#f0f9ff',
    accentBorderHex: '#bae6fd',
    accentTextHex: '#075985',
    logoBg: '#082f49',
    logoRing: '#38bdf8',
    logoFilter: 'hue-rotate(155deg) saturate(1.12) brightness(1.06)',
    swatchColors: ['#082f49', '#0284c7', '#e7f3fa'],
  },
];

function getThemeById(themeId: string): AppTheme {
  return APP_THEMES.find((t) => t.id === themeId) ?? APP_THEMES[0];
}

function loadSavedThemeId(): string {
  try {
    const saved = localStorage.getItem(THEME_STORAGE_KEY);
    if (saved && APP_THEMES.some((t) => t.id === saved)) {
      return saved;
    }
  } catch {
    // Ignore storage read failure
  }
  return APP_THEMES[0].id;
}

function saveThemeId(themeId: string): void {
  try {
    localStorage.setItem(THEME_STORAGE_KEY, themeId);
  } catch {
    // Ignore storage write failure
  }
}

function normalizeEmail(email: string): string {
  return email.trim().toLowerCase();
}

function getAuthorizedEmails(state?: Pick<AppState, 'authorizedEmails'> | null): string[] {
  const set = new Set<string>([PRIMARY_OWNER_EMAIL]);
  for (const email of state?.authorizedEmails ?? []) {
    const normalized = normalizeEmail(email);
    if (normalized) set.add(normalized);
  }
  return Array.from(set);
}

function isEmailAuthorized(email: string | null | undefined, state?: AppState | null): boolean {
  if (!email) return false;
  const normalized = normalizeEmail(email);
  if (normalized === PRIMARY_OWNER_EMAIL) return true;

  if (state) {
    return getAuthorizedEmails(state).includes(normalized);
  }

  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<AppState>;
      return getAuthorizedEmails(parsed).includes(normalized);
    }
  } catch {
    // Ignore localStorage parse failures
  }
  return false;
}

function enforceSingleOpenPeriod(periods: Period[], preferredPeriodId?: string): Period[] {
  const openPeriods = periods.filter((p) => p.status === 'open');
  if (openPeriods.length <= 1) return periods;

  const keeperId =
    openPeriods.find((p) => p.id === preferredPeriodId)?.id ??
    openPeriods[openPeriods.length - 1].id;
  const nowIso = new Date().toISOString();

  return periods.map((p) =>
    p.id === keeperId || p.status !== 'open'
      ? p
      : {
          ...p,
          status: 'closed',
          closedAt: p.closedAt ?? nowIso,
        }
  );
}

function normalizeAndMigrateState(parsed: AppState): {
  state: AppState;
  changed: boolean;
} {
  const needsRosterMigration = (parsed.rosterVersion ?? 1) < CURRENT_ROSTER_VERSION;
  const needsCatalogMigration = (parsed.catalogVersion ?? 1) < CURRENT_CATALOG_VERSION;
  const nextPeople: Person[] = (needsRosterMigration ? createInitialPeople() : parsed.people).map(
    (person) => ({
      ...person,
      isArchived: Boolean(person.isArchived),
      archivedAt: person.isArchived ? person.archivedAt : undefined,
    })
  );
  const nextProducts = needsCatalogMigration ? [...INITIAL_PRODUCTS] : parsed.products;

  const nextLastWhatsAppByPerson: Record<string, string> = {
    ...(parsed.lastWhatsAppSentByPerson ?? {}),
  };

  let accountsSanitized = false;
  let activePeriodId = parsed.activePeriodId;
  const migratedPeriods = parsed.periods.map((period) => {
    let updatedPeriod = period;
    if (period.label.includes(' - ')) {
      const next = getNextYearMonth(period.year, period.month);
      const nextId = getPeriodId(next.year, next.month);
      if (activePeriodId === period.id) {
        activePeriodId = nextId;
      }
      updatedPeriod = {
        ...updatedPeriod,
        id: nextId,
        year: next.year,
        month: next.month,
        label: getPeriodLabel(next.year, next.month),
      };
    } else if (!period.label.startsWith('15 ')) {
      updatedPeriod = {
        ...updatedPeriod,
        label: getPeriodLabel(period.year, period.month),
      };
    }

    const sanitizedAccounts: Record<string, PersonPeriodAccount> = {};
    for (const [personId, acc] of Object.entries(updatedPeriod.accounts ?? {})) {
      const { whatsappSentAt: legacyWaSentAt, ...cleanAcc } = acc as PersonPeriodAccount & {
        whatsappSentAt?: string;
      };
      if (legacyWaSentAt) {
        const existingTs = nextLastWhatsAppByPerson[personId];
        if (
          !existingTs ||
          new Date(legacyWaSentAt).getTime() > new Date(existingTs).getTime()
        ) {
          nextLastWhatsAppByPerson[personId] = legacyWaSentAt;
        }
      }

      const rawLogs = Array.isArray(cleanAcc.logs) ? cleanAcc.logs : [];
      const { logs: sanitizedLogs, changed: logsChanged } = sanitizeAccountLogs(rawLogs);
      const hasLegacyOrCorruptTotals =
        logsChanged ||
        (cleanAcc.productsTotalAmount ?? 0) < 0 ||
        Object.values(cleanAcc.quantities ?? {}).some((q) => (q ?? 0) < 0) ||
        (sanitizedLogs.length === 0 && (cleanAcc.productsTotalAmount ?? 0) !== 0 &&
          Object.values(cleanAcc.quantities ?? {}).every((q) => (q ?? 0) <= 0));

      if (hasLegacyOrCorruptTotals || sanitizedLogs.length > 0) {
        const recomputed = recomputeAccountAggregatesFromLogs(sanitizedLogs);
        if (
          logsChanged ||
          Math.abs((cleanAcc.productsTotalAmount ?? 0) - recomputed.productsTotalAmount) > 0.009 ||
          cleanAcc.productsTotalAmount < 0
        ) {
          accountsSanitized = true;
        }
        sanitizedAccounts[personId] = {
          ...cleanAcc,
          logs: sanitizedLogs,
          quantities: recomputed.quantities,
          productsTotalAmount: recomputed.productsTotalAmount,
        };
      } else {
        sanitizedAccounts[personId] = {
          ...cleanAcc,
          logs: [],
          quantities: {},
          productsTotalAmount: 0,
        };
      }
    }

    if (needsRosterMigration) {
      for (const person of nextPeople) {
        if (!sanitizedAccounts[person.id]) {
          sanitizedAccounts[person.id] = createEmptyAccount(person.id, 0);
        }
      }
    }

    updatedPeriod = {
      ...updatedPeriod,
      accounts: sanitizedAccounts,
    };

    if (needsCatalogMigration && updatedPeriod.status === 'open') {
      updatedPeriod = {
        ...updatedPeriod,
        productsSnapshot: [...INITIAL_PRODUCTS],
      };
    }

    return updatedPeriod;
  });

  const authorizedEmails = getAuthorizedEmails(parsed);
  const sortedPeriods = sortPeriodsChronologically(migratedPeriods, false);
  const cascadedSanitizedPeriods =
    accountsSanitized && sortedPeriods.length > 1
      ? recalculateSubsequentCarryOvers(sortedPeriods, sortedPeriods[0].id, nextPeople)
      : sortedPeriods;
  const singleOpenPeriods = enforceSingleOpenPeriod(cascadedSanitizedPeriods, activePeriodId);

  const migratedState: AppState = {
    ...parsed,
    products: nextProducts,
    people: nextPeople,
    activePeriodId,
    periods: singleOpenPeriods,
    rosterVersion: CURRENT_ROSTER_VERSION,
    catalogVersion: CURRENT_CATALOG_VERSION,
    authorizedEmails,
    lastWhatsAppSentByPerson: nextLastWhatsAppByPerson,
  };

  return {
    state: migratedState,
    changed: needsRosterMigration || needsCatalogMigration || accountsSanitized,
  };
}

function loadAppState(): AppState {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) {
      const seeded = createInitialState();
      localStorage.setItem(STORAGE_KEY, JSON.stringify(seeded));
      return seeded;
    }
    const parsed = JSON.parse(raw) as AppState;
    if (
      !parsed ||
      !Array.isArray(parsed.products) ||
      !Array.isArray(parsed.people) ||
      !Array.isArray(parsed.periods) ||
      parsed.periods.length === 0
    ) {
      return createInitialState();
    }

    const { state: migratedState, changed } = normalizeAndMigrateState(parsed);
    if (changed) {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(migratedState));
    }

    return migratedState;
  } catch {
    return createInitialState();
  }
}

const CASH_PRODUCT_ID = 'cash-entry';

function getBusinessDataSignature(state: AppState): string {
  return JSON.stringify({
    products: state.products,
    people: state.people,
    periods: state.periods,
    activePeriodId: state.activePeriodId,
    authorizedEmails: state.authorizedEmails ?? [],
    lastWhatsAppSentByPerson: state.lastWhatsAppSentByPerson ?? {},
  });
}

function saveAppState(state: AppState): { savedAt: string; saveCount: number } {
  const now = new Date().toISOString();
  const nextSaveCount = (state.saveCount || 0) + 1;
  const payload: AppState = {
    ...state,
    lastSavedAt: now,
    saveCount: nextSaveCount,
  };
  localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
  return { savedAt: now, saveCount: nextSaveCount };
}

function downloadJsonBackup(state: AppState): void {
  const blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  const dateStamp = new Date().toISOString().slice(0, 10);
  link.href = url;
  link.download = `esnaf-defteri-yedek-${dateStamp}.json`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

function exportPeriodToExcel(period: Period, people: Person[], activeProducts: Product[]): void {
  const baseProducts =
    period.status === 'closed' && period.productsSnapshot.length > 0
      ? period.productsSnapshot
      : activeProducts;

  const products: Product[] = [...baseProducts];
  const seenIds = new Set(products.map((p) => p.id));

  for (const acc of Object.values(period.accounts)) {
    for (const log of acc.logs || []) {
      if (!seenIds.has(log.productId)) {
        seenIds.add(log.productId);
        products.push({
          id: log.productId,
          name:
            log.productId === CASH_PRODUCT_ID
              ? 'NAKİT'
              : `${log.productName} (Silinen)`,
          price: log.unitPrice,
          unit: log.productId === CASH_PRODUCT_ID ? 'TL' : 'Adet',
        });
      }
    }
  }

  const summaryRows = people.map((person) => {
    const account = period.accounts[person.id];
    const totals = getAccountTotals(account);

    const row: Record<string, string | number> = {
      'Sıra No': person.orderNo,
      'Ad Soyad': person.name,
      Telefon: person.phone || '-',
      'Devreden Bakiye (TL)': Number(totals.carryOver.toFixed(2)),
      'Dönem Ürün Tutarı (TL)': Number(totals.productsTotal.toFixed(2)),
      'Toplam Hesap (TL)': Number(totals.grossTotal.toFixed(2)),
      'Ödenen Tutar (TL)': Number(totals.paid.toFixed(2)),
      'Kalan Bakiye (TL)': Number(totals.remaining.toFixed(2)),
      Durum: period.status === 'closed' || account?.isClosed ? 'Kapalı' : 'Açık',
    };

    for (const product of products) {
      row[`${product.name} (${product.unit})`] = account?.quantities[product.id] ?? 0;
    }

    return row;
  });

  const personMap = new Map(people.map((p) => [p.id, p]));
  const allLogs = Object.values(period.accounts)
    .flatMap((acc) => acc.logs || [])
    .sort((a, b) => new Date(b.timestamp).getTime() - new Date(a.timestamp).getTime());

  const logRows = allLogs.map((log) => ({
    'Tarih / Saat': formatDateTime(log.timestamp),
    Kişi: personMap.get(log.personId)?.name ?? log.personId,
    Ürün: log.productName,
    'Değişim Adedi': log.deltaQty,
    'Birim Fiyat (TL)': Number(log.unitPrice.toFixed(2)),
    'Tutar (TL)': Number(log.totalAmount.toFixed(2)),
  }));

  const productRows = products.map((product, index) => ({
    Sıra: index + 1,
    'Ürün Adı': product.name,
    Birim: product.unit,
    'Birim Fiyat (TL)': Number(product.price.toFixed(2)),
  }));

  const workbook = XLSX.utils.book_new();

  const summarySheet = XLSX.utils.json_to_sheet(summaryRows);
  XLSX.utils.book_append_sheet(workbook, summarySheet, 'Cari Hesap Özeti');

  const logSheet = XLSX.utils.json_to_sheet(
    logRows.length > 0
      ? logRows
      : [{ Bilgi: 'Bu dönem için henüz ürün girişi kaydı bulunmamaktadır.' }]
  );
  XLSX.utils.book_append_sheet(workbook, logSheet, 'İşlem Geçmişi');

  const productSheet = XLSX.utils.json_to_sheet(productRows);
  XLSX.utils.book_append_sheet(workbook, productSheet, 'Ürün Fiyatları');

  XLSX.writeFile(workbook, `esnaf-defteri-${period.id}.xlsx`);
}

async function fetchLogoAsBase64(): Promise<string | null> {
  try {
    const response = await fetch(APP_LOGO_PATH);
    if (!response.ok) return null;
    const blob = await response.blob();
    return await new Promise<string | null>((resolve) => {
      const reader = new FileReader();
      reader.onloadend = () =>
        resolve(typeof reader.result === 'string' ? reader.result : null);
      reader.onerror = () => resolve(null);
      reader.readAsDataURL(blob);
    });
  } catch {
    return null;
  }
}

function normalizeProductSortText(name: string): string {
  return name
    .toLocaleLowerCase('tr-TR')
    .replace(/ç/g, 'c')
    .replace(/ğ/g, 'g')
    .replace(/ı/g, 'i')
    .replace(/ö/g, 'o')
    .replace(/ş/g, 's')
    .replace(/ü/g, 'u')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

function getProductSortRank(productName: string): number {
  const norm = normalizeProductSortText(productName);
  const padded = ` ${norm} `;

  if (/\bfis\b/.test(norm) || norm.includes('bilet') || norm.includes('kupon')) {
    return 0;
  }

  const drinkKeywords = [
    'soda',
    'maden suyu',
    'kola',
    'cola',
    'fanta',
    'sprite',
    'gazoz',
    'fruko',
    'yedigun',
    'pepsi',
    'ayran',
    'salgam',
    'kefir',
    'cay',
    'kahve',
    'nescafe',
    'neskafe',
    'espresso',
    'latte',
    'americano',
    'cappuccino',
    'mocha',
    'oralet',
    'salep',
    'sahlep',
    'limonata',
    'meyve suyu',
    'visne',
    'seftali',
    'portakal suyu',
    'icecek',
    'mesrubat',
    'ice tea',
    'fuse tea',
    'lipton',
    'soguk cay',
    'boza',
    'enerji',
    'redbull',
    'red bull',
    'smoothie',
    'milkshake',
    'ihlamur',
    'kusburnu',
    'adacayi',
    'nane limon',
    'sicak cikolata',
  ];

  if (
    padded.includes(' su ') ||
    padded.includes(' sut ') ||
    drinkKeywords.some((kw) => norm.includes(kw))
  ) {
    return 1;
  }

  const foodKeywords = [
    'kavurma',
    'sucuk',
    'tost',
    'doner',
    'kofte',
    'burger',
    'hamburger',
    'sandvic',
    'ekmek',
    'simit',
    'pogaca',
    'borek',
    'acma',
    'kruvasan',
    'gozleme',
    'pide',
    'lahmacun',
    'pizza',
    'manti',
    'corba',
    'pilav',
    'makarna',
    'salata',
    'yemek',
    'tabldot',
    'kahvalti',
    'yumurta',
    'omlet',
    'menemen',
    'patates',
    'tavuk',
    'balik',
    'sosis',
    'salam',
    'kasar',
    'peynir',
    'zeytin',
    'kumpir',
    'wrap',
    'tantuni',
    'kokorec',
    'durum',
    'kumru',
    'bazlama',
    'kek',
    'biskuvi',
    'cikolata',
    'gofret',
    'kraker',
    'kurabiye',
    'pasta',
    'tatli',
    'baklava',
    'sutlac',
    'puding',
    'dondurma',
    'cips',
    'cerez',
    'kuruyemis',
    'fistik',
    'findik',
    'ceviz',
    'badem',
    'waffle',
    'krep',
    'yiyecek',
    'atistirmalik',
  ];

  if (padded.includes(' et ') || foodKeywords.some((kw) => norm.includes(kw))) {
    return 2;
  }

  const photocopyKeywords = ['fotokopi', 'cikti', 'tarama', 'baski'];
  if (photocopyKeywords.some((kw) => norm.includes(kw))) {
    return 4;
  }

  return 3;
}

function sortProductsForDailyEntry(products: Product[]): Product[] {
  return [...products].sort((a, b) => {
    const rankDiff = getProductSortRank(a.name) - getProductSortRank(b.name);
    if (rankDiff !== 0) return rankDiff;
    return 0;
  });
}

async function exportDailyListToExcel(period: Period, people: Person[]): Promise<void> {
  const now = new Date();
  const printDateStr = new Intl.DateTimeFormat('tr-TR', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
  }).format(now);
  const dateStamp = getLocalDateKey(now);

  const monthName =
    period.month >= 1 && period.month <= 12
      ? TURKISH_MONTHS[period.month - 1]
      : period.label.replace(/^\d+\s+/, '').replace(/\s+\d{4}$/, '');
  const periodMonthYear = `${monthName} ${period.year}`.toLocaleUpperCase('tr-TR');

  const sortedPeople = [...people].sort((a, b) => a.orderNo - b.orderNo);
  const maxNameLength = sortedPeople.reduce(
    (max, person) => Math.max(max, person.name.trim().length),
    'AD SOYAD'.length
  );
  const nameColWidth = Math.max(14, Math.ceil(maxNameLength * 1.12) + 2);
  const notesColWidth = Math.max(40, 94 - 5.5 - nameColWidth);

  const ExcelImport = await import('exceljs');
  const ExcelModule = ExcelImport as unknown as {
    Workbook?: new () => import('exceljs').Workbook;
    default?: { Workbook?: new () => import('exceljs').Workbook };
  };
  const WorkbookCtor = ExcelModule.Workbook ?? ExcelModule.default?.Workbook;
  if (!WorkbookCtor) {
    throw new Error('Excel oluşturucu yüklenemedi.');
  }
  const workbook = new WorkbookCtor();
  workbook.creator = 'Esnaf Defteri';
  workbook.created = now;

  const sheet = workbook.addWorksheet('Günlük Liste', {
    views: [{ showGridLines: true }],
    pageSetup: {
      paperSize: 9,
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      horizontalCentered: true,
      verticalCentered: false,
      margins: {
        left: 0.25,
        right: 0.25,
        top: 0.25,
        bottom: 0.25,
        header: 0.1,
        footer: 0.1,
      },
    },
  });

  sheet.columns = [
    { key: 'orderNo', width: 5.5 },
    { key: 'name', width: nameColWidth },
    { key: 'notes', width: notesColWidth },
  ];

  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FF64748B' } },
    bottom: { style: 'thin', color: { argb: 'FF64748B' } },
    left: { style: 'thin', color: { argb: 'FF64748B' } },
    right: { style: 'thin', color: { argb: 'FF64748B' } },
  };

  sheet.mergeCells('A1:A2');
  sheet.mergeCells('B1:C1');
  sheet.mergeCells('B2:C2');

  const row1 = sheet.getRow(1);
  row1.height = 21;
  const row2 = sheet.getRow(2);
  row2.height = 19;

  const logoCell = sheet.getCell('A1');
  logoCell.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF0B1528' },
  };
  logoCell.border = {
    top: { style: 'medium', color: { argb: 'FF0B1528' } },
    left: { style: 'medium', color: { argb: 'FF0B1528' } },
    bottom: { style: 'medium', color: { argb: 'FFD4AF37' } },
    right: { style: 'thin', color: { argb: 'FFD4AF37' } },
  };

  const titleCell = sheet.getCell('B1');
  titleCell.value = 'ESNAF DEFTERİ · GÜNLÜK LİSTE';
  titleCell.font = {
    name: 'Calibri',
    size: 12,
    bold: true,
    color: { argb: 'FFFFFFFF' },
  };
  titleCell.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF0B1528' },
  };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  titleCell.border = {
    top: { style: 'medium', color: { argb: 'FF0B1528' } },
    right: { style: 'medium', color: { argb: 'FF0B1528' } },
  };

  const subTitleCell = sheet.getCell('B2');
  subTitleCell.value = `DÖNEM: ${periodMonthYear}   |   TARİH: ${printDateStr}`;
  subTitleCell.font = {
    name: 'Calibri',
    size: 10.5,
    bold: true,
    color: { argb: 'FF0B1528' },
  };
  subTitleCell.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFF6F2E5' },
  };
  subTitleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  subTitleCell.border = {
    bottom: { style: 'medium', color: { argb: 'FFD4AF37' } },
    right: { style: 'medium', color: { argb: 'FF0B1528' } },
  };

  const logoBase64 = await fetchLogoAsBase64();
  if (logoBase64) {
    const logoId = workbook.addImage({
      base64: logoBase64,
      extension: 'png',
    });
    sheet.addImage(logoId, {
      tl: { col: 0.14, row: 0.1 },
      ext: { width: 34, height: 34 },
    });
  }

  const headerRow = sheet.getRow(3);
  headerRow.height = 19;
  const headers = ['#', 'AD SOYAD', 'ALINAN ÜRÜNLER / ELLE NOT'];
  headers.forEach((text, index) => {
    const cell = headerRow.getCell(index + 1);
    cell.value = text;
    cell.font = {
      name: 'Calibri',
      size: 10,
      bold: true,
      color: { argb: 'FF0F172A' },
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFE2E8F0' },
    };
    cell.alignment = {
      vertical: 'middle',
      horizontal: index === 0 ? 'center' : 'left',
      indent: index === 0 ? 0 : 1,
    };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF334155' } },
      bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
      left: { style: 'thin', color: { argb: 'FF334155' } },
      right: { style: 'thin', color: { argb: 'FF334155' } },
    };
  });

  const extraBlankRows = 4;
  const totalDataRows = sortedPeople.length + extraBlankRows;
  const targetRowHeight = Math.max(
    15.5,
    Math.min(26, Math.floor(820 / Math.max(1, totalDataRows)))
  );

  sortedPeople.forEach((person, idx) => {
    const row = sheet.addRow([person.orderNo, person.name, '']);
    row.height = targetRowHeight;
    const isAlt = idx % 2 === 1;

    for (let col = 1; col <= 3; col += 1) {
      const cell = row.getCell(col);
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: col === 2,
        color: { argb: col === 1 ? 'FF475569' : 'FF0F172A' },
      };
      cell.alignment = {
        vertical: 'middle',
        horizontal: col === 1 ? 'center' : 'left',
        indent: col === 2 ? 1 : 0,
      };
      cell.border = thinBorder;
      if (isAlt) {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFF8FAFC' },
        };
      }
    }
  });

  for (let i = 0; i < extraBlankRows; i += 1) {
    const row = sheet.addRow(['', '', '']);
    row.height = targetRowHeight;
    const isAlt = (sortedPeople.length + i) % 2 === 1;
    for (let col = 1; col <= 3; col += 1) {
      const cell = row.getCell(col);
      cell.border = thinBorder;
      if (isAlt) {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFF8FAFC' },
        };
      }
    }
  }

  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = `esnaf-defteri-gunluk-liste-${dateStamp}.xlsx`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

async function exportMultiPeriodAccountsToExcel(
  periods: Period[],
  targetPeople: Person[],
  currentProducts: Product[],
  scopeLabel: string
): Promise<void> {
  if (targetPeople.length === 0) {
    throw new Error('Dışa aktarılacak kişi bulunamadı.');
  }

  const sortedPeriods = sortPeriodsChronologically(periods, false);
  const sortedPeople = [...targetPeople].sort((a, b) => a.orderNo - b.orderNo);

  const productMap = new Map<string, Product>();
  for (const prod of currentProducts) {
    productMap.set(prod.id, prod);
  }
  for (const period of sortedPeriods) {
    for (const snapProd of period.productsSnapshot ?? []) {
      if (!productMap.has(snapProd.id)) {
        productMap.set(snapProd.id, snapProd);
      }
    }
    for (const acc of Object.values(period.accounts ?? {})) {
      for (const log of acc.logs ?? []) {
        if (!productMap.has(log.productId)) {
          productMap.set(log.productId, {
            id: log.productId,
            name:
              log.productId === CASH_PRODUCT_ID
                ? 'NAKİT'
                : `${log.productName} (Silinen)`,
            price: log.unitPrice,
            unit: log.productId === CASH_PRODUCT_ID ? 'TL' : 'Adet',
          });
        }
      }
    }
  }

  const regularProducts = sortProductsForDailyEntry(
    Array.from(productMap.values()).filter((p) => p.id !== CASH_PRODUCT_ID)
  );
  const cashProduct = productMap.get(CASH_PRODUCT_ID);
  const allProducts = cashProduct ? [...regularProducts, cashProduct] : regularProducts;

  const ExcelImport = await import('exceljs');
  const ExcelModule = ExcelImport as unknown as {
    Workbook?: new () => import('exceljs').Workbook;
    default?: { Workbook?: new () => import('exceljs').Workbook };
  };
  const WorkbookCtor = ExcelModule.Workbook ?? ExcelModule.default?.Workbook;
  if (!WorkbookCtor) {
    throw new Error('Excel oluşturucu yüklenemedi.');
  }

  const now = new Date();
  const workbook = new WorkbookCtor();
  workbook.creator = 'Esnaf Defteri';
  workbook.created = now;

  const detailSheet = workbook.addWorksheet('Aylık Detay Dökümü', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });

  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  };

  const baseHeaders = [
    '#',
    'AD SOYAD',
    'DÖNEM (AY/YIL)',
    'DURUM',
    'DEVREDEN BAKİYE (TL)',
    'AYLIK ÜRÜN TUTARI (TL)',
    'TOPLAM BORÇ (TL)',
    'AYLIK ÖDENEN TUTAR (TL)',
    'KALAN BORÇ (TL)',
  ];
  const productHeaders = allProducts.map(
    (p) => `${p.name.toLocaleUpperCase('tr-TR')} (${p.unit})`
  );
  const allHeaders = [...baseHeaders, ...productHeaders];
  const totalColCount = allHeaders.length;

  detailSheet.mergeCells(1, 1, 1, totalColCount);
  const titleCell = detailSheet.getCell(1, 1);
  titleCell.value = `ESNAF DEFTERİ · TÜM AYLAR CARİ HESAP VE ÜRÜN DÖKÜMÜ (${scopeLabel.toLocaleUpperCase('tr-TR')})`;
  titleCell.font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0B1528' } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  detailSheet.getRow(1).height = 24;

  detailSheet.mergeCells(2, 1, 2, totalColCount);
  const subCell = detailSheet.getCell(2, 1);
  subCell.value = `OLUŞTURMA TARİHİ: ${formatDateTime(now.toISOString())}  |  KİŞİ SAYISI: ${sortedPeople.length}  |  DÖNEM SAYISI: ${sortedPeriods.length}`;
  subCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0B1528' } };
  subCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF6F2E5' } };
  subCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  detailSheet.getRow(2).height = 20;

  const headerRow = detailSheet.getRow(3);
  headerRow.height = 24;
  allHeaders.forEach((headerText, idx) => {
    const cell = headerRow.getCell(idx + 1);
    cell.value = headerText;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
    cell.alignment = {
      vertical: 'middle',
      horizontal: idx === 0 || idx === 3 ? 'center' : idx >= 4 ? 'right' : 'left',
      wrapText: true,
    };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF334155' } },
      bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
      left: { style: 'thin', color: { argb: 'FF334155' } },
      right: { style: 'thin', color: { argb: 'FF334155' } },
    };
  });

  let grandProductsTotal = 0;
  let grandPaidTotal = 0;
  const grandProductQtys: Record<string, number> = {};

  let rowIdxCounter = 0;
  for (const person of sortedPeople) {
    for (const period of sortedPeriods) {
      const account = period.accounts[person.id];
      const totals = getAccountTotals(account);
      const monthLabel =
        period.month >= 1 && period.month <= 12
          ? `${TURKISH_MONTHS[period.month - 1]} ${period.year}`
          : period.label;

      const productQtys = allProducts.map((prod) => {
        const qty = roundQty(account?.quantities[prod.id] ?? 0);
        grandProductQtys[prod.id] = roundQty((grandProductQtys[prod.id] ?? 0) + qty);
        return qty;
      });

      grandProductsTotal = roundMoney(grandProductsTotal + totals.productsTotal);
      grandPaidTotal = roundMoney(grandPaidTotal + totals.paid);

      const rowValues: (string | number)[] = [
        person.orderNo,
        person.name,
        monthLabel,
        period.status === 'closed' || account?.isClosed ? 'Kapalı' : 'Açık',
        totals.carryOver,
        totals.productsTotal,
        totals.grossTotal,
        totals.paid,
        totals.remaining,
        ...productQtys,
      ];

      const excelRow = detailSheet.addRow(rowValues);
      excelRow.height = 20;
      const isAlt = rowIdxCounter % 2 === 1;
      rowIdxCounter += 1;

      for (let col = 1; col <= totalColCount; col += 1) {
        const cell = excelRow.getCell(col);
        cell.border = thinBorder;
        cell.font = {
          name: 'Calibri',
          size: 10,
          bold: col === 2 || col === 8 || col === 9,
          color: {
            argb:
              col === 9 && totals.remaining > 0
                ? 'FFB91C1C'
                : col === 8 && totals.paid > 0
                  ? 'FF047857'
                  : 'FF0F172A',
          },
        };
        if (isAlt) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
        }
        if (col === 1 || col === 4) {
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
        } else if (col >= 5 && col <= 9) {
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          cell.numFmt = '#,##0.00 "TL"';
        } else if (col >= 10) {
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          cell.numFmt = '#,##0.####';
        } else {
          cell.alignment = { vertical: 'middle', horizontal: 'left' };
        }
      }
    }
  }

  const latestPeriod = sortedPeriods[sortedPeriods.length - 1];
  const grandCurrentRemaining = sortedPeople.reduce(
    (sum, p) => roundMoney(sum + getAccountTotals(latestPeriod?.accounts[p.id]).remaining),
    0
  );

  const totalRow = detailSheet.addRow([
    '',
    'GENEL TOPLAM',
    `${sortedPeriods.length} Dönem`,
    '',
    '',
    grandProductsTotal,
    '',
    grandPaidTotal,
    grandCurrentRemaining,
    ...allProducts.map((p) => roundQty(grandProductQtys[p.id] ?? 0)),
  ]);
  totalRow.height = 22;
  for (let col = 1; col <= totalColCount; col += 1) {
    const cell = totalRow.getCell(col);
    cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
    cell.border = {
      top: { style: 'medium', color: { argb: 'FF0F172A' } },
      bottom: { style: 'double', color: { argb: 'FF0F172A' } },
      left: { style: 'thin', color: { argb: 'FF64748B' } },
      right: { style: 'thin', color: { argb: 'FF64748B' } },
    };
    if (col >= 5 && col <= 9) {
      cell.alignment = { vertical: 'middle', horizontal: 'right' };
      cell.numFmt = '#,##0.00 "TL"';
    } else if (col >= 10) {
      cell.alignment = { vertical: 'middle', horizontal: 'right' };
      cell.numFmt = '#,##0.####';
    } else {
      cell.alignment = { vertical: 'middle', horizontal: 'left' };
    }
  }

  const maxNameLen = sortedPeople.reduce((m, p) => Math.max(m, p.name.length), 14);
  detailSheet.getColumn(1).width = 6;
  detailSheet.getColumn(2).width = Math.max(18, maxNameLen + 3);
  detailSheet.getColumn(3).width = 16;
  detailSheet.getColumn(4).width = 10;
  detailSheet.getColumn(5).width = 18;
  detailSheet.getColumn(6).width = 19;
  detailSheet.getColumn(7).width = 17;
  detailSheet.getColumn(8).width = 20;
  detailSheet.getColumn(9).width = 18;
  allProducts.forEach((p, idx) => {
    detailSheet.getColumn(10 + idx).width = Math.max(13, p.name.length + p.unit.length + 5);
  });

  // 2. Sayfa: Kişi Bazlı Tüm Aylar Özeti
  const summarySheet = workbook.addWorksheet('Kişi Bazlı Özet', {
    views: [{ state: 'frozen', ySplit: 2 }],
  });
  const summaryHeaders = [
    '#',
    'AD SOYAD',
    'TOPLAM ÜRÜN TUTARI (TL)',
    'TOPLAM ÖDENEN TUTAR (TL)',
    'GÜNCEL KALAN BORÇ (TL)',
    ...productHeaders,
  ];
  summarySheet.mergeCells(1, 1, 1, summaryHeaders.length);
  const sumTitle = summarySheet.getCell(1, 1);
  sumTitle.value = `ESNAF DEFTERİ · KİŞİ BAZLI TÜM AYLAR ÖZETİ (${scopeLabel.toLocaleUpperCase('tr-TR')})`;
  sumTitle.font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  sumTitle.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0B1528' } };
  sumTitle.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  summarySheet.getRow(1).height = 24;

  const sumHeaderRow = summarySheet.getRow(2);
  sumHeaderRow.height = 24;
  summaryHeaders.forEach((h, idx) => {
    const cell = sumHeaderRow.getCell(idx + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
    cell.alignment = {
      vertical: 'middle',
      horizontal: idx === 0 ? 'center' : idx >= 2 ? 'right' : 'left',
      wrapText: true,
    };
    cell.border = thinBorder;
  });

  sortedPeople.forEach((person, idx) => {
    let totalProdAmt = 0;
    let totalPaidAmt = 0;
    const prodQtys = allProducts.map(() => 0);

    for (const period of sortedPeriods) {
      const acc = period.accounts[person.id];
      const totals = getAccountTotals(acc);
      totalProdAmt = roundMoney(totalProdAmt + totals.productsTotal);
      totalPaidAmt = roundMoney(totalPaidAmt + totals.paid);
      allProducts.forEach((p, pIdx) => {
        prodQtys[pIdx] = roundQty(prodQtys[pIdx] + (acc?.quantities[p.id] ?? 0));
      });
    }

    const latestRem = getAccountTotals(latestPeriod?.accounts[person.id]).remaining;
    const row = summarySheet.addRow([
      person.orderNo,
      person.name,
      totalProdAmt,
      totalPaidAmt,
      latestRem,
      ...prodQtys,
    ]);
    row.height = 20;
    for (let col = 1; col <= summaryHeaders.length; col += 1) {
      const cell = row.getCell(col);
      cell.border = thinBorder;
      if (idx % 2 === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      }
      if (col === 1) {
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      } else if (col >= 3 && col <= 5) {
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
        cell.numFmt = '#,##0.00 "TL"';
      } else if (col >= 6) {
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
        cell.numFmt = '#,##0.####';
      } else {
        cell.alignment = { vertical: 'middle', horizontal: 'left' };
      }
    }
  });

  summarySheet.getColumn(1).width = 6;
  summarySheet.getColumn(2).width = Math.max(18, maxNameLen + 3);
  summarySheet.getColumn(3).width = 20;
  summarySheet.getColumn(4).width = 20;
  summarySheet.getColumn(5).width = 20;
  allProducts.forEach((p, idx) => {
    summarySheet.getColumn(6 + idx).width = Math.max(13, p.name.length + p.unit.length + 5);
  });

  const dateStamp = getLocalDateKey(now);
  const safeSlug =
    sortedPeople.length === 1
      ? normalizeProductSortText(sortedPeople[0].name).replace(/\s+/g, '-') || 'kisi'
      : sortedPeople.length < 10
        ? `secili-${sortedPeople.length}-kisi`
        : 'tum-kisiler';

  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = `esnaf-defteri-aylik-dokum-${safeSlug}-${dateStamp}.xlsx`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

// ============================================================================
// 5. GOOGLE OAUTH & GOOGLE DRIVE REST V3 SERVİSİ
// ============================================================================

const GOOGLE_OAUTH_CLIENT_ID =
  import.meta.env.VITE_GOOGLE_CLIENT_ID ||
  '369672237023-c1n07qpv0mqp3ida1c5mlj6lbffk71c0.apps.googleusercontent.com';

const DRIVE_FILE_SCOPE = 'https://www.googleapis.com/auth/drive.file';
const SCOPES = [
  DRIVE_FILE_SCOPE,
  'https://www.googleapis.com/auth/userinfo.email',
  'https://www.googleapis.com/auth/userinfo.profile',
];
const PRIMARY_DRIVE_FILE_NAME = 'esnaf-defteri-kayit.json';

interface GisTokenResponse {
  access_token?: string;
  expires_in?: number;
  scope?: string;
  error?: string;
  error_description?: string;
}

interface GisClientError {
  type?: string;
  message?: string;
}

interface GisTokenClient {
  requestAccessToken: (overrideConfig?: { prompt?: string; hint?: string }) => void;
}

declare global {
  interface Window {
    google?: {
      accounts?: {
        oauth2?: {
          initTokenClient: (config: {
            client_id: string;
            scope: string;
            hint?: string;
            callback: (response: GisTokenResponse) => void;
            error_callback?: (error: GisClientError) => void;
          }) => GisTokenClient;
          hasGrantedAllScopes?: (
            tokenResponse: GisTokenResponse,
            firstScope: string,
            ...restScopes: string[]
          ) => boolean;
          revoke?: (token: string, done?: () => void) => void;
        };
      };
    };
  }
}

let cachedAccessToken: string | null = null;
let tokenExpiresAt = 0;

function ensureGoogleIdentityLoaded(): Promise<void> {
  if (typeof window === 'undefined') {
    return Promise.reject(new Error('Tarayıcı ortamı bulunamadı.'));
  }
  if (window.google?.accounts?.oauth2) {
    return Promise.resolve();
  }

  return new Promise((resolve, reject) => {
    const existingScript = document.querySelector<HTMLScriptElement>(
      'script[src*="accounts.google.com/gsi/client"]'
    );
    let settled = false;

    const finishSuccess = () => {
      if (settled) return;
      if (window.google?.accounts?.oauth2) {
        settled = true;
        window.clearTimeout(timeoutId);
        window.clearInterval(pollId);
        resolve();
      }
    };

    const finishError = (reason: string) => {
      if (settled) return;
      settled = true;
      window.clearTimeout(timeoutId);
      window.clearInterval(pollId);
      reject(new Error(reason));
    };

    const timeoutId = window.setTimeout(() => {
      finishError(
        'Google giriş servisi (accounts.google.com) yüklenemedi. İnternet bağlantınızı ve reklam engelleyici ayarlarınızı kontrol edin.'
      );
    }, 10000);

    const pollId = window.setInterval(finishSuccess, 100);

    if (existingScript) {
      existingScript.addEventListener('load', finishSuccess, { once: true });
      existingScript.addEventListener(
        'error',
        () => finishError('Google giriş betiği yüklenirken ağ hatası oluştu.'),
        { once: true }
      );
      return;
    }

    const script = document.createElement('script');
    script.src = 'https://accounts.google.com/gsi/client';
    script.async = true;
    script.defer = true;
    script.onload = finishSuccess;
    script.onerror = () =>
      finishError('Google giriş betiği yüklenirken ağ hatası oluştu.');
    document.head.appendChild(script);
  });
}

async function fetchGoogleUserProfile(accessToken: string): Promise<AuthUser> {
  const res = await fetch('https://www.googleapis.com/oauth2/v3/userinfo', {
    headers: { Authorization: `Bearer ${accessToken}` },
  });
  if (!res.ok) {
    throw new Error('Google hesap bilgileri doğrulanamadı.');
  }
  const data = (await res.json()) as {
    email?: string;
    name?: string;
    email_verified?: boolean;
  };
  if (!data.email || data.email_verified === false) {
    throw new Error('Doğrulanmış Gmail adresi alınamadı.');
  }
  return {
    email: data.email,
    displayName: data.name ?? null,
  };
}

function revokeGoogleTokenQuietly(token: string | null): void {
  if (!token) return;
  try {
    window.google?.accounts?.oauth2?.revoke?.(token, () => {});
  } catch {
    // Ignore revoke failures on sign-out
  }
}

async function googleSignIn(options?: {
  hint?: string;
  forceConsent?: boolean;
}): Promise<{
  user: AuthUser;
  accessToken: string;
} | null> {
  await ensureGoogleIdentityLoaded();

  const oauth2 = window.google?.accounts?.oauth2;
  if (!oauth2) {
    throw new Error('Google OAuth istemcisi başlatılamadı.');
  }

  const tokenResponse = await new Promise<GisTokenResponse>((resolve, reject) => {
    const client = oauth2.initTokenClient({
      client_id: GOOGLE_OAUTH_CLIENT_ID,
      scope: SCOPES.join(' '),
      ...(options?.hint ? { hint: options.hint } : {}),
      callback: (response) => {
        if (response.error) {
          const err = new Error(response.error_description || response.error) as Error & {
            code?: string;
          };
          err.code = response.error;
          reject(err);
          return;
        }
        resolve(response);
      },
      error_callback: (error) => {
        const err = new Error(error.message || error.type || 'Google giriş penceresi hatası') as Error & {
          code?: string;
        };
        err.code = error.type;
        reject(err);
      },
    });

    client.requestAccessToken({
      prompt: options?.forceConsent ? 'consent' : '',
      ...(options?.hint ? { hint: options.hint } : {}),
    });
  });

  if (!tokenResponse.access_token) {
    throw new Error('Google Drive erişim jetonu alınamadı.');
  }

  const hasDriveScope = oauth2.hasGrantedAllScopes
    ? oauth2.hasGrantedAllScopes(tokenResponse, DRIVE_FILE_SCOPE)
    : Boolean(tokenResponse.scope && tokenResponse.scope.includes(DRIVE_FILE_SCOPE));

  if (!hasDriveScope) {
    revokeGoogleTokenQuietly(tokenResponse.access_token);
    throw new Error(
      'Google Drive erişim izni verilmedi. Açılan Google penceresinde Drive kutucuğunu işaretleyip tekrar deneyin.'
    );
  }

  const accessToken = tokenResponse.access_token;
  let user: AuthUser;
  try {
    user = await fetchGoogleUserProfile(accessToken);
  } catch (err) {
    revokeGoogleTokenQuietly(accessToken);
    throw err;
  }

  const ttlSeconds = Math.max(60, (tokenResponse.expires_in ?? 3600) - 60);
  cachedAccessToken = accessToken;
  tokenExpiresAt = Date.now() + ttlSeconds * 1000;

  return { user, accessToken };
}

async function getAccessToken(): Promise<string | null> {
  if (!cachedAccessToken) return null;
  if (Date.now() >= tokenExpiresAt) {
    cachedAccessToken = null;
    tokenExpiresAt = 0;
    return null;
  }
  return cachedAccessToken;
}

async function logout(): Promise<void> {
  const tokenToRevoke = cachedAccessToken;
  cachedAccessToken = null;
  tokenExpiresAt = 0;
  revokeGoogleTokenQuietly(tokenToRevoke);
}

async function requireToken(): Promise<string> {
  const token = await getAccessToken();
  if (!token) {
    throw new Error('AUTH_REQUIRED');
  }
  return token;
}

async function parseDriveErrorMessage(res: Response, fallback: string): Promise<string> {
  try {
    const data = (await res.json()) as {
      error?: {
        message?: string;
        errors?: { reason?: string; message?: string }[];
      };
    };
    const detail = data?.error?.errors?.[0]?.message || data?.error?.message;
    const reason = data?.error?.errors?.[0]?.reason;
    if (detail) {
      return `${fallback} (HTTP ${res.status}${reason ? ` · ${reason}` : ''}: ${detail})`;
    }
  } catch {
    // Ignore JSON parsing failure on non-JSON error responses
  }
  return `${fallback} (HTTP ${res.status})`;
}

function formatGoogleAuthErrorMessage(err: unknown): string {
  const code =
    typeof err === 'object' && err !== null && 'code' in err
      ? String((err as { code?: unknown }).code ?? '')
      : '';
  const message = err instanceof Error ? err.message : '';
  const origin = typeof window !== 'undefined' ? window.location.origin : '';

  if (code === 'popup_failed_to_open' || code === 'auth/popup-blocked') {
    return 'Açılır pencere tarayıcı tarafından engellendi. Lütfen adres çubuğundan pop-up izni verip tekrar deneyin.';
  }
  if (
    code === 'popup_closed' ||
    code === 'auth/popup-closed-by-user' ||
    code === 'auth/cancelled-popup-request'
  ) {
    return `Google giriş penceresi tamamlanmadan kapatıldı. Pencere içinde erişim/origin hatası aldıysanız Google Cloud Console Yetkili JavaScript kaynakları listesine "${origin}" adresini ekleyin ve test kullanıcısı iznini kontrol edin.`;
  }
  if (code === 'access_denied') {
    return 'Google giriş veya Drive erişim izni reddedildi. Tekrar deneyip gerekli izinleri onaylayın.';
  }
  if (code === 'origin_mismatch' || message.toLowerCase().includes('origin_mismatch')) {
    return `Bu adres (${origin}) Google Cloud OAuth "Yetkili JavaScript kaynakları" listesinde tanımlı değil.`;
  }
  if (code === 'invalid_client' || message.toLowerCase().includes('invalid_client')) {
    return 'Google OAuth Client ID geçersiz veya bu alan adı için yapılandırılmamış.';
  }
  if (message) {
    return code && !message.includes(code) ? `${message} (${code})` : message;
  }
  return 'Gmail girişi veya Google Drive bağlantısı tamamlanamadı. Lütfen Drive iznini onaylayarak tekrar deneyin.';
}

async function listAppDriveFiles(): Promise<DriveFileSummary[]> {
  const token = await requireToken();
  const query = encodeURIComponent("trashed = false and mimeType = 'application/json'");
  const fields = encodeURIComponent('files(id,name,modifiedTime)');
  const url = `https://www.googleapis.com/drive/v3/files?q=${query}&orderBy=modifiedTime desc&pageSize=20&fields=${fields}`;

  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${token}` },
  });

  if (res.status === 401) {
    throw new Error('AUTH_REQUIRED');
  }
  if (!res.ok) {
    throw new Error(await parseDriveErrorMessage(res, 'Google Drive dosya listesi alınamadı'));
  }

  const data = (await res.json()) as { files?: DriveFileSummary[] };
  return data.files ?? [];
}

async function findPrimaryDriveFile(): Promise<DriveFileSummary | null> {
  const token = await requireToken();
  const query = encodeURIComponent(
    `name = '${PRIMARY_DRIVE_FILE_NAME}' and trashed = false`
  );
  const fields = encodeURIComponent('files(id,name,modifiedTime)');
  const url = `https://www.googleapis.com/drive/v3/files?q=${query}&orderBy=modifiedTime desc&pageSize=1&fields=${fields}`;

  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${token}` },
  });

  if (res.status === 401) {
    throw new Error('AUTH_REQUIRED');
  }
  if (!res.ok) {
    throw new Error(await parseDriveErrorMessage(res, 'Google Drive araması başarısız'));
  }

  const data = (await res.json()) as { files?: DriveFileSummary[] };
  return data.files?.[0] ?? null;
}

async function createDriveJsonFile(
  fileName: string,
  state: AppState
): Promise<DriveFileSummary> {
  const token = await requireToken();
  const metadata = {
    name: fileName,
    mimeType: 'application/json',
  };

  const boundary = 'esnaf_defteri_boundary_' + Date.now();
  const body =
    `--${boundary}\r\n` +
    `Content-Type: application/json; charset=UTF-8\r\n\r\n` +
    `${JSON.stringify(metadata)}\r\n` +
    `--${boundary}\r\n` +
    `Content-Type: application/json; charset=UTF-8\r\n\r\n` +
    `${JSON.stringify(state, null, 2)}\r\n` +
    `--${boundary}--`;

  const res = await fetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,modifiedTime',
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': `multipart/related; boundary=${boundary}`,
      },
      body,
    }
  );

  if (res.status === 401) {
    throw new Error('AUTH_REQUIRED');
  }
  if (!res.ok) {
    throw new Error(await parseDriveErrorMessage(res, 'Google Drive dosya oluşturulamadı'));
  }

  return (await res.json()) as DriveFileSummary;
}

async function updateDriveJsonFile(
  fileId: string,
  state: AppState
): Promise<DriveFileSummary> {
  const token = await requireToken();
  const res = await fetch(
    `https://www.googleapis.com/upload/drive/v3/files/${encodeURIComponent(
      fileId
    )}?uploadType=media&fields=id,name,modifiedTime`,
    {
      method: 'PATCH',
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json; charset=UTF-8',
      },
      body: JSON.stringify(state, null, 2),
    }
  );

  if (res.status === 401) {
    throw new Error('AUTH_REQUIRED');
  }
  if (!res.ok) {
    throw new Error(await parseDriveErrorMessage(res, 'Google Drive dosyası güncellenemedi'));
  }

  return (await res.json()) as DriveFileSummary;
}

async function saveToPrimaryDriveFile(
  existingFileId: string | null,
  state: AppState
): Promise<DriveFileSummary> {
  if (existingFileId) {
    return updateDriveJsonFile(existingFileId, state);
  }
  const found = await findPrimaryDriveFile();
  if (found) {
    return updateDriveJsonFile(found.id, state);
  }
  return createDriveJsonFile(PRIMARY_DRIVE_FILE_NAME, state);
}

async function readDriveJsonFile(fileId: string): Promise<AppState> {
  const token = await requireToken();
  const res = await fetch(
    `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?alt=media`,
    {
      headers: { Authorization: `Bearer ${token}` },
    }
  );

  if (res.status === 401) {
    throw new Error('AUTH_REQUIRED');
  }
  if (!res.ok) {
    throw new Error(await parseDriveErrorMessage(res, 'Google Drive dosyası okunamadı'));
  }

  return (await res.json()) as AppState;
}

// ============================================================================
// 6. ARAYÜZ BİLEŞENLERİ
// ============================================================================

function GoogleSignInButton({
  onClick,
  disabled = false,
  label = 'Google ile Giriş Yap',
  fullWidth = false,
}: {
  onClick: () => void;
  disabled?: boolean;
  label?: string;
  fullWidth?: boolean;
}) {
  return (
    <button
      type="button"
      onClick={onClick}
      disabled={disabled}
      className={`inline-flex items-center justify-center gap-2.5 rounded-xl border border-slate-300 bg-white font-semibold text-slate-800 shadow-2xs whitespace-nowrap transition-colors hover:bg-slate-50 active:bg-slate-100 disabled:cursor-not-allowed disabled:opacity-60 ${
        fullWidth ? 'h-12 w-full px-5 text-base' : 'h-9 shrink-0 px-3.5 text-sm font-medium'
      }`}
    >
      <span className="h-4 w-4 shrink-0" aria-hidden="true">
        <svg
          version="1.1"
          xmlns="http://www.w3.org/2000/svg"
          viewBox="0 0 48 48"
          className="block h-4 w-4"
        >
          <path
            fill="#EA4335"
            d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"
          />
          <path
            fill="#4285F4"
            d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"
          />
          <path
            fill="#FBBC05"
            d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"
          />
          <path
            fill="#34A853"
            d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"
          />
          <path fill="none" d="M0 0h48v48H0z" />
        </svg>
      </span>
      <span>{label}</span>
    </button>
  );
}

function LoginGate({
  theme,
  onLogin,
  isBusy,
  loginMode,
  statusText,
  errorMessage,
  isMobileDevice,
}: {
  theme: AppTheme;
  onLogin: (mode: EntryMode) => void;
  isBusy: boolean;
  loginMode: EntryMode | null;
  statusText: string | null;
  errorMessage: string | null;
  isMobileDevice: boolean;
}) {
  const themeVars = {
    '--theme-bg': theme.canvasBg,
    '--theme-pattern': theme.canvasPattern,
    '--theme-pattern-size': theme.patternSize,
    '--theme-header-bg': theme.headerBg,
    '--theme-header-pattern': theme.headerPattern,
    '--theme-font-sans': theme.fontFamily,
    '--theme-surface': theme.surfaceHex,
    '--theme-surface-alt': theme.surfaceAltHex,
    '--theme-card-border': theme.cardBorderHex,
    '--theme-accent': theme.accentHex,
    '--theme-accent-soft': theme.accentSoftHex,
    '--theme-accent-border': theme.accentBorderHex,
    '--theme-accent-text': theme.accentTextHex,
    '--theme-logo-ring': theme.logoRing,
  } as CSSProperties;

  return (
    <div
      style={themeVars}
      className="theme-canvas-surface flex min-h-screen items-center justify-center px-4 py-12"
    >
      <div className="w-full max-w-md overflow-hidden rounded-2xl border border-slate-200/90 bg-white shadow-lg">
        <div
          className="theme-header-surface flex flex-col items-center px-8 py-9 text-center text-white"
          style={{ borderBottom: `2px solid ${theme.logoRing}` }}
        >
          <div
            className="flex h-24 w-24 items-center justify-center overflow-hidden rounded-2xl border-2 shadow-lg"
            style={{
              backgroundColor: theme.logoBg,
              borderColor: theme.logoRing,
            }}
          >
            <img
              src={APP_LOGO_PATH}
              alt="Esnaf Defteri Logosu"
              style={{ filter: theme.logoFilter }}
              className="h-full w-full object-cover"
            />
          </div>

          <h1 className="mt-5 text-2xl font-extrabold tracking-tight text-white">
            Esnaf Defteri
          </h1>
          <p className="mt-1.5 text-sm font-medium text-white/80">
            Günlük Ürün Takibi ve Cari Hesap Defteri
          </p>
        </div>

        <div className="p-7">
          {errorMessage && (
            <div
              role="alert"
              className="mb-4 flex items-start gap-2.5 rounded-xl border border-red-200 bg-red-50 px-4 py-3 text-sm font-medium leading-relaxed text-red-800"
            >
              <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-red-600" aria-hidden="true" />
              <span className="break-words">{errorMessage}</span>
            </div>
          )}

          <GoogleSignInButton
            onClick={() => onLogin('web')}
            disabled={isBusy}
            fullWidth
            label={
              isBusy && loginMode === 'web'
                ? statusText ?? 'Giriş yapılıyor...'
                : isMobileDevice
                  ? 'Gmail ile Giriş Yap (Web Sitesi)'
                  : 'Gmail ile Giriş Yap'
            }
          />

          {isMobileDevice && (
            <div className="mt-4 border-t border-slate-100 pt-4">
              <button
                type="button"
                disabled={isBusy}
                onClick={() => onLogin('mobile-whatsapp')}
                className="inline-flex min-h-[48px] w-full items-center justify-center gap-2.5 rounded-xl bg-emerald-700 px-4 py-3 text-sm font-bold text-white shadow-xs transition-colors hover:bg-emerald-800 active:bg-emerald-900 disabled:cursor-not-allowed disabled:opacity-60"
              >
                <Smartphone className="h-4.5 w-4.5 shrink-0" aria-hidden="true" />
                <MessageCircle className="h-4.5 w-4.5 shrink-0" aria-hidden="true" />
                <span>
                  {isBusy && loginMode === 'mobile-whatsapp'
                    ? statusText ?? 'Mobil ekran açılıyor...'
                    : 'Mobil WhatsApp Mesaj Ekranına Gir'}
                </span>
              </button>
              <p className="mt-2 text-center text-xs leading-relaxed text-slate-500">
                Yalnızca isim, kalan hesap ve tek tuşla WhatsApp gönderim ekranını açar. Tam uygulama için yukarıdaki web girişini kullanın.
              </p>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

function AuthorizedEmailsModal({
  isOpen,
  emails,
  currentUserEmail,
  onAddEmail,
  onRemoveEmail,
  onClose,
}: {
  isOpen: boolean;
  emails: string[];
  currentUserEmail: string | null;
  onAddEmail: (email: string) => void;
  onRemoveEmail: (email: string) => void;
  onClose: () => void;
}) {
  const [newEmail, setNewEmail] = useState('');
  const [formError, setFormError] = useState<string | null>(null);

  if (!isOpen) return null;

  const handleSubmit = (e: FormEvent) => {
    e.preventDefault();
    const cleaned = normalizeEmail(newEmail);
    if (!cleaned || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cleaned)) {
      setFormError('Geçerli bir Gmail / e-posta adresi giriniz.');
      return;
    }
    if (emails.includes(cleaned)) {
      setFormError('Bu adres zaten yetkili listede yer alıyor.');
      return;
    }
    setFormError(null);
    onAddEmail(cleaned);
    setNewEmail('');
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="authorized-emails-title"
    >
      <div className="w-full max-w-md rounded-xl border border-slate-200 bg-white p-6 shadow-lg">
        <div className="flex items-start justify-between gap-4">
          <div className="flex items-center gap-2.5">
            <ShieldCheck className="h-5 w-5 text-emerald-700" aria-hidden="true" />
            <h2 id="authorized-emails-title" className="text-base font-bold text-slate-900">
              Yetkili Gmail Hesapları
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Kapat"
            className="rounded-lg p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-600"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <p className="mt-2 text-xs leading-relaxed text-slate-500">
          Yalnızca bu listedeki Gmail adresleri giriş yapıp defteri görebilir. Liste Google Drive kaydınızla birlikte saklanır.
        </p>

        <form onSubmit={handleSubmit} className="mt-4 flex items-center gap-2">
          <input
            type="email"
            value={newEmail}
            onChange={(e) => {
              setNewEmail(e.target.value);
              if (formError) setFormError(null);
            }}
            placeholder="ornek@gmail.com"
            aria-label="Yeni yetkili Gmail adresi"
            className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 placeholder:text-slate-400 focus:border-slate-900 focus:outline-none"
          />
          <button
            type="submit"
            className="inline-flex shrink-0 items-center gap-1 rounded-lg bg-slate-900 px-3.5 py-2 text-xs font-semibold text-white hover:bg-slate-800"
          >
            <Plus className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Ekle</span>
          </button>
        </form>

        {formError && (
          <p className="mt-2 text-xs font-medium text-red-700">{formError}</p>
        )}

        <div className="mt-4 max-h-56 divide-y divide-slate-100 overflow-y-auto rounded-lg border border-slate-200">
          {emails.map((email) => {
            const isOwner = email === PRIMARY_OWNER_EMAIL;
            const isCurrent = currentUserEmail && normalizeEmail(currentUserEmail) === email;
            return (
              <div
                key={email}
                className="flex items-center justify-between gap-2 px-3.5 py-2.5 text-xs"
              >
                <div className="flex min-w-0 items-center gap-2">
                  <Mail className="h-3.5 w-3.5 shrink-0 text-slate-400" aria-hidden="true" />
                  <span className="truncate font-medium text-slate-900">{email}</span>
                  {isOwner && (
                    <span className="shrink-0 font-semibold text-emerald-700">
                      (Ana Yönetici)
                    </span>
                  )}
                  {isCurrent && !isOwner && (
                    <span className="shrink-0 text-slate-500">(Aktif)</span>
                  )}
                </div>

                {!isOwner && (
                  <button
                    type="button"
                    onClick={() => onRemoveEmail(email)}
                    className="shrink-0 rounded p-1 text-red-600 hover:bg-red-50"
                    aria-label={`${email} yetkisini kaldır`}
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                )}
              </div>
            );
          })}
        </div>

        <div className="mt-5 flex justify-end">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
          >
            Kapat
          </button>
        </div>
      </div>
    </div>
  );
}

function ConfirmModal({
  isOpen,
  title,
  description,
  details,
  confirmLabel,
  cancelLabel = 'Vazgeç',
  tone = 'warning',
  onConfirm,
  onCancel,
}: {
  isOpen: boolean;
  title: string;
  description: string;
  details?: { label: string; value: string }[];
  confirmLabel: string;
  cancelLabel?: string;
  tone?: 'danger' | 'warning' | 'primary';
  onConfirm: () => void;
  onCancel: () => void;
}) {
  if (!isOpen) return null;

  const confirmButtonStyles =
    tone === 'danger'
      ? 'bg-red-600 hover:bg-red-700 text-white'
      : tone === 'warning'
        ? 'bg-amber-600 hover:bg-amber-700 text-white'
        : 'bg-slate-900 hover:bg-slate-800 text-white';

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="confirm-modal-title"
    >
      <div className="w-full max-w-md rounded-xl border border-slate-200 bg-white p-6 shadow-lg">
        <div className="flex items-start justify-between gap-4">
          <div className="flex items-center gap-2.5">
            <AlertTriangle
              className={`h-5 w-5 shrink-0 ${
                tone === 'danger'
                  ? 'text-red-600'
                  : tone === 'warning'
                    ? 'text-amber-600'
                    : 'text-slate-700'
              }`}
              aria-hidden="true"
            />
            <h2 id="confirm-modal-title" className="text-base font-bold text-slate-900">
              {title}
            </h2>
          </div>
          <button
            type="button"
            onClick={onCancel}
            aria-label="Kapat"
            className="rounded-lg p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-600"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <p className="mt-3 text-sm leading-relaxed text-slate-600">{description}</p>

        {details && details.length > 0 && (
          <dl className="mt-4 divide-y divide-slate-100 rounded-lg border border-slate-200 bg-slate-50 px-4 py-2">
            {details.map((row) => (
              <div key={row.label} className="flex items-center justify-between py-2 text-xs">
                <dt className="text-slate-500">{row.label}</dt>
                <dd className="font-mono font-semibold text-slate-900 tabular-nums">{row.value}</dd>
              </div>
            ))}
          </dl>
        )}

        <div className="mt-6 flex items-center justify-end gap-3">
          <button
            type="button"
            onClick={onCancel}
            className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
          >
            {cancelLabel}
          </button>
          <button
            type="button"
            onClick={onConfirm}
            className={`rounded-lg px-4 py-2 text-xs font-semibold transition-colors ${confirmButtonStyles}`}
          >
            {confirmLabel}
          </button>
        </div>
      </div>
    </div>
  );
}

function DriveLoadModal({
  isOpen,
  files,
  isLoading,
  error,
  onRefresh,
  onConfirmLoadFile,
  onClose,
}: {
  isOpen: boolean;
  files: DriveFileSummary[];
  isLoading: boolean;
  error: string | null;
  onRefresh: () => void;
  onConfirmLoadFile: (file: DriveFileSummary) => void;
  onClose: () => void;
}) {
  const [selectedFile, setSelectedFile] = useState<DriveFileSummary | null>(null);

  if (!isOpen) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="drive-load-title"
    >
      <div className="w-full max-w-lg rounded-xl border border-slate-200 bg-white p-6 shadow-lg">
        <div className="flex items-start justify-between gap-4">
          <div className="flex items-center gap-2.5">
            <Cloud className="h-5 w-5 text-emerald-700" aria-hidden="true" />
            <h2 id="drive-load-title" className="text-base font-bold text-slate-900">
              Google Drive’dan Kayıt Yükle
            </h2>
          </div>
          <button
            type="button"
            onClick={() => {
              setSelectedFile(null);
              onClose();
            }}
            aria-label="Kapat"
            className="rounded-lg p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-600"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="mt-3 flex items-center justify-between gap-2">
          <p className="text-xs text-slate-500">
            Uygulama tarafından Google Drive’da oluşturulan kayıt dosyaları listelenir.
          </p>
          <button
            type="button"
            onClick={onRefresh}
            disabled={isLoading}
            className="inline-flex items-center gap-1 rounded-md border border-slate-200 px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50"
          >
            <RefreshCw className={`h-3 w-3 ${isLoading ? 'animate-spin' : ''}`} aria-hidden="true" />
            <span>Yenile</span>
          </button>
        </div>

        {error && (
          <div className="mt-3 rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-800">
            {error}
          </div>
        )}

        <div className="mt-4 max-h-64 divide-y divide-slate-100 overflow-y-auto rounded-lg border border-slate-200">
          {isLoading ? (
            <div className="p-6 text-center text-xs text-slate-500">
              Google Drive dosyaları yükleniyor...
            </div>
          ) : files.length === 0 ? (
            <div className="p-6 text-center text-xs text-slate-500">
              Google Drive’da henüz kayıtlı bir dosya bulunamadı.
            </div>
          ) : (
            files.map((file) => {
              const isChosen = selectedFile?.id === file.id;
              return (
                <button
                  key={file.id}
                  type="button"
                  onClick={() => setSelectedFile(file)}
                  className={`flex w-full items-center justify-between gap-3 px-4 py-3 text-left text-xs transition-colors ${
                    isChosen ? 'bg-emerald-50' : 'hover:bg-slate-50'
                  }`}
                >
                  <div className="flex items-center gap-2.5">
                    <FileJson className="h-4 w-4 shrink-0 text-slate-500" aria-hidden="true" />
                    <div>
                      <div className="font-semibold text-slate-900">{file.name}</div>
                      <div className="font-mono text-[11px] text-slate-500 tabular-nums">
                        {file.modifiedTime ? formatDateTime(file.modifiedTime) : '—'}
                      </div>
                    </div>
                  </div>
                  {isChosen && (
                    <span className="font-semibold text-emerald-700">Seçildi</span>
                  )}
                </button>
              );
            })
          )}
        </div>

        {selectedFile && (
          <div className="mt-4 rounded-lg border border-amber-200 bg-amber-50 p-3 text-xs text-amber-950">
            <strong>{selectedFile.name}</strong> dosyasını yüklediğinizde mevcut ekrandaki yerel veriler bu dosyadaki kayıtlarla değiştirilecektir.
          </div>
        )}

        <div className="mt-5 flex items-center justify-end gap-3">
          <button
            type="button"
            onClick={() => {
              setSelectedFile(null);
              onClose();
            }}
            className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
          >
            Vazgeç
          </button>
          <button
            type="button"
            disabled={!selectedFile || isLoading}
            onClick={() => {
              if (selectedFile) {
                onConfirmLoadFile(selectedFile);
                setSelectedFile(null);
              }
            }}
            className="rounded-lg bg-slate-900 px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-slate-800 disabled:cursor-not-allowed disabled:bg-slate-300"
          >
            Onayla ve Yükle
          </button>
        </div>
      </div>
    </div>
  );
}

function ProductIconBadge({
  productName,
  size = 'md',
}: {
  productName: string;
  size?: 'sm' | 'md' | 'lg';
}) {
  const normalized = productName.toLocaleUpperCase('tr-TR');
  let IconComponent = Package;
  let toneClasses = 'border-slate-200 bg-slate-100 text-slate-700';

  if (normalized.includes('FİŞ') || normalized.includes('BİLET') || normalized.includes('KUPON')) {
    IconComponent = Ticket;
    toneClasses = 'border-indigo-200 bg-indigo-50 text-indigo-700';
  } else if (
    normalized.includes('KAVURMA') ||
    normalized.includes('DÖNER') ||
    normalized.includes('KÖFTE') ||
    normalized.includes('YEMEK') ||
    normalized.includes('TAVUK') ||
    normalized.includes('PİLAV')
  ) {
    IconComponent = UtensilsCrossed;
    toneClasses = 'border-amber-200 bg-amber-50 text-amber-800';
  } else if (
    normalized.includes('TOST') ||
    normalized.includes('SUCUK') ||
    normalized.includes('SANDVİÇ') ||
    normalized.includes('EKMEK') ||
    normalized.includes('POĞAÇA') ||
    normalized.includes('BÖREK') ||
    normalized.includes('SİMİT')
  ) {
    IconComponent = Sandwich;
    toneClasses = 'border-orange-200 bg-orange-50 text-orange-700';
  } else if (
    normalized.includes('SODA') ||
    normalized.includes('KOLA') ||
    normalized.includes('GAZOZ') ||
    normalized.includes('FANTA') ||
    normalized.includes('MEYVE')
  ) {
    IconComponent = CupSoda;
    toneClasses = 'border-rose-200 bg-rose-50 text-rose-700';
  } else if (normalized === 'SU' || normalized.includes(' SU') || normalized.includes('SU ')) {
    IconComponent = Droplets;
    toneClasses = 'border-sky-200 bg-sky-50 text-sky-700';
  } else if (normalized.includes('AYRAN') || normalized.includes('SÜT') || normalized.includes('KEFİR')) {
    IconComponent = Milk;
    toneClasses = 'border-cyan-200 bg-cyan-50 text-cyan-700';
  } else if (
    normalized.includes('ÇAY') ||
    normalized.includes('KAHVE') ||
    normalized.includes('NESCAFE') ||
    normalized.includes('SALEP')
  ) {
    IconComponent = Coffee;
    toneClasses = 'border-amber-300 bg-amber-50 text-amber-900';
  } else if (
    normalized.includes('FOTOKOPİ') ||
    normalized.includes('ÇIKTI') ||
    normalized.includes('KAĞIT') ||
    normalized.includes('BASKI')
  ) {
    IconComponent = Printer;
    toneClasses = 'border-slate-300 bg-slate-100 text-slate-800';
  } else if (
    normalized.includes('ÇİKOLATA') ||
    normalized.includes('BİSKÜVİ') ||
    normalized.includes('KEK') ||
    normalized.includes('GOFRET') ||
    normalized.includes('TATLI')
  ) {
    IconComponent = Cookie;
    toneClasses = 'border-yellow-200 bg-yellow-50 text-yellow-800';
  } else if (normalized.includes('NAKİT') || normalized.includes('KASA')) {
    IconComponent = Banknote;
    toneClasses = 'border-emerald-200 bg-emerald-50 text-emerald-700';
  }

  const boxClass =
    size === 'lg'
      ? 'h-11 w-11 rounded-xl'
      : size === 'sm'
        ? 'h-8 w-8 rounded-lg'
        : 'h-10 w-10 rounded-xl';
  const iconClass =
    size === 'lg' ? 'h-6 w-6' : size === 'sm' ? 'h-4 w-4' : 'h-5 w-5';

  return (
    <span
      aria-hidden="true"
      className={`inline-flex shrink-0 items-center justify-center border ${boxClass} ${toneClasses}`}
    >
      <IconComponent className={iconClass} />
    </span>
  );
}

function ThemeBlockOrnament({
  motif,
  className = '',
}: {
  motif: ThemeMotif;
  className?: string;
}) {
  return (
    <svg
      aria-hidden="true"
      viewBox="0 0 96 64"
      fill="none"
      className={`pointer-events-none select-none ${className}`}
    >
      {motif === 'filigree' && (
        <>
          <path
            d="M16 10H86V54"
            stroke="var(--theme-accent, #b48618)"
            strokeWidth="1.25"
            strokeOpacity="0.35"
          />
          <path
            d="M34 18H78V46"
            stroke="var(--theme-logo-ring, #d4af37)"
            strokeWidth="1"
            strokeOpacity="0.35"
          />
          <rect
            x="73"
            y="13"
            width="10"
            height="10"
            transform="rotate(45 78 18)"
            stroke="var(--theme-accent, #b48618)"
            strokeWidth="1.2"
            strokeOpacity="0.4"
          />
        </>
      )}
      {motif === 'ledger' && (
        <>
          <line x1="22" y1="8" x2="22" y2="56" stroke="var(--theme-accent, #047857)" strokeOpacity="0.25" strokeWidth="1.2" />
          <line x1="38" y1="14" x2="88" y2="14" stroke="var(--theme-accent, #047857)" strokeOpacity="0.25" strokeWidth="1" />
          <line x1="38" y1="26" x2="88" y2="26" stroke="var(--theme-accent, #047857)" strokeOpacity="0.2" strokeWidth="1" />
          <line x1="38" y1="38" x2="88" y2="38" stroke="var(--theme-accent, #047857)" strokeOpacity="0.16" strokeWidth="1" />
          <circle cx="78" cy="14" r="4" fill="var(--theme-logo-ring, #34d399)" fillOpacity="0.35" />
        </>
      )}
      {motif === 'diamond' && (
        <>
          <polygon
            points="72,8 88,24 72,40 56,24"
            stroke="var(--theme-accent, #9f1239)"
            strokeOpacity="0.32"
            strokeWidth="1.2"
          />
          <polygon
            points="52,18 64,30 52,42 40,30"
            stroke="var(--theme-logo-ring, #f59e0b)"
            strokeOpacity="0.35"
            strokeWidth="1"
          />
        </>
      )}
      {motif === 'crosshatch' && (
        <>
          <path
            d="M36 12H88M36 24H88M52 6V48M68 6V48M82 6V48"
            stroke="var(--theme-accent, #b45309)"
            strokeOpacity="0.24"
            strokeWidth="1"
          />
          <rect x="64" y="10" width="8" height="8" fill="var(--theme-logo-ring, #f59e0b)" fillOpacity="0.25" />
        </>
      )}
      {motif === 'blueprint' && (
        <>
          <rect x="44" y="10" width="42" height="42" stroke="var(--theme-accent, #1d4ed8)" strokeOpacity="0.25" strokeWidth="1" />
          <path d="M44 24H86M58 10V52M72 10V52" stroke="var(--theme-accent, #1d4ed8)" strokeOpacity="0.2" strokeWidth="0.9" />
          <circle cx="72" cy="24" r="9" stroke="var(--theme-logo-ring, #60a5fa)" strokeOpacity="0.4" strokeWidth="1.2" />
        </>
      )}
      {motif === 'dots' && (
        <>
          {[44, 56, 68, 80].map((cx) =>
            [12, 24, 36, 48].map((cy) => (
              <circle
                key={`${cx}-${cy}`}
                cx={cx}
                cy={cy}
                r={cx === 80 && cy === 12 ? 2.5 : 1.5}
                fill="var(--theme-accent, #3f3f46)"
                fillOpacity={cx + cy > 80 ? 0.35 : 0.2}
              />
            ))
          )}
        </>
      )}
      {motif === 'tile' && (
        <>
          <path
            d="M48 12L62 26L48 40L34 26Z M72 12L86 26L72 40L58 26Z"
            stroke="var(--theme-accent, #0f766e)"
            strokeOpacity="0.3"
            strokeWidth="1.2"
          />
          <circle cx="60" cy="26" r="3" fill="var(--theme-logo-ring, #2dd4bf)" fillOpacity="0.4" />
        </>
      )}
      {motif === 'chevron' && (
        <>
          <path
            d="M36 16L54 32L36 48 M54 16L72 32L54 48 M72 16L90 32L72 48"
            stroke="var(--theme-accent, #4338ca)"
            strokeOpacity="0.3"
            strokeWidth="1.5"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </>
      )}
      {motif === 'lines' && (
        <>
          <path
            d="M28 14H88 M42 24H88 M54 34H88 M68 44H88"
            stroke="var(--theme-accent, #4d7c0f)"
            strokeOpacity="0.32"
            strokeWidth="1.4"
            strokeLinecap="round"
          />
          <circle cx="84" cy="14" r="3" fill="var(--theme-logo-ring, #a3e635)" fillOpacity="0.45" />
        </>
      )}
      {motif === 'herringbone' && (
        <>
          <path
            d="M44 10L64 26L44 42 M64 10L84 26L64 42 M54 52L74 36"
            stroke="var(--theme-accent, #c2410c)"
            strokeOpacity="0.3"
            strokeWidth="1.4"
          />
          <circle cx="76" cy="14" r="2.5" fill="var(--theme-logo-ring, #fb923c)" fillOpacity="0.45" />
        </>
      )}
      {motif === 'waves' && (
        <>
          <path
            d="M20 18C34 8 48 28 62 18C74 10 82 22 92 16 M26 34C40 24 54 44 68 34C78 26 84 36 92 32"
            stroke="var(--theme-accent, #0369a1)"
            strokeOpacity="0.3"
            strokeWidth="1.4"
            strokeLinecap="round"
          />
        </>
      )}
    </svg>
  );
}

const NAV_ITEMS: {
  id: ActiveTab;
  label: string;
  icon: typeof BookOpenCheck;
}[] = [
  { id: 'ledger', label: 'Günlük Takip', icon: BookOpenCheck },
  { id: 'accounts', label: 'Hesap', icon: Wallet },
  { id: 'people', label: 'Kişi Yönetimi', icon: Users },
  { id: 'products', label: 'Ürün & Fiyatlar', icon: Tags },
  { id: 'history', label: 'İşlem Geçmişi', icon: History },
];

function TopBar({
  activeTab,
  onSelectTab,
  onManualSave,
  onExportDailyList,
  onGoogleLogout,
  isExportingDailyList,
  justSaved,
  currentTheme,
  onSelectTheme,
}: {
  activeTab: ActiveTab;
  onSelectTab: (tab: ActiveTab) => void;
  onManualSave: () => void;
  onExportDailyList: () => void;
  onGoogleLogout: () => void;
  isExportingDailyList: boolean;
  justSaved: boolean;
  currentTheme: AppTheme;
  onSelectTheme: (themeId: string) => void;
}) {
  const [themeMenuOpen, setThemeMenuOpen] = useState(false);
  const pickerRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!themeMenuOpen) return;
    const handleOutsideClick = (event: MouseEvent) => {
      if (pickerRef.current && !pickerRef.current.contains(event.target as Node)) {
        setThemeMenuOpen(false);
      }
    };
    const handleEsc = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        setThemeMenuOpen(false);
      }
    };
    window.addEventListener('mousedown', handleOutsideClick);
    window.addEventListener('keydown', handleEsc);
    return () => {
      window.removeEventListener('mousedown', handleOutsideClick);
      window.removeEventListener('keydown', handleEsc);
    };
  }, [themeMenuOpen]);

  return (
    <header
      className="theme-header-surface border-b text-white shadow-sm"
      style={{ borderBottomColor: currentTheme.headerBorder }}
    >
      <div className="mx-auto flex max-w-[1440px] flex-wrap xl:flex-nowrap items-center justify-between gap-2.5 px-4 py-2.5 sm:px-5 lg:gap-3">
        <div ref={pickerRef} className="relative flex items-center gap-3 shrink-0">
          <button
            type="button"
            onClick={() => setThemeMenuOpen((prev) => !prev)}
            aria-expanded={themeMenuOpen}
            aria-label="Tema ve desen seçmek için logoya tıklayın"
            title="Tema ve desen seçmek için logoya tıklayın"
            className="group relative flex h-12 w-12 shrink-0 items-center justify-center overflow-hidden rounded-xl border-2 shadow-sm transition-transform duration-200 hover:scale-105 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-white"
            style={{
              backgroundColor: currentTheme.logoBg,
              borderColor: currentTheme.logoRing,
            }}
          >
            <img
              src={APP_LOGO_PATH}
              alt="HA Logo"
              style={{ filter: currentTheme.logoFilter }}
              className="h-full w-full object-cover"
            />
            <span
              className="absolute right-0.5 bottom-0.5 flex h-4 w-4 items-center justify-center rounded-sm bg-black/70 text-white opacity-85 transition-opacity group-hover:opacity-100"
              aria-hidden="true"
            >
              <Palette className="h-2.5 w-2.5" />
            </span>
          </button>

          <button
            type="button"
            onClick={() => onSelectTab('ledger')}
            className="text-left whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-4 focus-visible:outline-white"
          >
            <span className="block text-xl font-extrabold tracking-tight text-white">
              Esnaf Defteri
            </span>
          </button>

          <AnimatePresence>
            {themeMenuOpen && (
              <motion.div
                initial={{ opacity: 0, y: 8, scale: 0.98 }}
                animate={{ opacity: 1, y: 0, scale: 1 }}
                exit={{ opacity: 0, y: 6, scale: 0.98 }}
                transition={{ duration: 0.18 }}
                role="dialog"
                aria-label="Tema ve desen seçici"
                className="absolute top-full left-0 z-50 mt-3 w-[480px] max-w-[calc(100vw-2rem)] overflow-hidden rounded-2xl border border-slate-200 bg-white text-slate-900 shadow-2xl"
              >
                <div className="flex items-center justify-between border-b border-slate-200 bg-slate-50 px-4 py-3">
                  <div className="flex items-center gap-2">
                    <Palette className="h-4 w-4 text-slate-700" aria-hidden="true" />
                    <div>
                      <h2 className="text-sm font-bold text-slate-900">
                        Tema, Yazı Tipi & Desen ({APP_THEMES.length} Tema)
                      </h2>
                      <p className="text-xs text-slate-500">
                        Logo, renkler, blok dokuları, ikonlar ve yazı tipi birlikte değişir
                      </p>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => setThemeMenuOpen(false)}
                    aria-label="Tema menüsünü kapat"
                    className="rounded-lg p-1 text-slate-400 hover:bg-slate-200 hover:text-slate-700"
                  >
                    <X className="h-4 w-4" />
                  </button>
                </div>

                <div className="grid max-h-[430px] grid-cols-1 gap-2 overflow-y-auto p-3 sm:grid-cols-2">
                  {APP_THEMES.map((themeOption) => {
                    const isSelected = themeOption.id === currentTheme.id;
                    return (
                      <button
                        key={themeOption.id}
                        type="button"
                        onClick={() => {
                          onSelectTheme(themeOption.id);
                          setThemeMenuOpen(false);
                        }}
                        style={{ fontFamily: themeOption.fontFamily }}
                        className={`flex items-center gap-3 rounded-xl border p-2.5 text-left transition-all ${
                          isSelected
                            ? 'border-slate-900 bg-slate-50 ring-1 ring-slate-900'
                            : 'border-slate-200 bg-white hover:border-slate-300 hover:bg-slate-50/70'
                        }`}
                      >
                        <div
                          className="relative h-11 w-11 shrink-0 overflow-hidden rounded-lg border-2 shadow-2xs"
                          style={{
                            backgroundColor: themeOption.logoBg,
                            borderColor: themeOption.logoRing,
                          }}
                        >
                          <img
                            src={APP_LOGO_PATH}
                            alt=""
                            style={{ filter: themeOption.logoFilter }}
                            className="h-full w-full object-cover"
                          />
                        </div>

                        <div className="min-w-0 flex-1">
                          <div className="flex items-center justify-between gap-1">
                            <span className="truncate text-xs font-bold text-slate-900">
                              {themeOption.name}
                            </span>
                            {isSelected && (
                              <Check className="h-3.5 w-3.5 shrink-0 text-emerald-600" aria-hidden="true" />
                            )}
                          </div>
                          <div className="mt-0.5 truncate text-[11px] text-slate-500">
                            {themeOption.fontLabel} · {themeOption.patternLabel}
                          </div>
                          <div className="mt-1.5 flex items-center gap-1.5">
                            {themeOption.swatchColors.map((hex, idx) => (
                              <span
                                key={idx}
                                className="h-2.5 w-4 rounded-sm border border-black/15"
                                style={{ backgroundColor: hex }}
                              />
                            ))}
                          </div>
                        </div>
                      </button>
                    );
                  })}
                </div>
              </motion.div>
            )}
          </AnimatePresence>
        </div>

        <nav
          className="flex items-center gap-1.5 overflow-x-auto rounded-xl border border-white/15 bg-black/25 p-1.5 shadow-inner [perspective:900px]"
          aria-label="Ana menü"
        >
          {NAV_ITEMS.map((item) => {
            const isActive = activeTab === item.id;
            const NavIcon = item.icon;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => onSelectTab(item.id)}
                style={
                  isActive
                    ? {
                        borderBottomColor: currentTheme.logoRing,
                      }
                    : undefined
                }
                className={`relative inline-flex items-center gap-2 rounded-lg px-3.5 py-2 text-sm sm:text-[15px] whitespace-nowrap shrink-0 transition-all duration-200 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-white ${
                  isActive
                    ? 'z-10 -translate-y-0.5 scale-[1.03] border-b-2 bg-white font-bold text-slate-950 shadow-[0_10px_22px_-6px_rgba(0,0,0,0.45),0_3px_8px_-2px_rgba(0,0,0,0.22)] ring-1 ring-white/80'
                    : 'font-medium text-white/85 hover:bg-white/12 hover:text-white'
                }`}
              >
                <span
                  aria-hidden="true"
                  className="inline-flex h-6 w-6 shrink-0 items-center justify-center rounded-md border transition-colors"
                  style={
                    isActive
                      ? {
                          backgroundColor: currentTheme.accentSoftHex,
                          borderColor: currentTheme.accentBorderHex,
                          color: currentTheme.accentTextHex,
                        }
                      : {
                          backgroundColor: 'rgba(255,255,255,0.08)',
                          borderColor: 'rgba(255,255,255,0.14)',
                          color: currentTheme.logoRing,
                        }
                  }
                >
                  <NavIcon className="h-3.5 w-3.5" />
                </span>
                <span>{item.label}</span>
              </button>
            );
          })}
        </nav>

        <div className="flex items-center gap-1.5 shrink-0">
          <button
            type="button"
            onClick={onManualSave}
            style={
              !justSaved
                ? {
                    backgroundColor: currentTheme.accentHex,
                  }
                : undefined
            }
            className={`inline-flex items-center gap-1.5 rounded-lg border border-white/15 px-2.5 py-1.5 text-xs font-semibold text-white whitespace-nowrap shrink-0 shadow-xs transition-all hover:brightness-110 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-white ${
              justSaved ? 'bg-emerald-600' : ''
            }`}
          >
            <Save className="h-3.5 w-3.5" aria-hidden="true" />
            <span>{justSaved ? 'Yedeklendi' : 'Şimdi Kaydet'}</span>
          </button>

          <button
            type="button"
            onClick={onExportDailyList}
            disabled={isExportingDailyList}
            title="A4 tek sayfaya sığan, sağ tarafı elle yazmaya uygun günlük kişi listesi (Excel) indir"
            className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-300/40 bg-emerald-600 px-2.5 py-1.5 text-xs font-semibold text-white whitespace-nowrap shrink-0 shadow-xs transition-all hover:bg-emerald-500 disabled:opacity-60 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-white"
          >
            <FileSpreadsheet className="h-3.5 w-3.5" aria-hidden="true" />
            <span>{isExportingDailyList ? 'Hazırlanıyor...' : 'Günlük Liste'}</span>
          </button>

          <button
            type="button"
            onClick={onGoogleLogout}
            title="Google hesabından çıkış yap ve ekranı kilitle"
            className="inline-flex items-center gap-1 rounded-lg border border-white/20 bg-white/10 px-2.5 py-1.5 text-xs font-semibold text-white whitespace-nowrap shrink-0 shadow-xs transition-colors hover:bg-white/20 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-white"
          >
            <LogOut className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Çıkış</span>
          </button>
        </div>
      </div>
    </header>
  );
}

function WorkspaceToolbar({
  periods,
  activePeriod,
  onSelectPeriod,
  onRequestClosePeriod,
  onRequestReopenPeriod,
  onRequestReopenOrStartPeriod,
  lastSavedAt,
  lastDriveSavedAt,
}: {
  periods: Period[];
  activePeriod: Period;
  onSelectPeriod: (periodId: string) => void;
  onRequestClosePeriod: () => void;
  onRequestReopenPeriod: () => void;
  onRequestReopenOrStartPeriod: () => void;
  lastSavedAt: string;
  lastDriveSavedAt: string | null;
}) {
  const isClosed = activePeriod.status === 'closed';
  const sortedPeriodsDesc = useMemo(
    () => sortPeriodsChronologically(periods, true),
    [periods]
  );
  const openPeriod = useMemo(
    () => periods.find((p) => p.status === 'open') ?? null,
    [periods]
  );
  const hasAnyOpenPeriod = openPeriod !== null;
  const hasFollowingPeriod = periods.some(
    (p) => getPeriodSortValue(p) > getPeriodSortValue(activePeriod)
  );
  const closedRelativeLabel = useMemo(() => {
    if (!isClosed) return 'Veri girişine açık';
    if (!openPeriod) return 'Salt okunur kapalı dönem';
    const activeVal = getPeriodSortValue(activePeriod);
    const openVal = getPeriodSortValue(openPeriod);
    if (activeVal < openVal) return 'Salt okunur önceki dönem';
    if (activeVal > openVal) return 'Salt okunur sonraki dönem';
    return 'Salt okunur kapalı dönem';
  }, [isClosed, openPeriod, activePeriod]);

  const displayBackupTime = lastDriveSavedAt ?? lastSavedAt;

  return (
    <section className="theme-card border-b shadow-2xs">
      <div className="mx-auto max-w-[1440px]">
        <div className="flex flex-wrap items-center justify-between gap-4 px-6 py-3">
          <div className="flex flex-wrap items-center gap-4">
            <div className="flex items-center gap-2.5">
              <label
                htmlFor="period-select"
                className="text-sm font-semibold text-slate-600 whitespace-nowrap"
              >
                Dönem:
              </label>
              <select
                id="period-select"
                value={activePeriod.id}
                onChange={(e) => onSelectPeriod(e.target.value)}
                className="rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm font-bold text-slate-900 focus:border-slate-900 focus:outline-none"
              >
                {sortedPeriodsDesc.map((period) => (
                  <option key={period.id} value={period.id}>
                    {period.status === 'open'
                      ? period.label
                      : `${period.label} — Kapalı · Salt Okunur`}
                  </option>
                ))}
              </select>
            </div>

            <div className="flex flex-col leading-tight">
              <span
                className={`text-sm font-semibold ${
                  isClosed ? 'text-amber-700' : 'text-emerald-700'
                }`}
              >
                {closedRelativeLabel}
              </span>
              <span className="mt-0.5 font-mono text-xs font-medium text-slate-500 tabular-nums">
                Son yedekleme: {formatDateTime(displayBackupTime)}
              </span>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            {!isClosed ? (
              <button
                type="button"
                onClick={onRequestClosePeriod}
                className="inline-flex items-center gap-1.5 rounded-lg border border-amber-300 bg-amber-50 px-3.5 py-2 text-sm font-semibold text-amber-900 whitespace-nowrap shrink-0 transition-colors hover:bg-amber-100"
              >
                <Lock className="h-4 w-4" aria-hidden="true" />
                <span>
                  {hasFollowingPeriod
                    ? 'Dönemi Kilitle & Sıradakini Aç'
                    : 'Dönemi Kapat & Yeni Döneme Devret'}
                </span>
              </button>
            ) : (
              <>
                <button
                  type="button"
                  onClick={onRequestReopenPeriod}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-300 bg-emerald-50 px-3.5 py-2 text-sm font-semibold text-emerald-900 whitespace-nowrap shrink-0 transition-colors hover:bg-emerald-100"
                >
                  <LockOpen className="h-4 w-4" aria-hidden="true" />
                  <span>Dönemi Aç</span>
                </button>
                {!hasAnyOpenPeriod && (
                  <button
                    type="button"
                    onClick={onRequestReopenOrStartPeriod}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm font-semibold text-slate-800 whitespace-nowrap shrink-0 transition-colors hover:bg-slate-50"
                  >
                    <Plus className="h-4 w-4" aria-hidden="true" />
                    <span>Yeni Dönem Aç</span>
                  </button>
                )}
              </>
            )}
          </div>
        </div>
      </div>
    </section>
  );
}

function BottomBackupAndDriveBar({
  onExportExcel,
  onDownloadBackup,
  onImportBackup,
  needsDriveAuth,
  isLoggingIn,
  driveUserEmail,
  driveAutoSyncEnabled,
  isDriveSyncing,
  onGoogleSignIn,
  onToggleDriveAutoSync,
  onRequestDriveManualSave,
  onRequestDriveNewSnapshot,
  onOpenDriveLoadModal,
  authorizedEmailsCount,
  onOpenAuthorizedEmails,
}: {
  onExportExcel: () => void;
  onDownloadBackup: () => void;
  onImportBackup: (file: File) => void;
  needsDriveAuth: boolean;
  isLoggingIn: boolean;
  driveUserEmail: string | null;
  driveAutoSyncEnabled: boolean;
  isDriveSyncing: boolean;
  onGoogleSignIn: () => void;
  onToggleDriveAutoSync: () => void;
  onRequestDriveManualSave: () => void;
  onRequestDriveNewSnapshot: () => void;
  onOpenDriveLoadModal: () => void;
  authorizedEmailsCount: number;
  onOpenAuthorizedEmails: () => void;
}) {
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileChange = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      onImportBackup(file);
      e.target.value = '';
    }
  };

  return (
    <section className="mx-auto max-w-[1440px] px-6 pb-2">
      <div className="theme-card overflow-hidden rounded-xl border shadow-xs">
        <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
        <div className="theme-band flex flex-col gap-3.5 px-5 py-4 text-sm">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-3">
              <span className="inline-flex items-center gap-1.5 font-semibold text-slate-800">
                {needsDriveAuth ? (
                  <CloudOff className="h-4 w-4 text-slate-400" aria-hidden="true" />
                ) : (
                  <Cloud className="h-4 w-4 text-emerald-700" aria-hidden="true" />
                )}
                <span>Google Drive Kaydı</span>
              </span>

              {needsDriveAuth ? (
                <span className="text-slate-600">
                  Değişiklikten 10 sn sonra otomatik Drive yedeği için Google hesabınızla bağlanın
                </span>
              ) : (
                <div className="flex flex-wrap items-center gap-2 text-slate-600">
                  <span className="font-medium">{driveUserEmail ?? 'Bağlı hesap'}</span>
                  <span aria-hidden="true">·</span>
                  <span
                    className={
                      driveAutoSyncEnabled
                        ? 'font-semibold text-emerald-700'
                        : 'font-medium text-slate-500'
                    }
                  >
                    {isDriveSyncing
                      ? 'Drive’a yedekleniyor...'
                      : driveAutoSyncEnabled
                        ? 'Otomatik Drive yedeği aktif'
                        : 'Otomatik Drive yedeği duraklatıldı'}
                  </span>
                </div>
              )}
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 border-t border-slate-200/80 pt-3">
            {needsDriveAuth ? (
              <>
                <GoogleSignInButton
                  onClick={onGoogleSignIn}
                  disabled={isLoggingIn}
                  label={isLoggingIn ? 'Bağlanıyor...' : 'Drive ile Bağlan'}
                />
                <button
                  type="button"
                  onClick={onOpenAuthorizedEmails}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm font-medium text-slate-800 whitespace-nowrap transition-colors hover:bg-slate-50"
                >
                  <ShieldCheck className="h-4 w-4 text-emerald-700" aria-hidden="true" />
                  <span>Yetkili Gmail ({authorizedEmailsCount})</span>
                </button>
              </>
            ) : (
              <>
                <button
                  type="button"
                  onClick={onToggleDriveAutoSync}
                  className={`inline-flex items-center gap-1.5 rounded-lg border px-3 py-2 text-sm font-semibold whitespace-nowrap transition-colors ${
                    driveAutoSyncEnabled
                      ? 'border-emerald-300 bg-emerald-50 text-emerald-900 hover:bg-emerald-100'
                      : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  <span>
                    {driveAutoSyncEnabled
                      ? 'Otomatik Drive Kaydını Durdur'
                      : 'Otomatik Drive Kaydını Başlat'}
                  </span>
                </button>

                <button
                  type="button"
                  onClick={onRequestDriveManualSave}
                  disabled={isDriveSyncing}
                  className="theme-accent-btn inline-flex items-center gap-1.5 rounded-lg border px-3.5 py-2 text-sm font-semibold whitespace-nowrap transition-all disabled:opacity-50"
                >
                  <Cloud className="h-4 w-4" aria-hidden="true" />
                  <span>Drive’a Kaydet</span>
                </button>

                <button
                  type="button"
                  onClick={onRequestDriveNewSnapshot}
                  disabled={isDriveSyncing}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm font-medium text-slate-800 whitespace-nowrap transition-colors hover:bg-slate-50 disabled:opacity-50"
                >
                  <span>Yeni Kayıt Oluştur</span>
                </button>

                <button
                  type="button"
                  onClick={onOpenDriveLoadModal}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm font-medium text-slate-800 whitespace-nowrap transition-colors hover:bg-slate-50"
                >
                  <FolderOpen className="h-4 w-4" aria-hidden="true" />
                  <span>Drive’dan Yükle</span>
                </button>

                <button
                  type="button"
                  onClick={onOpenAuthorizedEmails}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm font-medium text-slate-800 whitespace-nowrap transition-colors hover:bg-slate-50"
                >
                  <ShieldCheck className="h-4 w-4 text-emerald-700" aria-hidden="true" />
                  <span>Yetkili Gmail ({authorizedEmailsCount})</span>
                </button>
              </>
            )}

            <button
              type="button"
              onClick={onExportExcel}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm font-semibold text-slate-800 whitespace-nowrap shrink-0 transition-colors hover:bg-slate-50"
            >
              <FileSpreadsheet className="h-4 w-4 text-emerald-700" aria-hidden="true" />
              <span>Excel İndir (.xlsx)</span>
            </button>

            <button
              type="button"
              onClick={onDownloadBackup}
              title="Tüm verileri JSON yedek dosyası olarak indir"
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm font-medium text-slate-700 whitespace-nowrap shrink-0 transition-colors hover:bg-slate-50"
            >
              <Download className="h-4 w-4" aria-hidden="true" />
              <span>Yedek İndir</span>
            </button>

            <input
              ref={fileInputRef}
              type="file"
              accept=".json,application/json"
              onChange={handleFileChange}
              className="hidden"
            />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              title="Daha önce indirilen JSON yedeğini geri yükle"
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm font-medium text-slate-700 whitespace-nowrap shrink-0 transition-colors hover:bg-slate-50"
            >
              <Upload className="h-4 w-4" aria-hidden="true" />
              <span>Yedek Yükle</span>
            </button>
          </div>
        </div>
      </div>
    </section>
  );
}

function ProductEntryCard({
  product,
  totalQty,
  todayQty,
  isLocked,
  onChangeTodayQty,
}: {
  product: Product;
  totalQty: number;
  todayQty: number;
  isLocked: boolean;
  onChangeTodayQty: (targetTodayQty: number) => void;
}) {
  const [inputText, setInputText] = useState<string>(() => formatQtyForInput(todayQty));
  const minTodayQty = 0;
  const isFis = isFisProduct(product.name);

  useEffect(() => {
    const currentParsed = parseDecimalQtyInput(inputText);
    if (currentParsed === null || currentParsed !== roundQty(todayQty)) {
      setInputText(formatQtyForInput(todayQty));
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [todayQty]);

  const commitTypedValue = (raw: string) => {
    const parsed = parseDecimalQtyInput(raw);
    if (parsed === null) {
      setInputText(formatQtyForInput(todayQty));
      return;
    }
    const clamped = Math.max(minTodayQty, parsed);
    setInputText(formatQtyForInput(clamped));
    if (clamped !== roundQty(todayQty)) {
      onChangeTodayQty(clamped);
    }
  };

  const handleStep = (delta: number) => {
    if (isLocked) return;
    const next = Math.max(minTodayQty, roundQty(todayQty + delta));
    setInputText(formatQtyForInput(next));
    if (next !== roundQty(todayQty)) {
      onChangeTodayQty(next);
    }
  };

  const uppercaseProductName = product.name.toLocaleUpperCase('tr-TR');

  return (
    <div
      style={
        todayQty > 0
          ? {
              borderColor: 'var(--theme-accent, #047857)',
              boxShadow: '0 0 0 1px var(--theme-accent-border, #a7f3d0)',
            }
          : undefined
      }
      className="theme-card flex h-full flex-col justify-between overflow-hidden rounded-lg border p-2.5 transition-all"
    >
      <div className="flex items-center gap-2.5">
        <div className="flex shrink-0 flex-col items-center gap-1">
          <ProductIconBadge productName={product.name} size="lg" />
          <div
            style={{ color: 'var(--theme-accent-text, #065f46)' }}
            className="text-center font-mono text-[11px] font-extrabold leading-none tabular-nums whitespace-nowrap"
          >
            {formatCurrency(product.price)}
          </div>
        </div>

        <div className="min-w-0 flex-1">
          <div
            className="break-words text-[15px] sm:text-base font-black leading-tight tracking-tight text-slate-950"
            title={uppercaseProductName}
          >
            {uppercaseProductName}
          </div>
        </div>
      </div>

      <div className="mt-2 border-t border-slate-100 pt-2">
        <div className="flex items-center justify-between gap-1">
          {isFis && (
            <button
              type="button"
              disabled={isLocked || todayQty <= minTodayQty}
              onClick={() => handleStep(-100)}
              aria-label={`${product.name} 100 azalt`}
              title="100 azalt"
              className="flex h-7 shrink-0 items-center justify-center rounded-md border border-slate-300 bg-slate-100 px-1.5 font-mono text-[11px] font-bold text-slate-800 transition-colors hover:bg-slate-200 disabled:cursor-not-allowed disabled:opacity-40"
            >
              -100
            </button>
          )}

          <button
            type="button"
            disabled={isLocked || todayQty <= minTodayQty}
            onClick={() => handleStep(-1)}
            aria-label={`${product.name} 1 azalt`}
            title="1 azalt"
            className={`flex h-7 shrink-0 items-center justify-center rounded-md border border-slate-300 bg-slate-50 text-slate-800 transition-colors hover:bg-slate-200 disabled:cursor-not-allowed disabled:opacity-40 ${
              isFis ? 'w-6' : 'w-8'
            }`}
          >
            <Minus className="h-3.5 w-3.5" />
          </button>

          <input
            type="text"
            inputMode="decimal"
            disabled={isLocked}
            value={inputText}
            onChange={(e) => {
              const val = e.target.value;
              setInputText(val);
              const trimmed = val.trim();
              if (
                trimmed === '' ||
                trimmed.endsWith(',') ||
                trimmed.endsWith('.') ||
                ((trimmed.includes(',') || trimmed.includes('.')) && trimmed.endsWith('0'))
              ) {
                return;
              }
              const parsed = parseDecimalQtyInput(trimmed);
              if (parsed !== null && parsed >= minTodayQty) {
                onChangeTodayQty(parsed);
              }
            }}
            onBlur={(e) => commitTypedValue(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                commitTypedValue(inputText);
              }
            }}
            aria-label={`${product.name} bugünkü adet`}
            className="h-7 w-full min-w-[2.2rem] rounded-md border border-slate-300 bg-slate-50 px-1 text-center font-mono text-sm font-bold text-slate-950 tabular-nums focus:border-slate-900 focus:bg-white focus:outline-none disabled:bg-slate-100 disabled:text-slate-400"
          />

          <button
            type="button"
            disabled={isLocked}
            onClick={() => handleStep(1)}
            aria-label={`${product.name} 1 artır`}
            title="1 artır"
            className={`theme-accent-btn flex h-7 shrink-0 items-center justify-center rounded-md border transition-all disabled:cursor-not-allowed disabled:opacity-40 ${
              isFis ? 'w-6' : 'w-8'
            }`}
          >
            <Plus className="h-3.5 w-3.5" />
          </button>

          {isFis && (
            <button
              type="button"
              disabled={isLocked}
              onClick={() => handleStep(100)}
              aria-label={`${product.name} 100 artır`}
              title="100 artır"
              className="theme-accent-btn flex h-7 shrink-0 items-center justify-center rounded-md border px-1.5 font-mono text-[11px] font-bold transition-all disabled:cursor-not-allowed disabled:opacity-40"
            >
              +100
            </button>
          )}
        </div>

        <div className="mt-1.5 flex items-center justify-end gap-1 text-[11px] font-medium text-slate-600">
          <span>
            Dönem Top:{' '}
            <span className="font-mono font-bold text-slate-950 tabular-nums">
              {formatQtyDisplay(totalQty)}
            </span>{' '}
            {product.unit}
          </span>
        </div>
      </div>
    </div>
  );
}

function CashEntryBar({
  personName,
  isLocked,
  paidAmount,
  remainingBalance,
  onAddCashCharge,
  onAddCashPayment,
}: {
  personName: string;
  isLocked: boolean;
  paidAmount: number;
  remainingBalance: number;
  onAddCashCharge: (amount: number) => void;
  onAddCashPayment: (amount: number) => void;
}) {
  const [cashText, setCashText] = useState('');
  const parsedAmount = Number(cashText.trim().replace(',', '.'));
  const isValidAmount = cashText.trim() !== '' && Number.isFinite(parsedAmount) && parsedAmount > 0;

  const handleCharge = () => {
    if (isLocked || !isValidAmount) return;
    onAddCashCharge(parsedAmount);
    setCashText('');
  };

  const handlePayment = () => {
    if (isLocked || !isValidAmount) return;
    onAddCashPayment(parsedAmount);
    setCashText('');
  };

  return (
    <div className="theme-card mt-2.5 flex flex-wrap items-center justify-between gap-3 rounded-lg border px-3.5 py-2.5 shadow-2xs">
      <div className="flex items-center gap-2.5">
        <ProductIconBadge productName="NAKİT" size="sm" />
        <div>
          <div className="text-xs font-bold text-slate-900">Nakit İşlemi Ekle</div>
          <div className="text-[11px] text-slate-500">
            Ödenen: <span className="font-mono font-semibold text-emerald-700 tabular-nums">{formatCurrency(paidAmount)}</span>
            <span className="mx-1.5" aria-hidden="true">·</span>
            Kalan Bakiye: <span className={`font-mono font-bold tabular-nums ${remainingBalance > 0 ? 'text-red-700' : 'text-emerald-700'}`}>{formatCurrency(remainingBalance)}</span>
          </div>
        </div>
      </div>

      <div className="flex flex-wrap items-center gap-2">
        <div className="relative">
          <input
            type="number"
            min="0"
            step="1"
            disabled={isLocked}
            value={cashText}
            onChange={(e) => setCashText(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                handleCharge();
              }
            }}
            placeholder="Nakit tutarı (TL)"
            aria-label={`${personName} nakit tutarı`}
            className="h-8 w-36 rounded-md border border-slate-300 bg-slate-50 px-2.5 text-right font-mono text-sm font-bold text-slate-950 tabular-nums placeholder:text-xs placeholder:font-normal placeholder:text-slate-400 focus:border-slate-900 focus:bg-white focus:outline-none disabled:bg-slate-100 disabled:text-slate-400"
          />
        </div>

        <button
          type="button"
          disabled={isLocked || !isValidAmount}
          onClick={handleCharge}
          className="theme-accent-btn inline-flex h-8 items-center gap-1.5 rounded-md border px-3 text-xs font-semibold whitespace-nowrap transition-all disabled:cursor-not-allowed disabled:border-slate-200 disabled:bg-slate-200 disabled:text-slate-400"
        >
          <Banknote className="h-3.5 w-3.5" aria-hidden="true" />
          <span>Borç Ekle</span>
        </button>

        <button
          type="button"
          disabled={isLocked || !isValidAmount}
          onClick={handlePayment}
          className="theme-accent-soft inline-flex h-8 items-center gap-1.5 rounded-md border px-3 text-xs font-semibold whitespace-nowrap transition-all disabled:cursor-not-allowed disabled:border-slate-200 disabled:bg-slate-100 disabled:text-slate-400"
        >
          <Plus className="h-3.5 w-3.5" aria-hidden="true" />
          <span>Borç Düş</span>
        </button>
      </div>
    </div>
  );
}

function LedgerWorkspace({
  period,
  products,
  people,
  selectedPersonId,
  currentDateKey,
  onSelectPerson,
  onSetTodayProductQty,
  onAddCashCharge,
  onAddCashPayment,
  onClearTodayPerson,
  onRequestReopenPeriod,
  currentTheme,
}: {
  period: Period;
  products: Product[];
  people: Person[];
  selectedPersonId: string;
  currentDateKey: string;
  onSelectPerson: (personId: string) => void;
  onSetTodayProductQty: (personId: string, productId: string, targetTodayQty: number) => void;
  onAddCashCharge: (personId: string, amount: number) => void;
  onAddCashPayment: (personId: string, amount: number) => void;
  onClearTodayPerson: (personId: string) => void;
  onRequestReopenPeriod: () => void;
  currentTheme: AppTheme;
}) {
  const [searchQuery, setSearchQuery] = useState('');
  const [expandedPersonId, setExpandedPersonId] = useState<string | null>(null);

  const isPeriodClosed = period.status === 'closed';
  const displayProducts =
    isPeriodClosed && period.productsSnapshot.length > 0 ? period.productsSnapshot : products;
  const sortedDisplayProducts = useMemo(
    () => sortProductsForDailyEntry(displayProducts),
    [displayProducts]
  );

  const summary = useMemo(() => {
    let totalTodayAmount = 0;
    let totalGross = 0;
    let totalPaid = 0;
    let totalPending = 0;
    let closedCount = 0;

    for (const person of people) {
      const account = period.accounts[person.id];
      const totals = getAccountTotals(account);
      const todayStats = getAccountTodayStats(account, currentDateKey);

      totalTodayAmount += todayStats.todayAmount;
      totalGross += totals.grossTotal;
      totalPaid += totals.paid;
      totalPending += totals.remaining;

      if (isPeriodClosed || account?.isClosed) {
        closedCount += 1;
      }
    }

    return {
      totalPeople: people.length,
      closedCount,
      totalTodayAmount,
      totalGross,
      totalPaid,
      totalPending,
    };
  }, [people, period, isPeriodClosed, currentDateKey]);

  const filteredPeople = useMemo(() => {
    const query = searchQuery.trim().toLocaleLowerCase('tr-TR');
    if (!query) return people;
    return people.filter(
      (person) =>
        person.name.toLocaleLowerCase('tr-TR').includes(query) ||
        String(person.orderNo).includes(query)
    );
  }, [people, searchQuery]);

  const handleToggleRow = (personId: string) => {
    onSelectPerson(personId);
    setExpandedPersonId((prev) => (prev === personId ? null : personId));
  };

  return (
    <div className="mx-auto max-w-[1440px] space-y-6 px-6 py-6">
      {isPeriodClosed && (
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-amber-300 bg-amber-50 px-5 py-3.5 text-sm text-amber-950">
          <div className="flex items-center gap-2.5">
            <Lock className="h-4 w-4 shrink-0 text-amber-700" aria-hidden="true" />
            <span>
              <strong>{period.label}</strong> dönemi kapatılmıştır. Geçmiş aya ait tüm ürün girişleri salt okunur olarak korunmaktadır.
            </span>
          </div>
          <div className="flex flex-wrap items-center gap-3">
            <span className="font-mono text-sm text-amber-800">
              Kapanış: {period.closedAt ? formatDateTime(period.closedAt) : '—'}
            </span>
            <button
              type="button"
              onClick={onRequestReopenPeriod}
              className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-300 bg-white px-3.5 py-2 text-sm font-semibold text-emerald-900 whitespace-nowrap transition-colors hover:bg-emerald-50"
            >
              <LockOpen className="h-4 w-4" aria-hidden="true" />
              <span>Dönemi Aç</span>
            </button>
          </div>
        </div>
      )}

      <div className="theme-card overflow-hidden rounded-xl border shadow-xs">
        <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
        <div className="relative flex flex-wrap items-center justify-between gap-4 border-b px-6 py-4" style={{ borderBottomColor: 'var(--theme-card-border, #e2e8f0)' }}>
          <ThemeBlockOrnament motif={currentTheme.motif} className="absolute top-1 right-4 h-14 w-24 opacity-60" />
          <div className="relative flex items-center gap-3.5">
            <span className="theme-icon-badge flex h-11 w-11 shrink-0 items-center justify-center rounded-xl border shadow-2xs" aria-hidden="true">
              <BookOpenCheck className="h-5 w-5" />
            </span>
            <div>
              <h1 className="text-xl font-bold text-slate-900">
                Günlük Ürün Girişi · Kişi Listesi
              </h1>
              <p className="mt-0.5 text-sm text-slate-500">
                Veri girişi yapmak istediğiniz kişinin üzerine tıklayın; ürünler ve nakit girişi satır altında açılır.
              </p>
            </div>
          </div>

          <div className="relative z-10">
            <Search
              className="pointer-events-none absolute top-1/2 left-3.5 h-4 w-4 -translate-y-1/2 text-slate-400"
              aria-hidden="true"
            />
            <input
              type="search"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Ad veya sıra no ara..."
              className="w-64 rounded-lg border border-slate-300 bg-white py-2 pr-3.5 pl-10 text-sm text-slate-900 placeholder:text-slate-400 focus:border-slate-900 focus:outline-none"
            />
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-sm sm:text-[15px]">
            <thead className="theme-thead border-b text-xs sm:text-sm text-slate-700">
              <tr>
                <th className="w-14 px-5 py-3.5 font-bold">#</th>
                <th className="px-5 py-3.5 font-bold">Ad Soyad</th>
                <th className="px-5 py-3.5 text-right font-bold">Bugünkü Tutar</th>
                <th className="px-5 py-3.5 text-right font-bold">Dönem Toplam Hesabı</th>
                <th className="w-32 px-5 py-3.5 text-right font-bold">Temizle</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {filteredPeople.length === 0 ? (
                <tr>
                  <td colSpan={5} className="px-5 py-12 text-center text-base text-slate-500">
                    Arama kriterine uygun kişi bulunamadı.
                  </td>
                </tr>
              ) : (
                filteredPeople.map((person) => {
                  const account = period.accounts[person.id];
                  const totals = getAccountTotals(account);
                  const todayStats = getAccountTodayStats(account, currentDateKey);
                  const isExpanded = expandedPersonId === person.id;
                  const isRowLocked = isPeriodClosed || Boolean(account?.isClosed);
                  const hasTodayLogs = Boolean(
                    account?.logs?.some((log) => getLocalDateKey(log.timestamp) === currentDateKey)
                  );
                  const hasTodayActivity =
                    hasTodayLogs &&
                    (todayStats.todayAmount !== 0 ||
                      Object.values(todayStats.todayQuantities).some((q) => q !== 0));

                  return (
                    <Fragment key={person.id}>
                      <tr
                        onClick={() => handleToggleRow(person.id)}
                        className={`cursor-pointer transition-colors ${
                          isExpanded ? 'theme-row-expanded' : 'theme-row-hover'
                        }`}
                      >
                        <td className="px-5 py-3.5 font-mono text-sm text-slate-500 tabular-nums">
                          {person.orderNo}
                        </td>
                        <td className="px-5 py-3.5">
                          <div className="flex items-center gap-2.5">
                            {isExpanded ? (
                              <ChevronDown className="h-4 w-4 shrink-0 text-emerald-700" aria-hidden="true" />
                            ) : (
                              <ChevronRight className="h-4 w-4 shrink-0 text-slate-400" aria-hidden="true" />
                            )}
                            <span className="text-[15px] font-bold text-slate-900">{person.name}</span>
                            {isRowLocked && (
                              <span className="inline-flex items-center gap-1 text-xs font-semibold text-amber-700">
                                <Lock className="h-3.5 w-3.5" aria-hidden="true" />
                                <span>Kapalı</span>
                              </span>
                            )}
                          </div>
                        </td>
                        <td
                          className={`px-5 py-3.5 text-right font-mono text-base font-bold tabular-nums whitespace-nowrap ${
                            todayStats.todayAmount > 0 ? 'text-emerald-700' : 'text-slate-500'
                          }`}
                        >
                          {formatCurrency(todayStats.todayAmount)}
                        </td>
                        <td className="px-5 py-3.5 text-right font-mono text-base font-bold text-slate-950 tabular-nums whitespace-nowrap">
                          {formatCurrency(totals.grossTotal)}
                        </td>
                        <td
                          className="px-5 py-3.5 text-right"
                          onClick={(e) => e.stopPropagation()}
                        >
                          <button
                            type="button"
                            disabled={isRowLocked || !hasTodayActivity}
                            onClick={() => onClearTodayPerson(person.id)}
                            title="Bu kişi için bugün girilen veriyi temizle"
                            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-sm font-medium text-slate-700 whitespace-nowrap transition-colors hover:border-red-200 hover:bg-red-50 hover:text-red-700 disabled:cursor-not-allowed disabled:opacity-40"
                          >
                            <Eraser className="h-3.5 w-3.5" aria-hidden="true" />
                            <span>Temizle</span>
                          </button>
                        </td>
                      </tr>

                      {isExpanded && (
                        <tr className="theme-band">
                          <td colSpan={5} className="px-4 py-3.5">
                            {isRowLocked && (
                              <div className="mb-3 flex items-center gap-2 rounded-lg border border-amber-200 bg-amber-50 px-3.5 py-2 text-xs font-medium text-amber-900">
                                <Lock className="h-4 w-4 shrink-0" aria-hidden="true" />
                                <span>
                                  Bu hesap dönem için kapatılmıştır. Veri girişi salt okunur moddadır.
                                </span>
                              </div>
                            )}

                            <div className="grid grid-cols-2 gap-2 sm:grid-cols-3 md:grid-cols-4 lg:grid-cols-5 xl:grid-cols-6">
                              {sortedDisplayProducts.map((product) => {
                                const totalQty = account?.quantities[product.id] ?? 0;
                                const todayQty = todayStats.todayQuantities[product.id] ?? 0;

                                return (
                                  <ProductEntryCard
                                    key={product.id}
                                    product={product}
                                    totalQty={totalQty}
                                    todayQty={todayQty}
                                    isLocked={isRowLocked}
                                    onChangeTodayQty={(targetTodayQty) =>
                                      onSetTodayProductQty(person.id, product.id, targetTodayQty)
                                    }
                                  />
                                );
                              })}
                            </div>

                            <CashEntryBar
                              personName={person.name}
                              isLocked={isRowLocked}
                              paidAmount={totals.paid}
                              remainingBalance={totals.remaining}
                              onAddCashCharge={(amount) => onAddCashCharge(person.id, amount)}
                              onAddCashPayment={(amount) => onAddCashPayment(person.id, amount)}
                            />

                            <div className="mt-2.5 flex flex-wrap items-center justify-between gap-2 border-t border-slate-200 pt-2.5 text-xs">
                              <span className="text-slate-700">
                                {person.name} · Bugünkü toplam:{' '}
                                <span className="font-mono text-sm font-bold text-slate-950 tabular-nums">
                                  {formatCurrency(todayStats.todayAmount)}
                                </span>
                              </span>
                              <button
                                type="button"
                                disabled={isRowLocked || !hasTodayActivity}
                                onClick={() => onClearTodayPerson(person.id)}
                                className="inline-flex items-center gap-1.5 rounded-md border border-red-200 bg-white px-3 py-1.5 text-xs font-semibold text-red-700 transition-colors hover:bg-red-50 disabled:cursor-not-allowed disabled:border-slate-200 disabled:text-slate-400"
                              >
                                <Eraser className="h-3.5 w-3.5" aria-hidden="true" />
                                <span>Bugünü Temizle</span>
                              </button>
                            </div>
                          </td>
                        </tr>
                      )}
                    </Fragment>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>

      <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4">
        <div className="theme-card relative overflow-hidden rounded-xl border shadow-xs">
          <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
          <ThemeBlockOrnament motif={currentTheme.motif} className="absolute right-2 bottom-1 h-12 w-20 opacity-50" />
          <div className="relative px-5 py-4.5">
            <div className="flex items-center justify-between gap-2">
              <p className="text-sm font-semibold text-slate-600">Kayıtlı Kişi</p>
              <span className="theme-icon-badge flex h-8 w-8 items-center justify-center rounded-lg border" aria-hidden="true">
                <Users className="h-4 w-4" />
              </span>
            </div>
            <p className="mt-2 font-mono text-3xl font-bold text-slate-950 tabular-nums">
              {summary.totalPeople}
            </p>
            <p className="mt-1 text-sm text-slate-500">
              {summary.totalPeople - summary.closedCount} açık · {summary.closedCount} kapalı hesap
            </p>
          </div>
        </div>

        <div className="theme-card relative overflow-hidden rounded-xl border shadow-xs">
          <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
          <ThemeBlockOrnament motif={currentTheme.motif} className="absolute right-2 bottom-1 h-12 w-20 opacity-50" />
          <div className="relative px-5 py-4.5">
            <div className="flex items-center justify-between gap-2">
              <p className="text-sm font-semibold text-slate-600">Bugün Oluşan Tüm Hesap</p>
              <span className="theme-icon-badge flex h-8 w-8 items-center justify-center rounded-lg border" aria-hidden="true">
                <Banknote className="h-4 w-4" />
              </span>
            </div>
            <p className="mt-2 font-mono text-3xl font-bold text-emerald-700 tabular-nums">
              {formatCurrency(summary.totalTodayAmount)}
            </p>
            <p className="mt-1 text-sm text-slate-500">Bugün girilen ürün ve nakit toplamı</p>
          </div>
        </div>

        <div className="theme-card relative overflow-hidden rounded-xl border shadow-xs">
          <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
          <ThemeBlockOrnament motif={currentTheme.motif} className="absolute right-2 bottom-1 h-12 w-20 opacity-50" />
          <div className="relative px-5 py-4.5">
            <div className="flex items-center justify-between gap-2">
              <p className="text-sm font-semibold text-slate-600">Tüm Dönem Hesap Toplamı</p>
              <span className="theme-icon-badge flex h-8 w-8 items-center justify-center rounded-lg border" aria-hidden="true">
                <Wallet className="h-4 w-4" />
              </span>
            </div>
            <p className="mt-2 font-mono text-3xl font-bold text-slate-950 tabular-nums">
              {formatCurrency(summary.totalGross)}
            </p>
            <p className="mt-1 text-sm text-slate-500">
              {period.label} (Devir + Ürünler) · Ödenen: {formatCurrency(summary.totalPaid)}
            </p>
          </div>
        </div>

        <div className="theme-card relative overflow-hidden rounded-xl border shadow-xs">
          <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
          <ThemeBlockOrnament motif={currentTheme.motif} className="absolute right-2 bottom-1 h-12 w-20 opacity-50" />
          <div className="relative px-5 py-4.5">
            <div className="flex items-center justify-between gap-2">
              <p className="text-sm font-semibold text-slate-600">Bekleyen Ödemelerin Tamamı</p>
              <span className="theme-icon-badge flex h-8 w-8 items-center justify-center rounded-lg border" aria-hidden="true">
                <AlertCircle className="h-4 w-4" />
              </span>
            </div>
            <p className="mt-2 font-mono text-3xl font-bold text-red-700 tabular-nums">
              {formatCurrency(summary.totalPending)}
            </p>
            <p className="mt-1 text-sm text-slate-500">Tahsil edilmeyi bekleyen toplam bakiye</p>
          </div>
        </div>
      </div>
    </div>
  );
}

type AccountFilterMode = 'all' | 'with-balance' | 'open' | 'closed';

function AccountsView({
  periods,
  period,
  people,
  products,
  currentDateKey,
  whatsappSentMap,
  lastWhatsAppSentByPerson,
  onUpdatePaidAmount,
  onTogglePersonClosed,
  onMarkWhatsAppSent,
  onRequestReopenPeriod,
  onNotify,
  currentTheme,
}: {
  periods: Period[];
  period: Period;
  people: Person[];
  products: Product[];
  currentDateKey: string;
  whatsappSentMap: Record<string, string>;
  lastWhatsAppSentByPerson: Record<string, string>;
  onUpdatePaidAmount: (personId: string, paidAmount: number) => void;
  onTogglePersonClosed: (personId: string) => void;
  onMarkWhatsAppSent: (personId: string) => void;
  onRequestReopenPeriod: () => void;
  onNotify: (msg: string) => void;
  currentTheme: AppTheme;
}) {
  const [searchQuery, setSearchQuery] = useState('');
  const [filterMode, setFilterMode] = useState<AccountFilterMode>('all');
  const [selectedPersonIds, setSelectedPersonIds] = useState<string[]>([]);
  const [isExportingAccounts, setIsExportingAccounts] = useState(false);

  const isPeriodClosed = period.status === 'closed';

  useEffect(() => {
    const validIds = new Set(people.map((p) => p.id));
    setSelectedPersonIds((prev) => prev.filter((id) => validIds.has(id)));
  }, [people]);

  const summary = useMemo(() => {
    let totalGross = 0;
    let totalPaid = 0;
    let totalRemaining = 0;
    let closedCount = 0;

    for (const person of people) {
      const account = period.accounts[person.id];
      const totals = getAccountTotals(account);
      totalGross += totals.grossTotal;
      totalPaid += totals.paid;
      totalRemaining += totals.remaining;
      if (isPeriodClosed || account?.isClosed) {
        closedCount += 1;
      }
    }

    return {
      totalPeople: people.length,
      closedCount,
      totalGross,
      totalPaid,
      totalRemaining,
    };
  }, [people, period, isPeriodClosed]);

  const filteredPeople = useMemo(() => {
    const query = searchQuery.trim().toLocaleLowerCase('tr-TR');
    return people.filter((person) => {
      const account = period.accounts[person.id];
      const totals = getAccountTotals(account);
      const isRowLocked = isPeriodClosed || Boolean(account?.isClosed);

      if (filterMode === 'with-balance' && totals.remaining <= 0) return false;
      if (filterMode === 'open' && isRowLocked) return false;
      if (filterMode === 'closed' && !isRowLocked) return false;

      if (!query) return true;
      return (
        person.name.toLocaleLowerCase('tr-TR').includes(query) ||
        person.phone.toLowerCase().includes(query) ||
        String(person.orderNo).includes(query)
      );
    });
  }, [people, period, searchQuery, filterMode, isPeriodClosed]);

  const selectedSet = useMemo(() => new Set(selectedPersonIds), [selectedPersonIds]);
  const allFilteredSelected =
    filteredPeople.length > 0 && filteredPeople.every((p) => selectedSet.has(p.id));

  const toggleSelectPerson = (personId: string) => {
    setSelectedPersonIds((prev) =>
      prev.includes(personId) ? prev.filter((id) => id !== personId) : [...prev, personId]
    );
  };

  const toggleSelectAllFiltered = () => {
    const filteredIds = filteredPeople.map((p) => p.id);
    if (allFilteredSelected) {
      const filteredIdSet = new Set(filteredIds);
      setSelectedPersonIds((prev) => prev.filter((id) => !filteredIdSet.has(id)));
    } else {
      setSelectedPersonIds((prev) => Array.from(new Set([...prev, ...filteredIds])));
    }
  };

  const handleExportAccountsExcel = async (forceAll: boolean) => {
    if (isExportingAccounts) return;
    let targetPeople: Person[];
    let scopeLabel: string;

    if (forceAll) {
      targetPeople = people;
      scopeLabel = 'Tüm Kişiler';
    } else if (selectedPersonIds.length > 0) {
      targetPeople = people.filter((p) => selectedSet.has(p.id));
      scopeLabel =
        targetPeople.length === 1
          ? targetPeople[0].name
          : `Seçili ${targetPeople.length} Kişi`;
    } else if (searchQuery.trim() !== '' || filterMode !== 'all') {
      targetPeople = filteredPeople;
      scopeLabel =
        targetPeople.length === 1
          ? targetPeople[0].name
          : `Listelenen ${targetPeople.length} Kişi`;
    } else {
      targetPeople = people;
      scopeLabel = 'Tüm Kişiler';
    }

    if (targetPeople.length === 0) {
      onNotify('Excel dökümü için en az bir kişi seçin veya listeleyin.');
      return;
    }

    setIsExportingAccounts(true);
    try {
      await exportMultiPeriodAccountsToExcel(periods, targetPeople, products, scopeLabel);
      onNotify(`${scopeLabel} için tüm aylar Excel dökümü indirildi.`);
    } catch {
      onNotify('Excel dökümü oluşturulurken bir hata oluştu.');
    } finally {
      setIsExportingAccounts(false);
    }
  };

  const primaryExportLabel =
    selectedPersonIds.length > 0
      ? `Seçili Excel (${selectedPersonIds.length})`
      : searchQuery.trim() !== '' || filterMode !== 'all'
        ? `Listelenen Excel (${filteredPeople.length})`
        : 'Tüm Aylar Excel';

  return (
    <div className="mx-auto max-w-[1440px] space-y-6 px-6 py-6">
      {isPeriodClosed && (
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-amber-300 bg-amber-50 px-4 py-3 text-sm text-amber-950">
          <div className="flex items-center gap-2.5">
            <Lock className="h-4 w-4 shrink-0 text-amber-700" aria-hidden="true" />
            <span>
              <strong>{period.label}</strong> dönemi kapatılmıştır. Ödemeler ve hesap durumları salt okunur olarak görüntülenmektedir.
            </span>
          </div>
          <div className="flex flex-wrap items-center gap-3">
            <span className="font-mono text-xs text-amber-800">
              Kapanış: {period.closedAt ? formatDateTime(period.closedAt) : '—'}
            </span>
            <button
              type="button"
              onClick={onRequestReopenPeriod}
              className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-300 bg-white px-3 py-1.5 text-xs font-semibold text-emerald-900 whitespace-nowrap transition-colors hover:bg-emerald-50"
            >
              <LockOpen className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Dönemi Aç</span>
            </button>
          </div>
        </div>
      )}

      <div className="theme-card overflow-hidden rounded-xl border shadow-xs">
        <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
        <div className="relative flex flex-wrap items-center justify-between gap-4 border-b px-6 py-4" style={{ borderBottomColor: 'var(--theme-card-border, #e2e8f0)' }}>
          <ThemeBlockOrnament motif={currentTheme.motif} className="absolute top-1 right-4 h-14 w-24 opacity-60" />
          <div className="relative flex items-center gap-3.5">
            <span className="theme-icon-badge flex h-11 w-11 shrink-0 items-center justify-center rounded-xl border shadow-2xs" aria-hidden="true">
              <Wallet className="h-5 w-5" />
            </span>
            <div>
              <h1 className="text-xl font-bold text-slate-900">
                {period.label} — Hesaplar ve Ödeme Takibi
              </h1>
              <p className="mt-0.5 text-sm text-slate-500">
                Toplam dönemlik borçları görüntüleyin, ödenen tutarları girip kalan bakiyeyi otomatik düşürün ve kişi/tümü için tüm ayların Excel dökümünü alın.
              </p>
            </div>
          </div>

          <div className="relative z-10 flex flex-wrap items-center gap-2.5">
            <div className="relative">
              <Search
                className="pointer-events-none absolute top-1/2 left-3.5 h-4 w-4 -translate-y-1/2 text-slate-400"
                aria-hidden="true"
              />
              <input
                type="search"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Ad, sıra veya telefon ara..."
                className="w-56 rounded-lg border border-slate-300 bg-white py-2 pr-3.5 pl-10 text-sm text-slate-900 placeholder:text-slate-400 focus:border-slate-900 focus:outline-none"
              />
            </div>

            <div className="flex items-center gap-1.5">
              <button
                type="button"
                disabled={isExportingAccounts || people.length === 0}
                onClick={() => void handleExportAccountsExcel(false)}
                title="Seçilen kişi(ler) veya tüm kişiler için tüm aylara ait ödeme, kalan borç ve ürün adetlerini Excel (.xlsx) olarak indir"
                className="theme-accent-btn inline-flex items-center gap-1.5 rounded-lg border px-3 py-2 text-sm font-semibold whitespace-nowrap transition-all disabled:cursor-not-allowed disabled:opacity-50"
              >
                <FileSpreadsheet className="h-4 w-4 shrink-0" aria-hidden="true" />
                <span>{isExportingAccounts ? 'Hazırlanıyor...' : primaryExportLabel}</span>
              </button>

              {(selectedPersonIds.length > 0 ||
                searchQuery.trim() !== '' ||
                filterMode !== 'all') && (
                <button
                  type="button"
                  disabled={isExportingAccounts || people.length === 0}
                  onClick={() => void handleExportAccountsExcel(true)}
                  title="Seçim veya filtreden bağımsız olarak tüm kişilerin tüm aylar Excel dökümünü indir"
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm font-semibold text-slate-800 whitespace-nowrap transition-colors hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-50"
                >
                  <Download className="h-4 w-4 shrink-0" aria-hidden="true" />
                  <span>Tümü</span>
                </button>
              )}
            </div>

            <div className="theme-band flex items-center gap-1 rounded-lg border p-1">
              {(
                [
                  { id: 'all', label: 'Tümü' },
                  { id: 'with-balance', label: 'Borçlu' },
                  { id: 'open', label: 'Açık' },
                  { id: 'closed', label: 'Kapalı' },
                ] as { id: AccountFilterMode; label: string }[]
              ).map((tab) => (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setFilterMode(tab.id)}
                  className={`rounded-md px-3 py-1.5 text-sm font-semibold whitespace-nowrap transition-colors ${
                    filterMode === tab.id
                      ? 'theme-accent-btn shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </div>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-sm sm:text-[15px]">
            <thead className="theme-thead border-b text-xs sm:text-sm text-slate-700">
              <tr>
                <th className="w-11 px-4 py-3.5 text-center">
                  <input
                    type="checkbox"
                    checked={allFilteredSelected}
                    onChange={toggleSelectAllFiltered}
                    aria-label="Listelenen tüm kişileri seç"
                    title="Tümünü seç / kaldır"
                    className="h-4 w-4 cursor-pointer rounded border-slate-300 accent-emerald-700"
                  />
                </th>
                <th className="w-12 px-3 py-3.5 font-bold">#</th>
                <th className="min-w-[200px] px-5 py-3.5 font-bold">Ad Soyad</th>
                <th className="px-5 py-3.5 text-right font-bold">Toplam Dönemlik Borç</th>
                <th className="w-40 px-5 py-3.5 text-right font-bold">Ödenen (TL)</th>
                <th className="px-5 py-3.5 text-right font-bold">Kalan Bakiye</th>
                <th className="px-5 py-3.5 text-right font-bold">İşlemler</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filteredPeople.length === 0 ? (
                <tr>
                  <td colSpan={7} className="px-5 py-12 text-center text-base text-slate-500">
                    Arama kriterine uygun kişi bulunamadı.
                  </td>
                </tr>
              ) : (
                filteredPeople.map((person) => {
                  const account = period.accounts[person.id];
                  const totals = getAccountTotals(account);
                  const isRowLocked = isPeriodClosed || Boolean(account?.isClosed);
                  const waUrl = buildWhatsAppUrl(person.phone, totals.remaining);
                  const waSentAt = whatsappSentMap[`${period.id}:${person.id}`];
                  const isWaSentToday = Boolean(
                    waSentAt && getLocalDateKey(waSentAt) === currentDateKey
                  );
                  const lastGlobalWaSentAt = lastWhatsAppSentByPerson[person.id];
                  const isChecked = selectedSet.has(person.id);

                  return (
                    <tr
                      key={person.id}
                      className={`theme-row-hover ${isChecked ? 'bg-emerald-50/40' : ''}`}
                    >
                      <td className="px-4 py-3.5 text-center">
                        <input
                          type="checkbox"
                          checked={isChecked}
                          onChange={() => toggleSelectPerson(person.id)}
                          aria-label={`${person.name} Excel dökümü için seç`}
                          className="h-4 w-4 cursor-pointer rounded border-slate-300 accent-emerald-700"
                        />
                      </td>
                      <td className="px-3 py-3.5 font-mono text-sm text-slate-500 tabular-nums">
                        {person.orderNo}
                      </td>
                      <td className="px-5 py-3.5">
                        <div className="flex items-center gap-2">
                          <span className="text-[15px] font-bold text-slate-900">
                            {person.name}
                          </span>
                          {isRowLocked && (
                            <span className="inline-flex items-center gap-1 text-xs font-semibold text-amber-700">
                              <Lock className="h-3.5 w-3.5" aria-hidden="true" />
                              <span>Kapalı</span>
                            </span>
                          )}
                        </div>
                        <div className="mt-0.5 text-xs text-slate-500">
                          {person.phone ? (
                            <span className="font-mono">{person.phone}</span>
                          ) : (
                            <span>Telefon girilmedi</span>
                          )}
                          {totals.carryOver !== 0 && (
                            <>
                              <span className="mx-1.5" aria-hidden="true">·</span>
                              <span>
                                Devir:{' '}
                                <span className="font-mono tabular-nums">
                                  {formatCurrency(totals.carryOver)}
                                </span>
                              </span>
                            </>
                          )}
                        </div>
                      </td>
                      <td className="px-5 py-3.5 text-right font-mono text-base font-bold text-slate-800 tabular-nums whitespace-nowrap">
                        {formatCurrency(totals.grossTotal)}
                      </td>
                      <td className="px-5 py-3.5 text-right">
                        <input
                          type="number"
                          min="0"
                          step="1"
                          disabled={isRowLocked}
                          value={account?.paidAmount ? String(account.paidAmount) : ''}
                          onChange={(e) => {
                            const val = Number(e.target.value);
                            onUpdatePaidAmount(
                              person.id,
                              Number.isFinite(val) && val >= 0 ? val : 0
                            );
                          }}
                          placeholder="0"
                          aria-label={`${person.name} ödenen tutar`}
                          className="w-32 rounded-lg border border-slate-300 bg-white px-3 py-2 text-right font-mono text-sm font-bold text-slate-900 tabular-nums focus:border-slate-900 focus:outline-none disabled:bg-slate-100 disabled:text-slate-400"
                        />
                      </td>
                      <td
                        className={`px-5 py-3.5 text-right font-mono text-base font-bold tabular-nums whitespace-nowrap ${
                          totals.remaining > 0 ? 'text-red-700' : 'text-emerald-700'
                        }`}
                      >
                        {formatCurrency(totals.remaining)}
                      </td>
                      <td className="px-5 py-3.5 text-right">
                        <div className="inline-flex flex-wrap items-start justify-end gap-2">
                          <div className="flex flex-col items-end gap-1">
                            <div className="flex flex-wrap items-center justify-end gap-1.5">
                              {waUrl ? (
                                isWaSentToday ? (
                                  <>
                                    <span
                                      title={`Gönderim zamanı: ${formatDateTime(waSentAt)}`}
                                      className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-300 bg-emerald-50 px-3 py-2 text-xs sm:text-sm font-semibold text-emerald-800 whitespace-nowrap"
                                    >
                                      <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-700" aria-hidden="true" />
                                      <span>WhatsApp Mesajı Gönderildi</span>
                                    </span>
                                    <a
                                      href={waUrl}
                                      onClick={() => onMarkWhatsAppSent(person.id)}
                                      title={`WhatsApp uygulamasıyla tekrar gönder: "${buildWhatsAppMessage(totals.remaining)}"`}
                                      className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-700 px-3 py-2 text-xs sm:text-sm font-semibold text-white whitespace-nowrap transition-colors hover:bg-emerald-800"
                                    >
                                      <RefreshCw className="h-3.5 w-3.5" aria-hidden="true" />
                                      <span>Tekrar Gönder</span>
                                    </a>
                                  </>
                                ) : (
                                  <a
                                    href={waUrl}
                                    onClick={() => onMarkWhatsAppSent(person.id)}
                                    title={`WhatsApp uygulaması ile doğrudan gönder: "${buildWhatsAppMessage(totals.remaining)}"`}
                                    className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-700 px-3.5 py-2 text-sm font-semibold text-white whitespace-nowrap transition-colors hover:bg-emerald-800"
                                  >
                                    <MessageCircle className="h-4 w-4" aria-hidden="true" />
                                    <span>WhatsApp Gönder</span>
                                  </a>
                                )
                              ) : (
                                <button
                                  type="button"
                                  disabled
                                  title="WhatsApp göndermek için Kişi Yönetimi ekranından telefon numarası giriniz"
                                  className="inline-flex cursor-not-allowed items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-100 px-3.5 py-2 text-sm font-medium text-slate-400 whitespace-nowrap"
                                >
                                  <MessageCircle className="h-4 w-4" aria-hidden="true" />
                                  <span>Telefon Yok</span>
                                </button>
                              )}
                            </div>

                            <span className="text-[11px] font-medium text-slate-500 tabular-nums whitespace-nowrap">
                              Son mesaj:{' '}
                              {lastGlobalWaSentAt ? formatDateTime(lastGlobalWaSentAt) : 'Henüz gönderilmedi'}
                            </span>
                          </div>

                          {!isPeriodClosed && (
                            <button
                              type="button"
                              onClick={() => onTogglePersonClosed(person.id)}
                              className={`inline-flex items-center gap-1.5 rounded-lg border px-3 py-2 text-sm font-medium whitespace-nowrap transition-colors ${
                                account?.isClosed
                                  ? 'border-amber-300 bg-amber-50 text-amber-800 hover:bg-amber-100'
                                  : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-100'
                              }`}
                            >
                              {account?.isClosed ? (
                                <>
                                  <LockOpen className="h-4 w-4" aria-hidden="true" />
                                  <span>Hesabı Aç</span>
                                </>
                              ) : (
                                <>
                                  <Lock className="h-4 w-4" aria-hidden="true" />
                                  <span>Hesabı Kapat</span>
                                </>
                              )}
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>

      <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4">
        <div className="theme-card relative overflow-hidden rounded-xl border shadow-xs">
          <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
          <ThemeBlockOrnament motif={currentTheme.motif} className="absolute right-2 bottom-1 h-12 w-20 opacity-50" />
          <div className="relative px-5 py-4.5">
            <div className="flex items-center justify-between gap-2">
              <p className="text-sm font-semibold text-slate-600">Kayıtlı Kişi</p>
              <span className="theme-icon-badge flex h-8 w-8 items-center justify-center rounded-lg border" aria-hidden="true">
                <Users className="h-4 w-4" />
              </span>
            </div>
            <p className="mt-2 font-mono text-3xl font-bold text-slate-950 tabular-nums">
              {summary.totalPeople}
            </p>
            <p className="mt-1 text-sm text-slate-500">
              {summary.totalPeople - summary.closedCount} açık · {summary.closedCount} kapalı hesap
            </p>
          </div>
        </div>

        <div className="theme-card relative overflow-hidden rounded-xl border shadow-xs">
          <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
          <ThemeBlockOrnament motif={currentTheme.motif} className="absolute right-2 bottom-1 h-12 w-20 opacity-50" />
          <div className="relative px-5 py-4.5">
            <div className="flex items-center justify-between gap-2">
              <p className="text-sm font-semibold text-slate-600">Toplam Dönemlik Borç</p>
              <span className="theme-icon-badge flex h-8 w-8 items-center justify-center rounded-lg border" aria-hidden="true">
                <Wallet className="h-4 w-4" />
              </span>
            </div>
            <p className="mt-2 font-mono text-3xl font-bold text-slate-950 tabular-nums">
              {formatCurrency(summary.totalGross)}
            </p>
            <p className="mt-1 text-sm text-slate-500">{period.label} dönemi toplamı</p>
          </div>
        </div>

        <div className="theme-card relative overflow-hidden rounded-xl border shadow-xs">
          <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
          <ThemeBlockOrnament motif={currentTheme.motif} className="absolute right-2 bottom-1 h-12 w-20 opacity-50" />
          <div className="relative px-5 py-4.5">
            <div className="flex items-center justify-between gap-2">
              <p className="text-sm font-semibold text-slate-600">Toplam Ödenen</p>
              <span className="theme-icon-badge flex h-8 w-8 items-center justify-center rounded-lg border" aria-hidden="true">
                <Banknote className="h-4 w-4" />
              </span>
            </div>
            <p className="mt-2 font-mono text-3xl font-bold text-emerald-700 tabular-nums">
              {formatCurrency(summary.totalPaid)}
            </p>
            <p className="mt-1 text-sm text-slate-500">Tahsil edilen tutar</p>
          </div>
        </div>

        <div className="theme-card relative overflow-hidden rounded-xl border shadow-xs">
          <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
          <ThemeBlockOrnament motif={currentTheme.motif} className="absolute right-2 bottom-1 h-12 w-20 opacity-50" />
          <div className="relative px-5 py-4.5">
            <div className="flex items-center justify-between gap-2">
              <p className="text-sm font-semibold text-slate-600">Toplam Kalan Bakiye</p>
              <span className="theme-icon-badge flex h-8 w-8 items-center justify-center rounded-lg border" aria-hidden="true">
                <AlertCircle className="h-4 w-4" />
              </span>
            </div>
            <p className="mt-2 font-mono text-3xl font-bold text-red-700 tabular-nums">
              {formatCurrency(summary.totalRemaining)}
            </p>
            <p className="mt-1 text-sm text-slate-500">Bekleyen toplam alacak</p>
          </div>
        </div>
      </div>
    </div>
  );
}

function PeopleManager({
  people,
  archivedPeople,
  onAddPerson,
  onUpdatePerson,
  onRequestRemovePerson,
  onReactivatePerson,
  currentTheme,
}: {
  people: Person[];
  archivedPeople: Person[];
  onAddPerson: (name: string, phone: string) => void;
  onUpdatePerson: (personId: string, patch: { name?: string; phone?: string }) => void;
  onRequestRemovePerson: (person: Person) => void;
  onReactivatePerson: (personId: string) => void;
  currentTheme: AppTheme;
}) {
  const [newName, setNewName] = useState('');
  const [newPhone, setNewPhone] = useState('');
  const [searchQuery, setSearchQuery] = useState('');

  const filteredPeople = useMemo(() => {
    const q = searchQuery.trim().toLocaleLowerCase('tr-TR');
    if (!q) return people;
    return people.filter(
      (p) =>
        p.name.toLocaleLowerCase('tr-TR').includes(q) ||
        p.phone.toLowerCase().includes(q) ||
        String(p.orderNo).includes(q)
    );
  }, [people, searchQuery]);

  const handleSubmit = (e: FormEvent) => {
    e.preventDefault();
    const trimmedName = newName.trim();
    if (!trimmedName) return;
    onAddPerson(trimmedName, newPhone.trim());
    setNewName('');
    setNewPhone('');
  };

  return (
    <div className="mx-auto max-w-[1440px] space-y-6 px-6 py-6">
      <div className="theme-card relative overflow-hidden rounded-xl border shadow-xs">
        <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
        <ThemeBlockOrnament motif={currentTheme.motif} className="absolute top-2 right-4 h-14 w-24 opacity-55" />
        <div className="relative flex flex-wrap items-end justify-between gap-4 p-6">
          <div className="flex items-center gap-3.5">
            <span className="theme-icon-badge flex h-11 w-11 shrink-0 items-center justify-center rounded-xl border shadow-2xs" aria-hidden="true">
              <Users className="h-5 w-5" />
            </span>
            <div>
              <h1 className="text-lg font-bold text-slate-900">
                Kişi ve Telefon Yönetimi
              </h1>
              <p className="mt-1 text-sm text-slate-500">
                Toplam {people.length} aktif kişi kayıtlı. Çıkarılan kişiler alttaki Arşiv Kişileri bölümünde işlem geçmişiyle saklanır ve istenildiğinde tekrar aktifleştirilebilir.
              </p>
            </div>
          </div>

          <form onSubmit={handleSubmit} className="relative z-10 flex flex-wrap items-end gap-3">
            <div>
              <label htmlFor="new-person-name" className="block text-xs font-medium text-slate-600">
                Ad Soyad
              </label>
              <input
                id="new-person-name"
                type="text"
                required
                value={newName}
                onChange={(e) => setNewName(e.target.value)}
                placeholder="Örn: Ahmet Yılmaz"
                className="mt-1 w-52 rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-slate-900 focus:outline-none"
              />
            </div>

            <div>
              <label htmlFor="new-person-phone" className="block text-xs font-medium text-slate-600">
                Telefon Numarası
              </label>
              <input
                id="new-person-phone"
                type="tel"
                value={newPhone}
                onChange={(e) => setNewPhone(e.target.value)}
                placeholder="05XX XXX XX XX"
                className="mt-1 w-44 rounded-lg border border-slate-300 bg-white px-3 py-2 font-mono text-sm text-slate-900 placeholder:text-slate-400 focus:border-slate-900 focus:outline-none"
              />
            </div>

            <button
              type="submit"
              className="theme-accent-btn inline-flex items-center gap-2 rounded-lg border px-4 py-2 text-sm font-semibold whitespace-nowrap transition-all"
            >
              <UserPlus className="h-4 w-4" aria-hidden="true" />
              <span>Kişi Ekle</span>
            </button>
          </form>
        </div>
      </div>

      <div className="theme-card overflow-hidden rounded-xl border shadow-xs">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b px-6 py-4" style={{ borderBottomColor: 'var(--theme-card-border, #e2e8f0)' }}>
          <h2 className="text-base font-bold text-slate-900">
            Aktif Kişiler ({filteredPeople.length})
          </h2>

          <div className="relative">
            <Search
              className="pointer-events-none absolute top-1/2 left-3.5 h-4 w-4 -translate-y-1/2 text-slate-400"
              aria-hidden="true"
            />
            <input
              type="search"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="İsim veya telefon ara..."
              className="w-64 rounded-lg border border-slate-300 bg-white py-2 pr-3.5 pl-10 text-sm text-slate-900 placeholder:text-slate-400 focus:border-slate-900 focus:outline-none"
            />
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-sm">
            <thead className="theme-thead border-b text-xs sm:text-sm text-slate-700">
              <tr>
                <th className="w-16 px-5 py-3.5 font-bold">Sıra</th>
                <th className="min-w-[240px] px-5 py-3.5 font-bold">Ad Soyad</th>
                <th className="min-w-[200px] px-5 py-3.5 font-bold">Telefon Numarası</th>
                <th className="px-5 py-3.5 text-right font-bold">İşlem</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filteredPeople.map((person) => (
                <tr key={person.id} className="theme-row-hover">
                  <td className="px-5 py-3 font-mono text-sm text-slate-500 tabular-nums">
                    {person.orderNo}
                  </td>
                  <td className="px-5 py-3">
                    <input
                      type="text"
                      value={person.name}
                      onChange={(e) => onUpdatePerson(person.id, { name: e.target.value })}
                      aria-label={`${person.orderNo} numaralı kişi adı`}
                      className="w-full max-w-xs rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-sm font-semibold text-slate-900 focus:border-slate-900 focus:outline-none"
                    />
                  </td>
                  <td className="px-5 py-3">
                    <input
                      type="tel"
                      value={person.phone}
                      onChange={(e) => onUpdatePerson(person.id, { phone: e.target.value })}
                      placeholder="05XX XXX XX XX"
                      aria-label={`${person.name} telefon numarası`}
                      className="w-52 rounded-lg border border-slate-200 bg-white px-3.5 py-2 font-mono text-sm text-slate-800 placeholder:text-slate-300 focus:border-slate-900 focus:outline-none"
                    />
                  </td>
                  <td className="px-5 py-3 text-right">
                    <button
                      type="button"
                      onClick={() => onRequestRemovePerson(person)}
                      className="inline-flex items-center gap-1.5 rounded-lg border border-red-200 bg-red-50 px-3.5 py-2 text-sm font-medium text-red-700 hover:bg-red-100"
                    >
                      <Trash2 className="h-4 w-4" aria-hidden="true" />
                      <span>Kişi Çıkar</span>
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {archivedPeople.length > 0 && (
        <div className="theme-card overflow-hidden rounded-xl border shadow-xs">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b bg-slate-50 px-6 py-4" style={{ borderBottomColor: 'var(--theme-card-border, #e2e8f0)' }}>
            <div className="flex items-center gap-2.5">
              <Archive className="h-5 w-5 text-slate-600" aria-hidden="true" />
              <div>
                <h2 className="text-base font-bold text-slate-900">
                  Arşiv Kişileri ({archivedPeople.length})
                </h2>
                <p className="text-xs text-slate-500">
                  Listeden çıkarılan kişiler burada saklanır. Tekrar aktifleştirdiğinizde tüm geçmiş verileriyle aktif listeye geri döner.
                </p>
              </div>
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-sm">
              <thead className="border-b border-slate-200 bg-slate-50/70 text-xs text-slate-600">
                <tr>
                  <th className="w-16 px-5 py-3 font-bold">Sıra</th>
                  <th className="px-5 py-3 font-bold">Ad Soyad</th>
                  <th className="px-5 py-3 font-bold">Telefon</th>
                  <th className="px-5 py-3 font-bold">Arşiv Tarihi</th>
                  <th className="px-5 py-3 text-right font-bold">İşlem</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {archivedPeople.map((person) => (
                  <tr key={person.id} className="bg-slate-50/30">
                    <td className="px-5 py-3 font-mono text-sm text-slate-500 tabular-nums">
                      {person.orderNo}
                    </td>
                    <td className="px-5 py-3 font-semibold text-slate-800">{person.name}</td>
                    <td className="px-5 py-3 font-mono text-sm text-slate-600">
                      {person.phone || '—'}
                    </td>
                    <td className="px-5 py-3 font-mono text-xs text-slate-500">
                      {person.archivedAt ? formatDateTime(person.archivedAt) : '—'}
                    </td>
                    <td className="px-5 py-3 text-right">
                      <button
                        type="button"
                        onClick={() => onReactivatePerson(person.id)}
                        className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-300 bg-emerald-50 px-3.5 py-2 text-sm font-semibold text-emerald-800 transition-colors hover:bg-emerald-100"
                      >
                        <RotateCcw className="h-4 w-4" aria-hidden="true" />
                        <span>Tekrar Aktifleştir</span>
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}

function PriceUpdateControl({
  product,
  onCommitPrice,
}: {
  product: Product;
  onCommitPrice: (price: number) => void;
}) {
  const [draft, setDraft] = useState<string>(String(product.price));
  const [justUpdated, setJustUpdated] = useState(false);

  useEffect(() => {
    setDraft(String(product.price));
  }, [product.price]);

  const parsed = Number(draft.trim().replace(',', '.'));
  const isValid = draft.trim() !== '' && Number.isFinite(parsed) && parsed >= 0;
  const hasChanged = isValid && parsed !== product.price;

  const handleApplyUpdate = (e?: FormEvent) => {
    if (e) e.preventDefault();
    if (!hasChanged) return;
    onCommitPrice(parsed);
    setJustUpdated(true);
    window.setTimeout(() => setJustUpdated(false), 1800);
  };

  return (
    <form onSubmit={handleApplyUpdate} className="inline-flex items-center gap-2">
      <input
        type="number"
        min="0"
        step="0.5"
        value={draft}
        onChange={(e) => setDraft(e.target.value)}
        placeholder={String(product.price)}
        aria-label={`${product.name} yeni birim fiyatı`}
        className="w-28 rounded-lg border border-slate-300 bg-white px-3 py-2 text-right font-mono text-sm font-bold text-slate-900 tabular-nums focus:border-slate-900 focus:outline-none"
      />
      <button
        type="submit"
        disabled={!hasChanged}
        className={`inline-flex items-center gap-1.5 rounded-lg border px-3.5 py-2 text-sm font-semibold whitespace-nowrap transition-all ${
          justUpdated
            ? 'border-emerald-700 bg-emerald-700 text-white'
            : hasChanged
              ? 'theme-accent-btn'
              : 'cursor-not-allowed border-slate-200 bg-slate-100 text-slate-400'
        }`}
      >
        {justUpdated ? (
          <>
            <Check className="h-4 w-4" aria-hidden="true" />
            <span>Güncellendi</span>
          </>
        ) : (
          <>
            <RefreshCw className="h-4 w-4" aria-hidden="true" />
            <span>Güncelle</span>
          </>
        )}
      </button>
    </form>
  );
}

function ProductsManager({
  products,
  onAddProduct,
  onUpdateProduct,
  onRequestRemoveProduct,
  currentTheme,
}: {
  products: Product[];
  onAddProduct: (name: string, price: number, unit: string) => void;
  onUpdateProduct: (productId: string, patch: { name?: string; price?: number; unit?: string }) => void;
  onRequestRemoveProduct: (product: Product) => void;
  currentTheme: AppTheme;
}) {
  const [name, setName] = useState('');
  const [price, setPrice] = useState('');
  const [unit, setUnit] = useState('Adet');

  const handleSubmit = (e: FormEvent) => {
    e.preventDefault();
    const trimmed = name.trim();
    const parsedPrice = Number(price.replace(',', '.'));
    if (!trimmed || !Number.isFinite(parsedPrice) || parsedPrice < 0) return;
    onAddProduct(trimmed, parsedPrice, unit.trim() || 'Adet');
    setName('');
    setPrice('');
    setUnit('Adet');
  };

  return (
    <div className="mx-auto max-w-[1440px] space-y-6 px-6 py-6">
      <div className="theme-card relative overflow-hidden rounded-xl border shadow-xs">
        <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
        <ThemeBlockOrnament motif={currentTheme.motif} className="absolute top-2 right-4 h-14 w-24 opacity-55" />
        <div className="relative flex flex-wrap items-end justify-between gap-4 p-6">
          <div className="flex max-w-xl items-start gap-3.5">
            <span className="theme-icon-badge mt-0.5 flex h-11 w-11 shrink-0 items-center justify-center rounded-xl border shadow-2xs" aria-hidden="true">
              <Tags className="h-5 w-5" />
            </span>
            <div>
              <h1 className="text-xl font-bold text-slate-900">
                Ana Menü · Ürün ve Fiyat Yönetimi
              </h1>
              <p className="mt-1 text-sm text-slate-500">
                Burada eklediğiniz, çıkardığınız veya fiyatını güncellediğiniz tüm ürünler tüm kişilerde aynı şekilde görünür. Fiyat güncelleme veya ürün silme işlemleri yalnızca o andan sonraki yeni kayıt girişlerine uygulanır; önceki kayıtlardaki ürün adedi, birim fiyat ve tutarlar hiçbir şekilde değiştirilmez.
              </p>
            </div>
          </div>

          <form onSubmit={handleSubmit} className="relative z-10 flex flex-wrap items-end gap-3">
            <div>
              <label htmlFor="new-product-name" className="block text-sm font-semibold text-slate-700">
                Ürün Adı
              </label>
              <input
                id="new-product-name"
                type="text"
                required
                value={name}
                onChange={(e) => setName(e.target.value)}
                placeholder="Örn: Sandviç"
                className="mt-1 w-48 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-slate-900 focus:outline-none"
              />
            </div>

            <div>
              <label htmlFor="new-product-unit" className="block text-sm font-semibold text-slate-700">
                Birim
              </label>
              <input
                id="new-product-unit"
                type="text"
                value={unit}
                onChange={(e) => setUnit(e.target.value)}
                placeholder="Adet"
                className="mt-1 w-28 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-slate-900 focus:outline-none"
              />
            </div>

            <div>
              <label htmlFor="new-product-price" className="block text-sm font-semibold text-slate-700">
                Birim Fiyat (TL)
              </label>
              <input
                id="new-product-price"
                type="number"
                min="0"
                step="0.5"
                required
                value={price}
                onChange={(e) => setPrice(e.target.value)}
                placeholder="0.00"
                className="mt-1 w-32 rounded-lg border border-slate-300 bg-white px-3.5 py-2 font-mono text-sm text-slate-900 placeholder:text-slate-400 focus:border-slate-900 focus:outline-none"
              />
            </div>

            <button
              type="submit"
              className="theme-accent-btn inline-flex items-center gap-2 rounded-lg border px-4 py-2 text-sm font-semibold whitespace-nowrap transition-all"
            >
              <Plus className="h-4 w-4" aria-hidden="true" />
              <span>Ürün Ekle</span>
            </button>
          </form>
        </div>
      </div>

      <div className="theme-card overflow-hidden rounded-xl border shadow-xs">
        <div className="border-b px-6 py-4" style={{ borderBottomColor: 'var(--theme-card-border, #e2e8f0)' }}>
          <h2 className="text-base font-bold text-slate-900">
            Tüm Kişilerde Ortak Ürün Kalemleri ({products.length} Kalem)
          </h2>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-sm">
            <thead className="theme-thead border-b text-xs sm:text-sm text-slate-700">
              <tr>
                <th className="w-14 px-5 py-3.5 font-bold">#</th>
                <th className="min-w-[220px] px-5 py-3.5 font-bold">Ürün Adı</th>
                <th className="w-36 px-5 py-3.5 font-bold">Birim</th>
                <th className="px-5 py-3.5 text-right font-bold">Güncel Fiyat</th>
                <th className="px-5 py-3.5 font-bold">Fiyat Güncelleme (Yeni Fiyat)</th>
                <th className="px-5 py-3.5 text-right font-bold">İşlem</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {products.map((product, index) => (
                <tr key={product.id} className="theme-row-hover">
                  <td className="px-5 py-3 font-mono text-sm text-slate-500 tabular-nums">
                    {index + 1}
                  </td>
                  <td className="px-5 py-3">
                    <div className="flex items-center gap-2.5">
                      <ProductIconBadge productName={product.name} size="sm" />
                      <input
                        type="text"
                        value={product.name}
                        onChange={(e) => onUpdateProduct(product.id, { name: e.target.value })}
                        aria-label={`${product.name} ürün adı`}
                        className="w-full max-w-xs rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm font-semibold text-slate-900 focus:border-slate-900 focus:outline-none"
                      />
                    </div>
                  </td>
                  <td className="px-5 py-3">
                    <input
                      type="text"
                      value={product.unit}
                      onChange={(e) => onUpdateProduct(product.id, { unit: e.target.value })}
                      aria-label={`${product.name} birimi`}
                      className="w-28 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm text-slate-800 focus:border-slate-900 focus:outline-none"
                    />
                  </td>
                  <td className="px-5 py-3 text-right whitespace-nowrap">
                    <div className="font-mono text-base font-bold text-slate-950 tabular-nums">
                      {formatCurrency(product.price)}
                    </div>
                    {product.priceUpdatedAt && product.previousPrice !== undefined && (
                      <div className="mt-0.5 text-xs text-slate-500">
                        Önceki: <span className="font-mono">{formatCurrency(product.previousPrice)}</span> · {formatDateTime(product.priceUpdatedAt)}
                      </div>
                    )}
                  </td>
                  <td className="px-5 py-3">
                    <PriceUpdateControl
                      product={product}
                      onCommitPrice={(val) => onUpdateProduct(product.id, { price: val })}
                    />
                  </td>
                  <td className="px-5 py-3 text-right">
                    <button
                      type="button"
                      onClick={() => onRequestRemoveProduct(product)}
                      className="inline-flex items-center gap-1.5 rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-sm font-medium text-red-700 hover:bg-red-100"
                    >
                      <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Çıkar</span>
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

interface DailyProductSummary {
  productId: string;
  productName: string;
  qty: number;
  amount: number;
}

interface DailyHistoryRow {
  dateKey: string;
  formattedDate: string;
  products: DailyProductSummary[];
  dayTotal: number;
}

function formatDateKeyToTurkish(dateKey: string): string {
  const parts = dateKey.split('-');
  if (parts.length !== 3) return dateKey;
  return `${parts[2]}.${parts[1]}.${parts[0]}`;
}

function groupLogsByDate(logs: LedgerLogEntry[]): DailyHistoryRow[] {
  const byDate = new Map<
    string,
    {
      productsMap: Map<string, DailyProductSummary>;
      dayTotal: number;
    }
  >();

  for (const log of logs) {
    const dateKey = getLocalDateKey(log.timestamp);
    if (!dateKey) continue;

    let dayEntry = byDate.get(dateKey);
    if (!dayEntry) {
      dayEntry = { productsMap: new Map(), dayTotal: 0 };
      byDate.set(dateKey, dayEntry);
    }

    dayEntry.dayTotal = roundMoney(dayEntry.dayTotal + log.totalAmount);
    const existingProd = dayEntry.productsMap.get(log.productId);
    if (existingProd) {
      existingProd.qty = roundQty(existingProd.qty + log.deltaQty);
      existingProd.amount = roundMoney(existingProd.amount + log.totalAmount);
    } else {
      dayEntry.productsMap.set(log.productId, {
        productId: log.productId,
        productName: log.productName,
        qty: roundQty(log.deltaQty),
        amount: roundMoney(log.totalAmount),
      });
    }
  }

  return Array.from(byDate.entries())
    .sort((a, b) => b[0].localeCompare(a[0]))
    .map(([dateKey, data]) => ({
      dateKey,
      formattedDate: formatDateKeyToTurkish(dateKey),
      products: Array.from(data.productsMap.values()).filter(
        (p) => roundQty(p.qty) !== 0 || roundMoney(p.amount) !== 0
      ),
      dayTotal: roundMoney(data.dayTotal),
    }));
}

interface DayEditProductItem {
  productId: string;
  productName: string;
  unitPrice: number;
  unit: string;
  qty: number;
}

function DayHistoryEditModal({
  isOpen,
  person,
  dateKey,
  formattedDate,
  periodLabel,
  existingDayLogs,
  availableProducts,
  onConfirmSave,
  onClose,
}: {
  isOpen: boolean;
  person: Person | null;
  dateKey: string;
  formattedDate: string;
  periodLabel: string;
  existingDayLogs: LedgerLogEntry[];
  availableProducts: Product[];
  onConfirmSave: (
    personId: string,
    dateKey: string,
    items: DayEditProductItem[],
    cashAmount: number
  ) => void;
  onClose: () => void;
}) {
  const [draftItems, setDraftItems] = useState<DayEditProductItem[]>([]);
  const [cashText, setCashText] = useState<string>('0');
  const [confirmStep, setConfirmStep] = useState<boolean>(false);

  const originalTotal = useMemo(
    () =>
      roundMoney(
        existingDayLogs.reduce((sum, l) => sum + l.totalAmount, 0)
      ),
    [existingDayLogs]
  );

  useEffect(() => {
    if (!isOpen || !person) return;
    setConfirmStep(false);

    const existingQtyByProduct = new Map<
      string,
      { qty: number; amount: number; name: string; unitPrice: number }
    >();
    let existingCashTotal = 0;

    for (const log of existingDayLogs) {
      if (log.productId === CASH_PRODUCT_ID) {
        existingCashTotal = roundMoney(existingCashTotal + log.totalAmount);
        continue;
      }
      const prev = existingQtyByProduct.get(log.productId);
      if (prev) {
        prev.qty = roundQty(prev.qty + log.deltaQty);
        prev.amount = roundMoney(prev.amount + log.totalAmount);
      } else {
        existingQtyByProduct.set(log.productId, {
          qty: roundQty(log.deltaQty),
          amount: roundMoney(log.totalAmount),
          name: log.productName,
          unitPrice: log.unitPrice,
        });
      }
    }

    const sortedActive = sortProductsForDailyEntry(availableProducts);
    const items: DayEditProductItem[] = [];
    const seenIds = new Set<string>();

    for (const prod of sortedActive) {
      seenIds.add(prod.id);
      const existing = existingQtyByProduct.get(prod.id);
      const qty = existing ? Math.max(0, existing.qty) : 0;
      const unitPrice =
        existing && qty > 0
          ? roundMoney(existing.amount / qty)
          : prod.price;
      items.push({
        productId: prod.id,
        productName: prod.name,
        unitPrice,
        unit: prod.unit,
        qty,
      });
    }

    for (const [pid, info] of existingQtyByProduct.entries()) {
      if (seenIds.has(pid) || info.qty <= 0) continue;
      items.push({
        productId: pid,
        productName: info.name,
        unitPrice: info.qty > 0 ? roundMoney(info.amount / info.qty) : info.unitPrice,
        unit: 'Adet',
        qty: info.qty,
      });
    }

    setDraftItems(items);
    setCashText(formatQtyForInput(Math.max(0, existingCashTotal)));
  }, [isOpen, person, dateKey, existingDayLogs, availableProducts]);

  if (!isOpen || !person) return null;

  const parsedCash = parseDecimalQtyInput(cashText) ?? 0;
  const newProductsTotal = roundMoney(
    draftItems.reduce((sum, item) => sum + roundMoney(item.qty * item.unitPrice), 0)
  );
  const newGrandTotal = roundMoney(newProductsTotal + parsedCash);

  const updateItemQty = (productId: string, nextQty: number) => {
    const clamped = Math.max(0, roundQty(nextQty));
    setDraftItems((prev) =>
      prev.map((item) =>
        item.productId === productId ? { ...item, qty: clamped } : item
      )
    );
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="day-history-edit-title"
    >
      <div className="flex max-h-[90vh] w-full max-w-2xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-xl">
        <div className="flex items-start justify-between gap-4 border-b border-slate-200 bg-slate-50 px-6 py-4">
          <div>
            <h2 id="day-history-edit-title" className="text-base font-bold text-slate-900">
              {person.name} — {formattedDate} Günlük Veri Düzenleme
            </h2>
            <p className="mt-0.5 text-xs text-slate-500">
              Dönem: {periodLabel} · Değişiklikler onaylandıktan sonra günün kaydına ve dönem hesabına işlenir.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Kapat"
            className="rounded-lg p-1 text-slate-400 hover:bg-slate-200 hover:text-slate-700"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto px-6 py-4">
          {confirmStep ? (
            <div className="space-y-4 rounded-xl border border-amber-300 bg-amber-50 p-5">
              <div className="flex items-start gap-3">
                <AlertTriangle className="mt-0.5 h-5 w-5 shrink-0 text-amber-700" aria-hidden="true" />
                <div>
                  <h3 className="text-sm font-bold text-amber-950">
                    Geçmiş Gün Kaydını Güncelleme Onayı
                  </h3>
                  <p className="mt-1 text-xs leading-relaxed text-amber-900">
                    <strong>{person.name}</strong> adlı kişinin{' '}
                    <strong>{formattedDate}</strong> tarihli kaydı değiştirilecek ve sonraki dönem devir bakiyeleri otomatik olarak yeniden hesaplanacaktır. Onaylıyor musunuz?
                  </p>
                </div>
              </div>

              <dl className="divide-y divide-amber-200/80 rounded-lg border border-amber-200 bg-white px-4 py-2 text-xs">
                <div className="flex items-center justify-between py-2">
                  <dt className="text-slate-600">Önceki Gün Toplamı</dt>
                  <dd className="font-mono font-bold text-slate-900 tabular-nums">
                    {formatCurrency(originalTotal)}
                  </dd>
                </div>
                <div className="flex items-center justify-between py-2">
                  <dt className="text-slate-600">Yeni Gün Toplamı</dt>
                  <dd className="font-mono font-bold text-emerald-700 tabular-nums">
                    {formatCurrency(newGrandTotal)}
                  </dd>
                </div>
                <div className="flex items-center justify-between py-2">
                  <dt className="text-slate-600">Fark</dt>
                  <dd className="font-mono font-bold text-slate-900 tabular-nums">
                    {formatCurrency(roundMoney(newGrandTotal - originalTotal))}
                  </dd>
                </div>
              </dl>

              <div className="rounded-lg border border-amber-200 bg-white p-3">
                <p className="mb-2 text-[11px] font-bold uppercase tracking-wide text-slate-500">
                  Kaydedilecek Günlük Kalemler
                </p>
                {draftItems.every((i) => i.qty === 0) && parsedCash === 0 ? (
                  <p className="text-xs text-red-700">
                    Tüm ürün ve nakit tutarları 0 olarak ayarlandı. Bu güne ait kayıt silinecektir.
                  </p>
                ) : (
                  <div className="flex flex-wrap gap-2">
                    {draftItems
                      .filter((i) => i.qty > 0)
                      .map((item) => (
                        <span
                          key={item.productId}
                          className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-slate-50 px-2.5 py-1 text-xs text-slate-800"
                        >
                          <span className="font-semibold">{item.productName}:</span>
                          <span className="font-mono font-bold">
                            {formatQtyDisplay(item.qty)}
                          </span>
                          <span className="font-mono text-slate-500">
                            ({formatCurrency(roundMoney(item.qty * item.unitPrice))})
                          </span>
                        </span>
                      ))}
                    {parsedCash > 0 && (
                      <span className="inline-flex items-center gap-1 rounded-md border border-emerald-200 bg-emerald-50 px-2.5 py-1 text-xs text-emerald-900">
                        <span className="font-semibold">NAKİT:</span>
                        <span className="font-mono font-bold">
                          {formatCurrency(parsedCash)}
                        </span>
                      </span>
                    )}
                  </div>
                )}
              </div>
            </div>
          ) : (
            <div className="space-y-3">
              <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
                {draftItems.map((item) => {
                  const isFis = isFisProduct(item.productName);
                  return (
                    <div
                      key={item.productId}
                      className={`flex items-center justify-between gap-2 rounded-lg border px-3 py-2.5 ${
                        item.qty > 0
                          ? 'border-emerald-300 bg-emerald-50/40'
                          : 'border-slate-200 bg-white'
                      }`}
                    >
                      <div className="min-w-0">
                        <div className="truncate text-xs font-bold text-slate-900">
                          {item.productName.toLocaleUpperCase('tr-TR')}
                        </div>
                        <div className="font-mono text-[11px] text-slate-500 tabular-nums">
                          {formatCurrency(item.unitPrice)} / {item.unit}
                        </div>
                      </div>

                      <div className="flex shrink-0 items-center gap-1">
                        {isFis && (
                          <button
                            type="button"
                            disabled={item.qty <= 0}
                            onClick={() => updateItemQty(item.productId, item.qty - 100)}
                            className="h-7 rounded border border-slate-300 bg-slate-100 px-1.5 font-mono text-[11px] font-bold text-slate-800 hover:bg-slate-200 disabled:opacity-40"
                          >
                            -100
                          </button>
                        )}
                        <button
                          type="button"
                          disabled={item.qty <= 0}
                          onClick={() => updateItemQty(item.productId, item.qty - 1)}
                          aria-label={`${item.productName} 1 azalt`}
                          className="flex h-7 w-7 items-center justify-center rounded border border-slate-300 bg-slate-50 text-slate-800 hover:bg-slate-200 disabled:opacity-40"
                        >
                          <Minus className="h-3.5 w-3.5" />
                        </button>
                        <input
                          type="text"
                          inputMode="decimal"
                          value={formatQtyForInput(item.qty)}
                          onChange={(e) => {
                            const parsed = parseDecimalQtyInput(e.target.value);
                            if (parsed !== null) {
                              updateItemQty(item.productId, parsed);
                            } else if (e.target.value.trim() === '') {
                              updateItemQty(item.productId, 0);
                            }
                          }}
                          aria-label={`${item.productName} adedi`}
                          className="h-7 w-14 rounded border border-slate-300 bg-white px-1 text-center font-mono text-xs font-bold text-slate-950 tabular-nums focus:border-slate-900 focus:outline-none"
                        />
                        <button
                          type="button"
                          onClick={() => updateItemQty(item.productId, item.qty + 1)}
                          aria-label={`${item.productName} 1 artır`}
                          className="theme-accent-btn flex h-7 w-7 items-center justify-center rounded border"
                        >
                          <Plus className="h-3.5 w-3.5" />
                        </button>
                        {isFis && (
                          <button
                            type="button"
                            onClick={() => updateItemQty(item.productId, item.qty + 100)}
                            className="theme-accent-btn h-7 rounded border px-1.5 font-mono text-[11px] font-bold"
                          >
                            +100
                          </button>
                        )}
                      </div>
                    </div>
                  );
                })}
              </div>

              <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-slate-200 bg-slate-50 px-4 py-3">
                <div>
                  <div className="text-xs font-bold text-slate-800">
                    O Gün Eklenen Nakit Borç (TL)
                  </div>
                  <div className="text-[11px] text-slate-500">
                    Nakit girişi yoksa 0 olarak bırakın
                  </div>
                </div>
                <input
                  type="text"
                  inputMode="decimal"
                  value={cashText}
                  onChange={(e) => setCashText(e.target.value)}
                  onBlur={() => {
                    const p = parseDecimalQtyInput(cashText);
                    setCashText(formatQtyForInput(p ?? 0));
                  }}
                  aria-label="O gün eklenen nakit tutarı"
                  className="h-8 w-32 rounded-md border border-slate-300 bg-white px-2.5 text-right font-mono text-sm font-bold text-slate-950 tabular-nums focus:border-slate-900 focus:outline-none"
                />
              </div>
            </div>
          )}
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 bg-slate-50 px-6 py-4">
          <div className="text-xs text-slate-600">
            Mevcut:{' '}
            <span className="font-mono font-bold text-slate-800">
              {formatCurrency(originalTotal)}
            </span>
            <span className="mx-2" aria-hidden="true">→</span>
            Yeni Toplam:{' '}
            <span className="font-mono text-sm font-bold text-emerald-700">
              {formatCurrency(newGrandTotal)}
            </span>
          </div>

          <div className="flex items-center gap-2.5">
            {confirmStep ? (
              <>
                <button
                  type="button"
                  onClick={() => setConfirmStep(false)}
                  className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-100"
                >
                  Geri Dön
                </button>
                <button
                  type="button"
                  onClick={() => onConfirmSave(person.id, dateKey, draftItems, parsedCash)}
                  className="rounded-lg bg-amber-600 px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-amber-700"
                >
                  Onayla ve Güncelle
                </button>
              </>
            ) : (
              <>
                <button
                  type="button"
                  onClick={onClose}
                  className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-100"
                >
                  İptal
                </button>
                <button
                  type="button"
                  onClick={() => setConfirmStep(true)}
                  className="theme-accent-btn rounded-lg border px-4 py-2 text-xs font-semibold"
                >
                  Değişiklikleri Kaydet
                </button>
              </>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

function HistoryView({
  periods,
  period,
  people,
  archivedPeople,
  products,
  onSelectPeriod,
  onRequestReopenPeriod,
  onSaveDayHistoryLogs,
  onReactivatePerson,
  currentTheme,
}: {
  periods: Period[];
  period: Period;
  people: Person[];
  archivedPeople: Person[];
  products: Product[];
  onSelectPeriod: (periodId: string) => void;
  onRequestReopenPeriod: () => void;
  onSaveDayHistoryLogs: (
    personId: string,
    dateKey: string,
    items: DayEditProductItem[],
    cashAmount: number
  ) => void;
  onReactivatePerson: (personId: string) => void;
  currentTheme: AppTheme;
}) {
  const [searchQuery, setSearchQuery] = useState('');
  const [expandedPersonId, setExpandedPersonId] = useState<string | null>(null);
  const [expandedArchivedId, setExpandedArchivedId] = useState<string | null>(null);
  const [editingDay, setEditingDay] = useState<{
    person: Person;
    dateKey: string;
    formattedDate: string;
  } | null>(null);

  const isPeriodClosed = period.status === 'closed';
  const sortedPeriodsDesc = useMemo(
    () => sortPeriodsChronologically(periods, true),
    [periods]
  );
  const openPeriod = useMemo(
    () => periods.find((p) => p.status === 'open') ?? null,
    [periods]
  );
  const closedSubtitle = useMemo(() => {
    if (!isPeriodClosed) {
      return `Açık dönem olan ${period.label} kayıtları listelenmektedir. Aktif kişilerin gün satırlarına tıklayarak o günün verisini onay uyarısıyla düzeltebilirsiniz.`;
    }
    if (!openPeriod) {
      return `${period.label} kapalı dönemine ait kayıtlar görüntülenmektedir (salt okunur).`;
    }
    const currentVal = getPeriodSortValue(period);
    const openVal = getPeriodSortValue(openPeriod);
    if (currentVal < openVal) {
      return `${period.label} (önceki dönem) dönemine ait geçmiş kayıtlar görüntülenmektedir (salt okunur).`;
    }
    if (currentVal > openVal) {
      return `${period.label} (sonraki dönem) dönemine ait kayıtlar görüntülenmektedir (salt okunur).`;
    }
    return `${period.label} kapalı dönemine ait kayıtlar görüntülenmektedir (salt okunur).`;
  }, [isPeriodClosed, openPeriod, period]);

  const filteredPeople = useMemo(() => {
    const q = searchQuery.trim().toLocaleLowerCase('tr-TR');
    if (!q) return people;
    return people.filter(
      (p) =>
        p.name.toLocaleLowerCase('tr-TR').includes(q) ||
        String(p.orderNo).includes(q)
    );
  }, [people, searchQuery]);

  const filteredArchivedPeople = useMemo(() => {
    const q = searchQuery.trim().toLocaleLowerCase('tr-TR');
    if (!q) return archivedPeople;
    return archivedPeople.filter(
      (p) =>
        p.name.toLocaleLowerCase('tr-TR').includes(q) ||
        String(p.orderNo).includes(q)
    );
  }, [archivedPeople, searchQuery]);

  const handleTogglePerson = (personId: string) => {
    setExpandedPersonId((prev) => (prev === personId ? null : personId));
  };

  const handleToggleArchivedPerson = (personId: string) => {
    setExpandedArchivedId((prev) => (prev === personId ? null : personId));
  };

  const editingDayLogs = useMemo(() => {
    if (!editingDay) return [];
    const acc = period.accounts[editingDay.person.id];
    if (!acc) return [];
    return (acc.logs ?? []).filter(
      (log) => getLocalDateKey(log.timestamp) === editingDay.dateKey
    );
  }, [editingDay, period]);

  return (
    <div className="mx-auto max-w-[1440px] space-y-6 px-6 py-6">
      <div className="theme-card overflow-hidden rounded-xl border shadow-xs">
        <div className="theme-top-accent h-1 w-full" aria-hidden="true" />
        <div className="relative flex flex-wrap items-center justify-between gap-4 border-b px-6 py-4" style={{ borderBottomColor: 'var(--theme-card-border, #e2e8f0)' }}>
          <ThemeBlockOrnament motif={currentTheme.motif} className="absolute top-1 right-4 h-14 w-24 opacity-60" />
          <div className="relative flex items-center gap-3.5">
            <span className="theme-icon-badge flex h-11 w-11 shrink-0 items-center justify-center rounded-xl border shadow-2xs" aria-hidden="true">
              <History className="h-5 w-5" />
            </span>
            <div>
              <h1 className="text-xl font-bold text-slate-900">
                {period.label} — İşlem Geçmişi
              </h1>
              <p className="mt-0.5 text-sm text-slate-500">
                {closedSubtitle}
              </p>
            </div>
          </div>

          <div className="relative z-10 flex flex-wrap items-center gap-2.5">
            <div className="flex items-center gap-2">
              <label
                htmlFor="history-period-select"
                className="text-sm font-semibold text-slate-600 whitespace-nowrap"
              >
                Dönem:
              </label>
              <select
                id="history-period-select"
                value={period.id}
                onChange={(e) => onSelectPeriod(e.target.value)}
                className="rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm font-semibold text-slate-900 focus:border-slate-900 focus:outline-none"
              >
                {sortedPeriodsDesc.map((p) => (
                  <option key={p.id} value={p.id}>
                    {p.status === 'open' ? `${p.label} (Açık Dönem)` : p.label}
                  </option>
                ))}
              </select>
            </div>

            {isPeriodClosed && (
              <button
                type="button"
                onClick={onRequestReopenPeriod}
                className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-300 bg-emerald-50 px-3.5 py-2 text-sm font-semibold text-emerald-900 whitespace-nowrap transition-colors hover:bg-emerald-100"
              >
                <LockOpen className="h-4 w-4" aria-hidden="true" />
                <span>Dönemi Aç</span>
              </button>
            )}

            {isPeriodClosed && openPeriod && (
              <button
                type="button"
                onClick={() => onSelectPeriod(openPeriod.id)}
                className="rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm font-semibold text-slate-800 whitespace-nowrap transition-colors hover:bg-slate-50"
              >
                Açık Döneme Dön ({openPeriod.label})
              </button>
            )}

            <div className="relative">
              <Search
                className="pointer-events-none absolute top-1/2 left-3.5 h-4 w-4 -translate-y-1/2 text-slate-400"
                aria-hidden="true"
              />
              <input
                type="search"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Kişi ara..."
                className="w-60 rounded-lg border border-slate-300 bg-white py-2 pr-3.5 pl-10 text-sm text-slate-900 placeholder:text-slate-400 focus:border-slate-900 focus:outline-none"
              />
            </div>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-sm sm:text-[15px]">
            <thead className="theme-thead border-b text-xs sm:text-sm text-slate-700">
              <tr>
                <th className="w-14 px-5 py-3.5 font-bold">#</th>
                <th className="px-5 py-3.5 font-bold">Ad Soyad</th>
                <th className="px-5 py-3.5 text-right font-bold">İşlem Yapılan Gün</th>
                <th className="px-5 py-3.5 text-right font-bold">Dönem Ürün Toplamı</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {filteredPeople.length === 0 ? (
                <tr>
                  <td colSpan={4} className="px-5 py-12 text-center text-base text-slate-500">
                    Arama kriterine uygun kişi bulunamadı.
                  </td>
                </tr>
              ) : (
                filteredPeople.map((person) => {
                  const account = period.accounts[person.id];
                  const totals = getAccountTotals(account);
                  const dailyRows = groupLogsByDate(account?.logs ?? []);
                  const isExpanded = expandedPersonId === person.id;
                  const canEditPersonDays = !isPeriodClosed && !account?.isClosed;

                  return (
                    <Fragment key={person.id}>
                      <tr
                        onClick={() => handleTogglePerson(person.id)}
                        className={`cursor-pointer transition-colors ${
                          isExpanded ? 'theme-row-expanded' : 'theme-row-hover'
                        }`}
                      >
                        <td className="px-5 py-3.5 font-mono text-sm text-slate-500 tabular-nums">
                          {person.orderNo}
                        </td>
                        <td className="px-5 py-3.5">
                          <div className="flex items-center gap-2.5">
                            {isExpanded ? (
                              <ChevronDown
                                className="h-4 w-4 shrink-0 text-emerald-700"
                                aria-hidden="true"
                              />
                            ) : (
                              <ChevronRight
                                className="h-4 w-4 shrink-0 text-slate-400"
                                aria-hidden="true"
                              />
                            )}
                            <span className="text-[15px] font-bold text-slate-900">{person.name}</span>
                          </div>
                        </td>
                        <td className="px-5 py-3.5 text-right font-mono text-sm text-slate-600 tabular-nums">
                          {dailyRows.length} gün
                        </td>
                        <td className="px-5 py-3.5 text-right font-mono text-base font-bold text-slate-950 tabular-nums whitespace-nowrap">
                          {formatCurrency(totals.productsTotal)}
                        </td>
                      </tr>

                      {isExpanded && (
                        <tr className="theme-band">
                          <td colSpan={4} className="px-6 py-4">
                            {dailyRows.length === 0 ? (
                              <p className="text-sm text-slate-500">
                                {person.name} için bu dönemde henüz ürün veya nakit girişi yapılmamıştır.
                              </p>
                            ) : (
                              <div className="divide-y divide-slate-200 rounded-xl border border-slate-200 bg-white">
                                {dailyRows.map((day) => (
                                  <div
                                    key={day.dateKey}
                                    onClick={() => {
                                      if (!canEditPersonDays) return;
                                      setEditingDay({
                                        person,
                                        dateKey: day.dateKey,
                                        formattedDate: day.formattedDate,
                                      });
                                    }}
                                    role={canEditPersonDays ? 'button' : undefined}
                                    tabIndex={canEditPersonDays ? 0 : undefined}
                                    onKeyDown={(e) => {
                                      if (!canEditPersonDays) return;
                                      if (e.key === 'Enter' || e.key === ' ') {
                                        e.preventDefault();
                                        setEditingDay({
                                          person,
                                          dateKey: day.dateKey,
                                          formattedDate: day.formattedDate,
                                        });
                                      }
                                    }}
                                    title={
                                      canEditPersonDays
                                        ? `${day.formattedDate} gününü düzenlemek için tıklayın`
                                        : 'Salt okunur kayıt'
                                    }
                                    className={`flex flex-wrap items-center justify-between gap-4 px-5 py-3.5 text-sm transition-colors ${
                                      canEditPersonDays
                                        ? 'cursor-pointer hover:bg-emerald-50/60'
                                        : ''
                                    }`}
                                  >
                                    <div className="flex flex-wrap items-center gap-x-4 gap-y-2">
                                      <span className="font-mono font-bold text-slate-900 tabular-nums">
                                        {day.formattedDate}
                                      </span>
                                      <span className="text-slate-300" aria-hidden="true">
                                        |
                                      </span>
                                      <div className="flex flex-wrap items-center gap-x-4 gap-y-1.5">
                                        {day.products.map((prod) => (
                                          <span
                                            key={prod.productId}
                                            className="inline-flex items-center gap-1.5 text-slate-800 whitespace-nowrap"
                                          >
                                            <span className="font-semibold">{prod.productName}:</span>
                                            <span className="font-mono font-bold text-slate-900 tabular-nums">
                                              {formatQtyDisplay(prod.qty)}
                                            </span>
                                            <span className="font-mono text-slate-500 tabular-nums">
                                              ({formatCurrency(prod.amount)})
                                            </span>
                                          </span>
                                        ))}
                                      </div>
                                    </div>

                                    <div className="ml-auto flex items-center gap-3 border-l border-slate-200 pl-4 whitespace-nowrap">
                                      <div>
                                        <span className="mr-1.5 text-slate-500">Toplam:</span>
                                        <span className="font-mono text-base font-bold text-slate-950 tabular-nums">
                                          {formatCurrency(day.dayTotal)}
                                        </span>
                                      </div>
                                      {canEditPersonDays && (
                                        <span className="inline-flex items-center gap-1 rounded-md border border-emerald-300 bg-emerald-50 px-2.5 py-1 text-xs font-semibold text-emerald-800">
                                          <Pencil className="h-3 w-3" aria-hidden="true" />
                                          <span>Düzenle</span>
                                        </span>
                                      )}
                                    </div>
                                  </div>
                                ))}
                              </div>
                            )}
                          </td>
                        </tr>
                      )}
                    </Fragment>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Arşiv Kişileri Bölümü */}
      <div className="theme-card overflow-hidden rounded-xl border shadow-xs">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b bg-slate-50 px-6 py-4" style={{ borderBottomColor: 'var(--theme-card-border, #e2e8f0)' }}>
          <div className="flex items-center gap-3">
            <span className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg border border-slate-300 bg-white text-slate-700" aria-hidden="true">
              <Archive className="h-4.5 w-4.5" />
            </span>
            <div>
              <h2 className="text-base font-bold text-slate-900">
                Arşiv Kişileri — İşlem Geçmişi ({filteredArchivedPeople.length})
              </h2>
              <p className="text-xs text-slate-500">
                Çıkarılan kişilerin işlem geçmişi burada salt okunur olarak saklanır. Geçmişe yönelik düzeltme için kişiyi tekrar aktifleştirebilirsiniz.
              </p>
            </div>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-sm sm:text-[15px]">
            <thead className="border-b border-slate-200 bg-slate-50/70 text-xs text-slate-600">
              <tr>
                <th className="w-14 px-5 py-3 font-bold">#</th>
                <th className="px-5 py-3 font-bold">Ad Soyad</th>
                <th className="px-5 py-3 text-right font-bold">İşlem Yapılan Gün</th>
                <th className="px-5 py-3 text-right font-bold">Dönem Ürün Toplamı</th>
                <th className="w-48 px-5 py-3 text-right font-bold">Durum / İşlem</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {filteredArchivedPeople.length === 0 ? (
                <tr>
                  <td colSpan={5} className="px-5 py-8 text-center text-sm text-slate-500">
                    Arşivde kayıtlı kişi bulunmamaktadır.
                  </td>
                </tr>
              ) : (
                filteredArchivedPeople.map((person) => {
                  const account = period.accounts[person.id];
                  const totals = getAccountTotals(account);
                  const dailyRows = groupLogsByDate(account?.logs ?? []);
                  const isExpanded = expandedArchivedId === person.id;

                  return (
                    <Fragment key={person.id}>
                      <tr
                        onClick={() => handleToggleArchivedPerson(person.id)}
                        className="cursor-pointer bg-slate-50/40 transition-colors hover:bg-slate-100/70"
                      >
                        <td className="px-5 py-3.5 font-mono text-sm text-slate-500 tabular-nums">
                          {person.orderNo}
                        </td>
                        <td className="px-5 py-3.5">
                          <div className="flex items-center gap-2.5">
                            {isExpanded ? (
                              <ChevronDown
                                className="h-4 w-4 shrink-0 text-slate-700"
                                aria-hidden="true"
                              />
                            ) : (
                              <ChevronRight
                                className="h-4 w-4 shrink-0 text-slate-400"
                                aria-hidden="true"
                              />
                            )}
                            <span className="text-[15px] font-bold text-slate-800">{person.name}</span>
                            <span className="rounded border border-slate-300 bg-slate-100 px-1.5 py-0.5 text-[10px] font-semibold text-slate-600">
                              ARŞİV · SALT OKUNUR
                            </span>
                          </div>
                        </td>
                        <td className="px-5 py-3.5 text-right font-mono text-sm text-slate-600 tabular-nums">
                          {dailyRows.length} gün
                        </td>
                        <td className="px-5 py-3.5 text-right font-mono text-base font-bold text-slate-900 tabular-nums whitespace-nowrap">
                          {formatCurrency(totals.productsTotal)}
                        </td>
                        <td
                          className="px-5 py-3.5 text-right"
                          onClick={(e) => e.stopPropagation()}
                        >
                          <button
                            type="button"
                            onClick={() => onReactivatePerson(person.id)}
                            className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-300 bg-emerald-50 px-3 py-1.5 text-xs font-semibold text-emerald-800 whitespace-nowrap transition-colors hover:bg-emerald-100"
                          >
                            <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
                            <span>Tekrar Aktifleştir</span>
                          </button>
                        </td>
                      </tr>

                      {isExpanded && (
                        <tr className="bg-slate-50/70">
                          <td colSpan={5} className="px-6 py-4">
                            {dailyRows.length === 0 ? (
                              <p className="text-sm text-slate-500">
                                {person.name} için bu dönemde ürün veya nakit girişi kaydı bulunmamaktadır.
                              </p>
                            ) : (
                              <div className="divide-y divide-slate-200 rounded-xl border border-slate-200 bg-white">
                                {dailyRows.map((day) => (
                                  <div
                                    key={day.dateKey}
                                    className="flex flex-wrap items-center justify-between gap-4 px-5 py-3.5 text-sm opacity-90"
                                  >
                                    <div className="flex flex-wrap items-center gap-x-4 gap-y-2">
                                      <span className="font-mono font-bold text-slate-900 tabular-nums">
                                        {day.formattedDate}
                                      </span>
                                      <span className="text-slate-300" aria-hidden="true">
                                        |
                                      </span>
                                      <div className="flex flex-wrap items-center gap-x-4 gap-y-1.5">
                                        {day.products.map((prod) => (
                                          <span
                                            key={prod.productId}
                                            className="inline-flex items-center gap-1.5 text-slate-800 whitespace-nowrap"
                                          >
                                            <span className="font-semibold">{prod.productName}:</span>
                                            <span className="font-mono font-bold text-slate-900 tabular-nums">
                                              {formatQtyDisplay(prod.qty)}
                                            </span>
                                            <span className="font-mono text-slate-500 tabular-nums">
                                              ({formatCurrency(prod.amount)})
                                            </span>
                                          </span>
                                        ))}
                                      </div>
                                    </div>

                                    <div className="ml-auto flex items-center gap-2 border-l border-slate-200 pl-4 whitespace-nowrap">
                                      <span className="text-slate-500">Toplam:</span>
                                      <span className="font-mono text-base font-bold text-slate-950 tabular-nums">
                                        {formatCurrency(day.dayTotal)}
                                      </span>
                                    </div>
                                  </div>
                                ))}
                              </div>
                            )}
                          </td>
                        </tr>
                      )}
                    </Fragment>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>

      <DayHistoryEditModal
        isOpen={editingDay !== null}
        person={editingDay?.person ?? null}
        dateKey={editingDay?.dateKey ?? ''}
        formattedDate={editingDay?.formattedDate ?? ''}
        periodLabel={period.label}
        existingDayLogs={editingDayLogs}
        availableProducts={products}
        onConfirmSave={(personId, dateKey, items, cashAmount) => {
          onSaveDayHistoryLogs(personId, dateKey, items, cashAmount);
          setEditingDay(null);
        }}
        onClose={() => setEditingDay(null)}
      />
    </div>
  );
}

function MobileWhatsAppView({
  period,
  people,
  currentDateKey,
  whatsappSentMap,
  lastWhatsAppSentByPerson,
  onMarkWhatsAppSent,
  onLogout,
  driveSyncError,
  isSyncingDrive,
  onSyncFromAlert,
  currentTheme,
}: {
  period: Period;
  people: Person[];
  currentDateKey: string;
  whatsappSentMap: Record<string, string>;
  lastWhatsAppSentByPerson: Record<string, string>;
  onMarkWhatsAppSent: (personId: string) => void;
  onLogout: () => void;
  driveSyncError: string | null;
  isSyncingDrive: boolean;
  onSyncFromAlert: () => void;
  currentTheme: AppTheme;
}) {
  const [searchQuery, setSearchQuery] = useState('');
  const [onlyDebtors, setOnlyDebtors] = useState(false);

  const sortedPeople = useMemo(
    () => [...people].sort((a, b) => a.orderNo - b.orderNo),
    [people]
  );

  const filteredPeople = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return sortedPeople.filter((person) => {
      const account = period.accounts[person.id];
      const totals = getAccountTotals(account);
      if (onlyDebtors && totals.remaining <= 0) return false;
      if (!q) return true;
      return (
        person.name.toLowerCase().includes(q) ||
        person.phone.toLowerCase().includes(q) ||
        String(person.orderNo).includes(q)
      );
    });
  }, [sortedPeople, period.accounts, onlyDebtors, searchQuery]);

  const totalRemaining = useMemo(
    () =>
      filteredPeople.reduce((sum, person) => {
        const totals = getAccountTotals(period.accounts[person.id]);
        return sum + totals.remaining;
      }, 0),
    [filteredPeople, period.accounts]
  );

  return (
    <div className="min-h-screen w-full overflow-x-hidden bg-slate-50 text-slate-900">
      <header
        className="theme-header-surface sticky top-0 z-30 flex h-14 items-center justify-between gap-3 px-4 text-white shadow-sm"
        style={{ borderBottom: `1px solid ${currentTheme.logoRing}` }}
      >
        <div className="flex min-w-0 items-center gap-2.5">
          <div
            className="flex h-8 w-8 shrink-0 items-center justify-center overflow-hidden rounded-lg border"
            style={{
              backgroundColor: currentTheme.logoBg,
              borderColor: currentTheme.logoRing,
            }}
          >
            <img
              src={APP_LOGO_PATH}
              alt="Esnaf Defteri"
              style={{ filter: currentTheme.logoFilter }}
              className="h-full w-full object-cover"
            />
          </div>
          <div className="min-w-0">
            <div className="truncate text-sm font-extrabold leading-tight text-white">
              WhatsApp Mesajları
            </div>
            <div className="truncate text-[11px] font-medium leading-tight text-white/80">
              {period.label}
            </div>
          </div>
        </div>

        <button
          type="button"
          onClick={onLogout}
          className="inline-flex min-h-[40px] shrink-0 items-center gap-1.5 rounded-lg border border-white/25 bg-white/10 px-3 py-1.5 text-xs font-semibold text-white whitespace-nowrap transition-colors hover:bg-white/20 active:bg-white/25"
        >
          <LogOut className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
          <span>Çıkış</span>
        </button>
      </header>

      <main className="mx-auto w-full max-w-lg px-4 pb-8 pt-4">
        {driveSyncError && (
          <div
            role="alert"
            className="mb-3 flex items-center justify-between gap-3 rounded-xl border border-amber-300 bg-amber-50 px-3.5 py-2.5 text-xs font-medium text-amber-900"
          >
            <span className="min-w-0 flex-1 leading-snug">{driveSyncError}</span>
            <button
              type="button"
              onClick={onSyncFromAlert}
              disabled={isSyncingDrive}
              className="inline-flex min-h-[36px] shrink-0 items-center gap-1 rounded-lg bg-amber-700 px-3 py-1.5 text-xs font-bold text-white whitespace-nowrap transition-colors hover:bg-amber-800 disabled:opacity-60"
            >
              <RefreshCw
                className={`h-3.5 w-3.5 ${isSyncingDrive ? 'animate-spin' : ''}`}
                aria-hidden="true"
              />
              <span>Bağla</span>
            </button>
          </div>
        )}

        <div className="space-y-3">
          <div className="relative">
            <Search
              className="pointer-events-none absolute left-3.5 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400"
              aria-hidden="true"
            />
            <input
              type="search"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="İsim veya soyisim ara..."
              aria-label="Kişi ara"
              className="h-11 w-full rounded-xl border border-slate-300 bg-white pl-10 pr-10 text-sm font-medium text-slate-900 placeholder:text-slate-400 focus:border-slate-900 focus:outline-none"
            />
            {searchQuery && (
              <button
                type="button"
                onClick={() => setSearchQuery('')}
                aria-label="Aramayı temizle"
                className="absolute right-2 top-1/2 flex h-8 w-8 -translate-y-1/2 items-center justify-center rounded-lg text-slate-400 hover:bg-slate-100 hover:text-slate-700"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            )}
          </div>

          <div className="flex items-center justify-between gap-2">
            <div className="inline-flex items-center rounded-xl bg-slate-200/75 p-1">
              <button
                type="button"
                onClick={() => setOnlyDebtors(false)}
                className={`min-h-[36px] rounded-lg px-3 py-1.5 text-xs font-semibold whitespace-nowrap transition-colors ${
                  !onlyDebtors
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Tümü ({sortedPeople.length})
              </button>
              <button
                type="button"
                onClick={() => setOnlyDebtors(true)}
                className={`min-h-[36px] rounded-lg px-3 py-1.5 text-xs font-semibold whitespace-nowrap transition-colors ${
                  onlyDebtors
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Borçlular
              </button>
            </div>

            <div className="text-right text-xs text-slate-600 tabular-nums">
              <span className="font-medium">{filteredPeople.length} kişi</span>
              <span className="mx-1.5" aria-hidden="true">
                ·
              </span>
              <span className="font-mono font-bold text-slate-900">
                {formatCurrency(totalRemaining)}
              </span>
            </div>
          </div>
        </div>

        <div className="mt-4 space-y-3">
          {filteredPeople.length === 0 ? (
            <div className="rounded-2xl border border-slate-200 bg-white px-5 py-10 text-center text-sm text-slate-500">
              {sortedPeople.length === 0
                ? 'Kayıtlı aktif kişi bulunmuyor.'
                : 'Arama kriterine uygun kişi bulunamadı.'}
            </div>
          ) : (
            filteredPeople.map((person) => {
              const account = period.accounts[person.id];
              const totals = getAccountTotals(account);
              const waUrl = buildWhatsAppUrl(person.phone, totals.remaining);
              const waSentAt = whatsappSentMap[`${period.id}:${person.id}`];
              const isSentToday = Boolean(
                waSentAt && getLocalDateKey(waSentAt) === currentDateKey
              );
              const lastGlobalWaSentAt = lastWhatsAppSentByPerson[person.id];

              return (
                <article
                  key={person.id}
                  className="rounded-2xl border border-slate-200 bg-white p-4 shadow-2xs"
                >
                  <div className="flex items-start justify-between gap-3">
                    <div className="min-w-0 flex-1">
                      <h2 className="text-base font-bold leading-snug text-slate-950 break-words">
                        {person.name}
                      </h2>
                      <div className="mt-0.5 text-xs text-slate-500 tabular-nums">
                        <span className="font-mono">#{person.orderNo}</span>
                        <span className="mx-1.5" aria-hidden="true">
                          ·
                        </span>
                        <span className="font-mono">
                          {person.phone || 'Telefon girilmedi'}
                        </span>
                      </div>
                    </div>

                    <div className="shrink-0 text-right">
                      <div className="text-[11px] font-medium text-slate-500">
                        Kalan Hesap
                      </div>
                      <div
                        className={`font-mono text-lg font-extrabold leading-tight tabular-nums whitespace-nowrap ${
                          totals.remaining > 0 ? 'text-red-700' : 'text-emerald-700'
                        }`}
                      >
                        {formatCurrency(totals.remaining)}
                      </div>
                    </div>
                  </div>

                  <div className="mt-3.5 border-t border-slate-100 pt-3">
                    {waUrl ? (
                      <a
                        href={waUrl}
                        onClick={() => onMarkWhatsAppSent(person.id)}
                        className={`flex min-h-[46px] w-full items-center justify-center gap-2 rounded-xl px-4 py-2.5 text-sm font-bold whitespace-nowrap transition-colors active:scale-[0.99] ${
                          isSentToday
                            ? 'border border-emerald-300 bg-emerald-50 text-emerald-800 hover:bg-emerald-100'
                            : 'bg-emerald-700 text-white hover:bg-emerald-800'
                        }`}
                      >
                        {isSentToday ? (
                          <>
                            <RefreshCw className="h-4 w-4 shrink-0" aria-hidden="true" />
                            <span>Tekrar Gönder</span>
                          </>
                        ) : (
                          <>
                            <MessageCircle className="h-4 w-4 shrink-0" aria-hidden="true" />
                            <span>WhatsApp Gönder</span>
                          </>
                        )}
                      </a>
                    ) : (
                      <button
                        type="button"
                        disabled
                        className="flex min-h-[46px] w-full cursor-not-allowed items-center justify-center gap-2 rounded-xl border border-slate-200 bg-slate-100 px-4 py-2.5 text-sm font-medium text-slate-400 whitespace-nowrap"
                      >
                        <MessageCircle className="h-4 w-4 shrink-0" aria-hidden="true" />
                        <span>Telefon Kayıtlı Değil</span>
                      </button>
                    )}

                    <div className="mt-2 text-center text-xs text-slate-500 tabular-nums">
                      Son mesaj gönderim tarihi:{' '}
                      <span className="font-medium text-slate-700">
                        {lastGlobalWaSentAt
                          ? formatDateTime(lastGlobalWaSentAt)
                          : 'Henüz gönderilmedi'}
                      </span>
                    </div>
                  </div>
                </article>
              );
            })
          )}
        </div>
      </main>
    </div>
  );
}

// ============================================================================
// 7. ANA UYGULAMA
// ============================================================================

const AUTO_SAVE_INTERVAL_SEC = 3;
const AUTO_SAVE_IDLE_MS = 10_000;

export default function App() {
  const [appState, setAppState] = useState<AppState | null>(null);
  const [activeTab, setActiveTab] = useState<ActiveTab>('ledger');
  const [ledgerResetKey, setLedgerResetKey] = useState<number>(0);
  const [currentDateKey, setCurrentDateKey] = useState<string>(() => getLocalDateKey(new Date()));
  const [selectedPersonId, setSelectedPersonId] = useState<string>('');
  const [justSaved, setJustSaved] = useState<boolean>(false);
  const [isExportingDailyList, setIsExportingDailyList] = useState<boolean>(false);
  const [toastMessage, setToastMessage] = useState<string | null>(null);
  const [backupSuccessBanner, setBackupSuccessBanner] = useState<string | null>(null);
  const [pendingModal, setPendingModal] = useState<PendingModal>(null);
  const [authEmailsModalOpen, setAuthEmailsModalOpen] = useState<boolean>(false);
  const [whatsappSentMap, setWhatsappSentMap] = useState<Record<string, string>>(() =>
    loadWhatsAppSentSession()
  );

  const [themeId, setThemeId] = useState<string>(() => loadSavedThemeId());
  const currentTheme = useMemo(() => getThemeById(themeId), [themeId]);

  const handleSelectTheme = useCallback((nextThemeId: string) => {
    setThemeId(nextThemeId);
    saveThemeId(nextThemeId);
  }, []);

  const [isMobileDevice, setIsMobileDevice] = useState<boolean>(() => detectMobileDevice());
  const [sessionEntryMode, setSessionEntryMode] = useState<EntryMode>('web');
  const [isSessionUnlocked, setIsSessionUnlocked] = useState<boolean>(false);
  const [needsDriveAuth, setNeedsDriveAuth] = useState<boolean>(true);
  const [driveUser, setDriveUser] = useState<AuthUser | null>(null);
  const [isLoggingIn, setIsLoggingIn] = useState<boolean>(false);
  const [loginMode, setLoginMode] = useState<EntryMode | null>(null);
  const [loginStatusText, setLoginStatusText] = useState<string | null>(null);
  const [loginErrorMessage, setLoginErrorMessage] = useState<string | null>(null);
  const [driveAutoSyncEnabled, setDriveAutoSyncEnabled] = useState<boolean>(false);
  const [isDriveSyncing, setIsDriveSyncing] = useState<boolean>(false);
  const [lastDriveSavedAt, setLastDriveSavedAt] = useState<string | null>(null);
  const [driveSyncError, setDriveSyncError] = useState<string | null>(null);
  const [driveLoadOpen, setDriveLoadOpen] = useState<boolean>(false);
  const [driveFiles, setDriveFiles] = useState<DriveFileSummary[]>([]);
  const [driveFilesLoading, setDriveFilesLoading] = useState<boolean>(false);
  const [driveFilesError, setDriveFilesError] = useState<string | null>(null);

  const stateRef = useRef<AppState | null>(appState);
  stateRef.current = appState;
  const driveFileIdRef = useRef<string | null>(null);
  const driveAutoSyncRef = useRef<boolean>(false);
  driveAutoSyncRef.current = driveAutoSyncEnabled;
  const needsDriveAuthRef = useRef<boolean>(true);
  needsDriveAuthRef.current = needsDriveAuth;
  const isDriveSyncingRef = useRef<boolean>(false);
  isDriveSyncingRef.current = isDriveSyncing;

  const lastEditAtRef = useRef<number>(Date.now());
  const lastSavedSigRef = useRef<string>('');
  const lastDriveSyncedSigRef = useRef<string>('');
  const prevSigRef = useRef<string>('');
  const suppressNextDirtyRef = useRef<boolean>(false);

  useEffect(() => {
    const syncDeviceKind = () => {
      const mobile = detectMobileDevice();
      setIsMobileDevice(mobile);
      if (!mobile) {
        setSessionEntryMode((prev) => (prev === 'mobile-whatsapp' ? 'web' : prev));
      }
    };
    syncDeviceKind();
    window.addEventListener('resize', syncDeviceKind);
    window.addEventListener('orientationchange', syncDeviceKind);
    return () => {
      window.removeEventListener('resize', syncDeviceKind);
      window.removeEventListener('orientationchange', syncDeviceKind);
    };
  }, []);

  useEffect(() => {
    const localState = loadAppState();
    const dailySession = loadValidDailySession(localState);
    if (!dailySession) return;

    const sig = getBusinessDataSignature(localState);
    suppressNextDirtyRef.current = true;
    prevSigRef.current = sig;
    lastSavedSigRef.current = sig;
    lastDriveSyncedSigRef.current = '';
    lastEditAtRef.current = Date.now() - AUTO_SAVE_IDLE_MS;

    const restoredMode: EntryMode =
      dailySession.entryMode === 'mobile-whatsapp' && detectMobileDevice()
        ? 'mobile-whatsapp'
        : 'web';

    setDriveUser(dailySession.user);
    setSessionEntryMode(restoredMode);
    setNeedsDriveAuth(true);
    setDriveAutoSyncEnabled(false);
    setIsSessionUnlocked(true);
    setAppState(localState);
    setSelectedPersonId(localState.people[0]?.id ?? '');
    setDriveSyncError(
      'Günlük oturumunuz açık; Google Drive yedeklemesi şu an pasif. Yedeklemeye devam etmek için Drive bağlantısını aktifleştirin.'
    );
  }, []);

  const showToast = useCallback((message: string) => {
    setToastMessage(message);
  }, []);

  useEffect(() => {
    if (!toastMessage) return;
    const timer = window.setTimeout(() => setToastMessage(null), 2000);
    return () => window.clearTimeout(timer);
  }, [toastMessage]);

  useEffect(() => {
    if (!backupSuccessBanner) return;
    const timer = window.setTimeout(() => setBackupSuccessBanner(null), 2000);
    return () => window.clearTimeout(timer);
  }, [backupSuccessBanner]);

  useEffect(() => {
    let midnightTimer: number | undefined;

    const checkAndRolloverDay = () => {
      const nextKey = getLocalDateKey(new Date());
      setCurrentDateKey((prevKey) => {
        if (prevKey === nextKey) return prevKey;
        const snapshot = stateRef.current;
        if (snapshot) {
          saveAppState(snapshot);
        }
        clearWhatsAppSentSession();
        setWhatsappSentMap({});
        return nextKey;
      });
    };

    const scheduleNextMidnight = () => {
      const now = new Date();
      const nextMidnight = new Date(
        now.getFullYear(),
        now.getMonth(),
        now.getDate() + 1,
        0,
        0,
        0,
        150
      );
      const delayMs = Math.max(1000, nextMidnight.getTime() - now.getTime());
      midnightTimer = window.setTimeout(() => {
        checkAndRolloverDay();
        scheduleNextMidnight();
      }, delayMs);
    };

    scheduleNextMidnight();
    const intervalId = window.setInterval(checkAndRolloverDay, 30_000);
    const handleVisibilityOrFocus = () => {
      if (document.visibilityState === 'visible') {
        checkAndRolloverDay();
      }
    };
    window.addEventListener('focus', checkAndRolloverDay);
    document.addEventListener('visibilitychange', handleVisibilityOrFocus);

    return () => {
      if (midnightTimer !== undefined) {
        window.clearTimeout(midnightTimer);
      }
      window.clearInterval(intervalId);
      window.removeEventListener('focus', checkAndRolloverDay);
      document.removeEventListener('visibilitychange', handleVisibilityOrFocus);
    };
  }, []);

  const currentBusinessSig = useMemo(
    () => (appState ? getBusinessDataSignature(appState) : ''),
    [appState]
  );

  useEffect(() => {
    if (!appState || !isSessionUnlocked) return;
    if (suppressNextDirtyRef.current) {
      suppressNextDirtyRef.current = false;
      prevSigRef.current = currentBusinessSig;
      return;
    }
    if (currentBusinessSig !== prevSigRef.current) {
      prevSigRef.current = currentBusinessSig;
      lastEditAtRef.current = Date.now();
    }
  }, [appState, isSessionUnlocked, currentBusinessSig]);

  const syncToDrivePrimary = useCallback(
    async (silent = false) => {
      const snapshotState = stateRef.current;
      if (!snapshotState) return;
      if (needsDriveAuthRef.current) {
        setNeedsDriveAuth(true);
        setDriveSyncError(
          'Veri yedeklemesi yapılamadı: Google hesabına giriş yapılması gerekiyor.'
        );
        return;
      }
      if (isDriveSyncingRef.current) return;
      const syncedSig = getBusinessDataSignature(snapshotState);
      setIsDriveSyncing(true);
      try {
        const result = await saveToPrimaryDriveFile(
          driveFileIdRef.current,
          snapshotState
        );
        driveFileIdRef.current = result.id;
        lastDriveSyncedSigRef.current = syncedSig;
        setLastDriveSavedAt(new Date().toISOString());
        setDriveSyncError(null);
        setBackupSuccessBanner('Veri yedeklemesi yapıldı.');
        if (!silent) {
          showToast(`Google Drive (${result.name}) başarıyla güncellendi.`);
        }
      } catch (err) {
        const message = err instanceof Error ? err.message : '';
        if (message === 'AUTH_REQUIRED') {
          if (stateRef.current) {
            saveAppState(stateRef.current);
            lastSavedSigRef.current = getBusinessDataSignature(stateRef.current);
          }
          setNeedsDriveAuth(true);
          setDriveAutoSyncEnabled(false);
          setDriveSyncError(
            'Veri yedeklemesi yapılamadı: Google Drive oturum süresi doldu. "Google Girişi Yap ve Eşitle" butonuna tıklayın.'
          );
          if (!silent) {
            showToast('Google Drive oturum süresi doldu. Tekrar bağlanın.');
          }
        } else {
          setDriveSyncError(
            'Veri yedeklemesi yapılamadı: Google Drive bağlantısı sağlanamadı. Lütfen Eşitle butonuna tıklayın.'
          );
          if (!silent) {
            showToast('Google Drive kaydı sırasında hata oluştu.');
          }
        }
      } finally {
        setIsDriveSyncing(false);
      }
    },
    [showToast]
  );

  const runAutoSaveCycle = useCallback(() => {
    const current = stateRef.current;
    if (!current) return;

    const currentSig = getBusinessDataSignature(current);
    const hasLocalChanges = currentSig !== lastSavedSigRef.current;
    const hasDriveChanges = currentSig !== lastDriveSyncedSigRef.current;

    // Veride değişiklik yoksa kayıt/yedekleme yapma
    if (!hasLocalChanges && !hasDriveChanges) {
      return;
    }

    // Veri girişi devam ederken kayıt yapma; son girişten itibaren 10 saniye bekle
    const idleElapsed = Date.now() - lastEditAtRef.current;
    if (idleElapsed < AUTO_SAVE_IDLE_MS) {
      return;
    }

    if (hasLocalChanges) {
      const { savedAt, saveCount } = saveAppState(current);
      lastSavedSigRef.current = currentSig;
      setAppState((prev) =>
        prev
          ? {
              ...prev,
              lastSavedAt: savedAt,
              saveCount,
            }
          : prev
      );
    }

    if (needsDriveAuthRef.current) {
      setDriveSyncError(
        'Veri yedeklemesi yapılamadı: Google hesabı girişi gerekiyor.'
      );
      return;
    }

    if (!driveAutoSyncRef.current) {
      setDriveSyncError(
        'Veri yedeklemesi yapılamadı: Otomatik Google Drive yedeklemesi duraklatılmış.'
      );
      return;
    }

    if (hasDriveChanges) {
      void syncToDrivePrimary(true);
    }
  }, [syncToDrivePrimary]);

  const performSave = useCallback(
    (showFeedback = false) => {
      const current = stateRef.current;
      if (!current) return;
      const sig = getBusinessDataSignature(current);
      const { savedAt, saveCount } = saveAppState(current);
      lastSavedSigRef.current = sig;
      setAppState((prev) =>
        prev
          ? {
              ...prev,
              lastSavedAt: savedAt,
              saveCount,
            }
          : prev
      );
      if (driveAutoSyncRef.current && !needsDriveAuthRef.current) {
        void syncToDrivePrimary(true);
      } else if (!needsDriveAuthRef.current) {
        void syncToDrivePrimary(true);
      } else {
        setDriveSyncError(
          'Veri yedeklemesi yapılamadı: Yerel kayıt tamamlandı ancak Google Drive bağlı değil.'
        );
      }
      if (showFeedback) {
        setJustSaved(true);
        window.setTimeout(() => setJustSaved(false), 1800);
      }
    },
    [syncToDrivePrimary]
  );

  useEffect(() => {
    if (!appState || !isSessionUnlocked) return;

    const interval = window.setInterval(() => {
      runAutoSaveCycle();
    }, AUTO_SAVE_INTERVAL_SEC * 1000);

    const handleBeforeUnload = () => {
      if (stateRef.current) {
        saveAppState(stateRef.current);
      }
    };
    window.addEventListener('beforeunload', handleBeforeUnload);

    return () => {
      window.clearInterval(interval);
      window.removeEventListener('beforeunload', handleBeforeUnload);
    };
  }, [appState !== null, isSessionUnlocked, runAutoSaveCycle]);

  const activePeriod = useMemo(() => {
    if (!appState) return null;
    const sortedAsc = sortPeriodsChronologically(appState.periods, false);
    return (
      sortedAsc.find((p) => p.id === appState.activePeriodId) ??
      sortedAsc[sortedAsc.length - 1]
    );
  }, [appState]);

  const activePeople = useMemo(
    () => (appState ? appState.people.filter((p) => !p.isArchived) : []),
    [appState]
  );

  const archivedPeople = useMemo(
    () => (appState ? appState.people.filter((p) => Boolean(p.isArchived)) : []),
    [appState]
  );

  useEffect(() => {
    if (!appState) return;
    if (!activePeople.some((p) => p.id === selectedPersonId)) {
      setSelectedPersonId(activePeople[0]?.id ?? '');
    }
  }, [appState, activePeople, selectedPersonId]);

  const handleManualSave = () => {
    performSave(true);
    showToast(
      !needsDriveAuth
        ? 'Veriler yerel olarak kaydedildi ve Google Drive’a yedekleniyor.'
        : 'Veriler yerel olarak kaydedildi.'
    );
  };

  const handleExportDailyList = async () => {
    if (!appState || !activePeriod || isExportingDailyList) return;
    setIsExportingDailyList(true);
    try {
      await exportDailyListToExcel(activePeriod, activePeople);
      showToast(`${activePeriod.label} dönemi için Günlük Liste Excel dosyası indirildi.`);
    } catch {
      showToast('Günlük Liste Excel dosyası oluşturulurken bir hata oluştu.');
    } finally {
      setIsExportingDailyList(false);
    }
  };

  const handleGoogleSignIn = async (requestedMode?: EntryMode) => {
    const effectiveMode: EntryMode =
      requestedMode === 'mobile-whatsapp' && detectMobileDevice()
        ? 'mobile-whatsapp'
        : requestedMode === 'web'
          ? 'web'
          : sessionEntryMode === 'mobile-whatsapp' && detectMobileDevice()
            ? 'mobile-whatsapp'
            : 'web';

    setIsLoggingIn(true);
    setLoginMode(effectiveMode);
    setLoginErrorMessage(null);
    setLoginStatusText('Gmail hesabı doğrulanıyor...');

    const wasAlreadyUnlocked = isSessionUnlocked && stateRef.current !== null;
    const previousEmail = driveUser?.email ? normalizeEmail(driveUser.email) : null;
    let verifiedUser: AuthUser | null = null;
    try {
      const result = await googleSignIn({
        hint: driveUser?.email ?? undefined,
      });
      if (!result) return;

      const userEmail = result.user.email ?? '';
      if (!isEmailAuthorized(userEmail, stateRef.current)) {
        await logout();
        clearDailySession();
        setDriveUser(null);
        setSessionEntryMode('web');
        setIsSessionUnlocked(false);
        setNeedsDriveAuth(true);
        setAppState(null);
        setLoginErrorMessage(
          `Erişim reddedildi: "${userEmail || 'Bilinmeyen hesap'}" yetkili Gmail listesinde değil. Verileri yalnızca yetkili hesap görebilir.`
        );
        return;
      }

      verifiedUser = result.user;
      saveDailySession(result.user, effectiveMode);

      setLoginStatusText('Google Drive kontrol ediliyor...');
      const existingDriveFile = await findPrimaryDriveFile();

      let loadedState: AppState;
      let driveSavedAt: string;
      let statusToast: string;

      if (wasAlreadyUnlocked && stateRef.current) {
        // Oturum zaten açıksa mevcut yerel çalışma verisini koruyup Drive'a yedekle
        loadedState = stateRef.current;
        const saved = await saveToPrimaryDriveFile(
          existingDriveFile?.id ?? driveFileIdRef.current,
          loadedState
        );
        driveFileIdRef.current = saved.id;
        driveSavedAt = saved.modifiedTime ?? new Date().toISOString();
        statusToast = 'Google Drive yedeklemesi aktifleştirildi ve verileriniz eşitlendi.';
        setBackupSuccessBanner('Veri yedeklemesi yapıldı.');
      } else if (existingDriveFile) {
        setLoginStatusText('Google Drive kayıtlarınız yükleniyor...');
        const remote = await readDriveJsonFile(existingDriveFile.id);
        if (
          remote &&
          Array.isArray(remote.products) &&
          Array.isArray(remote.people) &&
          Array.isArray(remote.periods) &&
          remote.periods.length > 0
        ) {
          const { state: normalized } = normalizeAndMigrateState(remote);
          const { savedAt, saveCount } = saveAppState(normalized);
          loadedState = {
            ...normalized,
            lastSavedAt: savedAt,
            saveCount,
          };
          driveFileIdRef.current = existingDriveFile.id;
          driveSavedAt = existingDriveFile.modifiedTime ?? new Date().toISOString();
          statusToast = 'Gmail girişi doğrulandı ve Google Drive kayıtlarınız yüklendi.';
        } else {
          loadedState = stateRef.current ?? loadAppState();
          const saved = await saveToPrimaryDriveFile(existingDriveFile.id, loadedState);
          driveFileIdRef.current = saved.id;
          driveSavedAt = saved.modifiedTime ?? new Date().toISOString();
          statusToast = 'Gmail girişi doğrulandı ve Google Drive etkinleştirildi.';
        }
      } else {
        setLoginStatusText('Google Drive’da kayıt dosyası oluşturuluyor...');
        loadedState = stateRef.current ?? loadAppState();
        const created = await saveToPrimaryDriveFile(null, loadedState);
        driveFileIdRef.current = created.id;
        driveSavedAt = created.modifiedTime ?? new Date().toISOString();
        statusToast = 'Google Drive etkinleştirildi ve ilk kaydınız Drive’a oluşturuldu.';
      }

      const sig = getBusinessDataSignature(loadedState);
      suppressNextDirtyRef.current = true;
      prevSigRef.current = sig;
      lastSavedSigRef.current = sig;
      lastDriveSyncedSigRef.current = sig;
      lastEditAtRef.current = Date.now();

      setDriveUser(result.user);
      setSessionEntryMode(effectiveMode);
      setIsSessionUnlocked(true);
      setNeedsDriveAuth(false);
      setAppState(loadedState);
      if (!wasAlreadyUnlocked) {
        const nextEmail = normalizeEmail(userEmail);
        if (previousEmail && previousEmail !== nextEmail) {
          clearWhatsAppSentSession();
          setWhatsappSentMap({});
        } else {
          setWhatsappSentMap(loadWhatsAppSentSession());
        }
        setSelectedPersonId(loadedState.people[0]?.id ?? '');
      }
      setLastDriveSavedAt(driveSavedAt);
      setDriveAutoSyncEnabled(true);
      setDriveSyncError(null);
      showToast(statusToast);
    } catch (err) {
      const detailedError = formatGoogleAuthErrorMessage(err);
      if (!verifiedUser && !wasAlreadyUnlocked) {
        await logout();
        driveFileIdRef.current = null;
        setDriveUser(null);
        setSessionEntryMode('web');
        setIsSessionUnlocked(false);
        setNeedsDriveAuth(true);
        setAppState(null);
        setDriveAutoSyncEnabled(false);
        setLoginErrorMessage(detailedError);
      } else if (wasAlreadyUnlocked || (isSessionUnlocked && stateRef.current)) {
        setNeedsDriveAuth(true);
        setDriveAutoSyncEnabled(false);
        setDriveSyncError(detailedError);
        showToast(detailedError);
      } else {
        setNeedsDriveAuth(true);
        setDriveAutoSyncEnabled(false);
        setLoginErrorMessage(detailedError);
      }
    } finally {
      setIsLoggingIn(false);
      setLoginMode(null);
      setLoginStatusText(null);
    }
  };

  const handleSyncFromAlert = () => {
    if (needsDriveAuth) {
      void handleGoogleSignIn(sessionEntryMode);
      return;
    }
    if (!driveAutoSyncEnabled) {
      setPendingModal({ type: 'drive-enable-autosync' });
      return;
    }
    void syncToDrivePrimary(false);
  };

  const handleGoogleLogout = async () => {
    if (stateRef.current) {
      saveAppState(stateRef.current);
    }
    await logout();
    clearDailySession();
    driveFileIdRef.current = null;
    lastSavedSigRef.current = '';
    lastDriveSyncedSigRef.current = '';
    prevSigRef.current = '';
    setDriveUser(null);
    setSessionEntryMode('web');
    setIsSessionUnlocked(false);
    setNeedsDriveAuth(true);
    setAppState(null);
    setDriveAutoSyncEnabled(false);
    setDriveSyncError(null);
    setBackupSuccessBanner(null);
    setToastMessage(null);
    setLoginErrorMessage(null);
  };

  const handleToggleDriveAutoSync = () => {
    if (driveAutoSyncEnabled) {
      setDriveAutoSyncEnabled(false);
      setDriveSyncError(
        'Veri yedeklemesi durduruldu. Yeniden başlatmak için Eşitle butonuna tıklayın.'
      );
      showToast('Otomatik Google Drive yedeklemesi durduruldu.');
    } else {
      setPendingModal({ type: 'drive-enable-autosync' });
    }
  };

  const handleConfirmEnableDriveAutoSync = async () => {
    setPendingModal(null);
    setDriveAutoSyncEnabled(true);
    setDriveSyncError(null);
    await syncToDrivePrimary(false);
  };

  const handleConfirmManualDriveSave = async () => {
    setPendingModal(null);
    await syncToDrivePrimary(false);
  };

  const handleConfirmCreateDriveSnapshot = async () => {
    setPendingModal(null);
    if (!stateRef.current || needsDriveAuthRef.current) {
      setNeedsDriveAuth(true);
      setDriveSyncError('Veri yedeklemesi yapılamadı: Google hesabına giriş yapılması gerekiyor.');
      return;
    }
    setIsDriveSyncing(true);
    try {
      const now = new Date();
      const stamp = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(
        now.getDate()
      ).padStart(2, '0')}_${String(now.getHours()).padStart(2, '0')}-${String(
        now.getMinutes()
      ).padStart(2, '0')}-${String(now.getSeconds()).padStart(2, '0')}`;
      const fileName = `esnaf-defteri-kayit-${stamp}.json`;
      const created = await createDriveJsonFile(fileName, stateRef.current);
      setLastDriveSavedAt(new Date().toISOString());
      setDriveSyncError(null);
      setBackupSuccessBanner('Veri yedeklemesi yapıldı.');
      showToast(`Google Drive’da yeni kayıt oluşturuldu: ${created.name}`);
    } catch (err) {
      const message = err instanceof Error ? err.message : '';
      if (message === 'AUTH_REQUIRED') {
        setNeedsDriveAuth(true);
        setAppState(null);
        setDriveAutoSyncEnabled(false);
        setLoginErrorMessage('Google Drive oturumu sona erdi. Lütfen tekrar giriş yapın.');
      } else {
        setDriveSyncError('Veri yedeklemesi yapılamadı: Google Drive’da yeni kayıt oluşturulamadı.');
        showToast('Google Drive’da yeni kayıt oluşturulamadı.');
      }
    } finally {
      setIsDriveSyncing(false);
    }
  };

  const fetchDriveFilesList = async () => {
    setDriveFilesLoading(true);
    setDriveFilesError(null);
    try {
      const files = await listAppDriveFiles();
      setDriveFiles(files);
    } catch (err) {
      const message = err instanceof Error ? err.message : '';
      if (message === 'AUTH_REQUIRED') {
        setNeedsDriveAuth(true);
        setAppState(null);
        setDriveAutoSyncEnabled(false);
        setDriveLoadOpen(false);
        setLoginErrorMessage('Google Drive oturumu sona erdi. Lütfen tekrar giriş yapın.');
      } else {
        setDriveFilesError('Google Drive dosyaları listelenemedi.');
      }
    } finally {
      setDriveFilesLoading(false);
    }
  };

  const handleOpenDriveLoadModal = () => {
    setDriveLoadOpen(true);
    void fetchDriveFilesList();
  };

  const handleConfirmLoadDriveFile = async (file: DriveFileSummary) => {
    setDriveFilesLoading(true);
    setDriveFilesError(null);
    try {
      const loaded = await readDriveJsonFile(file.id);
      if (
        !loaded ||
        !Array.isArray(loaded.products) ||
        !Array.isArray(loaded.people) ||
        !Array.isArray(loaded.periods) ||
        loaded.periods.length === 0
      ) {
        setDriveFilesError('Seçilen dosya geçerli bir Esnaf Defteri kaydı içermiyor.');
        return;
      }
      if (file.name === PRIMARY_DRIVE_FILE_NAME) {
        driveFileIdRef.current = file.id;
      }
      const { state: migrated } = normalizeAndMigrateState(loaded);
      const { savedAt, saveCount } = saveAppState(migrated);
      const nextLoadedState: AppState = {
        ...migrated,
        lastSavedAt: savedAt,
        saveCount,
      };
      const sig = getBusinessDataSignature(nextLoadedState);
      suppressNextDirtyRef.current = true;
      prevSigRef.current = sig;
      lastSavedSigRef.current = sig;
      lastDriveSyncedSigRef.current = sig;
      lastEditAtRef.current = Date.now();

      setAppState(nextLoadedState);
      setSelectedPersonId(migrated.people[0]?.id ?? '');
      setDriveLoadOpen(false);
      showToast(`${file.name} dosyası Google Drive’dan yüklendi.`);
    } catch (err) {
      const message = err instanceof Error ? err.message : '';
      if (message === 'AUTH_REQUIRED') {
        setNeedsDriveAuth(true);
        setAppState(null);
        setDriveAutoSyncEnabled(false);
        setDriveLoadOpen(false);
        setLoginErrorMessage('Google Drive oturumu sona erdi. Lütfen tekrar giriş yapın.');
      } else {
        setDriveFilesError('Seçili dosya Google Drive’dan okunamadı.');
      }
    } finally {
      setDriveFilesLoading(false);
    }
  };

  const handleAddAuthorizedEmail = (email: string) => {
    const normalized = normalizeEmail(email);
    setAppState((prev) => {
      if (!prev) return prev;
      const nextEmails = getAuthorizedEmails({
        authorizedEmails: [...(prev.authorizedEmails ?? []), normalized],
      });
      return { ...prev, authorizedEmails: nextEmails };
    });
    showToast(`${normalized} yetkili Gmail listesine eklendi.`);
  };

  const handleRemoveAuthorizedEmail = (email: string) => {
    const normalized = normalizeEmail(email);
    if (normalized === PRIMARY_OWNER_EMAIL) return;
    setAppState((prev) => {
      if (!prev) return prev;
      const nextEmails = getAuthorizedEmails(prev).filter((e) => e !== normalized);
      return { ...prev, authorizedEmails: nextEmails };
    });
    showToast(`${normalized} yetkili Gmail listesinden çıkarıldı.`);
  };

  const handleSelectPeriod = (periodId: string) => {
    setAppState((prev) => (prev ? { ...prev, activePeriodId: periodId } : prev));
  };

  const handleUpdatePerson = (
    personId: string,
    patch: { name?: string; phone?: string }
  ) => {
    setAppState((prev) =>
      prev
        ? {
            ...prev,
            people: prev.people.map((p) => (p.id === personId ? { ...p, ...patch } : p)),
          }
        : prev
    );
  };

  const handleAddPerson = (name: string, phone: string) => {
    if (!appState) return;
    const maxOrder = appState.people.reduce((max, p) => Math.max(max, p.orderNo), 0);
    const newPerson: Person = {
      id: `person-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      orderNo: maxOrder + 1,
      name,
      phone,
    };

    setAppState((prev) =>
      prev
        ? {
            ...prev,
            people: [...prev.people, newPerson],
            periods: prev.periods.map((period) =>
              period.status === 'open'
                ? {
                    ...period,
                    accounts: {
                      ...period.accounts,
                      [newPerson.id]: createEmptyAccount(newPerson.id, 0),
                    },
                  }
                : period
            ),
          }
        : prev
    );

    setSelectedPersonId(newPerson.id);
    showToast(`${name} kişi listesine eklendi.`);
  };

  const handleConfirmRemovePerson = (person: Person) => {
    const archivedAt = new Date().toISOString();
    setAppState((prev) =>
      prev
        ? {
            ...prev,
            people: prev.people.map((p) =>
              p.id === person.id ? { ...p, isArchived: true, archivedAt } : p
            ),
          }
        : prev
    );
    setPendingModal(null);
    showToast(`${person.name} arşiv kişilerine taşındı. İşlem geçmişi korunmaktadır.`);
  };

  const handleReactivatePerson = (personId: string) => {
    const person = appState?.people.find((p) => p.id === personId);
    setAppState((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        people: prev.people.map((p) =>
          p.id === personId
            ? { ...p, isArchived: false, archivedAt: undefined }
            : p
        ),
        periods: prev.periods.map((period) => {
          if (period.status !== 'open' || period.accounts[personId]) {
            return period;
          }
          return {
            ...period,
            accounts: {
              ...period.accounts,
              [personId]: createEmptyAccount(personId, 0),
            },
          };
        }),
      };
    });
    if (person) {
      showToast(`${person.name} tekrar aktifleştirildi.`);
    }
  };

  const handleAddProduct = (name: string, price: number, unit: string) => {
    const newProduct: Product = {
      id: `prod-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      name,
      price,
      unit,
    };
    setAppState((prev) =>
      prev
        ? {
            ...prev,
            products: [...prev.products, newProduct],
          }
        : prev
    );
    showToast(`${name} tüm kişiler için ürün listesine eklendi.`);
  };

  const handleUpdateProduct = (
    productId: string,
    patch: { name?: string; price?: number; unit?: string }
  ) => {
    if (!appState) return;
    const targetProduct = appState.products.find((p) => p.id === productId);
    const isPriceChanged =
      targetProduct !== undefined &&
      patch.price !== undefined &&
      patch.price !== targetProduct.price;
    const nowIso = new Date().toISOString();

    setAppState((prev) =>
      prev
        ? {
            ...prev,
            products: prev.products.map((prod) => {
              if (prod.id !== productId) return prod;
              if (patch.price !== undefined && patch.price !== prod.price) {
                return {
                  ...prod,
                  ...patch,
                  previousPrice: prod.price,
                  priceUpdatedAt: nowIso,
                };
              }
              return { ...prod, ...patch };
            }),
          }
        : prev
    );

    if (isPriceChanged && targetProduct && patch.price !== undefined) {
      showToast(
        `${targetProduct.name} fiyatı ${formatCurrency(targetProduct.price)} → ${formatCurrency(patch.price)} olarak güncellendi.`
      );
    }
  };

  const handleConfirmRemoveProduct = (product: Product) => {
    setAppState((prev) =>
      prev
        ? {
            ...prev,
            products: prev.products.filter((prod) => prod.id !== product.id),
          }
        : prev
    );
    setPendingModal(null);
    showToast(`${product.name} ürün listesinden çıkarıldı.`);
  };

  const handleUpdatePaidAmount = (personId: string, paidAmount: number) => {
    setAppState((prev) => {
      if (!prev) return prev;
      const updatedPeriods = prev.periods.map((period) => {
        if (period.id !== prev.activePeriodId || period.status === 'closed') {
          return period;
        }
        const existing = period.accounts[personId] ?? createEmptyAccount(personId, 0);
        if (existing.isClosed) return period;
        return {
          ...period,
          accounts: {
            ...period.accounts,
            [personId]: {
              ...existing,
              paidAmount,
            },
          },
        };
      });
      return {
        ...prev,
        periods: recalculateSubsequentCarryOvers(
          updatedPeriods,
          prev.activePeriodId,
          prev.people
        ),
      };
    });
  };

  const handleSetTodayProductQty = (
    personId: string,
    productId: string,
    targetTodayQty: number
  ) => {
    if (!appState) return;
    const product = appState.products.find((p) => p.id === productId);
    if (!product) return;

    const clampedTargetQty = Math.max(0, roundQty(targetTodayQty));
    const todayKey = currentDateKey || getLocalDateKey(new Date());
    const nowIso = new Date().toISOString();

    setAppState((prev) => {
      if (!prev) return prev;
      const updatedPeriods = prev.periods.map((period) => {
        if (period.id !== prev.activePeriodId || period.status === 'closed') {
          return period;
        }
        const existing = period.accounts[personId] ?? createEmptyAccount(personId, 0);
        if (existing.isClosed) return period;

        const currentTodayQty = roundQty(
          getAccountTodayStats(existing, todayKey).todayQuantities[productId] ?? 0
        );
        if (clampedTargetQty === currentTodayQty) return period;

        const logsWithoutProductToday = existing.logs.filter(
          (log) =>
            !(
              log.productId === productId &&
              getLocalDateKey(log.timestamp) === todayKey
            )
        );

        let nextLogs = logsWithoutProductToday;
        if (clampedTargetQty > 0) {
          const newLog: LedgerLogEntry = {
            id: `log-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
            timestamp: nowIso,
            personId,
            productId,
            productName: product.name,
            deltaQty: clampedTargetQty,
            unitPrice: product.price,
            totalAmount: roundMoney(clampedTargetQty * product.price),
          };
          nextLogs = [newLog, ...logsWithoutProductToday];
        }

        const recomputed = recomputeAccountAggregatesFromLogs(nextLogs);

        return {
          ...period,
          accounts: {
            ...period.accounts,
            [personId]: {
              ...existing,
              quantities: recomputed.quantities,
              productsTotalAmount: recomputed.productsTotalAmount,
              logs: nextLogs,
            },
          },
        };
      });

      return {
        ...prev,
        periods: recalculateSubsequentCarryOvers(
          updatedPeriods,
          prev.activePeriodId,
          prev.people
        ),
      };
    });
  };

  const handleAddCashCharge = (personId: string, amount: number) => {
    if (!appState || !Number.isFinite(amount) || amount <= 0) return;
    const roundedAmount = roundMoney(amount);
    const person = appState.people.find((p) => p.id === personId);
    let updated = false;

    setAppState((prev) => {
      if (!prev) return prev;
      const updatedPeriods = prev.periods.map((period) => {
        if (period.id !== prev.activePeriodId || period.status === 'closed') {
          return period;
        }
        const existing = period.accounts[personId] ?? createEmptyAccount(personId, 0);
        if (existing.isClosed) return period;
        updated = true;

        const newLog: LedgerLogEntry = {
          id: `log-cash-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
          timestamp: new Date().toISOString(),
          personId,
          productId: CASH_PRODUCT_ID,
          productName: 'NAKİT',
          deltaQty: 1,
          unitPrice: roundedAmount,
          totalAmount: roundedAmount,
        };

        const nextLogs = [newLog, ...existing.logs];
        const recomputed = recomputeAccountAggregatesFromLogs(nextLogs);

        return {
          ...period,
          accounts: {
            ...period.accounts,
            [personId]: {
              ...existing,
              quantities: recomputed.quantities,
              productsTotalAmount: recomputed.productsTotalAmount,
              logs: nextLogs,
            },
          },
        };
      });
      return {
        ...prev,
        periods: recalculateSubsequentCarryOvers(
          updatedPeriods,
          prev.activePeriodId,
          prev.people
        ),
      };
    });

    if (person && updated) {
      showToast(`${person.name} hesabına ${formatCurrency(roundedAmount)} nakit eklendi.`);
    }
  };

  const handleAddCashPayment = (personId: string, amount: number) => {
    if (!appState || !Number.isFinite(amount) || amount <= 0) return;
    const roundedAmount = roundMoney(amount);
    const person = appState.people.find((p) => p.id === personId);
    let updated = false;

    setAppState((prev) => {
      if (!prev) return prev;
      const updatedPeriods = prev.periods.map((period) => {
        if (period.id !== prev.activePeriodId || period.status === 'closed') {
          return period;
        }
        const existing = period.accounts[personId] ?? createEmptyAccount(personId, 0);
        if (existing.isClosed) return period;
        updated = true;
        return {
          ...period,
          accounts: {
            ...period.accounts,
            [personId]: {
              ...existing,
              paidAmount: roundMoney(existing.paidAmount + roundedAmount),
            },
          },
        };
      });
      return {
        ...prev,
        periods: recalculateSubsequentCarryOvers(
          updatedPeriods,
          prev.activePeriodId,
          prev.people
        ),
      };
    });

    if (person && updated) {
      showToast(`${person.name} için ${formatCurrency(roundedAmount)} nakit ödeme işlendi.`);
    }
  };

  const handleClearTodayPerson = (personId: string) => {
    if (!appState) return;
    const todayKey = currentDateKey || getLocalDateKey(new Date());
    const person = appState.people.find((p) => p.id === personId);

    setAppState((prev) => {
      if (!prev) return prev;
      const updatedPeriods = prev.periods.map((period) => {
        if (period.id !== prev.activePeriodId || period.status === 'closed') {
          return period;
        }
        const existing = period.accounts[personId];
        if (!existing || existing.isClosed) return period;

        const hasTodayLogs = existing.logs.some(
          (l) => getLocalDateKey(l.timestamp) === todayKey
        );
        if (!hasTodayLogs) return period;

        const pastLogs = existing.logs.filter(
          (l) => getLocalDateKey(l.timestamp) !== todayKey
        );
        const recomputed = recomputeAccountAggregatesFromLogs(pastLogs);

        return {
          ...period,
          accounts: {
            ...period.accounts,
            [personId]: {
              ...existing,
              quantities: recomputed.quantities,
              productsTotalAmount: recomputed.productsTotalAmount,
              logs: pastLogs,
            },
          },
        };
      });
      return {
        ...prev,
        periods: recalculateSubsequentCarryOvers(
          updatedPeriods,
          prev.activePeriodId,
          prev.people
        ),
      };
    });

    if (person) {
      showToast(`${person.name} için yalnızca bugünkü veri girişi temizlendi.`);
    }
  };

  const handleSaveDayHistoryLogs = (
    personId: string,
    dateKey: string,
    items: DayEditProductItem[],
    cashAmount: number
  ) => {
    if (!appState) return;
    const person = appState.people.find((p) => p.id === personId);
    if (!person || person.isArchived) return;

    const cleanDateTimestamp = `${dateKey}T12:00:00`;
    const roundedCash = Math.max(0, roundMoney(cashAmount));

    setAppState((prev) => {
      if (!prev) return prev;
      const updatedPeriods = prev.periods.map((period) => {
        if (period.id !== prev.activePeriodId || period.status === 'closed') {
          return period;
        }
        const existing = period.accounts[personId] ?? createEmptyAccount(personId, 0);
        if (existing.isClosed) return period;

        const otherDayLogs = existing.logs.filter(
          (l) => getLocalDateKey(l.timestamp) !== dateKey
        );

        const newDayLogs: LedgerLogEntry[] = [];
        items.forEach((item, idx) => {
          const qty = roundQty(item.qty);
          if (qty <= 0) return;
          newDayLogs.push({
            id: `log-edit-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
            timestamp: cleanDateTimestamp,
            personId,
            productId: item.productId,
            productName: item.productName,
            deltaQty: qty,
            unitPrice: item.unitPrice,
            totalAmount: roundMoney(qty * item.unitPrice),
          });
        });

        if (roundedCash > 0) {
          newDayLogs.push({
            id: `log-cash-edit-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
            timestamp: cleanDateTimestamp,
            personId,
            productId: CASH_PRODUCT_ID,
            productName: 'NAKİT',
            deltaQty: 1,
            unitPrice: roundedCash,
            totalAmount: roundedCash,
          });
        }

        const nextLogs = [...newDayLogs, ...otherDayLogs].sort(
          (a, b) => new Date(b.timestamp).getTime() - new Date(a.timestamp).getTime()
        );
        const recomputed = recomputeAccountAggregatesFromLogs(nextLogs);

        return {
          ...period,
          accounts: {
            ...period.accounts,
            [personId]: {
              ...existing,
              quantities: recomputed.quantities,
              productsTotalAmount: recomputed.productsTotalAmount,
              logs: nextLogs,
            },
          },
        };
      });

      return {
        ...prev,
        periods: recalculateSubsequentCarryOvers(
          updatedPeriods,
          prev.activePeriodId,
          prev.people
        ),
      };
    });

    showToast(
      `${person.name} · ${formatDateKeyToTurkish(dateKey)} tarihli işlem geçmişi güncellendi.`
    );
  };

  const handleTogglePersonClosed = (personId: string) => {
    setAppState((prev) =>
      prev
        ? {
            ...prev,
            periods: prev.periods.map((period) => {
              if (period.id !== prev.activePeriodId || period.status === 'closed') {
                return period;
              }
              const existing = period.accounts[personId] ?? createEmptyAccount(personId, 0);
              const nextClosed = !existing.isClosed;
              return {
                ...period,
                accounts: {
                  ...period.accounts,
                  [personId]: {
                    ...existing,
                    isClosed: nextClosed,
                    closedAt: nextClosed ? new Date().toISOString() : undefined,
                  },
                },
              };
            }),
          }
        : prev
    );
  };

  const handleMarkWhatsAppSent = (personId: string) => {
    if (!appState) return;
    const sentAt = new Date().toISOString();
    const key = `${appState.activePeriodId}:${personId}`;
    setWhatsappSentMap((prev) => {
      const next = { ...prev, [key]: sentAt };
      saveWhatsAppSentSession(next);
      return next;
    });
    setAppState((prev) => {
      if (!prev) return prev;
      const nextState: AppState = {
        ...prev,
        lastWhatsAppSentByPerson: {
          ...(prev.lastWhatsAppSentByPerson ?? {}),
          [personId]: sentAt,
        },
      };
      const { savedAt, saveCount } = saveAppState(nextState);
      lastSavedSigRef.current = getBusinessDataSignature(nextState);
      return {
        ...nextState,
        lastSavedAt: savedAt,
        saveCount,
      };
    });
  };

  const createNextPeriodFrom = (
    closedPeriod: Period,
    people: Person[],
    products: Product[]
  ): Period => {
    const { year, month } = getNextYearMonth(closedPeriod.year, closedPeriod.month);
    const nextId = getPeriodId(year, month);
    const nextAccounts: Record<string, PersonPeriodAccount> = {};

    for (const person of people) {
      const prevAccount = closedPeriod.accounts[person.id];
      const totals = getAccountTotals(prevAccount);
      nextAccounts[person.id] = createEmptyAccount(person.id, totals.remaining);
    }

    return {
      id: nextId,
      label: getPeriodLabel(year, month),
      year,
      month,
      status: 'open',
      createdAt: new Date().toISOString(),
      accounts: nextAccounts,
      productsSnapshot: [...products],
    };
  };

  const handleConfirmClosePeriod = () => {
    const nowIso = new Date().toISOString();
    let unlockedExistingNextLabel: string | null = null;

    setAppState((prev) => {
      if (!prev) return prev;
      const current = prev.periods.find((p) => p.id === prev.activePeriodId);
      if (!current || current.status === 'closed') return prev;

      const lockedAccounts: Record<string, PersonPeriodAccount> = {};
      for (const person of prev.people) {
        const existing = current.accounts[person.id] ?? createEmptyAccount(person.id, 0);
        lockedAccounts[person.id] = {
          ...existing,
          isClosed: true,
          closedAt: existing.closedAt ?? nowIso,
        };
      }

      const snapshotProducts: Product[] = [...prev.products];
      const snapshotIds = new Set(snapshotProducts.map((p) => p.id));

      for (const acc of Object.values(lockedAccounts)) {
        for (const log of acc.logs) {
          if (!snapshotIds.has(log.productId)) {
            snapshotIds.add(log.productId);
            snapshotProducts.push({
              id: log.productId,
              name:
                log.productId === CASH_PRODUCT_ID
                  ? 'NAKİT'
                  : `${log.productName} (Silinen)`,
              price: log.unitPrice,
              unit: log.productId === CASH_PRODUCT_ID ? 'TL' : 'Adet',
            });
          }
        }
      }

      const closedPeriod: Period = {
        ...current,
        status: 'closed',
        closedAt: nowIso,
        accounts: lockedAccounts,
        productsSnapshot: snapshotProducts,
      };

      const nextYm = getNextYearMonth(closedPeriod.year, closedPeriod.month);
      const nextPeriodId = getPeriodId(nextYm.year, nextYm.month);
      const sortedChronological = sortPeriodsChronologically(prev.periods, false);
      const existingNextPeriod =
        sortedChronological.find((p) => p.id === nextPeriodId) ??
        sortedChronological.find(
          (p) => getPeriodSortValue(p) > getPeriodSortValue(closedPeriod)
        );

      let finalPeriods: Period[];
      let targetActivePeriodId: string;

      if (existingNextPeriod) {
        unlockedExistingNextLabel = existingNextPeriod.label;
        const refreshedAccounts: Record<string, PersonPeriodAccount> = {};
        for (const [pid, acc] of Object.entries(existingNextPeriod.accounts)) {
          refreshedAccounts[pid] = {
            ...acc,
            isClosed: false,
            closedAt: undefined,
          };
        }
        for (const person of prev.people) {
          const prevAccount = closedPeriod.accounts[person.id];
          const totals = getAccountTotals(prevAccount);
          const existingNextAccount =
            refreshedAccounts[person.id] ?? createEmptyAccount(person.id, totals.remaining);
          refreshedAccounts[person.id] = {
            ...existingNextAccount,
            carryOverBalance: totals.remaining,
            isClosed: false,
            closedAt: undefined,
          };
        }
        finalPeriods = prev.periods.map((p): Period => {
          if (p.id === closedPeriod.id) return closedPeriod;
          if (p.id === existingNextPeriod.id) {
            return {
              ...existingNextPeriod,
              status: 'open',
              closedAt: undefined,
              accounts: refreshedAccounts,
            };
          }
          return p.status === 'open'
            ? { ...p, status: 'closed', closedAt: p.closedAt ?? nowIso }
            : p;
        });
        targetActivePeriodId = existingNextPeriod.id;
      } else {
        const nextPeriod = createNextPeriodFrom(closedPeriod, prev.people, prev.products);
        finalPeriods = [
          ...prev.periods.map((p): Period => {
            if (p.id === closedPeriod.id) return closedPeriod;
            return p.status === 'open'
              ? { ...p, status: 'closed', closedAt: p.closedAt ?? nowIso }
              : p;
          }),
          nextPeriod,
        ];
        targetActivePeriodId = nextPeriod.id;
      }

      const cascadedPeriods = recalculateSubsequentCarryOvers(
        finalPeriods,
        closedPeriod.id,
        prev.people
      );

      const nextState: AppState = {
        ...prev,
        periods: enforceSingleOpenPeriod(cascadedPeriods, targetActivePeriodId),
        activePeriodId: targetActivePeriodId,
      };
      saveAppState(nextState);
      lastSavedSigRef.current = getBusinessDataSignature(nextState);
      return nextState;
    });

    setPendingModal(null);
    showToast(
      unlockedExistingNextLabel
        ? `Dönem kilitlendi, sıradaki dönem (${unlockedExistingNextLabel}) açıldı ve bakiyeler güncellendi.`
        : 'Dönem kapatıldı, veriler kilitlendi ve bakiyeler yeni aya devredildi.'
    );
  };

  const handleConfirmReopenPeriod = (periodId: string) => {
    let reopenedLabel = '';
    const nowIso = new Date().toISOString();
    setAppState((prev) => {
      if (!prev) return prev;
      const target = prev.periods.find((p) => p.id === periodId);
      if (!target || target.status !== 'closed') return prev;
      reopenedLabel = target.label;

      const unlockedAccounts: Record<string, PersonPeriodAccount> = {};
      for (const [personId, acc] of Object.entries(target.accounts)) {
        unlockedAccounts[personId] = {
          ...acc,
          isClosed: false,
          closedAt: undefined,
        };
      }
      for (const person of prev.people) {
        if (!unlockedAccounts[person.id]) {
          unlockedAccounts[person.id] = createEmptyAccount(person.id, 0);
        }
      }

      const reopenedPeriod: Period = {
        ...target,
        status: 'open',
        closedAt: undefined,
        accounts: unlockedAccounts,
      };

      const nextPeriods: Period[] = prev.periods.map((p) => {
        if (p.id === periodId) return reopenedPeriod;
        if (p.status === 'open') {
          return {
            ...p,
            status: 'closed',
            closedAt: p.closedAt ?? nowIso,
          };
        }
        return p;
      });

      const nextState: AppState = {
        ...prev,
        periods: enforceSingleOpenPeriod(nextPeriods, periodId),
        activePeriodId: periodId,
      };
      saveAppState(nextState);
      lastSavedSigRef.current = getBusinessDataSignature(nextState);
      return nextState;
    });

    setPendingModal(null);
    if (reopenedLabel) {
      showToast(
        `${reopenedLabel} dönemi açıldı. Bu dönem kilitlenene kadar diğer tüm dönemler kilitlendi.`
      );
    }
  };

  const handleStartNewPeriodIfNoneOpen = () => {
    if (!appState) return;
    const sortedAsc = sortPeriodsChronologically(appState.periods, false);
    const latest = sortedAsc[sortedAsc.length - 1];
    if (!latest || appState.periods.some((p) => p.status === 'open')) return;
    const nextPeriod = createNextPeriodFrom(latest, appState.people, appState.products);
    setAppState((prev) =>
      prev
        ? {
            ...prev,
            periods: enforceSingleOpenPeriod(
              sortPeriodsChronologically([...prev.periods, nextPeriod], false),
              nextPeriod.id
            ),
            activePeriodId: nextPeriod.id,
          }
        : prev
    );
    showToast(`${nextPeriod.label} dönemi açıldı.`);
  };

  const handleImportBackup = async (file: File) => {
    try {
      const text = await file.text();
      const parsed = JSON.parse(text) as AppState;
      if (
        !parsed ||
        !Array.isArray(parsed.products) ||
        !Array.isArray(parsed.people) ||
        !Array.isArray(parsed.periods) ||
        parsed.periods.length === 0
      ) {
        showToast('Geçersiz yedek dosyası formatı.');
        return;
      }
      const { state: migrated } = normalizeAndMigrateState(parsed);
      const { savedAt, saveCount } = saveAppState(migrated);
      const importedState: AppState = {
        ...migrated,
        lastSavedAt: savedAt,
        saveCount,
      };
      const sig = getBusinessDataSignature(importedState);
      suppressNextDirtyRef.current = true;
      prevSigRef.current = sig;
      lastSavedSigRef.current = sig;
      lastEditAtRef.current = Date.now();
      setAppState(importedState);
      setSelectedPersonId(migrated.people[0]?.id ?? '');
      showToast('Yedek dosyası başarıyla yüklendi.');
    } catch {
      showToast('Yedek dosyası okunamadı.');
    }
  };

  const closePeriodDetails = useMemo(() => {
    if (!appState || !activePeriod) return [];
    let gross = 0;
    let paid = 0;
    let remaining = 0;
    for (const person of activePeople) {
      const t = getAccountTotals(activePeriod.accounts[person.id]);
      gross += t.grossTotal;
      paid += t.paid;
      remaining += t.remaining;
    }
    const nextYm = getNextYearMonth(activePeriod.year, activePeriod.month);
    const nextPeriodId = getPeriodId(nextYm.year, nextYm.month);
    const sortedChronological = sortPeriodsChronologically(appState.periods, false);
    const existingNext =
      sortedChronological.find((p) => p.id === nextPeriodId) ??
      sortedChronological.find(
        (p) => getPeriodSortValue(p) > getPeriodSortValue(activePeriod)
      );

    return [
      { label: 'Kilitlenecek Dönem', value: activePeriod.label },
      {
        label: existingNext ? 'Kilidi Açılacak Sıradaki Dönem' : 'Yeni Açılacak Dönem',
        value: existingNext ? existingNext.label : getPeriodLabel(nextYm.year, nextYm.month),
      },
      { label: 'Dönem Toplam Hesap', value: formatCurrency(gross) },
      { label: 'Toplam Ödenen', value: formatCurrency(paid) },
      { label: 'Devredecek Bakiye', value: formatCurrency(remaining) },
    ];
  }, [activePeriod, activePeople, appState]);

  const handleSelectNavTab = useCallback((tab: ActiveTab) => {
    setActiveTab(tab);
    if (tab === 'ledger') {
      setLedgerResetKey((k) => k + 1);
    }
  }, []);

  const themeVars = useMemo(
    () =>
      ({
        '--theme-bg': currentTheme.canvasBg,
        '--theme-pattern': currentTheme.canvasPattern,
        '--theme-pattern-size': currentTheme.patternSize,
        '--theme-header-bg': currentTheme.headerBg,
        '--theme-header-pattern': currentTheme.headerPattern,
        '--theme-font-sans': currentTheme.fontFamily,
        '--theme-surface': currentTheme.surfaceHex,
        '--theme-surface-alt': currentTheme.surfaceAltHex,
        '--theme-card-border': currentTheme.cardBorderHex,
        '--theme-accent': currentTheme.accentHex,
        '--theme-accent-soft': currentTheme.accentSoftHex,
        '--theme-accent-border': currentTheme.accentBorderHex,
        '--theme-accent-text': currentTheme.accentTextHex,
        '--theme-logo-ring': currentTheme.logoRing,
      }) as CSSProperties,
    [currentTheme]
  );

  if (!isSessionUnlocked || !appState || !activePeriod) {
    return (
      <LoginGate
        theme={currentTheme}
        onLogin={(mode) => void handleGoogleSignIn(mode)}
        isBusy={isLoggingIn}
        loginMode={loginMode}
        statusText={loginStatusText}
        errorMessage={loginErrorMessage}
        isMobileDevice={isMobileDevice}
      />
    );
  }

  if (sessionEntryMode === 'mobile-whatsapp' && isMobileDevice) {
    return (
      <div style={themeVars}>
        <MobileWhatsAppView
          period={activePeriod}
          people={activePeople}
          currentDateKey={currentDateKey}
          whatsappSentMap={whatsappSentMap}
          lastWhatsAppSentByPerson={appState.lastWhatsAppSentByPerson ?? {}}
          onMarkWhatsAppSent={handleMarkWhatsAppSent}
          onLogout={() => void handleGoogleLogout()}
          driveSyncError={driveSyncError}
          isSyncingDrive={isLoggingIn || isDriveSyncing}
          onSyncFromAlert={handleSyncFromAlert}
          currentTheme={currentTheme}
        />
      </div>
    );
  }

  return (
    <div style={themeVars} className="theme-canvas-surface flex min-h-screen flex-col text-slate-900">
      <div className="pointer-events-none fixed inset-x-0 top-0 z-50 flex flex-col items-center gap-2 px-4 pt-2.5 sm:px-6">
        <AnimatePresence>
          {backupSuccessBanner && (
            <motion.div
              key="backup-success-banner"
              initial={{ opacity: 0, y: -64 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -64 }}
              transition={{ duration: 0.28, ease: [0.16, 1, 0.3, 1] }}
              role="status"
              className="pointer-events-auto w-full max-w-[1440px] rounded-xl border border-emerald-400/80 bg-emerald-600/95 px-5 py-3 text-white shadow-xl backdrop-blur-md"
            >
              <div className="flex items-center justify-between gap-3">
                <div className="flex items-center gap-2.5 text-sm font-bold tracking-wide">
                  <CheckCircle2 className="h-5 w-5 shrink-0 text-white" aria-hidden="true" />
                  <span>{backupSuccessBanner}</span>
                </div>
                <button
                  type="button"
                  onClick={() => setBackupSuccessBanner(null)}
                  aria-label="Bildirimi kapat"
                  className="rounded-md p-1 text-emerald-100 hover:bg-emerald-700 hover:text-white"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>
            </motion.div>
          )}
        </AnimatePresence>

        <AnimatePresence>
          {toastMessage && (
            <motion.div
              key="floating-toast-banner"
              initial={{ opacity: 0, y: -64 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -64 }}
              transition={{ duration: 0.28, ease: [0.16, 1, 0.3, 1] }}
              role="status"
              className="pointer-events-auto w-full max-w-[1440px] rounded-xl border border-emerald-300 bg-white/95 px-5 py-3 text-emerald-950 shadow-xl ring-1 ring-emerald-900/10 backdrop-blur-md"
            >
              <div className="flex items-center justify-between gap-3">
                <div className="flex items-center gap-2.5 text-sm font-semibold">
                  <CheckCircle2 className="h-5 w-5 shrink-0 text-emerald-600" aria-hidden="true" />
                  <span>{toastMessage}</span>
                </div>
                <button
                  type="button"
                  onClick={() => setToastMessage(null)}
                  aria-label="Bildirimi kapat"
                  className="rounded-md p-1 text-emerald-700 hover:bg-emerald-100"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>
            </motion.div>
          )}
        </AnimatePresence>

        <AnimatePresence>
          {driveSyncError && (
            <motion.div
              key="drive-sync-warning"
              initial={{ opacity: 0, y: -64 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -64 }}
              transition={{ duration: 0.25, ease: [0.16, 1, 0.3, 1] }}
              role="alert"
              className="pointer-events-auto animate-alert-flash w-full max-w-[1440px] rounded-xl border border-red-300/80 px-5 py-3 text-white shadow-xl"
            >
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-center gap-2.5 text-sm font-bold">
                  <AlertCircle className="h-5 w-5 shrink-0 text-white" aria-hidden="true" />
                  <span>{driveSyncError}</span>
                </div>

                <div className="flex items-center gap-2 shrink-0">
                  <button
                    type="button"
                    onClick={handleSyncFromAlert}
                    disabled={isLoggingIn || isDriveSyncing}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-white px-4 py-1.5 text-sm font-bold text-red-700 shadow-xs whitespace-nowrap transition-colors hover:bg-red-50 disabled:opacity-70"
                  >
                    <RefreshCw
                      className={`h-4 w-4 ${isLoggingIn || isDriveSyncing ? 'animate-spin' : ''}`}
                      aria-hidden="true"
                    />
                    <span>
                      {isLoggingIn
                        ? 'Aktifleştiriliyor...'
                        : isDriveSyncing
                          ? 'Yedekleniyor...'
                          : needsDriveAuth
                            ? 'Drive’ı Aktifleştir'
                            : 'Eşitle'}
                    </span>
                  </button>

                  <button
                    type="button"
                    onClick={() => setDriveSyncError(null)}
                    aria-label="Uyarıyı kapat"
                    className="rounded-md p-1 text-red-100 hover:bg-red-700/60 hover:text-white"
                  >
                    <X className="h-4 w-4" />
                  </button>
                </div>
              </div>
            </motion.div>
          )}
        </AnimatePresence>
      </div>

      <div className="sticky top-0 z-40">
        <TopBar
          activeTab={activeTab}
          onSelectTab={handleSelectNavTab}
          onManualSave={handleManualSave}
          onExportDailyList={() => void handleExportDailyList()}
          onGoogleLogout={handleGoogleLogout}
          isExportingDailyList={isExportingDailyList}
          justSaved={justSaved}
          currentTheme={currentTheme}
          onSelectTheme={handleSelectTheme}
        />
      </div>

      <WorkspaceToolbar
        periods={appState.periods}
        activePeriod={activePeriod}
        onSelectPeriod={handleSelectPeriod}
        onRequestClosePeriod={() => setPendingModal({ type: 'close-period' })}
        onRequestReopenPeriod={() =>
          setPendingModal({
            type: 'reopen-period',
            periodId: activePeriod.id,
            periodLabel: activePeriod.label,
          })
        }
        onRequestReopenOrStartPeriod={handleStartNewPeriodIfNoneOpen}
        lastSavedAt={appState.lastSavedAt}
        lastDriveSavedAt={lastDriveSavedAt}
      />

      <main className="flex-1">
        {activeTab === 'ledger' && (
          <LedgerWorkspace
            key={`ledger-${ledgerResetKey}`}
            period={activePeriod}
            products={appState.products}
            people={activePeople}
            selectedPersonId={selectedPersonId}
            currentDateKey={currentDateKey}
            onSelectPerson={setSelectedPersonId}
            onSetTodayProductQty={handleSetTodayProductQty}
            onAddCashCharge={handleAddCashCharge}
            onAddCashPayment={handleAddCashPayment}
            onClearTodayPerson={handleClearTodayPerson}
            onRequestReopenPeriod={() =>
              setPendingModal({
                type: 'reopen-period',
                periodId: activePeriod.id,
                periodLabel: activePeriod.label,
              })
            }
            currentTheme={currentTheme}
          />
        )}

        {activeTab === 'accounts' && (
          <AccountsView
            periods={appState.periods}
            period={activePeriod}
            people={activePeople}
            products={appState.products}
            currentDateKey={currentDateKey}
            whatsappSentMap={whatsappSentMap}
            lastWhatsAppSentByPerson={appState.lastWhatsAppSentByPerson ?? {}}
            onUpdatePaidAmount={handleUpdatePaidAmount}
            onTogglePersonClosed={handleTogglePersonClosed}
            onMarkWhatsAppSent={handleMarkWhatsAppSent}
            onRequestReopenPeriod={() =>
              setPendingModal({
                type: 'reopen-period',
                periodId: activePeriod.id,
                periodLabel: activePeriod.label,
              })
            }
            onNotify={showToast}
            currentTheme={currentTheme}
          />
        )}

        {activeTab === 'people' && (
          <PeopleManager
            people={activePeople}
            archivedPeople={archivedPeople}
            onAddPerson={handleAddPerson}
            onUpdatePerson={handleUpdatePerson}
            onRequestRemovePerson={(person) =>
              setPendingModal({ type: 'remove-person', person })
            }
            onReactivatePerson={handleReactivatePerson}
            currentTheme={currentTheme}
          />
        )}

        {activeTab === 'products' && (
          <ProductsManager
            products={appState.products}
            onAddProduct={handleAddProduct}
            onUpdateProduct={handleUpdateProduct}
            onRequestRemoveProduct={(product) =>
              setPendingModal({ type: 'remove-product', product })
            }
            currentTheme={currentTheme}
          />
        )}

        {activeTab === 'history' && (
          <HistoryView
            periods={appState.periods}
            period={activePeriod}
            people={activePeople}
            archivedPeople={archivedPeople}
            products={appState.products}
            onSelectPeriod={handleSelectPeriod}
            onRequestReopenPeriod={() =>
              setPendingModal({
                type: 'reopen-period',
                periodId: activePeriod.id,
                periodLabel: activePeriod.label,
              })
            }
            onSaveDayHistoryLogs={handleSaveDayHistoryLogs}
            onReactivatePerson={handleReactivatePerson}
            currentTheme={currentTheme}
          />
        )}

        <BottomBackupAndDriveBar
          onExportExcel={() =>
            exportPeriodToExcel(activePeriod, activePeople, appState.products)
          }
          onDownloadBackup={() => downloadJsonBackup(appState)}
          onImportBackup={handleImportBackup}
          needsDriveAuth={needsDriveAuth}
          isLoggingIn={isLoggingIn}
          driveUserEmail={driveUser?.email ?? null}
          driveAutoSyncEnabled={driveAutoSyncEnabled}
          isDriveSyncing={isDriveSyncing}
          onGoogleSignIn={handleGoogleSignIn}
          onToggleDriveAutoSync={handleToggleDriveAutoSync}
          onRequestDriveManualSave={() => setPendingModal({ type: 'drive-manual-save' })}
          onRequestDriveNewSnapshot={() => setPendingModal({ type: 'drive-new-snapshot' })}
          onOpenDriveLoadModal={handleOpenDriveLoadModal}
          authorizedEmailsCount={getAuthorizedEmails(appState).length}
          onOpenAuthorizedEmails={() => setAuthEmailsModalOpen(true)}
        />
      </main>

      <footer className="theme-footer-surface mt-10 border-t-2 text-white">
        <div className="mx-auto flex max-w-[1440px] flex-wrap items-center justify-between gap-4 px-6 py-5">
          <div className="flex items-center gap-3">
            <div
              className="flex h-9 w-9 shrink-0 items-center justify-center overflow-hidden rounded-lg border"
              style={{
                backgroundColor: currentTheme.logoBg,
                borderColor: currentTheme.logoRing,
              }}
            >
              <img
                src={APP_LOGO_PATH}
                alt="Esnaf Defteri"
                style={{ filter: currentTheme.logoFilter }}
                className="h-full w-full object-cover"
              />
            </div>
            <div>
              <p className="text-sm font-bold text-white">Esnaf Defteri</p>
              <p className="text-xs text-white/75">
                Günlük Ürün Takibi ve Cari Hesap Yönetimi
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-3 text-xs text-white/80">
            <span>Aktif Dönem: {activePeriod.label}</span>
            <span aria-hidden="true">·</span>
            <span className="font-mono tabular-nums">{activePeople.length} kişi</span>
            <span aria-hidden="true">·</span>
            <span className="font-mono tabular-nums">{appState.products.length} ürün</span>
            <span aria-hidden="true">·</span>
            <a
              href="./privacy.html"
              target="_blank"
              rel="noopener noreferrer"
              className="underline decoration-white/40 underline-offset-2 hover:text-white"
            >
              Gizlilik Politikası
            </a>
            <span aria-hidden="true">·</span>
            <a
              href="./terms.html"
              target="_blank"
              rel="noopener noreferrer"
              className="underline decoration-white/40 underline-offset-2 hover:text-white"
            >
              Hizmet Şartları
            </a>
          </div>
        </div>
      </footer>

      <ConfirmModal
        isOpen={pendingModal?.type === 'close-period'}
        title="Dönemi Kilitle ve Sıradakini Aç"
        description="Bu işlem mevcut döneme ait tüm kişi hesaplarını kilitleyip salt okunur hale getirecek, kalan bakiyeleri bir sonraki döneme devredecek ve sıradaki dönemin kilidini açacaktır."
        details={closePeriodDetails}
        confirmLabel="Dönemi Kilitle ve Sıradakini Aç"
        tone="warning"
        onConfirm={handleConfirmClosePeriod}
        onCancel={() => setPendingModal(null)}
      />

      <ConfirmModal
        isOpen={pendingModal?.type === 'reopen-period'}
        title="Eski Dönemi Aç"
        description={
          pendingModal?.type === 'reopen-period'
            ? `"${pendingModal.periodLabel}" dönemi yeniden veri girişine ve düzenlemeye açılacak; bu dönem tekrar kilitlenene kadar diğer tüm dönemler kilitlenecektir. Düzenlemeyi bitirip dönemi kilitlediğinizde sıradaki dönemin kilidi otomatik açılır.`
            : ''
        }
        details={
          pendingModal?.type === 'reopen-period'
            ? [
                { label: 'Açılacak Dönem', value: pendingModal.periodLabel },
                { label: 'Kural', value: 'Kilitlenene kadar diğer dönemler kilitlenir' },
              ]
            : undefined
        }
        confirmLabel="Dönemi Aç"
        tone="primary"
        onConfirm={() => {
          if (pendingModal?.type === 'reopen-period') {
            handleConfirmReopenPeriod(pendingModal.periodId);
          }
        }}
        onCancel={() => setPendingModal(null)}
      />

      <ConfirmModal
        isOpen={pendingModal?.type === 'remove-person'}
        title="Kişiyi Arşive Taşı"
        description={
          pendingModal?.type === 'remove-person'
            ? `"${pendingModal.person.name}" adlı kişi aktif listeden çıkarılıp İşlem Geçmişi altındaki Arşiv Kişileri bölümüne taşınacaktır. Geçmiş kayıtları salt okunur olarak saklanır ve istediğiniz zaman tekrar aktifleştirebilirsiniz.`
            : ''
        }
        confirmLabel="Arşive Taşı"
        tone="warning"
        onConfirm={() => {
          if (pendingModal?.type === 'remove-person') {
            handleConfirmRemovePerson(pendingModal.person);
          }
        }}
        onCancel={() => setPendingModal(null)}
      />

      <ConfirmModal
        isOpen={pendingModal?.type === 'remove-product'}
        title="Ürünü Ana Menüden Çıkar"
        description={
          pendingModal?.type === 'remove-product'
            ? `"${pendingModal.product.name}" ürünü ana listeden çıkarılacak ve bundan sonraki yeni veri girişlerinde görünmeyecektir. Bu andan önceki kayıtlardaki adet, fiyat ve hesap tutarları kesinlikle değiştirilmeden korunacaktır.`
            : ''
        }
        confirmLabel="Ürünü Çıkar"
        tone="danger"
        onConfirm={() => {
          if (pendingModal?.type === 'remove-product') {
            handleConfirmRemoveProduct(pendingModal.product);
          }
        }}
        onCancel={() => setPendingModal(null)}
      />

      <ConfirmModal
        isOpen={pendingModal?.type === 'drive-enable-autosync'}
        title="Google Drive Otomatik Yedekleme Onayı"
        description={`Her 3 saniyede bir veri değişikliği kontrol edilecek; veri girişi tamamlandıktan 10 saniye sonra verileriniz Google Drive hesabınızdaki "${PRIMARY_DRIVE_FILE_NAME}" dosyasına otomatik olarak yedeklenecektir. Onaylıyor musunuz?`}
        details={[
          { label: 'Hedef Dosya', value: PRIMARY_DRIVE_FILE_NAME },
          { label: 'Kontrol / Bekleme', value: '3 sn kontrol · 10 sn işlem sonrası kayıt' },
          { label: 'Hesap', value: driveUser?.email ?? 'Google Drive' },
        ]}
        confirmLabel="Onayla ve Otomatik Yedeklemeyi Başlat"
        tone="primary"
        onConfirm={() => void handleConfirmEnableDriveAutoSync()}
        onCancel={() => setPendingModal(null)}
      />

      <ConfirmModal
        isOpen={pendingModal?.type === 'drive-manual-save'}
        title="Google Drive Dosyasını Güncelle"
        description={`Mevcut tüm verileriniz Google Drive’daki "${PRIMARY_DRIVE_FILE_NAME}" dosyasının üzerine yazılarak güncellenecektir. Devam etmek istiyor musunuz?`}
        details={[
          { label: 'Hedef Dosya', value: PRIMARY_DRIVE_FILE_NAME },
          { label: 'Kişi Sayısı', value: `${appState.people.length} kişi` },
          { label: 'Aktif Dönem', value: activePeriod.label },
        ]}
        confirmLabel="Onayla ve Drive’a Kaydet"
        tone="primary"
        onConfirm={() => void handleConfirmManualDriveSave()}
        onCancel={() => setPendingModal(null)}
      />

      <ConfirmModal
        isOpen={pendingModal?.type === 'drive-new-snapshot'}
        title="Google Drive’da Yeni Kayıt Dosyası Oluştur"
        description="Mevcut durumun ayrı bir yedeği olarak Google Drive hesabınızda tarih ve saat damgalı yeni bir JSON kayıt dosyası oluşturulacaktır."
        details={[
          { label: 'İşlem', value: 'Yeni dosya oluşturma' },
          { label: 'Aktif Dönem', value: activePeriod.label },
        ]}
        confirmLabel="Onayla ve Oluştur"
        tone="primary"
        onConfirm={() => void handleConfirmCreateDriveSnapshot()}
        onCancel={() => setPendingModal(null)}
      />

      <DriveLoadModal
        isOpen={driveLoadOpen}
        files={driveFiles}
        isLoading={driveFilesLoading}
        error={driveFilesError}
        onRefresh={() => void fetchDriveFilesList()}
        onConfirmLoadFile={(file) => void handleConfirmLoadDriveFile(file)}
        onClose={() => setDriveLoadOpen(false)}
      />

      <AuthorizedEmailsModal
        isOpen={authEmailsModalOpen}
        emails={getAuthorizedEmails(appState)}
        currentUserEmail={driveUser?.email ?? null}
        onAddEmail={handleAddAuthorizedEmail}
        onRemoveEmail={handleRemoveAuthorizedEmail}
        onClose={() => setAuthEmailsModalOpen(false)}
      />
    </div>
  );
}
