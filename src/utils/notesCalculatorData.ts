export type NoteCategory =
  | 'Umum'
  | 'Belanja'
  | 'Keuangan'
  | 'Resep / HPP'
  | 'Operasional'
  | 'Ide';

export type NoteColor = 'white' | 'amber' | 'emerald' | 'sky' | 'rose' | 'violet';

export type CalcOperator = '+' | '-' | '×' | '÷';

export interface NoteCalcItem {
  id: string;
  label: string;
  operator?: CalcOperator;
  amount?: number;
  expression: string;
  result: number;
}

export interface NoteItem {
  id: string;
  title: string;
  content: string;
  category: NoteCategory;
  color: NoteColor;
  isPinned: boolean;
  calcItems?: NoteCalcItem[];
  createdAt: string;
  updatedAt: string;
}

export interface NotesCalculatorStoreState {
  notes: NoteItem[];
  updatedAt: number;
}

export const NOTES_CALCULATOR_STORAGE_KEY = 'aruskas_notes_calculator_v1';

export const NOTE_CATEGORIES: NoteCategory[] = [
  'Umum',
  'Belanja',
  'Keuangan',
  'Resep / HPP',
  'Operasional',
  'Ide',
];

export const NOTE_COLOR_STYLES: Record<
  NoteColor,
  { label: string; cardBg: string; border: string; dot: string; activeRing: string }
> = {
  white: {
    label: 'Putih',
    cardBg: 'bg-white',
    border: 'border-slate-200',
    dot: 'bg-white border border-slate-300',
    activeRing: 'ring-slate-400',
  },
  amber: {
    label: 'Kuning',
    cardBg: 'bg-amber-50/70',
    border: 'border-amber-200',
    dot: 'bg-amber-400',
    activeRing: 'ring-amber-500',
  },
  emerald: {
    label: 'Hijau',
    cardBg: 'bg-emerald-50/70',
    border: 'border-emerald-200',
    dot: 'bg-emerald-400',
    activeRing: 'ring-emerald-500',
  },
  sky: {
    label: 'Biru',
    cardBg: 'bg-sky-50/70',
    border: 'border-sky-200',
    dot: 'bg-sky-400',
    activeRing: 'ring-sky-500',
  },
  rose: {
    label: 'Merah Muda',
    cardBg: 'bg-rose-50/70',
    border: 'border-rose-200',
    dot: 'bg-rose-400',
    activeRing: 'ring-rose-500',
  },
  violet: {
    label: 'Ungu',
    cardBg: 'bg-violet-50/70',
    border: 'border-violet-200',
    dot: 'bg-violet-400',
    activeRing: 'ring-violet-500',
  },
};

export const NOTE_CATEGORY_BADGES: Record<NoteCategory, string> = {
  Umum: 'bg-slate-100 text-slate-700 border-slate-200',
  Belanja: 'bg-emerald-100 text-emerald-800 border-emerald-200',
  Keuangan: 'bg-amber-100 text-amber-900 border-amber-200',
  'Resep / HPP': 'bg-sky-100 text-sky-800 border-sky-200',
  Operasional: 'bg-indigo-100 text-indigo-800 border-indigo-200',
  Ide: 'bg-violet-100 text-violet-800 border-violet-200',
};

/**
 * Safe arithmetic expression evaluator (no eval / Function).
 * Supports +, -, *, /, ×, ÷, %, parentheses (), and decimals.
 */
export function evaluateMathExpression(rawInput: string): { valid: boolean; value: number; error?: string } {
  if (!rawInput || !rawInput.trim()) {
    return { valid: false, value: 0, error: 'Ekspresi kosong' };
  }

  // Normalize symbols: × -> *, ÷ -> /, comma decimal -> dot, remove spaces & Rp
  let expr = rawInput
    .replace(/Rp\.?/gi, '')
    .replace(/[×xX]/g, '*')
    .replace(/÷/g, '/')
    .replace(/,/g, '.')
    .replace(/\s+/g, '');

  // Handle percentage shorthand: e.g. 100000+11% -> 100000*(1+11/100), 100000-10% -> 100000*(1-10/100), 50% -> (50/100)
  expr = expr.replace(/(\d+(?:\.\d+)?)([+-])(\d+(?:\.\d+)?)%/g, '($1$2($1*$3/100))');
  expr = expr.replace(/(\d+(?:\.\d+)?)%/g, '($1/100)');

  if (!/^[0-9+\-*/().]+$/.test(expr)) {
    return { valid: false, value: 0, error: 'Karakter tidak valid' };
  }

  let pos = 0;

  const peek = () => expr[pos];
  const consume = () => expr[pos++];

  const parseExpression = (): number => {
    let left = parseTerm();
    while (peek() === '+' || peek() === '-') {
      const op = consume();
      const right = parseTerm();
      left = op === '+' ? left + right : left - right;
    }
    return left;
  };

  const parseTerm = (): number => {
    let left = parseFactor();
    while (peek() === '*' || peek() === '/') {
      const op = consume();
      const right = parseFactor();
      if (op === '/') {
        if (right === 0) throw new Error('Tidak bisa dibagi 0');
        left = left / right;
      } else {
        left = left * right;
      }
    }
    return left;
  };

  const parseFactor = (): number => {
    if (peek() === '+') {
      consume();
      return parseFactor();
    }
    if (peek() === '-') {
      consume();
      return -parseFactor();
    }
    if (peek() === '(') {
      consume();
      const val = parseExpression();
      if (peek() !== ')') throw new Error('Kurung tidak tertutup');
      consume();
      return val;
    }
    return parseNumber();
  };

  const parseNumber = (): number => {
    const start = pos;
    let hasDot = false;
    while (pos < expr.length) {
      const ch = expr[pos];
      if (ch >= '0' && ch <= '9') {
        pos++;
      } else if (ch === '.' && !hasDot) {
        hasDot = true;
        pos++;
      } else {
        break;
      }
    }
    if (start === pos) throw new Error('Angka tidak valid');
    const num = Number(expr.slice(start, pos));
    if (!Number.isFinite(num)) throw new Error('Angka terlalu besar');
    return num;
  };

  try {
    const result = parseExpression();
    if (pos !== expr.length) {
      return { valid: false, value: 0, error: 'Format hitungan tidak lengkap' };
    }
    if (!Number.isFinite(result)) {
      return { valid: false, value: 0, error: 'Hasil tidak valid' };
    }
    // Round floating point noise to max 4 decimal places
    const rounded = Math.round(result * 10000) / 10000;
    return { valid: true, value: rounded };
  } catch (e: any) {
    return { valid: false, value: 0, error: e?.message || 'Error hitung' };
  }
}

export function formatCalcNumber(num: number): string {
  if (!Number.isFinite(num)) return '0';
  return new Intl.NumberFormat('id-ID', {
    maximumFractionDigits: 4,
  }).format(num);
}

export function getNoteCalcTotal(note: NoteItem): number {
  if (!Array.isArray(note.calcItems) || note.calcItems.length === 0) return 0;
  // If items have explicit vertical-tape operators, compute sequentially top-to-bottom
  const hasTapeOps = note.calcItems.some((it) => it.operator !== undefined);
  if (hasTapeOps) {
    return computeVerticalTapeTotal(note.calcItems);
  }
  return note.calcItems.reduce((sum, item) => sum + (Number(item.result) || 0), 0);
}

/**
 * Computes sequential top-to-bottom total like CalcTape / Scratchpad adding machine.
 */
export function computeVerticalTapeTotal(items: NoteCalcItem[]): number {
  let total = 0;
  items.forEach((item, idx) => {
    const op: CalcOperator = item.operator || (item.result < 0 ? '-' : '+');
    const val = item.amount !== undefined ? Math.abs(Number(item.amount) || 0) : Math.abs(Number(item.result) || 0);
    if (idx === 0) {
      total = op === '-' ? -val : val;
    } else if (op === '+') {
      total += val;
    } else if (op === '-') {
      total -= val;
    } else if (op === '×') {
      total *= val;
    } else if (op === '÷') {
      total = val !== 0 ? total / val : total;
    }
  });
  return Math.round(total * 10000) / 10000;
}

/**
 * Parses Indonesian-friendly number input (e.g. "1.479" -> 1479, "12,5" -> 12.5).
 */
export function parseTapeNumber(raw: string): number {
  const cleaned = raw.replace(/Rp\.?/gi, '').replace(/\s+/g, '').trim();
  if (!cleaned) return NaN;
  // If string has dots in thousand-group pattern (e.g. 1.479 or 1.250.000), strip dots
  let normalized = cleaned;
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(normalized)) {
    normalized = normalized.replace(/\./g, '').replace(',', '.');
  } else if (normalized.includes(',') && !normalized.includes('.')) {
    normalized = normalized.replace(',', '.');
  } else {
    normalized = normalized.replace(/,/g, '');
  }
  return Number(normalized);
}
