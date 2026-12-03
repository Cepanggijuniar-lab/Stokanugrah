import { MasterItem, formatQty, roundQty } from '../types/inventory';

const UNIT_ALIASES: Record<string, string> = {
  porsi: 'porsi',
  prs: 'porsi',
  portion: 'porsi',
  pcs: 'pcs',
  pc: 'pcs',
  buah: 'pcs',
  pack: 'pack',
  pak: 'pack',
  pck: 'pack',
  bungkus: 'pack',
  bks: 'pack',
  kg: 'kg',
  kilo: 'kg',
  kilogram: 'kg',
  gr: 'gram',
  g: 'gram',
  gram: 'gram',
  grm: 'gram',
  l: 'liter',
  ltr: 'liter',
  liter: 'liter',
  ml: 'ml',
  btl: 'btl',
  botol: 'btl',
  can: 'can',
  kaleng: 'can',
  klg: 'can',
  dus: 'dus',
  karton: 'karton',
  ctn: 'karton',
  carton: 'karton',
  box: 'dus',
  derigen: 'derigen',
  dirigen: 'derigen',
  jerigen: 'derigen',
  drg: 'derigen',
  loaf: 'loaf',
};

const ABBREV_MAP: Record<string, string> = {
  aym: 'ayam',
  kmp: 'kampung',
  kmpng: 'kampung',
  kmpung: 'kampung',
  chkn: 'chicken',
  chk: 'chicken',
  chc: 'chicken',
  brs: 'beras',
  lbr: 'lebar',
  grg: 'goreng',
  tp: 'tepung',
  tpg: 'tepung',
  tpng: 'tepung',
  plstk: 'plastik',
  plst: 'plastik',
  smbl: 'sambel',
  sambal: 'sambel',
  saus: 'saos',
  kwetiau: 'kwetiaw',
  btl: 'botol',
  krp: 'kerupuk',
  krpk: 'kerupuk',
  udg: 'udang',
  bwg: 'bawang',
};

export function normalizeText(str: string): string {
  return str
    .toLowerCase()
    .replace(/[_/\\|(),:;]+/g, ' ')
    .replace(/[^\w\s.\-x]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function expandToken(token: string): string {
  return ABBREV_MAP[token] || token;
}

function tokenize(str: string): string[] {
  const norm = normalizeText(str);
  if (!norm) return [];
  return norm.split(' ').map(expandToken).filter(Boolean);
}

function levenshtein(a: string, b: string): number {
  const m = a.length;
  const n = b.length;
  if (m === 0) return n;
  if (n === 0) return m;
  const dp: number[] = Array.from({ length: n + 1 }, (_, j) => j);
  for (let i = 1; i <= m; i++) {
    let prev = dp[0];
    dp[0] = i;
    for (let j = 1; j <= n; j++) {
      const temp = dp[j];
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      dp[j] = Math.min(dp[j] + 1, dp[j - 1] + 1, prev + cost);
      prev = temp;
    }
  }
  return dp[n];
}

function levRatio(a: string, b: string): number {
  if (!a && !b) return 1;
  if (!a || !b) return 0;
  if (a === b) return 1;
  const dist = levenshtein(a, b);
  return Math.max(0, 1 - dist / Math.max(a.length, b.length));
}

function diceBigram(a: string, b: string): number {
  if (!a || !b) return 0;
  if (a === b) return 1;
  if (a.length < 2 || b.length < 2) return a === b ? 1 : 0;

  const bigramsA = new Map<string, number>();
  for (let i = 0; i < a.length - 1; i++) {
    const bg = a.slice(i, i + 2);
    bigramsA.set(bg, (bigramsA.get(bg) || 0) + 1);
  }
  let matches = 0;
  for (let i = 0; i < b.length - 1; i++) {
    const bg = b.slice(i, i + 2);
    const count = bigramsA.get(bg) || 0;
    if (count > 0) {
      matches += 1;
      bigramsA.set(bg, count - 1);
    }
  }
  return (2 * matches) / (a.length - 1 + (b.length - 1));
}

function isSubsequenceAbbrev(shortStr: string, longStr: string): boolean {
  if (shortStr.length < 2 || shortStr.length >= longStr.length) return false;
  if (shortStr[0] !== longStr[0]) return false;
  let i = 0;
  for (let j = 0; j < longStr.length && i < shortStr.length; j++) {
    if (shortStr[i] === longStr[j]) i++;
  }
  return i === shortStr.length;
}

function tokenSimilarity(a: string, b: string): number {
  if (a === b) return 1;
  const hasDigitA = /\d/.test(a);
  const hasDigitB = /\d/.test(b);
  if ((hasDigitA || hasDigitB) && a !== b) {
    // Dimension/number mismatch (e.g. 12x25 vs 10x20 or 15x30) must stay low
    return levRatio(a, b) * 0.4;
  }
  const base = Math.max(levRatio(a, b), diceBigram(a, b));
  if (isSubsequenceAbbrev(a, b) || isSubsequenceAbbrev(b, a)) {
    const ratio = Math.min(a.length, b.length) / Math.max(a.length, b.length);
    return Math.max(base, 0.72 + ratio * 0.22);
  }
  return base;
}

/**
 * Returns 0..100 similarity score between OCR/pasted name and a Master Stok item name.
 * Designed so >= 70 means high/medium-safe match (auto-sync), while truly different
 * variants (e.g. "kecap inggris" vs "Kecap manis", "ayam negeri" vs "Ayam kampung",
 * "plastik 15x30" vs "Plastik 12x25") score < 70%.
 */
export function computeNameSimilarity(query: string, target: string): number {
  const qTokens = tokenize(query);
  const tTokens = tokenize(target);
  if (qTokens.length === 0 || tTokens.length === 0) return 0;

  const qNorm = qTokens.join(' ');
  const tNorm = tTokens.join(' ');
  if (qNorm === tNorm) return 100;

  const qCompact = qTokens.join('');
  const tCompact = tTokens.join('');
  if (qCompact === tCompact) return 100;

  const stringScore = 0.5 * levRatio(qNorm, tNorm) + 0.5 * diceBigram(qNorm, tNorm);
  const compactScore = 0.5 * levRatio(qCompact, tCompact) + 0.5 * diceBigram(qCompact, tCompact);

  const qBest = qTokens.map((qt) => Math.max(...tTokens.map((tt) => tokenSimilarity(qt, tt))));
  const tBest = tTokens.map((tt) => Math.max(...qTokens.map((qt) => tokenSimilarity(tt, qt))));

  const avgQ = qBest.reduce((s, v) => s + v, 0) / qBest.length;
  const avgT = tBest.reduce((s, v) => s + v, 0) / tBest.length;
  const minQ = Math.min(...qBest);

  let combined =
    0.35 * Math.max(stringScore, compactScore) +
    0.35 * avgQ +
    0.20 * avgT +
    0.10 * minQ;

  // Guard against false positives when a distinguishing word or dimension differs
  const qDigitTokens = qTokens.filter((t) => /\d/.test(t));
  const tDigitTokens = tTokens.filter((t) => /\d/.test(t));
  if (qDigitTokens.length > 0 || tDigitTokens.length > 0) {
    const qDimKey = qDigitTokens.join(',');
    const tDimKey = tDigitTokens.join(',');
    if (qDimKey !== tDimKey) {
      combined = Math.min(combined, 0.58);
    }
  }

  if (minQ < 0.48 && Math.max(stringScore, compactScore) < 0.8) {
    combined = Math.min(combined, 0.64);
  }

  // Guard against extra/missing words in multi-word items (e.g., "Chicken salted" vs "Chicken salted egg")
  if (qTokens.length !== tTokens.length && compactScore < 0.85) {
    const minT = Math.min(...tBest);
    if (minT < 0.45) {
      combined = Math.min(combined, Math.max(stringScore, compactScore, 0.65));
    }
  }

  return Math.max(0, Math.min(100, Math.round(combined * 100)));
}

export interface MasterMatchResult {
  bestItem: MasterItem | null;
  similarity: number;
  topAlternatives: Array<{
    id: string;
    namaBarang: string;
    similarity: number;
  }>;
}

export function findBestMasterMatch(
  rawItemName: string,
  items: MasterItem[],
  candidateMasterId?: string
): MasterMatchResult {
  if (items.length === 0) {
    return { bestItem: null, similarity: 0, topAlternatives: [] };
  }

  const scored = items
    .map((item) => {
      let sim = computeNameSimilarity(rawItemName, item.namaBarang);
      // Small tie-break bonus if AI candidate matches and name similarity is already close
      if (candidateMasterId && item.id === candidateMasterId && sim >= 66) {
        sim = Math.min(100, sim + 4);
      }
      return { item, similarity: sim };
    })
    .sort((a, b) => b.similarity - a.similarity);

  const best = scored[0];
  return {
    bestItem: best ? best.item : null,
    similarity: best ? best.similarity : 0,
    topAlternatives: scored.slice(0, 3).map((s) => ({
      id: s.item.id,
      namaBarang: s.item.namaBarang,
      similarity: s.similarity,
    })),
  };
}

export function normalizeUnitName(unit?: string): string {
  const clean = (unit || '').toLowerCase().replace(/[^a-z]/g, '');
  return UNIT_ALIASES[clean] || clean;
}

function isPackLikeUnit(unit?: string): boolean {
  const norm = normalizeUnitName(unit);
  return norm === 'pack' || norm === 'dus' || norm === 'karton';
}

function convertToMasterUnit(
  value: number,
  inputUnit: string | undefined,
  masterUnit: string
): { converted: number; didConvert: boolean } {
  if (!inputUnit || value <= 0) return { converted: value, didConvert: false };
  const inNorm = normalizeUnitName(inputUnit);
  const mNorm = normalizeUnitName(masterUnit);

  if (!inNorm || inNorm === mNorm) {
    return { converted: value, didConvert: false };
  }
  if (inNorm === 'gram' && mNorm === 'kg') {
    return { converted: roundQty(value / 1000), didConvert: true };
  }
  if (inNorm === 'kg' && mNorm === 'gram') {
    return { converted: roundQty(value * 1000), didConvert: true };
  }
  if (inNorm === 'ml' && mNorm === 'liter') {
    return { converted: roundQty(value / 1000), didConvert: true };
  }
  if (inNorm === 'liter' && mNorm === 'ml') {
    return { converted: roundQty(value * 1000), didConvert: true };
  }
  return { converted: value, didConvert: false };
}

export interface NormalizedPackResult {
  fullPacks: number;
  partialPackCount: number;
  partialContent: number;
  totalPackDelta: number;
  totalGramasiDelta: number;
  isPackMismatch: boolean;
  isUnitConverted: boolean;
  autoNote: string;
}

/**
 * Smart pack & gramasi/porsi normalization across all Master Stok items:
 * 1) Only total porsi/berat given (e.g. Soy cold 20 porsi @ 10/pack -> 2 pack utuh; 25 porsi -> 2 pack + 1 eceran isi 5).
 * 2) Pack count + mismatched total porsi/berat given (e.g. 5 pack tapi 48 porsi @ 10/pack -> 4 pack utuh (40) + 1 pack kurang isi 8 + keterangan selisih).
 * 3) Only pack count given -> pack utuh standar.
 */
export function normalizeQuantityForMasterItem(params: {
  item: Pick<MasterItem, 'isiPerSat' | 'satHitung' | 'namaBarang'>;
  packCount?: number;
  totalContent?: number;
  inputUnit?: string;
}): NormalizedPackResult {
  const { item } = params;
  const isi = item.isiPerSat > 0 ? item.isiPerSat : 1;
  const rawPack = Math.max(0, Number(params.packCount) || 0);
  const rawContent = Math.max(0, Number(params.totalContent) || 0);
  const { converted, didConvert } = convertToMasterUnit(rawContent, params.inputUnit, item.satHitung);

  // If user wrote e.g. "5 pack" and master's satHitung is itself "pack" and isi=1, treat cleanly as full packs
  if (rawPack > 0 && converted <= 0) {
    const totalGram = roundQty(rawPack * isi);
    return {
      fullPacks: roundQty(rawPack),
      partialPackCount: 0,
      partialContent: 0,
      totalPackDelta: roundQty(rawPack),
      totalGramasiDelta: totalGram,
      isPackMismatch: false,
      isUnitConverted: false,
      autoNote: `${formatQty(rawPack)} pack utuh (${formatQty(totalGram)} ${item.satHitung})`,
    };
  }

  // Case 1: Only total porsi/berat given (e.g. "soy cold 20 porsi" when standard is 10 porsi/pack)
  if (rawPack <= 0 && converted > 0) {
    if (isPackLikeUnit(params.inputUnit) && normalizeUnitName(item.satHitung) !== 'pack') {
      // Edge case safety if caller accidentally put pack count inside totalContent
      const totalGram = roundQty(converted * isi);
      return {
        fullPacks: roundQty(converted),
        partialPackCount: 0,
        partialContent: 0,
        totalPackDelta: roundQty(converted),
        totalGramasiDelta: totalGram,
        isPackMismatch: false,
        isUnitConverted: didConvert,
        autoNote: `${formatQty(converted)} pack utuh (${formatQty(totalGram)} ${item.satHitung})`,
      };
    }

    const exactPacks = converted / isi;
    const fullPacks = Math.floor(exactPacks + 1e-9);
    const remainder = roundQty(converted - fullPacks * isi);

    if (remainder <= 0.0001) {
      return {
        fullPacks,
        partialPackCount: 0,
        partialContent: 0,
        totalPackDelta: fullPacks,
        totalGramasiDelta: roundQty(fullPacks * isi),
        isPackMismatch: false,
        isUnitConverted: true,
        autoNote: `Input ${formatQty(rawContent)} ${params.inputUnit || item.satHitung} → otomatis ${formatQty(fullPacks)} pack utuh (${formatQty(roundQty(fullPacks * isi))} ${item.satHitung})`,
      };
    }

    const totalPackDelta = roundQty(fullPacks + remainder / isi);
    return {
      fullPacks,
      partialPackCount: 1,
      partialContent: remainder,
      totalPackDelta,
      totalGramasiDelta: roundQty(converted),
      isPackMismatch: false,
      isUnitConverted: true,
      autoNote: `Input ${formatQty(rawContent)} ${params.inputUnit || item.satHitung} → otomatis ${formatQty(fullPacks)} pack utuh + 1 pack eceran isi ${formatQty(remainder)} ${item.satHitung}`,
    };
  }

  // Case 2: Both packCount AND totalContent given -> check if exact or mismatch!
  if (rawPack > 0 && converted > 0) {
    const expectedTotal = roundQty(rawPack * isi);
    const diff = roundQty(converted - expectedTotal);

    if (Math.abs(diff) <= 0.0001) {
      return {
        fullPacks: roundQty(rawPack),
        partialPackCount: 0,
        partialContent: 0,
        totalPackDelta: roundQty(rawPack),
        totalGramasiDelta: expectedTotal,
        isPackMismatch: false,
        isUnitConverted: didConvert,
        autoNote: `${formatQty(rawPack)} pack utuh (${formatQty(expectedTotal)} ${item.satHitung})`,
      };
    }

    if (diff < 0) {
      // Short pack! e.g. 5 pack tapi hanya 48 porsi (isi 10) -> 4 pack utuh (40) + 1 pack kurang isi 8
      const maxFull = rawPack > 1 ? Math.floor(rawPack - 1e-9) : 0;
      const fullPacks = Math.max(0, Math.min(maxFull, Math.floor(converted / isi + 1e-9)));
      const partialPackCount = Math.max(1, roundQty(rawPack - fullPacks));
      const partialContent = Math.max(0, roundQty(converted - fullPacks * isi));
      const totalPackDelta = roundQty(converted / isi);

      return {
        fullPacks,
        partialPackCount,
        partialContent,
        totalPackDelta,
        totalGramasiDelta: roundQty(converted),
        isPackMismatch: true,
        isUnitConverted: didConvert,
        autoNote: `Selisih isi: ${formatQty(rawPack)} pack diterima ${formatQty(converted)} ${item.satHitung} (standar ${formatQty(expectedTotal)} ${item.satHitung}) → ${formatQty(fullPacks)} pack utuh (${formatQty(roundQty(fullPacks * isi))} ${item.satHitung}) + ${formatQty(partialPackCount)} pack kurang isi ${formatQty(partialContent)} ${item.satHitung} (kurang ${formatQty(Math.abs(diff))} ${item.satHitung})`,
      };
    }

    // Surplus pack! e.g. 5 pack total 53 porsi -> 5 pack utuh (50) + lebih 3 porsi
    const totalPackDelta = roundQty(converted / isi);
    return {
      fullPacks: roundQty(rawPack),
      partialPackCount: 1,
      partialContent: roundQty(diff),
      totalPackDelta,
      totalGramasiDelta: roundQty(converted),
      isPackMismatch: true,
      isUnitConverted: didConvert,
      autoNote: `Kelebihan isi: ${formatQty(rawPack)} pack total ${formatQty(converted)} ${item.satHitung} (standar ${formatQty(expectedTotal)} ${item.satHitung}) → ${formatQty(rawPack)} pack utuh + lebih ${formatQty(diff)} ${item.satHitung}`,
    };
  }

  return {
    fullPacks: 0,
    partialPackCount: 0,
    partialContent: 0,
    totalPackDelta: 0,
    totalGramasiDelta: 0,
    isPackMismatch: false,
    isUnitConverted: false,
    autoNote: '',
  };
}

export interface ParsedRawLine {
  detectedText: string;
  rawItemName: string;
  rawPackCount: number;
  rawTotalContent: number;
  rawUnit: string;
  keterangan: string;
}

/**
 * Deterministic fallback parser for pasted WhatsApp/memo text lines such as:
 * - "soy cold 20 porsi"
 * - "soy cold 5 pack 48 porsi"
 * - "1. Ayam kampung 5 pack (48 porsi) - agak kurang"
 * - "- Kwetiaw brs: 10 kg"
 */
export function parseTextLinesDeterministic(rawText: string): ParsedRawLine[] {
  const lines = rawText
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  const results: ParsedRawLine[] = [];

  for (const line of lines) {
    // Strip leading numbering/bullets like "1. ", "- ", "* ", "• "
    const cleaned = line.replace(/^(\d+[.)]\s*|[-*•]\s*)/, '').trim();
    if (!cleaned) continue;

    // Extract optional trailing note after " - " or " — " or "//"
    let mainPart = cleaned;
    let extraNote = '';
    const noteMatch = cleaned.match(/^(.+?)\s+(?:-|—|\/\/)\s+(.+)$/);
    if (noteMatch && /\d/.test(noteMatch[1])) {
      mainPart = noteMatch[1].trim();
      extraNote = noteMatch[2].trim();
    }

    // Find all number + unit occurrences (e.g. "5 pack", "48 porsi", "10.5 kg")
    const qtyRegex =
      /(\d+(?:[.,]\d+)?)\s*(pack|pak|pck|bungkus|bks|dus|karton|ctn|carton|box|porsi|prs|kg|kilo|kilogram|gram|grm|gr|g|liter|ltr|l|ml|pcs|pc|buah|btl|botol|can|kaleng|klg|derigen|dirigen|jerigen|drg|loaf)?\b/gi;

    const matches = Array.from(mainPart.matchAll(qtyRegex));
    if (matches.length === 0) {
      results.push({
        detectedText: line,
        rawItemName: mainPart.replace(/[:=]+$/, '').trim(),
        rawPackCount: 0,
        rawTotalContent: 0,
        rawUnit: '',
        keterangan: extraNote,
      });
      continue;
    }

    // Item name is typically text before the first quantity match
    const firstMatchIdx = matches[0].index ?? 0;
    let rawItemName = mainPart.slice(0, firstMatchIdx).replace(/[:=\-]+$/, '').trim();
    if (!rawItemName) {
      // Fallback: strip all qty substrings and see remaining text
      rawItemName = mainPart.replace(qtyRegex, ' ').replace(/[:=\-()]+/g, ' ').replace(/\s+/g, ' ').trim();
    }

    let rawPackCount = 0;
    let rawTotalContent = 0;
    let rawUnit = '';

    for (const m of matches) {
      const num = parseFloat(m[1].replace(',', '.'));
      if (!Number.isFinite(num) || num <= 0) continue;
      const unitRaw = (m[2] || '').toLowerCase();
      const unitNorm = normalizeUnitName(unitRaw);

      if (matches.length >= 2 && isPackLikeUnit(unitRaw) && rawPackCount === 0) {
        rawPackCount = num;
      } else if (isPackLikeUnit(unitRaw) && matches.length === 1) {
        rawPackCount = num;
        if (!rawUnit) rawUnit = unitNorm || unitRaw;
      } else {
        rawTotalContent = num;
        rawUnit = unitNorm || unitRaw;
      }
    }

    results.push({
      detectedText: line,
      rawItemName: rawItemName || line,
      rawPackCount,
      rawTotalContent,
      rawUnit,
      keterangan: extraNote,
    });
  }

  return results;
}
