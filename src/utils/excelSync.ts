import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import {
  MasterItem,
  OrderFormState,
  PrepSheetData,
  computeSisaStok,
  computeTotalGramasi,
  getItemMinStok,
  getStockHealthStatus,
  getStockStatusNote,
} from '../types/inventory';
import { triggerUniversalDownload } from './mobileDownload';

export interface ParsedExcelRow {
  no?: number;
  kategori: string;
  namaBarang: string;
  isiPerSat: number;
  satHitung: string;
  stokAwal: number;
  masuk: number;
  keluar: number;
  minStok?: number;
  keterangan?: string;
}

export interface GeneratedWorkbookBinary {
  bytes: Uint8Array;
  mimeType: string;
  extension: 'xls' | 'xlsx';
}

const MIME_XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const MIME_XLS = 'application/vnd.ms-excel';

function bytesToBlob(bytes: Uint8Array, mimeType: string): Blob {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return new Blob([copy.buffer], { type: mimeType });
}

async function downloadBlob(blob: Blob, filename: string, mimeType = MIME_XLSX): Promise<void> {
  await triggerUniversalDownload({
    blob,
    filename,
    mimeType: blob.type || mimeType,
  });
}

interface SmlStyleDef {
  id: string;
  bg?: string;
  fontColor?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  hAlign?: 'Left' | 'Center' | 'Right';
  vAlign?: 'Top' | 'Center' | 'Bottom';
  wrapText?: boolean;
  borderColor?: string;
  borderSides?: Array<'Top' | 'Bottom' | 'Left' | 'Right'>;
  topWeight?: number;
  bottomWeight?: number;
  numFmt?: string;
}

interface SmlCellDef {
  colIndex?: number; // 1-based optional ss:Index
  mergeAcross?: number;
  styleId: string;
  type: 'String' | 'Number';
  value: string | number;
  formula?: string;
}

interface SmlRowDef {
  height?: number;
  cells: SmlCellDef[];
}

function escapeXml(raw: unknown): string {
  return String(raw ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function fmtUnitNumFmt(val: number, unit: string): string {
  const safe = unit.replace(/"/g, '');
  return Number.isInteger(val) ? `0 "${safe}"` : `0.## "${safe}"`;
}

function fmtSignedNumFmt(val: number, sign: '+' | '-'): string {
  return Number.isInteger(val) ? `"${sign}"0;0;"0"` : `"${sign}"0.##;0;"0"`;
}

function buildSpreadsheetMlBytes(params: {
  sheetName: string;
  colWidths: number[];
  styles: SmlStyleDef[];
  rows: SmlRowDef[];
  freezeRow?: number;
  landscape?: boolean;
  autoFilterRange?: string;
}): Uint8Array {
  const { sheetName, colWidths, styles, rows, freezeRow, landscape = false, autoFilterRange } =
    params;

  const stylesXml = styles
    .map((s) => {
      const alignAttrs = [
        s.hAlign ? `ss:Horizontal="${s.hAlign}"` : '',
        `ss:Vertical="${s.vAlign || 'Center'}"`,
        s.wrapText ? 'ss:WrapText="1"' : '',
      ]
        .filter(Boolean)
        .join(' ');
      const fontAttrs = [
        'ss:FontName="Calibri"',
        `ss:Size="${s.fontSize ?? 10.5}"`,
        `ss:Color="${s.fontColor || '#0F172A'}"`,
        s.bold ? 'ss:Bold="1"' : '',
        s.italic ? 'ss:Italic="1"' : '',
      ]
        .filter(Boolean)
        .join(' ');
      const sides = s.borderSides ?? (s.borderColor ? ['Top', 'Bottom', 'Left', 'Right'] : []);
      const bordersXml =
        s.borderColor && sides.length > 0
          ? `<Borders>${sides
              .map((pos) => {
                const weight =
                  pos === 'Top'
                    ? s.topWeight ?? 1
                    : pos === 'Bottom'
                    ? s.bottomWeight ?? 1
                    : 1;
                return `<Border ss:Position="${pos}" ss:LineStyle="Continuous" ss:Weight="${weight}" ss:Color="${s.borderColor}"/>`;
              })
              .join('')}</Borders>`
          : '<Borders/>';
      const interiorXml = s.bg
        ? `<Interior ss:Color="${s.bg}" ss:Pattern="Solid"/>`
        : '<Interior/>';
      const numFmtXml = s.numFmt
        ? `<NumberFormat ss:Format="${escapeXml(s.numFmt)}"/>`
        : '';
      return `<Style ss:ID="${escapeXml(s.id)}"><Alignment ${alignAttrs}/>${bordersXml}<Font ${fontAttrs}/>${interiorXml}${numFmtXml}</Style>`;
    })
    .join('');

  const colsXml = colWidths
    .map(
      (w, idx) =>
        `<Column ss:Index="${idx + 1}" ss:AutoFitWidth="0" ss:Width="${Math.round(w * 5.6)}"/>`
    )
    .join('');

  const rowsXml = rows
    .map((row) => {
      const hAttr = row.height ? ` ss:AutoFitHeight="0" ss:Height="${row.height}"` : '';
      const cellsXml = row.cells
        .map((c) => {
          const attrs = [
            c.colIndex ? `ss:Index="${c.colIndex}"` : '',
            c.mergeAcross ? `ss:MergeAcross="${c.mergeAcross}"` : '',
            `ss:StyleID="${escapeXml(c.styleId)}"`,
            c.formula ? `ss:Formula="${escapeXml(c.formula)}"` : '',
          ]
            .filter(Boolean)
            .join(' ');
          return `<Cell ${attrs}><Data ss:Type="${c.type}">${escapeXml(c.value)}</Data></Cell>`;
        })
        .join('');
      return `<Row${hAttr}>${cellsXml}</Row>`;
    })
    .join('');

  const freezeXml =
    freezeRow && freezeRow > 0
      ? `<FreezePanes/><FrozenNoSplit/><SplitHorizontal>${freezeRow}</SplitHorizontal><TopRowBottomPane>${freezeRow}</TopRowBottomPane><ActivePane>2</ActivePane>`
      : '';

  const pageSetupXml = landscape
    ? '<PageSetup><Layout x:Orientation="Landscape"/><PageMargins x:Bottom="0.4" x:Left="0.35" x:Right="0.35" x:Top="0.4"/></PageSetup><FitToPage/><Print><FitWidth>1</FitWidth><FitHeight>0</FitHeight></Print>'
    : '<PageSetup><PageMargins x:Bottom="0.4" x:Left="0.35" x:Right="0.35" x:Top="0.4"/></PageSetup><FitToPage/><Print><FitWidth>1</FitWidth><FitHeight>0</FitHeight></Print>';

  const autoFilterXml = autoFilterRange
    ? `<AutoFilter x:Range="${escapeXml(autoFilterRange)}" xmlns="urn:schemas-microsoft-com:office:excel"/>`
    : '';

  const xml =
    `<?xml version="1.0" encoding="UTF-8"?>` +
    `<?mso-application progid="Excel.Sheet"?>` +
    `<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" xmlns:html="http://www.w3.org/TR/REC-html40">` +
    `<Styles>` +
    `<Style ss:ID="Default" ss:Name="Normal"><Alignment ss:Vertical="Center"/><Font ss:FontName="Calibri" ss:Size="10.5" ss:Color="#0F172A"/></Style>` +
    stylesXml +
    `</Styles>` +
    `<Worksheet ss:Name="${escapeXml(sheetName.slice(0, 31))}">` +
    `<Table ss:ExpandedColumnCount="${colWidths.length}" ss:ExpandedRowCount="${rows.length}">` +
    colsXml +
    rowsXml +
    `</Table>` +
    autoFilterXml +
    `<WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel">${pageSetupXml}<Selected/>${freezeXml}</WorksheetOptions>` +
    `</Worksheet></Workbook>`;

  return new TextEncoder().encode(xml);
}

export async function buildMasterExcelBuffer(
  items: MasterItem[],
  userId: string,
  format: 'xlsx' | 'xls' = 'xlsx'
): Promise<GeneratedWorkbookBinary> {
  const dateStamp = new Date().toISOString().slice(0, 10);
  const exportedAt = new Date().toLocaleString('id-ID', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });
  const getItemDate = (item: MasterItem) =>
    item.updatedAt ? item.updatedAt.slice(0, 10) : dateStamp;

  let lowCount = 0;
  let zeroCount = 0;
  let minusCount = 0;
  let sumAwal = 0;
  let sumMasuk = 0;
  let sumKeluar = 0;
  let sumSisa = 0;

  for (const item of items) {
    const h = getStockHealthStatus(item);
    if (h === 'MENIPIS') lowCount += 1;
    else if (h === 'HABIS') zeroCount += 1;
    else if (h === 'MINUS') minusCount += 1;
    sumAwal += item.stokAwal;
    sumMasuk += item.masuk;
    sumKeluar += item.keluar;
    sumSisa += computeSisaStok(item);
  }
  const needOrderCount = lowCount + zeroCount + minusCount;
  const round2 = (n: number) => Math.round((n + Number.EPSILON) * 100) / 100;
  sumAwal = round2(sumAwal);
  sumMasuk = round2(sumMasuk);
  sumKeluar = round2(sumKeluar);
  sumSisa = round2(sumSisa);

  const tableHeaders = [
    'NO',
    'TANGGAL',
    'KATEGORI',
    'NAMA BARANG',
    'ISI / SAT',
    'SAT HITUNG',
    'AWAL',
    'MASUK (+)',
    'KELUAR (-)',
    'AKHIR (SISA)',
    'TOTAL GRAMASI / PORSI',
    'STATUS',
    'BATAS MIN',
    'KETERANGAN STOK',
  ];
  const masterColWidths = [7.5, 13.5, 22, 30, 11.5, 13, 12, 13, 13, 17, 24, 12, 12, 42];

  if (format === 'xls') {
    const dynamicStyles = new Map<string, SmlStyleDef>();
    const addStyle = (s: SmlStyleDef) => {
      if (!dynamicStyles.has(s.id)) dynamicStyles.set(s.id, s);
      return s.id;
    };

    addStyle({
      id: 'title',
      bg: '#0F172A',
      fontColor: '#FFFFFF',
      fontSize: 13,
      bold: true,
      hAlign: 'Center',
      vAlign: 'Center',
    });
    addStyle({
      id: 'meta',
      bg: '#F1F5F9',
      fontColor: '#334155',
      fontSize: 9.5,
      bold: true,
      hAlign: 'Center',
      vAlign: 'Center',
      borderColor: '#94A3B8',
      borderSides: ['Bottom'],
    });
    addStyle({
      id: 'kpiLbl',
      bg: '#FFFFFF',
      fontColor: '#64748B',
      fontSize: 9,
      hAlign: 'Center',
      vAlign: 'Bottom',
      borderColor: '#94A3B8',
      borderSides: ['Top', 'Left', 'Right'],
    });
    addStyle({
      id: 'kpiValDark',
      bg: '#FFFFFF',
      fontColor: '#0F172A',
      fontSize: 12,
      bold: true,
      hAlign: 'Center',
      vAlign: 'Top',
      borderColor: '#94A3B8',
      borderSides: ['Bottom', 'Left', 'Right'],
    });
    addStyle({
      id: 'kpiValMasuk',
      bg: '#FFFFFF',
      fontColor: '#059669',
      fontSize: 12,
      bold: true,
      hAlign: 'Center',
      vAlign: 'Top',
      borderColor: '#94A3B8',
      borderSides: ['Bottom', 'Left', 'Right'],
      numFmt: fmtSignedNumFmt(sumMasuk, '+'),
    });
    addStyle({
      id: 'kpiValKeluar',
      bg: '#FFFFFF',
      fontColor: '#0F172A',
      fontSize: 12,
      bold: true,
      hAlign: 'Center',
      vAlign: 'Top',
      borderColor: '#94A3B8',
      borderSides: ['Bottom', 'Left', 'Right'],
      numFmt: fmtSignedNumFmt(sumKeluar, '-'),
    });
    addStyle({
      id: 'kpiValAlert',
      bg: '#FFFFFF',
      fontColor: needOrderCount > 0 ? '#E11D48' : '#059669',
      fontSize: 12,
      bold: true,
      hAlign: 'Center',
      vAlign: 'Top',
      borderColor: '#94A3B8',
      borderSides: ['Bottom', 'Left', 'Right'],
    });
    addStyle({ id: 'spacer', hAlign: 'Left' });
    addStyle({
      id: 'hdrCenter',
      bg: '#1B365D',
      fontColor: '#FFFFFF',
      fontSize: 10.5,
      bold: true,
      hAlign: 'Center',
      vAlign: 'Center',
      wrapText: true,
      borderColor: '#3B5C8F',
      bottomWeight: 2,
    });
    addStyle({
      id: 'hdrLeft',
      bg: '#1B365D',
      fontColor: '#FFFFFF',
      fontSize: 10.5,
      bold: true,
      hAlign: 'Left',
      vAlign: 'Center',
      wrapText: true,
      borderColor: '#3B5C8F',
      bottomWeight: 2,
    });
    addStyle({
      id: 'hdrRight',
      bg: '#1B365D',
      fontColor: '#FFFFFF',
      fontSize: 10.5,
      bold: true,
      hAlign: 'Right',
      vAlign: 'Center',
      wrapText: true,
      borderColor: '#3B5C8F',
      bottomWeight: 2,
    });

    for (const [tag, bg] of [
      ['w', '#FFFFFF'],
      ['b', '#F0F6FF'],
    ] as const) {
      addStyle({ id: `no_${tag}`, bg, fontColor: '#475569', hAlign: 'Center', borderColor: '#94A3B8' });
      addStyle({ id: `tgl_${tag}`, bg, fontColor: '#64748B', fontSize: 10, hAlign: 'Center', borderColor: '#94A3B8' });
      addStyle({ id: `kat_${tag}`, bg, fontColor: '#334155', hAlign: 'Left', wrapText: true, borderColor: '#94A3B8' });
      addStyle({ id: `nama_${tag}`, bg, fontColor: '#0F172A', bold: true, hAlign: 'Left', wrapText: true, borderColor: '#94A3B8' });
      addStyle({ id: `num_${tag}`, bg, fontColor: '#1E293B', hAlign: 'Right', borderColor: '#94A3B8', numFmt: 'General' });
      addStyle({ id: `sat_${tag}`, bg, fontColor: '#334155', hAlign: 'Center', borderColor: '#94A3B8' });
      addStyle({ id: `masuk_${tag}`, bg, fontColor: '#047857', hAlign: 'Right', borderColor: '#94A3B8', numFmt: 'General' });
      addStyle({ id: `keluar_${tag}`, bg, fontColor: '#BE123C', hAlign: 'Right', borderColor: '#94A3B8', numFmt: 'General' });
      addStyle({ id: `min_${tag}`, bg, fontColor: '#475569', hAlign: 'Right', borderColor: '#94A3B8', numFmt: 'General' });
      addStyle({ id: `note_${tag}`, bg, fontColor: '#475569', fontSize: 10, hAlign: 'Left', wrapText: true, borderColor: '#94A3B8' });
      addStyle({ id: `st_AMAN_${tag}`, bg, fontColor: '#16A34A', bold: true, hAlign: 'Center', borderColor: '#94A3B8' });
      addStyle({ id: `st_MENIPIS_${tag}`, bg, fontColor: '#EA580C', bold: true, hAlign: 'Center', borderColor: '#94A3B8' });
      addStyle({ id: `st_HABIS_${tag}`, bg, fontColor: '#B45309', bold: true, hAlign: 'Center', borderColor: '#94A3B8' });
      addStyle({ id: `st_MINUS_${tag}`, bg, fontColor: '#E11D48', bold: true, hAlign: 'Center', borderColor: '#94A3B8' });
    }
    addStyle({ id: 'note_MINUS', bg: '#FFE4E6', fontColor: '#881337', fontSize: 10, bold: true, hAlign: 'Left', wrapText: true, borderColor: '#94A3B8' });
    addStyle({ id: 'note_HABIS', bg: '#FEF3C7', fontColor: '#78350F', fontSize: 10, bold: true, hAlign: 'Left', wrapText: true, borderColor: '#94A3B8' });
    addStyle({ id: 'note_MENIPIS', bg: '#FFEDD5', fontColor: '#7C2D12', fontSize: 10, bold: true, hAlign: 'Left', wrapText: true, borderColor: '#94A3B8' });

    addStyle({ id: 'ftrCenter', bg: '#1B365D', fontColor: '#FFFFFF', fontSize: 11, bold: true, hAlign: 'Center', borderColor: '#3B5C8F', topWeight: 2, bottomWeight: 2 });
    addStyle({ id: 'ftrNum', bg: '#1B365D', fontColor: '#FFFFFF', fontSize: 11, bold: true, hAlign: 'Right', borderColor: '#3B5C8F', topWeight: 2, bottomWeight: 2, numFmt: 'General' });
    addStyle({ id: 'ftrMasuk', bg: '#1B365D', fontColor: '#A7F3D0', fontSize: 11, bold: true, hAlign: 'Right', borderColor: '#3B5C8F', topWeight: 2, bottomWeight: 2, numFmt: fmtSignedNumFmt(sumMasuk, '+') });
    addStyle({ id: 'ftrKeluar', bg: '#1B365D', fontColor: '#FECDD3', fontSize: 11, bold: true, hAlign: 'Right', borderColor: '#3B5C8F', topWeight: 2, bottomWeight: 2, numFmt: fmtSignedNumFmt(sumKeluar, '-') });
    addStyle({ id: 'ftrNote', bg: '#1B365D', fontColor: '#E0F2FE', fontSize: 9.5, hAlign: 'Center', borderColor: '#3B5C8F', topWeight: 2, bottomWeight: 2 });

    const getUnitStyleId = (
      bg: string,
      fontColor: string,
      fmt: string
    ) => {
      const id = `u_${bg.slice(1)}_${fontColor.slice(1)}_${fmt.replace(/[^a-zA-Z0-9]/g, '_')}`;
      addStyle({
        id,
        bg,
        fontColor,
        bold: true,
        hAlign: 'Right',
        borderColor: '#94A3B8',
        numFmt: fmt,
      });
      return id;
    };

    const xmlRows: SmlRowDef[] = [
      {
        height: 28,
        cells: [
          {
            mergeAcross: 13,
            styleId: 'title',
            type: 'String',
            value: 'MASTER STOK GUDANG CENTRAL (AUTO PACK & AUTO GRAMASI/PORSI)',
          },
        ],
      },
      {
        height: 20,
        cells: [
          {
            mergeAcross: 13,
            styleId: 'meta',
            type: 'String',
            value: `Total ${items.length} Item Master · Menipis: ${lowCount} · Habis (0): ${zeroCount} · Minus (<0): ${minusCount} · Dicetak oleh: ${userId} (${exportedAt})`,
          },
        ],
      },
      {
        height: 17,
        cells: [
          { colIndex: 1, mergeAcross: 2, styleId: 'kpiLbl', type: 'String', value: 'Total Item' },
          { colIndex: 4, mergeAcross: 3, styleId: 'kpiLbl', type: 'String', value: 'Total Masuk' },
          { colIndex: 8, mergeAcross: 3, styleId: 'kpiLbl', type: 'String', value: 'Total Keluar' },
          { colIndex: 12, mergeAcross: 2, styleId: 'kpiLbl', type: 'String', value: 'Stok Menipis / Habis' },
        ],
      },
      {
        height: 24,
        cells: [
          { colIndex: 1, mergeAcross: 2, styleId: 'kpiValDark', type: 'String', value: `${items.length} Barang` },
          {
            colIndex: 4,
            mergeAcross: 3,
            styleId: 'kpiValMasuk',
            type: 'Number',
            value: sumMasuk,
            formula: items.length > 0 ? `=SUM(R[3]C[4]:R[${2 + items.length}]C[4])` : undefined,
          },
          {
            colIndex: 8,
            mergeAcross: 3,
            styleId: 'kpiValKeluar',
            type: 'Number',
            value: sumKeluar,
            formula: items.length > 0 ? `=SUM(R[3]C[1]:R[${2 + items.length}]C[1])` : undefined,
          },
          { colIndex: 12, mergeAcross: 2, styleId: 'kpiValAlert', type: 'String', value: `${needOrderCount} Item` },
        ],
      },
      { height: 8, cells: [{ styleId: 'spacer', type: 'String', value: '' }] },
      {
        height: 28,
        cells: tableHeaders.map((h, i) => ({
          styleId:
            i === 0 || i === 1 || i === 5 || i === 11
              ? 'hdrCenter'
              : i === 2 || i === 3 || i === 13
              ? 'hdrLeft'
              : 'hdrRight',
          type: 'String' as const,
          value: h,
        })),
      },
    ];

    items.forEach((item, index) => {
      const sisa = computeSisaStok(item);
      const totalGram = computeTotalGramasi(item);
      const health = getStockHealthStatus(item);
      const note = getStockStatusNote(item);
      const tag = index % 2 === 1 ? 'b' : 'w';
      const rowBg = tag === 'b' ? '#F0F6FF' : '#FFFFFF';
      const kemasan = item.satKemasan || 'pack';

      const alertStyle =
        health === 'MINUS'
          ? { bg: '#FFE4E6', fg: '#881337', noteId: 'note_MINUS' }
          : health === 'HABIS'
          ? { bg: '#FEF3C7', fg: '#78350F', noteId: 'note_HABIS' }
          : health === 'MENIPIS'
          ? { bg: '#FFEDD5', fg: '#7C2D12', noteId: 'note_MENIPIS' }
          : { bg: rowBg, fg: '#0F172A', noteId: `note_${tag}` };

      const akhirStyleId = getUnitStyleId(
        alertStyle.bg,
        alertStyle.fg,
        fmtUnitNumFmt(sisa, kemasan)
      );
      const gramStyleId = getUnitStyleId(
        alertStyle.bg,
        alertStyle.fg,
        fmtUnitNumFmt(totalGram, item.satHitung)
      );

      const nameLines = Math.ceil(item.namaBarang.length / 26);
      const noteLines = Math.ceil(note.length / 38);
      const rowH = Math.max(22, Math.max(1, nameLines, noteLines) * 14.5 + 6);

      xmlRows.push({
        height: rowH,
        cells: [
          { styleId: `no_${tag}`, type: 'Number', value: item.no },
          { styleId: `tgl_${tag}`, type: 'String', value: getItemDate(item) },
          { styleId: `kat_${tag}`, type: 'String', value: item.kategori },
          { styleId: `nama_${tag}`, type: 'String', value: item.namaBarang },
          { styleId: `num_${tag}`, type: 'Number', value: item.isiPerSat },
          { styleId: `sat_${tag}`, type: 'String', value: item.satHitung },
          { styleId: `num_${tag}`, type: 'Number', value: item.stokAwal },
          { styleId: `masuk_${tag}`, type: 'Number', value: item.masuk },
          { styleId: `keluar_${tag}`, type: 'Number', value: item.keluar },
          { styleId: akhirStyleId, type: 'Number', value: sisa, formula: '=RC[-3]+RC[-2]-RC[-1]' },
          { styleId: gramStyleId, type: 'Number', value: totalGram, formula: '=RC[-1]*RC[-6]' },
          { styleId: `st_${health}_${tag}`, type: 'String', value: health },
          { styleId: `min_${tag}`, type: 'Number', value: getItemMinStok(item) },
          { styleId: alertStyle.noteId, type: 'String', value: note },
        ],
      });
    });

    const sumFormula =
      items.length > 0 ? `=SUM(R[-${items.length}]C:R[-1]C)` : undefined;
    xmlRows.push({
      height: 26,
      cells: [
        {
          colIndex: 1,
          mergeAcross: 5,
          styleId: 'ftrCenter',
          type: 'String',
          value: `TOTAL KESELURUHAN (${items.length} ITEM)`,
        },
        { colIndex: 7, styleId: 'ftrNum', type: 'Number', value: sumAwal, formula: sumFormula },
        { colIndex: 8, styleId: 'ftrMasuk', type: 'Number', value: sumMasuk, formula: sumFormula },
        { colIndex: 9, styleId: 'ftrKeluar', type: 'Number', value: sumKeluar, formula: sumFormula },
        { colIndex: 10, styleId: 'ftrNum', type: 'Number', value: sumSisa, formula: sumFormula },
        {
          colIndex: 11,
          mergeAcross: 3,
          styleId: 'ftrNote',
          type: 'String',
          value: 'Rumus: AWAL + MASUK - KELUAR · Batas Menipis otomatis terpantau',
        },
      ],
    });

    const bytes = buildSpreadsheetMlBytes({
      sheetName: 'MASTER STOK',
      colWidths: masterColWidths,
      styles: Array.from(dynamicStyles.values()),
      rows: xmlRows,
      freezeRow: 6,
      landscape: true,
      autoFilterRange: 'R6C1:R6C14',
    });

    return {
      bytes,
      mimeType: MIME_XLS,
      extension: 'xls',
    };
  }

  const headerRowIdx = 6;
  const startRow = 7;
  const endRow = items.length > 0 ? startRow + items.length - 1 : startRow;

  const workbook = new ExcelJS.Workbook();
  workbook.creator = userId;
  workbook.created = new Date();

  const sheet = workbook.addWorksheet('MASTER STOK', {
    views: [{ state: 'frozen', ySplit: headerRowIdx }],
    pageSetup: {
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      paperSize: 9,
      margins: {
        left: 0.35,
        right: 0.35,
        top: 0.4,
        bottom: 0.4,
        header: 0.2,
        footer: 0.2,
      },
    },
  });

  sheet.columns = [
    { key: 'no', width: masterColWidths[0] },
    { key: 'tanggal', width: masterColWidths[1] },
    { key: 'kategori', width: masterColWidths[2] },
    { key: 'namaBarang', width: masterColWidths[3] },
    { key: 'isiPerSat', width: masterColWidths[4] },
    { key: 'satHitung', width: masterColWidths[5] },
    { key: 'stokAwal', width: masterColWidths[6] },
    { key: 'masuk', width: masterColWidths[7] },
    { key: 'keluar', width: masterColWidths[8] },
    { key: 'sisaStok', width: masterColWidths[9] },
    { key: 'totalGramasi', width: masterColWidths[10] },
    { key: 'status', width: masterColWidths[11] },
    { key: 'minStok', width: masterColWidths[12] },
    { key: 'keterangan', width: masterColWidths[13] },
  ];

  // Row 1: App Title Banner (matches web h1)
  sheet.mergeCells('A1:N1');
  const titleCell = sheet.getCell('A1');
  titleCell.value = 'MASTER STOK GUDANG CENTRAL (AUTO PACK & AUTO GRAMASI/PORSI)';
  titleCell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F172A' } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
  sheet.getRow(1).height = 28;

  // Row 2: Subtitle & Status Breakdown (matches web subtitle bar)
  sheet.mergeCells('A2:N2');
  const metaCell = sheet.getCell('A2');
  metaCell.value = `Total ${items.length} Item Master · Menipis: ${lowCount} · Habis (0): ${zeroCount} · Minus (<0): ${minusCount} · Dicetak oleh: ${userId} (${exportedAt})`;
  metaCell.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF334155' } };
  metaCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
  metaCell.alignment = { vertical: 'middle', horizontal: 'center' };
  for (let c = 1; c <= 14; c++) {
    sheet.getRow(2).getCell(c).border = {
      bottom: { style: 'thin', color: { argb: 'FF94A3B8' } },
    };
  }
  sheet.getRow(2).height = 20;

  // Rows 3-4: 4-Card KPI Summary Strip (matches web KPI cards)
  sheet.getRow(3).height = 17;
  sheet.getRow(4).height = 24;

  const kpiCards: Array<{
    startCol: number;
    endCol: number;
    rangeLabel: string;
    rangeVal: string;
    label: string;
    value: ExcelJS.CellValue;
    valueColor: string;
    numFmt?: string;
  }> = [
    {
      startCol: 1,
      endCol: 3,
      rangeLabel: 'A3:C3',
      rangeVal: 'A4:C4',
      label: 'Total Item',
      value: `${items.length} Barang`,
      valueColor: 'FF0F172A',
    },
    {
      startCol: 4,
      endCol: 7,
      rangeLabel: 'D3:G3',
      rangeVal: 'D4:G4',
      label: 'Total Masuk',
      value: items.length > 0 ? { formula: `SUM(H${startRow}:H${endRow})`, result: sumMasuk } : 0,
      valueColor: 'FF059669',
      numFmt: fmtSignedNumFmt(sumMasuk, '+'),
    },
    {
      startCol: 8,
      endCol: 11,
      rangeLabel: 'H3:K3',
      rangeVal: 'H4:K4',
      label: 'Total Keluar',
      value: items.length > 0 ? { formula: `SUM(I${startRow}:I${endRow})`, result: sumKeluar } : 0,
      valueColor: 'FF0F172A',
      numFmt: fmtSignedNumFmt(sumKeluar, '-'),
    },
    {
      startCol: 12,
      endCol: 14,
      rangeLabel: 'L3:N3',
      rangeVal: 'L4:N4',
      label: 'Stok Menipis / Habis',
      value: `${needOrderCount} Item`,
      valueColor: needOrderCount > 0 ? 'FFE11D48' : 'FF059669',
    },
  ];

  for (const card of kpiCards) {
    sheet.mergeCells(card.rangeLabel);
    sheet.mergeCells(card.rangeVal);
    const lCell = sheet.getRow(3).getCell(card.startCol);
    lCell.value = card.label;
    lCell.font = { name: 'Calibri', size: 9, color: { argb: 'FF64748B' } };
    lCell.alignment = { vertical: 'bottom', horizontal: 'center' };

    const vCell = sheet.getRow(4).getCell(card.startCol);
    vCell.value = card.value;
    vCell.font = { name: 'Calibri', size: 12, bold: true, color: { argb: card.valueColor } };
    vCell.alignment = { vertical: 'top', horizontal: 'center' };
    if (card.numFmt) {
      vCell.numFmt = card.numFmt;
    }

    for (let c = card.startCol; c <= card.endCol; c++) {
      const topCell = sheet.getRow(3).getCell(c);
      const botCell = sheet.getRow(4).getCell(c);
      topCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
      botCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
      topCell.border = {
        top: { style: 'thin', color: { argb: 'FF94A3B8' } },
        left: c === card.startCol ? { style: 'thin', color: { argb: 'FF94A3B8' } } : undefined,
        right: c === card.endCol ? { style: 'thin', color: { argb: 'FF94A3B8' } } : undefined,
      };
      botCell.border = {
        bottom: { style: 'thin', color: { argb: 'FF94A3B8' } },
        left: c === card.startCol ? { style: 'thin', color: { argb: 'FF94A3B8' } } : undefined,
        right: c === card.endCol ? { style: 'thin', color: { argb: 'FF94A3B8' } } : undefined,
      };
    }
  }

  // Row 5: Spacer
  sheet.getRow(5).height = 8;

  // Row 6: Table Headers (matches web thead bg-[#1B365D] border-[#2A4A78])
  const headerRow = sheet.getRow(headerRowIdx);
  headerRow.height = 28;
  tableHeaders.forEach((h, i) => {
    const cell = headerRow.getCell(i + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1B365D' } };
    const horiz =
      i === 0 || i === 1 || i === 5 || i === 11
        ? 'center'
        : i === 2 || i === 3 || i === 13
        ? 'left'
        : 'right';
    cell.alignment = {
      vertical: 'middle',
      horizontal: horiz,
      wrapText: true,
    };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF3B5C8F' } },
      left: { style: 'thin', color: { argb: 'FF3B5C8F' } },
      bottom: { style: 'medium', color: { argb: 'FF3B5C8F' } },
      right: { style: 'thin', color: { argb: 'FF3B5C8F' } },
    };
  });

  sheet.autoFilter = `A${headerRowIdx}:N${headerRowIdx}`;

  // Body Rows (matches web tbody zebra rows, colors, formulas & alert highlights)
  items.forEach((item, index) => {
    const r = startRow + index;
    const row = sheet.getRow(r);

    const sisa = computeSisaStok(item);
    const totalGram = computeTotalGramasi(item);
    const health = getStockHealthStatus(item);
    const note = getStockStatusNote(item);
    const isAlt = index % 2 === 1;
    const baseBg = isAlt ? 'FFF0F6FF' : 'FFFFFFFF';

    row.getCell(1).value = item.no;
    row.getCell(2).value = getItemDate(item);
    row.getCell(3).value = item.kategori;
    row.getCell(4).value = item.namaBarang;
    row.getCell(5).value = item.isiPerSat;
    row.getCell(6).value = item.satHitung;
    row.getCell(7).value = item.stokAwal;
    row.getCell(8).value = item.masuk;
    row.getCell(9).value = item.keluar;
    row.getCell(10).value = { formula: `G${r}+H${r}-I${r}`, result: sisa };
    row.getCell(11).value = { formula: `J${r}*E${r}`, result: totalGram };
    row.getCell(12).value = health;
    row.getCell(13).value = getItemMinStok(item);
    row.getCell(14).value = note;

    const safeKemasan = item.satKemasan || 'pack';
    row.getCell(10).numFmt = fmtUnitNumFmt(sisa, safeKemasan);
    row.getCell(11).numFmt = fmtUnitNumFmt(totalGram, item.satHitung);

    for (let c = 1; c <= 14; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10.5, color: { argb: 'FF0F172A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: baseBg } };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF94A3B8' } },
        left: { style: 'thin', color: { argb: 'FF94A3B8' } },
        bottom: { style: 'thin', color: { argb: 'FF94A3B8' } },
        right: { style: 'thin', color: { argb: 'FF94A3B8' } },
      };

      if (c === 1 || c === 2 || c === 6 || c === 12) {
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      } else if (c === 3 || c === 4 || c === 14) {
        cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
      } else {
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
        if (c === 5 || c === 7 || c === 8 || c === 9 || c === 13) {
          cell.numFmt = 'General';
        }
      }
    }

    // Web column-specific typography colors
    row.getCell(1).font = { name: 'Calibri', size: 10.5, color: { argb: 'FF475569' } };
    row.getCell(2).font = { name: 'Calibri', size: 10, color: { argb: 'FF64748B' } };
    row.getCell(3).font = { name: 'Calibri', size: 10.5, color: { argb: 'FF334155' } };
    row.getCell(4).font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
    row.getCell(5).font = { name: 'Calibri', size: 10.5, color: { argb: 'FF1E293B' } };
    row.getCell(6).font = { name: 'Calibri', size: 10.5, color: { argb: 'FF334155' } };
    row.getCell(7).font = { name: 'Calibri', size: 10.5, color: { argb: 'FF1E293B' } };
    row.getCell(8).font = { name: 'Calibri', size: 10.5, color: { argb: 'FF047857' } };
    row.getCell(9).font = { name: 'Calibri', size: 10.5, color: { argb: 'FFBE123C' } };
    row.getCell(13).font = { name: 'Calibri', size: 10.5, color: { argb: 'FF475569' } };
    row.getCell(14).font = { name: 'Calibri', size: 10, color: { argb: 'FF475569' } };

    // Web alert cell styling on Cols 10 (AKHIR), 11 (TOTAL GRAMASI), 14 (KETERANGAN) + Status badge text
    if (health === 'MINUS') {
      for (const c of [10, 11, 14]) {
        row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFE4E6' } };
        row.getCell(c).font = {
          name: 'Calibri',
          size: c === 14 ? 10 : 10.5,
          bold: true,
          color: { argb: 'FF881337' },
        };
      }
      row.getCell(12).font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FFE11D48' } };
    } else if (health === 'HABIS') {
      for (const c of [10, 11, 14]) {
        row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
        row.getCell(c).font = {
          name: 'Calibri',
          size: c === 14 ? 10 : 10.5,
          bold: true,
          color: { argb: 'FF78350F' },
        };
      }
      row.getCell(12).font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FFB45309' } };
    } else if (health === 'MENIPIS') {
      for (const c of [10, 11, 14]) {
        row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFEDD5' } };
        row.getCell(c).font = {
          name: 'Calibri',
          size: c === 14 ? 10 : 10.5,
          bold: true,
          color: { argb: 'FF7C2D12' },
        };
      }
      row.getCell(12).font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FFEA580C' } };
    } else {
      row.getCell(10).font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
      row.getCell(11).font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
      row.getCell(12).font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FF16A34A' } };
    }

    const nameLines = Math.ceil(item.namaBarang.length / 26);
    const noteLines = Math.ceil(note.length / 38);
    const maxLines = Math.max(1, nameLines, noteLines);
    row.height = Math.max(22, maxLines * 14.5 + 6);
  });

  // Footer Row: TOTAL KESELURUHAN (matches web tfoot)
  const totalRowIdx = items.length > 0 ? endRow + 1 : startRow;
  const totalRow = sheet.getRow(totalRowIdx);
  totalRow.height = 26;

  sheet.mergeCells(`A${totalRowIdx}:F${totalRowIdx}`);
  totalRow.getCell(1).value = `TOTAL KESELURUHAN (${items.length} ITEM)`;
  totalRow.getCell(1).alignment = { vertical: 'middle', horizontal: 'center' };

  if (items.length > 0) {
    totalRow.getCell(7).value = { formula: `SUM(G${startRow}:G${endRow})`, result: sumAwal };
    totalRow.getCell(8).value = { formula: `SUM(H${startRow}:H${endRow})`, result: sumMasuk };
    totalRow.getCell(9).value = { formula: `SUM(I${startRow}:I${endRow})`, result: sumKeluar };
    totalRow.getCell(10).value = { formula: `SUM(J${startRow}:J${endRow})`, result: sumSisa };
  } else {
    totalRow.getCell(7).value = 0;
    totalRow.getCell(8).value = 0;
    totalRow.getCell(9).value = 0;
    totalRow.getCell(10).value = 0;
  }

  sheet.mergeCells(`K${totalRowIdx}:N${totalRowIdx}`);
  totalRow.getCell(11).value = 'Rumus: AWAL + MASUK - KELUAR · Batas Menipis otomatis terpantau';
  totalRow.getCell(11).alignment = { vertical: 'middle', horizontal: 'center' };

  for (let c = 1; c <= 14; c++) {
    const cell = totalRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1B365D' } };
    cell.border = {
      top: { style: 'medium', color: { argb: 'FF3B5C8F' } },
      left: { style: 'thin', color: { argb: 'FF3B5C8F' } },
      bottom: { style: 'medium', color: { argb: 'FF3B5C8F' } },
      right: { style: 'thin', color: { argb: 'FF3B5C8F' } },
    };

    if (c === 8) {
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFA7F3D0' } };
      cell.alignment = { vertical: 'middle', horizontal: 'right' };
      cell.numFmt = fmtSignedNumFmt(sumMasuk, '+');
    } else if (c === 9) {
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFECDD3' } };
      cell.alignment = { vertical: 'middle', horizontal: 'right' };
      cell.numFmt = fmtSignedNumFmt(sumKeluar, '-');
    } else if (c === 7 || c === 10) {
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.alignment = { vertical: 'middle', horizontal: 'right' };
      cell.numFmt = 'General';
    } else if (c >= 11) {
      cell.font = { name: 'Calibri', size: 9.5, bold: false, color: { argb: 'FFE0F2FE' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    } else {
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    }
  }

  const buffer = await workbook.xlsx.writeBuffer();
  return {
    bytes: new Uint8Array(buffer),
    mimeType: MIME_XLSX,
    extension: 'xlsx',
  };
}

export async function exportMasterToExcel(
  items: MasterItem[],
  userId: string,
  format: 'xlsx' | 'xls' = 'xlsx'
): Promise<void> {
  const dateStamp = new Date().toISOString().slice(0, 10);
  const built = await buildMasterExcelBuffer(items, userId, format);
  const blob = bytesToBlob(built.bytes, built.mimeType);
  await downloadBlob(blob, `Laporan_Stok_${dateStamp}.${built.extension}`, built.mimeType);
}

export async function buildGenericTableExcelBuffer(options: {
  title: string;
  subtitle: string;
  sheetName: string;
  headers: string[];
  rows: Array<Array<string | number>>;
  footerRow?: Array<string | number>;
  format: 'xlsx' | 'xls';
  colWidths?: number[];
}): Promise<GeneratedWorkbookBinary> {
  const { title, subtitle, sheetName, headers, rows, footerRow, format, colWidths } = options;
  const resolvedWidths = headers.map((h, i) => colWidths?.[i] || Math.max(14, h.length + 5));

  if (format === 'xls') {
    const colCount = headers.length;
    const styles: SmlStyleDef[] = [
      { id: 'title', bg: '#1B365D', fontColor: '#FFFFFF', fontSize: 13, bold: true, hAlign: 'Center' },
      { id: 'sub', bg: '#E2E8F0', fontColor: '#334155', fontSize: 10, italic: true, hAlign: 'Center' },
      { id: 'spacer', hAlign: 'Left' },
      { id: 'hdr', bg: '#1B365D', fontColor: '#FFFFFF', fontSize: 10.5, bold: true, hAlign: 'Left', wrapText: true, borderColor: '#3B5C8F', bottomWeight: 2 },
      { id: 'cellL_w', bg: '#FFFFFF', fontColor: '#0F172A', hAlign: 'Left', wrapText: true, borderColor: '#94A3B8' },
      { id: 'cellR_w', bg: '#FFFFFF', fontColor: '#0F172A', hAlign: 'Right', borderColor: '#94A3B8', numFmt: 'General' },
      { id: 'cellL_b', bg: '#F0F6FF', fontColor: '#0F172A', hAlign: 'Left', wrapText: true, borderColor: '#94A3B8' },
      { id: 'cellR_b', bg: '#F0F6FF', fontColor: '#0F172A', hAlign: 'Right', borderColor: '#94A3B8', numFmt: 'General' },
      { id: 'ftrL', bg: '#1B365D', fontColor: '#FFFFFF', bold: true, hAlign: 'Left', borderColor: '#3B5C8F', topWeight: 2, bottomWeight: 2 },
      { id: 'ftrR', bg: '#1B365D', fontColor: '#FFFFFF', bold: true, hAlign: 'Right', borderColor: '#3B5C8F', topWeight: 2, bottomWeight: 2, numFmt: 'General' },
    ];
    const xmlRows: SmlRowDef[] = [
      { height: 28, cells: [{ mergeAcross: colCount - 1, styleId: 'title', type: 'String', value: title }] },
      { height: 20, cells: [{ mergeAcross: colCount - 1, styleId: 'sub', type: 'String', value: subtitle }] },
      { height: 8, cells: [{ styleId: 'spacer', type: 'String', value: '' }] },
      {
        height: 24,
        cells: headers.map((h) => ({ styleId: 'hdr', type: 'String' as const, value: h })),
      },
      ...rows.map((rData, rIdx) => {
        const tag = rIdx % 2 === 1 ? 'b' : 'w';
        return {
          height: 22,
          cells: rData.map((val) => ({
            styleId: typeof val === 'number' ? `cellR_${tag}` : `cellL_${tag}`,
            type: (typeof val === 'number' ? 'Number' : 'String') as 'Number' | 'String',
            value: val,
          })),
        };
      }),
    ];
    if (footerRow) {
      xmlRows.push({
        height: 24,
        cells: footerRow.map((val) => ({
          styleId: typeof val === 'number' ? 'ftrR' : 'ftrL',
          type: (typeof val === 'number' ? 'Number' : 'String') as 'Number' | 'String',
          value: val,
        })),
      });
    }
    const bytes = buildSpreadsheetMlBytes({
      sheetName,
      colWidths: resolvedWidths,
      styles,
      rows: xmlRows,
      freezeRow: 4,
      landscape: colCount > 6,
    });
    return {
      bytes,
      mimeType: MIME_XLS,
      extension: 'xls',
    };
  }

  const workbook = new ExcelJS.Workbook();
  workbook.created = new Date();
  const sheet = workbook.addWorksheet(sheetName.slice(0, 31));
  const colCount = headers.length;
  const lastColLetter = sheet.getColumn(colCount).letter;

  sheet.columns = headers.map((h, i) => ({
    key: `c${i}`,
    width: colWidths?.[i] || Math.max(14, h.length + 5),
  }));

  sheet.mergeCells(`A1:${lastColLetter}1`);
  const titleCell = sheet.getCell('A1');
  titleCell.value = title;
  titleCell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1B365D' } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
  sheet.getRow(1).height = 28;

  sheet.mergeCells(`A2:${lastColLetter}2`);
  const subCell = sheet.getCell('A2');
  subCell.value = subtitle;
  subCell.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF334155' } };
  subCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
  subCell.alignment = { vertical: 'middle', horizontal: 'center' };
  sheet.getRow(2).height = 20;

  sheet.getRow(3).height = 8;

  const hRow = sheet.getRow(4);
  hRow.height = 24;
  headers.forEach((h, i) => {
    const cell = hRow.getCell(i + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1B365D' } };
    cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF0F2342' } },
      left: { style: 'thin', color: { argb: 'FF334E7B' } },
      bottom: { style: 'medium', color: { argb: 'FF0F2342' } },
      right: { style: 'thin', color: { argb: 'FF334E7B' } },
    };
  });

  rows.forEach((rData, rIdx) => {
    const row = sheet.getRow(5 + rIdx);
    row.height = 21;
    const bg = rIdx % 2 === 1 ? 'FFF0F6FF' : 'FFFFFFFF';
    rData.forEach((val, cIdx) => {
      const cell = row.getCell(cIdx + 1);
      cell.value = val;
      cell.font = { name: 'Calibri', size: 10.5, color: { argb: 'FF0F172A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };
      cell.alignment = {
        vertical: 'middle',
        horizontal: typeof val === 'number' ? 'right' : 'left',
      };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      };
    });
  });

  if (footerRow) {
    const fRow = sheet.getRow(5 + rows.length);
    fRow.height = 24;
    footerRow.forEach((val, cIdx) => {
      const cell = fRow.getCell(cIdx + 1);
      cell.value = val;
      cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1B365D' } };
      cell.alignment = {
        vertical: 'middle',
        horizontal: typeof val === 'number' ? 'right' : 'left',
      };
      cell.border = {
        top: { style: 'medium', color: { argb: 'FF0F2342' } },
        left: { style: 'thin', color: { argb: 'FF334E7B' } },
        bottom: { style: 'medium', color: { argb: 'FF0F2342' } },
        right: { style: 'thin', color: { argb: 'FF334E7B' } },
      };
    });
  }

  const buffer = await workbook.xlsx.writeBuffer();
  return {
    bytes: new Uint8Array(buffer),
    mimeType: MIME_XLSX,
    extension: 'xlsx',
  };
}

export async function exportGenericTableToExcel(options: {
  title: string;
  subtitle: string;
  sheetName: string;
  headers: string[];
  rows: Array<Array<string | number>>;
  footerRow?: Array<string | number>;
  filePrefix: string;
  format: 'xlsx' | 'xls';
  colWidths?: number[];
}): Promise<void> {
  const dateStamp = new Date().toISOString().slice(0, 10);
  const built = await buildGenericTableExcelBuffer(options);
  const blob = bytesToBlob(built.bytes, built.mimeType);
  await downloadBlob(blob, `${options.filePrefix}_${dateStamp}.${built.extension}`, built.mimeType);
}

function extractCellPrimitive(val: ExcelJS.CellValue): string | number {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number' || typeof val === 'string') return val;
  if (typeof val === 'boolean') return val ? 1 : 0;
  if (typeof val === 'object') {
    if ('result' in val && val.result !== undefined) {
      return extractCellPrimitive(val.result as ExcelJS.CellValue);
    }
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((r) => r.text).join('');
    }
    if ('text' in val && typeof val.text === 'string') {
      return val.text;
    }
  }
  return String(val);
}

export async function parseWpsExcelFile(file: File): Promise<ParsedExcelRow[]> {
  const buffer = await file.arrayBuffer();

  try {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(buffer);
    const sheet = workbook.worksheets[0];
    if (sheet) {
      let headerRowIndex = -1;
      const colMap: Record<string, number> = {};

      sheet.eachRow((row, rowNumber) => {
        if (headerRowIndex !== -1) return;
        row.eachCell((cell, colNumber) => {
          const text = String(extractCellPrimitive(cell.value)).trim().toUpperCase();
          if (text === 'NO') colMap.no = colNumber;
          if (text.includes('KATEGORI')) colMap.kategori = colNumber;
          if (text.includes('NAMA BARANG')) colMap.namaBarang = colNumber;
          if (text.includes('ISI')) colMap.isiPerSat = colNumber;
          if (text.includes('SAT HITUNG') || text.includes('SAT. HITUNG')) colMap.satHitung = colNumber;
          if (text === 'AWAL' || text.includes('STOK AWAL')) colMap.stokAwal = colNumber;
          if (text.includes('MASUK')) colMap.masuk = colNumber;
          if (text.includes('KELUAR')) colMap.keluar = colNumber;
          if (text.includes('BATAS MIN') || text.includes('MIN STOK')) colMap.minStok = colNumber;
          if (text.includes('KETERANGAN')) colMap.keterangan = colNumber;
        });
        if (colMap.namaBarang && (colMap.stokAwal || colMap.kategori || colMap.no)) {
          headerRowIndex = rowNumber;
        } else {
          Object.keys(colMap).forEach((k) => delete colMap[k]);
        }
      });

      if (headerRowIndex !== -1) {
        const parsed: ParsedExcelRow[] = [];
        sheet.eachRow((row, rowNumber) => {
          if (rowNumber <= headerRowIndex) return;
          const nama = String(
            extractCellPrimitive(row.getCell(colMap.namaBarang).value)
          ).trim();
          if (!nama || nama.toUpperCase().includes('TOTAL KESELURUHAN')) return;

          const noVal = colMap.no ? Number(extractCellPrimitive(row.getCell(colMap.no).value)) : NaN;
          const kategori = colMap.kategori
            ? String(extractCellPrimitive(row.getCell(colMap.kategori).value)).trim()
            : 'Item Baru / Tambahan';
          const isiVal = colMap.isiPerSat
            ? Number(extractCellPrimitive(row.getCell(colMap.isiPerSat).value))
            : 1;
          const satHitung = colMap.satHitung
            ? String(extractCellPrimitive(row.getCell(colMap.satHitung).value)).trim()
            : 'pack';
          const stokAwal = colMap.stokAwal
            ? Number(extractCellPrimitive(row.getCell(colMap.stokAwal).value))
            : 0;
          const masuk = colMap.masuk
            ? Number(extractCellPrimitive(row.getCell(colMap.masuk).value))
            : 0;
          const keluar = colMap.keluar
            ? Number(extractCellPrimitive(row.getCell(colMap.keluar).value))
            : 0;
          const minStok = colMap.minStok
            ? Number(extractCellPrimitive(row.getCell(colMap.minStok).value))
            : undefined;
          const keterangan = colMap.keterangan
            ? String(extractCellPrimitive(row.getCell(colMap.keterangan).value)).trim()
            : undefined;

          parsed.push({
            no: Number.isFinite(noVal) ? noVal : undefined,
            kategori: kategori || 'Item Baru / Tambahan',
            namaBarang: nama,
            isiPerSat: Number.isFinite(isiVal) && isiVal > 0 ? isiVal : 1,
            satHitung: satHitung || 'pack',
            stokAwal: Number.isFinite(stokAwal) ? stokAwal : 0,
            masuk: Number.isFinite(masuk) ? masuk : 0,
            keluar: Number.isFinite(keluar) ? keluar : 0,
            minStok: minStok !== undefined && Number.isFinite(minStok) ? minStok : undefined,
            keterangan,
          });
        });
        if (parsed.length > 0) return parsed;
      }
    }
  } catch {
    // Fall through to SheetJS parser
  }

  const wb = XLSX.read(buffer, { type: 'array' });
  const firstSheet = wb.Sheets[wb.SheetNames[0]];
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(firstSheet, { header: 1 });

  let headerIdx = -1;
  const idxMap: Record<string, number> = {};
  for (let r = 0; r < matrix.length; r++) {
    const row = matrix[r] || [];
    for (let c = 0; c < row.length; c++) {
      const text = String(row[c] ?? '').trim().toUpperCase();
      if (text === 'NO') idxMap.no = c;
      if (text.includes('KATEGORI')) idxMap.kategori = c;
      if (text.includes('NAMA BARANG')) idxMap.namaBarang = c;
      if (text.includes('ISI')) idxMap.isiPerSat = c;
      if (text.includes('SAT HITUNG') || text.includes('SAT. HITUNG')) idxMap.satHitung = c;
      if (text === 'AWAL' || text.includes('STOK AWAL')) idxMap.stokAwal = c;
      if (text.includes('MASUK')) idxMap.masuk = c;
      if (text.includes('KELUAR')) idxMap.keluar = c;
      if (text.includes('BATAS MIN') || text.includes('MIN STOK')) idxMap.minStok = c;
      if (text.includes('KETERANGAN')) idxMap.keterangan = c;
    }
    if (
      idxMap.namaBarang !== undefined &&
      (idxMap.stokAwal !== undefined || idxMap.kategori !== undefined || idxMap.no !== undefined)
    ) {
      headerIdx = r;
      break;
    }
    Object.keys(idxMap).forEach((k) => delete idxMap[k]);
  }

  if (headerIdx === -1) {
    throw new Error('Header kolom "NAMA BARANG" tidak ditemukan dalam file Excel/WPS.');
  }

  const rows: ParsedExcelRow[] = [];
  for (let r = headerIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const nama = String(row[idxMap.namaBarang] ?? '').trim();
    if (!nama || nama.toUpperCase().includes('TOTAL KESELURUHAN')) continue;

    rows.push({
      no: idxMap.no !== undefined ? Number(row[idxMap.no]) : undefined,
      kategori:
        idxMap.kategori !== undefined
          ? String(row[idxMap.kategori] ?? 'Item Baru / Tambahan').trim()
          : 'Item Baru / Tambahan',
      namaBarang: nama,
      isiPerSat:
        idxMap.isiPerSat !== undefined && Number(row[idxMap.isiPerSat]) > 0
          ? Number(row[idxMap.isiPerSat])
          : 1,
      satHitung:
        idxMap.satHitung !== undefined
          ? String(row[idxMap.satHitung] ?? 'pack').trim()
          : 'pack',
      stokAwal: idxMap.stokAwal !== undefined ? Number(row[idxMap.stokAwal]) || 0 : 0,
      masuk: idxMap.masuk !== undefined ? Number(row[idxMap.masuk]) || 0 : 0,
      keluar: idxMap.keluar !== undefined ? Number(row[idxMap.keluar]) || 0 : 0,
      minStok:
        idxMap.minStok !== undefined && Number.isFinite(Number(row[idxMap.minStok]))
          ? Number(row[idxMap.minStok])
          : undefined,
      keterangan:
        idxMap.keterangan !== undefined ? String(row[idxMap.keterangan] ?? '').trim() : undefined,
    });
  }

  return rows;
}

export async function buildOrderFormExcelBuffer(
  form: OrderFormState,
  userId: string,
  format: 'xlsx' | 'xls'
): Promise<GeneratedWorkbookBinary> {
  const kitchenRows = form.rows.filter((r) => r.selected && r.section === 'KITCHEN');
  const floorRows = form.rows.filter((r) => r.selected && r.section === 'FLOOR');

  if (format === 'xls') {
    const brandText = `${form.brandName} ${form.brandSub} ${form.brandCode ? `(${form.brandCode})` : ''}`.trim();
    const styles: SmlStyleDef[] = [
      { id: 'title', fontColor: '#0F172A', fontSize: 15, bold: true, hAlign: 'Center' },
      { id: 'metaL', fontColor: '#1E293B', fontSize: 11, bold: true, hAlign: 'Left' },
      { id: 'metaR', fontColor: '#993D28', fontSize: 11, bold: true, hAlign: 'Right' },
      { id: 'spacer', hAlign: 'Left' },
      { id: 'hdr', bg: '#F1F5F9', fontColor: '#0F172A', fontSize: 11, bold: true, hAlign: 'Center', borderColor: '#334155' },
      { id: 'sec', bg: '#F8FAFC', fontColor: '#0F172A', fontSize: 11, bold: true, hAlign: 'Center', borderColor: '#334155' },
      { id: 'cellC', fontColor: '#0F172A', hAlign: 'Center', borderColor: '#334155', numFmt: 'General' },
      { id: 'cellL', fontColor: '#0F172A', hAlign: 'Left', wrapText: true, borderColor: '#334155' },
      { id: 'signLbl', fontColor: '#0F172A', fontSize: 11, hAlign: 'Center' },
      { id: 'signName', fontColor: '#0F172A', fontSize: 11.5, bold: true, hAlign: 'Center' },
    ];
    const toSectionRows = (label: string, secRows: typeof kitchenRows): SmlRowDef[] => [
      { height: 22, cells: [{ mergeAcross: 4, styleId: 'sec', type: 'String', value: label }] },
      ...secRows.map((r, idx) => {
        const numVal = Number(r.jumlah);
        const isNum = Number.isFinite(numVal) && r.jumlah.trim() !== '';
        return {
          height: 20,
          cells: [
            { styleId: 'cellC', type: 'Number' as const, value: idx + 1 },
            { styleId: 'cellL', type: 'String' as const, value: r.namaBarang },
            { styleId: 'cellC', type: (isNum ? 'Number' : 'String') as 'Number' | 'String', value: isNum ? numVal : r.jumlah },
            { styleId: 'cellC', type: 'String' as const, value: r.unit },
            { styleId: 'cellC', type: 'String' as const, value: r.keterangan },
          ],
        };
      }),
    ];
    const xmlRows: SmlRowDef[] = [
      { height: 30, cells: [{ mergeAcross: 4, styleId: 'title', type: 'String', value: form.title || 'FORM ORDER BARANG' }] },
      {
        height: 22,
        cells: [
          { colIndex: 2, mergeAcross: 1, styleId: 'metaL', type: 'String', value: `Tanggal Order : ${form.tanggalOrder}` },
          { colIndex: 4, mergeAcross: 1, styleId: 'metaR', type: 'String', value: brandText },
        ],
      },
      { height: 8, cells: [{ styleId: 'spacer', type: 'String', value: '' }] },
      {
        height: 24,
        cells: ['No', 'Nama Barang', 'Jumlah', 'Unit', 'Keterangan'].map((h) => ({
          styleId: 'hdr',
          type: 'String' as const,
          value: h,
        })),
      },
      ...toSectionRows('KITCHEN', kitchenRows),
      {
        height: 18,
        cells: [0, 1, 2, 3, 4].map(() => ({ styleId: 'cellC', type: 'String' as const, value: '' })),
      },
      ...toSectionRows('FLOOR', floorRows),
      { height: 14, cells: [{ styleId: 'spacer', type: 'String', value: '' }] },
      { height: 20, cells: [{ colIndex: 4, mergeAcross: 1, styleId: 'signLbl', type: 'String', value: 'Dipesan Oleh,' }] },
      { height: 18, cells: [{ styleId: 'spacer', type: 'String', value: '' }] },
      { height: 22, cells: [{ colIndex: 4, mergeAcross: 1, styleId: 'signName', type: 'String', value: form.dipesanOleh || userId }] },
    ];
    return {
      bytes: buildSpreadsheetMlBytes({
        sheetName: 'FORM ORDER BARANG',
        colWidths: [7, 32, 12, 16, 26],
        styles,
        rows: xmlRows,
      }),
      mimeType: MIME_XLS,
      extension: 'xls',
    };
  }

  const workbook = new ExcelJS.Workbook();
  workbook.creator = userId;
  workbook.created = new Date();
  const sheet = workbook.addWorksheet('FORM ORDER BARANG');

  sheet.columns = [
    { key: 'no', width: 7 },
    { key: 'nama', width: 32 },
    { key: 'jumlah', width: 12 },
    { key: 'unit', width: 16 },
    { key: 'ket', width: 26 },
  ];

  // Title Row
  sheet.mergeCells('A1:E1');
  const titleCell = sheet.getCell('A1');
  titleCell.value = form.title || 'FORM ORDER BARANG';
  titleCell.font = { name: 'Calibri', size: 16, bold: true, color: { argb: 'FF0F172A' } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
  sheet.getRow(1).height = 30;

  // Meta Row
  sheet.getCell('B2').value = `Tanggal Order : ${form.tanggalOrder}`;
  sheet.getCell('B2').font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF1E293B' } };
  sheet.mergeCells('D2:E2');
  sheet.getCell('D2').value = `${form.brandName} ${form.brandSub} ${form.brandCode ? `(${form.brandCode})` : ''}`.trim();
  sheet.getCell('D2').font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF993D28' } };
  sheet.getCell('D2').alignment = { vertical: 'middle', horizontal: 'right' };
  sheet.getRow(2).height = 22;

  sheet.getRow(3).height = 8;

  // Header Row (row 4)
  const headers = ['No', 'Nama Barang', 'Jumlah', 'Unit', 'Keterangan'];
  const headerRow = sheet.getRow(4);
  headerRow.height = 24;
  headers.forEach((h, i) => {
    const cell = headerRow.getCell(i + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF334155' } },
      left: { style: 'thin', color: { argb: 'FF334155' } },
      bottom: { style: 'thin', color: { argb: 'FF334155' } },
      right: { style: 'thin', color: { argb: 'FF334155' } },
    };
  });

  let curRow = 5;

  function appendSection(label: string, sectionRows: typeof kitchenRows) {
    sheet.mergeCells(`A${curRow}:E${curRow}`);
    const secRow = sheet.getRow(curRow);
    secRow.height = 22;
    const secCell = secRow.getCell(1);
    secCell.value = label;
    secCell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
    secCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
    secCell.alignment = { vertical: 'middle', horizontal: 'center' };
    for (let c = 1; c <= 5; c++) {
      secRow.getCell(c).border = {
        top: { style: 'thin', color: { argb: 'FF334155' } },
        left: { style: 'thin', color: { argb: 'FF334155' } },
        bottom: { style: 'thin', color: { argb: 'FF334155' } },
        right: { style: 'thin', color: { argb: 'FF334155' } },
      };
    }
    curRow += 1;

    sectionRows.forEach((r, idx) => {
      const row = sheet.getRow(curRow);
      row.height = 20;
      const numVal = Number(r.jumlah);
      row.getCell(1).value = idx + 1;
      row.getCell(2).value = r.namaBarang;
      row.getCell(3).value = Number.isFinite(numVal) && r.jumlah.trim() !== '' ? numVal : r.jumlah;
      row.getCell(4).value = r.unit;
      row.getCell(5).value = r.keterangan;

      for (let c = 1; c <= 5; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Calibri', size: 10.5, color: { argb: 'FF0F172A' } };
        cell.alignment = {
          vertical: 'middle',
          horizontal: c === 2 ? 'left' : 'center',
        };
        cell.border = {
          top: { style: 'thin', color: { argb: 'FF334155' } },
          left: { style: 'thin', color: { argb: 'FF334155' } },
          bottom: { style: 'thin', color: { argb: 'FF334155' } },
          right: { style: 'thin', color: { argb: 'FF334155' } },
        };
      }
      curRow += 1;
    });
  }

  appendSection('KITCHEN', kitchenRows);

  // Blank separator row
  const sepRow = sheet.getRow(curRow);
  sepRow.height = 18;
  for (let c = 1; c <= 5; c++) {
    sepRow.getCell(c).border = {
      top: { style: 'thin', color: { argb: 'FF334155' } },
      left: { style: 'thin', color: { argb: 'FF334155' } },
      bottom: { style: 'thin', color: { argb: 'FF334155' } },
      right: { style: 'thin', color: { argb: 'FF334155' } },
    };
  }
  curRow += 1;

  appendSection('FLOOR', floorRows);

  // Sign-off footer
  curRow += 1;
  sheet.mergeCells(`D${curRow}:E${curRow}`);
  const dipesanLabel = sheet.getCell(`D${curRow}`);
  dipesanLabel.value = 'Dipesan Oleh,';
  dipesanLabel.font = { name: 'Calibri', size: 11, color: { argb: 'FF0F172A' } };
  dipesanLabel.alignment = { vertical: 'middle', horizontal: 'center' };

  curRow += 2;
  sheet.mergeCells(`D${curRow}:E${curRow}`);
  const dipesanName = sheet.getCell(`D${curRow}`);
  dipesanName.value = form.dipesanOleh || userId;
  dipesanName.font = { name: 'Calibri', size: 11.5, bold: true, color: { argb: 'FF0F172A' } };
  dipesanName.alignment = { vertical: 'middle', horizontal: 'center' };

  const buffer = await workbook.xlsx.writeBuffer();
  return {
    bytes: new Uint8Array(buffer),
    mimeType: MIME_XLSX,
    extension: 'xlsx',
  };
}

export async function exportOrderFormToExcel(
  form: OrderFormState,
  userId: string,
  format: 'xlsx' | 'xls'
): Promise<void> {
  const dateStamp = new Date().toISOString().slice(0, 10);
  const built = await buildOrderFormExcelBuffer(form, userId, format);
  const blob = bytesToBlob(built.bytes, built.mimeType);
  await downloadBlob(blob, `FORM_ORDER_BARANG_${dateStamp}.${built.extension}`, built.mimeType);
}

export async function buildPrepFormExcelBuffer(
  data: PrepSheetData,
  userId: string,
  format: 'xlsx' | 'xls'
): Promise<GeneratedWorkbookBinary> {
  const minRows = Math.max(20, data.rows.length);

  if (format === 'xls') {
    const styles: SmlStyleDef[] = [
      { id: 'shade', bg: '#D9DBDE', fontColor: '#0F172A', fontSize: 12, bold: true, hAlign: 'Center', borderColor: '#1E293B' },
      { id: 'spacer', hAlign: 'Left' },
      { id: 'metaL', fontColor: '#0F172A', fontSize: 11, bold: true, hAlign: 'Left' },
      { id: 'metaV', fontColor: '#0F172A', fontSize: 11, hAlign: 'Left' },
      { id: 'hdr', bg: '#D9DBDE', fontColor: '#0F172A', fontSize: 11, bold: true, hAlign: 'Center', borderColor: '#1E293B' },
      { id: 'cellC', fontColor: '#0F172A', hAlign: 'Center', borderColor: '#334155', numFmt: 'General' },
      { id: 'cellL', fontColor: '#0F172A', hAlign: 'Left', wrapText: true, borderColor: '#334155' },
      { id: 'sumRow', bg: '#D9DBDE', fontColor: '#0F172A', bold: true, hAlign: 'Center', borderColor: '#1E293B' },
      { id: 'note', fontColor: '#0F172A', fontSize: 11, bold: true, hAlign: 'Left' },
    ];
    const xmlRows: SmlRowDef[] = [
      { height: 28, cells: [{ mergeAcross: 3, styleId: 'shade', type: 'String', value: 'FORM PREPAREAN DAPUR — MASTER STOK GUDANG CENTRAL' }] },
      { height: 8, cells: [{ styleId: 'spacer', type: 'String', value: '' }] },
      ...[
        ['Divisi', data.divisi || '-'],
        ['Tanggal', data.tanggal || '-'],
        ['Nama Menu', data.namaMenu || '-'],
        ['Nama', data.nama || '-'],
      ].map(([lbl, val]) => ({
        height: 20,
        cells: [
          { colIndex: 2, styleId: 'metaL', type: 'String' as const, value: `${lbl} :` },
          { colIndex: 3, mergeAcross: 1, styleId: 'metaV', type: 'String' as const, value: val },
        ],
      })),
      { height: 10, cells: [{ styleId: 'spacer', type: 'String', value: '' }] },
      {
        height: 24,
        cells: ['No.', 'Nama Bahan', 'Qty', 'Unit'].map((h) => ({
          styleId: 'hdr',
          type: 'String' as const,
          value: h,
        })),
      },
    ];
    for (let i = 0; i < minRows; i++) {
      const item = data.rows[i];
      const numQty = item?.qty ? Number(item.qty.replace(',', '.')) : NaN;
      const isNum = Boolean(item?.qty && Number.isFinite(numQty) && !item.qty.includes(' '));
      xmlRows.push({
        height: 20,
        cells: [
          { styleId: 'cellC', type: 'Number', value: i + 1 },
          { styleId: 'cellL', type: 'String', value: item?.namaBahan || '' },
          { styleId: 'cellC', type: isNum ? 'Number' : 'String', value: isNum ? numQty : item?.qty || '' },
          { styleId: 'cellC', type: 'String', value: item?.unit || '' },
        ],
      });
    }
    for (const [lbl, val] of [
      ['Total hasil akhir (gramasi total)', data.totalHasilAkhir || ''],
      ['Total pack', data.totalPack || ''],
      ['Gramasi per pack', data.gramasiPerPack || ''],
    ]) {
      xmlRows.push({
        height: 22,
        cells: [
          { styleId: 'sumRow', type: 'String', value: '' },
          { styleId: 'sumRow', type: 'String', value: lbl },
          { mergeAcross: 1, styleId: 'sumRow', type: 'String', value: val },
        ],
      });
    }
    xmlRows.push({ height: 10, cells: [{ styleId: 'spacer', type: 'String', value: '' }] });
    xmlRows.push({
      height: 20,
      cells: [{ colIndex: 2, mergeAcross: 2, styleId: 'note', type: 'String', value: `Note : ${data.note || ''}` }],
    });
    return {
      bytes: buildSpreadsheetMlBytes({
        sheetName: 'FORM PREPAREAN',
        colWidths: [10, 34, 18, 18],
        styles,
        rows: xmlRows,
      }),
      mimeType: MIME_XLS,
      extension: 'xls',
    };
  }

  const workbook = new ExcelJS.Workbook();
  workbook.creator = userId;
  workbook.created = new Date();
  const sheet = workbook.addWorksheet('FORM PREPAREAN');

  sheet.columns = [
    { key: 'no', width: 10 },
    { key: 'namaBahan', width: 34 },
    { key: 'qty', width: 18 },
    { key: 'unit', width: 18 },
  ];

  // Row 1: Top Shaded Box
  sheet.mergeCells('A1:D1');
  const topCell = sheet.getCell('A1');
  topCell.value = 'FORM PREPAREAN DAPUR — MASTER STOK GUDANG CENTRAL';
  topCell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FF0F172A' } };
  topCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9DBDE' } };
  topCell.alignment = { vertical: 'middle', horizontal: 'center' };
  for (let c = 1; c <= 4; c++) {
    sheet.getRow(1).getCell(c).border = {
      top: { style: 'thin', color: { argb: 'FF1E293B' } },
      left: { style: 'thin', color: { argb: 'FF1E293B' } },
      bottom: { style: 'thin', color: { argb: 'FF1E293B' } },
      right: { style: 'thin', color: { argb: 'FF1E293B' } },
    };
  }
  sheet.getRow(1).height = 28;

  sheet.getRow(2).height = 8;

  // Rows 3..6: Divisi, Tanggal, Nama Menu, Nama
  const meta: Array<[string, string]> = [
    ['Divisi', data.divisi || '-'],
    ['Tanggal', data.tanggal || '-'],
    ['Nama Menu', data.namaMenu || '-'],
    ['Nama', data.nama || '-'],
  ];
  meta.forEach(([label, val], idx) => {
    const r = 3 + idx;
    const row = sheet.getRow(r);
    row.height = 20;
    row.getCell(2).value = `${label} :`;
    row.getCell(2).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
    sheet.mergeCells(`C${r}:D${r}`);
    row.getCell(3).value = val;
    row.getCell(3).font = { name: 'Calibri', size: 11, color: { argb: 'FF0F172A' } };
  });

  sheet.getRow(7).height = 10;

  // Row 8: Table Headers
  const headers = ['No.', 'Nama Bahan', 'Qty', 'Unit'];
  const headerRow = sheet.getRow(8);
  headerRow.height = 24;
  headers.forEach((h, i) => {
    const cell = headerRow.getCell(i + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9DBDE' } };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF1E293B' } },
      left: { style: 'thin', color: { argb: 'FF1E293B' } },
      bottom: { style: 'thin', color: { argb: 'FF1E293B' } },
      right: { style: 'thin', color: { argb: 'FF1E293B' } },
    };
  });

  // Rows 9..28+ (1..20+)
  let curRow = 9;
  for (let i = 0; i < minRows; i++) {
    const item = data.rows[i];
    const row = sheet.getRow(curRow);
    row.height = 20;
    row.getCell(1).value = i + 1;
    row.getCell(2).value = item?.namaBahan || '';
    const numQty = item?.qty ? Number(item.qty.replace(',', '.')) : NaN;
    row.getCell(3).value =
      item?.qty && Number.isFinite(numQty) && !item.qty.includes(' ') ? numQty : item?.qty || '';
    row.getCell(4).value = item?.unit || '';

    for (let c = 1; c <= 4; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10.5, color: { argb: 'FF0F172A' } };
      cell.alignment = { vertical: 'middle', horizontal: c === 2 ? 'left' : 'center' };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF334155' } },
        left: { style: 'thin', color: { argb: 'FF334155' } },
        bottom: { style: 'thin', color: { argb: 'FF334155' } },
        right: { style: 'thin', color: { argb: 'FF334155' } },
      };
    }
    curRow += 1;
  }

  // Bottom 3 Shaded Summary Rows
  const summaryRows: Array<[string, string]> = [
    ['Total hasil akhir (gramasi total)', data.totalHasilAkhir || ''],
    ['Total pack', data.totalPack || ''],
    ['Gramasi per pack', data.gramasiPerPack || ''],
  ];

  summaryRows.forEach(([label, val]) => {
    const row = sheet.getRow(curRow);
    row.height = 22;
    row.getCell(1).value = '';
    row.getCell(2).value = label;
    sheet.mergeCells(`C${curRow}:D${curRow}`);
    row.getCell(3).value = val;

    for (let c = 1; c <= 4; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9DBDE' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF1E293B' } },
        left: { style: 'thin', color: { argb: 'FF1E293B' } },
        bottom: { style: 'thin', color: { argb: 'FF1E293B' } },
        right: { style: 'thin', color: { argb: 'FF1E293B' } },
      };
    }
    curRow += 1;
  });

  // Note :
  curRow += 1;
  sheet.mergeCells(`B${curRow}:D${curRow}`);
  const noteCell = sheet.getCell(`B${curRow}`);
  noteCell.value = `Note : ${data.note || ''}`;
  noteCell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };

  const buffer = await workbook.xlsx.writeBuffer();
  return {
    bytes: new Uint8Array(buffer),
    mimeType: MIME_XLSX,
    extension: 'xlsx',
  };
}

export async function exportPrepFormToExcel(
  data: PrepSheetData,
  userId: string,
  format: 'xlsx' | 'xls'
): Promise<void> {
  const dateStamp = new Date().toISOString().slice(0, 10);
  const built = await buildPrepFormExcelBuffer(data, userId, format);
  const blob = bytesToBlob(built.bytes, built.mimeType);
  await downloadBlob(blob, `PREPAREAN_DAPUR_${dateStamp}.${built.extension}`, built.mimeType);
}
