import { PrepSheetData } from '../types/inventory';
import { triggerUniversalDownload } from './mobileDownload';

export type ImageRowTone = 'default' | 'alt' | 'empty' | 'negative' | 'low';

export interface ReportImageRow {
  cells: string[];
  tone?: ImageRowTone;
}

export interface ReportImageOptions {
  title: string;
  subtitle: string;
  headers: string[];
  rows: ReportImageRow[];
  footerCells?: string[];
  colAligns?: Array<'left' | 'center' | 'right'>;
  fileNameBase: string;
  format: 'png' | 'jpg';
}

export async function exportReportAsImage(options: ReportImageOptions): Promise<void> {
  const {
    title,
    subtitle,
    headers,
    rows,
    footerCells,
    colAligns,
    fileNameBase,
    format,
  } = options;

  const scale = 2;
  const paddingX = 28;
  const paddingY = 24;
  const headerBannerH = 68;
  const tableHeaderH = 36;
  const rowH = 30;
  const footerH = footerCells ? 34 : 0;
  const watermarkH = 26;

  // Measure column widths automatically from content
  const measureCanvas = document.createElement('canvas');
  const mCtx = measureCanvas.getContext('2d');
  if (!mCtx) return;

  mCtx.font = 'bold 12px "Plus Jakarta Sans", system-ui, sans-serif';
  const colWidths = headers.map((h, colIdx) => {
    let maxW = mCtx.measureText(h).width + 26;
    mCtx.font = '12px "Manrope", system-ui, sans-serif';
    for (const r of rows) {
      const txt = String(r.cells[colIdx] ?? '');
      const w = mCtx.measureText(txt).width + 24;
      if (w > maxW) maxW = w;
    }
    if (footerCells && footerCells[colIdx]) {
      mCtx.font = 'bold 12px "Manrope", system-ui, sans-serif';
      const w = mCtx.measureText(footerCells[colIdx]).width + 26;
      if (w > maxW) maxW = w;
    }
    return Math.min(Math.max(maxW, 64), 320);
  });

  const tableWidth = colWidths.reduce((a, b) => a + b, 0);
  const totalWidth = Math.max(tableWidth + paddingX * 2, 720);
  // Stretch columns proportionally if total table width is narrower than min width
  const extraSpace = totalWidth - paddingX * 2 - tableWidth;
  if (extraSpace > 0 && colWidths.length > 0) {
    const perCol = extraSpace / colWidths.length;
    for (let i = 0; i < colWidths.length; i++) colWidths[i] += perCol;
  }

  const totalHeight =
    paddingY * 2 +
    headerBannerH +
    tableHeaderH +
    Math.max(rows.length, 1) * rowH +
    footerH +
    watermarkH;

  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(totalWidth * scale);
  canvas.height = Math.ceil(totalHeight * scale);
  const ctx = canvas.getContext('2d');
  if (!ctx) return;

  ctx.scale(scale, scale);

  // White canvas background
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, totalWidth, totalHeight);

  // Title Banner (#1B365D)
  ctx.fillStyle = '#1B365D';
  ctx.fillRect(paddingX, paddingY, totalWidth - paddingX * 2, headerBannerH);

  ctx.fillStyle = '#FFFFFF';
  ctx.font = 'bold 16px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.textBaseline = 'middle';
  ctx.textAlign = 'left';
  ctx.fillText(title, paddingX + 16, paddingY + 24);

  ctx.fillStyle = '#CBD5E1';
  ctx.font = '12px "Manrope", system-ui, sans-serif';
  ctx.fillText(subtitle, paddingX + 16, paddingY + 48);

  let y = paddingY + headerBannerH + 8;

  // Table Header Row
  ctx.fillStyle = '#24467A';
  ctx.fillRect(paddingX, y, totalWidth - paddingX * 2, tableHeaderH);

  let x = paddingX;
  headers.forEach((h, i) => {
    const w = colWidths[i];
    const align = colAligns?.[i] || 'left';
    ctx.fillStyle = '#FFFFFF';
    ctx.font = 'bold 11.5px "Plus Jakarta Sans", system-ui, sans-serif';
    ctx.textAlign = align;
    const textX = align === 'right' ? x + w - 10 : align === 'center' ? x + w / 2 : x + 10;
    ctx.fillText(h, textX, y + tableHeaderH / 2, w - 16);

    ctx.strokeStyle = '#335994';
    ctx.lineWidth = 1;
    ctx.strokeRect(x, y, w, tableHeaderH);
    x += w;
  });

  y += tableHeaderH;

  // Data Rows
  if (rows.length === 0) {
    ctx.fillStyle = '#F8FAFC';
    ctx.fillRect(paddingX, y, totalWidth - paddingX * 2, rowH);
    ctx.fillStyle = '#64748B';
    ctx.font = '12px "Manrope", system-ui, sans-serif';
    ctx.textAlign = 'center';
    ctx.fillText('Tidak ada data untuk ditampilkan', totalWidth / 2, y + rowH / 2);
    y += rowH;
  } else {
    rows.forEach((row, rIdx) => {
      let bg = rIdx % 2 === 1 ? '#F0F6FF' : '#FFFFFF';
      let textColor = '#0F172A';
      if (row.tone === 'empty') {
        bg = '#FEF08A';
        textColor = '#713F12';
      } else if (row.tone === 'negative') {
        bg = '#FECDD3';
        textColor = '#881337';
      } else if (row.tone === 'low') {
        bg = '#FFEDD5';
        textColor = '#9A3412';
      }

      ctx.fillStyle = bg;
      ctx.fillRect(paddingX, y, totalWidth - paddingX * 2, rowH);

      let cx = paddingX;
      row.cells.forEach((cellVal, cIdx) => {
        const w = colWidths[cIdx];
        const align = colAligns?.[cIdx] || 'left';
        ctx.fillStyle = textColor;
        ctx.font =
          row.tone && row.tone !== 'default' && row.tone !== 'alt'
            ? 'bold 11.5px "Manrope", system-ui, sans-serif'
            : '11.5px "Manrope", system-ui, sans-serif';
        ctx.textAlign = align;
        const textX =
          align === 'right' ? cx + w - 10 : align === 'center' ? cx + w / 2 : cx + 10;
        ctx.fillText(String(cellVal ?? ''), textX, y + rowH / 2, w - 16);

        ctx.strokeStyle = '#CBD5E1';
        ctx.lineWidth = 1;
        ctx.strokeRect(cx, y, w, rowH);
        cx += w;
      });
      y += rowH;
    });
  }

  // Footer Row
  if (footerCells) {
    ctx.fillStyle = '#1B365D';
    ctx.fillRect(paddingX, y, totalWidth - paddingX * 2, footerH);
    let fx = paddingX;
    footerCells.forEach((val, cIdx) => {
      const w = colWidths[cIdx];
      const align = colAligns?.[cIdx] || 'left';
      ctx.fillStyle = '#FFFFFF';
      ctx.font = 'bold 12px "Plus Jakarta Sans", system-ui, sans-serif';
      ctx.textAlign = align;
      const textX =
        align === 'right' ? fx + w - 10 : align === 'center' ? fx + w / 2 : fx + 10;
      ctx.fillText(String(val ?? ''), textX, y + footerH / 2, w - 16);

      ctx.strokeStyle = '#335994';
      ctx.lineWidth = 1;
      ctx.strokeRect(fx, y, w, footerH);
      fx += w;
    });
    y += footerH;
  }

  // Subtle Timestamp Footer
  ctx.fillStyle = '#64748B';
  ctx.font = '10.5px "Manrope", system-ui, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText(
    `MASTER STOK GUDANG CENTRAL · Siap kirim WhatsApp · ${new Date().toLocaleString('id-ID')}`,
    paddingX,
    y + 16
  );

  const dateStamp = new Date().toISOString().slice(0, 10);
  const mime = format === 'jpg' ? 'image/jpeg' : 'image/png';
  const ext = format === 'jpg' ? 'jpg' : 'png';
  const dataUrl = canvas.toDataURL(mime, 0.95);
  await triggerUniversalDownload({
    dataUrl,
    filename: `${fileNameBase}_${dateStamp}.${ext}`,
    mimeType: mime,
  });
}

export async function downloadTextFile(content: string, fileNameBase: string): Promise<void> {
  const dateStamp = new Date().toISOString().slice(0, 10);
  await triggerUniversalDownload({
    text: content,
    filename: `${fileNameBase}_${dateStamp}.txt`,
    mimeType: 'text/plain;charset=utf-8',
  });
}

export interface OrderImageSectionData {
  tanggalOrder: string;
  title: string;
  brandName: string;
  brandSub: string;
  brandCode: string;
  dipesanOleh: string;
  kitchenRows: Array<{ no: string; namaBarang: string; jumlah: string; unit: string; keterangan: string }>;
  floorRows: Array<{ no: string; namaBarang: string; jumlah: string; unit: string; keterangan: string }>;
  fileNameBase: string;
  format: 'png' | 'jpg';
}

export async function exportOrderFormAsImage(data: OrderImageSectionData): Promise<void> {
  const scale = 2;
  const paddingX = 36;
  const paddingY = 30;
  const colWidths = [46, 250, 90, 120, 210];
  const tableWidth = colWidths.reduce((a, b) => a + b, 0); // 716
  const totalWidth = tableWidth + paddingX * 2; // 788

  const titleAreaH = 104;
  const tableHeaderH = 30;
  const sectionH = 26;
  const rowH = 26;
  const blankBetweenSections = rowH;
  const extraBlankBottom = 2 * rowH;
  const signOffH = 92;

  const kitchenCount = Math.max(data.kitchenRows.length, 1);
  const floorCount = Math.max(data.floorRows.length, 1);

  const tableBodyH =
    tableHeaderH +
    sectionH +
    kitchenCount * rowH +
    blankBetweenSections +
    sectionH +
    floorCount * rowH +
    extraBlankBottom;

  const totalHeight = paddingY * 2 + titleAreaH + tableBodyH + signOffH;

  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(totalWidth * scale);
  canvas.height = Math.ceil(totalHeight * scale);
  const ctx = canvas.getContext('2d');
  if (!ctx) return;

  ctx.scale(scale, scale);

  // Clean crisp paper-white background
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, totalWidth, totalHeight);

  // Main Title: FORM ORDER BARANG
  ctx.fillStyle = '#0F172A';
  ctx.font = 'bold 24px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillText(data.title || 'FORM ORDER BARANG', totalWidth / 2, paddingY + 18);

  // Tanggal Order (left/middle)
  ctx.font = '14px "Manrope", system-ui, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillStyle = '#1E293B';
  ctx.fillText('Tanggal Order', paddingX + 46, paddingY + 72);
  ctx.font = '600 14px "Manrope", system-ui, sans-serif';
  ctx.fillText(data.tanggalOrder, paddingX + 188, paddingY + 72);

  // Brand Mark top-right (AMAH kopitown 26)
  const brandX = totalWidth - paddingX - 110;
  ctx.fillStyle = '#993D28';
  ctx.font = 'bold 26px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.textAlign = 'center';
  ctx.fillText(data.brandName || 'AMAH', brandX, paddingY + 66);

  ctx.font = 'italic 600 13px "Manrope", system-ui, sans-serif';
  ctx.fillText(data.brandSub || 'kopitown', brandX, paddingY + 86);

  if (data.brandCode) {
    ctx.fillStyle = '#334155';
    ctx.font = 'bold 12px "Manrope", system-ui, sans-serif';
    ctx.textAlign = 'right';
    ctx.fillText(data.brandCode, totalWidth - paddingX - 2, paddingY + 62);
  }

  const c2d: CanvasRenderingContext2D = ctx;
  let y = paddingY + titleAreaH;
  const borderCol = '#334155';

  // Helper to draw a 5-column row
  function drawGridRow(
    cells: string[],
    aligns: Array<'left' | 'center' | 'right'>,
    opts?: { bold?: boolean; bg?: string; textColor?: string; height?: number }
  ) {
    const h = opts?.height ?? rowH;
    const bg = opts?.bg ?? '#FFFFFF';
    c2d.fillStyle = bg;
    c2d.fillRect(paddingX, y, tableWidth, h);

    let x = paddingX;
    cells.forEach((txt, i) => {
      const w = colWidths[i];
      const align = aligns[i] || 'left';
      c2d.fillStyle = opts?.textColor ?? '#0F172A';
      c2d.font = `${opts?.bold ? 'bold ' : ''}12.5px "Manrope", system-ui, sans-serif`;
      c2d.textAlign = align;
      c2d.textBaseline = 'middle';
      const tx = align === 'center' ? x + w / 2 : align === 'right' ? x + w - 8 : x + 8;
      c2d.fillText(String(txt ?? ''), tx, y + h / 2, w - 14);

      c2d.strokeStyle = borderCol;
      c2d.lineWidth = 1;
      c2d.strokeRect(x, y, w, h);
      x += w;
    });
    y += h;
  }

  // Helper to draw full-width merged section header (KITCHEN / FLOOR)
  function drawSectionRow(label: string) {
    c2d.fillStyle = '#F8FAFC';
    c2d.fillRect(paddingX, y, tableWidth, sectionH);
    c2d.strokeStyle = borderCol;
    c2d.lineWidth = 1;
    c2d.strokeRect(paddingX, y, tableWidth, sectionH);

    c2d.fillStyle = '#0F172A';
    c2d.font = 'bold 13px "Plus Jakarta Sans", system-ui, sans-serif';
    c2d.textAlign = 'center';
    c2d.textBaseline = 'middle';
    c2d.fillText(label, paddingX + tableWidth / 2, y + sectionH / 2);
    y += sectionH;
  }

  // Table Headers
  drawGridRow(
    ['No', 'Nama Barang', 'Jumlah', 'Unit', 'Keterangan'],
    ['center', 'center', 'center', 'center', 'center'],
    { bold: true, bg: '#F1F5F9', height: tableHeaderH }
  );

  // KITCHEN Section
  drawSectionRow('KITCHEN');
  if (data.kitchenRows.length === 0) {
    drawGridRow(['-', 'Belum ada item Kitchen', '', '', ''], ['center', 'left', 'center', 'center', 'center']);
  } else {
    data.kitchenRows.forEach((r) => {
      const ketUpper = r.keterangan.trim().toUpperCase();
      drawGridRow(
        [r.no, r.namaBarang, r.jumlah, r.unit, r.keterangan],
        ['center', 'left', 'center', 'center', 'center'],
        {
          bg: ketUpper === 'X' ? '#FFF1F2' : '#FFFFFF',
          textColor: ketUpper === 'X' ? '#9F1239' : '#0F172A',
        }
      );
    });
  }

  // Blank separator row (matches paper form)
  drawGridRow(['', '', '', '', ''], ['center', 'left', 'center', 'center', 'center']);

  // FLOOR Section
  drawSectionRow('FLOOR');
  if (data.floorRows.length === 0) {
    drawGridRow(['-', 'Belum ada item Floor', '', '', ''], ['center', 'left', 'center', 'center', 'center']);
  } else {
    data.floorRows.forEach((r) => {
      const ketUpper = r.keterangan.trim().toUpperCase();
      drawGridRow(
        [r.no, r.namaBarang, r.jumlah, r.unit, r.keterangan],
        ['center', 'left', 'center', 'center', 'center'],
        {
          bg: ketUpper === 'X' ? '#FFF1F2' : '#FFFFFF',
          textColor: ketUpper === 'X' ? '#9F1239' : '#0F172A',
        }
      );
    });
  }

  // Two clean bottom blank rows matching form layout
  drawGridRow(['', '', '', '', ''], ['center', 'left', 'center', 'center', 'center']);
  drawGridRow(['', '', '', '', ''], ['center', 'left', 'center', 'center', 'center']);

  // Sign-off footer: Dipesan Oleh, GUSTI
  ctx.fillStyle = '#0F172A';
  ctx.font = '13.5px "Manrope", system-ui, sans-serif';
  ctx.textAlign = 'center';
  const signCenterX = totalWidth - paddingX - 105;
  ctx.fillText('Dipesan Oleh,', signCenterX, y + 26);

  ctx.font = 'bold 14px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.fillText(data.dipesanOleh || '-', signCenterX, y + 72);

  // Subtle timestamp bottom-left
  ctx.fillStyle = '#64748B';
  ctx.font = '10px "Manrope", system-ui, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText(
    `MASTER STOK GUDANG CENTRAL · Siap kirim WhatsApp · ${new Date().toLocaleString('id-ID')}`,
    paddingX,
    y + 76
  );

  const dateStamp = new Date().toISOString().slice(0, 10);
  const mime = data.format === 'jpg' ? 'image/jpeg' : 'image/png';
  const ext = data.format === 'jpg' ? 'jpg' : 'png';
  const dataUrl = canvas.toDataURL(mime, 0.95);
  await triggerUniversalDownload({
    dataUrl,
    filename: `${data.fileNameBase}_${dateStamp}.${ext}`,
    mimeType: mime,
  });
}

export interface MasterStockReportRow {
  tanggal: string;
  namaBarang: string;
  isiSatuan: string;
  awal: string;
  masuk: string;
  keluar: string;
  akhir: string;
  totalGramasi: string;
  status: 'AMAN' | 'MENIPIS' | 'HABIS' | 'MINUS';
}

export interface MasterStockReportImageOptions {
  reportTitle: string;
  printedSubtitle: string;
  totalItemsCount: number;
  totalAllItemsCount: number;
  totalMasukText: string;
  totalKeluarText: string;
  lowOrEmptyCount: number;
  rows: MasterStockReportRow[];
  format: 'png' | 'jpg';
}

export async function exportMasterStockReportImage(
  options: MasterStockReportImageOptions
): Promise<void> {
  const {
    reportTitle,
    printedSubtitle,
    totalItemsCount,
    totalAllItemsCount,
    totalMasukText,
    totalKeluarText,
    lowOrEmptyCount,
    rows,
    format,
  } = options;

  const scale = 2;
  const totalWidth = 1040;
  const paddingX = 28;
  const headerH = 74;
  const tealBarH = 4;
  const kpiH = 62;
  const colHeaderH = 34;
  const rowH = 30;
  const footerH = 60;

  const totalHeight =
    headerH +
    tealBarH +
    kpiH +
    colHeaderH +
    Math.max(rows.length, 1) * rowH +
    footerH;

  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(totalWidth * scale);
  canvas.height = Math.ceil(totalHeight * scale);
  const ctx = canvas.getContext('2d');
  if (!ctx) return;

  ctx.scale(scale, scale);

  // Full white background
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, totalWidth, totalHeight);

  // Dark Navy Header (#0F172A)
  ctx.fillStyle = '#0F172A';
  ctx.fillRect(0, 0, totalWidth, headerH);

  ctx.fillStyle = '#FFFFFF';
  ctx.font = 'bold 21px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.textBaseline = 'middle';
  ctx.textAlign = 'left';
  ctx.fillText(reportTitle, paddingX, 28);

  ctx.fillStyle = '#94A3B8';
  ctx.font = '12px "Manrope", system-ui, sans-serif';
  ctx.fillText(printedSubtitle, paddingX, 52);

  // Teal Accent Bar (#0D9488)
  ctx.fillStyle = '#0D9488';
  ctx.fillRect(0, headerH, totalWidth, tealBarH);

  // KPI Summary Strip
  const kpiY = headerH + tealBarH;
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, kpiY, totalWidth, kpiH);

  const kpiCols = [
    {
      label: 'Total Item',
      value: `${totalAllItemsCount} Barang`,
      color: '#0F172A',
      x: paddingX,
    },
    {
      label: 'Total Masuk',
      value: totalMasukText,
      color: '#059669',
      x: paddingX + 240,
    },
    {
      label: 'Total Keluar',
      value: totalKeluarText,
      color: '#0F172A',
      x: paddingX + 490,
    },
    {
      label: 'Stok Menipis / Habis',
      value: `${lowOrEmptyCount} Item`,
      color: lowOrEmptyCount > 0 ? '#DC2626' : '#059669',
      x: paddingX + 740,
    },
  ];

  kpiCols.forEach((k) => {
    ctx.fillStyle = '#64748B';
    ctx.font = '11px "Manrope", system-ui, sans-serif';
    ctx.textAlign = 'left';
    ctx.fillText(k.label, k.x, kpiY + 20);

    ctx.fillStyle = k.color;
    ctx.font = 'bold 16px "Plus Jakarta Sans", system-ui, sans-serif';
    ctx.fillText(k.value, k.x, kpiY + 42);
  });

  // Divider line below KPI
  ctx.strokeStyle = '#E2E8F0';
  ctx.lineWidth = 1;
  ctx.beginPath();
  ctx.moveTo(paddingX, kpiY + kpiH);
  ctx.lineTo(totalWidth - paddingX, kpiY + kpiH);
  ctx.stroke();

  // Table Columns matching Laporan_Stok_2026-12-01
  const colDefs: Array<{ label: string; width: number; align: 'left' | 'right' | 'center' }> = [
    { label: 'TANGGAL', width: 96, align: 'left' },
    { label: 'NAMA BARANG', width: 205, align: 'left' },
    { label: 'ISI / SATUAN', width: 105, align: 'right' },
    { label: 'AWAL', width: 78, align: 'right' },
    { label: 'MASUK', width: 78, align: 'right' },
    { label: 'KELUAR', width: 78, align: 'right' },
    { label: 'AKHIR', width: 105, align: 'right' },
    { label: 'TOTAL GRAMASI/PORSI', width: 155, align: 'right' },
    { label: 'STATUS', width: 84, align: 'right' },
  ]; // total = 984 + 2*28 = 1040

  let y = kpiY + kpiH;

  // Table Column Header Bar
  ctx.fillStyle = '#F8FAFC';
  ctx.fillRect(0, y, totalWidth, colHeaderH);

  let hx = paddingX;
  colDefs.forEach((c) => {
    ctx.fillStyle = '#475569';
    ctx.font = 'bold 11px "Plus Jakarta Sans", system-ui, sans-serif';
    ctx.textAlign = c.align;
    const tx = c.align === 'right' ? hx + c.width - 6 : c.align === 'center' ? hx + c.width / 2 : hx + 6;
    ctx.fillText(c.label, tx, y + colHeaderH / 2);
    hx += c.width;
  });

  ctx.strokeStyle = '#CBD5E1';
  ctx.beginPath();
  ctx.moveTo(paddingX, y + colHeaderH);
  ctx.lineTo(totalWidth - paddingX, y + colHeaderH);
  ctx.stroke();

  y += colHeaderH;

  // Data Rows
  if (rows.length === 0) {
    ctx.fillStyle = '#64748B';
    ctx.font = '12px "Manrope", system-ui, sans-serif';
    ctx.textAlign = 'center';
    ctx.fillText('Tidak ada data stok barang.', totalWidth / 2, y + rowH / 2);
    y += rowH;
  } else {
    rows.forEach((r, idx) => {
      ctx.fillStyle = idx % 2 === 1 ? '#F8FAFC' : '#FFFFFF';
      ctx.fillRect(0, y, totalWidth, rowH);

      const vals = [
        r.tanggal,
        r.namaBarang,
        r.isiSatuan,
        r.awal,
        r.masuk,
        r.keluar,
        r.akhir,
        r.totalGramasi,
        r.status,
      ];

      let rx = paddingX;
      vals.forEach((val, cIdx) => {
        const c = colDefs[cIdx];
        ctx.textAlign = c.align;
        const tx =
          c.align === 'right' ? rx + c.width - 6 : c.align === 'center' ? rx + c.width / 2 : rx + 6;

        if (cIdx === 0) {
          ctx.fillStyle = '#64748B';
          ctx.font = '11.5px "Manrope", system-ui, sans-serif';
        } else if (cIdx === 1) {
          ctx.fillStyle = '#0F172A';
          ctx.font = '600 12px "Manrope", system-ui, sans-serif';
        } else if (cIdx === 4) {
          ctx.fillStyle = '#059669';
          ctx.font = '600 12px "Manrope", system-ui, sans-serif';
        } else if (cIdx === 5) {
          ctx.fillStyle = '#D97706';
          ctx.font = '600 12px "Manrope", system-ui, sans-serif';
        } else if (cIdx === 6) {
          ctx.fillStyle = '#0F172A';
          ctx.font = 'bold 12px "Manrope", system-ui, sans-serif';
        } else if (cIdx === 8) {
          ctx.fillStyle =
            r.status === 'MINUS'
              ? '#DC2626'
              : r.status === 'HABIS'
              ? '#B45309'
              : r.status === 'MENIPIS'
              ? '#D97706'
              : '#16A34A';
          ctx.font = 'bold 11.5px "Plus Jakarta Sans", system-ui, sans-serif';
        } else {
          ctx.fillStyle = '#334155';
          ctx.font = '12px "Manrope", system-ui, sans-serif';
        }

        ctx.fillText(val, tx, y + rowH / 2, c.width - 10);
        rx += c.width;
      });

      ctx.strokeStyle = '#E2E8F0';
      ctx.beginPath();
      ctx.moveTo(paddingX, y + rowH);
      ctx.lineTo(totalWidth - paddingX, y + rowH);
      ctx.stroke();

      y += rowH;
    });
  }

  // Footer summary
  ctx.fillStyle = '#64748B';
  ctx.font = '11px "Manrope", system-ui, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText(
    `Menampilkan ${totalItemsCount} dari ${totalAllItemsCount} item. Unduh file .XLS / .XLSX untuk data lengkap.`,
    paddingX,
    y + 20
  );

  if (lowOrEmptyCount > 0) {
    ctx.fillStyle = '#DC2626';
    ctx.font = 'bold 11.5px "Manrope", system-ui, sans-serif';
    ctx.fillText(
      `Perhatian: ${lowOrEmptyCount} barang dalam status menipis/habis — segera lakukan pengadaan.`,
      paddingX,
      y + 40
    );
  }

  const dateStamp = new Date().toISOString().slice(0, 10);
  const mime = format === 'jpg' ? 'image/jpeg' : 'image/png';
  const ext = format === 'jpg' ? 'jpg' : 'png';
  const dataUrl = canvas.toDataURL(mime, 0.95);
  await triggerUniversalDownload({
    dataUrl,
    filename: `Laporan_Stok_${dateStamp}.${ext}`,
    mimeType: mime,
  });
}

export async function exportPrepFormAsImage(
  data: PrepSheetData,
  format: 'png' | 'jpg'
): Promise<void> {
  const scale = 2;
  const totalWidth = 794;
  const paddingX = 68;
  const paddingY = 36;
  const contentWidth = totalWidth - paddingX * 2; // 658

  // Columns matching the paper form: No. | Nama Bahan | Qty | Unit
  const colWidths = [88, 224, 173, 173]; // sum = 658
  const topBoxH = 38;
  const metaTopGap = 14;
  const metaLineH = 22;
  const metaBlockH = metaLineH * 4 + 18;
  const headerRowH = 32;
  const rowH = 26;
  const minRows = Math.max(20, data.rows.length);
  const summaryRowH = 28;
  const noteAreaH = 54;

  const totalHeight =
    paddingY * 2 +
    topBoxH +
    metaTopGap +
    metaBlockH +
    headerRowH +
    minRows * rowH +
    summaryRowH * 3 +
    noteAreaH;

  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(totalWidth * scale);
  canvas.height = Math.ceil(totalHeight * scale);
  const ctx = canvas.getContext('2d');
  if (!ctx) return;

  ctx.scale(scale, scale);

  // Crisp paper-white background
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, totalWidth, totalHeight);

  // Top shaded header box matching paper form
  const topBoxY = paddingY;
  ctx.fillStyle = '#E2E4E7';
  ctx.fillRect(paddingX, topBoxY, contentWidth, topBoxH);
  ctx.strokeStyle = '#1E293B';
  ctx.lineWidth = 1.25;
  ctx.strokeRect(paddingX, topBoxY, contentWidth, topBoxH);

  ctx.fillStyle = '#0F172A';
  ctx.font = 'bold 14px "Plus Jakarta Sans", system-ui, sans-serif';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillText('FORM PREPAREAN DAPUR', totalWidth / 2, topBoxY + topBoxH / 2);

  // Metadata lines: Divisi, Tanggal, Nama Menu, Nama
  let y = topBoxY + topBoxH + metaTopGap;
  const labelX = paddingX + colWidths[0] + 6;
  const colonX = paddingX + colWidths[0] + colWidths[1] + 6;
  const valueX = colonX + 18;

  const metaItems: Array<[string, string]> = [
    ['Divisi', data.divisi || '-'],
    ['Tanggal', data.tanggal || '-'],
    ['Nama Menu', data.namaMenu || '-'],
    ['Nama', data.nama || '-'],
  ];

  metaItems.forEach(([label, value]) => {
    ctx.textAlign = 'left';
    ctx.textBaseline = 'middle';
    ctx.fillStyle = '#1E293B';
    ctx.font = 'bold 13px "Manrope", system-ui, sans-serif';
    ctx.fillText(label, labelX, y + metaLineH / 2);
    ctx.fillText(':', colonX, y + metaLineH / 2);

    ctx.font = '600 13px "Manrope", system-ui, sans-serif';
    ctx.fillStyle = '#0F172A';
    ctx.fillText(value, valueX, y + metaLineH / 2, contentWidth - (valueX - paddingX));
    y += metaLineH;
  });

  y += 14;

  // Table Header Row (No. | Nama Bahan | Qty | Unit)
  const headers = ['No.', 'Nama Bahan', 'Qty', 'Unit'];
  ctx.fillStyle = '#D9DBDE';
  ctx.fillRect(paddingX, y, contentWidth, headerRowH);

  let x = paddingX;
  headers.forEach((h, i) => {
    const w = colWidths[i];
    ctx.strokeStyle = '#1E293B';
    ctx.lineWidth = 1.1;
    ctx.strokeRect(x, y, w, headerRowH);

    ctx.fillStyle = '#0F172A';
    ctx.font = 'bold 13px "Plus Jakarta Sans", system-ui, sans-serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(h, x + w / 2, y + headerRowH / 2);
    x += w;
  });
  y += headerRowH;

  // Rows 1..20+
  for (let i = 0; i < minRows; i++) {
    const item = data.rows[i];
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(paddingX, y, contentWidth, rowH);

    let cx = paddingX;
    const cells = [
      String(i + 1),
      item?.namaBahan || '',
      item?.qty || '',
      item?.unit || '',
    ];

    cells.forEach((val, cIdx) => {
      const w = colWidths[cIdx];
      ctx.strokeStyle = '#334155';
      ctx.lineWidth = 1;
      ctx.strokeRect(cx, y, w, rowH);

      if (val) {
        ctx.fillStyle = '#0F172A';
        ctx.font = cIdx === 1 ? '600 12px "Manrope", system-ui, sans-serif' : '12px "Manrope", system-ui, sans-serif';
        ctx.textAlign = cIdx === 1 ? 'left' : 'center';
        ctx.textBaseline = 'middle';
        const tx = cIdx === 1 ? cx + 8 : cx + w / 2;
        ctx.fillText(val, tx, y + rowH / 2, w - 14);
      }
      cx += w;
    });

    y += rowH;
  }

  // Bottom 3 Shaded Summary Rows matching paper form
  const summaryRows: Array<[string, string]> = [
    ['Total hasil akhir (gramasi total)', data.totalHasilAkhir || ''],
    ['Total pack', data.totalPack || ''],
    ['Gramasi per pack', data.gramasiPerPack || ''],
  ];

  summaryRows.forEach(([label, value]) => {
    const mergedRightW = colWidths[2] + colWidths[3];

    // Cell 1: blank shaded under No.
    ctx.fillStyle = '#D9DBDE';
    ctx.fillRect(paddingX, y, colWidths[0], summaryRowH);
    ctx.strokeStyle = '#1E293B';
    ctx.lineWidth = 1.1;
    ctx.strokeRect(paddingX, y, colWidths[0], summaryRowH);

    // Cell 2: Label under Nama Bahan
    const labelCellX = paddingX + colWidths[0];
    ctx.fillStyle = '#D9DBDE';
    ctx.fillRect(labelCellX, y, colWidths[1], summaryRowH);
    ctx.strokeRect(labelCellX, y, colWidths[1], summaryRowH);

    ctx.fillStyle = '#0F172A';
    ctx.font = 'bold 11.5px "Manrope", system-ui, sans-serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(label, labelCellX + colWidths[1] / 2, y + summaryRowH / 2, colWidths[1] - 10);

    // Cell 3+4 merged: Summary Value
    const valCellX = labelCellX + colWidths[1];
    ctx.fillStyle = '#D9DBDE';
    ctx.fillRect(valCellX, y, mergedRightW, summaryRowH);
    ctx.strokeRect(valCellX, y, mergedRightW, summaryRowH);

    if (value) {
      ctx.fillStyle = '#0F172A';
      ctx.font = 'bold 12.5px "Manrope", system-ui, sans-serif';
      ctx.textAlign = 'center';
      ctx.fillText(value, valCellX + mergedRightW / 2, y + summaryRowH / 2, mergedRightW - 16);
    }

    y += summaryRowH;
  });

  // Note : at bottom left aligned with Nama Bahan column
  ctx.fillStyle = '#0F172A';
  ctx.font = 'bold 12.5px "Manrope", system-ui, sans-serif';
  ctx.textAlign = 'left';
  ctx.textBaseline = 'middle';
  ctx.fillText(`Note : ${data.note || ''}`, labelX, y + 24, contentWidth - colWidths[0]);

  const dateStamp = new Date().toISOString().slice(0, 10);
  const mime = format === 'jpg' ? 'image/jpeg' : 'image/png';
  const ext = format === 'jpg' ? 'jpg' : 'png';
  const dataUrl = canvas.toDataURL(mime, 0.95);
  await triggerUniversalDownload({
    dataUrl,
    filename: `PREPAREAN_DAPUR_${dateStamp}.${ext}`,
    mimeType: mime,
  });
}
