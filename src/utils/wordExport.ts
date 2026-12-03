import {
  AlignmentType,
  BorderStyle,
  Document,
  Packer,
  PageOrientation,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import { OrderFormState, PrepSheetData } from '../types/inventory';
import { triggerUniversalDownload } from './mobileDownload';

const MIME_DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

async function downloadWordBlob(blob: Blob, filename: string): Promise<void> {
  await triggerUniversalDownload({
    blob,
    filename,
    mimeType: MIME_DOCX,
  });
}

const THIN_BORDER = {
  style: BorderStyle.SINGLE,
  size: 6,
  color: '334155',
} as const;

const CELL_BORDERS = {
  top: THIN_BORDER,
  bottom: THIN_BORDER,
  left: THIN_BORDER,
  right: THIN_BORDER,
};

const NO_BORDERS = {
  top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
} as const;

export async function exportGenericTableToWord(options: {
  title: string;
  subtitle: string;
  headers: string[];
  rows: Array<Array<string | number>>;
  footerRow?: Array<string | number>;
  colAligns?: Array<'left' | 'center' | 'right'>;
  filePrefix: string;
}): Promise<void> {
  const { title, subtitle, headers, rows, footerRow, colAligns, filePrefix } = options;
  const dateStamp = new Date().toISOString().slice(0, 10);
  const landscape = headers.length >= 7;

  const toAlign = (a?: 'left' | 'center' | 'right') =>
    a === 'right'
      ? AlignmentType.RIGHT
      : a === 'center'
      ? AlignmentType.CENTER
      : AlignmentType.LEFT;

  const tableRows: TableRow[] = [];

  // Header row
  tableRows.push(
    new TableRow({
      tableHeader: true,
      children: headers.map(
        (h, i) =>
          new TableCell({
            shading: { type: ShadingType.CLEAR, fill: '1B365D', color: 'auto' },
            borders: CELL_BORDERS,
            margins: { top: 80, bottom: 80, left: 90, right: 90 },
            children: [
              new Paragraph({
                alignment: toAlign(colAligns?.[i] || 'left'),
                children: [
                  new TextRun({
                    text: h,
                    bold: true,
                    color: 'FFFFFF',
                    size: 18,
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          })
      ),
    })
  );

  // Body rows
  if (rows.length === 0) {
    tableRows.push(
      new TableRow({
        children: [
          new TableCell({
            columnSpan: headers.length,
            borders: CELL_BORDERS,
            margins: { top: 100, bottom: 100, left: 100, right: 100 },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: 'Tidak ada data untuk ditampilkan.',
                    size: 18,
                    color: '64748B',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          }),
        ],
      })
    );
  } else {
    rows.forEach((r, rIdx) => {
      const fill = rIdx % 2 === 1 ? 'F0F6FF' : 'FFFFFF';
      tableRows.push(
        new TableRow({
          children: r.map((cellVal, cIdx) => {
            const align =
              colAligns?.[cIdx] ?? (typeof cellVal === 'number' ? 'right' : 'left');
            return new TableCell({
              shading: { type: ShadingType.CLEAR, fill, color: 'auto' },
              borders: CELL_BORDERS,
              margins: { top: 65, bottom: 65, left: 90, right: 90 },
              children: [
                new Paragraph({
                  alignment: toAlign(align),
                  children: [
                    new TextRun({
                      text: String(cellVal ?? ''),
                      size: 18,
                      color: '0F172A',
                      font: 'Calibri',
                    }),
                  ],
                }),
              ],
            });
          }),
        })
      );
    });
  }

  // Footer row
  if (footerRow && footerRow.length > 0) {
    tableRows.push(
      new TableRow({
        children: headers.map((_, cIdx) => {
          const val = footerRow[cIdx] ?? '';
          const align = colAligns?.[cIdx] ?? (typeof val === 'number' ? 'right' : 'left');
          return new TableCell({
            shading: { type: ShadingType.CLEAR, fill: '1B365D', color: 'auto' },
            borders: CELL_BORDERS,
            margins: { top: 80, bottom: 80, left: 90, right: 90 },
            children: [
              new Paragraph({
                alignment: toAlign(align),
                children: [
                  new TextRun({
                    text: String(val),
                    bold: true,
                    size: 18,
                    color: 'FFFFFF',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          });
        }),
      })
    );
  }

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: {
              orientation: landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
            },
            margin: { top: 720, right: 720, bottom: 720, left: 720 },
          },
        },
        children: [
          new Paragraph({
            spacing: { after: 60 },
            children: [
              new TextRun({
                text: title,
                bold: true,
                size: 28,
                color: '1B365D',
                font: 'Calibri',
              }),
            ],
          }),
          new Paragraph({
            spacing: { after: 180 },
            children: [
              new TextRun({
                text: subtitle,
                italics: true,
                size: 19,
                color: '475569',
                font: 'Calibri',
              }),
            ],
          }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: tableRows,
          }),
        ],
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  await downloadWordBlob(blob, `${filePrefix}_${dateStamp}.docx`);
}

export async function exportPrepFormToWord(data: PrepSheetData): Promise<void> {
  const dateStamp = new Date().toISOString().slice(0, 10);
  const minRows = Math.max(20, data.rows.length);

  // Shaded Top Header Strip matching attached paper form
  const topBanner = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            shading: { type: ShadingType.CLEAR, fill: 'D9D9D9', color: 'auto' },
            borders: CELL_BORDERS,
            margins: { top: 100, bottom: 100, left: 140, right: 140 },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: 'FORM PREPAREAN DAPUR — MASTER STOK GUDANG CENTRAL',
                    bold: true,
                    size: 22,
                    color: '0F172A',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          }),
        ],
      }),
    ],
  });

  // Metadata lines: Divisi, Tanggal, Nama Menu, Nama
  const metaRows = [
    ['Divisi', data.divisi || '-'],
    ['Tanggal', data.tanggal || '-'],
    ['Nama Menu', data.namaMenu || '-'],
    ['Nama', data.nama || '-'],
  ].map(
    ([label, val]) =>
      new TableRow({
        children: [
          new TableCell({
            width: { size: 14, type: WidthType.PERCENTAGE },
            borders: NO_BORDERS,
            children: [new Paragraph({ children: [] })],
          }),
          new TableCell({
            width: { size: 22, type: WidthType.PERCENTAGE },
            borders: NO_BORDERS,
            margins: { top: 35, bottom: 35, left: 40, right: 40 },
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: label,
                    bold: true,
                    size: 21,
                    color: '0F172A',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          }),
          new TableCell({
            width: { size: 4, type: WidthType.PERCENTAGE },
            borders: NO_BORDERS,
            margins: { top: 35, bottom: 35, left: 20, right: 20 },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: ':',
                    bold: true,
                    size: 21,
                    color: '0F172A',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          }),
          new TableCell({
            width: { size: 60, type: WidthType.PERCENTAGE },
            borders: NO_BORDERS,
            margins: { top: 35, bottom: 35, left: 40, right: 40 },
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: val,
                    size: 21,
                    color: '0F172A',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          }),
        ],
      })
  );

  const metaTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: metaRows,
  });

  // Main 4-column table matching paper form: No. | Nama Bahan | Qty | Unit
  const mainTableRows: TableRow[] = [];

  // Header row (gray shaded)
  const headers = [
    { text: 'No.', width: 12 },
    { text: 'Nama Bahan', width: 42 },
    { text: 'Qty', width: 23 },
    { text: 'Unit', width: 23 },
  ];
  mainTableRows.push(
    new TableRow({
      tableHeader: true,
      children: headers.map(
        (h) =>
          new TableCell({
            width: { size: h.width, type: WidthType.PERCENTAGE },
            shading: { type: ShadingType.CLEAR, fill: 'D9D9D9', color: 'auto' },
            borders: CELL_BORDERS,
            margins: { top: 80, bottom: 80, left: 80, right: 80 },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: h.text,
                    bold: true,
                    size: 21,
                    color: '0F172A',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          })
      ),
    })
  );

  // Numbered rows 1..20+
  for (let i = 0; i < minRows; i++) {
    const item = data.rows[i];
    mainTableRows.push(
      new TableRow({
        children: [
          new TableCell({
            width: { size: 12, type: WidthType.PERCENTAGE },
            borders: CELL_BORDERS,
            margins: { top: 55, bottom: 55, left: 60, right: 60 },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: String(i + 1),
                    size: 20,
                    color: '0F172A',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          }),
          new TableCell({
            width: { size: 42, type: WidthType.PERCENTAGE },
            borders: CELL_BORDERS,
            margins: { top: 55, bottom: 55, left: 100, right: 80 },
            children: [
              new Paragraph({
                alignment: AlignmentType.LEFT,
                children: [
                  new TextRun({
                    text: item?.namaBahan || '',
                    size: 20,
                    color: '0F172A',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          }),
          new TableCell({
            width: { size: 23, type: WidthType.PERCENTAGE },
            borders: CELL_BORDERS,
            margins: { top: 55, bottom: 55, left: 80, right: 80 },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: item?.qty || '',
                    size: 20,
                    color: '0F172A',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          }),
          new TableCell({
            width: { size: 23, type: WidthType.PERCENTAGE },
            borders: CELL_BORDERS,
            margins: { top: 55, bottom: 55, left: 80, right: 80 },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: item?.unit || '',
                    size: 20,
                    color: '0F172A',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          }),
        ],
      })
    );
  }

  // 3 shaded bottom summary rows matching photo
  const summaryDefs = [
    ['Total hasil akhir (gramasi total)', data.totalHasilAkhir],
    ['Total pack', data.totalPack],
    ['Gramasi per pack', data.gramasiPerPack],
  ];
  summaryDefs.forEach(([label, val]) => {
    mainTableRows.push(
      new TableRow({
        children: [
          new TableCell({
            width: { size: 12, type: WidthType.PERCENTAGE },
            shading: { type: ShadingType.CLEAR, fill: 'D9D9D9', color: 'auto' },
            borders: CELL_BORDERS,
            margins: { top: 65, bottom: 65, left: 60, right: 60 },
            children: [new Paragraph({ children: [] })],
          }),
          new TableCell({
            width: { size: 42, type: WidthType.PERCENTAGE },
            shading: { type: ShadingType.CLEAR, fill: 'D9D9D9', color: 'auto' },
            borders: CELL_BORDERS,
            margins: { top: 65, bottom: 65, left: 80, right: 80 },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: label,
                    bold: true,
                    size: 20,
                    color: '0F172A',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          }),
          new TableCell({
            columnSpan: 2,
            width: { size: 46, type: WidthType.PERCENTAGE },
            shading: { type: ShadingType.CLEAR, fill: 'D9D9D9', color: 'auto' },
            borders: CELL_BORDERS,
            margins: { top: 65, bottom: 65, left: 100, right: 100 },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: val || '',
                    bold: true,
                    size: 20,
                    color: '0F172A',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          }),
        ],
      })
    );
  });

  const mainTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: mainTableRows,
  });

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: { orientation: PageOrientation.PORTRAIT },
            margin: { top: 720, right: 820, bottom: 720, left: 820 },
          },
        },
        children: [
          topBanner,
          new Paragraph({ spacing: { before: 120, after: 40 }, children: [] }),
          metaTable,
          new Paragraph({ spacing: { before: 100, after: 40 }, children: [] }),
          mainTable,
          new Paragraph({
            spacing: { before: 180 },
            indent: { left: 1100 },
            children: [
              new TextRun({
                text: `Note : ${data.note || ''}`,
                bold: true,
                size: 20,
                color: '0F172A',
                font: 'Calibri',
              }),
            ],
          }),
        ],
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  await downloadWordBlob(blob, `PREPAREAN_DAPUR_${dateStamp}.docx`);
}

export async function exportOrderFormToWord(form: OrderFormState, userId: string): Promise<void> {
  const dateStamp = new Date().toISOString().slice(0, 10);
  const kitchenRows = form.rows.filter((r) => r.selected && r.section === 'KITCHEN');
  const floorRows = form.rows.filter((r) => r.selected && r.section === 'FLOOR');

  const tableRows: TableRow[] = [];

  // Header
  tableRows.push(
    new TableRow({
      tableHeader: true,
      children: ['No', 'Nama Barang', 'Jumlah', 'Unit', 'Keterangan'].map(
        (h) =>
          new TableCell({
            shading: { type: ShadingType.CLEAR, fill: 'F1F5F9', color: 'auto' },
            borders: CELL_BORDERS,
            margins: { top: 75, bottom: 75, left: 80, right: 80 },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: h,
                    bold: true,
                    size: 20,
                    color: '0F172A',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          })
      ),
    })
  );

  function pushSection(label: string, secRows: typeof kitchenRows) {
    tableRows.push(
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 5,
            shading: { type: ShadingType.CLEAR, fill: 'F8FAFC', color: 'auto' },
            borders: CELL_BORDERS,
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: label,
                    bold: true,
                    size: 20,
                    color: '0F172A',
                    font: 'Calibri',
                  }),
                ],
              }),
            ],
          }),
        ],
      })
    );

    if (secRows.length === 0) {
      tableRows.push(
        new TableRow({
          children: ['-', `Belum ada item ${label}`, '', '', ''].map(
            (txt, idx) =>
              new TableCell({
                borders: CELL_BORDERS,
                margins: { top: 55, bottom: 55, left: 80, right: 80 },
                children: [
                  new Paragraph({
                    alignment: idx === 1 ? AlignmentType.LEFT : AlignmentType.CENTER,
                    children: [new TextRun({ text: txt, size: 19, font: 'Calibri' })],
                  }),
                ],
              })
          ),
        })
      );
    } else {
      secRows.forEach((r, i) => {
        tableRows.push(
          new TableRow({
            children: [String(i + 1), r.namaBarang, r.jumlah, r.unit, r.keterangan].map(
              (val, idx) =>
                new TableCell({
                  borders: CELL_BORDERS,
                  margins: { top: 55, bottom: 55, left: 80, right: 80 },
                  children: [
                    new Paragraph({
                      alignment: idx === 1 ? AlignmentType.LEFT : AlignmentType.CENTER,
                      children: [
                        new TextRun({
                          text: val,
                          size: 19,
                          color: '0F172A',
                          font: 'Calibri',
                        }),
                      ],
                    }),
                  ],
                })
            ),
          })
        );
      });
    }
  }

  pushSection('KITCHEN', kitchenRows);
  pushSection('FLOOR', floorRows);

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: { orientation: PageOrientation.PORTRAIT },
            margin: { top: 720, right: 720, bottom: 720, left: 720 },
          },
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 100 },
            children: [
              new TextRun({
                text: form.title || 'FORM ORDER BARANG',
                bold: true,
                size: 32,
                color: '0F172A',
                font: 'Calibri',
              }),
            ],
          }),
          new Paragraph({
            spacing: { after: 160 },
            children: [
              new TextRun({
                text: `Tanggal Order: ${form.tanggalOrder}    |    ${form.brandName} ${form.brandSub}`,
                size: 20,
                color: '334155',
                font: 'Calibri',
              }),
            ],
          }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: tableRows,
          }),
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            spacing: { before: 320, after: 360 },
            children: [
              new TextRun({
                text: 'Dipesan Oleh,',
                size: 20,
                font: 'Calibri',
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [
              new TextRun({
                text: form.dipesanOleh || userId,
                bold: true,
                size: 22,
                font: 'Calibri',
              }),
            ],
          }),
        ],
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  await downloadWordBlob(blob, `FORM_ORDER_BARANG_${dateStamp}.docx`);
}
