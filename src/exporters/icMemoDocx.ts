import {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  Header,
  ImageRun,
  type ITableCellBorders,
  Packer,
  PageNumber,
  Paragraph,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  type TableVerticalAlign,
  TextRun,
  UnderlineType,
  VerticalAlign,
  WidthType,
} from 'docx';
import { hasCollateralSectionData } from '../engines/icMemoEngine';
import type { ResolvedICMemo } from '../types/memo';

export const FONT = 'Times New Roman';
export const SZ_BODY = 20; // 10pt
export const SZ_PARTICULARS = 19; // 9.5pt
export const SZ_META = 21; // 10.5pt
export const SZ_SMALL = 18; // 9pt
export const SZ_TITLE_BANK = 28; // 14pt
export const SZ_TITLE_SUB = 26; // 13pt
export const SZ_TITLE_UNIT = 22; // 11pt
export const SZ_TITLE_WAIVER = 24; // 12pt

// A4 dimensions in twips (595.32pt x 841.92pt) — strictly preserve existing page margins
export const A4_WIDTH_TWIPS = 11906;
export const A4_HEIGHT_TWIPS = 16838;
export const MARGIN_LR_TWIPS = 1440; // 1 inch (72pt) matching reference IC_Memo.pdf
export const BODY_WIDTH_TWIPS = A4_WIDTH_TWIPS - MARGIN_LR_TWIPS * 2; // 9026 twips

export const THIN_BORDER = {
  style: BorderStyle.SINGLE,
  size: 4,
  color: '000000',
};

export const DOTTED_BORDER = {
  style: BorderStyle.DOTTED,
  size: 4,
  color: '444444',
};

export const NO_BORDER = {
  style: BorderStyle.NONE,
  size: 0,
  color: 'FFFFFF',
};

export const ALL_THIN_BORDERS: ITableCellBorders = {
  top: THIN_BORDER,
  bottom: THIN_BORDER,
  left: THIN_BORDER,
  right: THIN_BORDER,
};

export const ALL_DOTTED_BORDERS: ITableCellBorders = {
  top: DOTTED_BORDER,
  bottom: DOTTED_BORDER,
  left: DOTTED_BORDER,
  right: DOTTED_BORDER,
};

export const ALL_NO_BORDERS: ITableCellBorders = {
  top: NO_BORDER,
  bottom: NO_BORDER,
  left: NO_BORDER,
  right: NO_BORDER,
};

export function txt(
  text: string,
  opts: {
    bold?: boolean;
    underline?: boolean;
    size?: number;
    italics?: boolean;
    superScript?: boolean;
  } = {}
): TextRun {
  return new TextRun({
    text,
    font: FONT,
    size: opts.size ?? SZ_BODY,
    bold: opts.bold,
    italics: opts.italics,
    superScript: opts.superScript,
    underline: opts.underline ? { type: UnderlineType.SINGLE } : undefined,
  });
}

export function p(
  children: TextRun[],
  opts: {
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    before?: number;
    after?: number;
    indentLeft?: number;
    pageBreakBefore?: boolean;
    line?: number;
  } = {}
): Paragraph {
  return new Paragraph({
    alignment: opts.align ?? AlignmentType.LEFT,
    spacing: {
      before: opts.before ?? 24,
      after: opts.after ?? 24,
      line: opts.line ?? 240,
    },
    indent: opts.indentLeft ? { left: opts.indentLeft } : undefined,
    pageBreakBefore: opts.pageBreakBefore,
    children,
  });
}

export function cell(
  paragraphs: Array<Paragraph | Table>,
  opts: {
    widthPct?: number;
    widthTwips?: number;
    rowSpan?: number;
    columnSpan?: number;
    borders?: ITableCellBorders;
    vAlign?: TableVerticalAlign;
    shading?: string;
    marginTB?: number;
    marginLR?: number;
  } = {}
): TableCell {
  const width = opts.widthTwips
    ? { size: opts.widthTwips, type: WidthType.DXA }
    : opts.widthPct
      ? { size: opts.widthPct, type: WidthType.PERCENTAGE }
      : undefined;

  return new TableCell({
    width,
    rowSpan: opts.rowSpan,
    columnSpan: opts.columnSpan,
    borders: opts.borders ?? ALL_DOTTED_BORDERS,
    verticalAlign: opts.vAlign ?? VerticalAlign.CENTER,
    shading: opts.shading ? { fill: opts.shading } : undefined,
    margins: {
      top: opts.marginTB ?? 36,
      bottom: opts.marginTB ?? 36,
      left: opts.marginLR ?? 76,
      right: opts.marginLR ?? 76,
    },
    children: paragraphs,
  });
}

export function simpleCell(
  text: string,
  opts: {
    bold?: boolean;
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    size?: number;
    widthPct?: number;
    widthTwips?: number;
    rowSpan?: number;
    columnSpan?: number;
    borders?: ITableCellBorders;
    vAlign?: TableVerticalAlign;
    shading?: string;
    marginTB?: number;
    marginLR?: number;
  } = {}
): TableCell {
  const lines = (text || '').split('\n');
  const paras = lines.map((line) =>
    p([txt(line, { bold: opts.bold, size: opts.size ?? SZ_BODY })], {
      align: opts.align ?? AlignmentType.LEFT,
      before: 10,
      after: 10,
      line: 225,
    })
  );
  return cell(paras, {
    widthPct: opts.widthPct,
    widthTwips: opts.widthTwips,
    rowSpan: opts.rowSpan,
    columnSpan: opts.columnSpan,
    borders: opts.borders,
    vAlign: opts.vAlign,
    shading: opts.shading,
    marginTB: opts.marginTB,
    marginLR: opts.marginLR,
  });
}

export function pctWidths(pcts: number[], totalTwips = BODY_WIDTH_TWIPS): number[] {
  const widths = pcts.map((pct) => Math.floor((pct / 100) * totalTwips));
  const diff = totalTwips - widths.reduce((a, b) => a + b, 0);
  if (widths.length > 0) widths[widths.length - 1] += diff;
  return widths;
}

const imageBytesCache = new Map<string, Promise<Uint8Array | null>>();

export async function fetchImageBytes(url: string): Promise<Uint8Array | null> {
  const existing = imageBytesCache.get(url);
  if (existing) return existing;

  const task = (async () => {
    try {
      const res = await fetch(url);
      if (!res.ok) {
        imageBytesCache.delete(url);
        return null;
      }
      const contentType = res.headers.get('content-type') ?? '';
      if (/text\/html/i.test(contentType)) {
        imageBytesCache.delete(url);
        return null;
      }
      const buf = await res.arrayBuffer();
      return new Uint8Array(buf);
    } catch {
      imageBytesCache.delete(url);
      return null;
    }
  })();

  imageBytesCache.set(url, task);
  return task;
}

export function valOrToken(ph: Record<string, string>, code: string): string {
  const v = ph[code];
  return v && v.trim() !== '' ? v.trim() : code;
}

export async function buildBankHeaderAndFooter(
  badgeLabel = 'Exit under BRPD 1\nCircular Letter No. 23'
): Promise<{ header: Header; footer: Footer }> {
  const [logoBytes, bismillahBytes] = await Promise.all([
    fetchImageBytes('/assets/sib_logo.jpg'),
    fetchImageBytes('/assets/bismillah.jpg'),
  ]);

  // Header rendered identically across all A4 pages (width extends slightly into left/right margins matching IC Memo default.pdf)
  const HEADER_WIDTH_TWIPS = 10466;
  const headerCols = pctWidths([14, 63, 23], HEADER_WIDTH_TWIPS);
  const badgeBoxWidth = headerCols[2] - 100;
  const headerChildren: Array<Paragraph | Table> = [];
  if (bismillahBytes) {
    headerChildren.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 20 },
        children: [
          new ImageRun({
            data: bismillahBytes,
            type: 'jpg',
            transformation: { width: 175, height: 20 },
          }),
        ],
      })
    );
  }

  headerChildren.push(
    new Table({
      width: { size: HEADER_WIDTH_TWIPS, type: WidthType.DXA },
      alignment: AlignmentType.CENTER,
      layout: TableLayoutType.FIXED,
      columnWidths: headerCols,
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            cell(
              logoBytes
                ? [
                    new Paragraph({
                      alignment: AlignmentType.LEFT,
                      spacing: { before: 0, after: 0 },
                      children: [
                        new ImageRun({
                          data: logoBytes,
                          type: 'jpg',
                          transformation: { width: 54, height: 61 },
                        }),
                      ],
                    }),
                  ]
                : [p([txt('SIB PLC', { bold: true })])],
              { widthTwips: headerCols[0], borders: ALL_NO_BORDERS, marginTB: 0, vAlign: VerticalAlign.TOP }
            ),
            cell(
              [
                p([txt('SAMMILITO ISLAMI BANK PLC.', { underline: true, size: SZ_TITLE_BANK })], {
                  align: AlignmentType.CENTER,
                  before: 0,
                  after: 10,
                  line: 240,
                }),
                p(
                  [
                    txt('(', { underline: true, size: SZ_SMALL }),
                    txt('State-owned Shariah-based Bank', { underline: true, size: SZ_TITLE_SUB }),
                    txt(')', { underline: true, size: SZ_SMALL }),
                  ],
                  {
                    align: AlignmentType.CENTER,
                    before: 0,
                    after: 10,
                    line: 240,
                  }
                ),
                p([txt('UNION BANK UNIT', { underline: true, size: SZ_TITLE_UNIT })], {
                  align: AlignmentType.CENTER,
                  before: 0,
                  after: 10,
                  line: 240,
                }),
                p(
                  [
                    txt('Special Asset Management Division Head Office, Dhaka', {
                      underline: true,
                      size: SZ_SMALL,
                    }),
                  ],
                  {
                    align: AlignmentType.CENTER,
                    before: 0,
                    after: 10,
                    line: 220,
                  }
                ),
              ],
              { widthTwips: headerCols[1], borders: ALL_NO_BORDERS, marginTB: 0, vAlign: VerticalAlign.TOP }
            ),
            cell(
              [
                new Table({
                  width: { size: badgeBoxWidth, type: WidthType.DXA },
                  alignment: AlignmentType.RIGHT,
                  layout: TableLayoutType.FIXED,
                  columnWidths: [badgeBoxWidth],
                  rows: [
                    new TableRow({
                      cantSplit: true,
                      children: [
                        simpleCell(badgeLabel, {
                          bold: true,
                          size: SZ_BODY,
                          align: AlignmentType.CENTER,
                          widthTwips: badgeBoxWidth,
                          borders: ALL_THIN_BORDERS,
                          marginTB: 60,
                        }),
                      ],
                    }),
                  ],
                }),
              ],
              { widthTwips: headerCols[2], borders: ALL_NO_BORDERS, marginTB: 0, vAlign: VerticalAlign.TOP }
            ),
          ],
        }),
      ],
    })
  );

  const header = new Header({ children: headerChildren });

  const footer = new Footer({
    children: [
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        spacing: { before: 0, after: 0 },
        children: [
          txt('Page ', { size: SZ_BODY }),
          new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: SZ_BODY }),
          txt(' of ', { size: SZ_BODY }),
          new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: SZ_BODY }),
        ],
      }),
    ],
  });

  return { header, footer };
}

export async function generateICMemoDocxBlob(
  memo: ResolvedICMemo,
  options: { extraPreviewSections?: Array<{ heading: string; content: string }> } = {}
): Promise<Blob> {
  const { header, footer } = await buildBankHeaderAndFooter('Exit under BRPD 1\nCircular Letter No. 23');
  const body = buildICMemoCoreBlocks(memo, {
    includeClosingBlock: true,
    extraPreviewSections: options.extraPreviewSections,
  });

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: {
              width: A4_WIDTH_TWIPS,
              height: A4_HEIGHT_TWIPS,
            },
            margin: {
              top: 1520,
              bottom: 680,
              left: MARGIN_LR_TWIPS,
              right: MARGIN_LR_TWIPS,
              header: 300,
              footer: 280,
            },
          },
        },
        headers: { default: header },
        footers: { default: footer },
        children: body,
      },
    ],
  });

  return await Packer.toBlob(doc);
}

export function buildICMemoCoreBlocks(
  memo: ResolvedICMemo,
  options: {
    includeClosingBlock?: boolean;
    metaOverride?: { dated?: string; memoNo?: string; to?: string; from?: string };
    skipMetadataTable?: boolean;
    insertedAfterSec14?: Array<{ sectionNumber: number; heading: string; text: string }>;
    insertedAfterSec15?: Array<{ sectionNumber: number; heading: string; text: string }>;
    particularsSectionNumber?: number;
    termsSectionNumber?: number;
    extraPreviewSections?: Array<{ heading: string; content: string }>;
  } = {}
): Array<Paragraph | Table> {
  const ph = memo.placeholders;
  const bp = memo.branchProposal;
  const v = (code: string) => valOrToken(ph, code);
  const vClean = (code: string) => {
    const val = ph[code];
    return val && val.trim() !== '' ? val.trim() : '';
  };
  const insertedSections = options.insertedAfterSec14 ?? options.insertedAfterSec15 ?? [];
  const particularsSecNum = options.particularsSectionNumber ?? 15;
  const termsSecNum = options.termsSectionNumber ?? 16;

  // Document body children
  const body: Array<Paragraph | Table> = [];

  if (!options.skipMetadataTable) {
    // Top Metadata Table (Dated, Memo no, To, From) — ~45% of available window width, AutoFit-to-Window
    const metaWidth = 4000;
    const metaColsPct = [28, 7, 65];
    const metaCols = pctWidths(metaColsPct, metaWidth);
    body.push(
      new Table({
        width: { size: 45, type: WidthType.PERCENTAGE },
        layout: TableLayoutType.AUTOFIT,
        columnWidths: metaCols,
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              simpleCell('Dated', {
                bold: true,
                size: SZ_META,
                widthPct: metaColsPct[0],
                borders: ALL_THIN_BORDERS,
                marginTB: 22,
              }),
              simpleCell(':', {
                bold: true,
                size: SZ_META,
                align: AlignmentType.CENTER,
                widthPct: metaColsPct[1],
                borders: ALL_THIN_BORDERS,
                marginTB: 22,
              }),
              simpleCell(options.metaOverride?.dated || v('#1#'), {
                bold: true,
                size: SZ_BODY,
                widthPct: metaColsPct[2],
                borders: ALL_THIN_BORDERS,
                marginTB: 22,
              }),
            ],
          }),
          new TableRow({
            cantSplit: true,
            children: [
              simpleCell('Memo no', { bold: true, size: SZ_META, widthPct: metaColsPct[0], borders: ALL_THIN_BORDERS, marginTB: 22 }),
              simpleCell(':', { bold: true, size: SZ_META, align: AlignmentType.CENTER, widthPct: metaColsPct[1], borders: ALL_THIN_BORDERS, marginTB: 22 }),
              simpleCell(options.metaOverride?.memoNo ?? '', { size: SZ_BODY, bold: Boolean(options.metaOverride?.memoNo), widthPct: metaColsPct[2], borders: ALL_THIN_BORDERS, marginTB: 22 }),
            ],
          }),
          new TableRow({
            cantSplit: true,
            children: [
              simpleCell('To', { bold: true, size: SZ_META, widthPct: metaColsPct[0], borders: ALL_THIN_BORDERS, marginTB: 22 }),
              simpleCell(':', { bold: true, size: SZ_META, align: AlignmentType.CENTER, widthPct: metaColsPct[1], borders: ALL_THIN_BORDERS, marginTB: 22 }),
              simpleCell(options.metaOverride?.to || 'Investment Committee', { bold: true, size: SZ_META, widthPct: metaColsPct[2], borders: ALL_THIN_BORDERS, marginTB: 22 }),
            ],
          }),
          new TableRow({
            cantSplit: true,
            children: [
              simpleCell('From', { bold: true, size: SZ_META, widthPct: metaColsPct[0], borders: ALL_THIN_BORDERS, marginTB: 22 }),
              simpleCell(':', { bold: true, size: SZ_META, align: AlignmentType.CENTER, widthPct: metaColsPct[1], borders: ALL_THIN_BORDERS, marginTB: 22 }),
              simpleCell(options.metaOverride?.from || 'SAMD', { bold: true, size: SZ_META, widthPct: metaColsPct[2], borders: ALL_THIN_BORDERS, marginTB: 22 }),
            ],
          }),
        ],
      }),
      p([], { before: 20, after: 20, line: 140 })
    );
  }

  // A/C and Branch Bar + Subject (AutoFit to 100% window width)
  const acColsPct = [58, 42];
  const acCols = pctWidths(acColsPct);
  body.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      layout: TableLayoutType.AUTOFIT,
      columnWidths: acCols,
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell(`A/C: ${v('#2#')} (CIS: ${v('#69#')})`, {
              bold: true,
              size: SZ_BODY,
              align: AlignmentType.CENTER,
              widthPct: acColsPct[0],
              borders: ALL_DOTTED_BORDERS,
            }),
            simpleCell(`Branch: ${v('#3#')}`, {
              bold: true,
              size: SZ_BODY,
              align: AlignmentType.CENTER,
              widthPct: acColsPct[1],
              borders: ALL_DOTTED_BORDERS,
            }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            cell(
              [
                p(
                  [
                    txt(
                      `Subject: The customer proposed for full and final settlement of their liability by allowing waiver of Tk.${v('#4#')} Million along with profit/compensation to be accrued up to the date of full and final settlement as follows:`,
                      { bold: true, size: SZ_BODY }
                    ),
                  ],
                  { before: 10, after: 10, line: 225 }
                ),
              ],
              { columnSpan: 2, widthPct: 100, borders: ALL_DOTTED_BORDERS }
            ),
          ],
        }),
      ],
    })
  );

  body.push(
    p(
      [
        txt('[All Figures in this Memo are in Million BDT Unless Stated Otherwise]', {
          bold: true,
          size: SZ_BODY,
        }),
      ],
      {
        align: AlignmentType.RIGHT,
        before: 25,
        after: 20,
      }
    )
  );

  // Main Settlement Table (AutoFit to 100% window width)
  const mainColsPct = [12, 8, 7, 21, 11, 11, 11, 19];
  const mainCols = pctWidths(mainColsPct);
  const remarksBlock = `1)Settlement Deadline:\n${v('#28#')}\n\n2) Break up\nPrincipal: ${v('#7#')}\nCharges: ${v('#8#')}\nCOF: ${v('#31#')}\nTotal: ${v('#32#')}\n\n3)Security Value:\nMV: ${v('#33#')}\nFSV: ${v('#34#')}`;

  body.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      layout: TableLayoutType.AUTOFIT,
      columnWidths: mainCols,
      rows: [
        new TableRow({
          tableHeader: false,
          cantSplit: true,
          children: [
            simpleCell('[Proposal for Full & Final Settlement with Waiver]', {
              bold: true,
              columnSpan: 8,
              align: AlignmentType.LEFT,
              widthPct: 100,
              marginTB: 18,
            }),
          ],
        }),
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('Mode', { bold: true, rowSpan: 2, widthPct: mainColsPct[0], align: AlignmentType.CENTER }),
            simpleCell('Limit', { bold: true, columnSpan: 2, widthPct: mainColsPct[1] + mainColsPct[2], align: AlignmentType.CENTER }),
            simpleCell('Particulars', { bold: true, rowSpan: 2, widthPct: mainColsPct[3], align: AlignmentType.CENTER }),
            simpleCell(`O/S as on ${v('#68#')}`, { bold: true, widthPct: mainColsPct[4], align: AlignmentType.CENTER }),
            simpleCell('Proposed Waiver', { bold: true, widthPct: mainColsPct[5], align: AlignmentType.CENTER }),
            simpleCell('Settlement Amount', { bold: true, widthPct: mainColsPct[6], align: AlignmentType.CENTER }),
            simpleCell('Remarks', { bold: true, rowSpan: 2, widthPct: mainColsPct[7], align: AlignmentType.CENTER }),
          ],
        }),
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('Original', { bold: true, align: AlignmentType.CENTER, widthPct: mainColsPct[1] }),
            simpleCell('RSD', { bold: true, align: AlignmentType.CENTER, widthPct: mainColsPct[2] }),
            simpleCell('01', { bold: true, align: AlignmentType.CENTER, widthPct: mainColsPct[4] }),
            simpleCell('02', { bold: true, align: AlignmentType.CENTER, widthPct: mainColsPct[5] }),
            simpleCell('03(01-02)', { bold: true, align: AlignmentType.CENTER, widthPct: mainColsPct[6] }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell(v('#5#'), { bold: true, rowSpan: 7, align: AlignmentType.CENTER, vAlign: VerticalAlign.TOP, widthPct: mainColsPct[0] }),
            simpleCell(v('#6#'), { bold: true, rowSpan: 7, align: AlignmentType.CENTER, vAlign: VerticalAlign.TOP, widthPct: mainColsPct[1] }),
            simpleCell(bp?.limitRSD || '-', { rowSpan: 7, align: AlignmentType.CENTER, vAlign: VerticalAlign.TOP, widthPct: mainColsPct[2] }),
            simpleCell('Principal', { size: SZ_PARTICULARS, widthPct: mainColsPct[3], marginTB: 20 }),
            simpleCell(v('#7#'), { bold: true, align: AlignmentType.CENTER, widthPct: mainColsPct[4], marginTB: 20 }),
            simpleCell('', { align: AlignmentType.CENTER, widthPct: mainColsPct[5], marginTB: 20 }),
            simpleCell('', { align: AlignmentType.CENTER, widthPct: mainColsPct[6], marginTB: 20 }),
            simpleCell(remarksBlock, { bold: true, rowSpan: 7, vAlign: VerticalAlign.TOP, widthPct: mainColsPct[7] }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('Charges (Legal & Others)', { size: SZ_PARTICULARS, widthPct: mainColsPct[3], marginTB: 22 }),
            simpleCell(v('#8#'), { bold: true, align: AlignmentType.CENTER, widthPct: mainColsPct[4], marginTB: 22 }),
            simpleCell('', { align: AlignmentType.CENTER, widthPct: mainColsPct[5], marginTB: 22 }),
            simpleCell('', { align: AlignmentType.CENTER, widthPct: mainColsPct[6], marginTB: 22 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('Gestation Rent', { size: SZ_PARTICULARS, widthPct: mainColsPct[3], marginTB: 22 }),
            simpleCell('-', { align: AlignmentType.CENTER, widthPct: mainColsPct[4], marginTB: 22 }),
            simpleCell('', { align: AlignmentType.CENTER, widthPct: mainColsPct[5], marginTB: 22 }),
            simpleCell('', { align: AlignmentType.CENTER, widthPct: mainColsPct[6], marginTB: 22 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('Charged Profit', { size: SZ_PARTICULARS, widthPct: mainColsPct[3], marginTB: 22 }),
            simpleCell(v('#10#'), { bold: true, align: AlignmentType.CENTER, widthPct: mainColsPct[4], marginTB: 22 }),
            simpleCell('', { align: AlignmentType.CENTER, widthPct: mainColsPct[5], marginTB: 22 }),
            simpleCell('', { align: AlignmentType.CENTER, widthPct: mainColsPct[6], marginTB: 22 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('Compensation', { size: SZ_PARTICULARS, widthPct: mainColsPct[3], marginTB: 22 }),
            simpleCell(v('#11#'), { bold: true, align: AlignmentType.CENTER, widthPct: mainColsPct[4], marginTB: 22 }),
            simpleCell('', { align: AlignmentType.CENTER, widthPct: mainColsPct[5], marginTB: 22 }),
            simpleCell('', { align: AlignmentType.CENTER, widthPct: mainColsPct[6], marginTB: 22 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('Uncharged Compensation', { size: SZ_PARTICULARS, widthPct: mainColsPct[3], marginTB: 22 }),
            simpleCell(v('#12#'), { bold: true, align: AlignmentType.CENTER, widthPct: mainColsPct[4], marginTB: 22 }),
            simpleCell('', { align: AlignmentType.CENTER, widthPct: mainColsPct[5], marginTB: 22 }),
            simpleCell('', { align: AlignmentType.CENTER, widthPct: mainColsPct[6], marginTB: 22 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('Uncharged Profit (for T/L)', { size: SZ_PARTICULARS, widthPct: mainColsPct[3], marginTB: 22 }),
            simpleCell('-', { align: AlignmentType.CENTER, widthPct: mainColsPct[4], marginTB: 22 }),
            simpleCell('-', { align: AlignmentType.CENTER, widthPct: mainColsPct[5], marginTB: 22 }),
            simpleCell('-', { align: AlignmentType.CENTER, widthPct: mainColsPct[6], marginTB: 22 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('Grand-Total', {
              bold: true,
              columnSpan: 4,
              align: AlignmentType.CENTER,
              widthPct: mainColsPct[0] + mainColsPct[1] + mainColsPct[2] + mainColsPct[3],
              marginTB: 25,
            }),
            simpleCell(v('#25#'), { bold: true, align: AlignmentType.CENTER, widthPct: mainColsPct[4], marginTB: 25 }),
            simpleCell(v('#4#'), { bold: true, align: AlignmentType.CENTER, widthPct: mainColsPct[5], marginTB: 25 }),
            simpleCell(v('#27#'), { bold: true, align: AlignmentType.CENTER, widthPct: mainColsPct[6], marginTB: 25 }),
            simpleCell('', { widthPct: mainColsPct[7], marginTB: 25 }),
          ],
        }),
      ],
    })
  );

  // Note line (AutoFit to 100% window width)
  body.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      layout: TableLayoutType.AUTOFIT,
      columnWidths: [BODY_WIDTH_TWIPS],
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell(
              `Note: Information Regarding Down payment (Balance Tk.${v('#35#')} Million in A/C: ${v('#36#')} on ${v('#68#')}.)`,
              { bold: true, size: SZ_BODY, widthPct: 100, marginTB: 22 }
            ),
          ],
        }),
      ],
    })
  );

  // Key Points (AutoFit to 100% window width)
  const kpColsPct = [4, 44, 12, 4, 21, 15];
  const kpCols = pctWidths(kpColsPct);
  body.push(
    p([txt('Key Points:', { bold: true, underline: true })], { before: 40, after: 12 }),
    p(
      [
        txt('This Memo is placed in conformity with ', { size: SZ_BODY }),
        txt('BRPD 1 Circular Letter No. 23 dated 29.06.2026', { bold: true, size: SZ_BODY }),
        txt(' under the following contexts:', { size: SZ_BODY }),
      ],
      { before: 12, after: 20 }
    ),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      layout: TableLayoutType.AUTOFIT,
      columnWidths: kpCols,
      rows: [
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('Particulars', {
              bold: true,
              columnSpan: 3,
              widthPct: kpColsPct[0] + kpColsPct[1] + kpColsPct[2],
              marginTB: 18,
            }),
            simpleCell('Waiver recommended by:', {
              bold: true,
              columnSpan: 3,
              widthPct: kpColsPct[3] + kpColsPct[4] + kpColsPct[5],
              marginTB: 18,
            }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('a.', { widthPct: kpColsPct[0], marginTB: 18 }),
            simpleCell('Total [Profit+ Charges+ Compensation+ Uncharged Comp.]', { widthPct: kpColsPct[1], marginTB: 18 }),
            simpleCell(`: ${v('#42#')}`, { bold: true, widthPct: kpColsPct[2], marginTB: 18 }),
            simpleCell('d.', { widthPct: kpColsPct[3], marginTB: 18 }),
            simpleCell('Client', { widthPct: kpColsPct[4], marginTB: 18 }),
            simpleCell(`: ${v('#45#')}`, { bold: true, widthPct: kpColsPct[5], marginTB: 18 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('b.', { widthPct: kpColsPct[0], marginTB: 18 }),
            simpleCell('Cost of Fund [After deducting realized profit & comp.]', { widthPct: kpColsPct[1], marginTB: 18 }),
            simpleCell(`: ${v('#31#')}`, { bold: true, widthPct: kpColsPct[2], marginTB: 18 }),
            simpleCell('e.', { widthPct: kpColsPct[3], marginTB: 18 }),
            simpleCell('Branch', { widthPct: kpColsPct[4], marginTB: 18 }),
            simpleCell(`: ${v('#45#')}`, { bold: true, widthPct: kpColsPct[5], marginTB: 18 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('c.', { rowSpan: 4, vAlign: VerticalAlign.TOP, widthPct: kpColsPct[0], marginTB: 18 }),
            simpleCell('Maximum Waiver Considering COF [a-b]', { rowSpan: 4, vAlign: VerticalAlign.TOP, widthPct: kpColsPct[1], marginTB: 18 }),
            simpleCell(`: ${v('#44#')}`, { bold: true, rowSpan: 4, vAlign: VerticalAlign.TOP, widthPct: kpColsPct[2], marginTB: 18 }),
            simpleCell('f.', { widthPct: kpColsPct[3], marginTB: 18 }),
            simpleCell('SAMD, HO', { widthPct: kpColsPct[4], marginTB: 18 }),
            simpleCell(`: ${v('#47#')}`, { bold: true, widthPct: kpColsPct[5], marginTB: 18 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('g.', { widthPct: kpColsPct[3], marginTB: 18 }),
            simpleCell('HOIC', { widthPct: kpColsPct[4], marginTB: 18 }),
            simpleCell(': ……', { widthPct: kpColsPct[5], marginTB: 18 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('h.', { widthPct: kpColsPct[3], marginTB: 18 }),
            simpleCell('MEC', { widthPct: kpColsPct[4], marginTB: 18 }),
            simpleCell(': ……', { widthPct: kpColsPct[5], marginTB: 18 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('i.', { widthPct: kpColsPct[3], marginTB: 18 }),
            simpleCell('IC & CD', { widthPct: kpColsPct[4], marginTB: 18 }),
            simpleCell(': ……', { widthPct: kpColsPct[5], marginTB: 18 }),
          ],
        }),
      ],
    })
  );

  // Justification of The Proposed Facility (1..5 numbered format matching IC Memo default.pdf)
  const rawJustLines = memo.justificationLines
    ? memo.justificationLines
        .split('\n')
        .map((l) => l.replace(/^(?:[1-5a-c]\s*[.)]\s*)/i, '').trim())
        .filter(Boolean)
    : [];
  const justLine1 = rawJustLines[0] || '';
  const justLine2 = rawJustLines[1] || '';
  const justLine3 = rawJustLines.slice(2).join(' ') || '';

  body.push(
    p([txt('Justification of The Proposed Facility:', { bold: true, underline: true })], { before: 35, after: 12 }),
    p([txt(`1. ${justLine1}`)], { indentLeft: 120, before: 10, after: 10 }),
    p([txt(`2. ${justLine2}`)], { indentLeft: 120, before: 10, after: 10 }),
    p([txt(`3. ${justLine3}`)], { indentLeft: 120, before: 10, after: 10 }),
    p([txt('4. Investment was not created against any fraud and forgery.')], { indentLeft: 120, before: 10, after: 10 }),
    p([txt('5. The client is not a willful defaulter.')], { indentLeft: 120, before: 10, after: 15 }),
    p(
      [
        txt(
          `Previous Board Decision(s) Regarding Rescheduling/Waiver/Written-Off: ${bp?.previousBoardDecisions?.trim() || 'Nil'}`,
          { bold: true }
        ),
      ],
      { before: 24, after: 24 }
    )
  );

  // Section 1 (AutoFit to 100% window width)
  const natureOfBusinessText = vClean('#54#');
  body.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      layout: TableLayoutType.AUTOFIT,
      columnWidths: [BODY_WIDTH_TWIPS],
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell(natureOfBusinessText ? `1. Nature of Business: ${natureOfBusinessText}` : '1. Nature of Business:', {
              bold: true,
              size: SZ_BODY,
              widthPct: 100,
              marginTB: 20,
            }),
          ],
        }),
      ],
    })
  );

  // Section 2 (matching IC Memo default.pdf Page 1 with AutoFit to 100% window width)
  const sec2ColsPct = [14, 17, 10, 11, 11, 10, 17, 10];
  const sec2Cols = pctWidths(sec2ColsPct);
  const sec2LimitVal = vClean('#56#') || v('#6#');
  body.push(
    p(
      [
        txt(
          `2. Liability Position of the Clients and Its Sister Concerns with Our Bank as on ${v('#68#')}:`,
          { bold: true }
        ),
      ],
      { before: 35, after: 15 }
    ),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      layout: TableLayoutType.AUTOFIT,
      columnWidths: sec2Cols,
      rows: [
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('Name of the Concern', { bold: true, widthPct: sec2ColsPct[0], align: AlignmentType.CENTER, marginTB: 20 }),
            simpleCell('Mode of Investment', { bold: true, widthPct: sec2ColsPct[1], align: AlignmentType.CENTER, marginTB: 20 }),
            simpleCell('Limit', { bold: true, widthPct: sec2ColsPct[2], align: AlignmentType.CENTER, marginTB: 20 }),
            simpleCell('Outstanding', { bold: true, widthPct: sec2ColsPct[3], align: AlignmentType.CENTER, marginTB: 20 }),
            simpleCell('Validity', { bold: true, widthPct: sec2ColsPct[4], align: AlignmentType.CENTER, marginTB: 20 }),
            simpleCell('Overdue', { bold: true, widthPct: sec2ColsPct[5], align: AlignmentType.CENTER, marginTB: 20 }),
            simpleCell('Recovery in existing deals\n[Mode wise]', {
              bold: true,
              widthPct: sec2ColsPct[6],
              align: AlignmentType.CENTER,
              marginTB: 20,
            }),
            simpleCell('Remarks', { bold: true, widthPct: sec2ColsPct[7], align: AlignmentType.CENTER, marginTB: 20 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell(v('#2#'), { bold: true, rowSpan: 2, vAlign: VerticalAlign.TOP, widthPct: sec2ColsPct[0], marginTB: 18 }),
            simpleCell(`${v('#55#')}\nFunded`, { bold: true, widthPct: sec2ColsPct[1], marginTB: 18 }),
            simpleCell(sec2LimitVal, { bold: true, align: AlignmentType.CENTER, widthPct: sec2ColsPct[2], marginTB: 18 }),
            simpleCell(v('#25#'), { bold: true, align: AlignmentType.CENTER, widthPct: sec2ColsPct[3], marginTB: 18 }),
            simpleCell(v('#58#'), { bold: true, align: AlignmentType.CENTER, widthPct: sec2ColsPct[4], marginTB: 18 }),
            simpleCell(v('#59#'), { bold: true, align: AlignmentType.CENTER, widthPct: sec2ColsPct[5], marginTB: 18 }),
            simpleCell(v('#60#'), { bold: true, align: AlignmentType.CENTER, widthPct: sec2ColsPct[6], marginTB: 18 }),
            simpleCell(bp?.sec2Remarks || '', { widthPct: sec2ColsPct[7], marginTB: 18 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('Non Funded', { widthPct: sec2ColsPct[1], marginTB: 18 }),
            simpleCell('', { widthPct: sec2ColsPct[2], marginTB: 18 }),
            simpleCell('', { widthPct: sec2ColsPct[3], marginTB: 18 }),
            simpleCell('', { widthPct: sec2ColsPct[4], marginTB: 18 }),
            simpleCell('', { widthPct: sec2ColsPct[5], marginTB: 18 }),
            simpleCell('', { widthPct: sec2ColsPct[6], marginTB: 18 }),
            simpleCell(memo.sec2NonFundedNote || '', { widthPct: sec2ColsPct[7], marginTB: 18 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('Total', {
              bold: true,
              columnSpan: 2,
              align: AlignmentType.RIGHT,
              widthPct: sec2ColsPct[0] + sec2ColsPct[1],
              marginTB: 18,
            }),
            simpleCell(sec2LimitVal, { bold: true, align: AlignmentType.CENTER, widthPct: sec2ColsPct[2], marginTB: 18 }),
            simpleCell(v('#25#'), { bold: true, align: AlignmentType.CENTER, widthPct: sec2ColsPct[3], marginTB: 18 }),
            simpleCell('', { align: AlignmentType.CENTER, widthPct: sec2ColsPct[4], marginTB: 18 }),
            simpleCell(v('#59#'), { bold: true, align: AlignmentType.CENTER, widthPct: sec2ColsPct[5], marginTB: 18 }),
            simpleCell(v('#60#'), { bold: true, align: AlignmentType.CENTER, widthPct: sec2ColsPct[6], marginTB: 18 }),
            simpleCell('', { widthPct: sec2ColsPct[7], marginTB: 18 }),
          ],
        }),
      ],
    })
  );

  // Section 3 (Starts at top of Page 2 in IC Memo default.pdf)
  const hasSec3Data = Boolean(bp?.section3Rows && bp.section3Rows.length > 0);
  const rawSec3Rows = hasSec3Data
    ? bp!.section3Rows
    : [
        { sl: '1', nameOfConcern: 'N/A', bankOrNbfi: '-', natureOfFacility: '-', limit: '-', outstanding: '-', overdueEol: '-', expiryDate: '-', clStatus: '-' },
        { sl: '2', nameOfConcern: '', bankOrNbfi: '-', natureOfFacility: '-', limit: '-', outstanding: '-', overdueEol: '-', expiryDate: '-', clStatus: '-' },
        { sl: '3', nameOfConcern: '', bankOrNbfi: '-', natureOfFacility: '-', limit: '-', outstanding: '-', overdueEol: '-', expiryDate: '-', clStatus: '-' },
      ];
  const hasSec3SubTotal = rawSec3Rows.some((r) => /sub[-\s]*total/i.test(r.sl) || /sub[-\s]*total/i.test(r.nameOfConcern));
  const hasSec3GrandTotal = rawSec3Rows.some((r) => /grand\s*total/i.test(r.sl) || /grand\s*total/i.test(r.nameOfConcern));
  const sec3Cols = pctWidths([5, 13, 17, 11, 8, 17, 11, 10, 8]);
  const sec3Dash = hasSec3Data ? '' : '-';

  body.push(
    p(
      [
        txt('3. Liability of the Client & Its Sister/Allied Concerns with Other Units of SIB:', {
          bold: true,
          underline: true,
        }),
        txt(`  as on ${bp?.section3AsOnDate?.trim() || '…….'}`, { bold: true }),
      ],
      { before: 0, after: 18, pageBreakBefore: true }
    ),
    new Table({
      width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: sec3Cols,
      rows: [
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('SL', { bold: true, widthTwips: sec3Cols[0], align: AlignmentType.CENTER, marginTB: 20 }),
            simpleCell('Name of Concern', { bold: true, align: AlignmentType.CENTER, widthTwips: sec3Cols[1], marginTB: 20 }),
            simpleCell('Name of the Banks/NBFIs', { bold: true, align: AlignmentType.CENTER, widthTwips: sec3Cols[2], marginTB: 20 }),
            simpleCell('Nature of Facility', { bold: true, align: AlignmentType.CENTER, widthTwips: sec3Cols[3], marginTB: 20 }),
            simpleCell('Limit', { bold: true, widthTwips: sec3Cols[4], align: AlignmentType.CENTER, marginTB: 20 }),
            simpleCell('Outstanding with profit/Interest', { bold: true, widthTwips: sec3Cols[5], align: AlignmentType.CENTER, marginTB: 20 }),
            simpleCell('Overdue/EOL', { bold: true, widthTwips: sec3Cols[6], align: AlignmentType.CENTER, marginTB: 20 }),
            simpleCell('Expiry Date', { bold: true, widthTwips: sec3Cols[7], align: AlignmentType.CENTER, marginTB: 20 }),
            simpleCell('CL Status', { bold: true, widthTwips: sec3Cols[8], align: AlignmentType.CENTER, marginTB: 20 }),
          ],
        }),
        ...rawSec3Rows.map((r) => {
          const isTotalRow = /sub[-\s]*total|grand\s*total/i.test(r.sl) || /sub[-\s]*total|grand\s*total/i.test(r.nameOfConcern);
          return new TableRow({
            cantSplit: true,
            children: [
              simpleCell(r.sl, { bold: isTotalRow, align: AlignmentType.CENTER, widthTwips: sec3Cols[0], marginTB: 16 }),
              simpleCell(r.nameOfConcern, { bold: isTotalRow, align: AlignmentType.CENTER, widthTwips: sec3Cols[1], marginTB: 16 }),
              simpleCell(r.bankOrNbfi, { bold: isTotalRow, align: AlignmentType.CENTER, widthTwips: sec3Cols[2], marginTB: 16 }),
              simpleCell(r.natureOfFacility, { bold: isTotalRow, align: AlignmentType.CENTER, widthTwips: sec3Cols[3], marginTB: 16 }),
              simpleCell(r.limit, { bold: isTotalRow, align: AlignmentType.CENTER, widthTwips: sec3Cols[4], marginTB: 16 }),
              simpleCell(r.outstanding, { bold: isTotalRow, align: AlignmentType.CENTER, widthTwips: sec3Cols[5], marginTB: 16 }),
              simpleCell(r.overdueEol, { bold: isTotalRow, align: AlignmentType.CENTER, widthTwips: sec3Cols[6], marginTB: 16 }),
              simpleCell(r.expiryDate, { bold: isTotalRow, align: AlignmentType.CENTER, widthTwips: sec3Cols[7], marginTB: 16 }),
              simpleCell(r.clStatus, { bold: isTotalRow, align: AlignmentType.CENTER, widthTwips: sec3Cols[8], marginTB: 16 }),
            ],
          });
        }),
        ...(!hasSec3SubTotal
          ? [
              new TableRow({
                cantSplit: true,
                children: [
                  simpleCell('Sub-Total', {
                    bold: true,
                    columnSpan: 4,
                    align: AlignmentType.CENTER,
                    widthTwips: sec3Cols[0] + sec3Cols[1] + sec3Cols[2] + sec3Cols[3],
                    marginTB: 16,
                  }),
                  simpleCell(sec3Dash, { align: AlignmentType.CENTER, widthTwips: sec3Cols[4], marginTB: 16 }),
                  simpleCell(sec3Dash, { align: AlignmentType.CENTER, widthTwips: sec3Cols[5], marginTB: 16 }),
                  simpleCell(sec3Dash, { align: AlignmentType.CENTER, widthTwips: sec3Cols[6], marginTB: 16 }),
                  simpleCell(sec3Dash, { align: AlignmentType.CENTER, widthTwips: sec3Cols[7], marginTB: 16 }),
                  simpleCell(sec3Dash, { align: AlignmentType.CENTER, widthTwips: sec3Cols[8], marginTB: 16 }),
                ],
              }),
            ]
          : []),
        ...(!hasSec3GrandTotal
          ? [
              new TableRow({
                cantSplit: true,
                children: [
                  simpleCell('Grand Total', {
                    bold: true,
                    columnSpan: 4,
                    align: AlignmentType.CENTER,
                    widthTwips: sec3Cols[0] + sec3Cols[1] + sec3Cols[2] + sec3Cols[3],
                    marginTB: 16,
                  }),
                  simpleCell(sec3Dash, { align: AlignmentType.CENTER, widthTwips: sec3Cols[4], marginTB: 16 }),
                  simpleCell(sec3Dash, { align: AlignmentType.CENTER, widthTwips: sec3Cols[5], marginTB: 16 }),
                  simpleCell(sec3Dash, { align: AlignmentType.CENTER, widthTwips: sec3Cols[6], marginTB: 16 }),
                  simpleCell(sec3Dash, { align: AlignmentType.CENTER, widthTwips: sec3Cols[7], marginTB: 16 }),
                  simpleCell(sec3Dash, { align: AlignmentType.CENTER, widthTwips: sec3Cols[8], marginTB: 16 }),
                ],
              }),
            ]
          : []),
      ],
    })
  );

  // Section 4 (CIB Status)
  const defaultCibStatuses = [
    'STD',
    'SMA',
    'SS',
    'DF',
    'BL',
    'Willful Default (WD)',
    'Write-Off',
    'Non-Funded',
    'Stay Order',
    'TOTAL',
  ];
  const sec4Rows =
    bp?.section4Rows && bp.section4Rows.length > 0
      ? bp.section4Rows
      : defaultCibStatuses.map((s) => ({
          status: s,
          unitBorrower: '',
          unitGuarantor: '',
          otherBorrower: '',
          otherGuarantor: '',
          remarks: '',
        }));
  const sec4Cols = pctWidths([18, 13, 13, 13, 13, 30]);

  body.push(
    p(
      [
        txt('4. CIB Status:', { bold: true, underline: true }),
        txt(` Report dated ${vClean('#62#') || '……..'} shows:`, { bold: true }),
      ],
      { before: 40, after: 15 }
    ),
    new Table({
      width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: sec4Cols,
      rows: [
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('STATUS', { bold: true, rowSpan: 2, widthTwips: sec4Cols[0], marginTB: 18 }),
            simpleCell('With Union Bank Unit', {
              bold: true,
              columnSpan: 2,
              widthTwips: sec4Cols[1] + sec4Cols[2],
              align: AlignmentType.CENTER,
              marginTB: 18,
            }),
            simpleCell('With Other Bank', {
              bold: true,
              columnSpan: 2,
              widthTwips: sec4Cols[3] + sec4Cols[4],
              align: AlignmentType.CENTER,
              marginTB: 22,
            }),
            simpleCell('Remarks\n(Pls. give concern wise Breakup)', {
              bold: true,
              rowSpan: 2,
              widthTwips: sec4Cols[5],
              align: AlignmentType.CENTER,
              marginTB: 22,
            }),
          ],
        }),
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('Borrower', { bold: true, align: AlignmentType.CENTER, widthTwips: sec4Cols[1], marginTB: 20 }),
            simpleCell('Guarantor', { bold: true, align: AlignmentType.CENTER, widthTwips: sec4Cols[2], marginTB: 20 }),
            simpleCell('Borrower', { bold: true, align: AlignmentType.CENTER, widthTwips: sec4Cols[3], marginTB: 20 }),
            simpleCell('Guarantor', { bold: true, align: AlignmentType.CENTER, widthTwips: sec4Cols[4], marginTB: 20 }),
          ],
        }),
        ...sec4Rows.map(
          (r) =>
            new TableRow({
              cantSplit: true,
              children: [
                simpleCell(r.status, { bold: /TOTAL/i.test(r.status), widthTwips: sec4Cols[0], marginTB: 20 }),
                simpleCell(r.unitBorrower, { align: AlignmentType.CENTER, bold: /TOTAL/i.test(r.status), widthTwips: sec4Cols[1], marginTB: 20 }),
                simpleCell(r.unitGuarantor, { align: AlignmentType.CENTER, widthTwips: sec4Cols[2], marginTB: 20 }),
                simpleCell(r.otherBorrower, { align: AlignmentType.CENTER, widthTwips: sec4Cols[3], marginTB: 20 }),
                simpleCell(r.otherGuarantor, { align: AlignmentType.CENTER, widthTwips: sec4Cols[4], marginTB: 20 }),
                simpleCell(r.remarks, { widthTwips: sec4Cols[5], marginTB: 20 }),
              ],
            })
        ),
      ],
    })
  );

  // Section 5 (Legal Action Status)
  const sec5Rows =
    bp?.section5Rows && bp.section5Rows.length > 0
      ? bp.section5Rows
      : [{ sl: '', typeOfCase: '', caseNo: '', filingDate: '', amount: '', previousDate: '', nextDate: '', presentStatus: '' }];
  const sec5Cols = pctWidths([5, 16, 13, 12, 12, 12, 12, 18]);

  body.push(
    p(
      [
        txt('5. Legal Action Status as on Memo Date:', { bold: true, underline: true }),
        ...(bp?.section5StatusNote ? [txt(` ${bp.section5StatusNote}`, { bold: true })] : []),
      ],
      { before: 50, after: 20 }
    ),
    new Table({
      width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: sec5Cols,
      rows: [
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('Sl', { bold: true, align: AlignmentType.CENTER, widthTwips: sec5Cols[0], marginTB: 22 }),
            simpleCell('Type of Case', { bold: true, widthTwips: sec5Cols[1], marginTB: 22 }),
            simpleCell('Case No.', { bold: true, widthTwips: sec5Cols[2], marginTB: 22 }),
            simpleCell('Filling date', { bold: true, align: AlignmentType.CENTER, widthTwips: sec5Cols[3], marginTB: 22 }),
            simpleCell('Amount', { bold: true, align: AlignmentType.CENTER, widthTwips: sec5Cols[4], marginTB: 22 }),
            simpleCell('Previous date', { bold: true, align: AlignmentType.CENTER, widthTwips: sec5Cols[5], marginTB: 22 }),
            simpleCell('Next date', { bold: true, align: AlignmentType.CENTER, widthTwips: sec5Cols[6], marginTB: 22 }),
            simpleCell('Present status', { bold: true, widthTwips: sec5Cols[7], marginTB: 22 }),
          ],
        }),
        ...sec5Rows.map((r) => {
          const isEmpty = !r.sl && !r.typeOfCase && !r.caseNo;
          const pad = isEmpty ? 120 : 25;
          return new TableRow({
            cantSplit: true,
            children: [
              simpleCell(r.sl, { align: AlignmentType.CENTER, widthTwips: sec5Cols[0], marginTB: pad }),
              simpleCell(r.typeOfCase, { widthTwips: sec5Cols[1], marginTB: pad }),
              simpleCell(r.caseNo, { widthTwips: sec5Cols[2], marginTB: pad }),
              simpleCell(r.filingDate, { align: AlignmentType.CENTER, widthTwips: sec5Cols[3], marginTB: pad }),
              simpleCell(r.amount, { align: AlignmentType.CENTER, widthTwips: sec5Cols[4], marginTB: pad }),
              simpleCell(r.previousDate, { align: AlignmentType.CENTER, widthTwips: sec5Cols[5], marginTB: pad }),
              simpleCell(r.nextDate, { align: AlignmentType.CENTER, widthTwips: sec5Cols[6], marginTB: pad }),
              simpleCell(r.presentStatus, { widthTwips: sec5Cols[7], marginTB: pad }),
            ],
          });
        }),
      ],
    })
  );

  // Section 6 (Audit, Compliance — exact 1-6 rows & columns matching IC Memo default.pdf)
  const defaultSec6 = [
    { sl: '1', authority: 'IC & CD', lastInspectionDate: '', objectionStatus: '', objections: '', branchReply: '' },
    { sl: '2', authority: 'DBI, Bangladesh Bank', lastInspectionDate: '', objectionStatus: '', objections: '', branchReply: '' },
    { sl: '3', authority: 'DOS, Bangladesh Bank', lastInspectionDate: '', objectionStatus: '', objections: '', branchReply: '' },
    { sl: '4', authority: 'BFIU, Bangladesh Bank', lastInspectionDate: '', objectionStatus: '', objections: '', branchReply: '' },
    { sl: '5', authority: 'BRD, Bangladesh Bank', lastInspectionDate: '', objectionStatus: '', objections: '', branchReply: '' },
    { sl: '6', authority: 'ACC(Anti-Corruption Commission)', lastInspectionDate: '', objectionStatus: '', objections: '', branchReply: '' },
  ];
  const sec6Rows = bp?.section6Rows && bp.section6Rows.length > 0 ? bp.section6Rows : defaultSec6;
  const sec6Cols = pctWidths([5, 24, 18, 15, 19, 19]);

  body.push(
    p(
      [
        txt('6. Audit, Compliance and Regulatory Authority Related Status:', { bold: true, underline: true }),
        ...(bp?.section6StatusNote ? [txt(` ${bp.section6StatusNote}`, { bold: true })] : []),
      ],
      { before: 40, after: 15 }
    ),
    new Table({
      width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: sec6Cols,
      rows: [
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('Sl', { bold: true, align: AlignmentType.CENTER, widthTwips: sec6Cols[0], marginTB: 18 }),
            simpleCell('Name of the Authority', { bold: true, widthTwips: sec6Cols[1], marginTB: 18 }),
            simpleCell('Last Inspection /Report Date', { bold: true, align: AlignmentType.CENTER, widthTwips: sec6Cols[2], marginTB: 18 }),
            simpleCell('Objection Status', { bold: true, align: AlignmentType.CENTER, widthTwips: sec6Cols[3], marginTB: 18 }),
            simpleCell('Objections (If yes)', { bold: true, widthTwips: sec6Cols[4], marginTB: 18 }),
            simpleCell('Branch Reply/ Current Position', { bold: true, widthTwips: sec6Cols[5], marginTB: 18 }),
          ],
        }),
        ...sec6Rows.map(
          (r) =>
            new TableRow({
              cantSplit: true,
              children: [
                simpleCell(r.sl, { align: AlignmentType.CENTER, widthTwips: sec6Cols[0], marginTB: 16 }),
                simpleCell(r.authority, { widthTwips: sec6Cols[1], marginTB: 16 }),
                simpleCell(r.lastInspectionDate, { align: AlignmentType.CENTER, widthTwips: sec6Cols[2], marginTB: 16 }),
                simpleCell(r.objectionStatus, { align: AlignmentType.CENTER, widthTwips: sec6Cols[3], marginTB: 16 }),
                simpleCell(r.objections, { widthTwips: sec6Cols[4], marginTB: 16 }),
                simpleCell(r.branchReply, { widthTwips: sec6Cols[5], marginTB: 16 }),
              ],
            })
        ),
      ],
    })
  );

  // Section 7 (Security)
  const defaultSec7Primary = [
    { particulars: 'i) Hypothecation of Stock as on …..', value: '' },
    { particulars: 'ii) Hypothecation of Machinery', value: '' },
    { particulars: 'iii) Assignment of Bills against Work Order', value: '' },
    { particulars: 'iv) Margin held against existing LC & BG liability as on……..', value: '' },
  ];
  const sec7Primary =
    bp?.section7PrimaryRows && bp.section7PrimaryRows.length > 0 ? bp.section7PrimaryRows : defaultSec7Primary;
  const hasSec7CollateralData = hasCollateralSectionData(bp);
  const schedules = (bp?.section7CollateralSchedules ?? []).filter((s) => s.trim() !== '');
  const valRows = bp?.section7ValuationRows ?? [];

  const sec7PrimCols = pctWidths([75, 25]);
  const sec7ValCols = pctWidths([13, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7]);

  body.push(
    p([txt('7. Security:', { bold: true, underline: true })], { before: 40, after: 12 }),
    p(
      [
        txt('(i)  ', { bold: true }),
        txt('Primary:', { bold: true, underline: true }),
        ...(bp?.section7PrimaryNote ? [txt(` ${bp.section7PrimaryNote}`, { bold: true })] : []),
      ],
      { indentLeft: 120, before: 10, after: 12 }
    ),
    new Table({
      width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: sec7PrimCols,
      rows: [
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('Particulars', { bold: true, align: AlignmentType.CENTER, widthTwips: sec7PrimCols[0], marginTB: 18 }),
            simpleCell('Value', { bold: true, widthTwips: sec7PrimCols[1], align: AlignmentType.CENTER, marginTB: 18 }),
          ],
        }),
        ...sec7Primary.map(
          (r) =>
            new TableRow({
              cantSplit: true,
              children: [
                simpleCell(r.particulars, { widthTwips: sec7PrimCols[0], marginTB: 16 }),
                simpleCell(r.value, { align: AlignmentType.CENTER, widthTwips: sec7PrimCols[1], marginTB: 16 }),
              ],
            })
        ),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('Total value of primary security', {
              bold: true,
              align: AlignmentType.CENTER,
              widthTwips: sec7PrimCols[0],
              marginTB: 18,
            }),
            simpleCell(bp?.section7PrimaryTotal || '', {
              bold: true,
              align: AlignmentType.CENTER,
              widthTwips: sec7PrimCols[1],
              marginTB: 18,
            }),
          ],
        }),
      ],
    }),
    p(
      [
        txt('(ii)  ', { bold: true }),
        txt('Collateral:', { bold: true, underline: true }),
        ...(bp?.section7CollateralNote ? [txt(` ${bp.section7CollateralNote}`, { bold: true })] : []),
      ],
      { indentLeft: 120, before: 28, after: 12 }
    ),
    ...(hasSec7CollateralData
      ? [
          ...schedules.map((s) => p([txt(s, { size: SZ_BODY })], { indentLeft: 120, before: 12, after: 12 })),
          ...(valRows.length > 0
            ? [
                new Table({
                  width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
                  layout: TableLayoutType.FIXED,
                  columnWidths: sec7ValCols,
                  rows: [
                    new TableRow({
                      tableHeader: true,
                      cantSplit: true,
                      children: [
                        simpleCell('Schedule', {
                          bold: true,
                          size: SZ_SMALL,
                          rowSpan: 4,
                          widthTwips: sec7ValCols[0],
                          vAlign: VerticalAlign.CENTER,
                          marginTB: 16,
                        }),
                        simpleCell('Value of the mortgaged properties as assessed', {
                          bold: true,
                          size: SZ_SMALL,
                          columnSpan: 10,
                          widthTwips: BODY_WIDTH_TWIPS - sec7ValCols[0],
                          align: AlignmentType.CENTER,
                          marginTB: 16,
                        }),
                      ],
                    }),
                    new TableRow({
                      tableHeader: true,
                      cantSplit: true,
                      children: [
                        simpleCell('At the time of allowing investment', {
                          bold: true,
                          size: SZ_SMALL,
                          columnSpan: 4,
                          widthTwips: sec7ValCols[1] + sec7ValCols[2] + sec7ValCols[3] + sec7ValCols[4],
                          align: AlignmentType.CENTER,
                          marginTB: 14,
                        }),
                        simpleCell('At present', {
                          bold: true,
                          size: SZ_SMALL,
                          columnSpan: 6,
                          widthTwips: sec7ValCols[5] + sec7ValCols[6] + sec7ValCols[7] + sec7ValCols[8] + sec7ValCols[9] + sec7ValCols[10],
                          align: AlignmentType.CENTER,
                          marginTB: 14,
                        }),
                      ],
                    }),
                    new TableRow({
                      tableHeader: true,
                      cantSplit: true,
                      children: [
                        simpleCell(bp?.section7ValuationDates?.origBranchDate ? `By Branch\non ${bp.section7ValuationDates.origBranchDate}` : 'By Branch\non………..', { bold: true, size: SZ_SMALL, columnSpan: 2, widthTwips: sec7ValCols[1] + sec7ValCols[2], align: AlignmentType.CENTER, marginTB: 14 }),
                        simpleCell(bp?.section7ValuationDates?.origSurvDate ? `Surveyor\non ${bp.section7ValuationDates.origSurvDate}` : 'Surveyor\non……………..', { bold: true, size: SZ_SMALL, columnSpan: 2, widthTwips: sec7ValCols[3] + sec7ValCols[4], align: AlignmentType.CENTER, marginTB: 14 }),
                        simpleCell(bp?.section7ValuationDates?.presBranchDate ? `By Branch\non ${bp.section7ValuationDates.presBranchDate}` : 'By Branch\non……………. ', { bold: true, size: SZ_SMALL, columnSpan: 2, widthTwips: sec7ValCols[5] + sec7ValCols[6], align: AlignmentType.CENTER, marginTB: 14 }),
                        simpleCell(bp?.section7ValuationDates?.presSurvDate ? `Surveyor\non ${bp.section7ValuationDates.presSurvDate}` : 'Surveyor\non………….', { bold: true, size: SZ_SMALL, columnSpan: 2, widthTwips: sec7ValCols[7] + sec7ValCols[8], align: AlignmentType.CENTER, marginTB: 14 }),
                        simpleCell(bp?.section7ValuationDates?.presAvDate ? `By AV Cell\non ${bp.section7ValuationDates.presAvDate}` : 'By AV Cell\non……………', { bold: true, size: SZ_SMALL, columnSpan: 2, widthTwips: sec7ValCols[9] + sec7ValCols[10], align: AlignmentType.CENTER, marginTB: 14 }),
                      ],
                    }),
                    new TableRow({
                      tableHeader: true,
                      cantSplit: true,
                      children: [
                        simpleCell('MV', { bold: true, size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[1], marginTB: 14 }),
                        simpleCell('FSV', { bold: true, size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[2], marginTB: 14 }),
                        simpleCell('MV', { bold: true, size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[3], marginTB: 14 }),
                        simpleCell('FSV', { bold: true, size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[4], marginTB: 14 }),
                        simpleCell('MV', { bold: true, size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[5], marginTB: 14 }),
                        simpleCell('FSV', { bold: true, size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[6], marginTB: 14 }),
                        simpleCell('MV', { bold: true, size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[7], marginTB: 14 }),
                        simpleCell('FSV', { bold: true, size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[8], marginTB: 14 }),
                        simpleCell('MV', { bold: true, size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[9], marginTB: 14 }),
                        simpleCell('FSV', { bold: true, size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[10], marginTB: 14 }),
                      ],
                    }),
                    ...valRows.map(
                      (r) =>
                        new TableRow({
                          cantSplit: true,
                          children: [
                            simpleCell(r.schedule, {
                              size: SZ_SMALL,
                              bold: /Grand/i.test(r.schedule),
                              widthTwips: sec7ValCols[0],
                              marginTB: 16,
                            }),
                            simpleCell(r.origBranchMv, { size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[1], marginTB: 16 }),
                            simpleCell(r.origBranchFsv, { size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[2], marginTB: 16 }),
                            simpleCell(r.origSurvMv, { size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[3], marginTB: 16 }),
                            simpleCell(r.origSurvFsv, { size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[4], marginTB: 16 }),
                            simpleCell(r.presBranchMv, { size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[5], marginTB: 16 }),
                            simpleCell(r.presBranchFsv, { size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[6], marginTB: 16 }),
                            simpleCell(r.presSurvMv, { size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[7], marginTB: 16 }),
                            simpleCell(r.presSurvFsv, { size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[8], marginTB: 16 }),
                            simpleCell(r.presAvMv, { size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[9], marginTB: 16 }),
                            simpleCell(r.presAvFsv, { size: SZ_SMALL, align: AlignmentType.CENTER, widthTwips: sec7ValCols[10], marginTB: 16 }),
                          ],
                        })
                    ),
                    new TableRow({
                      cantSplit: true,
                      children: [
                        simpleCell(
                          `Outstanding to Lowest Security value Coverage (%): ${bp?.section7CoveragePct || '……………..%'}`,
                          {
                            bold: true,
                            size: SZ_SMALL,
                            columnSpan: 11,
                            align: AlignmentType.CENTER,
                            widthTwips: BODY_WIDTH_TWIPS,
                            marginTB: 18,
                          }
                        ),
                      ],
                    }),
                  ],
                }),
              ]
            : []),
        ]
      : []),
    p([txt('(iii)  Others:', { bold: true })], { indentLeft: 120, before: 28, after: 10 }),
    p([txt('a.  Usual Charge documents.', { bold: true })], { indentLeft: 360, before: 8, after: 8 }),
    p([txt('b.  Acceptance of Branch Sanction by the Client.', { bold: true })], { indentLeft: 360, before: 8, after: 12 }),
    ...(memo.sec7OthersNote
      ? memo.sec7OthersNote
          .split('\n')
          .map((l) => l.trim())
          .filter(
            (l) =>
              Boolean(l) &&
              !/^a\.\s*Usual\s+Charge\s+documents\.?$/i.test(l) &&
              !/^b\.\s*Acceptance\s+of\s+Branch\s+Sanction\s+by\s+the\s+Client\.?$/i.test(l)
          )
          .map((line) => p([txt(line, { size: SZ_BODY })], { indentLeft: 360, before: 8, after: 8 }))
      : [])
  );

  // Section 8 (Source of Repayment)
  body.push(
    p(
      [
        txt('8. Source of Repayment: ', { bold: true, underline: true }),
        txt(memo.sourceOfRepayment || ''),
      ],
      { before: 30, after: 20 }
    )
  );

  // Section 9 (Sequence of Head Office Sanction(S) — 2 default blank rows matching IC Memo default.pdf)
  const sec9Rows =
    bp?.section9Rows && bp.section9Rows.length > 0
      ? bp.section9Rows
      : [
          { sl: '', referenceNo: '', date: '', limit: '', remarks: '' },
          { sl: '', referenceNo: '', date: '', limit: '', remarks: '' },
        ];
  const sec9Cols = pctWidths([7, 36, 16, 15, 26]);

  body.push(
    p([txt('9. Sequence of Head Office Sanction(S):', { bold: true, underline: true })], { before: 30, after: 15 }),
    new Table({
      width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: sec9Cols,
      rows: [
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('SL', { bold: true, align: AlignmentType.CENTER, widthTwips: sec9Cols[0], marginTB: 18 }),
            simpleCell('HO Sanction Reference No.', { bold: true, align: AlignmentType.CENTER, widthTwips: sec9Cols[1], marginTB: 18 }),
            simpleCell('Date', { bold: true, align: AlignmentType.CENTER, widthTwips: sec9Cols[2], marginTB: 18 }),
            simpleCell('Limit', { bold: true, align: AlignmentType.CENTER, widthTwips: sec9Cols[3], marginTB: 18 }),
            simpleCell('Remarks', { bold: true, align: AlignmentType.CENTER, widthTwips: sec9Cols[4], marginTB: 18 }),
          ],
        }),
        ...sec9Rows.map(
          (r) =>
            new TableRow({
              cantSplit: true,
              children: [
                simpleCell(r.sl, { align: AlignmentType.CENTER, widthTwips: sec9Cols[0], marginTB: 28 }),
                simpleCell(r.referenceNo, { widthTwips: sec9Cols[1], marginTB: 28 }),
                simpleCell(r.date, { align: AlignmentType.CENTER, widthTwips: sec9Cols[2], marginTB: 28 }),
                simpleCell(r.limit, { align: AlignmentType.CENTER, widthTwips: sec9Cols[3], marginTB: 28 }),
                simpleCell(r.remarks, { widthTwips: sec9Cols[4], marginTB: 28 }),
              ],
            })
        ),
      ],
    })
  );

  // Section 10 (Brief Particulars of the Client — numbered 01..21 matching IC Memo default.pdf Page 3)
  const sp = bp?.section10Particulars;
  const sec10Cols = pctWidths([6, 37, 4, 53]);
  const sec10Rows: TableRow[] = [
    new TableRow({
      cantSplit: true,
      children: [
        simpleCell('01', { align: AlignmentType.CENTER, widthTwips: sec10Cols[0], marginTB: 14 }),
        simpleCell('Name of the Client', { widthTwips: sec10Cols[1], marginTB: 14 }),
        simpleCell(':', { bold: true, widthTwips: sec10Cols[2], align: AlignmentType.CENTER, marginTB: 14 }),
        simpleCell(sp?.nameOfClient || '', { widthTwips: sec10Cols[3], marginTB: 14 }),
      ],
    }),
    new TableRow({
      cantSplit: true,
      children: [
        simpleCell('02', { align: AlignmentType.CENTER, widthTwips: sec10Cols[0], marginTB: 14 }),
        simpleCell('Unique Customer ID', { widthTwips: sec10Cols[1], marginTB: 14 }),
        simpleCell(':', { bold: true, widthTwips: sec10Cols[2], align: AlignmentType.CENTER, marginTB: 14 }),
        simpleCell(sp?.uniqueCustomerId || '', { widthTwips: sec10Cols[3], marginTB: 14 }),
      ],
    }),
    new TableRow({
      cantSplit: true,
      children: [
        simpleCell('03', { align: AlignmentType.CENTER, widthTwips: sec10Cols[0], marginTB: 14 }),
        simpleCell('AWCD/MSD Account with opening date', { widthTwips: sec10Cols[1], marginTB: 14 }),
        simpleCell(':', { bold: true, widthTwips: sec10Cols[2], align: AlignmentType.CENTER, marginTB: 14 }),
        simpleCell(sp?.awcdMsdAccount || '', { widthTwips: sec10Cols[3], marginTB: 14 }),
      ],
    }),
    new TableRow({
      cantSplit: true,
      children: [
        simpleCell('04', { align: AlignmentType.CENTER, widthTwips: sec10Cols[0], marginTB: 14 }),
        simpleCell('Business Type/Nature', { widthTwips: sec10Cols[1], marginTB: 14 }),
        simpleCell(':', { bold: true, widthTwips: sec10Cols[2], align: AlignmentType.CENTER, marginTB: 14 }),
        simpleCell(sp?.businessTypeNature || '', { widthTwips: sec10Cols[3], marginTB: 14 }),
      ],
    }),
    new TableRow({
      cantSplit: true,
      children: [
        simpleCell('05', { align: AlignmentType.CENTER, widthTwips: sec10Cols[0], marginTB: 14 }),
        simpleCell('Business Management Type', { widthTwips: sec10Cols[1], marginTB: 14 }),
        simpleCell(':', { bold: true, widthTwips: sec10Cols[2], align: AlignmentType.CENTER, marginTB: 14 }),
        simpleCell(sp?.businessManagementType || '', { widthTwips: sec10Cols[3], marginTB: 14 }),
      ],
    }),
    new TableRow({
      cantSplit: true,
      children: [
        simpleCell('06', { align: AlignmentType.CENTER, widthTwips: sec10Cols[0], marginTB: 14 }),
        simpleCell('Client Type', { widthTwips: sec10Cols[1], marginTB: 14 }),
        simpleCell(':', { bold: true, widthTwips: sec10Cols[2], align: AlignmentType.CENTER, marginTB: 14 }),
        simpleCell(sp?.clientType || '', { widthTwips: sec10Cols[3], marginTB: 14 }),
      ],
    }),
    // 07 spans 2 rows
    new TableRow({
      cantSplit: true,
      children: [
        simpleCell('07', { align: AlignmentType.CENTER, rowSpan: 2, widthTwips: sec10Cols[0], vAlign: VerticalAlign.CENTER, marginTB: 14 }),
        simpleCell('Key Person with Phone No.', { widthTwips: sec10Cols[1], marginTB: 14 }),
        simpleCell(':', { bold: true, widthTwips: sec10Cols[2], align: AlignmentType.CENTER, marginTB: 14 }),
        simpleCell(sp?.keyPersonPhone || '', { widthTwips: sec10Cols[3], marginTB: 14 }),
      ],
    }),
    new TableRow({
      cantSplit: true,
      children: [
        simpleCell('Address', { widthTwips: sec10Cols[1], marginTB: 14 }),
        simpleCell(':', { bold: true, widthTwips: sec10Cols[2], align: AlignmentType.CENTER, marginTB: 14 }),
        simpleCell(sp?.address || '', { widthTwips: sec10Cols[3], marginTB: 14 }),
      ],
    }),
    // 08 spans 2 rows
    new TableRow({
      cantSplit: true,
      children: [
        simpleCell('08', { align: AlignmentType.CENTER, rowSpan: 2, widthTwips: sec10Cols[0], vAlign: VerticalAlign.CENTER, marginTB: 14 }),
        simpleCell('Office/Business Address', { widthTwips: sec10Cols[1], marginTB: 14 }),
        simpleCell(':', { bold: true, widthTwips: sec10Cols[2], align: AlignmentType.CENTER, marginTB: 14 }),
        simpleCell(sp?.officeBusinessAddress || '', { widthTwips: sec10Cols[3], marginTB: 14 }),
      ],
    }),
    new TableRow({
      cantSplit: true,
      children: [
        simpleCell('Factory Address', { widthTwips: sec10Cols[1], marginTB: 14 }),
        simpleCell(':', { bold: true, widthTwips: sec10Cols[2], align: AlignmentType.CENTER, marginTB: 14 }),
        simpleCell(sp?.factoryAddress || '', { widthTwips: sec10Cols[3], marginTB: 14 }),
      ],
    }),
    ...[
      ['09', 'Purpose of Investment', sp?.purposeOfInvestment || ''],
      ['10', 'Limit of Investment', sp?.limitOfInvestment || ''],
      ['11', 'Mode of Investment', sp?.modeOfInvestment || ''],
      ['12', 'Last Visit Date', sp?.lastVisitDate || ''],
      ['13', 'Stock Position', sp?.stockPosition || ''],
      ['14', 'Fixed Asset', sp?.fixedAsset || ''],
      ['15', 'Business Net Worth', sp?.businessNetWorth || ''],
      ['16', 'Insurance Coverage', sp?.insuranceCoverage || ''],
      ['17', 'Trade License & Validity', sp?.tradeLicenseValidity || ''],
      ['18', 'Other Regulatory Documents', sp?.otherRegulatoryDocuments || ''],
      ['19', 'Date of Original Investment', sp?.dateOfOriginalInvestment || ''],
    ].map(
      ([idx, label, val]) =>
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell(idx, { align: AlignmentType.CENTER, widthTwips: sec10Cols[0], marginTB: 14 }),
            simpleCell(label, { widthTwips: sec10Cols[1], marginTB: 14 }),
            simpleCell(':', { bold: true, widthTwips: sec10Cols[2], align: AlignmentType.CENTER, marginTB: 14 }),
            simpleCell(val, { widthTwips: sec10Cols[3], marginTB: 14 }),
          ],
        })
    ),
    // 20 with superscript st
    new TableRow({
      cantSplit: true,
      children: [
        simpleCell('20', { align: AlignmentType.CENTER, widthTwips: sec10Cols[0], marginTB: 14 }),
        cell(
          [
            p(
              [
                txt('1', { size: SZ_BODY }),
                txt('st', { size: SZ_BODY, superScript: true }),
                txt(' Disbursement Manager', { size: SZ_BODY }),
              ],
              { before: 10, after: 10, line: 225 }
            ),
          ],
          { widthTwips: sec10Cols[1], marginTB: 14 }
        ),
        simpleCell(':', { bold: true, widthTwips: sec10Cols[2], align: AlignmentType.CENTER, marginTB: 14 }),
        simpleCell(sp?.firstDisbursementManager || '', { widthTwips: sec10Cols[3], marginTB: 14 }),
      ],
    }),
    new TableRow({
      cantSplit: true,
      children: [
        simpleCell('21', { align: AlignmentType.CENTER, widthTwips: sec10Cols[0], marginTB: 14 }),
        simpleCell('First Date of Classification with Status', { widthTwips: sec10Cols[1], marginTB: 14 }),
        simpleCell(sp?.firstDateOfClassification ? ':' : '', { bold: true, widthTwips: sec10Cols[2], align: AlignmentType.CENTER, marginTB: 14 }),
        simpleCell(sp?.firstDateOfClassification || '', { widthTwips: sec10Cols[3], marginTB: 14 }),
      ],
    }),
  ];

  body.push(
    p([txt('10. Brief Particulars of the Client:', { bold: true, underline: true })], {
      before: 0,
      after: 18,
      pageBreakBefore: true,
    }),
    new Table({
      width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: sec10Cols,
      rows: sec10Rows,
    })
  );

  // Particulars of Proprietor/Partner/Directors (1 default blank row matching IC Memo default.pdf Page 3)
  const dirRows =
    bp?.section10Directors && bp.section10Directors.length > 0
      ? bp.section10Directors
      : [{ name: '', age: '', education: '', designation: '', sharePct: '', experience: '', netWorth: '' }];
  const includeDirNetWorth = dirRows.some((d) => d.netWorth.trim() !== '');
  const dirCols = includeDirNetWorth
    ? pctWidths([24, 8, 15, 16, 11, 14, 12])
    : pctWidths([28, 9, 17, 17, 13, 16]);

  body.push(
    p([txt('•  Particular of the ✓Proprietor/Partner/Directors:', { bold: true, underline: true })], { before: 35, after: 15 }),
    new Table({
      width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: dirCols,
      rows: [
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('Name of the Proprietor', { bold: true, align: AlignmentType.CENTER, widthTwips: dirCols[0], marginTB: 18 }),
            simpleCell('Age', { bold: true, align: AlignmentType.CENTER, widthTwips: dirCols[1], marginTB: 18 }),
            simpleCell('Education', { bold: true, align: AlignmentType.CENTER, widthTwips: dirCols[2], marginTB: 18 }),
            simpleCell('Designation', { bold: true, align: AlignmentType.CENTER, widthTwips: dirCols[3], marginTB: 18 }),
            simpleCell('Share (%)', { bold: true, align: AlignmentType.CENTER, widthTwips: dirCols[4], marginTB: 18 }),
            simpleCell('Experience', { bold: true, align: AlignmentType.CENTER, widthTwips: dirCols[5], marginTB: 18 }),
            ...(includeDirNetWorth
              ? [simpleCell('Net worth', { bold: true, align: AlignmentType.CENTER, widthTwips: dirCols[6], marginTB: 18 })]
              : []),
          ],
        }),
        ...dirRows.map(
          (d) =>
            new TableRow({
              cantSplit: true,
              children: [
                simpleCell(d.name, { widthTwips: dirCols[0], marginTB: 28 }),
                simpleCell(d.age, { align: AlignmentType.CENTER, widthTwips: dirCols[1], marginTB: 28 }),
                simpleCell(d.education, { widthTwips: dirCols[2], marginTB: 28 }),
                simpleCell(d.designation, { widthTwips: dirCols[3], marginTB: 28 }),
                simpleCell(d.sharePct, { align: AlignmentType.CENTER, widthTwips: dirCols[4], marginTB: 28 }),
                simpleCell(d.experience, { align: AlignmentType.CENTER, widthTwips: dirCols[5], marginTB: 28 }),
                ...(includeDirNetWorth
                  ? [simpleCell(d.netWorth, { align: AlignmentType.CENTER, widthTwips: dirCols[6], marginTB: 28 })]
                  : []),
              ],
            })
        ),
      ],
    })
  );

  // Remarks: Director of any Bank/FI/Insurance (default 2-row with merged N/A matching IC Memo default.pdf Page 3)
  const hasBankDirData = Boolean(bp?.section10BankDirectors && bp.section10BankDirectors.length > 0);
  const bankDirCols = pctWidths([22, 22, 18, 19, 19]);
  const bankDirTableRows: TableRow[] = hasBankDirData
    ? bp!.section10BankDirectors.map(
        (d) =>
          new TableRow({
            cantSplit: true,
            children: [
              simpleCell(d.name, { widthTwips: bankDirCols[0], marginTB: 22 }),
              simpleCell(d.bankNbfi, { widthTwips: bankDirCols[1], marginTB: 22 }),
              simpleCell(d.designation, { widthTwips: bankDirCols[2], marginTB: 22 }),
              simpleCell(d.sharePct, { align: AlignmentType.CENTER, widthTwips: bankDirCols[3], marginTB: 22 }),
              simpleCell(d.numShares, { align: AlignmentType.CENTER, widthTwips: bankDirCols[4], marginTB: 22 }),
            ],
          })
      )
    : [
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('-', { align: AlignmentType.CENTER, widthTwips: bankDirCols[0], marginTB: 18 }),
            simpleCell('N/A', { rowSpan: 2, vAlign: VerticalAlign.CENTER, align: AlignmentType.CENTER, widthTwips: bankDirCols[1], marginTB: 18 }),
            simpleCell('-', { align: AlignmentType.CENTER, widthTwips: bankDirCols[2], marginTB: 18 }),
            simpleCell('-', { align: AlignmentType.CENTER, widthTwips: bankDirCols[3], marginTB: 18 }),
            simpleCell('-', { align: AlignmentType.CENTER, widthTwips: bankDirCols[4], marginTB: 18 }),
          ],
        }),
        new TableRow({
          cantSplit: true,
          children: [
            simpleCell('-', { align: AlignmentType.CENTER, widthTwips: bankDirCols[0], marginTB: 18 }),
            simpleCell('-', { align: AlignmentType.CENTER, widthTwips: bankDirCols[2], marginTB: 18 }),
            simpleCell('-', { align: AlignmentType.CENTER, widthTwips: bankDirCols[3], marginTB: 18 }),
            simpleCell('-', { align: AlignmentType.CENTER, widthTwips: bankDirCols[4], marginTB: 18 }),
          ],
        }),
      ];

  body.push(
    p([txt('•  Remarks: Director of any Bank/ FI/ Insurance company:', { bold: true, underline: true })], {
      before: 35,
      after: 15,
    }),
    new Table({
      width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: bankDirCols,
      rows: [
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('Name of the Director', { bold: true, align: AlignmentType.CENTER, widthTwips: bankDirCols[0], marginTB: 18 }),
            simpleCell('Name of the bank/NBFIs', { bold: true, align: AlignmentType.CENTER, widthTwips: bankDirCols[1], marginTB: 18 }),
            simpleCell('Designation/Position', { bold: true, align: AlignmentType.CENTER, widthTwips: bankDirCols[2], marginTB: 18 }),
            simpleCell('Percentage of Shares', { bold: true, align: AlignmentType.CENTER, widthTwips: bankDirCols[3], marginTB: 18 }),
            simpleCell('Number of Shares', { bold: true, align: AlignmentType.CENTER, widthTwips: bankDirCols[4], marginTB: 18 }),
          ],
        }),
        ...bankDirTableRows,
      ],
    })
  );

  // Section 11 (Financials of The Client — 3 default rows with '-' matching IC Memo default.pdf Page 3)
  const finRows =
    bp?.section11Rows && bp.section11Rows.length > 0
      ? bp.section11Rows
      : [
          {
            year: '-',
            grossSales: bp?.section11FinancialsNote?.trim() || '-',
            grossProfit: '-',
            netProfit: '-',
            totalAsset: '-',
            totalLiabilities: '-',
            netWorth: '-',
          },
          { year: '-', grossSales: '-', grossProfit: '-', netProfit: '-', totalAsset: '-', totalLiabilities: '-', netWorth: '-' },
          { year: '-', grossSales: '-', grossProfit: '-', netProfit: '-', totalAsset: '-', totalLiabilities: '-', netWorth: '-' },
        ];
  const finCols = pctWidths([10, 15, 15, 15, 15, 15, 15]);
  body.push(
    p([txt('11. Financials of The Client:', { bold: true, underline: true })], { before: 35, after: 15 }),
    new Table({
      width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: finCols,
      rows: [
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          children: [
            simpleCell('Year', { bold: true, align: AlignmentType.CENTER, widthTwips: finCols[0], marginTB: 18 }),
            simpleCell('Gross Sales', { bold: true, align: AlignmentType.CENTER, widthTwips: finCols[1], marginTB: 18 }),
            simpleCell('Gross Profit', { bold: true, align: AlignmentType.CENTER, widthTwips: finCols[2], marginTB: 18 }),
            simpleCell('Net Profit', { bold: true, align: AlignmentType.CENTER, widthTwips: finCols[3], marginTB: 18 }),
            simpleCell('Total Asset', { bold: true, align: AlignmentType.CENTER, widthTwips: finCols[4], marginTB: 18 }),
            simpleCell('Total liabilities', { bold: true, align: AlignmentType.CENTER, widthTwips: finCols[5], marginTB: 18 }),
            simpleCell('Net Worth', { bold: true, align: AlignmentType.CENTER, widthTwips: finCols[6], marginTB: 18 }),
          ],
        }),
        ...finRows.map(
          (r) =>
            new TableRow({
              cantSplit: true,
              children: [
                simpleCell(r.year, { align: AlignmentType.CENTER, widthTwips: finCols[0], marginTB: 16 }),
                simpleCell(r.grossSales, { align: AlignmentType.CENTER, widthTwips: finCols[1], marginTB: 16 }),
                simpleCell(r.grossProfit, { align: AlignmentType.CENTER, widthTwips: finCols[2], marginTB: 16 }),
                simpleCell(r.netProfit, { align: AlignmentType.CENTER, widthTwips: finCols[3], marginTB: 16 }),
                simpleCell(r.totalAsset, { align: AlignmentType.CENTER, widthTwips: finCols[4], marginTB: 16 }),
                simpleCell(r.totalLiabilities, { align: AlignmentType.CENTER, widthTwips: finCols[5], marginTB: 16 }),
                simpleCell(r.netWorth, { align: AlignmentType.CENTER, widthTwips: finCols[6], marginTB: 16 }),
              ],
            })
        ),
      ],
    })
  );

  // Section 12 (Recommendation of The Branch — matches IC Memo default.pdf Page 3)
  const ref64 = vClean('#64#');
  const ref65 = vClean('#65#');
  body.push(
    p(
      [
        txt('12. Recommendation of The Branch:', { bold: true, underline: true }),
        ...(ref64 || ref65
          ? [txt(` The Branch Recommended the following vide Proposal Ref: ${v('#64#')} dated ${v('#65#')}`)]
          : []),
      ],
      { before: 35, after: 15 }
    )
  );
  if (memo.sec13BranchRecommendation) {
    for (const line of memo.sec13BranchRecommendation.split('\n').filter((l) => l.trim())) {
      body.push(p([txt(line.trim())], { indentLeft: 180, before: 10, after: 12 }));
    }
  }

  // Section 13 (Branch Visit Report — matches IC Memo default.pdf Page 3)
  body.push(
    p(
      [
        txt('13. Branch Visit Report:', { bold: true, underline: true }),
        ...(memo.branchVisitReport ? [txt(` ${memo.branchVisitReport}`)] : []),
      ],
      { before: 30, after: 15 }
    )
  );

  // Section 14 (Observation and Recommendation of SAMD — matches IC Memo default.pdf Page 3)
  body.push(
    p([txt('14. Observation and Recommendation of SAMD:', { bold: true, underline: true })], { before: 30, after: 12 })
  );
  if (memo.samdObservation) {
    for (const line of memo.samdObservation.split('\n').filter((l) => l.trim())) {
      body.push(p([txt(line.trim())], { indentLeft: 180, before: 10, after: 12 }));
    }
  }

  // Optional ICCD note only if explicitly populated
  if (memo.sec14IccdRecommendation && memo.sec14IccdRecommendation.trim() && !/^n\/a$/i.test(memo.sec14IccdRecommendation.trim())) {
    body.push(
      p(
        [
          txt('Recommendation of Internal Control & Compliance Division: ', { bold: true, underline: true }),
          txt(memo.sec14IccdRecommendation.trim()),
        ],
        { before: 28, after: 15 }
      )
    );
  }

  for (const sec of insertedSections) {
    body.push(
      p([txt(`${sec.sectionNumber}. ${sec.heading}:`, { bold: true, underline: true })], {
        before: 35,
        after: 12,
      })
    );
    if (sec.text && sec.text.trim()) {
      for (const line of sec.text.split('\n').filter((l) => l.trim())) {
        body.push(p([txt(line.trim())], { indentLeft: 180, before: 10, after: 14, line: 245 }));
      }
    }
  }

  // Particulars of the facility (Section 15 in IC Memo; adjusted cleanly in MEC/Board Memos)
  const sec15Cols = pctWidths([5, 24, 71]);
  const sec15Rows: Array<[string, string, string, boolean]> = [
    ['1.', 'Facility', 'Exit with Waiver under BRPD 1 Circular Letter No. 23 dated 29.06.2026', true],
    ['2.', 'Outstanding', `Tk. ${v('#25#')} million as on ${v('#68#')}.`, false],
    ['3.', 'Down Payment', `Down-payment of Tk. ${v('#35#')} Million is kept in A/C ${v('#36#')}`, false],
    ['4.', 'Waiver', `Tk. ${v('#4#')} million as on ${v('#68#')}`, false],
    ['5.', 'Settlement/Exit amount', `Tk. ${v('#27#')} Million as on ${v('#68#')}`, false],
    ['6.', 'Settlement period', `${v('#28#')}`, false],
    ['7.', 'Profit/Rent rate', 'Without charging further profit.', false],
    ['8.', 'Repayment Method', 'Lump sum.', false],
  ];
  body.push(
    p([txt(`${particularsSecNum}. Particulars of the facility:`, { bold: true, underline: true })], { before: 35, after: 12 }),
    new Table({
      width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      columnWidths: sec15Cols,
      rows: sec15Rows.map(
        ([sl, label, val, isBold]) =>
          new TableRow({
            cantSplit: true,
            children: [
              simpleCell(sl, { align: AlignmentType.CENTER, widthTwips: sec15Cols[0], marginTB: 16 }),
              simpleCell(label, { widthTwips: sec15Cols[1], marginTB: 16 }),
              simpleCell(val, { bold: isBold, widthTwips: sec15Cols[2], marginTB: 16 }),
            ],
          })
      ),
    })
  );

  // Section 16 (Special Term(s) & Condition(s) — i..xiv verbatim from IC Memo default.pdf Page 4)
  const terms: Array<[string, string, boolean]> = [
    [
      'i.',
      'The final settlement amount will be determined at the date of execution of settlement considering up to date liability position.',
      false,
    ],
    [
      'ii.',
      'The Branch must ensure adjustment of all non-funded liabilities (L/C, Bank Guarantee, Credit Card etc.) before allowing final redemption of the mortgaged collateral security(s). The Branch must also ensure that any encashable security (Margin for Bank Guarantee, L/C, MTDR, Scheme deposit in the name of the client) including collateral is properly mentioned in the proposal. If any encashable security (Margin for Bank Guarantee, L/C, MTDR, Scheme deposit in the name of the client) is found not mentioned in the proposal and later encashed in favor of the client, the Manager will be held responsible.',
      false,
    ],
    [
      'iii.',
      'Branch should be utmost sincere to protect bank interest in the course of execution partial redemption.',
      false,
    ],
    [
      'iv.',
      'The client shall settle the approved settlement amount in full from its own source within 7 days from receiving the sanction advice.',
      false,
    ],
    [
      'v.',
      'No portion of the principal amount and Other Govt. Charges/Taxes shall be waived.',
      false,
    ],
    [
      'vi.',
      'The waiver shall be effective only upon realization of the full approved settlement amount within the stipulated period.',
      false,
    ],
    [
      'vii.',
      'Accrued Compensation/unapplied profit up to final adjustment shall be dealt with as per sanction terms and Bangladesh Bank instructions.',
      false,
    ],
    [
      'viii.',
      'The branch shall ensure recovery of legal costs, excise duties, etc. from the client’s account. No NOC shall be issued until full realization of all such dues.',
      false,
    ],
    [
      'ix.',
      'If the customer fails to repay the dues within the stipulated time, the bank will take necessary legal action to recover the investment outstanding.',
      false,
    ],
    [
      'x.',
      'In the event of failure to settle the outstanding liability as per the sanctioned terms, the waiver facility shall cease to be effective, and recovery shall continue in accordance with the applicable rules, regulations, and policies of the Bank.',
      false,
    ],
    [
      'xi.',
      'The approval shall be effective subject to the branch’s compliance with all applicable regulatory norms, including directives of Bangladesh Bank and guidelines, circulars, letters, and instructions issued by Union Bank Unit of Sammilito Islami Bank PLC from time to time.',
      false,
    ],
    [
      'xii.',
      'The Branch shall complete all necessary accounting, classification, documentation and compliance formalities after full settlement of the liability.',
      false,
    ],
    [
      'xiii.',
      'The exit formalities shall be completed under the guidance of the FAD, ICT, and CIB cell under IAD division of Union Bank Unit of Sammilito Islami Bank PLC',
      false,
    ],
    [
      'xiv.',
      'The branch shall release the original title deed and other property-related documents only after full settlement of all investment and other liabilities with the branch and any other branches of Union Bank Unit of Sammilito Islami Bank PLC.',
      false,
    ],
  ];

  body.push(
    p([txt(`${termsSecNum}.Special Term(s) & Condition(s):`, { bold: true, underline: true })], { before: 35, after: 10 }),
    p(
      [txt('If the proposal approved, the branch is advised to comply the following special terms and conditions:')],
      { indentLeft: 240, before: 8, after: 12 }
    ),
    ...terms.map(([num, clause, isBold]) =>
      p([txt(`${num}\t`, { bold: isBold }), txt(clause, { bold: isBold })], {
        indentLeft: 420,
        before: 10,
        after: 10,
        line: 225,
      })
    )
  );

  if (options.extraPreviewSections && options.extraPreviewSections.length > 0) {
    for (const extra of options.extraPreviewSections) {
      if (!extra.heading?.trim() && !extra.content?.trim()) continue;
      if (extra.heading?.trim()) {
        body.push(p([txt(extra.heading.trim(), { bold: true, underline: true })], { before: 30, after: 10 }));
      }
      if (extra.content?.trim()) {
        for (const line of extra.content.split('\n').filter((l) => l.trim())) {
          body.push(p([txt(line.trim())], { indentLeft: 180, before: 8, after: 10 }));
        }
      }
    }
  }

  if (options.includeClosingBlock !== false) {
    // Closing box and 2x2 Signatories matching IC Memo default.pdf Page 4
    const sigCols = pctWidths([50, 50]);
    body.push(
      p([], { before: 24, after: 16 }),
      new Table({
        width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        columnWidths: [BODY_WIDTH_TWIPS],
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              simpleCell('The proposal is hereby placed before the Investment Committee for kind recommendation.', {
                bold: true,
                align: AlignmentType.CENTER,
                size: SZ_BODY,
                widthTwips: BODY_WIDTH_TWIPS,
                borders: ALL_THIN_BORDERS,
                marginTB: 28,
              }),
            ],
          }),
        ],
      }),
      new Table({
        width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        columnWidths: sigCols,
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              cell(
                [
                  p([txt('Mohammad Towhidul Akbar Tuhin', { bold: true })], { before: 220, after: 10 }),
                  p([txt('Officer, SAMD, HO')], { before: 0, after: 10 }),
                ],
                { widthTwips: sigCols[0], borders: ALL_NO_BORDERS }
              ),
              cell(
                [
                  p([txt('Md. Mizanur Rahman', { bold: true })], { before: 220, after: 10 }),
                  p([txt('FAVP, SAMD, HO')], { before: 0, after: 10 }),
                ],
                { widthTwips: sigCols[1], borders: ALL_NO_BORDERS }
              ),
            ],
          }),
          new TableRow({
            cantSplit: true,
            children: [
              cell(
                [
                  p([txt('Mohammed Abdul Kader Bhuyan', { bold: true })], { before: 220, after: 10 }),
                  p([txt('AVP, Head of SAMD & Member, IC')], { before: 0, after: 10 }),
                ],
                { widthTwips: sigCols[0], borders: ALL_NO_BORDERS }
              ),
              cell(
                [
                  p([txt('Md. Rofiqul Islam', { bold: true })], { before: 220, after: 10 }),
                  p([txt('VP & Chairman, IC')], { before: 0, after: 10 }),
                ],
                { widthTwips: sigCols[1], borders: ALL_NO_BORDERS }
              ),
            ],
          }),
        ],
      })
    );
  }

  return body;
}
