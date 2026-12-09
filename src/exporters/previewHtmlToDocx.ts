import {
  AlignmentType,
  Document,
  type ITableCellBorders,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  UnderlineType,
  VerticalAlign,
  WidthType,
} from 'docx';
import {
  A4_HEIGHT_TWIPS,
  A4_WIDTH_TWIPS,
  ALL_DOTTED_BORDERS,
  ALL_NO_BORDERS,
  ALL_THIN_BORDERS,
  BODY_WIDTH_TWIPS,
  FONT,
  MARGIN_LR_TWIPS,
  SZ_BODY,
  buildBankHeaderAndFooter,
  cell,
  p,
  pctWidths,
} from './icMemoDocx';

interface InlineStyleCtx {
  bold?: boolean;
  italics?: boolean;
  underline?: boolean;
  superScript?: boolean;
  size?: number;
}

function parseFontSizeHalfPt(el: Element): number | undefined {
  const inlineSize = (el as HTMLElement).style?.fontSize?.trim();
  if (inlineSize) {
    const ptMatch = inlineSize.match(/^([\d.]+)\s*pt$/i);
    if (ptMatch) return Math.round(parseFloat(ptMatch[1]) * 2);
    const pxMatch = inlineSize.match(/^([\d.]+)\s*px$/i);
    if (pxMatch) return Math.round(parseFloat(pxMatch[1]) * 1.5);
  }
  const cls = typeof el.className === 'string' ? el.className : '';
  const twPtMatch = cls.match(/\btext-\[([\d.]+)pt\]/);
  if (twPtMatch) return Math.round(parseFloat(twPtMatch[1]) * 2);
  const twPxMatch = cls.match(/\btext-\[([\d.]+)px\]/);
  if (twPxMatch) return Math.round(parseFloat(twPxMatch[1]) * 1.5);
  return undefined;
}

function parseAlignment(el: Element): (typeof AlignmentType)[keyof typeof AlignmentType] | undefined {
  const inlineAlign = (el as HTMLElement).style?.textAlign?.toLowerCase().trim();
  if (inlineAlign === 'center') return AlignmentType.CENTER;
  if (inlineAlign === 'right' || inlineAlign === 'end') return AlignmentType.RIGHT;
  if (inlineAlign === 'justify') return AlignmentType.JUSTIFIED;
  if (inlineAlign === 'left' || inlineAlign === 'start') return AlignmentType.LEFT;

  const cls = typeof el.className === 'string' ? el.className : '';
  if (/\btext-center\b/.test(cls)) return AlignmentType.CENTER;
  if (/\btext-right\b/.test(cls)) return AlignmentType.RIGHT;
  if (/\btext-justify\b/.test(cls)) return AlignmentType.JUSTIFIED;
  if (/\btext-left\b/.test(cls)) return AlignmentType.LEFT;
  return undefined;
}

function parseLineSpacingTwips(el: Element): number | undefined {
  const inlineLh = (el as HTMLElement).style?.lineHeight?.trim();
  if (inlineLh) {
    const num = parseFloat(inlineLh);
    if (Number.isFinite(num) && num > 0 && num < 5) {
      return Math.round(num * 200);
    }
  }
  const cls = typeof el.className === 'string' ? el.className : '';
  if (/\bleading-relaxed\b/.test(cls)) return 255;
  if (/\bleading-snug\b/.test(cls)) return 230;
  if (/\bleading-tight\b/.test(cls)) return 215;
  return undefined;
}

function parseIndentLeftTwips(el: Element): number | undefined {
  const inlinePad =
    (el as HTMLElement).style?.paddingLeft?.trim() || (el as HTMLElement).style?.marginLeft?.trim();
  if (inlinePad) {
    const px = parseFloat(inlinePad);
    if (Number.isFinite(px) && px > 0) return Math.round(px * 15);
  }
  const cls = typeof el.className === 'string' ? el.className : '';
  const m = cls.match(/\bpl-(\d+(?:\.\d+)?)\b/);
  if (m) return Math.round(parseFloat(m[1]) * 45);
  return undefined;
}

function parseVerticalSpacingTwips(el: Element): { before?: number; after?: number } {
  const cls = typeof el.className === 'string' ? el.className : '';
  const st = (el as HTMLElement).style;
  let before: number | undefined;
  let after: number | undefined;

  const mb = cls.match(/\bmb-(\d+(?:\.\d+)?)\b/);
  if (mb) after = Math.round(parseFloat(mb[1]) * 60);
  const mt = cls.match(/\b(?:mt|pt)-(\d+(?:\.\d+)?)\b/);
  if (mt) before = Math.round(parseFloat(mt[1]) * 45);
  const pb = cls.match(/\bpb-(\d+(?:\.\d+)?)\b/);
  if (pb && after === undefined) after = Math.round(parseFloat(pb[1]) * 45);

  if (st?.marginBottom) {
    const px = parseFloat(st.marginBottom);
    if (Number.isFinite(px) && px >= 0) after = Math.round(px * 15);
  }
  if (st?.marginTop) {
    const px = parseFloat(st.marginTop);
    if (Number.isFinite(px) && px >= 0) before = Math.round(px * 15);
  }
  return { before, after };
}

function parseSpaceYTwips(el: Element): number | undefined {
  const cls = typeof el.className === 'string' ? el.className : '';
  const m = cls.match(/\bspace-y-(\d+(?:\.\d+)?)\b/);
  if (m) return Math.round(parseFloat(m[1]) * 36);
  return undefined;
}

function mergeStyleCtx(el: Element, parent: InlineStyleCtx): InlineStyleCtx {
  const tag = el.tagName.toUpperCase();
  const cls = typeof el.className === 'string' ? el.className : '';
  const st = (el as HTMLElement).style;

  let bold = parent.bold;
  if (
    tag === 'B' ||
    tag === 'STRONG' ||
    tag === 'TH' ||
    /\bfont-bold\b|\bfont-semibold\b/.test(cls) ||
    st?.fontWeight === 'bold' ||
    st?.fontWeight === '700' ||
    st?.fontWeight === '600'
  ) {
    bold = true;
  } else if (/\bfont-normal\b/.test(cls) || st?.fontWeight === 'normal' || st?.fontWeight === '400') {
    bold = false;
  }

  let italics = parent.italics;
  if (tag === 'I' || tag === 'EM' || /\bitalic\b/.test(cls) || st?.fontStyle === 'italic') {
    italics = true;
  } else if (/\bnot-italic\b/.test(cls) || st?.fontStyle === 'normal') {
    italics = false;
  }

  let underline = parent.underline;
  if (
    tag === 'U' ||
    /\bunderline\b/.test(cls) ||
    (st?.textDecoration && st.textDecoration.includes('underline')) ||
    (st?.textDecorationLine && st.textDecorationLine.includes('underline'))
  ) {
    underline = true;
  } else if (/\bno-underline\b/.test(cls)) {
    underline = false;
  }

  const superScript = parent.superScript || tag === 'SUP';
  const size = parseFontSizeHalfPt(el) ?? parent.size;

  return { bold, italics, underline, superScript, size };
}

function makeTextRun(text: string, ctx: InlineStyleCtx): TextRun {
  return new TextRun({
    text,
    font: FONT,
    size: ctx.size ?? SZ_BODY,
    bold: ctx.bold,
    italics: ctx.italics,
    superScript: ctx.superScript,
    underline: ctx.underline ? { type: UnderlineType.SINGLE } : undefined,
  });
}

function extractInlineRuns(node: Node, ctx: InlineStyleCtx, preserveNewlines: boolean): TextRun[] {
  if (node.nodeType === 3) {
    const raw = node.textContent ?? '';
    if (!raw) return [];
    const normalized = preserveNewlines
      ? raw.replace(/\r\n/g, '\n')
      : raw.replace(/[\r\n]+/g, ' ').replace(/\s{2,}/g, ' ');
    if (normalized === '' || (!preserveNewlines && normalized === ' ')) {
      if (normalized === ' ') return [makeTextRun(' ', ctx)];
      return [];
    }
    if (preserveNewlines && normalized.includes('\n')) {
      const parts = normalized.split('\n');
      const runs: TextRun[] = [];
      parts.forEach((part, idx) => {
        if (part.length > 0) runs.push(makeTextRun(part, ctx));
        if (idx < parts.length - 1) runs.push(new TextRun({ break: 1, font: FONT, size: ctx.size ?? SZ_BODY }));
      });
      return runs;
    }
    return [makeTextRun(normalized, ctx)];
  }

  if (node.nodeType !== 1) return [];
  const el = node as Element;
  if (el.getAttribute('data-preview-exclude') === 'true') return [];
  const tag = el.tagName.toUpperCase();
  if (tag === 'BR') {
    return [new TextRun({ break: 1, font: FONT, size: ctx.size ?? SZ_BODY })];
  }

  const nextCtx = mergeStyleCtx(el, ctx);
  const cls = typeof el.className === 'string' ? el.className : '';
  const childPreserve = preserveNewlines || /\bwhitespace-pre/.test(cls);

  const runs: TextRun[] = [];
  for (const child of Array.from(el.childNodes)) {
    runs.push(...extractInlineRuns(child, nextCtx, childPreserve));
  }
  return runs;
}

const BLOCK_TAGS = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'LI', 'UL', 'OL', 'TABLE']);

function elementHasBlockChildren(el: Element): boolean {
  return Array.from(el.children).some((c) => {
    if (c.getAttribute('data-preview-exclude') === 'true') return false;
    return BLOCK_TAGS.has(c.tagName.toUpperCase());
  });
}

function buildParagraphsFromContainer(
  el: Element,
  parentCtx: InlineStyleCtx,
  defaults: {
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    before?: number;
    after?: number;
    line?: number;
    indentLeft?: number;
  } = {}
): Paragraph[] {
  if (el.getAttribute('data-preview-exclude') === 'true') return [];
  const cls = typeof el.className === 'string' ? el.className : '';
  const ctx = mergeStyleCtx(el, parentCtx);
  const align = parseAlignment(el) ?? defaults.align ?? AlignmentType.LEFT;
  const line = parseLineSpacingTwips(el) ?? defaults.line ?? 230;
  const indentLeft = parseIndentLeftTwips(el) ?? defaults.indentLeft;
  const vSpacing = parseVerticalSpacingTwips(el);
  const before = vSpacing.before ?? defaults.before ?? 12;
  const after = vSpacing.after ?? defaults.after ?? 12;
  const preserveNewlines = /\bwhitespace-pre/.test(cls);

  if (!elementHasBlockChildren(el)) {
    const runs = extractInlineRuns(el, ctx, preserveNewlines);
    if (runs.length === 0) return [];
    return [
      p(runs, {
        align,
        before,
        after,
        line,
        indentLeft,
      }),
    ];
  }

  const out: Paragraph[] = [];
  const spaceYGap = parseSpaceYTwips(el);
  let inlineBuffer: TextRun[] = [];

  const flushInline = () => {
    if (inlineBuffer.length > 0) {
      out.push(
        p(inlineBuffer, {
          align,
          before: spaceYGap ?? defaults.before ?? 10,
          after: spaceYGap ?? defaults.after ?? 10,
          line,
          indentLeft,
        })
      );
    }
    inlineBuffer = [];
  };

  for (const child of Array.from(el.childNodes)) {
    if (child.nodeType === 3) {
      const txtVal = child.textContent ?? '';
      if (txtVal.trim() !== '') {
        inlineBuffer.push(...extractInlineRuns(child, ctx, preserveNewlines));
      }
      continue;
    }
    if (child.nodeType !== 1) continue;
    const childEl = child as Element;
    if (childEl.getAttribute('data-preview-exclude') === 'true') continue;
    const tag = childEl.tagName.toUpperCase();

    if (tag === 'UL' || tag === 'OL') {
      flushInline();
      const childIndent = parseIndentLeftTwips(childEl) ?? indentLeft ?? 240;
      const listLine = parseLineSpacingTwips(childEl) ?? line;
      const listSpaceY = parseSpaceYTwips(childEl) ?? 16;
      for (const li of Array.from(childEl.children)) {
        if (li.tagName.toUpperCase() === 'LI') {
          out.push(
            ...buildParagraphsFromContainer(li, ctx, {
              align: parseAlignment(childEl) ?? align,
              before: listSpaceY,
              after: listSpaceY,
              line: listLine,
              indentLeft: childIndent,
            })
          );
        }
      }
      continue;
    }

    if (BLOCK_TAGS.has(tag)) {
      flushInline();
      out.push(
        ...buildParagraphsFromContainer(childEl, ctx, {
          align,
          before: spaceYGap ?? defaults.before ?? 10,
          after: spaceYGap ?? defaults.after ?? 10,
          line,
          indentLeft,
        })
      );
    } else {
      inlineBuffer.push(...extractInlineRuns(childEl, ctx, preserveNewlines));
    }
  }
  flushInline();
  return out;
}

function resolveBorders(el: Element, fallback: ITableCellBorders): ITableCellBorders {
  const st = (el as HTMLElement).style;
  const cls = typeof el.className === 'string' ? el.className : '';
  const borderStyle = (st?.borderStyle || st?.borderTopStyle || '').toLowerCase();
  if (borderStyle === 'none' || /\bborder-none\b|\bborder-0\b/.test(cls)) return ALL_NO_BORDERS;
  if (borderStyle === 'dotted' || /\bborder-dotted\b/.test(cls)) return ALL_DOTTED_BORDERS;
  if (borderStyle === 'solid' || /\bborder-solid\b/.test(cls)) return ALL_THIN_BORDERS;
  if (/\bborder-black\b|\bborder\b/.test(cls)) {
    return fallback;
  }
  return fallback;
}

function extractColPercentages(tbl: Element): number[] {
  const cols = Array.from(tbl.querySelectorAll(':scope > colgroup > col'));
  const pcts: number[] = [];
  for (const col of cols) {
    const inlineW = (col as HTMLElement).style?.width?.trim();
    if (inlineW && inlineW.endsWith('%')) {
      const n = parseFloat(inlineW);
      if (Number.isFinite(n) && n > 0) {
        pcts.push(n);
        continue;
      }
    }
    const cls = typeof col.className === 'string' ? col.className : '';
    const m = cls.match(/\bw-\[([\d.]+)%\]/);
    if (m) {
      const n = parseFloat(m[1]);
      if (Number.isFinite(n) && n > 0) {
        pcts.push(n);
        continue;
      }
    }
  }
  return pcts;
}

function computeTotalGridCols(trEls: Element[]): number {
  const occupied: number[] = [];
  let maxCols = 0;
  for (const tr of trEls) {
    let col = 0;
    const cells = Array.from(tr.children).filter(
      (c) => c.tagName.toUpperCase() === 'TD' || c.tagName.toUpperCase() === 'TH'
    );
    for (const cellEl of cells) {
      while ((occupied[col] ?? 0) > 0) col++;
      const colSpan = Math.max(1, Number(cellEl.getAttribute('colspan')) || 1);
      const rowSpan = Math.max(1, Number(cellEl.getAttribute('rowspan')) || 1);
      for (let k = 0; k < colSpan; k++) {
        if (rowSpan > 1) occupied[col + k] = Math.max(occupied[col + k] ?? 0, rowSpan);
      }
      col += colSpan;
    }
    while ((occupied[col] ?? 0) > 0) col++;
    maxCols = Math.max(maxCols, col);
    for (let i = 0; i < occupied.length; i++) {
      if ((occupied[i] ?? 0) > 0) occupied[i]--;
    }
  }
  return Math.max(1, maxCols);
}

function convertHtmlTableToDocx(tbl: Element): Table {
  const trEls: Element[] = [];
  const thead = Array.from(tbl.children).find((c) => c.tagName.toUpperCase() === 'THEAD');
  const tbody = Array.from(tbl.children).find((c) => c.tagName.toUpperCase() === 'TBODY');
  const tfoot = Array.from(tbl.children).find((c) => c.tagName.toUpperCase() === 'TFOOT');

  const headTrSet = new Set<Element>();
  if (thead) {
    for (const r of Array.from(thead.children)) {
      if (r.tagName.toUpperCase() === 'TR') {
        trEls.push(r);
        headTrSet.add(r);
      }
    }
  }
  if (tbody) {
    for (const r of Array.from(tbody.children)) {
      if (r.tagName.toUpperCase() === 'TR') trEls.push(r);
    }
  } else if (!thead && !tfoot) {
    for (const r of Array.from(tbl.children)) {
      if (r.tagName.toUpperCase() === 'TR') trEls.push(r);
    }
  }
  if (tfoot) {
    for (const r of Array.from(tfoot.children)) {
      if (r.tagName.toUpperCase() === 'TR') trEls.push(r);
    }
  }

  const totalCols = computeTotalGridCols(trEls);
  const tblCls = typeof tbl.className === 'string' ? tbl.className : '';
  const isPage1AutoFit = /\bic-page1-autofit\b/.test(tblCls);
  const tableCtx = mergeStyleCtx(tbl, { size: parseFontSizeHalfPt(tbl) ?? SZ_BODY });

  let tablePct = 100;
  const pctMatch = tblCls.match(/\bw-\[([\d.]+)%\]/);
  const inlineTblW = (tbl as HTMLElement).style?.width?.trim();
  if (inlineTblW && inlineTblW.endsWith('%')) {
    const n = parseFloat(inlineTblW);
    if (Number.isFinite(n) && n > 5 && n <= 100) tablePct = n;
  } else if (pctMatch) {
    const n = parseFloat(pctMatch[1]);
    if (Number.isFinite(n) && n > 5 && n <= 100) tablePct = n;
  }

  const targetTableTwips = Math.round((tablePct / 100) * BODY_WIDTH_TWIPS);
  const rawColPcts = extractColPercentages(tbl);
  let normalizedPcts: number[];
  if (rawColPcts.length === totalCols) {
    const sum = rawColPcts.reduce((a, b) => a + b, 0) || 100;
    normalizedPcts = rawColPcts.map((w) => (w / sum) * 100);
  } else {
    normalizedPcts = Array(totalCols).fill(100 / totalCols);
  }
  const colTwips = pctWidths(normalizedPcts, targetTableTwips);

  const tblFallbackBorder = resolveBorders(tbl, ALL_THIN_BORDERS);

  const occupied: number[] = [];
  const docRows: TableRow[] = [];

  for (const tr of trEls) {
    const isHeaderTr =
      headTrSet.has(tr) && !tr.hasAttribute('data-preview-no-repeat-header');
    const trCtx = mergeStyleCtx(tr, tableCtx);
    const cellEls = Array.from(tr.children).filter(
      (c) => c.tagName.toUpperCase() === 'TD' || c.tagName.toUpperCase() === 'TH'
    );

    const rowCells: TableCell[] = [];
    let col = 0;
    for (const cEl of cellEls) {
      while ((occupied[col] ?? 0) > 0) col++;
      const colSpan = Math.min(
        totalCols - col,
        Math.max(1, Number(cEl.getAttribute('colspan')) || 1)
      );
      const rowSpan = Math.max(1, Number(cEl.getAttribute('rowspan')) || 1);

      for (let k = 0; k < colSpan; k++) {
        if (rowSpan > 1) {
          occupied[col + k] = Math.max(occupied[col + k] ?? 0, rowSpan);
        }
      }

      const cellCtx = mergeStyleCtx(cEl, trCtx);
      const cellBorders = resolveBorders(cEl, tblFallbackBorder);
      const defaultAlign =
        cEl.tagName.toUpperCase() === 'TH' ? AlignmentType.CENTER : AlignmentType.LEFT;
      const cellAlign = parseAlignment(cEl) ?? defaultAlign;
      const cCls = typeof cEl.className === 'string' ? cEl.className : '';
      const vAlign = /\balign-top\b/.test(cCls)
        ? VerticalAlign.TOP
        : /\balign-bottom\b/.test(cCls)
          ? VerticalAlign.BOTTOM
          : VerticalAlign.CENTER;

      const spanTwips = colTwips.slice(col, col + colSpan).reduce((a, b) => a + b, 0);
      const spanPct = normalizedPcts.slice(col, col + colSpan).reduce((a, b) => a + b, 0);

      let paragraphs = buildParagraphsFromContainer(cEl, cellCtx, {
        align: cellAlign,
        before: 8,
        after: 8,
        line: 220,
      });
      if (paragraphs.length === 0) {
        paragraphs = [p([], { align: cellAlign, before: 8, after: 8, line: 220 })];
      }

      rowCells.push(
        cell(paragraphs, {
          widthTwips: isPage1AutoFit ? undefined : spanTwips,
          widthPct: isPage1AutoFit ? Math.round(spanPct * 100) / 100 : undefined,
          columnSpan: colSpan > 1 ? colSpan : undefined,
          rowSpan: rowSpan > 1 ? rowSpan : undefined,
          borders: cellBorders,
          vAlign,
          marginTB: 20,
          marginLR: 70,
        })
      );

      col += colSpan;
    }

    for (let i = 0; i < occupied.length; i++) {
      if ((occupied[i] ?? 0) > 0) occupied[i]--;
    }

    if (rowCells.length === 0) {
      rowCells.push(
        cell([p([], { align: AlignmentType.LEFT, before: 8, after: 8, line: 220 })], {
          widthTwips: isPage1AutoFit ? undefined : targetTableTwips,
          widthPct: isPage1AutoFit ? 100 : undefined,
          borders: tblFallbackBorder,
          marginTB: 20,
          marginLR: 70,
        })
      );
    }

    docRows.push(
      new TableRow({
        tableHeader: isHeaderTr,
        cantSplit: true,
        children: rowCells,
      })
    );
  }

  if (docRows.length === 0) {
    docRows.push(
      new TableRow({
        cantSplit: true,
        children: [
          cell([p([], { align: AlignmentType.LEFT, before: 8, after: 8, line: 220 })], {
            widthTwips: isPage1AutoFit ? undefined : targetTableTwips,
            widthPct: isPage1AutoFit ? 100 : undefined,
            borders: tblFallbackBorder,
            marginTB: 20,
            marginLR: 70,
          }),
        ],
      })
    );
  }

  return new Table({
    width: isPage1AutoFit
      ? { size: tablePct, type: WidthType.PERCENTAGE }
      : { size: targetTableTwips, type: WidthType.DXA },
    layout: isPage1AutoFit ? TableLayoutType.AUTOFIT : TableLayoutType.FIXED,
    columnWidths: colTwips,
    rows: docRows,
  });
}

function convertBoxToDocx(el: Element): Table {
  const ctx = mergeStyleCtx(el, { size: parseFontSizeHalfPt(el) ?? SZ_BODY });
  const borders = resolveBorders(el, ALL_DOTTED_BORDERS);
  const align = parseAlignment(el) ?? AlignmentType.LEFT;
  let paragraphs = buildParagraphsFromContainer(el, ctx, {
    align,
    before: 10,
    after: 10,
    line: 225,
  });
  if (paragraphs.length === 0) {
    paragraphs = [p([], { align, before: 10, after: 10 })];
  }
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    layout: TableLayoutType.AUTOFIT,
    columnWidths: [BODY_WIDTH_TWIPS],
    rows: [
      new TableRow({
        cantSplit: true,
        children: [
          cell(paragraphs, {
            widthPct: 100,
            borders,
            marginTB: 25,
            marginLR: 76,
          }),
        ],
      }),
    ],
  });
}

function convertSigGridToDocx(el: Element): Table {
  const sigCards = Array.from(el.children).filter(
    (c) => c.getAttribute('data-preview-exclude') !== 'true'
  );
  const sigCols = pctWidths([50, 50]);
  const rows: TableRow[] = [];
  const ctx = mergeStyleCtx(el, { size: SZ_BODY });

  for (let i = 0; i < sigCards.length; i += 2) {
    const leftCard = sigCards[i];
    const rightCard = sigCards[i + 1];
    const makeCardCell = (card: Element | undefined, widthTwips: number) => {
      if (!card) {
        return cell([p([])], { widthTwips, borders: ALL_NO_BORDERS });
      }
      const paras = buildParagraphsFromContainer(card, ctx, {
        before: 4,
        after: 10,
        line: 220,
      });
      if (paras.length > 0 && card.firstElementChild) {
        const firstRun = extractInlineRuns(card.firstElementChild, ctx, true);
        if (firstRun.length > 0) {
          paras[0] = p(
            extractInlineRuns(card.firstElementChild, mergeStyleCtx(card.firstElementChild, ctx), true),
            {
              before: i === 0 ? 120 : 180,
              after: 6,
              line: 220,
              align: parseAlignment(card.firstElementChild) ?? parseAlignment(card) ?? AlignmentType.LEFT,
            }
          );
        }
      }
      return cell(paras.length > 0 ? paras : [p([])], {
        widthTwips,
        borders: ALL_NO_BORDERS,
        vAlign: VerticalAlign.BOTTOM,
        marginTB: 20,
      });
    };

    rows.push(
      new TableRow({
        cantSplit: true,
        children: [makeCardCell(leftCard, sigCols[0]), makeCardCell(rightCard, sigCols[1])],
      })
    );
  }

  return new Table({
    width: { size: BODY_WIDTH_TWIPS, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    columnWidths: sigCols,
    rows,
  });
}

/**
 * Generates an editable .docx Blob directly from the latest IC Memo Preview DOM HTML
 * so every edit to text, tables, formatting, and layout in IC Memo Preview matches the downloaded output.
 */
export async function generateDocxFromPreviewHtml(previewHtml: string): Promise<Blob> {
  const parser = new DOMParser();
  const htmlDoc = parser.parseFromString(`<div id="__root__">${previewHtml}</div>`, 'text/html');
  const rootWrapper = htmlDoc.getElementById('__root__');
  const sheet = rootWrapper?.querySelector('.ic-memo-sheet') ?? rootWrapper;

  // Read header badge label if edited in preview
  const headerEl = sheet?.querySelector('[data-preview-header="true"]');
  const badgeBoxEl = headerEl?.querySelector('[data-preview-badge="true"]');
  let badgeLabel = 'Exit under BRPD 1\nCircular Letter No. 23';
  if (badgeBoxEl) {
    const rawLines = Array.from(badgeBoxEl.childNodes)
      .map((n) => (n.textContent || '').trim())
      .filter(Boolean);
    const joined =
      rawLines.length > 1
        ? rawLines.join('\n')
        : (badgeBoxEl.textContent || '').trim();
    if (joined) badgeLabel = joined;
  }

  const { header, footer } = await buildBankHeaderAndFooter(badgeLabel);
  const bodyChildren: Array<Paragraph | Table> = [];
  let pendingPageBreak = false;

  const pushParagraphWithBreak = (
    runs: TextRun[],
    opts: {
      align?: (typeof AlignmentType)[keyof typeof AlignmentType];
      before?: number;
      after?: number;
      indentLeft?: number;
      line?: number;
    }
  ) => {
    const pb = pendingPageBreak;
    pendingPageBreak = false;
    bodyChildren.push(
      p(runs, {
        ...opts,
        before: pb ? 0 : opts.before,
        pageBreakBefore: pb || undefined,
      })
    );
  };

  const pushBlock = (block: Paragraph | Table) => {
    if (pendingPageBreak) {
      pendingPageBreak = false;
      bodyChildren.push(
        new Paragraph({
          pageBreakBefore: true,
          spacing: { before: 0, after: 0, line: 20 },
          children: [],
        })
      );
    }
    bodyChildren.push(block);
  };

  const pushBuiltParagraphs = (el: Element, ctx: InlineStyleCtx, defaults: { before?: number; after?: number; align?: (typeof AlignmentType)[keyof typeof AlignmentType]; indentLeft?: number; line?: number }) => {
    if (pendingPageBreak && !elementHasBlockChildren(el)) {
      const cls = typeof el.className === 'string' ? el.className : '';
      const merged = mergeStyleCtx(el, ctx);
      const runs = extractInlineRuns(el, merged, /\bwhitespace-pre/.test(cls));
      if (runs.length > 0) {
        pushParagraphWithBreak(runs, {
          align: parseAlignment(el) ?? defaults.align ?? AlignmentType.LEFT,
          line: parseLineSpacingTwips(el) ?? defaults.line ?? 230,
          indentLeft: parseIndentLeftTwips(el) ?? defaults.indentLeft,
          after: defaults.after ?? 18,
        });
        return;
      }
    }
    const paras = buildParagraphsFromContainer(el, ctx, defaults);
    for (const para of paras) {
      pushBlock(para);
    }
  };

  const walkNode = (el: Element, ctx: InlineStyleCtx) => {
    if (el.getAttribute('data-preview-exclude') === 'true') return;
    if (el.getAttribute('data-preview-header') === 'true') return;
    if (el.getAttribute('data-preview-pagebreak') === 'true') {
      pendingPageBreak = true;
      return;
    }

    const tag = el.tagName.toUpperCase();
    const cls = typeof el.className === 'string' ? el.className : '';
    const nextCtx = mergeStyleCtx(el, ctx);

    if (tag === 'TABLE') {
      pushBlock(convertHtmlTableToDocx(el));
      return;
    }

    if (/\bic-preview-box\b/.test(cls)) {
      pushBlock(convertBoxToDocx(el));
      return;
    }

    if (el.getAttribute('data-preview-sig-grid') === 'true') {
      pushBlock(convertSigGridToDocx(el));
      return;
    }

    if (tag === 'UL' || tag === 'OL') {
      const indentLeft = parseIndentLeftTwips(el) ?? 360;
      const align = parseAlignment(el) ?? AlignmentType.LEFT;
      const line = parseLineSpacingTwips(el) ?? 230;
      for (const li of Array.from(el.children)) {
        if (li.tagName.toUpperCase() === 'LI') {
          pushBuiltParagraphs(li, nextCtx, {
            align,
            before: 12,
            after: 12,
            line,
            indentLeft,
          });
        }
      }
      return;
    }

    if (
      tag === 'P' ||
      tag === 'H1' ||
      tag === 'H2' ||
      tag === 'H3' ||
      tag === 'H4' ||
      tag === 'H5' ||
      tag === 'H6' ||
      (tag === 'DIV' && !elementHasBlockChildren(el))
    ) {
      pushBuiltParagraphs(el, nextCtx, {
        before: 18,
        after: 18,
      });
      return;
    }

    // Container <div>: traverse children in visual order (interleaving text nodes cleanly)
    let inlineAcc: TextRun[] = [];
    const flushInlineAcc = () => {
      if (inlineAcc.length > 0) {
        pushParagraphWithBreak(inlineAcc, {
          align: parseAlignment(el) ?? AlignmentType.LEFT,
          before: 14,
          after: 14,
        });
        inlineAcc = [];
      }
    };

    for (const child of Array.from(el.childNodes)) {
      if (child.nodeType === 3) {
        const val = child.textContent ?? '';
        if (val.trim() !== '') {
          inlineAcc.push(...extractInlineRuns(child, nextCtx, /\bwhitespace-pre/.test(cls)));
        }
        continue;
      }
      if (child.nodeType !== 1) continue;
      const childEl = child as Element;
      if (childEl.getAttribute('data-preview-exclude') === 'true') continue;
      const cTag = childEl.tagName.toUpperCase();
      if (
        BLOCK_TAGS.has(cTag) ||
        childEl.getAttribute('data-preview-pagebreak') === 'true' ||
        childEl.getAttribute('data-preview-header') === 'true' ||
        childEl.getAttribute('data-preview-sig-grid') === 'true' ||
        /\bic-preview-box\b/.test(typeof childEl.className === 'string' ? childEl.className : '')
      ) {
        flushInlineAcc();
        walkNode(childEl, nextCtx);
      } else {
        inlineAcc.push(...extractInlineRuns(childEl, nextCtx, /\bwhitespace-pre/.test(cls)));
      }
    }
    flushInlineAcc();
  };

  if (sheet) {
    for (const child of Array.from(sheet.children)) {
      walkNode(child, { size: SZ_BODY });
    }
  }

  if (bodyChildren.length === 0) {
    bodyChildren.push(p([new TextRun({ text: ' ', font: FONT, size: SZ_BODY })]));
  }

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
        children: bodyChildren,
      },
    ],
  });

  return await Packer.toBlob(doc);
}
