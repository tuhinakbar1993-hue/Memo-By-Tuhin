import JSZip from 'jszip';
import { hasCollateralSectionData } from '../engines/icMemoEngine';
import type {
  AiTemplateBinding,
  BranchProposalData,
  MemoDocType,
  MemoTemplateRecord,
  ResolvedICMemo,
  ResolvedStageMemo,
  TemplatePreviewBlock,
  TemplateSlotDescriptor,
} from '../types/memo';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const slotCatalogCache = new WeakMap<Uint8Array, Promise<TemplateSlotDescriptor[]>>();
const templateVerifyMetaCache = new WeakMap<
  Uint8Array,
  Promise<{ tplParagraphs: string[]; templateText: string }>
>();

function directChildren(parent: Element, localName: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const n = parent.childNodes[i];
    if (n.nodeType === 1 && (n as Element).localName === localName) {
      out.push(n as Element);
    }
  }
  return out;
}

function firstDescendant(parent: Element, localName: string): Element | null {
  for (let i = 0; i < parent.childNodes.length; i++) {
    const n = parent.childNodes[i];
    if (n.nodeType === 1) {
      const el = n as Element;
      if (el.localName === localName) return el;
      const found = firstDescendant(el, localName);
      if (found) return found;
    }
  }
  return null;
}

/** Collect <w:t> nodes belonging directly to this <w:p> (ignoring nested <w:p> inside textboxes) */
function collectDirectTextNodes(pEl: Element): Element[] {
  const nodes: Element[] = [];
  const walk = (el: Element) => {
    for (let i = 0; i < el.childNodes.length; i++) {
      const child = el.childNodes[i];
      if (child.nodeType !== 1) continue;
      const cEl = child as Element;
      if (cEl.localName === 'p') continue; // Do not cross into nested textbox paragraphs
      if (cEl.localName === 't') {
        nodes.push(cEl);
      } else if (cEl.localName !== 'delText' && cEl.localName !== 'instrText') {
        walk(cEl);
      }
    }
  };
  walk(pEl);
  return nodes;
}

function getParagraphPlainText(pEl: Element): string {
  const parts: string[] = [];
  const walk = (el: Element) => {
    for (let i = 0; i < el.childNodes.length; i++) {
      const child = el.childNodes[i];
      if (child.nodeType !== 1) continue;
      const cEl = child as Element;
      if (cEl.localName === 'p') continue;
      if (cEl.localName === 't') {
        parts.push(cEl.textContent ?? '');
      } else if (cEl.localName === 'br' || cEl.localName === 'cr') {
        parts.push('\n');
      } else if (cEl.localName === 'tab') {
        parts.push(' ');
      } else if (cEl.localName !== 'delText' && cEl.localName !== 'instrText') {
        walk(cEl);
      }
    }
  };
  walk(pEl);
  return parts.join('');
}

function getCellPlainText(tcEl: Element): string {
  return directChildren(tcEl, 'p')
    .map((p) => getParagraphPlainText(p).trim())
    .filter(Boolean)
    .join('\n');
}

function setTextNodeValue(tEl: Element, value: string) {
  tEl.textContent = value;
  if (value.startsWith(' ') || value.endsWith(' ') || value.includes('  ')) {
    tEl.setAttribute('xml:space', 'preserve');
  }
}

/**
 * Replaces a substring [start, end) across potentially split <w:t> nodes in a <w:p>,
 * preserving the <w:rPr> of the first overlapping run and handling multi-line values via <w:br/>.
 */
function replaceSpanInParagraph(
  xmlDoc: Document,
  pEl: Element,
  start: number,
  end: number,
  replacement: string
) {
  const tNodes = collectDirectTextNodes(pEl);
  if (tNodes.length === 0) return;

  interface Span {
    node: Element;
    start: number;
    end: number;
    text: string;
  }

  const spans: Span[] = [];
  let cursor = 0;
  for (const node of tNodes) {
    const text = node.textContent ?? '';
    spans.push({ node, start: cursor, end: cursor + text.length, text });
    cursor += text.length;
  }

  const overlapping = spans.filter((s) => s.end > start && s.start < end);
  if (overlapping.length === 0) return;

  const first = overlapping[0];
  const last = overlapping[overlapping.length - 1];
  const prefix = first.text.slice(0, Math.max(0, start - first.start));
  const suffix = last.text.slice(Math.max(0, end - last.start));

  for (let i = 1; i < overlapping.length; i++) {
    setTextNodeValue(overlapping[i].node, '');
  }

  if (!replacement.includes('\n')) {
    setTextNodeValue(first.node, prefix + replacement + suffix);
    return;
  }

  // Multi-line replacement inside a single <w:r>: split by \n and insert <w:br/>
  const parentRun = first.node.parentElement;
  if (!parentRun || parentRun.localName !== 'r') {
    setTextNodeValue(first.node, prefix + replacement.replace(/\n+/g, ' ') + suffix);
    return;
  }

  const lines = replacement.split('\n');
  setTextNodeValue(first.node, prefix + lines[0]);

  let anchor: Node = first.node;
  for (let i = 1; i < lines.length; i++) {
    const br = xmlDoc.createElementNS(W_NS, 'w:br');
    parentRun.insertBefore(br, anchor.nextSibling);
    anchor = br;

    const t = xmlDoc.createElementNS(W_NS, 'w:t');
    const lineVal = i === lines.length - 1 ? lines[i] + suffix : lines[i];
    setTextNodeValue(t, lineVal);
    parentRun.insertBefore(t, anchor.nextSibling);
    anchor = t;
  }
}

/**
 * Replaces the full visible text of a paragraph while keeping <w:pPr> and first run's <w:rPr> intact.
 */
function setParagraphTextPreservingStyle(
  xmlDoc: Document,
  pEl: Element,
  newText: string
) {
  const pPr = directChildren(pEl, 'pPr')[0] ?? null;
  const firstRun = directChildren(pEl, 'r')[0] ?? null;
  const firstRPr = firstRun ? firstDescendant(firstRun, 'rPr') : null;
  const pRPr = pPr ? firstDescendant(pPr, 'rPr') : null;
  const rPrTemplate = firstRPr
    ? (firstRPr.cloneNode(true) as Element)
    : pRPr
      ? (pRPr.cloneNode(true) as Element)
      : null;

  // Keep only pPr, remove existing runs/text content
  const toRemove: ChildNode[] = [];
  for (let i = 0; i < pEl.childNodes.length; i++) {
    const child = pEl.childNodes[i];
    if (child !== pPr) {
      toRemove.push(child);
    }
  }
  for (const child of toRemove) {
    pEl.removeChild(child);
  }

  const rEl = xmlDoc.createElementNS(W_NS, 'w:r');
  if (rPrTemplate) {
    rEl.appendChild(rPrTemplate);
  }

  const lines = newText.replace(/\r\n/g, '\n').split('\n');
  for (let i = 0; i < lines.length; i++) {
    if (i > 0) {
      rEl.appendChild(xmlDoc.createElementNS(W_NS, 'w:br'));
    }
    const tEl = xmlDoc.createElementNS(W_NS, 'w:t');
    setTextNodeValue(tEl, lines[i]);
    rEl.appendChild(tEl);
  }
  pEl.appendChild(rEl);
}

/**
 * Sets text inside a <w:tc> table cell while strictly preserving <w:tcPr>, <w:pPr>, and <w:rPr>.
 */
function setCellTextPreservingFormat(
  xmlDoc: Document,
  tcEl: Element,
  newText: string
) {
  const paras = directChildren(tcEl, 'p');
  if (paras.length === 0) {
    const pEl = xmlDoc.createElementNS(W_NS, 'w:p');
    tcEl.appendChild(pEl);
    setParagraphTextPreservingStyle(xmlDoc, pEl, newText);
    return;
  }

  // Keep first paragraph's exact <w:pPr> and first run's <w:rPr>
  const firstP = paras[0];
  setParagraphTextPreservingStyle(xmlDoc, firstP, newText);

  // Remove any leftover extra paragraphs inside the cell so multi-line replacements don't collide
  for (let i = 1; i < paras.length; i++) {
    tcEl.removeChild(paras[i]);
  }
}

/**
 * Builds a clean non-bold, non-underlined <w:rPr> inheriting font/size/color from an existing paragraph.
 */
function buildCleanValueRPr(pEl: Element): Element | null {
  const runs = directChildren(pEl, 'r');
  const pPr = directChildren(pEl, 'pPr')[0] ?? null;
  // Prefer the last run's rPr, else first run's rPr, else pPr/rPr
  const lastRun = runs[runs.length - 1];
  const firstRun = runs[0];
  const srcRPr =
    (lastRun ? firstDescendant(lastRun, 'rPr') : null) ??
    (firstRun ? firstDescendant(firstRun, 'rPr') : null) ??
    (pPr ? firstDescendant(pPr, 'rPr') : null);

  if (!srcRPr) return null;
  const cloned = srcRPr.cloneNode(true) as Element;
  for (const tag of ['b', 'bCs', 'u', 'i', 'iCs']) {
    const el = firstDescendant(cloned, tag);
    if (el) el.parentNode?.removeChild(el);
  }
  return cloned;
}

/**
 * Replaces "Label: <old>" inside a paragraph while preserving the bold/underlined label runs,
 * and handles both existing tails AND empty tails cleanly (e.g. "12. Branch Visit Report:").
 */
function setParagraphValueAfterColon(
  xmlDoc: Document,
  pEl: Element,
  newValue: string
): boolean {
  const full = collectDirectTextNodes(pEl)
    .map((t) => t.textContent ?? '')
    .join('');
  const colonIdx = full.indexOf(':');
  if (colonIdx === -1) return false;

  const afterIdx = colonIdx + 1;
  const tail = full.slice(afterIdx);

  if (tail.trim().length > 0) {
    const leadingSpaces = tail.match(/^\s*/)?.[0] ?? ' ';
    const replaceStart = afterIdx + leadingSpaces.length;
    replaceSpanInParagraph(xmlDoc, pEl, replaceStart, full.length, newValue);
    return true;
  }

  // Empty tail after colon: append a clean non-bold/non-underlined run preserving font & size
  const rEl = xmlDoc.createElementNS(W_NS, 'w:r');
  const cleanRPr = buildCleanValueRPr(pEl);
  if (cleanRPr) {
    rEl.appendChild(cleanRPr);
  }

  const lines = newValue.replace(/\r\n/g, '\n').split('\n');
  const needsSpace = tail.length === 0;
  for (let i = 0; i < lines.length; i++) {
    if (i > 0) {
      rEl.appendChild(xmlDoc.createElementNS(W_NS, 'w:br'));
    }
    const tEl = xmlDoc.createElementNS(W_NS, 'w:t');
    const prefix = i === 0 && needsSpace ? ' ' : '';
    setTextNodeValue(tEl, prefix + lines[i]);
    rEl.appendChild(tEl);
  }
  pEl.appendChild(rEl);
  return true;
}

export function buildTemplateTokenMap(
  memo: ResolvedICMemo,
  stageMemo?: ResolvedStageMemo | null
): {
  requiredTokens: Record<string, string>;
  optionalTokens: Record<string, string>;
} {
  const ph = memo.placeholders;
  const bp = memo.branchProposal;
  const clientName = bp?.section10Particulars?.nameOfClient?.trim() || ph['#2#'] || '';

  const requiredTokens: Record<string, string> = {};
  for (const [code, val] of Object.entries(ph)) {
    requiredTokens[code] = val && val.trim() !== '' ? val.trim() : code;
  }

  const si = stageMemo?.stageInputs;
  const ss = stageMemo?.stageSections;

  const semanticMap: Record<string, string> = {
    proposalDate: ph['#1#'] || '',
    dated: ph['#1#'] || '',
    memoDate: ph['#1#'] || '',
    accountName: ph['#2#'] || '',
    acName: ph['#2#'] || '',
    nameOfConcern: ph['#2#'] || '',
    accountNo: ph['#2#'] || '',
    accountNumber: ph['#2#'] || '',
    acNo: ph['#2#'] || '',
    clientName,
    nameOfClient: clientName,
    branchName: ph['#3#'] || '',
    branch: ph['#3#'] || '',
    waiverAmount: ph['#4#'] || '',
    waiver: ph['#4#'] || '',
    mode: ph['#5#'] || '',
    modeOfInvestment: ph['#5#'] || '',
    productName: ph['#5#'] || '',
    limitOriginal: ph['#6#'] || '',
    originalLimit: ph['#6#'] || '',
    limit: ph['#6#'] || '',
    principal: ph['#7#'] || '',
    principalOutstanding: ph['#7#'] || '',
    charges: ph['#8#'] || '',
    chargedProfit: ph['#10#'] || '',
    profitOut: ph['#10#'] || '',
    compensation: ph['#11#'] || '',
    unchargedCompensation: ph['#12#'] || '',
    unappliedProfit: ph['#12#'] || '',
    outstanding: ph['#25#'] || '',
    netOutstanding: ph['#25#'] || '',
    totalOutstanding: ph['#25#'] || '',
    settlementAmount: ph['#27#'] || '',
    exitAmount: ph['#27#'] || '',
    settlementPeriod: ph['#28#'] || '',
    settlementDeadline: ph['#28#'] || '',
    costOfFund: ph['#31#'] || '',
    cof: ph['#31#'] || '',
    breakupTotal: ph['#32#'] || '',
    securityMV: ph['#33#'] || '',
    mv: ph['#33#'] || '',
    securityFSV: ph['#34#'] || '',
    fsv: ph['#34#'] || '',
    downPayment: ph['#35#'] || '',
    downPaymentAccount: ph['#36#'] || '',
    totalProfitComp: ph['#42#'] || '',
    maxWaiver: ph['#44#'] || '',
    waiverRecClientBranch: ph['#45#'] || '',
    waiverRecHO: ph['#47#'] || '',
    justification: memo.justificationLines || '',
    natureOfBusiness: ph['#54#'] || '',
    sec2Limit: ph['#56#'] || '',
    validity: ph['#58#'] || '',
    overdue: ph['#59#'] || '',
    recovery: ph['#60#'] || '',
    cibDate: ph['#62#'] || '',
    primarySecurityNote: bp?.section7PrimaryNote || '',
    primarySecurityTotal: bp?.section7PrimaryTotal || '',
    collateralNote: bp?.section7CollateralNote || '',
    collateralSchedules: (bp?.section7CollateralSchedules || []).filter((s) => s.trim() !== '').join('\n'),
    coveragePct: bp?.section7CoveragePct || '',
    securityCoverage: bp?.section7CoveragePct || '',
    refNo: ph['#64#'] || '',
    referenceNo: ph['#64#'] || '',
    branchProposalDate: ph['#65#'] || '',
    osDate: ph['#68#'] || '',
    printDate: ph['#68#'] || '',
    cis: ph['#69#'] || '',
    customerId: ph['#69#'] || '',
    sourceOfRepayment: memo.sourceOfRepayment || '',
    sec8SourceOfRepayment: memo.sourceOfRepayment || '',
    branchVisit: memo.branchVisitReport || '',
    branchVisitReport: memo.branchVisitReport || '',
    branchRecommendation: memo.sec13BranchRecommendation || '',
    sec13BranchRecommendation: memo.sec13BranchRecommendation || '',
    iccdRecommendation: memo.sec14IccdRecommendation || '',
    sec14IccdRecommendation: memo.sec14IccdRecommendation || '',
    samdObservation: memo.samdObservation || '',
    samd: memo.samdObservation || '',
    nonFundedNote: memo.sec2NonFundedNote || '',
    sec7OthersNote: memo.sec7OthersNote || '',
    icMemoNumber: si?.icMemoNumber || '',
    icMemoNo: si?.icMemoNumber || '',
    icMemoDate: si?.icMemoDate || '',
    mecMemoNumber: si?.mecMemoNumber || '',
    mecMemoNo: si?.mecMemoNumber || '',
    mecMemoDate: si?.mecMemoDate || '',
    boardMemoNumber: si?.boardMemoNumber || '',
    boardMemoNo: si?.boardMemoNumber || '',
    boardMemoDate: si?.boardMemoDate || '',
    sanctionRefNumber: si?.sanctionRefNumber || '',
    sanctionNo: si?.sanctionRefNumber || '',
    sanctionDate: si?.sanctionDate || '',
    mecIcRecommendation: ss?.mecIcRecommendation || '',
    boardMecRecommendation: ss?.boardMecRecommendation || '',
    sanctionCrossVerifiedSummary: ss?.sanctionCrossVerifiedSummary || '',
  };

  const optionalTokens: Record<string, string> = {};
  for (const [key, val] of Object.entries(semanticMap)) {
    optionalTokens[`#${key}#`] = val;
    optionalTokens[`{{${key}}}`] = val;
    optionalTokens[`[${key}]`] = val;
  }

  return { requiredTokens, optionalTokens };
}

function replaceTokensInParagraph(
  xmlDoc: Document,
  pEl: Element,
  tokenMap: Record<string, string>
): Set<string> {
  const replacedKeys = new Set<string>();
  const keys = Object.keys(tokenMap).sort((a, b) => b.length - a.length);
  if (keys.length === 0) return replacedKeys;

  // Iterative scan so multiple tokens in one paragraph are all replaced cleanly
  let safety = 0;
  while (safety < 40) {
    safety++;
    const fullText = collectDirectTextNodes(pEl)
      .map((t) => t.textContent ?? '')
      .join('');
    if (!fullText) break;

    let bestIdx = -1;
    let bestKey = '';

    for (const key of keys) {
      const idx = fullText.indexOf(key);
      if (idx !== -1 && (bestIdx === -1 || idx < bestIdx)) {
        // Avoid infinite loop if replacement equals key (e.g., unfilled #code#)
        if (tokenMap[key] !== key) {
          bestIdx = idx;
          bestKey = key;
        }
      }
    }

    if (bestIdx === -1) break;
    replaceSpanInParagraph(xmlDoc, pEl, bestIdx, bestIdx + bestKey.length, tokenMap[bestKey]);
    replacedKeys.add(bestKey);
  }

  return replacedKeys;
}

function hasAnyKnownToken(text: string, tokenKeys: string[]): boolean {
  return tokenKeys.some((k) => text.includes(k));
}

function nonEmpty(v: string | undefined): string | null {
  if (!v) return null;
  const trimmed = v.trim();
  return trimmed ? trimmed : null;
}

function paraReplacedAnyOf(
  replacedTokensMap: Map<Element, Set<string>>,
  pEl: Element,
  candidateKeys: string[]
): boolean {
  const set = replacedTokensMap.get(pEl);
  if (!set || set.size === 0) return false;
  return candidateKeys.some((k) => set.has(k));
}

function cellReplacedAnyToken(
  replacedTokensMap: Map<Element, Set<string>>,
  tcEl: Element
): boolean {
  return directChildren(tcEl, 'p').some((p) => {
    const s = replacedTokensMap.get(p);
    return Boolean(s && s.size > 0);
  });
}

function isSectionBoundaryText(text: string): boolean {
  const t = text.replace(/\s+/g, ' ').trim();
  if (!t) return false;
  if (
    /^(?:Justification\s+of\s+(?:the\s+)?Proposed\s+Facility|Previous\s+Board\s+Decision|Subject\s*:|Key\s+Points\s*:|Note\s*:\s*Information\s+Regarding\s+Down)/i.test(
      t
    )
  ) {
    return true;
  }
  if (/^(?:1[0-7]|[1-9])\s*[.)]\s*[A-Za-z]/.test(t)) return true;
  if (
    /^(?:Nature\s+of\s+Business|Liability\s+Position\s+of|Liability\s+of\s+the\s+Client|CIB\s+Status|Legal\s+Action\s+Status|Audit,\s*Compliance|Security\s*:|Source\s+of\s+Repayment|Sequence\s+of\s+Head\s+Office|Brief\s+Particulars\s+of\s+The\s+Client|Financials\s+of\s+The\s+Client|Branch\s+Visit\s+Report|Recommendation\s+of\s+(?:the\s+)?(?:Investment\s+Committee|Management\s+Executive\s+Committee|Branch)|AI\s+Cross-Verified\s+Facility|Branch\s+Recommendation|Recommendation\s+of\s+(?:Internal\s+Control|IC\s*&?\s*CD|ICCD)|Observations?\s*(?:and|&|\/)\s*Recommendations?\s*of\s*SAMD|SAMD\s*Observations?|Particulars\s+of\s+(?:the\s+)?(?:Proposed\s+)?Facility|Special\s+Term\(s\))/i.test(
      t
    )
  ) {
    return true;
  }
  if (
    /^(?:[bc]\.\s*(?:Investment\s+was\s+not\s+created|The\s+client\s+is\s+not\s+a\s+willful)|(?:4|5)[.)]\s*(?:Investment\s+was\s+not\s+created|The\s+client\s+is\s+not\s+a\s+willful)|(?:\(\s*(?:c|iii)\s*\)|(?:c|iii)[.)])\s*Others\s*:?)/i.test(
      t
    )
  ) {
    return true;
  }
  if (/^(?:Particular\s+of\s+the\s+Proprietor|Remarks\s*:\s*Director\s+of\s+any\s+Bank)/i.test(t)) {
    return true;
  }
  if (
    /^(?:The\s+proposal\s+is\s+hereby\s+placed|Submitted\s+for\s+kind\s+decision|Union\s+Bank\s+PLC\s+Unit|Special\s+Asset\s+Management\s+Division|\([A-Z][a-z]+\s+[A-Z]|Deputy\s+Managing\s+Director|Additional\s+Managing\s+Director|Managing\s+Director\b)/i.test(
      t
    )
  ) {
    return true;
  }
  return false;
}

/**
 * Collects contiguous sibling <w:p> elements directly following `headingP` inside the same parent
 * container, stopping at any table (<w:tbl>) or any subsequent section/closing boundary.
 */
function collectContiguousSubParagraphs(headingP: Element, stopAtSubBullets = false): Element[] {
  const out: Element[] = [];
  let node: ChildNode | null = headingP.nextSibling;
  while (node) {
    if (node.nodeType === 1) {
      const el = node as Element;
      if (el.localName === 'tbl' || firstDescendant(el, 'tbl')) {
        break;
      }
      if (el.localName === 'p') {
        const subTxt = getParagraphPlainText(el).trim();
        if (isSectionBoundaryText(subTxt)) break;
        if (stopAtSubBullets && (/^[bc]\.\s+/i.test(subTxt) || /^[45][.)]\s+/i.test(subTxt))) break;
        out.push(el);
      } else if (el.localName === 'sdt') {
        const sdtP = firstDescendant(el, 'p');
        if (sdtP) {
          const subTxt = getParagraphPlainText(sdtP).trim();
          if (isSectionBoundaryText(subTxt)) break;
          if (stopAtSubBullets && (/^[bc]\.\s+/i.test(subTxt) || /^[45][.)]\s+/i.test(subTxt))) break;
          out.push(sdtP);
        }
      }
    }
    node = node.nextSibling;
  }
  return out;
}

/**
 * Inserts/updates body sub-paragraphs right under `headingP`, cloning existing sub-paragraph styling
 * when available or building clean non-bold/non-underlined runs inheriting `headingP` font/size.
 */
function populateSubParagraphLines(
  xmlDoc: Document,
  headingP: Element,
  existingSub: Element[],
  lines: string[],
  defaultIndent = '180'
): Element | null {
  if (lines.length === 0) return null;

  const styledSub =
    existingSub.find((p) => getParagraphPlainText(p).trim() !== '') ?? existingSub[0] ?? null;

  const createStyledPara = (lineText: string): Element => {
    if (styledSub) {
      const cloned = styledSub.cloneNode(true) as Element;
      setParagraphTextPreservingStyle(xmlDoc, cloned, lineText);
      return cloned;
    }
    const pNew = xmlDoc.createElementNS(W_NS, 'w:p');
    const pPr = xmlDoc.createElementNS(W_NS, 'w:pPr');
    if (defaultIndent) {
      const ind = xmlDoc.createElementNS(W_NS, 'w:ind');
      ind.setAttribute('w:left', defaultIndent);
      pPr.appendChild(ind);
    }
    const sp = xmlDoc.createElementNS(W_NS, 'w:spacing');
    sp.setAttribute('w:before', '15');
    sp.setAttribute('w:after', '15');
    pPr.appendChild(sp);
    pNew.appendChild(pPr);

    const rEl = xmlDoc.createElementNS(W_NS, 'w:r');
    const cleanRPr = buildCleanValueRPr(headingP);
    if (cleanRPr) {
      rEl.appendChild(cleanRPr);
    }
    const tEl = xmlDoc.createElementNS(W_NS, 'w:t');
    setTextNodeValue(tEl, lineText);
    rEl.appendChild(tEl);
    pNew.appendChild(rEl);
    return pNew;
  };

  if (existingSub.length > 0) {
    setParagraphTextPreservingStyle(xmlDoc, existingSub[0], lines[0]);
    let insertAfter: Element = existingSub[0];
    for (let k = 1; k < lines.length; k++) {
      if (k < existingSub.length) {
        setParagraphTextPreservingStyle(xmlDoc, existingSub[k], lines[k]);
        insertAfter = existingSub[k];
      } else {
        const cloned = createStyledPara(lines[k]);
        insertAfter.parentNode?.insertBefore(cloned, insertAfter.nextSibling);
        insertAfter = cloned;
      }
    }
    for (let k = lines.length; k < existingSub.length; k++) {
      existingSub[k].parentNode?.removeChild(existingSub[k]);
    }
    return insertAfter;
  } else {
    let insertAfter: Element = headingP;
    for (const line of lines) {
      const pNew = createStyledPara(line);
      insertAfter.parentNode?.insertBefore(pNew, insertAfter.nextSibling);
      insertAfter = pNew;
    }
    return insertAfter;
  }
}

/**
 * Populates a narrative heading paragraph that may either hold its value inline after ":"
 * OR place its body in sub-paragraph slot(s) below the heading (or adjacent/next-row table cell).
 */
function populateNarrativeHeading(
  xmlDoc: Document,
  pEl: Element,
  valueText: string,
  preferSubParagraphs = false
) {
  const fullText = getParagraphPlainText(pEl).trim();
  const colonIdx = fullText.indexOf(':');
  const existingTail = colonIdx !== -1 ? fullText.slice(colonIdx + 1).trim() : '';
  const subParas = collectContiguousSubParagraphs(pEl);
  const lines = valueText
    .replace(/\r\n/g, '\n')
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);
  if (lines.length === 0) return;

  const nonEmptySubParas = subParas.filter((sp) => getParagraphPlainText(sp).trim() !== '');

  // Check if pEl sits in a 2+ cell table row as [Label Cell, (":" Cell), Value Cell]
  const tcParent = pEl.parentElement?.localName === 'tc' ? pEl.parentElement : null;
  const trParent = tcParent?.parentElement?.localName === 'tr' ? tcParent.parentElement : null;
  if (tcParent && trParent) {
    const rowCells = directChildren(trParent, 'tc');
    const tcIdx = rowCells.indexOf(tcParent);
    if (
      rowCells.length >= 2 &&
      tcIdx !== -1 &&
      tcIdx < rowCells.length - 1 &&
      !existingTail &&
      nonEmptySubParas.length === 0
    ) {
      let valIdx = tcIdx + 1;
      if (getCellPlainText(rowCells[valIdx]).trim() === ':' && valIdx + 1 < rowCells.length) {
        valIdx += 1;
      }
      const nextCell = rowCells[valIdx];
      const nextText = getCellPlainText(nextCell).trim();
      if (nextText !== ':' && !isSectionBoundaryText(nextText)) {
        setCellTextPreservingFormat(xmlDoc, nextCell, lines.join('\n'));
        return;
      }
    }

    // Also support 2-row box layout: [Row r: Heading in 1 cell] followed by [Row r+1: empty single cell]
    const tblParent = trParent.parentElement?.localName === 'tbl' ? trParent.parentElement : null;
    if (tblParent && rowCells.length === 1 && !existingTail && nonEmptySubParas.length === 0) {
      const tblRows = directChildren(tblParent, 'tr');
      const trIdx = tblRows.indexOf(trParent);
      if (trIdx !== -1 && trIdx + 1 < tblRows.length) {
        const nextRowCells = directChildren(tblRows[trIdx + 1], 'tc');
        if (nextRowCells.length === 1) {
          const nextRowText = getCellPlainText(nextRowCells[0]).trim();
          if (nextRowText === '') {
            setCellTextPreservingFormat(xmlDoc, nextRowCells[0], lines.join('\n'));
            return;
          }
        }
      }
    }
  }

  // If sub-paragraph slots already exist below the heading and there is no inline tail (or multi-line/preferred),
  // write cleanly into sub-paragraphs so template layout & indentation stay intact.
  if (
    subParas.length > 0 &&
    (!existingTail || preferSubParagraphs || lines.length > 1)
  ) {
    if (existingTail && !preferSubParagraphs) {
      if (setParagraphValueAfterColon(xmlDoc, pEl, lines.join('\n'))) {
        for (const sp of subParas) {
          sp.parentNode?.removeChild(sp);
        }
        return;
      }
    }
    populateSubParagraphLines(xmlDoc, pEl, subParas, lines, '120');
    return;
  }

  if (colonIdx !== -1 && !preferSubParagraphs) {
    if (setParagraphValueAfterColon(xmlDoc, pEl, lines.join('\n'))) {
      return;
    }
  }

  populateSubParagraphLines(xmlDoc, pEl, subParas, lines, '120');
}

/**
 * Clones/updates table data rows in [dataStartIdx, dataEndIdx) preserving original <w:trPr>, <w:tcPr>, borders, fonts, and sizes.
 */
function populateTableDataRowsPreservingFormat(
  xmlDoc: Document,
  tbl: Element,
  dataStartIdx: number,
  dataEndIdx: number,
  rowsValues: string[][],
  allowAppend = true,
  clearWhenEmpty = false
) {
  const trs = directChildren(tbl, 'tr');
  const existingDataTrs = trs.slice(dataStartIdx, dataEndIdx);
  if (existingDataTrs.length === 0) return;

  if (rowsValues.length === 0) {
    if (!clearWhenEmpty) return;
    for (const tr of existingDataTrs) {
      const tcs = directChildren(tr, 'tc');
      for (const tc of tcs) {
        setCellTextPreservingFormat(xmlDoc, tc, '');
      }
    }
    return;
  }

  const prototypeTr = existingDataTrs[0];
  let insertAnchor: Element = existingDataTrs[existingDataTrs.length - 1];

  for (let i = 0; i < rowsValues.length; i++) {
    const vals = rowsValues[i];
    let targetTr: Element;
    if (i < existingDataTrs.length) {
      targetTr = existingDataTrs[i];
    } else if (allowAppend) {
      targetTr = prototypeTr.cloneNode(true) as Element;
      tbl.insertBefore(targetTr, insertAnchor.nextSibling);
      insertAnchor = targetTr;
    } else {
      break;
    }

    const tcs = directChildren(targetTr, 'tc');
    for (let c = 0; c < Math.min(tcs.length, vals.length); c++) {
      setCellTextPreservingFormat(xmlDoc, tcs[c], vals[c] ?? '');
    }
  }

  // Clear leftover empty placeholder rows if source has fewer rows than template slots
  for (let i = rowsValues.length; i < existingDataTrs.length; i++) {
    const tcs = directChildren(existingDataTrs[i], 'tc');
    for (const tc of tcs) {
      setCellTextPreservingFormat(xmlDoc, tc, '');
    }
  }
}

function ensureTableFormattingPreserved(tbl: Element, xmlDoc: Document) {
  let tblPr = directChildren(tbl, 'tblPr')[0] ?? null;
  if (!tblPr) {
    tblPr = xmlDoc.createElementNS(W_NS, 'w:tblPr');
    tbl.insertBefore(tblPr, tbl.firstChild);
  }
  if (!directChildren(tblPr, 'tblLayout')[0]) {
    const layout = xmlDoc.createElementNS(W_NS, 'w:tblLayout');
    layout.setAttribute('w:type', 'fixed');
    tblPr.appendChild(layout);
  }
  const trs = directChildren(tbl, 'tr');
  for (const tr of trs) {
    let trPr = directChildren(tr, 'trPr')[0] ?? null;
    if (!trPr) {
      trPr = xmlDoc.createElementNS(W_NS, 'w:trPr');
      tr.insertBefore(trPr, tr.firstChild);
    }
    if (!directChildren(trPr, 'cantSplit')[0]) {
      trPr.appendChild(xmlDoc.createElementNS(W_NS, 'w:cantSplit'));
    }
  }
}

function getAttrIgnoreNs(el: Element, localAttr: string): string | null {
  return el.getAttribute(`w:${localAttr}`) ?? el.getAttribute(localAttr);
}

function isKeyPointsParticularsTable(tableText: string): boolean {
  return (
    (/Particulars/i.test(tableText) && /Waiver\s+recommended\s+by/i.test(tableText)) ||
    (/Cost\s+of\s+Fund/i.test(tableText) && /Maximum\s+Waiver/i.test(tableText))
  );
}

/**
 * Protects Column 3 (grid col index 2) of rows beginning with a., b., or c.
 * inside the Key Points ("Particulars" | "Waiver recommended by:") table so that
 * existing data from the uploaded default IC Memo Format stays 100% untouched.
 */
function collectKeyPointsThirdColumnParagraphs(xmlDoc: Document): Set<Element> {
  const protectedParas = new Set<Element>();
  const tables = Array.from(xmlDoc.getElementsByTagNameNS(W_NS, 'tbl'));

  for (const tbl of tables) {
    const trs = directChildren(tbl, 'tr');
    const rowStrings = trs.map((tr) =>
      directChildren(tr, 'tc').map((tc) => getCellPlainText(tc)).join(' | ')
    );
    const tableText = rowStrings.join(' | ');
    if (!isKeyPointsParticularsTable(tableText)) continue;

    let activeABCVerticalMergeCol2 = false;

    for (const tr of trs) {
      const tcs = directChildren(tr, 'tc');
      let gridCol = 0;
      let col0Text = '';
      let col1Text = '';
      let col2Tc: Element | null = null;
      let col2HasVMergeContinue = false;
      let col2IsVMergeRestart = false;

      for (const tc of tcs) {
        const tcPr = directChildren(tc, 'tcPr')[0] ?? null;
        const gridSpanEl = tcPr ? directChildren(tcPr, 'gridSpan')[0] : null;
        const spanRaw = gridSpanEl ? Number(getAttrIgnoreNs(gridSpanEl, 'val')) : 1;
        const span = Number.isFinite(spanRaw) && spanRaw > 1 ? spanRaw : 1;

        const vMergeEl = tcPr ? directChildren(tcPr, 'vMerge')[0] : null;
        const vMergeVal = vMergeEl ? (getAttrIgnoreNs(vMergeEl, 'val') ?? 'continue') : null;

        const cellTxt = getCellPlainText(tc).trim();
        if (gridCol === 0) col0Text = cellTxt;
        if (gridCol <= 1 && gridCol + span > 1) col1Text = cellTxt;

        // Column 3 corresponds to 0-based grid column index 2
        if (gridCol <= 2 && gridCol + span > 2) {
          col2Tc = tc;
          if (vMergeEl) {
            if (vMergeVal === 'restart') col2IsVMergeRestart = true;
            else col2HasVMergeContinue = true;
          }
        }
        gridCol += span;
      }

      const startsWithABC =
        /^[abc]\.?$/i.test(col0Text) ||
        /^[abc]\.\s*\S/i.test(col0Text) ||
        (/^[abc]\./i.test(col0Text) && /(?:Total\s*\[|Cost\s+of\s+Fund|Maximum\s+Waiver)/i.test(col1Text || col0Text));

      if (startsWithABC) {
        activeABCVerticalMergeCol2 = col2IsVMergeRestart;
        if (col2Tc) {
          for (const pEl of Array.from(col2Tc.getElementsByTagNameNS(W_NS, 'p'))) {
            protectedParas.add(pEl);
          }
        }
      } else if (col2HasVMergeContinue && activeABCVerticalMergeCol2 && col2Tc) {
        for (const pEl of Array.from(col2Tc.getElementsByTagNameNS(W_NS, 'p'))) {
          protectedParas.add(pEl);
        }
      } else {
        activeABCVerticalMergeCol2 = false;
      }
    }
  }

  return protectedParas;
}

function getPrintableBodyWidthTwips(xmlDoc: Document): number {
  const body = firstDescendant(xmlDoc.documentElement, 'body');
  const sectPr = body ? directChildren(body, 'sectPr')[0] : firstDescendant(xmlDoc.documentElement, 'sectPr');
  if (!sectPr) return 9026;
  const pgSz = directChildren(sectPr, 'pgSz')[0];
  const pgMar = directChildren(sectPr, 'pgMar')[0];
  const pgW = Number(pgSz ? getAttrIgnoreNs(pgSz, 'w') : 11906) || 11906;
  const left = Number(pgMar ? getAttrIgnoreNs(pgMar, 'left') : 1440) || 1440;
  const right = Number(pgMar ? getAttrIgnoreNs(pgMar, 'right') : 1440) || 1440;
  return Math.max(4000, pgW - left - right);
}

function paragraphTriggersPageBreak(pEl: Element): { before: boolean; after: boolean } {
  const pPr = directChildren(pEl, 'pPr')[0] ?? null;
  let before = false;
  if (pPr) {
    const pbb = directChildren(pPr, 'pageBreakBefore')[0];
    if (pbb) {
      const val = getAttrIgnoreNs(pbb, 'val');
      if (val !== '0' && val !== 'false') {
        before = true;
      }
    }
    if (directChildren(pPr, 'sectPr')[0]) {
      return { before, after: true };
    }
  }
  const brs = Array.from(pEl.getElementsByTagNameNS(W_NS, 'br'));
  const hasPageBr = brs.some((br) => getAttrIgnoreNs(br, 'type') === 'page');
  return { before, after: hasPageBr };
}

function collectFirstPageTables(xmlDoc: Document): Set<Element> {
  const firstPage = new Set<Element>();
  const body = firstDescendant(xmlDoc.documentElement, 'body');
  if (!body) return firstPage;

  const isDefinitelyPage2PlusTable = (tbl: Element): boolean => {
    const txt = Array.from(tbl.getElementsByTagNameNS(W_NS, 'p'))
      .map((p) => getParagraphPlainText(p))
      .join(' ');
    return (
      (/Name of the Banks\/NBFIs/i.test(txt) && /CL Status/i.test(txt)) ||
      (/With respective unit/i.test(txt) && /With Other Bank/i.test(txt)) ||
      (/Type of Case/i.test(txt) && /Case No\./i.test(txt)) ||
      (/Name of the Authority/i.test(txt) && /Objection Status/i.test(txt)) ||
      /Total value of primary security/i.test(txt) ||
      /Value of the mortgaged properties/i.test(txt) ||
      /HO Sanction Reference No\./i.test(txt) ||
      (/Name of the Directors/i.test(txt) && /Share\s*\(%\)/i.test(txt)) ||
      (/Name of the bank\/NBFIs/i.test(txt) && /Number of Shares/i.test(txt)) ||
      (/Gross Sales/i.test(txt) && /Net Worth/i.test(txt))
    );
  };

  for (let i = 0; i < body.childNodes.length; i++) {
    const node = body.childNodes[i];
    if (node.nodeType !== 1) continue;
    const el = node as Element;

    if (el.localName === 'tbl') {
      if (isDefinitelyPage2PlusTable(el)) break;
      firstPage.add(el);
      continue;
    }

    if (el.localName === 'p') {
      const pTxt = getParagraphPlainText(el).replace(/\s+/g, ' ').trim();
      if (/^(?:3\s*[.)]\s*Liability\s+of\s+the\s+Client|4\s*[.)]\s*CIB\s+Status|5\s*[.)]\s*Legal\s+Action)/i.test(pTxt)) {
        break;
      }
      const br = paragraphTriggersPageBreak(el);
      if (br.before || br.after) break;
    } else if (el.localName === 'sdt') {
      const innerTbls = Array.from(el.getElementsByTagNameNS(W_NS, 'tbl'));
      for (const tbl of innerTbls) {
        if (isDefinitelyPage2PlusTable(tbl)) return firstPage;
        firstPage.add(tbl);
      }
      const innerPs = Array.from(el.getElementsByTagNameNS(W_NS, 'p'));
      for (const pEl of innerPs) {
        const br = paragraphTriggersPageBreak(pEl);
        if (br.before || br.after) return firstPage;
      }
    }
  }

  return firstPage;
}

/**
 * Configures a Page 1 table to AutoFit automatically within the available window width,
 * preserving existing borders, fonts, margins, cell colors, and column proportions.
 */
function ensureFirstPageTableAutoFit(tbl: Element, xmlDoc: Document, printableWidthTwips: number) {
  let tblPr = directChildren(tbl, 'tblPr')[0] ?? null;
  if (!tblPr) {
    tblPr = xmlDoc.createElementNS(W_NS, 'w:tblPr');
    tbl.insertBefore(tblPr, tbl.firstChild);
  }

  // Force AutoFit layout instead of fixed horizontal overflow
  let layoutEl = directChildren(tblPr, 'tblLayout')[0] ?? null;
  if (!layoutEl) {
    layoutEl = xmlDoc.createElementNS(W_NS, 'w:tblLayout');
    tblPr.appendChild(layoutEl);
  }
  layoutEl.setAttribute('w:type', 'autofit');

  // Clamp table indentation so table never pushes past right page boundary
  const tblIndEl = directChildren(tblPr, 'tblInd')[0] ?? null;
  if (tblIndEl) {
    const indW = Number(getAttrIgnoreNs(tblIndEl, 'w')) || 0;
    const indType = getAttrIgnoreNs(tblIndEl, 'type') ?? 'dxa';
    if (indW < 0 || (indType === 'dxa' && indW > 240)) {
      tblIndEl.setAttribute('w:w', '0');
      tblIndEl.setAttribute('w:type', 'dxa');
    }
  }

  // Read original tblGrid column widths as baseline
  const tblGrid = directChildren(tbl, 'tblGrid')[0] ?? null;
  const gridCols = tblGrid ? directChildren(tblGrid, 'gridCol') : [];
  const origGridWidths = gridCols.map((gc) => Math.max(0, Number(getAttrIgnoreNs(gc, 'w')) || 0));
  const origGridSum = origGridWidths.reduce((a, b) => a + b, 0);

  // Compute target percentage (OOXML pct: 5000 = 100%)
  let tblWEl = directChildren(tblPr, 'tblW')[0] ?? null;
  const rawType = tblWEl ? (getAttrIgnoreNs(tblWEl, 'type') ?? 'dxa').toLowerCase() : '';
  const rawW = tblWEl ? Number(getAttrIgnoreNs(tblWEl, 'w')) || 0 : 0;

  let targetTblPct = 5000;
  if (rawType === 'pct' && rawW > 0) {
    targetTblPct = rawW >= 3750 ? 5000 : Math.max(1500, Math.min(5000, rawW));
  } else if (rawType === 'dxa' && rawW > 0) {
    targetTblPct =
      rawW >= printableWidthTwips * 0.75 || rawW > printableWidthTwips
        ? 5000
        : Math.max(1500, Math.min(5000, Math.round((rawW / printableWidthTwips) * 5000)));
  } else if (origGridSum > 0 && origGridSum < printableWidthTwips * 0.75) {
    targetTblPct = Math.max(1500, Math.min(5000, Math.round((origGridSum / printableWidthTwips) * 5000)));
  }

  if (!tblWEl) {
    tblWEl = xmlDoc.createElementNS(W_NS, 'w:tblW');
    tblPr.insertBefore(tblWEl, tblPr.firstChild);
  }
  tblWEl.setAttribute('w:w', String(targetTblPct));
  tblWEl.setAttribute('w:type', 'pct');

  const targetTwips = Math.round((targetTblPct / 5000) * printableWidthTwips);

  // Proportionally scale <w:gridCol> widths so sum never exceeds available window width
  if (gridCols.length > 0 && origGridSum > 0 && (origGridSum > targetTwips || (targetTblPct === 5000 && origGridSum !== targetTwips))) {
    const scale = targetTwips / origGridSum;
    let running = 0;
    for (let i = 0; i < gridCols.length; i++) {
      const scaled =
        i === gridCols.length - 1
          ? Math.max(120, targetTwips - running)
          : Math.max(120, Math.round(origGridWidths[i] * scale));
      gridCols[i].setAttribute('w:w', String(scaled));
      running += scaled;
    }
  }

  // Convert fixed/overflowing cell widths to proportional pct (<= 5000) so Word AutoFit stays clean
  const trs = directChildren(tbl, 'tr');
  for (const tr of trs) {
    let trPr = directChildren(tr, 'trPr')[0] ?? null;
    if (!trPr) {
      trPr = xmlDoc.createElementNS(W_NS, 'w:trPr');
      tr.insertBefore(trPr, tr.firstChild);
    }
    if (!directChildren(trPr, 'cantSplit')[0]) {
      trPr.appendChild(xmlDoc.createElementNS(W_NS, 'w:cantSplit'));
    }

    const tcs = directChildren(tr, 'tc');
    const rowTcMeta = tcs.map((tc) => {
      const tcPr = directChildren(tc, 'tcPr')[0] ?? null;
      const tcWEl = tcPr ? directChildren(tcPr, 'tcW')[0] ?? null : null;
      const t = tcWEl ? (getAttrIgnoreNs(tcWEl, 'type') ?? 'dxa').toLowerCase() : '';
      const w = tcWEl ? Number(getAttrIgnoreNs(tcWEl, 'w')) || 0 : 0;
      const gridSpanEl = tcPr ? directChildren(tcPr, 'gridSpan')[0] : null;
      const span = Math.max(1, Number(gridSpanEl ? getAttrIgnoreNs(gridSpanEl, 'val') : 1) || 1);
      return { tc, tcWEl, type: t, w, span };
    });

    const dxaSum = rowTcMeta.reduce((acc, m) => acc + (m.type === 'dxa' && m.w > 0 ? m.w : 0), 0);
    const pctSum = rowTcMeta.reduce((acc, m) => acc + (m.type === 'pct' && m.w > 0 ? m.w : 0), 0);

    if (dxaSum > 0 && rowTcMeta.every((m) => m.type !== 'pct')) {
      let runningPct = 0;
      for (let idx = 0; idx < rowTcMeta.length; idx++) {
        const m = rowTcMeta[idx];
        if (!m.tcWEl || m.w <= 0) continue;
        const pct =
          idx === rowTcMeta.length - 1
            ? Math.max(100, 5000 - runningPct)
            : Math.max(100, Math.round((m.w / dxaSum) * 5000));
        m.tcWEl.setAttribute('w:w', String(Math.min(5000, pct)));
        m.tcWEl.setAttribute('w:type', 'pct');
        runningPct += pct;
      }
    } else if (pctSum > 5000) {
      let runningPct = 0;
      for (let idx = 0; idx < rowTcMeta.length; idx++) {
        const m = rowTcMeta[idx];
        if (!m.tcWEl || m.type !== 'pct' || m.w <= 0) continue;
        const pct =
          idx === rowTcMeta.length - 1
            ? Math.max(100, 5000 - runningPct)
            : Math.max(100, Math.round((m.w / pctSum) * 5000));
        m.tcWEl.setAttribute('w:w', String(pct));
        runningPct += pct;
      }
    }
  }
}

function buildNativeCollateralValuationTableXml(
  xmlDoc: Document,
  bp: BranchProposalData,
  bodyWidthTwips: number
): Element {
  const pcts = [13, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7];
  const colWidths = pcts.map((pct) => Math.floor((pct / 100) * bodyWidthTwips));
  const diff = bodyWidthTwips - colWidths.reduce((a, b) => a + b, 0);
  if (colWidths.length > 0) colWidths[colWidths.length - 1] += diff;

  const tbl = xmlDoc.createElementNS(W_NS, 'w:tbl');
  const tblPr = xmlDoc.createElementNS(W_NS, 'w:tblPr');
  const tblW = xmlDoc.createElementNS(W_NS, 'w:tblW');
  tblW.setAttribute('w:w', String(bodyWidthTwips));
  tblW.setAttribute('w:type', 'dxa');
  tblPr.appendChild(tblW);

  const borders = xmlDoc.createElementNS(W_NS, 'w:tblBorders');
  for (const side of ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']) {
    const b = xmlDoc.createElementNS(W_NS, `w:${side}`);
    b.setAttribute('w:val', 'dotted');
    b.setAttribute('w:sz', '4');
    b.setAttribute('w:space', '0');
    b.setAttribute('w:color', '000000');
    borders.appendChild(b);
  }
  tblPr.appendChild(borders);

  const tblLayout = xmlDoc.createElementNS(W_NS, 'w:tblLayout');
  tblLayout.setAttribute('w:type', 'fixed');
  tblPr.appendChild(tblLayout);
  tbl.appendChild(tblPr);

  const tblGrid = xmlDoc.createElementNS(W_NS, 'w:tblGrid');
  for (const w of colWidths) {
    const gc = xmlDoc.createElementNS(W_NS, 'w:gridCol');
    gc.setAttribute('w:w', String(w));
    tblGrid.appendChild(gc);
  }
  tbl.appendChild(tblGrid);

  const makeCell = (
    text: string,
    opts: {
      widthTwips: number;
      bold?: boolean;
      center?: boolean;
      gridSpan?: number;
      vMerge?: 'restart' | 'continue';
    }
  ): Element => {
    const tc = xmlDoc.createElementNS(W_NS, 'w:tc');
    const tcPr = xmlDoc.createElementNS(W_NS, 'w:tcPr');
    const tcW = xmlDoc.createElementNS(W_NS, 'w:tcW');
    tcW.setAttribute('w:w', String(opts.widthTwips));
    tcW.setAttribute('w:type', 'dxa');
    tcPr.appendChild(tcW);

    if (opts.gridSpan && opts.gridSpan > 1) {
      const gs = xmlDoc.createElementNS(W_NS, 'w:gridSpan');
      gs.setAttribute('w:val', String(opts.gridSpan));
      tcPr.appendChild(gs);
    }
    if (opts.vMerge) {
      const vm = xmlDoc.createElementNS(W_NS, 'w:vMerge');
      if (opts.vMerge === 'restart') {
        vm.setAttribute('w:val', 'restart');
      }
      tcPr.appendChild(vm);
    }

    const tcMar = xmlDoc.createElementNS(W_NS, 'w:tcMar');
    for (const [mSide, mVal] of [
      ['top', '16'],
      ['bottom', '16'],
      ['left', '55'],
      ['right', '55'],
    ]) {
      const mEl = xmlDoc.createElementNS(W_NS, `w:${mSide}`);
      mEl.setAttribute('w:w', mVal);
      mEl.setAttribute('w:type', 'dxa');
      tcMar.appendChild(mEl);
    }
    tcPr.appendChild(tcMar);

    const vAlign = xmlDoc.createElementNS(W_NS, 'w:vAlign');
    vAlign.setAttribute('w:val', 'center');
    tcPr.appendChild(vAlign);
    tc.appendChild(tcPr);

    const pEl = xmlDoc.createElementNS(W_NS, 'w:p');
    const pPr = xmlDoc.createElementNS(W_NS, 'w:pPr');
    const sp = xmlDoc.createElementNS(W_NS, 'w:spacing');
    sp.setAttribute('w:before', '0');
    sp.setAttribute('w:after', '0');
    sp.setAttribute('w:line', '210');
    sp.setAttribute('w:lineRule', 'auto');
    pPr.appendChild(sp);
    if (opts.center) {
      const jc = xmlDoc.createElementNS(W_NS, 'w:jc');
      jc.setAttribute('w:val', 'center');
      pPr.appendChild(jc);
    }
    pEl.appendChild(pPr);

    const lines = text.split('\n');
    if (lines.some((l) => l !== '')) {
      const rEl = xmlDoc.createElementNS(W_NS, 'w:r');
      const rPr = xmlDoc.createElementNS(W_NS, 'w:rPr');
      const fonts = xmlDoc.createElementNS(W_NS, 'w:rFonts');
      fonts.setAttribute('w:ascii', 'Times New Roman');
      fonts.setAttribute('w:hAnsi', 'Times New Roman');
      fonts.setAttribute('w:cs', 'Times New Roman');
      rPr.appendChild(fonts);
      if (opts.bold) {
        rPr.appendChild(xmlDoc.createElementNS(W_NS, 'w:b'));
      }
      const sz = xmlDoc.createElementNS(W_NS, 'w:sz');
      sz.setAttribute('w:val', '18');
      rPr.appendChild(sz);
      const szCs = xmlDoc.createElementNS(W_NS, 'w:szCs');
      szCs.setAttribute('w:val', '18');
      rPr.appendChild(szCs);
      rEl.appendChild(rPr);

      for (let i = 0; i < lines.length; i++) {
        if (i > 0) rEl.appendChild(xmlDoc.createElementNS(W_NS, 'w:br'));
        const tEl = xmlDoc.createElementNS(W_NS, 'w:t');
        setTextNodeValue(tEl, lines[i]);
        rEl.appendChild(tEl);
      }
      pEl.appendChild(rEl);
    }

    tc.appendChild(pEl);
    return tc;
  };

  const makeRow = (cells: Element[], isHeader = false): Element => {
    const tr = xmlDoc.createElementNS(W_NS, 'w:tr');
    const trPr = xmlDoc.createElementNS(W_NS, 'w:trPr');
    trPr.appendChild(xmlDoc.createElementNS(W_NS, 'w:cantSplit'));
    if (isHeader) {
      trPr.appendChild(xmlDoc.createElementNS(W_NS, 'w:tblHeader'));
    }
    tr.appendChild(trPr);
    for (const c of cells) tr.appendChild(c);
    return tr;
  };

  const sumCols = (from: number, to: number) =>
    colWidths.slice(from, to).reduce((acc, w) => acc + w, 0);

  tbl.appendChild(
    makeRow(
      [
        makeCell('Schedule', { widthTwips: colWidths[0], bold: true, center: true, vMerge: 'restart' }),
        makeCell('Value of the mortgaged properties as assessed', {
          widthTwips: sumCols(1, 11),
          bold: true,
          center: true,
          gridSpan: 10,
        }),
      ],
      true
    )
  );
  tbl.appendChild(
    makeRow(
      [
        makeCell('', { widthTwips: colWidths[0], vMerge: 'continue' }),
        makeCell('At the time of allowing investment', {
          widthTwips: sumCols(1, 5),
          bold: true,
          center: true,
          gridSpan: 4,
        }),
        makeCell('At present', {
          widthTwips: sumCols(5, 11),
          bold: true,
          center: true,
          gridSpan: 6,
        }),
      ],
      true
    )
  );
  const vd = bp.section7ValuationDates;
  const origBranchHdr = vd?.origBranchDate ? `By Branch\non ${vd.origBranchDate}` : 'By Branch\non………..';
  const origSurvHdr = vd?.origSurvDate ? `Surveyor\non ${vd.origSurvDate}` : 'Surveyor\non……………..';
  const presBranchHdr = vd?.presBranchDate ? `By Branch\non ${vd.presBranchDate}` : 'By Branch\non……………. ';
  const presSurvHdr = vd?.presSurvDate ? `Surveyor\non ${vd.presSurvDate}` : 'Surveyor\non………….';
  const presAvHdr = vd?.presAvDate ? `By AV Cell\non ${vd.presAvDate}` : 'By AV Cell\non……………';

  tbl.appendChild(
    makeRow(
      [
        makeCell('', { widthTwips: colWidths[0], vMerge: 'continue' }),
        makeCell(origBranchHdr, { widthTwips: sumCols(1, 3), bold: true, center: true, gridSpan: 2 }),
        makeCell(origSurvHdr, { widthTwips: sumCols(3, 5), bold: true, center: true, gridSpan: 2 }),
        makeCell(presBranchHdr, { widthTwips: sumCols(5, 7), bold: true, center: true, gridSpan: 2 }),
        makeCell(presSurvHdr, { widthTwips: sumCols(7, 9), bold: true, center: true, gridSpan: 2 }),
        makeCell(presAvHdr, { widthTwips: sumCols(9, 11), bold: true, center: true, gridSpan: 2 }),
      ],
      true
    )
  );
  tbl.appendChild(
    makeRow(
      [
        makeCell('', { widthTwips: colWidths[0], vMerge: 'continue' }),
        ...Array.from({ length: 10 }, (_, idx) =>
          makeCell(idx % 2 === 0 ? 'MV' : 'FSV', {
            widthTwips: colWidths[idx + 1],
            bold: true,
            center: true,
          })
        ),
      ],
      true
    )
  );

  for (const r of bp.section7ValuationRows ?? []) {
    const isTotal = /Grand/i.test(r.schedule);
    const vals = [
      r.origBranchMv,
      r.origBranchFsv,
      r.origSurvMv,
      r.origSurvFsv,
      r.presBranchMv,
      r.presBranchFsv,
      r.presSurvMv,
      r.presSurvFsv,
      r.presAvMv,
      r.presAvFsv,
    ];
    tbl.appendChild(
      makeRow([
        makeCell(r.schedule || '', { widthTwips: colWidths[0], bold: isTotal }),
        ...vals.map((v, idx) =>
          makeCell(v || '', { widthTwips: colWidths[idx + 1], center: true, bold: isTotal })
        ),
      ])
    );
  }

  tbl.appendChild(
    makeRow([
      makeCell(
        `Outstanding to Lowest Security value Coverage (%): ${bp.section7CoveragePct?.trim() || '……………..%'}`,
        {
          widthTwips: bodyWidthTwips,
          bold: true,
          center: true,
          gridSpan: 11,
        }
      ),
    ])
  );

  return tbl;
}

function setRowCellsBoldState(xmlDoc: Document, tr: Element, bold: boolean) {
  const tcs = directChildren(tr, 'tc');
  for (const tc of tcs) {
    for (const rEl of Array.from(tc.getElementsByTagNameNS(W_NS, 'r'))) {
      let rPr = directChildren(rEl, 'rPr')[0] ?? null;
      if (bold) {
        if (!rPr) {
          rPr = xmlDoc.createElementNS(W_NS, 'w:rPr');
          rEl.insertBefore(rPr, rEl.firstChild);
        }
        if (!directChildren(rPr, 'b')[0]) {
          rPr.insertBefore(xmlDoc.createElementNS(W_NS, 'w:b'), rPr.firstChild);
        }
      } else if (rPr) {
        for (const tag of ['b', 'bCs']) {
          const bEl = directChildren(rPr, tag)[0];
          if (bEl) rPr.removeChild(bEl);
        }
      }
    }
  }
}

function applyValuationHeaderDatesToTable(
  xmlDoc: Document,
  trs: Element[],
  hdrEndIdx: number,
  bp: BranchProposalData | null,
  touchedElements: Set<Element>
) {
  const vd = bp?.section7ValuationDates;
  if (!vd) return;
  const slots = [
    { match: /By\s+Branch/i, val: vd.origBranchDate?.trim() || '' },
    { match: /Surveyor/i, val: vd.origSurvDate?.trim() || '' },
    { match: /By\s+Branch/i, val: vd.presBranchDate?.trim() || '' },
    { match: /Surveyor/i, val: vd.presSurvDate?.trim() || '' },
    { match: /By\s+AV\s+Cell/i, val: vd.presAvDate?.trim() || '' },
  ];
  for (let rIdx = 0; rIdx < Math.min(hdrEndIdx, trs.length); rIdx++) {
    const tcs = directChildren(trs[rIdx], 'tc');
    const rowJoined = tcs.map((tc) => getCellPlainText(tc)).join(' ');
    if (!/By\s+Branch/i.test(rowJoined) || !/Surveyor/i.test(rowJoined)) continue;
    let slotCursor = 0;
    for (const tc of tcs) {
      const txt = getCellPlainText(tc).trim();
      if (!txt || /^Schedule$/i.test(txt)) continue;
      if (slotCursor < slots.length && slots[slotCursor].match.test(txt)) {
        const dt = slots[slotCursor].val;
        if (dt) {
          const updated = txt.replace(/(\bon\s*)([^\r\n]*)/i, `$1${dt}`);
          if (updated !== txt) {
            setCellTextPreservingFormat(xmlDoc, tc, updated);
            touchedElements.add(tc);
          }
        }
        slotCursor++;
      }
    }
    break;
  }
}

/**
 * Structural & label-based population for uploaded .docx templates that do not use explicit #code# tokens
 * (or for mixed/untokenized sections and tables in a Bank Memo template).
 * Strictly preserves all tables, nested tables, borders, column widths, fonts, sizes, margins, orientation, headers, and footers.
 */
function applyStructuralPopulations(
  xmlDoc: Document,
  memo: ResolvedICMemo,
  replacedTokensMap: Map<Element, Set<string>>,
  stageMemo?: ResolvedStageMemo | null
): Set<Element> {
  const touchedElements = new Set<Element>();
  const ph = memo.placeholders;
  const bp = memo.branchProposal;
  const clientName = nonEmpty(bp?.section10Particulars?.nameOfClient) || nonEmpty(ph['#2#']);

  const bodyEl = firstDescendant(xmlDoc.documentElement, 'body');
  if (!bodyEl) return touchedElements;

  let collateralHeadingPara: Element | null = null;
  let collateralInsertAfterAnchor: Element | null = null;
  let collateralOthersHeadingPara: Element | null = null;
  let sec7HeadingPara: Element | null = null;
  let populatedCollateralValuationTable = false;

  // 1. Process all paragraphs in document order (supporting headings in body, SDTs, and 1-cell layout boxes;
  // multi-column key-value tables are handled below unless explicitly detected as a [Heading | Value] row)
  const allParas = Array.from(xmlDoc.getElementsByTagNameNS(W_NS, 'p'));
  for (let i = 0; i < allParas.length; i++) {
    const pEl = allParas[i];
    if (!pEl.parentNode) continue;
    const text = getParagraphPlainText(pEl).trim();
    const normText = text.replace(/\s+/g, ' ').trim();
    if (!normText) continue;

    // 1. Nature of Business:
    if (
      /^(?:1\.\s*)?Nature\s+of\s+Business\s*:?/i.test(normText) &&
      nonEmpty(ph['#54#']) &&
      !paraReplacedAnyOf(replacedTokensMap, pEl, ['#54#', '#natureOfBusiness#', '{{natureOfBusiness}}', '[natureOfBusiness]'])
    ) {
      // Avoid touching multi-column Section 10 row if it sits inside a 3/4 col table (Section 10 handles Business Type/Nature)
      const parentTc = pEl.parentElement?.localName === 'tc' ? pEl.parentElement : null;
      const parentTr = parentTc?.parentElement?.localName === 'tr' ? parentTc.parentElement : null;
      const colCount = parentTr ? directChildren(parentTr, 'tc').length : 0;
      if (colCount <= 2) {
        populateNarrativeHeading(xmlDoc, pEl, ph['#54#'], false);
      }
      continue;
    }

    // 2. Liability Position ... as on ...:
    if (
      /^(?:2\.\s*)?Liability\s+Position.*as\s+on\b/i.test(normText) &&
      nonEmpty(ph['#68#']) &&
      !paraReplacedAnyOf(replacedTokensMap, pEl, ['#68#', '#osDate#', '#printDate#', '{{osDate}}'])
    ) {
      const m = text.match(/as\s+on\s+([^:]+):?/i);
      if (m) {
        const start = text.indexOf(m[1], text.toLowerCase().search(/as\s+on/));
        if (start !== -1) {
          replaceSpanInParagraph(xmlDoc, pEl, start, start + m[1].length, ph['#68#']);
        }
      }
      continue;
    }

    // 4. CIB Status: Report dated ... shows:
    if (
      /^(?:4\.\s*)?CIB\s+Status\s*:/i.test(normText) &&
      nonEmpty(ph['#62#']) &&
      !paraReplacedAnyOf(replacedTokensMap, pEl, ['#62#', '#cibDate#', '{{cibDate}}'])
    ) {
      const m = text.match(/Report\s+dated\s+(.+?)\s*shows/i);
      if (m && m[1]) {
        const trimmedTarget = m[1].trim();
        const start = text.indexOf(trimmedTarget, text.toLowerCase().search(/report\s+dated/));
        if (start !== -1) {
          replaceSpanInParagraph(xmlDoc, pEl, start, start + trimmedTarget.length, ph['#62#']);
        }
      }
      continue;
    }

    // 5. Legal Action Status header note
    if (/^(?:5\.\s*)?Legal\s+Action\s+Status[^:]*:/i.test(normText) && bp?.section5StatusNote !== undefined) {
      if (nonEmpty(bp.section5StatusNote)) {
        setParagraphValueAfterColon(xmlDoc, pEl, bp.section5StatusNote);
      }
      continue;
    }

    // 6. Audit, Compliance header note
    if (/^(?:6\.\s*)?Audit,\s*Compliance[^:]*:/i.test(normText) && bp?.section6StatusNote !== undefined) {
      if (nonEmpty(bp.section6StatusNote)) {
        setParagraphValueAfterColon(xmlDoc, pEl, bp.section6StatusNote);
      }
      continue;
    }

    // 7. Security heading & 7a / 7b / 7c Notes & Collateral Schedules (supporting both a./b./c. and (i)/(ii)/(iii))
    if (/^7\s*[.)]\s*Securit/i.test(normText) && !/\.{3,}\s*\d+$/.test(normText)) {
      sec7HeadingPara = pEl;
      continue;
    }
    if (
      /^(?:\(\s*(?:a|i)\s*\)|(?:a|i)[.)])\s*Primary(?:\s+Security)?\s*:?/i.test(normText) &&
      !/\.{3,}\s*\d+$/.test(normText)
    ) {
      const parentTc = pEl.parentElement?.localName === 'tc' ? pEl.parentElement : null;
      const parentTr = parentTc?.parentElement?.localName === 'tr' ? parentTc.parentElement : null;
      const rowCells = parentTr ? directChildren(parentTr, 'tc') : [];
      const hasPrimaryRowValues = (bp?.section7PrimaryRows ?? []).some((r) => nonEmpty(r.value));

      if (parentTc && parentTr && rowCells.length >= 2) {
        const tcIdx = rowCells.indexOf(parentTc);
        let valIdx = tcIdx + 1;
        if (valIdx < rowCells.length && getCellPlainText(rowCells[valIdx]).trim() === ':') {
          valIdx += 1;
        }
        if (valIdx < rowCells.length) {
          if (nonEmpty(bp?.section7PrimaryNote)) {
            setCellTextPreservingFormat(xmlDoc, rowCells[valIdx], bp!.section7PrimaryNote);
            touchedElements.add(rowCells[valIdx]);
          } else if (bp !== null && (hasPrimaryRowValues || nonEmpty(bp.section7PrimaryTotal))) {
            const cellTxt = getCellPlainText(rowCells[valIdx]).trim();
            if (/^(?:N\/A|Nil|Not\s+Applicable|None|\[.*\]|\.+)$/i.test(cellTxt)) {
              setCellTextPreservingFormat(xmlDoc, rowCells[valIdx], '');
              touchedElements.add(rowCells[valIdx]);
            }
          }
        }
      } else if (nonEmpty(bp?.section7PrimaryNote)) {
        setParagraphValueAfterColon(xmlDoc, pEl, bp!.section7PrimaryNote);
        touchedElements.add(pEl);
      } else if (bp !== null && (hasPrimaryRowValues || nonEmpty(bp.section7PrimaryTotal))) {
        const colonIdx = text.indexOf(':');
        const tail = colonIdx !== -1 ? text.slice(colonIdx + 1).trim() : '';
        if (tail && /^(?:N\/A|Nil|Not\s+Applicable|None|\[.*\]|\.+)$/i.test(tail)) {
          setParagraphValueAfterColon(xmlDoc, pEl, '');
          touchedElements.add(pEl);
        }
      }
      continue;
    }
    if (
      /^(?:(?:\(\s*(?:b|ii)\s*\)|(?:b|ii)[.)])\s*)?Collateral(?:\s+Security)?\s*:?/i.test(normText) &&
      !/\.{3,}\s*\d+$/.test(normText)
    ) {
      collateralHeadingPara = pEl;
      collateralInsertAfterAnchor = pEl;
      const cleanSchedules = (bp?.section7CollateralSchedules ?? [])
        .map((s) => s.trim())
        .filter(Boolean);
      const hasCollateralDetails =
        cleanSchedules.length > 0 ||
        (bp?.section7ValuationRows?.length ?? 0) > 0 ||
        Boolean(bp?.section7CoveragePct?.trim());

      const parentTc = pEl.parentElement?.localName === 'tc' ? pEl.parentElement : null;
      const parentTr = parentTc?.parentElement?.localName === 'tr' ? parentTc.parentElement : null;
      const rowCells = parentTr ? directChildren(parentTr, 'tc') : [];

      if (parentTc && parentTr && rowCells.length >= 2) {
        const tcIdx = rowCells.indexOf(parentTc);
        let valIdx = tcIdx + 1;
        if (valIdx < rowCells.length && getCellPlainText(rowCells[valIdx]).trim() === ':') {
          valIdx += 1;
        }
        if (valIdx < rowCells.length) {
          if (nonEmpty(bp?.section7CollateralNote)) {
            setCellTextPreservingFormat(xmlDoc, rowCells[valIdx], bp!.section7CollateralNote);
            touchedElements.add(rowCells[valIdx]);
          } else if (hasCollateralDetails) {
            const cellTxt = getCellPlainText(rowCells[valIdx]).trim();
            if (/^(?:N\/A|Nil|Not\s+Applicable|None|\[.*\]|\.+)$/i.test(cellTxt)) {
              setCellTextPreservingFormat(xmlDoc, rowCells[valIdx], '');
              touchedElements.add(rowCells[valIdx]);
            }
          }
        }
      } else {
        if (nonEmpty(bp?.section7CollateralNote)) {
          setParagraphValueAfterColon(xmlDoc, pEl, bp!.section7CollateralNote);
          touchedElements.add(pEl);
        } else if (hasCollateralDetails) {
          const colonIdx = text.indexOf(':');
          const tail = colonIdx !== -1 ? text.slice(colonIdx + 1).trim() : '';
          if (tail && /^(?:N\/A|Nil|Not\s+Applicable|None|\[.*\]|\.+)$/i.test(tail)) {
            setParagraphValueAfterColon(xmlDoc, pEl, '');
            touchedElements.add(pEl);
          }
        }
      }

      const subParas = collectContiguousSubParagraphs(pEl);
      const nonBoundary = subParas.filter(
        (sp) => !/^(?:\(\s*(?:c|iii)\s*\)|(?:c|iii)[.)])\s*Others/i.test(getParagraphPlainText(sp).trim())
      );
      if (cleanSchedules.length > 0) {
        const schedParagraphs = nonBoundary.filter((sp) => {
          const sTxt = getParagraphPlainText(sp).trim();
          return (
            sTxt !== '' &&
            /^(?:Schedule[-\s]*\d+|\d+[.)]\s+|\[?Full\s+Schedule\b|Land\s+measuring|Mortgaged\s+propert)/i.test(sTxt)
          );
        });
        const tblParent = parentTr?.parentElement?.localName === 'tbl' ? parentTr.parentElement : null;
        if (nonBoundary.length === 0 && tblParent && parentTr && rowCells.length === 1) {
          const tblRows = directChildren(tblParent, 'tr');
          const trIdx = tblRows.indexOf(parentTr);
          const nextCells = trIdx !== -1 && trIdx + 1 < tblRows.length ? directChildren(tblRows[trIdx + 1], 'tc') : [];
          if (
            nextCells.length === 1 &&
            !isSectionBoundaryText(getCellPlainText(nextCells[0]))
          ) {
            setCellTextPreservingFormat(xmlDoc, nextCells[0], cleanSchedules.join('\n'));
            touchedElements.add(nextCells[0]);
            const updatedCellPs = directChildren(nextCells[0], 'p');
            for (const up of updatedCellPs) touchedElements.add(up);
            collateralInsertAfterAnchor = tblParent;
            continue;
          }
        }
        const targets =
          schedParagraphs.length > 0
            ? schedParagraphs
            : nonBoundary.filter((sp) => getParagraphPlainText(sp).trim() !== '').length > 0
              ? nonBoundary.filter((sp) => getParagraphPlainText(sp).trim() !== '')
              : nonBoundary.slice(0, 1);
        const lastSchedEl = populateSubParagraphLines(xmlDoc, pEl, targets, cleanSchedules, '180');
        for (const t of targets) touchedElements.add(t);
        if (lastSchedEl) {
          touchedElements.add(lastSchedEl);
          collateralInsertAfterAnchor = lastSchedEl;
        }
      } else {
        // Remove stale template placeholder/sample schedules when no schedules exist
        for (const sp of nonBoundary) {
          const sTxt = getParagraphPlainText(sp).trim();
          if (/^(?:Schedule[-\s]*\d+|\[?Full\s+Schedule\s+with\s+owner)/i.test(sTxt)) {
            sp.parentNode?.removeChild(sp);
          }
        }
      }
      continue;
    }
    if (/^(?:\(\s*(?:c|iii)\s*\)|(?:c|iii)[.)])\s*Others\s*:?/i.test(normText) && !/\.{3,}\s*\d+$/.test(normText)) {
      if (!collateralOthersHeadingPara) {
        collateralOthersHeadingPara = pEl;
      }
      touchedElements.add(pEl);
      const customLines = (memo.sec7OthersNote || '')
        .replace(/\r\n/g, '\n')
        .split('\n')
        .map((l) => l.trim())
        .filter(
          (l) =>
            Boolean(l) &&
            !/^a\.\s*Usual\s+Charge\s+documents\.?$/i.test(l) &&
            !/^b\.\s*Acceptance\s+of\s+Branch\s+Sanction\s+by\s+the\s+Client\.?$/i.test(l)
        );
      const desiredOthersItems =
        bp?.section7OthersItems && bp.section7OthersItems.length > 0
          ? bp.section7OthersItems.map((l) => l.trim()).filter(Boolean)
          : [
              'a. Usual Charge documents.',
              'b. Acceptance of Branch Sanction by the Client.',
              ...customLines,
            ];

      const parentTc = pEl.parentElement?.localName === 'tc' ? pEl.parentElement : null;
      const parentTr = parentTc?.parentElement?.localName === 'tr' ? parentTc.parentElement : null;
      const rowCells = parentTr ? directChildren(parentTr, 'tc') : [];

      if (parentTc && parentTr && rowCells.length >= 2) {
        const tcIdx = rowCells.indexOf(parentTc);
        let valIdx = tcIdx + 1;
        if (valIdx < rowCells.length && getCellPlainText(rowCells[valIdx]).trim() === ':') {
          valIdx += 1;
        }
        if (valIdx < rowCells.length && !cellReplacedAnyToken(replacedTokensMap, rowCells[valIdx])) {
          setCellTextPreservingFormat(xmlDoc, rowCells[valIdx], desiredOthersItems.join('\n'));
          touchedElements.add(rowCells[valIdx]);
        }
      } else {
        const subParas = collectContiguousSubParagraphs(pEl);
        const hasStdA = subParas.some((sp) =>
          /^a\.\s*Usual\s+Charge\s+documents\.?$/i.test(getParagraphPlainText(sp).replace(/\s+/g, ' ').trim())
        );
        const hasStdB = subParas.some((sp) =>
          /^b\.\s*Acceptance\s+of\s+Branch\s+Sanction\s+by\s+the\s+Client\.?$/i.test(
            getParagraphPlainText(sp).replace(/\s+/g, ' ').trim()
          )
        );
        const standardPrefixUnchanged =
          hasStdA &&
          hasStdB &&
          desiredOthersItems.length >= 2 &&
          /^a\.\s*Usual\s+Charge\s+documents\.?$/i.test(desiredOthersItems[0]) &&
          /^b\.\s*Acceptance\s+of\s+Branch\s+Sanction\s+by\s+the\s+Client\.?$/i.test(desiredOthersItems[1]);

        if (standardPrefixUnchanged) {
          const lastStandardIdx = subParas.reduce((acc, p, idx) => {
            const t = getParagraphPlainText(p).replace(/\s+/g, ' ').trim();
            touchedElements.add(p);
            return /^(?:a\.\s*Usual\s+Charge|b\.\s*Acceptance\s+of\s+Branch)/i.test(t) ? idx : acc;
          }, -1);
          const extraLines = desiredOthersItems.slice(2);
          const targetSub = subParas.slice(lastStandardIdx + 1);
          if (extraLines.length > 0) {
            const anchor = lastStandardIdx >= 0 ? subParas[lastStandardIdx] : pEl;
            const lastAdded = populateSubParagraphLines(xmlDoc, anchor, targetSub, extraLines, '320');
            if (lastAdded) touchedElements.add(lastAdded);
          } else {
            for (const sp of targetSub) {
              const t = getParagraphPlainText(sp).trim();
              if (!t || /^\[.*\]$/.test(t)) {
                sp.parentNode?.removeChild(sp);
              }
            }
          }
        } else if (desiredOthersItems.length > 0) {
          const nonTokenSub = subParas.filter(
            (sp) =>
              !paraReplacedAnyOf(replacedTokensMap, sp, [
                '#sec7OthersNote#',
                '{{sec7OthersNote}}',
                '[sec7OthersNote]',
              ])
          );
          if (nonTokenSub.length === subParas.length) {
            const lastAdded = populateSubParagraphLines(xmlDoc, pEl, subParas, desiredOthersItems, '320');
            for (const sp of subParas) touchedElements.add(sp);
            if (lastAdded) touchedElements.add(lastAdded);
          }
        }
      }
      continue;
    }

    // 8. Source of Repayment:
    if (
      /^(?:8\.\s*)?Source\s+of\s+Repayment\s*:?/i.test(normText) &&
      nonEmpty(memo.sourceOfRepayment) &&
      !paraReplacedAnyOf(replacedTokensMap, pEl, [
        '#sourceOfRepayment#',
        '#sec8SourceOfRepayment#',
        '{{sourceOfRepayment}}',
        '[sourceOfRepayment]',
      ])
    ) {
      populateNarrativeHeading(xmlDoc, pEl, memo.sourceOfRepayment, false);
      continue;
    }

    // 12/13. Branch Visit Report:
    if (
      /^(?:(?:12|13)\s*[.)]\s*)?Branch\s+Visit\s+Report\s*:?/i.test(normText) &&
      nonEmpty(memo.branchVisitReport) &&
      !paraReplacedAnyOf(replacedTokensMap, pEl, [
        '#branchVisit#',
        '#branchVisitReport#',
        '{{branchVisit}}',
        '{{branchVisitReport}}',
        '[branchVisit]',
        '[branchVisitReport]',
      ])
    ) {
      populateNarrativeHeading(xmlDoc, pEl, memo.branchVisitReport, false);
      continue;
    }

    // 12/13. Recommendation of The Branch:
    if (/^(?:(?:12|13)\s*[.)]\s*)?Recommendation\s+of\s+(?:the\s+)?Branch\b/i.test(normText)) {
      // Update Proposal Ref & Date if present in heading line and not already tokenized
      let updated = text;
      if (
        nonEmpty(ph['#64#']) &&
        !paraReplacedAnyOf(replacedTokensMap, pEl, ['#64#', '#refNo#', '#referenceNo#'])
      ) {
        updated = updated.replace(/(Proposal\s*Ref\s*:\s*)(.+?)(\s+dated\b)/i, `$1${ph['#64#']}$3`);
      }
      if (
        nonEmpty(ph['#65#']) &&
        !paraReplacedAnyOf(replacedTokensMap, pEl, ['#65#', '#branchProposalDate#'])
      ) {
        updated = updated.replace(/(\bdated\s+)(.+)$/i, `$1${ph['#65#']}`);
      }
      if (updated !== text) {
        const colonIdx = updated.indexOf(':');
        if (colonIdx !== -1) {
          setParagraphValueAfterColon(xmlDoc, pEl, updated.slice(colonIdx + 1).trim());
        }
      }

      if (
        nonEmpty(memo.sec13BranchRecommendation) &&
        !paraReplacedAnyOf(replacedTokensMap, pEl, [
          '#branchRecommendation#',
          '#sec13BranchRecommendation#',
          '{{branchRecommendation}}',
          '{{sec13BranchRecommendation}}',
        ])
      ) {
        const recLines = memo.sec13BranchRecommendation
          .replace(/\r\n/g, '\n')
          .split('\n')
          .map((l) => l.trim())
          .filter(Boolean);
        const subParas = collectContiguousSubParagraphs(pEl);
        const hasTokenSub = subParas.some((sp) =>
          paraReplacedAnyOf(replacedTokensMap, sp, [
            '#branchRecommendation#',
            '#sec13BranchRecommendation#',
            '{{branchRecommendation}}',
            '{{sec13BranchRecommendation}}',
          ])
        );
        if (!hasTokenSub && recLines.length > 0) {
          // If heading has "The Branch Recommended the following...", keep heading intact and populate sub-paragraphs below
          if (/The\s+Branch\s+Recommended/i.test(normText) || subParas.length > 0) {
            populateSubParagraphLines(xmlDoc, pEl, subParas, recLines, '180');
          } else {
            populateNarrativeHeading(xmlDoc, pEl, recLines.join('\n'), false);
          }
        }
      }
      continue;
    }

    // 14. Recommendation of Internal Control & Compliance Division / ICCD:
    if (
      /^(?:14\.\s*)?Recommendation\s+of\s+(?:Internal\s+Control|IC\s*&?\s*CD|ICCD)\b/i.test(normText) &&
      nonEmpty(memo.sec14IccdRecommendation) &&
      !paraReplacedAnyOf(replacedTokensMap, pEl, [
        '#iccdRecommendation#',
        '#sec14IccdRecommendation#',
        '{{iccdRecommendation}}',
        '{{sec14IccdRecommendation}}',
      ])
    ) {
      populateNarrativeHeading(xmlDoc, pEl, memo.sec14IccdRecommendation, false);
      continue;
    }

    // Subject: ... waiver of Tk. ...
    if (
      /^Subject\s*:/i.test(normText) &&
      nonEmpty(ph['#4#']) &&
      !paraReplacedAnyOf(replacedTokensMap, pEl, ['#4#', '#waiverAmount#', '#waiver#'])
    ) {
      const m = text.match(/waiver\s+of\s+Tk\.?\s*([^\s,]+)/i);
      if (m) {
        const start = text.indexOf(m[1], text.toLowerCase().search(/waiver\s+of\s+tk/));
        if (start !== -1) {
          replaceSpanInParagraph(xmlDoc, pEl, start, start + m[1].length, ph['#4#']);
        }
      }
      continue;
    }

    // Justification of The Proposed Facility:
    if (/^(?:\d+\.\s*)?Justification\s+of\s+(?:the\s+)?Proposed\s+Facility\s*:?/i.test(normText) && nonEmpty(memo.justificationLines)) {
      const cleanLines = memo.justificationLines
        .replace(/\r\n/g, '\n')
        .split('\n')
        .map((l) => l.trim())
        .filter(Boolean);
      const justAlreadyTokenized = paraReplacedAnyOf(replacedTokensMap, pEl, [
        '#51#',
        '#justification#',
        '{{justification}}',
      ]);
      if (!justAlreadyTokenized && cleanLines.length > 0) {
        const subParas = collectContiguousSubParagraphs(pEl, true);
        const hasTokenSub = subParas.some((sp) =>
          paraReplacedAnyOf(replacedTokensMap, sp, ['#51#', '#justification#', '{{justification}}'])
        );
        if (!hasTokenSub) {
          const aBulletPara = subParas.find((sp) => /^a[\.\)]/i.test(getParagraphPlainText(sp).trim()));
          if (aBulletPara) {
            const aIdx = subParas.indexOf(aBulletPara);
            const aTxt = getParagraphPlainText(aBulletPara).trim();
            const prefix = aTxt.startsWith('a)') ? 'a) ' : 'a. ';
            if (aTxt.length > 2) {
              replaceSpanInParagraph(xmlDoc, aBulletPara, 2, aTxt.length, ` ${cleanLines.join('\n')}`);
            } else {
              setParagraphTextPreservingStyle(xmlDoc, aBulletPara, `${prefix}${cleanLines.join('\n')}`);
            }
            // Remove extra stale continuation lines between "a." and "b."
            for (let k = aIdx + 1; k < subParas.length; k++) {
              subParas[k].parentNode?.removeChild(subParas[k]);
            }
          } else {
            const colonIdx = text.indexOf(':');
            if (subParas.length === 0 && colonIdx !== -1 && text.slice(colonIdx + 1).trim().length > 0) {
              setParagraphValueAfterColon(xmlDoc, pEl, cleanLines.join('\n'));
            } else {
              const usesDirectNumbers = subParas.some((sp) =>
                /^\s*1[.)]\s*/.test(getParagraphPlainText(sp))
              );
              const formattedLines = usesDirectNumbers
                ? cleanLines
                : cleanLines.map((l, idx) => (idx === 0 && !/^a[.)]\s+/i.test(l) ? `a. ${l}` : l));
              populateSubParagraphLines(xmlDoc, pEl, subParas, formattedLines, '120');
            }
          }
        }
      }
      continue;
    }

    // 14 / 15. Observation and Recommendation of SAMD:
    if (
      /^(?:(?:14|15)\s*[.)]\s*)?(?:Observations?\s*(?:and|&|\/)\s*Recommendations?\s*of\s*SAMD|SAMD\s*Observations?(?:\s*(?:and|&|\/)\s*Recommendations?)?)\s*:?/i.test(
        normText
      ) &&
      nonEmpty(memo.samdObservation)
    ) {
      const obsLines = memo.samdObservation
        .replace(/\r\n/g, '\n')
        .split('\n')
        .map((l) => l.trim())
        .filter(Boolean);
      const subParas = collectContiguousSubParagraphs(pEl);
      const alreadyTokenized =
        paraReplacedAnyOf(replacedTokensMap, pEl, ['#samdObservation#', '#samd#', '{{samdObservation}}']) ||
        subParas.some((sp) =>
          paraReplacedAnyOf(replacedTokensMap, sp, ['#samdObservation#', '#samd#', '{{samdObservation}}'])
        );
      if (!alreadyTokenized && obsLines.length > 0) {
        const tcParent = pEl.parentElement?.localName === 'tc' ? pEl.parentElement : null;
        const trParent = tcParent?.parentElement?.localName === 'tr' ? tcParent.parentElement : null;
        const tblParent = trParent?.parentElement?.localName === 'tbl' ? trParent.parentElement : null;
        const rowCells = trParent ? directChildren(trParent, 'tc') : [];
        const isTwoRowBox =
          Boolean(tblParent && trParent && rowCells.length === 1) &&
          (() => {
            const tblRows = directChildren(tblParent!, 'tr');
            const trIdx = tblRows.indexOf(trParent!);
            if (trIdx === -1 || trIdx + 1 >= tblRows.length) return false;
            const nextCells = directChildren(tblRows[trIdx + 1], 'tc');
            return nextCells.length === 1 && getCellPlainText(nextCells[0]).trim() === '';
          })();
        if (rowCells.length >= 2 || isTwoRowBox) {
          populateNarrativeHeading(xmlDoc, pEl, obsLines.join('\n'), true);
        } else {
          // Clear any stale inline text after colon if SAMD points live in sub-paragraphs
          const colonIdx = text.indexOf(':');
          if (colonIdx !== -1 && text.slice(colonIdx + 1).trim().length > 0) {
            setParagraphValueAfterColon(xmlDoc, pEl, '');
          }
          populateSubParagraphLines(xmlDoc, pEl, subParas, obsLines, '180');
        }
      }
      continue;
    }
  }

  // 2. Process all tables in document (AutoFit Page 1 tables to window width; preserve Page 2+ layout)
  const firstPageTables = collectFirstPageTables(xmlDoc);
  const printableWidthTwips = getPrintableBodyWidthTwips(xmlDoc);
  const tables = Array.from(xmlDoc.getElementsByTagNameNS(W_NS, 'tbl'));
  for (const tbl of tables) {
    if (firstPageTables.has(tbl)) {
      ensureFirstPageTableAutoFit(tbl, xmlDoc, printableWidthTwips);
    } else {
      ensureTableFormattingPreserved(tbl, xmlDoc);
    }
    const trs = directChildren(tbl, 'tr');
    if (trs.length === 0) continue;

    const matrix = trs.map((tr) =>
      directChildren(tr, 'tc').map((tc) => ({
        tc,
        text: getCellPlainText(tc),
        hasTokens: cellReplacedAnyToken(replacedTokensMap, tc),
      }))
    );

    const tableText = matrix.flat().map((c) => c.text).join(' | ');

    // A. Metadata Table (Dated / Memo no / To / From + Stage Memo Numbers & Dates)
    if (
      (/\bDated\b/i.test(tableText) && /\bMemo\s*no\b/i.test(tableText)) ||
      /\b(?:IC|MEC|Board)\s+Memo\s+(?:Number|No|Date)\b/i.test(tableText) ||
      /\bSanction\s+(?:Ref|No|Date)\b/i.test(tableText)
    ) {
      const si = stageMemo?.stageInputs;
      for (const row of matrix) {
        const label = row[0]?.text.replace(/\s*:\s*$/, '').trim() ?? '';
        const valCell = row[row.length - 1];
        if (!valCell || valCell.hasTokens) continue;
        if (/^IC\s*Memo\s*(?:Number|No\.?)$/i.test(label) && nonEmpty(si?.icMemoNumber)) {
          setCellTextPreservingFormat(xmlDoc, valCell.tc, si!.icMemoNumber);
        } else if (/^IC\s*Memo\s*Date$/i.test(label) && nonEmpty(si?.icMemoDate)) {
          setCellTextPreservingFormat(xmlDoc, valCell.tc, si!.icMemoDate);
        } else if (/^MEC\s*Memo\s*(?:Number|No\.?)$/i.test(label) && nonEmpty(si?.mecMemoNumber)) {
          setCellTextPreservingFormat(xmlDoc, valCell.tc, si!.mecMemoNumber);
        } else if (/^MEC\s*Memo\s*Date$/i.test(label) && nonEmpty(si?.mecMemoDate)) {
          setCellTextPreservingFormat(xmlDoc, valCell.tc, si!.mecMemoDate);
        } else if (/^Board\s*Memo\s*(?:Number|No\.?)$/i.test(label) && nonEmpty(si?.boardMemoNumber)) {
          setCellTextPreservingFormat(xmlDoc, valCell.tc, si!.boardMemoNumber);
        } else if (/^Board\s*Memo\s*Date$/i.test(label) && nonEmpty(si?.boardMemoDate)) {
          setCellTextPreservingFormat(xmlDoc, valCell.tc, si!.boardMemoDate);
        } else if (/^Sanction\s*(?:Ref\.?\s*No\.?|Number)$/i.test(label) && nonEmpty(si?.sanctionRefNumber)) {
          setCellTextPreservingFormat(xmlDoc, valCell.tc, si!.sanctionRefNumber);
        } else if (/^Sanction\s*Date$/i.test(label) && nonEmpty(si?.sanctionDate)) {
          setCellTextPreservingFormat(xmlDoc, valCell.tc, si!.sanctionDate);
        } else if (/^Dated$/i.test(label) && nonEmpty(ph['#1#'])) {
          setCellTextPreservingFormat(xmlDoc, valCell.tc, ph['#1#']);
        }
      }
      continue;
    }

    // B. A/C & Branch + Subject Bar
    if (/\bA\/C\s*:/i.test(tableText) && /\bBranch\s*:/i.test(tableText)) {
      for (const row of matrix) {
        for (const c of row) {
          if (c.hasTokens) continue;
          if (/\bA\/C\s*:/i.test(c.text) && nonEmpty(ph['#2#'])) {
            const cis = nonEmpty(ph['#69#']) || '#69#';
            setCellTextPreservingFormat(xmlDoc, c.tc, `A/C: ${ph['#2#']} (CIS: ${cis})`);
          } else if (/\bBranch\s*:/i.test(c.text) && nonEmpty(ph['#3#'])) {
            setCellTextPreservingFormat(xmlDoc, c.tc, `Branch: ${ph['#3#']}`);
          } else if (/^Subject\s*:/i.test(c.text) && nonEmpty(ph['#4#'])) {
            const updated = c.text.replace(
              /(waiver of Tk\.?\s*)([^\s,]+)/i,
              `$1${ph['#4#']}`
            );
            if (updated !== c.text) {
              setCellTextPreservingFormat(xmlDoc, c.tc, updated);
            }
          }
        }
      }
      continue;
    }

    // C. Main Settlement Table (Particulars + Grand-Total + Principal)
    if (/\bPrincipal\b/i.test(tableText) && /\bGrand[-\s]*Total\b/i.test(tableText)) {
      for (let r = 0; r < matrix.length; r++) {
        const row = matrix[r];
        const joined = row.map((c) => c.text).join(' | ');

        // Header row "O/S as on ..."
        for (const c of row) {
          if (!c.hasTokens && /O\/S\s+as\s+on\b/i.test(c.text) && nonEmpty(ph['#68#'])) {
            const updated = c.text.replace(/(O\/S\s+as\s+on\s+).*/i, `$1${ph['#68#']}`);
            setCellTextPreservingFormat(xmlDoc, c.tc, updated);
          }
        }

        // First data row containing Principal (also contains Mode, Limit Original, RSD, Remarks via rowSpan)
        const princCellIdx = row.findIndex((c) => /^Principal$/i.test(c.text.trim()));
        if (princCellIdx !== -1) {
          if (princCellIdx >= 3) {
            if (!row[0].hasTokens && nonEmpty(ph['#5#'])) {
              setCellTextPreservingFormat(xmlDoc, row[0].tc, ph['#5#']);
            }
            if (!row[1].hasTokens && nonEmpty(ph['#6#'])) {
              setCellTextPreservingFormat(xmlDoc, row[1].tc, ph['#6#']);
            }
            if (!row[2].hasTokens && nonEmpty(bp?.limitRSD)) {
              setCellTextPreservingFormat(xmlDoc, row[2].tc, bp!.limitRSD);
            }
          }
          const osCell = row[princCellIdx + 1];
          if (osCell && !osCell.hasTokens && nonEmpty(ph['#7#'])) {
            setCellTextPreservingFormat(xmlDoc, osCell.tc, ph['#7#']);
          }
          const remarksCell = row[row.length - 1];
          if (
            remarksCell &&
            !remarksCell.hasTokens &&
            /Settlement\s*Deadline|Break\s*up|Security\s*Value/i.test(remarksCell.text)
          ) {
            const v = (code: string) => nonEmpty(ph[code]) || code;
            const remarks = `1)Settlement Deadline:\n${v('#28#')}\n\n2) Break up\nPrincipal: ${v('#7#')}\nCharges: ${v('#8#')}\nCOF: ${v('#31#')}\nTotal: ${v('#32#')}\n\n3) Security Value:\nMV: ${v('#33#')}\nFSV: ${v('#34#')}`;
            setCellTextPreservingFormat(xmlDoc, remarksCell.tc, remarks);
          }
          continue;
        }

        if (/^Charges\b/i.test(row[0]?.text.trim() ?? '') && !row[1]?.hasTokens && nonEmpty(ph['#8#'])) {
          setCellTextPreservingFormat(xmlDoc, row[1].tc, ph['#8#']);
          continue;
        }
        if (/^Charged Profit$/i.test(row[0]?.text.trim() ?? '') && !row[1]?.hasTokens && nonEmpty(ph['#10#'])) {
          setCellTextPreservingFormat(xmlDoc, row[1].tc, ph['#10#']);
          continue;
        }
        if (/^Compensation$/i.test(row[0]?.text.trim() ?? '') && !row[1]?.hasTokens && nonEmpty(ph['#11#'])) {
          setCellTextPreservingFormat(xmlDoc, row[1].tc, ph['#11#']);
          continue;
        }
        if (/^Uncharged Compensation$/i.test(row[0]?.text.trim() ?? '') && !row[1]?.hasTokens && nonEmpty(ph['#12#'])) {
          setCellTextPreservingFormat(xmlDoc, row[1].tc, ph['#12#']);
          continue;
        }
        if (/Grand[-\s]*Total/i.test(joined)) {
          if (row[1] && !row[1].hasTokens && nonEmpty(ph['#25#'])) {
            setCellTextPreservingFormat(xmlDoc, row[1].tc, ph['#25#']);
          }
          if (row[2] && !row[2].hasTokens && nonEmpty(ph['#4#'])) {
            setCellTextPreservingFormat(xmlDoc, row[2].tc, ph['#4#']);
          }
          if (row[3] && !row[3].hasTokens && nonEmpty(ph['#27#'])) {
            setCellTextPreservingFormat(xmlDoc, row[3].tc, ph['#27#']);
          }
        }
      }
      continue;
    }

    // D. Down Payment Note Bar
    if (/Note:\s*Information Regarding Down payment/i.test(tableText) && matrix[0]?.[0]) {
      const c = matrix[0][0];
      if (!c.hasTokens && (nonEmpty(ph['#35#']) || nonEmpty(ph['#36#']) || nonEmpty(ph['#68#']))) {
        const dp = nonEmpty(ph['#35#']) || '#35#';
        const ac = nonEmpty(ph['#36#']) || '#36#';
        const dt = nonEmpty(ph['#68#']) || '#68#';
        setCellTextPreservingFormat(
          xmlDoc,
          c.tc,
          `Note: Information Regarding Down payment (deposited Tk.${dp} Million in A/C: ${ac} on ${dt}.)`
        );
      }
      continue;
    }

    // E. Key Points Table (Preserve 3rd-column data of rows a., b., c. strictly from uploaded default format)
    if (isKeyPointsParticularsTable(tableText)) {
      for (const row of matrix) {
        for (let ci = 0; ci < row.length - 1; ci++) {
          const label = row[ci].text.replace(/\s*:\s*$/, '').replace(/\s+/g, ' ').trim();
          const next = row[ci + 1];
          if (!next || next.hasTokens) continue;
          if (/^(Client|Branch)$/i.test(label) && nonEmpty(ph['#45#'])) {
            setCellTextPreservingFormat(xmlDoc, next.tc, `: ${ph['#45#']}`);
          } else if (/^SAMD,\s*HO$/i.test(label) && nonEmpty(ph['#47#'])) {
            setCellTextPreservingFormat(xmlDoc, next.tc, `: ${ph['#47#']}`);
          }
        }
      }
      continue;
    }

    // F. Section 1 Nature of Business single-cell box
    if (/^(?:1\.\s*)?Nature of Business\s*:/i.test(tableText) && matrix.length === 1 && matrix[0]?.[0] && !matrix[0][0].hasTokens) {
      if (nonEmpty(ph['#54#'])) {
        setCellTextPreservingFormat(xmlDoc, matrix[0][0].tc, `1. Nature of Business: ${ph['#54#']}`);
      }
      continue;
    }

    // G. Section 2 Liability Position Table
    if (/Name of the Concern/i.test(tableText) && /Mode of Investment/i.test(tableText)) {
      for (const row of matrix) {
        const isFundedRow =
          row.length >= 8 &&
          /\bFunded\b/i.test(row[1]?.text ?? '') &&
          !/Non[-\s]*Funded/i.test(row[1]?.text ?? '');
        const nonFundedIdx = row.findIndex((c, idx) => idx <= 1 && /^Non[-\s]*Funded$/i.test(c.text.trim()));
        const isTotalRow = /^Total$/i.test(row[0]?.text.trim() ?? '') && row.length >= 7;

        if (isFundedRow) {
          if (!row[0].hasTokens && nonEmpty(ph['#2#'])) setCellTextPreservingFormat(xmlDoc, row[0].tc, ph['#2#']);
          if (!row[1].hasTokens && nonEmpty(ph['#55#'])) setCellTextPreservingFormat(xmlDoc, row[1].tc, `${ph['#55#']}\nFunded`);
          if (!row[2].hasTokens && ph['#56#'] !== undefined && (nonEmpty(ph['#56#']) || bp !== null)) {
            setCellTextPreservingFormat(xmlDoc, row[2].tc, ph['#56#'] || '');
          }
          if (!row[3].hasTokens && nonEmpty(ph['#25#'])) setCellTextPreservingFormat(xmlDoc, row[3].tc, ph['#25#']);
          if (!row[4].hasTokens && ph['#58#'] !== undefined && (nonEmpty(ph['#58#']) || bp !== null)) {
            setCellTextPreservingFormat(xmlDoc, row[4].tc, ph['#58#'] || '');
          }
          if (!row[5].hasTokens && nonEmpty(ph['#59#'])) setCellTextPreservingFormat(xmlDoc, row[5].tc, ph['#59#']);
          if (!row[6].hasTokens && nonEmpty(ph['#60#'])) setCellTextPreservingFormat(xmlDoc, row[6].tc, ph['#60#']);
          if (!row[7].hasTokens && bp !== null) {
            setCellTextPreservingFormat(xmlDoc, row[7].tc, bp.sec2Remarks || '');
          }
        } else if (nonFundedIdx !== -1 && row.length >= 7) {
          const remarksCell = row[row.length - 1];
          if (!remarksCell.hasTokens && memo.sec2NonFundedNote !== undefined && (nonEmpty(memo.sec2NonFundedNote) || bp !== null)) {
            setCellTextPreservingFormat(xmlDoc, remarksCell.tc, memo.sec2NonFundedNote || '');
          }
        } else if (isTotalRow) {
          if (!row[1].hasTokens && nonEmpty(ph['#56#'])) setCellTextPreservingFormat(xmlDoc, row[1].tc, ph['#56#']);
          if (!row[2].hasTokens && nonEmpty(ph['#25#'])) setCellTextPreservingFormat(xmlDoc, row[2].tc, ph['#25#']);
          if (!row[3].hasTokens && nonEmpty(ph['#58#'])) setCellTextPreservingFormat(xmlDoc, row[3].tc, ph['#58#']);
          if (!row[4].hasTokens && nonEmpty(ph['#59#'])) setCellTextPreservingFormat(xmlDoc, row[4].tc, ph['#59#']);
          if (!row[5].hasTokens && nonEmpty(ph['#60#'])) setCellTextPreservingFormat(xmlDoc, row[5].tc, ph['#60#']);
        }
      }
      continue;
    }

    // G2. Section 3 Table (Liability with Other Units / Banks/NBFIs)
    if (/Name of the Banks\/NBFIs/i.test(tableText) && /CL Status/i.test(tableText)) {
      if (bp !== null && matrix.length > 1) {
        const subTotalIdx = matrix.findIndex((r, idx) => idx > 0 && /sub[-\s]*total|grand\s*total/i.test(r[0]?.text ?? ''));
        const dataEndIdx = subTotalIdx !== -1 ? subTotalIdx : matrix.length;
        const dataRows = (bp.section3Rows || [])
          .filter((r) => !/sub[-\s]*total|grand\s*total/i.test(r.sl) && !/sub[-\s]*total|grand\s*total/i.test(r.nameOfConcern))
          .map((r) => [
            r.sl,
            r.nameOfConcern,
            r.bankOrNbfi,
            r.natureOfFacility,
            r.limit,
            r.outstanding,
            r.overdueEol,
            r.expiryDate,
            r.clStatus,
          ]);
        if (dataRows.length > 0 || bp.section3Rows.length === 0) {
          populateTableDataRowsPreservingFormat(xmlDoc, tbl, 1, dataEndIdx, dataRows, true, true);
        }
      }
      continue;
    }

    // G3. Section 4 Table (CIB Status)
    if (/(?:With respective unit|With Union Bank Unit)/i.test(tableText) && /With Other Bank/i.test(tableText)) {
      if (bp?.section4Rows && bp.section4Rows.length > 0) {
        for (const row of matrix) {
          if (row.length < 6) continue;
          const st = row[0].text.trim().toLowerCase();
          const match = bp.section4Rows.find((r) => r.status.trim().toLowerCase() === st);
          if (match) {
            if (!row[1].hasTokens) setCellTextPreservingFormat(xmlDoc, row[1].tc, match.unitBorrower);
            if (!row[2].hasTokens) setCellTextPreservingFormat(xmlDoc, row[2].tc, match.unitGuarantor);
            if (!row[3].hasTokens) setCellTextPreservingFormat(xmlDoc, row[3].tc, match.otherBorrower);
            if (!row[4].hasTokens) setCellTextPreservingFormat(xmlDoc, row[4].tc, match.otherGuarantor);
            if (!row[5].hasTokens) setCellTextPreservingFormat(xmlDoc, row[5].tc, match.remarks);
          }
        }
      }
      continue;
    }

    // G4. Section 5 Table (Legal Action Status)
    if (/Type of Case/i.test(tableText) && /Case No\./i.test(tableText)) {
      if (bp !== null && matrix.length > 1) {
        const rowsData = (bp.section5Rows || []).map((r) => [
          r.sl,
          r.typeOfCase,
          r.caseNo,
          r.filingDate,
          r.amount,
          r.previousDate,
          r.nextDate,
          r.presentStatus,
        ]);
        populateTableDataRowsPreservingFormat(xmlDoc, tbl, 1, matrix.length, rowsData, true, true);
      }
      continue;
    }

    // G5. Section 6 Table (Audit, Compliance — reproduce exact input row count & columns while preserving template formatting)
    if (/Name of the Authority/i.test(tableText) && /Objection Status/i.test(tableText)) {
      if (bp?.section6Rows && bp.section6Rows.length > 0 && matrix.length > 1) {
        const hdrRowIdx = matrix.findIndex(
          (r) => /Authority/i.test(r.map((c) => c.text).join(' ')) && /Objection/i.test(r.map((c) => c.text).join(' '))
        );
        const dataStart = hdrRowIdx >= 0 ? hdrRowIdx + 1 : 1;
        const allTrs = directChildren(tbl, 'tr');
        const existingDataTrs = allTrs.slice(dataStart);
        if (existingDataTrs.length > 0) {
          const prototypeTr = existingDataTrs[0];
          const hdrCells = hdrRowIdx >= 0 ? matrix[hdrRowIdx] : matrix[0];
          const findTplCol = (re: RegExp, fallback: number): number => {
            const idx = hdrCells.findIndex((c) => re.test(c.text));
            return idx !== -1 ? idx : fallback;
          };
          const slCol = findTplCol(/^\s*s\.?\s*l\.?\s*$/i, 0);
          const authCol = findTplCol(/Authority/i, 1);
          const inspCol = findTplCol(/Inspection|Report\s*Date/i, 2);
          const objStatCol = findTplCol(/Objection\s*Status/i, 3);
          const objsCol = findTplCol(/Objections?\s*\(/i, 4);
          const replyCol = findTplCol(/Branch\s*Reply|Current\s*Position/i, 5);

          let insertAnchor: Element = existingDataTrs[existingDataTrs.length - 1];
          for (let i = 0; i < bp.section6Rows.length; i++) {
            const srcRow = bp.section6Rows[i];
            let targetTr: Element;
            if (i < existingDataTrs.length) {
              targetTr = existingDataTrs[i];
            } else {
              targetTr = prototypeTr.cloneNode(true) as Element;
              tbl.insertBefore(targetTr, insertAnchor.nextSibling);
              insertAnchor = targetTr;
            }
            const tcs = directChildren(targetTr, 'tc');
            const writeIfNoTokens = (colIdx: number, val: string) => {
              if (colIdx < 0 || colIdx >= tcs.length) return;
              const tc = tcs[colIdx];
              if (!cellReplacedAnyToken(replacedTokensMap, tc)) {
                setCellTextPreservingFormat(xmlDoc, tc, val);
              }
            };
            writeIfNoTokens(slCol, srcRow.sl);
            writeIfNoTokens(authCol, srcRow.authority);
            writeIfNoTokens(inspCol, srcRow.lastInspectionDate);
            writeIfNoTokens(objStatCol, srcRow.objectionStatus);
            writeIfNoTokens(objsCol, srcRow.objections);
            writeIfNoTokens(replyCol, srcRow.branchReply);
          }

          // Do not keep extra blank or stale rows beyond the input document's rows
          for (let i = bp.section6Rows.length; i < existingDataTrs.length; i++) {
            tbl.removeChild(existingDataTrs[i]);
          }
        }
      }
      continue;
    }

    // G6. Section 7 Primary Security Table
    if (/Total value of primary security/i.test(tableText) || (/Hypothecation/i.test(tableText) && /Particulars/i.test(tableText))) {
      const hdrRow = matrix[0] ?? [];
      const findPrimCol = (re: RegExp, fallback: number): number => {
        const idx = hdrRow.findIndex((c) => re.test(c.text));
        return idx !== -1 ? idx : fallback;
      };
      const particularsCol = findPrimCol(/Particulars/i, hdrRow.length >= 3 ? 1 : 0);
      const valueCol = findPrimCol(/\bValue\b/i, Math.max(0, hdrRow.length - 1));
      const totalIdx = matrix.findIndex((r) =>
        r.some((c) => /Total\s+value\s+of\s+primary\s+security/i.test(c.text))
      );
      const dataEnd = totalIdx !== -1 ? totalIdx : matrix.length;
      const allPrimTrs = directChildren(tbl, 'tr');
      const existingDataTrs = allPrimTrs.slice(1, dataEnd);

      if (bp?.section7PrimaryRows && bp.section7PrimaryRows.length > 0 && existingDataTrs.length > 0) {
        const prototypeTr = existingDataTrs[0];
        let insertAnchor: Element = existingDataTrs[existingDataTrs.length - 1];
        for (let i = 0; i < bp.section7PrimaryRows.length; i++) {
          const rowVals = bp.section7PrimaryRows[i];
          let targetTr: Element;
          if (i < existingDataTrs.length) {
            targetTr = existingDataTrs[i];
          } else {
            targetTr = prototypeTr.cloneNode(true) as Element;
            tbl.insertBefore(targetTr, insertAnchor.nextSibling);
            insertAnchor = targetTr;
          }
          const tcs = directChildren(targetTr, 'tc');
          const pCellIdx = Math.min(particularsCol, tcs.length - 1);
          const vCellIdx = Math.min(valueCol, tcs.length - 1);
          if (tcs[pCellIdx] && !cellReplacedAnyToken(replacedTokensMap, tcs[pCellIdx])) {
            setCellTextPreservingFormat(xmlDoc, tcs[pCellIdx], rowVals.particulars ?? '');
            touchedElements.add(tcs[pCellIdx]);
          }
          if (tcs[vCellIdx] && vCellIdx !== pCellIdx && !cellReplacedAnyToken(replacedTokensMap, tcs[vCellIdx])) {
            setCellTextPreservingFormat(xmlDoc, tcs[vCellIdx], rowVals.value ?? '');
            touchedElements.add(tcs[vCellIdx]);
          }
        }
        // Remove extra placeholder data rows beyond preview row count
        for (let i = bp.section7PrimaryRows.length; i < existingDataTrs.length; i++) {
          tbl.removeChild(existingDataTrs[i]);
        }
      }

      if (totalIdx !== -1 && bp !== null) {
        const refreshedTrs = directChildren(tbl, 'tr');
        const refreshedTotalTr = refreshedTrs.find((tr) =>
          directChildren(tr, 'tc').some((tc) =>
            /Total\s+value\s+of\s+primary\s+security/i.test(getCellPlainText(tc))
          )
        );
        if (refreshedTotalTr) {
          const totalTcs = directChildren(refreshedTotalTr, 'tc');
          const totalLabelTc = totalTcs[0];
          if (totalLabelTc) touchedElements.add(totalLabelTc);
          const totalValTc = totalTcs.length >= 2 ? totalTcs[totalTcs.length - 1] : null;
          if (totalValTc && !cellReplacedAnyToken(replacedTokensMap, totalValTc)) {
            setCellTextPreservingFormat(xmlDoc, totalValTc, bp.section7PrimaryTotal || '');
            touchedElements.add(totalValTc);
          }
        }
      }
      continue;
    }

    // G7. Section 7 Collateral Valuation Table
    if (
      /Value\s+of\s+the\s+mortgaged\s+properties/i.test(tableText) ||
      /Lowest\s+Security\s+value\s+Coverage/i.test(tableText) ||
      (/Schedule/i.test(tableText) && /\bMV\b/.test(tableText) && /\bFSV\b/.test(tableText))
    ) {
      populatedCollateralValuationTable = true;
      const mvFsvRowIdx = matrix.findIndex(
        (r) =>
          r.some((c) => /^MV$/i.test(c.text.trim())) &&
          r.some((c) => /^FSV$/i.test(c.text.trim()))
      );
      const hdrEndIdx = mvFsvRowIdx !== -1 ? mvFsvRowIdx + 1 : Math.min(4, matrix.length);
      applyValuationHeaderDatesToTable(xmlDoc, trs, hdrEndIdx, bp, touchedElements);

      const covRowIdx = matrix.findIndex(
        (r, idx) =>
          idx >= hdrEndIdx &&
          r.some((c) => /Lowest\s+Security\s+value\s+Coverage|Coverage\s*\(%\)/i.test(c.text))
      );
      const dataEnd = covRowIdx !== -1 ? covRowIdx : matrix.length;
      const valRows = bp?.section7ValuationRows ?? [];

      if (dataEnd > hdrEndIdx) {
        const allValTrs = directChildren(tbl, 'tr');
        const existingDataTrs = allValTrs.slice(hdrEndIdx, dataEnd);
        const isGrandTr = (tr: Element) => {
          const tcs = directChildren(tr, 'tc');
          return tcs[0] ? /Grand/i.test(getCellPlainText(tcs[0]).trim()) : false;
        };
        const grandTotalTplTr = existingDataTrs.find(isGrandTr) ?? null;
        const scheduleTplTr = existingDataTrs.find((tr) => !isGrandTr(tr)) ?? existingDataTrs[0];

        if (valRows.length === 0) {
          for (let i = 0; i < existingDataTrs.length; i++) {
            const tcs = directChildren(existingDataTrs[i], 'tc');
            if (i === 0) {
              for (const tc of tcs) {
                setCellTextPreservingFormat(xmlDoc, tc, '');
                touchedElements.add(tc);
              }
            } else {
              tbl.removeChild(existingDataTrs[i]);
            }
          }
        } else {
          let insertAnchor: Element = existingDataTrs[existingDataTrs.length - 1];
          for (let i = 0; i < valRows.length; i++) {
            const v = valRows[i];
            const isGrand = /Grand/i.test(v.schedule) && !/Lowest\s+Security\s+value\s+Coverage/i.test(v.schedule);
            const vals = [
              v.schedule,
              v.origBranchMv,
              v.origBranchFsv,
              v.origSurvMv,
              v.origSurvFsv,
              v.presBranchMv,
              v.presBranchFsv,
              v.presSurvMv,
              v.presSurvFsv,
              v.presAvMv,
              v.presAvFsv,
            ];
            let targetTr: Element;
            if (i < existingDataTrs.length) {
              targetTr = existingDataTrs[i];
            } else {
              const proto = isGrand && grandTotalTplTr ? grandTotalTplTr : scheduleTplTr;
              targetTr = proto.cloneNode(true) as Element;
              tbl.insertBefore(targetTr, insertAnchor.nextSibling);
              insertAnchor = targetTr;
            }
            const tcs = directChildren(targetTr, 'tc');
            for (let c = 0; c < Math.min(tcs.length, vals.length); c++) {
              setCellTextPreservingFormat(xmlDoc, tcs[c], vals[c] ?? '');
              touchedElements.add(tcs[c]);
            }
            setRowCellsBoldState(xmlDoc, targetTr, isGrand);
          }
          for (let i = valRows.length; i < existingDataTrs.length; i++) {
            tbl.removeChild(existingDataTrs[i]);
          }
        }
      }

      const refreshedTrsAfter = directChildren(tbl, 'tr');
      const covTr = refreshedTrsAfter.find((tr, idx) => {
        if (idx < hdrEndIdx) return false;
        const firstTc = directChildren(tr, 'tc')[0];
        const txt = firstTc ? getCellPlainText(firstTc) : '';
        return /Lowest\s+Security\s+value\s+Coverage|Coverage\s*\(%\)/i.test(txt);
      });
      if (covTr) {
        const firstTc = directChildren(covTr, 'tc')[0];
        if (firstTc && !cellReplacedAnyToken(replacedTokensMap, firstTc)) {
          const covDisplay = bp?.section7CoveragePct?.trim() || '……………..%';
          setCellTextPreservingFormat(
            xmlDoc,
            firstTc,
            `Outstanding to Lowest Security value Coverage (%): ${covDisplay}`
          );
          touchedElements.add(firstTc);
        }
      }
      continue;
    }

    // G8. Section 9 Sequence of HO Sanctions Table
    if (/HO Sanction Reference No\./i.test(tableText)) {
      if (bp !== null && matrix.length > 1) {
        populateTableDataRowsPreservingFormat(
          xmlDoc,
          tbl,
          1,
          matrix.length,
          (bp.section9Rows || []).map((r) => [r.sl, r.referenceNo, r.date, r.limit, r.remarks]),
          true,
          true
        );
      }
      continue;
    }

    // G9. Section 10 Proprietor / Partner / Directors Table
    if (/(?:Name of the Directors|Name of the Proprietor)/i.test(tableText) && /Share\s*\(%\)/i.test(tableText)) {
      if (bp !== null && matrix.length > 1) {
        const hasNetWorthCol = /Net\s*worth/i.test(tableText);
        populateTableDataRowsPreservingFormat(
          xmlDoc,
          tbl,
          1,
          matrix.length,
          (bp.section10Directors || []).map((d) =>
            hasNetWorthCol
              ? [d.name, d.age, d.education, d.designation, d.sharePct, d.experience, d.netWorth]
              : [d.name, d.age, d.education, d.designation, d.sharePct, d.experience]
          ),
          true,
          true
        );
      }
      continue;
    }

    // G10. Section 10 Bank / FI / Insurance Directors Table
    if (/Name of the bank\/NBFIs/i.test(tableText) && /Number of Shares/i.test(tableText)) {
      if (bp !== null && matrix.length > 1) {
        populateTableDataRowsPreservingFormat(
          xmlDoc,
          tbl,
          1,
          matrix.length,
          (bp.section10BankDirectors || []).map((d) => [
            d.name,
            d.bankNbfi,
            d.designation,
            d.sharePct,
            d.numShares,
          ]),
          true,
          true
        );
      }
      continue;
    }

    // G11. Section 11 Financials Table
    if (/Gross Sales/i.test(tableText) && /Total Asset/i.test(tableText) && /Net Worth/i.test(tableText)) {
      if (bp !== null && matrix.length > 1) {
        const finData =
          bp.section11Rows && bp.section11Rows.length > 0
            ? bp.section11Rows.map((r) => [
                r.year,
                r.grossSales,
                r.grossProfit,
                r.netProfit,
                r.totalAsset,
                r.totalLiabilities,
                r.netWorth,
              ])
            : bp.section11FinancialsNote
              ? [['', bp.section11FinancialsNote, '', '', '', '', '']]
              : [];
        populateTableDataRowsPreservingFormat(xmlDoc, tbl, 1, matrix.length, finData, true, true);
      }
      continue;
    }

    // H. Section 16 Particulars of the facility Table
    if (/Settlement\/Exit amount/i.test(tableText) && /Down Payment/i.test(tableText)) {
      for (const row of matrix) {
        if (row.length < 2) continue;
        const label = row[row.length - 2].text.replace(/\s*:\s*$/, '').trim();
        const val = row[row.length - 1];
        if (val.hasTokens) continue;
        const dt = nonEmpty(ph['#68#']) || '#68#';
        if (/^Outstanding$/i.test(label) && nonEmpty(ph['#25#'])) {
          setCellTextPreservingFormat(xmlDoc, val.tc, `Tk. ${ph['#25#']} million as on ${dt}.`);
        } else if (/^Down Payment$/i.test(label) && nonEmpty(ph['#35#'])) {
          const ac = nonEmpty(ph['#36#']) || '#36#';
          setCellTextPreservingFormat(xmlDoc, val.tc, `Down-payment of Tk. ${ph['#35#']} Million is kept in A/C ${ac}`);
        } else if (/^Waiver$/i.test(label) && nonEmpty(ph['#4#'])) {
          setCellTextPreservingFormat(xmlDoc, val.tc, `Tk. ${ph['#4#']} million as on ${dt}`);
        } else if (/Settlement\s*\/\s*Exit amount/i.test(label) && nonEmpty(ph['#27#'])) {
          setCellTextPreservingFormat(xmlDoc, val.tc, `Tk. ${ph['#27#']} Million as on ${dt}`);
        } else if (/^Settlement period$/i.test(label) && nonEmpty(ph['#28#'])) {
          setCellTextPreservingFormat(xmlDoc, val.tc, ph['#28#']);
        }
      }
      continue;
    }

    // I. Generic Key-Value rows (2-column [Label, Value] or 3/4-column [SL, Label, (:), Value])
    for (const row of matrix) {
      if (row.length < 2 || row.length > 4) continue;
      const valCell = row[row.length - 1];
      if (!valCell || valCell.hasTokens) continue;

      // Determine label cell (skip ":" separator cell)
      let labelCell = row[row.length - 2];
      if (labelCell.text.trim() === ':' && row.length >= 3) {
        labelCell = row[row.length - 3];
      }
      const rawLabel = labelCell.text.trim();
      if (!rawLabel) continue;
      // Normalize optional leading serial ("a. ", "1. ") and trailing ":" + collapse whitespace
      const label = rawLabel
        .replace(/^(?:[a-z]\.|\d+\.)\s+/i, '')
        .replace(/\s*:\s*$/, '')
        .replace(/\s+/g, ' ')
        .trim();
      if (!label) continue;

      const sp = bp?.section10Particulars;
      const trySet = (val: string | null) => {
        if (val !== null) setCellTextPreservingFormat(xmlDoc, valCell.tc, val);
      };

      if (/^Name of the Client$/i.test(label)) trySet(nonEmpty(sp?.nameOfClient) || clientName);
      else if (/^Unique Customer ID$/i.test(label)) trySet(nonEmpty(sp?.uniqueCustomerId) || nonEmpty(ph['#69#']));
      else if (/^AWCD\/MSD Account/i.test(label)) trySet(nonEmpty(sp?.awcdMsdAccount));
      else if (/^Business Type\/Nature$/i.test(label)) trySet(nonEmpty(sp?.businessTypeNature) || nonEmpty(ph['#54#']));
      else if (/^Business Management Type$/i.test(label)) trySet(nonEmpty(sp?.businessManagementType));
      else if (/^Client Type$/i.test(label)) trySet(nonEmpty(sp?.clientType));
      else if (/^Key Person/i.test(label)) trySet(nonEmpty(sp?.keyPersonPhone));
      else if (/^Address$/i.test(label)) trySet(nonEmpty(sp?.address));
      else if (/^Office\/Business Address$/i.test(label)) trySet(nonEmpty(sp?.officeBusinessAddress));
      else if (/^Factory Address$/i.test(label)) trySet(nonEmpty(sp?.factoryAddress));
      else if (/^Purpose of Investment$/i.test(label)) trySet(nonEmpty(sp?.purposeOfInvestment));
      else if (/^Limit of Investment$/i.test(label)) trySet(nonEmpty(sp?.limitOfInvestment) || nonEmpty(ph['#6#']));
      else if (/^Mode of Investment$/i.test(label)) trySet(nonEmpty(sp?.modeOfInvestment) || nonEmpty(ph['#5#']));
      else if (/^Last Visit Date$/i.test(label)) trySet(nonEmpty(sp?.lastVisitDate));
      else if (/^Stock Position$/i.test(label)) trySet(nonEmpty(sp?.stockPosition));
      else if (/^Fixed Asset$/i.test(label)) trySet(nonEmpty(sp?.fixedAsset));
      else if (/^Business Net Worth$/i.test(label)) trySet(nonEmpty(sp?.businessNetWorth));
      else if (/^Insurance Coverage$/i.test(label)) trySet(nonEmpty(sp?.insuranceCoverage));
      else if (/^Trade License/i.test(label)) trySet(nonEmpty(sp?.tradeLicenseValidity));
      else if (/^Other Regulatory Documents$/i.test(label)) trySet(nonEmpty(sp?.otherRegulatoryDocuments));
      else if (/^Date of Original Investment$/i.test(label)) trySet(nonEmpty(sp?.dateOfOriginalInvestment));
      else if (/Disbursement Manager$/i.test(label)) trySet(nonEmpty(sp?.firstDisbursementManager));
      else if (/First Date of Classification/i.test(label)) trySet(nonEmpty(sp?.firstDateOfClassification));
      else if (/^(?:A\/C\s*Name|Account\s*Name|Name\s+of\s+(?:the\s+)?Concern)$/i.test(label)) trySet(nonEmpty(ph['#2#']));
      else if (/^(Account\s*No\.?|A\/C\s*No\.?)$/i.test(label)) trySet(nonEmpty(ph['#36#']) || nonEmpty(ph['#2#']));
      else if (/^(Branch|Branch\s*Name)$/i.test(label)) trySet(nonEmpty(ph['#3#']));
      else if (/^(Proposal\s*Date|Sanction\s*Date|Memo\s*Date|Dated)$/i.test(label)) trySet(nonEmpty(ph['#1#']));
      else if (/^(Proposed\s*Waiver|Waiver\s*Amount)$/i.test(label)) trySet(nonEmpty(ph['#4#']));
      else if (/^(Settlement\s*Amount|Exit\s*Amount)$/i.test(label)) trySet(nonEmpty(ph['#27#']));
      else if (/^(Settlement\s*Period|Settlement\s*Deadline)$/i.test(label)) trySet(nonEmpty(ph['#28#']));
      else if (/^(?:8\s*[.)]\s*)?Source\s+of\s+Repayment$/i.test(label)) trySet(nonEmpty(memo.sourceOfRepayment));
      else if (/^(?:(?:12|13)\s*[.)]\s*)?Branch\s+Visit\s+Report$/i.test(label)) trySet(nonEmpty(memo.branchVisitReport));
      else if (/^(?:(?:12|13)\s*[.)]\s*)?Recommendation\s+of\s+(?:the\s+)?Branch$/i.test(label)) trySet(nonEmpty(memo.sec13BranchRecommendation));
      else if (/^(?:14\s*[.)]\s*)?Recommendation\s+of\s+(?:Internal\s+Control|IC\s*&?\s*CD|ICCD)/i.test(label)) {
        trySet(nonEmpty(memo.sec14IccdRecommendation));
      } else if (/^(?:(?:14|15)\s*[.)]\s*)?(?:Observations?\s*(?:and|&|\/)\s*Recommendations?\s*of\s*SAMD|SAMD\s*Observations?(?:\s*(?:and|&|\/)\s*Recommendations?)?)$/i.test(label)) {
        trySet(nonEmpty(memo.samdObservation));
      } else if (/^Justification\s+of\s+(?:the\s+)?Proposed\s+Facility$/i.test(label)) trySet(nonEmpty(memo.justificationLines));
      else if (stageMemo) {
        const si = stageMemo.stageInputs;
        const ss = stageMemo.stageSections;
        if (/^(?:Chronologic\s+Order\s+of\s+(?:the\s+)?IC\s*Memo|IC\s*Memo\s*(?:Number|No\.?))$/i.test(label)) trySet(nonEmpty(si.icMemoNumber));
        else if (/^IC\s*Memo\s*Date$/i.test(label)) trySet(nonEmpty(si.icMemoDate));
        else if (/^(?:Chronologic\s+Order\s+of\s+(?:the\s+)?MEC\s*Memo|MEC\s*Memo\s*(?:Number|No\.?))$/i.test(label)) trySet(nonEmpty(si.mecMemoNumber));
        else if (/^MEC\s*Memo\s*Date$/i.test(label)) trySet(nonEmpty(si.mecMemoDate));
        else if (/^(?:Chronologic\s+Order\s+of\s+(?:the\s+)?Board\s*Memo|Board\s*Memo\s*(?:Number|No\.?))$/i.test(label)) trySet(nonEmpty(si.boardMemoNumber));
        else if (/^Board\s*Memo\s*Date$/i.test(label)) trySet(nonEmpty(si.boardMemoDate));
        else if (/^Sanction\s*(?:Ref\.?\s*No\.?|Number)$/i.test(label)) trySet(nonEmpty(si.sanctionRefNumber));
        else if (/^Sanction\s*Date$/i.test(label)) trySet(nonEmpty(si.sanctionDate));
        else if (/(?:Recommendation\s+of\s+(?:the\s+)?Investment\s+Committee|Investment\s+Committee\s*(?:\(IC\))?\s+Recommendation)/i.test(label)) trySet(nonEmpty(ss.mecIcRecommendation));
        else if (/(?:Recommendation\s+of\s+(?:the\s+)?Management\s+Executive\s+Committee|Management\s+Executive\s+Committee\s*(?:\(MEC\))?\s+Recommendation)/i.test(label)) trySet(nonEmpty(ss.boardMecRecommendation));
        else if (/AI\s+Cross-Verified\s+Facility/i.test(label)) trySet(nonEmpty(ss.sanctionCrossVerifiedSummary));
      }
    }
  }

  // 2b. If template lacked a Collateral Valuation <w:tbl> (e.g. derived from default N/A template),
  // dynamically construct and insert the exact formatted 11-column valuation table + coverage row right after Collateral schedules!
  if (
    !populatedCollateralValuationTable &&
    bp &&
    ((bp.section7ValuationRows?.length ?? 0) > 0 || nonEmpty(bp.section7CoveragePct))
  ) {
    const valTbl = buildNativeCollateralValuationTableXml(xmlDoc, bp, printableWidthTwips);
    const anchorEl = collateralInsertAfterAnchor ?? collateralHeadingPara;
    if (anchorEl && anchorEl.parentNode) {
      const anchorParentTc = anchorEl.parentElement?.localName === 'tc' ? anchorEl.parentElement : null;
      const anchorParentTbl = anchorParentTc
        ? (anchorParentTc.parentElement?.parentElement?.localName === 'tbl'
            ? anchorParentTc.parentElement.parentElement
            : null)
        : null;
      if (anchorParentTbl && anchorParentTbl.parentNode) {
        anchorParentTbl.parentNode.insertBefore(valTbl, anchorParentTbl.nextSibling);
      } else {
        anchorEl.parentNode.insertBefore(valTbl, anchorEl.nextSibling);
      }
    } else if (collateralOthersHeadingPara && collateralOthersHeadingPara.parentNode) {
      collateralOthersHeadingPara.parentNode.insertBefore(valTbl, collateralOthersHeadingPara);
    } else if (sec7HeadingPara && sec7HeadingPara.parentNode) {
      sec7HeadingPara.parentNode.insertBefore(valTbl, sec7HeadingPara.nextSibling);
    }
  }

  // 3. Final safety pass: ensure any narrative heading still missing its populated value receives it cleanly
  const refreshedParas = Array.from(xmlDoc.getElementsByTagNameNS(W_NS, 'p'));
  const currentDocText = normalizeVerifyText(
    refreshedParas.map((p) => getParagraphPlainText(p).trim()).filter(Boolean).join('\n')
  );

  const ensureHeadingValue = (
    val: string,
    headingRegex: RegExp,
    preferSub: boolean
  ) => {
    const trimmed = val.trim();
    if (!trimmed) return;
    const firstLine = trimmed
      .replace(/\r\n/g, '\n')
      .split('\n')
      .map((l) => l.trim())
      .find(Boolean);
    if (!firstLine) return;
    const normLine = normalizeVerifyText(firstLine);
    const probe = normLine.length > 48 ? normLine.slice(0, 48).trim() : normLine;
    if (currentDocText.includes(probe)) return;

    const matchingParas = refreshedParas.filter((p) => {
      if (!p.parentNode) return false;
      const nt = normalizeVerifyText(getParagraphPlainText(p));
      if (!headingRegex.test(nt)) return false;
      // Skip Table-of-Contents lines ending with dots + page number
      if (/\.{3,}\s*\d+$/.test(nt)) return false;
      return true;
    });
    if (matchingParas.length === 0) return;
    const targetP =
      matchingParas.find((p) => normalizeVerifyText(getParagraphPlainText(p)).includes(':')) ??
      matchingParas[0];
    populateNarrativeHeading(xmlDoc, targetP, trimmed, preferSub);
  };

  ensureHeadingValue(
    memo.sourceOfRepayment,
    /^(?:8\s*[.)]\s*)?Source\s+of\s+Repayment\s*:?/i,
    false
  );
  ensureHeadingValue(
    memo.branchVisitReport,
    /^(?:(?:12|13)\s*[.)]\s*)?Branch\s+Visit\s+Report\s*:?/i,
    false
  );
  ensureHeadingValue(
    memo.sec13BranchRecommendation,
    /^(?:(?:12|13)\s*[.)]\s*)?Recommendation\s+of\s+(?:the\s+)?Branch\b/i,
    true
  );
  ensureHeadingValue(
    memo.sec14IccdRecommendation,
    /^(?:14\s*[.)]\s*)?Recommendation\s+of\s+(?:Internal\s+Control|IC\s*&?\s*CD|ICCD)\b/i,
    false
  );
  ensureHeadingValue(
    memo.samdObservation,
    /^(?:(?:14|15)\s*[.)]\s*)?(?:Observations?\s*(?:and|&|\/)\s*Recommendations?\s*of\s*SAMD|SAMD\s*Observations?(?:\s*(?:and|&|\/)\s*Recommendations?)?)\b/i,
    true
  );

  if (stageMemo) {
    const ss = stageMemo.stageSections;
    ensureHeadingValue(ss.mecIcRecommendation, /(?:Recommendation\s+of\s+(?:the\s+)?Investment\s+Committee|Investment\s+Committee\s*(?:\(IC\))?\s+Recommendation)/i, true);
    ensureHeadingValue(ss.boardMecRecommendation, /(?:Recommendation\s+of\s+(?:the\s+)?Management\s+Executive\s+Committee|Management\s+Executive\s+Committee\s*(?:\(MEC\))?\s+Recommendation)/i, true);
    ensureHeadingValue(ss.sanctionCrossVerifiedSummary, /AI\s+Cross-Verified\s+Facility/i, true);
  }

  return touchedElements;
}

export async function inspectDocxTemplate(
  file: File,
  docType: MemoDocType
): Promise<MemoTemplateRecord> {
  const lower = file.name.toLowerCase();
  if (!lower.endsWith('.docx')) {
    throw new Error('Please upload a Microsoft Word (.docx) file for exact template layout preservation.');
  }

  const buffer = await file.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  const zip = await JSZip.loadAsync(bytes);

  const docFile = zip.file('word/document.xml');
  if (!docFile) {
    throw new Error('Invalid .docx file: missing word/document.xml.');
  }

  const parser = new DOMParser();
  const tokenRegex = /(#\d+#|#[a-zA-Z][a-zA-Z0-9_]*#|\{\{[a-zA-Z0-9_.]+\}\}|\[[a-zA-Z][a-zA-Z0-9_]*\])/g;
  const detectedSet = new Set<string>();
  const previewSections: TemplatePreviewBlock[] = [];

  const xmlPaths = Object.keys(zip.files).filter((p) =>
    /^word\/(document|header\d*|footer\d*)\.xml$/i.test(p)
  );

  for (const xp of xmlPaths) {
    const xmlStr = await zip.files[xp].async('string');
    const xmlDoc = parser.parseFromString(xmlStr, 'application/xml');
    const pEls = Array.from(xmlDoc.getElementsByTagNameNS(W_NS, 'p'));
    for (const pEl of pEls) {
      const text = getParagraphPlainText(pEl);
      let m: RegExpExecArray | null;
      while ((m = tokenRegex.exec(text)) !== null) {
        detectedSet.add(m[1]);
      }
      tokenRegex.lastIndex = 0;
    }

    if (xp === 'word/document.xml') {
      const bodyEl = firstDescendant(xmlDoc.documentElement, 'body') ?? xmlDoc.documentElement;
      for (let i = 0; i < bodyEl.childNodes.length; i++) {
        const node = bodyEl.childNodes[i];
        if (node.nodeType !== 1) continue;
        const el = node as Element;
        if (el.localName === 'p') {
          const t = getParagraphPlainText(el).trim();
          if (t) previewSections.push({ type: 'paragraph', text: t });
        } else if (el.localName === 'tbl') {
          const rows = directChildren(el, 'tr').map((tr) =>
            directChildren(tr, 'tc').map((tc) => getCellPlainText(tc))
          );
          if (rows.length > 0) {
            previewSections.push({ type: 'table', rows });
          }
        }
      }
    }
  }

  return {
    docType,
    fileName: file.name,
    fileSize: file.size,
    uploadedAt: new Date().toISOString(),
    bytes,
    detectedTokens: Array.from(detectedSet),
    previewSections,
  };
}

function buildPartSlotLookup(
  xmlDoc: Document,
  partKey: string
): {
  slots: TemplateSlotDescriptor[];
  nodesBySlotId: Map<string, { kind: 'paragraph' | 'table_cell'; el: Element }>;
} {
  const slots: TemplateSlotDescriptor[] = [];
  const nodesBySlotId = new Map<string, { kind: 'paragraph' | 'table_cell'; el: Element }>();
  const partType: TemplateSlotDescriptor['part'] = partKey.startsWith('header')
    ? 'header'
    : partKey.startsWith('footer')
      ? 'footer'
      : 'document';

  const container =
    partType === 'document'
      ? (firstDescendant(xmlDoc.documentElement, 'body') ?? xmlDoc.documentElement)
      : xmlDoc.documentElement;

  let pIdx = 0;
  let tblIdx = 0;
  let lastNonEmptyHeading = '';

  for (let i = 0; i < container.childNodes.length; i++) {
    const node = container.childNodes[i];
    if (node.nodeType !== 1) continue;
    const el = node as Element;
    if (el.localName === 'p') {
      const text = getParagraphPlainText(el).trim();
      const slotId = `${partKey}:p:${pIdx}`;
      pIdx++;
      if (!/\.{3,}\s*\d+$/.test(text)) {
        const isInteresting =
          text.length > 0 || (lastNonEmptyHeading.length > 0 && partType === 'document');
        if (isInteresting) {
          slots.push({
            slotId,
            part: partType,
            kind: 'paragraph',
            contextLabel: text ? text.slice(0, 90) : `Paragraph below "${lastNonEmptyHeading.slice(0, 60)}"`,
            currentText: text.slice(0, 220),
          });
          nodesBySlotId.set(slotId, { kind: 'paragraph', el });
        }
        if (text) lastNonEmptyHeading = text;
      }
    } else if (el.localName === 'tbl') {
      const currentTblIdx = tblIdx++;
      const trs = directChildren(el, 'tr');
      const tableFlatText = trs
        .map((tr) => directChildren(tr, 'tc').map((tc) => getCellPlainText(tc).trim()).join(' '))
        .join(' ');
      const isKeyPointsTbl = isKeyPointsParticularsTable(tableFlatText);
      const headerRowTexts =
        trs.length > 0 ? directChildren(trs[0], 'tc').map((tc) => getCellPlainText(tc).trim()) : [];
      for (let rIdx = 0; rIdx < trs.length; rIdx++) {
        const tcs = directChildren(trs[rIdx], 'tc');
        const rowLabel = tcs.length > 0 ? getCellPlainText(tcs[0]).trim() : '';
        // Skip pure static column header row on multi-row tables so slot budget reaches Sections 7-16
        if (rIdx === 0 && trs.length > 2 && !tcs.some((tc) => /#\d+#|\{\{|\[\w+\]/.test(getCellPlainText(tc)))) {
          continue;
        }
        const protectKeyPointsCol3 =
          isKeyPointsTbl && (/^[abc]\.?$/i.test(rowLabel) || /^[abc]\.\s*\S/i.test(rowLabel));
        for (let cIdx = 0; cIdx < tcs.length; cIdx++) {
          const tc = tcs[cIdx];
          const text = getCellPlainText(tc).trim();
          const slotId = `${partKey}:tbl:${currentTblIdx}:r:${rIdx}:c:${cIdx}`;
          nodesBySlotId.set(slotId, { kind: 'table_cell', el: tc });
          // Omit pure ':' separator cells & protected Key Points Col 3 from Gemini slot catalog to save budget
          if (text === ':') continue;
          if (protectKeyPointsCol3 && cIdx === 2) continue;
          const colHdr = headerRowTexts[cIdx] || '';
          const ctxParts = [
            rowLabel && cIdx > 0 ? `Row: ${rowLabel.slice(0, 45)}` : '',
            colHdr && rIdx > 0 ? `Col: ${colHdr.slice(0, 45)}` : '',
          ].filter(Boolean);
          slots.push({
            slotId,
            part: partType,
            kind: 'table_cell',
            contextLabel: ctxParts.join(' | ') || `Table ${currentTblIdx + 1} R${rIdx + 1}C${cIdx + 1}`,
            currentText: text.slice(0, 220),
          });
        }
      }
    }
  }

  return { slots, nodesBySlotId };
}

/**
 * Extracts editable paragraph & table-cell slot descriptors from an uploaded .docx template
 * so Gemini can intelligently map preview contents onto template fields without losing formatting.
 */
export async function extractTemplateSlotCatalog(
  templateBytes: Uint8Array
): Promise<TemplateSlotDescriptor[]> {
  const cached = slotCatalogCache.get(templateBytes);
  if (cached) return cached;

  const task = (async () => {
    const zip = await JSZip.loadAsync(templateBytes);
    const parser = new DOMParser();
    const xmlPaths = Object.keys(zip.files).filter((p) =>
      /^word\/(document|header\d*|footer\d*)\.xml$/i.test(p)
    );
    const allSlots: TemplateSlotDescriptor[] = [];

    for (const xp of xmlPaths) {
      const xmlStr = await zip.files[xp].async('string');
      const xmlDoc = parser.parseFromString(xmlStr, 'application/xml');
      const partKey = xp.replace(/^word\//i, '').replace(/\.xml$/i, '');
      const { slots } = buildPartSlotLookup(xmlDoc, partKey);
      allSlots.push(...slots);
    }

    const MAX_SLOTS = 700;
    if (allSlots.length <= MAX_SLOTS) {
      return allSlots;
    }

    // Prioritize retaining all Section 7 Security slots if template is exceptionally large
    const isSec7Slot = (s: TemplateSlotDescriptor) =>
      /(?:7\.\s*Securit|Primary|Collateral|Hypothecation|Schedule|Assessed|Surveyor|AV Cell|Lowest Security|Coverage|\bMV\b|\bFSV\b|\(iii\)\s*Others|Usual Charge|Acceptance of Branch)/i.test(
        `${s.contextLabel} ${s.currentText}`
      );
    const selected: TemplateSlotDescriptor[] = [];
    const seenIds = new Set<string>();
    for (const s of allSlots) {
      if (isSec7Slot(s)) {
        selected.push(s);
        seenIds.add(s.slotId);
      }
    }
    for (const s of allSlots) {
      if (selected.length >= MAX_SLOTS) break;
      if (!seenIds.has(s.slotId)) {
        selected.push(s);
        seenIds.add(s.slotId);
      }
    }
    const orderIndex = new Map(allSlots.map((s, idx) => [s.slotId, idx]));
    selected.sort((a, b) => (orderIndex.get(a.slotId) ?? 0) - (orderIndex.get(b.slotId) ?? 0));
    return selected.slice(0, MAX_SLOTS);
  })();

  slotCatalogCache.set(templateBytes, task);
  return task;
}

function applyAiTemplateBindingsToDoc(
  xmlDoc: Document,
  partKey: string,
  bindings: AiTemplateBinding[],
  protectedParagraphs: Set<Element>,
  replacedTokensMap: Map<Element, Set<string>>,
  preCapturedNodesBySlotId: Map<string, { kind: 'paragraph' | 'table_cell'; el: Element }>,
  structurallyTouchedElements: Set<Element>
) {
  const relevant = bindings.filter(
    (b) => b.slotId && b.slotId.startsWith(`${partKey}:`) && nonEmpty(b.value)
  );
  if (relevant.length === 0) return;

  for (const binding of relevant) {
    const target = preCapturedNodesBySlotId.get(binding.slotId);
    if (!target || !target.el.parentNode) continue;
    const cleanVal = binding.value.trim();
    if (!cleanVal) continue;

    if (target.kind === 'table_cell') {
      if (structurallyTouchedElements.has(target.el)) continue;
      const cellParas = directChildren(target.el, 'p');
      if (cellParas.some((p) => protectedParagraphs.has(p) || (replacedTokensMap.get(p)?.size ?? 0) > 0)) {
        continue;
      }
      const existing = getCellPlainText(target.el).trim();
      if (normalizeVerifyText(existing) === normalizeVerifyText(cleanVal)) continue;
      setCellTextPreservingFormat(xmlDoc, target.el, cleanVal);
      continue;
    }

    const pEl = target.el;
    if (
      structurallyTouchedElements.has(pEl) ||
      protectedParagraphs.has(pEl) ||
      (replacedTokensMap.get(pEl)?.size ?? 0) > 0
    ) {
      continue;
    }
    const existing = getParagraphPlainText(pEl).trim();
    const normExisting = normalizeVerifyText(existing);
    const normVal = normalizeVerifyText(cleanVal);
    if (normExisting === normVal || (normVal.length > 12 && normExisting.includes(normVal))) continue;

    if (binding.mode === 'append_after_colon' && existing.includes(':')) {
      setParagraphValueAfterColon(xmlDoc, pEl, cleanVal);
    } else if (binding.mode === 'replace_paragraph') {
      setParagraphTextPreservingStyle(xmlDoc, pEl, cleanVal);
    }
  }
}

/**
 * Populates an uploaded .docx template strictly preserving 100% of its XML structure,
 * margins, orientation, fonts, sizes, spacing, borders, column widths, headers, and footers.
 */
export async function populateDocxTemplate(
  templateBytes: Uint8Array,
  memo: ResolvedICMemo,
  _docType: MemoDocType,
  stageMemo?: ResolvedStageMemo | null,
  aiBindings?: AiTemplateBinding[] | null
): Promise<Blob> {
  const zip = await JSZip.loadAsync(templateBytes);
  const { requiredTokens, optionalTokens } = buildTemplateTokenMap(memo, stageMemo);
  const allTokenMap: Record<string, string> = {
    ...optionalTokens,
    ...requiredTokens,
  };
  const allTokenKeys = Object.keys(allTokenMap);

  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  const xmlPaths = Object.keys(zip.files).filter((p) =>
    /^word\/(document|header\d*|footer\d*)\.xml$/i.test(p)
  );

  for (const xp of xmlPaths) {
    const origXmlStr = await zip.files[xp].async('string');
    const xmlDeclMatch = origXmlStr.match(/^<\?xml[^?]*\?>\s*/i);
    const xmlDoc = parser.parseFromString(origXmlStr, 'application/xml');
    const partKey = xp.replace(/^word\//i, '').replace(/\.xml$/i, '');

    // Capture slot DOM references BEFORE applyStructuralPopulations mutates paragraphs/tables
    const { nodesBySlotId } = buildPartSlotLookup(xmlDoc, partKey);

    const protectedParagraphs =
      xp === 'word/document.xml'
        ? collectKeyPointsThirdColumnParagraphs(xmlDoc)
        : new Set<Element>();

    const replacedTokensMap = new Map<Element, Set<string>>();
    const allParagraphs = Array.from(xmlDoc.getElementsByTagNameNS(W_NS, 'p'));

    for (const pEl of allParagraphs) {
      if (protectedParagraphs.has(pEl)) continue;
      const pText = getParagraphPlainText(pEl);
      if (hasAnyKnownToken(pText, allTokenKeys)) {
        const replaced = replaceTokensInParagraph(xmlDoc, pEl, allTokenMap);
        if (replaced.size > 0) {
          replacedTokensMap.set(pEl, replaced);
        }
      }
    }

    let structurallyTouchedElements = new Set<Element>();
    if (xp === 'word/document.xml') {
      structurallyTouchedElements = applyStructuralPopulations(xmlDoc, memo, replacedTokensMap, stageMemo);
    }

    if (aiBindings && aiBindings.length > 0) {
      applyAiTemplateBindingsToDoc(
        xmlDoc,
        partKey,
        aiBindings,
        protectedParagraphs,
        replacedTokensMap,
        nodesBySlotId,
        structurallyTouchedElements
      );
    }

    let serialized = serializer.serializeToString(xmlDoc);
    if (xmlDeclMatch && !serialized.startsWith('<?xml')) {
      serialized = xmlDeclMatch[0] + serialized;
    }
    zip.file(xp, serialized);
  }

  return await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

function normalizeVerifyText(str: string): string {
  return str.replace(/\s+/g, ' ').trim();
}

/**
 * Verifies that all populated memo content from the central state is actually written
 * into the generated .docx ZIP XML before delivering the downloadable file.
 */
export async function verifyPopulatedDocxBlob(
  docxBlob: Blob,
  memo: ResolvedICMemo,
  docType: MemoDocType,
  activeTemplate: MemoTemplateRecord | null,
  stageMemo?: ResolvedStageMemo | null,
  options?: { isDirectPreviewEdited?: boolean; expectedPreviewSnippets?: string[] }
): Promise<{ verified: boolean; missingLabels: string[] }> {
  const zip = await JSZip.loadAsync(docxBlob);
  const parser = new DOMParser();

  const xmlPaths = Object.keys(zip.files).filter((p) =>
    /^word\/(document|header\d*|footer\d*)\.xml$/i.test(p)
  );
  const chunks: string[] = [];
  for (const xp of xmlPaths) {
    const xmlStr = await zip.files[xp].async('string');
    const xmlDoc = parser.parseFromString(xmlStr, 'application/xml');
    const pEls = Array.from(xmlDoc.getElementsByTagNameNS(W_NS, 'p'));
    for (const pEl of pEls) {
      const t = getParagraphPlainText(pEl).trim();
      if (t) chunks.push(t);
    }
  }
  const exportedText = normalizeVerifyText(chunks.join('\n'));

  if (options?.isDirectPreviewEdited) {
    const hasDocXml = Boolean(zip.file('word/document.xml'));
    const missingPreviewSnippets: string[] = [];
    for (const snippet of options.expectedPreviewSnippets || []) {
      const norm = normalizeVerifyText(snippet);
      if (norm.length < 3) continue;
      const probe = norm.length > 48 ? norm.slice(0, 48).trim() : norm;
      if (!exportedText.includes(probe)) {
        missingPreviewSnippets.push(probe);
      }
    }
    return {
      verified: hasDocXml && exportedText.length > 0 && missingPreviewSnippets.length === 0,
      missingLabels:
        !hasDocXml || exportedText.length === 0
          ? ['Edited Preview Content']
          : missingPreviewSnippets.slice(0, 5),
    };
  }

  const containsSnippet = (val: string): boolean => {
    const firstLine = val
      .split('\n')
      .map((l) => l.trim())
      .find(Boolean);
    if (!firstLine) return true;
    const normLine = normalizeVerifyText(firstLine);
    const probe = normLine.length > 48 ? normLine.slice(0, 48).trim() : normLine;
    return exportedText.includes(probe);
  };

  // For uploaded templates, inspect template paragraphs once (cached by templateBytes reference)
  let tplParagraphs: string[] = [];
  let templateText = '';
  if (activeTemplate) {
    let cachedMeta = templateVerifyMetaCache.get(activeTemplate.bytes);
    if (!cachedMeta) {
      cachedMeta = (async () => {
        const tplZip = await JSZip.loadAsync(activeTemplate.bytes);
        const tplChunks: string[] = [];
        for (const xp of Object.keys(tplZip.files).filter((p) =>
          /^word\/(document|header\d*|footer\d*)\.xml$/i.test(p)
        )) {
          const s = await tplZip.files[xp].async('string');
          const d = parser.parseFromString(s, 'application/xml');
          for (const pEl of Array.from(d.getElementsByTagNameNS(W_NS, 'p'))) {
            const t = normalizeVerifyText(getParagraphPlainText(pEl));
            if (t) tplChunks.push(t);
          }
        }
        return { tplParagraphs: tplChunks, templateText: tplChunks.join('\n') };
      })();
      templateVerifyMetaCache.set(activeTemplate.bytes, cachedMeta);
    }
    const meta = await cachedMeta;
    tplParagraphs = meta.tplParagraphs;
    templateText = meta.templateText;
  }

  const missingLabels: string[] = [];
  const checkBuiltIn = !activeTemplate;

  const checkNarrative = (
    label: string,
    value: string,
    headingRegex: RegExp,
    tokens: string[]
  ) => {
    const trimmed = value.trim();
    if (!trimmed) return;
    const expected =
      checkBuiltIn ||
      tplParagraphs.some((p) => headingRegex.test(p)) ||
      tokens.some((tk) => templateText.includes(tk));
    if (expected && !containsSnippet(trimmed)) {
      missingLabels.push(label);
    }
  };

  const ph = memo.placeholders;
  checkNarrative(
    'Justification of The Proposed Facility',
    memo.justificationLines,
    /^(?:\d+\.\s*)?Justification\s+of\s+(?:the\s+)?Proposed\s+Facility\b/i,
    ['#51#', '#justification#', '{{justification}}', '[justification]']
  );
  checkNarrative(
    '1. Nature of Business',
    ph['#54#'] || '',
    /^(?:1\.\s*)?Nature\s+of\s+Business\s*:?/i,
    ['#54#', '#natureOfBusiness#', '{{natureOfBusiness}}', '[natureOfBusiness]']
  );
  checkNarrative(
    '8. Source of Repayment',
    memo.sourceOfRepayment,
    /^(?:8\.\s*)?Source\s+of\s+Repayment\s*:?/i,
    ['#sourceOfRepayment#', '#sec8SourceOfRepayment#', '{{sourceOfRepayment}}', '[sourceOfRepayment]']
  );
  checkNarrative(
    'Branch Visit Report',
    memo.branchVisitReport,
    /^(?:(?:12|13)\s*[.)]\s*)?Branch\s+Visit\s+Report\s*:?/i,
    ['#branchVisit#', '#branchVisitReport#', '{{branchVisit}}', '{{branchVisitReport}}', '[branchVisit]', '[branchVisitReport]']
  );
  checkNarrative(
    'Recommendation of The Branch',
    memo.sec13BranchRecommendation,
    /^(?:(?:12|13)\s*[.)]\s*)?Recommendation\s+of\s+(?:the\s+)?Branch\b/i,
    ['#branchRecommendation#', '#sec13BranchRecommendation#', '{{branchRecommendation}}', '{{sec13BranchRecommendation}}']
  );
  checkNarrative(
    '14. Recommendation of ICCD',
    memo.sec14IccdRecommendation,
    /^(?:14\s*[.)]\s*)?Recommendation\s+of\s+(?:Internal\s+Control|IC\s*&?\s*CD|ICCD)\b/i,
    ['#iccdRecommendation#', '#sec14IccdRecommendation#', '{{iccdRecommendation}}', '{{sec14IccdRecommendation}}']
  );
  checkNarrative(
    'Observation and Recommendation of SAMD',
    memo.samdObservation,
    /^(?:(?:14|15)\s*[.)]\s*)?(?:Observations?\s*(?:and|&|\/)\s*Recommendations?\s*of\s*SAMD|SAMD\s*Observations?(?:\s*(?:and|&|\/)\s*Recommendations?)?)\b/i,
    ['#samdObservation#', '#samd#', '{{samdObservation}}']
  );

  // Verify Section 7 (i) Primary, (ii) Collateral, and (iii) Others
  const bp = memo.branchProposal;
  const sec7PrimaryExpected =
    checkBuiltIn ||
    tplParagraphs.some((p) => /(?:\(\s*(?:a|i)\s*\)|(?:a|i)[.)])\s*Primary\b/i.test(p)) ||
    tplParagraphs.some((p) => /Total\s+value\s+of\s+primary\s+security/i.test(p));
  if (sec7PrimaryExpected && bp) {
    if (bp.section7PrimaryNote?.trim() && !containsSnippet(bp.section7PrimaryNote)) {
      missingLabels.push('7(i) Primary Security Note');
    }
    if (bp.section7PrimaryTotal?.trim() && !containsSnippet(bp.section7PrimaryTotal)) {
      missingLabels.push('7(i) Total Value of Primary Security');
    }
    const firstNonEmptyPrimary = (bp.section7PrimaryRows ?? []).find((r) => Boolean(r.value?.trim()));
    if (firstNonEmptyPrimary && !containsSnippet(firstNonEmptyPrimary.value)) {
      missingLabels.push('7(i) Primary Security Value');
    }
  }

  if (hasCollateralSectionData(bp)) {
    const sec7CollateralExpected =
      checkBuiltIn ||
      tplParagraphs.some((p) => /(?:\(\s*(?:b|ii)\s*\)|(?:b|ii)[.)])\s*Collateral\b/i.test(p)) ||
      (bp?.section7ValuationRows?.length ?? 0) > 0;
    if (sec7CollateralExpected) {
      if (bp?.section7CollateralNote?.trim() && !containsSnippet(bp.section7CollateralNote)) {
        missingLabels.push('7(ii) Collateral Note');
      }
      const nonEmptySchedules = (bp?.section7CollateralSchedules ?? []).filter((s) => s.trim() !== '');
      if (nonEmptySchedules.some((sched) => !containsSnippet(sched))) {
        missingLabels.push('7(ii) Collateral Schedules');
      }
      const populatedValRows = (bp?.section7ValuationRows ?? []).filter(
        (r) =>
          Boolean(r.origBranchMv?.trim()) ||
          Boolean(r.presBranchMv?.trim()) ||
          Boolean(r.presAvMv?.trim()) ||
          Boolean(r.origBranchFsv?.trim()) ||
          Boolean(r.presAvFsv?.trim())
      );
      if (populatedValRows.length > 0) {
        const missingValRow = populatedValRows.some((vr) => {
          const sampleVal =
            vr.presAvMv?.trim() ||
            vr.presBranchMv?.trim() ||
            vr.origBranchMv?.trim() ||
            vr.origBranchFsv?.trim() ||
            vr.presAvFsv?.trim() ||
            '';
          return Boolean(sampleVal) && !containsSnippet(sampleVal);
        });
        if (missingValRow) {
          missingLabels.push('7(ii) Collateral Valuation Table');
        }
      }
      if (bp?.section7CoveragePct?.trim() && !containsSnippet(bp.section7CoveragePct)) {
        missingLabels.push('7(ii) Collateral Coverage (%)');
      }
    }
  }

  const sec7OthersExpected =
    checkBuiltIn ||
    tplParagraphs.some((p) => /(?:\(\s*(?:c|iii)\s*\)|(?:c|iii)[.)])\s*Others\b/i.test(p));
  if (sec7OthersExpected) {
    if (!containsSnippet('Usual Charge documents')) {
      missingLabels.push('7(iii) Others (Usual Charge documents)');
    }
    if (!containsSnippet('Acceptance of Branch Sanction by the Client')) {
      missingLabels.push('7(iii) Others (Acceptance of Branch Sanction)');
    }
    if (memo.sec7OthersNote?.trim() && !containsSnippet(memo.sec7OthersNote)) {
      missingLabels.push('7(iii) Others Note');
    }
  }

  if (docType !== 'ic' && stageMemo) {
    const si = stageMemo.stageInputs;
    const ss = stageMemo.stageSections;
    if (docType === 'mec') {
      checkNarrative(
        'Chronologic Order of the IC Memo',
        si.icMemoNumber,
        /(?:Chronologic\s+Order\s+of\s+(?:the\s+)?IC\s*Memo|IC\s*Memo\s*(?:Number|No))/i,
        ['#icMemoNumber#', '{{icMemoNumber}}', '#icMemoNo#']
      );
      checkNarrative(
        'IC Memo Date',
        si.icMemoDate,
        /IC\s*Memo\s*Date/i,
        ['#icMemoDate#', '{{icMemoDate}}']
      );
      checkNarrative(
        'Recommendation of the Investment Committee (IC)',
        ss.mecIcRecommendation,
        /(?:Recommendation\s+of\s+(?:the\s+)?Investment\s+Committee|Investment\s+Committee\s*(?:\(IC\))?\s+Recommendation)/i,
        ['#mecIcRecommendation#', '{{mecIcRecommendation}}']
      );
    } else if (docType === 'board') {
      checkNarrative(
        'Chronologic Order of the MEC Memo',
        si.mecMemoNumber,
        /(?:Chronologic\s+Order\s+of\s+(?:the\s+)?MEC\s*Memo|MEC\s*Memo\s*(?:Number|No))/i,
        ['#mecMemoNumber#', '{{mecMemoNumber}}', '#mecMemoNo#']
      );
      checkNarrative(
        'MEC Memo Date',
        si.mecMemoDate,
        /MEC\s*Memo\s*Date/i,
        ['#mecMemoDate#', '{{mecMemoDate}}']
      );
      checkNarrative(
        'Management Executive Committee (MEC) Recommendation',
        ss.boardMecRecommendation,
        /(?:Recommendation\s+of\s+(?:the\s+)?Management\s+Executive\s+Committee|Management\s+Executive\s+Committee\s*(?:\(MEC\))?\s+Recommendation)/i,
        ['#boardMecRecommendation#', '{{boardMecRecommendation}}']
      );
    } else if (docType === 'sanction') {
      checkNarrative(
        'Chronologic Order of the Board Memo',
        si.boardMemoNumber,
        /(?:Chronologic\s+Order\s+of\s+(?:the\s+)?Board\s*Memo|Board\s*Memo\s*(?:Number|No))/i,
        ['#boardMemoNumber#', '{{boardMemoNumber}}', '#boardMemoNo#']
      );
      checkNarrative(
        'Board Memo Date',
        si.boardMemoDate,
        /Board\s*Memo\s*Date/i,
        ['#boardMemoDate#', '{{boardMemoDate}}']
      );
      checkNarrative(
        'AI Cross-Verified Facility & Liability Confirmation',
        ss.sanctionCrossVerifiedSummary,
        /AI\s+Cross-Verified\s+Facility/i,
        ['#sanctionCrossVerifiedSummary#', '{{sanctionCrossVerifiedSummary}}']
      );
    }
  }

  if (checkBuiltIn) {
    for (const [code, lbl] of [
      ['#1#', 'Proposal Date'],
      ['#2#', 'Account Number / Client'],
      ['#4#', 'Waiver Amount'],
      ['#25#', 'NET Outstanding'],
      ['#27#', 'Settlement Amount'],
      ['#28#', 'Settlement Period'],
    ] as const) {
      const val = (ph[code] || '').trim();
      if (val && !containsSnippet(val)) {
        missingLabels.push(`${lbl} (${code})`);
      }
    }
    for (const snippet of options?.expectedPreviewSnippets || []) {
      const norm = normalizeVerifyText(snippet);
      if (norm.length < 4) continue;
      const probe = norm.length > 48 ? norm.slice(0, 48).trim() : norm;
      if (!exportedText.includes(probe)) {
        missingLabels.push(`Preview text "${probe}"`);
      }
    }
  }

  return {
    verified: missingLabels.length === 0,
    missingLabels,
  };
}

function applyPreviewReplacements(text: string, tokenMap: Record<string, string>): string {
  let out = text;
  const keys = Object.keys(tokenMap).sort((a, b) => b.length - a.length);
  for (const key of keys) {
    if (out.includes(key) && tokenMap[key] !== key) {
      out = out.split(key).join(tokenMap[key]);
    }
  }
  return out;
}

/**
 * Generates live preview blocks for an uploaded .docx template using the current synchronized memo state.
 */
export function renderTemplatePreviewBlocks(
  template: MemoTemplateRecord,
  memo: ResolvedICMemo,
  stageMemo?: ResolvedStageMemo | null
): TemplatePreviewBlock[] {
  const { requiredTokens, optionalTokens } = buildTemplateTokenMap(memo, stageMemo);
  const allTokenMap = { ...optionalTokens, ...requiredTokens };
  const ph = memo.placeholders;

  return template.previewSections.map((block) => {
    if (block.type === 'paragraph') {
      let text = applyPreviewReplacements(block.text || '', allTokenMap);
      if (/^(?:1\.\s*)?Nature of Business\s*:/i.test(text) && nonEmpty(ph['#54#']) && !block.text?.includes('#54#')) {
        text = `1. Nature of Business: ${ph['#54#']}`;
      } else if (/^(?:\(\s*(?:a|i)\s*\)|(?:a|i)[.)])\s*Primary(?:\s+Security)?\s*:/i.test(text)) {
        const bp = memo.branchProposal;
        if (nonEmpty(bp?.section7PrimaryNote)) {
          text = `(i) Primary: ${bp!.section7PrimaryNote}`;
        }
      } else if (/^(?:(?:\(\s*(?:b|ii)\s*\)|(?:b|ii)[.)])\s*)?Collateral(?:\s+Security)?\s*:/i.test(text)) {
        const bp = memo.branchProposal;
        const cleanSchedules = (bp?.section7CollateralSchedules ?? []).filter((s) => s.trim() !== '');
        const lines: string[] = [];
        if (nonEmpty(bp?.section7CollateralNote)) {
          lines.push(`(ii) Collateral: ${bp!.section7CollateralNote}`);
        } else if (cleanSchedules.length > 0 || (bp?.section7ValuationRows?.length ?? 0) > 0) {
          lines.push('(ii) Collateral:');
        } else {
          lines.push(text);
        }
        if (cleanSchedules.length > 0) {
          lines.push(...cleanSchedules);
        }
        text = lines.join('\n');
      } else if (/^(?:\(\s*(?:c|iii)\s*\)|(?:c|iii)[.)])\s*Others\s*:/i.test(text) && nonEmpty(memo.sec7OthersNote)) {
        text = `${text}\n${memo.sec7OthersNote}`;
      } else if (/^(?:8\.\s*)?Source of Repayment\s*:/i.test(text) && nonEmpty(memo.sourceOfRepayment)) {
        text = `8. Source of Repayment: ${memo.sourceOfRepayment}`;
      } else if (/^(?:(?:12|13)\s*[.)]\s*)?Branch\s+Visit\s+Report\s*:/i.test(text) && nonEmpty(memo.branchVisitReport)) {
        const prefixMatch = text.match(/^(12|13)\s*[.)]\s*/);
        const num = prefixMatch ? prefixMatch[1] : '13';
        text = `${num}. Branch Visit Report: ${memo.branchVisitReport}`;
      } else if (/^(?:(?:12|13)\s*[.)]\s*)?Recommendation\s+of\s+(?:the\s+)?Branch\s*:/i.test(text) && nonEmpty(memo.sec13BranchRecommendation)) {
        text = `${text}\n${memo.sec13BranchRecommendation}`;
      } else if (/^(?:14\.\s*)?Recommendation of (?:Internal Control|IC\s*&?\s*CD|ICCD)/i.test(text) && nonEmpty(memo.sec14IccdRecommendation)) {
        text = `14. Recommendation of Internal Control & Compliance Division: ${memo.sec14IccdRecommendation}`;
      } else if (/^(?:(?:14|15)\s*[.)]\s*)?(?:Observation\s*(?:and|&)\s*Recommendation\s*of\s*SAMD|SAMD\s*Observation)/i.test(text) && nonEmpty(memo.samdObservation)) {
        const prefixMatch = text.match(/^(14|15)\s*[.)]\s*/);
        const num = prefixMatch ? prefixMatch[1] : '15';
        text = `${num}. Observation and Recommendation of SAMD:\n${memo.samdObservation}`;
      }
      return { type: 'paragraph', text };
    }

    const rawRows = block.rows || [];
    const rawTableStr = rawRows.map((r) => r.join(' ')).join(' ');
    const isKeyPointsTbl = isKeyPointsParticularsTable(rawTableStr);

    const rows = rawRows.map((r) => {
      const col0 = (r[0] || '').trim();
      const protectThirdCol = isKeyPointsTbl && (/^[abc]\.?$/i.test(col0) || /^[abc]\.\s*\S/i.test(col0));
      return r.map((cellText, cIdx) => {
        if (protectThirdCol && cIdx === 2) return cellText;
        return applyPreviewReplacements(cellText, allTokenMap);
      });
    });
    const tableStr = rows.map((r) => r.join(' ')).join(' ');
    if (
      (/Total\s+value\s+of\s+primary\s+security/i.test(tableStr) ||
        (/Hypothecation/i.test(tableStr) && /Particulars/i.test(tableStr))) &&
      memo.branchProposal &&
      ((memo.branchProposal.section7PrimaryRows?.length ?? 0) > 0 ||
        nonEmpty(memo.branchProposal.section7PrimaryTotal)) &&
      rows.length > 0
    ) {
      const headerRow = rows[0];
      const primRows = (memo.branchProposal.section7PrimaryRows ?? []).map((pr) =>
        headerRow.length >= 3 ? ['', pr.particulars, pr.value] : [pr.particulars, pr.value]
      );
      const totalRow =
        headerRow.length >= 3
          ? ['', 'Total value of primary security', memo.branchProposal.section7PrimaryTotal || '']
          : ['Total value of primary security', memo.branchProposal.section7PrimaryTotal || ''];
      return { type: 'table', rows: [headerRow, ...primRows, totalRow] };
    }
    if (
      /Name of the Authority/i.test(tableStr) &&
      /Objection Status/i.test(tableStr) &&
      memo.branchProposal?.section6Rows &&
      memo.branchProposal.section6Rows.length > 0 &&
      rows.length > 0
    ) {
      const hdrIdx = rows.findIndex(
        (r) => /Authority/i.test(r.join(' ')) && /Objection/i.test(r.join(' '))
      );
      const headerRows = hdrIdx >= 0 ? rows.slice(0, hdrIdx + 1) : rows.slice(0, 1);
      const mappedRows = memo.branchProposal.section6Rows.map((sr) => [
        sr.sl,
        sr.authority,
        sr.lastInspectionDate,
        sr.objectionStatus,
        sr.objections,
        sr.branchReply,
      ]);
      return { type: 'table', rows: [...headerRows, ...mappedRows] };
    }
    if (
      (/Value\s+of\s+the\s+mortgaged\s+properties/i.test(tableStr) ||
        /Lowest\s+Security\s+value\s+Coverage/i.test(tableStr) ||
        (/Schedule/i.test(tableStr) && /\bMV\b/.test(tableStr) && /\bFSV\b/.test(tableStr))) &&
      memo.branchProposal &&
      ((memo.branchProposal.section7ValuationRows?.length ?? 0) > 0 ||
        nonEmpty(memo.branchProposal.section7CoveragePct))
    ) {
      const mvIdx = rows.findIndex(
        (r) => r.some((c) => /^MV$/i.test(c.trim())) && r.some((c) => /^FSV$/i.test(c.trim()))
      );
      const hdrCount = mvIdx >= 0 ? mvIdx + 1 : Math.min(4, rows.length);
      const headerRows = rows.slice(0, hdrCount);
      const mappedValRows = (memo.branchProposal.section7ValuationRows ?? []).map((v) => [
        v.schedule,
        v.origBranchMv,
        v.origBranchFsv,
        v.origSurvMv,
        v.origSurvFsv,
        v.presBranchMv,
        v.presBranchFsv,
        v.presSurvMv,
        v.presSurvFsv,
        v.presAvMv,
        v.presAvFsv,
      ]);
      const covPct = memo.branchProposal.section7CoveragePct?.trim() || '……………..%';
      return {
        type: 'table',
        rows: [
          ...headerRows,
          ...mappedValRows,
          [`Outstanding to Lowest Security value Coverage (%): ${covPct}`],
        ],
      };
    }
    return { type: 'table', rows };
  });
}
