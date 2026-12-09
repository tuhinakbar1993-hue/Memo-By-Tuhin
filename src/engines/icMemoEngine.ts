import { createEmptyBranchProposal } from '../parsers/branchProposalParser';
import type {
  AiSectionsData,
  BranchProposalData,
  ExtractedDocumentsState,
  ManualInputsData,
  MissingFieldItem,
  ResolvedICMemo,
  ResolvedStageMemo,
  ScrutinySectionKey,
  StageAiSectionsData,
  StageMemoDocType,
  StageMemoInputs,
  StageScrutinySectionKey,
} from '../types/memo';
import {
  bdtToMillionStr,
  formatMillionNumber,
  formatMillionString,
  parseIndianNumber,
} from '../utils/numberFormat';

export function hasCollateralSectionData(bp: BranchProposalData | null | undefined): boolean {
  if (!bp) return false;
  if (bp.section7CollateralNote?.trim()) return true;
  if ((bp.section7CollateralSchedules ?? []).some((s) => s.trim() !== '')) return true;
  if (bp.section7CoveragePct?.trim()) return true;
  return (bp.section7ValuationRows ?? []).some(
    (r) =>
      Boolean(r.schedule?.trim()) ||
      Boolean(r.origBranchMv?.trim()) ||
      Boolean(r.origBranchFsv?.trim()) ||
      Boolean(r.origSurvMv?.trim()) ||
      Boolean(r.origSurvFsv?.trim()) ||
      Boolean(r.presBranchMv?.trim()) ||
      Boolean(r.presBranchFsv?.trim()) ||
      Boolean(r.presSurvMv?.trim()) ||
      Boolean(r.presSurvFsv?.trim()) ||
      Boolean(r.presAvMv?.trim()) ||
      Boolean(r.presAvFsv?.trim())
  );
}

export interface PlaceholderSpec {
  code: string;
  label: string;
  source: string;
}

export const IC_PLACEHOLDER_SPECS: PlaceholderSpec[] = [
  { code: '#1#', label: 'Proposal Date', source: 'Manual Inputs' },
  { code: '#2#', label: 'A/C Name', source: 'Account Statement (A/C Name)' },
  { code: '#3#', label: 'Branch Name', source: 'Account Statement (2nd line)' },
  { code: '#4#', label: 'Waiver Amount (Million BDT)', source: 'Manual Inputs' },
  { code: '#5#', label: 'Mode / Product Name', source: 'Party Performance (Product Name)' },
  { code: '#6#', label: 'Original Limit (Million BDT)', source: 'Branch Proposal (Main Table)' },
  { code: '#7#', label: 'Principal Outstanding (Million BDT)', source: 'Outstanding (Grand Total -> Princ Out)' },
  { code: '#8#', label: 'Charges (Million BDT)', source: 'Outstanding (Grand Total -> Charge)' },
  { code: '#10#', label: 'Charged Profit (Million BDT)', source: 'Outstanding (Grand Total -> Profit Out)' },
  { code: '#11#', label: 'Compensation (Million BDT)', source: 'Outstanding (Grand Total -> Compensation)' },
  { code: '#12#', label: 'Unapplied / Uncharged Comp. (Million BDT)', source: 'Outstanding (Grand Total -> Unapplied Pro)' },
  { code: '#25#', label: 'NET Outstanding (Million BDT)', source: 'Outstanding (Grand Total -> NET Out)' },
  { code: '#27#', label: 'Settlement Amount (Million BDT)', source: 'Manual Inputs' },
  { code: '#28#', label: 'Settlement Period / Deadline', source: 'Manual Inputs' },
  { code: '#31#', label: 'Cost of Fund Surplus/Deficit (Million BDT)', source: 'Cost of Fund (Surpluse/Deficit over Cost of Fund)' },
  { code: '#32#', label: 'Breakup Total (#7# + #8# + #31#)', source: 'Calculated' },
  { code: '#33#', label: 'Security Value MV', source: 'Branch Proposal (Remarks -> MV)' },
  { code: '#34#', label: 'Security Value FSV', source: 'Branch Proposal (Remarks -> FSV)' },
  { code: '#35#', label: 'Down Payment / Last Balance (Million BDT)', source: 'Account Statement (Last Balance)' },
  { code: '#36#', label: 'Down Payment A/C No.', source: 'Account Statement (A/C No.)' },
  { code: '#42#', label: 'Total Profit+Comp+Unapplied (#10#+#8#+#11#+#12#)', source: 'Calculated' },
  { code: '#44#', label: 'Max Waiver Considering COF (#42# - #31#)', source: 'Calculated' },
  { code: '#45#', label: 'Waiver Recommended by Client & Branch', source: 'Manual Inputs' },
  { code: '#47#', label: 'Waiver Recommended by H/O', source: 'Manual Inputs' },
  { code: '#51#', label: 'Justification of Proposed Facility (3 lines)', source: 'AI Generate / Manual' },
  { code: '#54#', label: 'Nature of Business', source: 'Branch Proposal (Section 1)' },
  { code: '#55#', label: 'Sec. 2 Mode of Investment', source: 'Party Performance (Product Name)' },
  { code: '#56#', label: 'Sec. 2 Limit (Million BDT)', source: 'Branch Proposal (Section 2)' },
  { code: '#58#', label: 'Sec. 2 Validity', source: 'Branch Proposal (Section 2)' },
  { code: '#59#', label: 'Overdue Amount (Million BDT)', source: 'Overdue (Grand Total)' },
  { code: '#60#', label: 'Recovery Till Date (Million BDT)', source: 'Party Performance (Customer Total)' },
  { code: '#62#', label: 'CIB Report Date', source: 'CIB Report (Date of Inquiry)' },
  { code: '#64#', label: 'Branch Proposal Reference No.', source: 'Branch Proposal (Ref. No.)' },
  { code: '#65#', label: 'Branch Proposal Date', source: 'Branch Proposal (Proposal Date)' },
  { code: '#68#', label: 'O/S As On / Print Date', source: 'Party Performance (Print Date)' },
  { code: '#69#', label: 'Customer ID / CIS', source: 'Account Statement (Customer ID)' },
];

export const MILLION_DECIMAL_CODES = new Set([
  '#4#',
  '#6#',
  '#7#',
  '#8#',
  '#10#',
  '#11#',
  '#12#',
  '#25#',
  '#27#',
  '#31#',
  '#33#',
  '#34#',
  '#35#',
  '#45#',
  '#47#',
  '#56#',
  '#59#',
  '#60#',
]);

export const CALCULATED_MILLION_CODES = new Set(['#32#', '#42#', '#44#']);

export function isMillionPlaceholderCode(code: string): boolean {
  return MILLION_DECIMAL_CODES.has(code) || CALCULATED_MILLION_CODES.has(code);
}

export function resolveICMemo(
  docs: ExtractedDocumentsState,
  manual: ManualInputsData,
  ai: AiSectionsData,
  overrides: Record<string, string>,
  manualEdited: Partial<Record<ScrutinySectionKey, boolean>> = {}
): ResolvedICMemo {
  const bp = docs.branchProposal;
  const out = docs.outstanding;
  const pp = docs.partyPerformance;
  const ovd = docs.overdue;
  const stmt = docs.accountStatement;
  const cib = docs.cibReport;
  const cof = docs.costOfFund;

  const hasStructuredAi = Boolean(
    ai.sec2LiabilityOurBank ||
      ai.sec3LiabilityOtherUnits ||
      ai.sec4CibStatus ||
      ai.sec5LegalAction ||
      ai.sec6AuditCompliance ||
      ai.sec7Security ||
      ai.sec9HoSanctions ||
      ai.sec10ClientParticulars ||
      ai.sec11Financials
  );

  let mergedBp: BranchProposalData | null = bp
    ? {
        ...bp,
        section10Particulars: { ...bp.section10Particulars },
      }
    : hasStructuredAi
      ? createEmptyBranchProposal()
      : null;

  if (mergedBp) {
    if (ai.sec2LiabilityOurBank) {
      if (manualEdited.sec2LiabilityOurBank || ai.sec2LiabilityOurBank.limit.trim()) {
        mergedBp.sec2Limit = ai.sec2LiabilityOurBank.limit.trim();
      }
      if (manualEdited.sec2LiabilityOurBank || ai.sec2LiabilityOurBank.validity.trim()) {
        mergedBp.sec2Validity = ai.sec2LiabilityOurBank.validity.trim();
      }
      if (manualEdited.sec2LiabilityOurBank || ai.sec2LiabilityOurBank.remarks.trim()) {
        mergedBp.sec2Remarks = ai.sec2LiabilityOurBank.remarks.trim();
      }
    }
    if (ai.sec3LiabilityOtherUnits) {
      mergedBp.section3Rows = ai.sec3LiabilityOtherUnits.rows;
    }
    if (ai.sec4CibStatus) {
      mergedBp.section4Rows = ai.sec4CibStatus.rows;
      if (manualEdited.sec4CibStatus || ai.sec4CibStatus.cibDate.trim()) {
        mergedBp.section4CibDate = ai.sec4CibStatus.cibDate.trim();
      }
    }
    if (ai.sec5LegalAction) {
      mergedBp.section5StatusNote = ai.sec5LegalAction.statusNote;
      mergedBp.section5Rows = ai.sec5LegalAction.rows;
    }
    if (ai.sec6AuditCompliance) {
      if (manualEdited.sec6AuditCompliance || ai.sec6AuditCompliance.statusNote.trim()) {
        mergedBp.section6StatusNote = ai.sec6AuditCompliance.statusNote;
      }
      if (manualEdited.sec6AuditCompliance || ai.sec6AuditCompliance.rows.length > 0) {
        mergedBp.section6Rows = ai.sec6AuditCompliance.rows;
      }
    }
    if (ai.sec7Security) {
      if (manualEdited.sec7Security || ai.sec7Security.primaryNote.trim()) {
        mergedBp.section7PrimaryNote = ai.sec7Security.primaryNote.trim();
      }
      if (manualEdited.sec7Security || ai.sec7Security.primaryRows.length > 0) {
        mergedBp.section7PrimaryRows = ai.sec7Security.primaryRows;
      }
      if (manualEdited.sec7Security || ai.sec7Security.primaryTotal.trim()) {
        mergedBp.section7PrimaryTotal = ai.sec7Security.primaryTotal.trim();
      }
      const aiHasCollateralDetails =
        ai.sec7Security.collateralSchedules.length > 0 ||
        ai.sec7Security.valuationRows.length > 0 ||
        Boolean(ai.sec7Security.coveragePct.trim());
      if (manualEdited.sec7Security || ai.sec7Security.collateralNote.trim()) {
        mergedBp.section7CollateralNote = ai.sec7Security.collateralNote.trim();
      } else if (
        aiHasCollateralDetails &&
        /^(?:N\/A|Nil|Not\s+Applicable|None)$/i.test((mergedBp.section7CollateralNote || '').trim())
      ) {
        mergedBp.section7CollateralNote = '';
      }
      if (manualEdited.sec7Security || ai.sec7Security.collateralSchedules.length > 0) {
        mergedBp.section7CollateralSchedules = ai.sec7Security.collateralSchedules;
      }
      if (manualEdited.sec7Security || ai.sec7Security.valuationRows.length > 0) {
        mergedBp.section7ValuationRows = ai.sec7Security.valuationRows;
      }
      if (manualEdited.sec7Security || ai.sec7Security.coveragePct.trim()) {
        mergedBp.section7CoveragePct = ai.sec7Security.coveragePct.trim();
      }
      if (manualEdited.sec7Security || ai.sec7Security.othersNote.trim()) {
        mergedBp.section7Others = ai.sec7Security.othersNote.trim();
      }
    }
    if (ai.sec9HoSanctions) {
      mergedBp.section9Rows = ai.sec9HoSanctions.rows;
    }
    if (ai.sec10ClientParticulars) {
      mergedBp.section10Particulars = { ...ai.sec10ClientParticulars.particulars };
      mergedBp.section10Directors = ai.sec10ClientParticulars.directors;
      mergedBp.section10BankDirectors = ai.sec10ClientParticulars.bankDirectors;
    }
    if (ai.sec11Financials) {
      mergedBp.section11FinancialsNote = ai.sec11Financials.financialsNote;
      mergedBp.section11Rows = ai.sec11Financials.rows;
    }
  }

  if (mergedBp) {
    mergedBp.limitOriginal = formatMillionString(mergedBp.limitOriginal);
    mergedBp.sec2Limit = formatMillionString(mergedBp.sec2Limit);
    mergedBp.sec2Overdue = formatMillionString(mergedBp.sec2Overdue);
    mergedBp.sec2Recovery = formatMillionString(mergedBp.sec2Recovery);
    if (mergedBp.section10Particulars.limitOfInvestment) {
      mergedBp.section10Particulars.limitOfInvestment = formatMillionString(
        mergedBp.section10Particulars.limitOfInvestment
      );
    }
    if (mergedBp.section7PrimaryTotal) {
      mergedBp.section7PrimaryTotal = formatMillionString(mergedBp.section7PrimaryTotal);
    }
    if (mergedBp.section7PrimaryRows?.length) {
      mergedBp.section7PrimaryRows = mergedBp.section7PrimaryRows.map((r) => ({
        ...r,
        value: formatMillionString(r.value),
      }));
    }
    if (mergedBp.section7ValuationRows?.length) {
      mergedBp.section7ValuationRows = mergedBp.section7ValuationRows.map((r) => ({
        ...r,
        origBranchMv: formatMillionString(r.origBranchMv),
        origBranchFsv: formatMillionString(r.origBranchFsv),
        origSurvMv: formatMillionString(r.origSurvMv),
        origSurvFsv: formatMillionString(r.origSurvFsv),
        presBranchMv: formatMillionString(r.presBranchMv),
        presBranchFsv: formatMillionString(r.presBranchFsv),
        presSurvMv: formatMillionString(r.presSurvMv),
        presSurvFsv: formatMillionString(r.presSurvFsv),
        presAvMv: formatMillionString(r.presAvMv),
        presAvFsv: formatMillionString(r.presAvFsv),
      }));
    }
  }

  const base: Record<string, string> = {
    // 5.1 Manual Inputs
    '#1#': manual.proposalDate.trim(),
    '#4#': formatMillionString(manual.waiverAmount),
    '#27#': formatMillionString(manual.settlementAmount),
    '#28#': manual.settlementPeriod.trim(),
    '#45#': formatMillionString(manual.waiverRecClientBranch),
    '#47#': formatMillionString(manual.waiverRecHO),

    // 5.2 Account Statement
    '#2#': stmt?.accountName?.trim() || '',
    '#36#': stmt?.acNo?.trim() || '',
    '#3#': stmt?.branchName?.trim() || '',
    '#69#': stmt?.customerId?.trim() || '',
    '#35#': stmt ? bdtToMillionStr(stmt.lastBalanceBDT) : '',

    // 5.3 Outstanding (Grand Total, BDT -> Million BDT)
    '#7#': out ? bdtToMillionStr(out.princOutBDT) : '',
    '#8#': out ? bdtToMillionStr(out.chargeBDT) : '',
    '#10#': out ? bdtToMillionStr(out.profitOutBDT) : '',
    '#11#': out ? bdtToMillionStr(out.compensationBDT) : '',
    '#12#': out ? bdtToMillionStr(out.unappliedProBDT) : '',
    '#25#': out ? bdtToMillionStr(out.netOutBDT) : '',

    // 5.4 Party Performance
    '#5#': pp?.productName?.trim() || '',
    '#55#': pp?.productName?.trim() || '',
    '#60#': pp ? bdtToMillionStr(pp.recoveryAmtBDT) : '',
    '#68#': pp?.printDate?.trim() || '',

    // 5.5 Overdue
    '#59#': ovd ? bdtToMillionStr(ovd.overdueAmountBDT) : '',

    // 5.6 CIB Report (AI Section 4 scrutiny of Branch Proposal when scrutinized, else CIB Report / Branch Proposal sec 4)
    '#62#':
      ai.sec4CibStatus?.cibDate?.trim() ||
      cib?.cibDate?.trim() ||
      bp?.section4CibDate?.trim() ||
      '',

    // 5.7 Cost of Fund (Surpluse/Deficit over Cost of Fund -> Million BDT, preserves negative sign)
    '#31#':
      cof?.unroundedMillion !== undefined && cof?.unroundedMillion !== null
        ? formatMillionNumber(cof.unroundedMillion)
        : cof
          ? bdtToMillionStr(cof.surplusDeficitBDT)
          : '',

    // 5.8 Branch Proposal (already in Million BDT — formatted to 4 decimal places when numeric)
    '#6#': formatMillionString(bp?.limitOriginal) || formatMillionString(bp?.sec2Limit) || '',
    '#33#': formatMillionString(bp?.securityMV),
    '#34#': formatMillionString(bp?.securityFSV),
    '#54#':
      ai.sec1NatureOfBusiness !== null
        ? ai.sec1NatureOfBusiness.trim()
        : bp?.natureOfBusiness?.trim() || '',
    '#56#': formatMillionString(mergedBp?.sec2Limit),
    '#58#': mergedBp?.sec2Validity?.trim() || '',
    '#64#': bp?.referenceNo?.trim() || '',
    '#65#': bp?.proposalDate?.trim() || '',

    // 6. AI Generate (#51#)
    '#51#': ai.justification !== null ? ai.justification.trim() : '',
  };

  // Apply non-calculated manual overrides first so calculated fields react to user edits
  const resolved: Record<string, string> = { ...base };
  for (const [key, val] of Object.entries(overrides)) {
    if (key !== '#32#' && key !== '#42#' && key !== '#44#' && val !== undefined) {
      resolved[key] = MILLION_DECIMAL_CODES.has(key)
        ? formatMillionString(val)
        : val.trim();
    }
  }

  // 5.9 Calculated fields (use unrounded #31# extracted value for all dependent calculations)
  const unrounded31FromCof =
    cof?.unroundedMillion !== undefined && cof?.unroundedMillion !== null
      ? cof.unroundedMillion
      : cof?.surplusDeficitBDT !== null && cof?.surplusDeficitBDT !== undefined
        ? cof.surplusDeficitBDT / 1_000_000
        : null;
  const n7 = parseIndianNumber(resolved['#7#']);
  const n8 = parseIndianNumber(resolved['#8#']);
  const n10 = parseIndianNumber(resolved['#10#']);
  const n11 = parseIndianNumber(resolved['#11#']);
  const n12 = parseIndianNumber(resolved['#12#']);
  const n31 =
    overrides['#31#'] !== undefined
      ? parseIndianNumber(overrides['#31#'])
      : unrounded31FromCof !== null
        ? unrounded31FromCof
        : parseIndianNumber(resolved['#31#']);

  resolved['#32#'] =
    n7 !== null && n8 !== null && n31 !== null ? formatMillionNumber(n7 + n8 + n31) : '';

  resolved['#42#'] =
    n10 !== null && n8 !== null && n11 !== null && n12 !== null
      ? formatMillionNumber(n10 + n8 + n11 + n12)
      : '';

  const n42 = parseIndianNumber(resolved['#42#']);
  resolved['#44#'] =
    n42 !== null && n31 !== null ? formatMillionNumber(n42 - n31) : '';

  // Allow direct override on calculated fields if explicitly edited
  for (const calcKey of ['#32#', '#42#', '#44#']) {
    if (overrides[calcKey] !== undefined && overrides[calcKey].trim() !== '') {
      resolved[calcKey] = formatMillionString(overrides[calcKey]);
    }
  }

  // Collect only unfilled placeholders for Validation Panel
  const missingFields: MissingFieldItem[] = [];
  for (const spec of IC_PLACEHOLDER_SPECS) {
    const val = resolved[spec.code];
    if (!val || val.trim() === '') {
      missingFields.push({
        code: spec.code,
        label: spec.label,
        source: spec.source,
        reason:
          spec.code === '#51#'
            ? 'Not generated yet (click "Scrutinize and Fill Up Through AI" in IC Memo or enter manually).'
            : spec.code === '#31#' && cof?.needsManualReview && cof.reviewReason
              ? cof.reviewReason
              : `Missing or unreadable from ${spec.source}.`,
      });
    }
  }

  const sectionSummaries: Partial<Record<ScrutinySectionKey, string>> = {};
  if (ai.sec2LiabilityOurBank?.summary?.trim()) {
    sectionSummaries.sec2LiabilityOurBank = ai.sec2LiabilityOurBank.summary.trim();
  }
  if (ai.sec3LiabilityOtherUnits?.summary?.trim()) {
    sectionSummaries.sec3LiabilityOtherUnits = ai.sec3LiabilityOtherUnits.summary.trim();
  }
  if (ai.sec4CibStatus?.summary?.trim()) {
    sectionSummaries.sec4CibStatus = ai.sec4CibStatus.summary.trim();
  }
  if (ai.sec5LegalAction?.summary?.trim()) {
    sectionSummaries.sec5LegalAction = ai.sec5LegalAction.summary.trim();
  }
  if (ai.sec6AuditCompliance?.summary?.trim()) {
    sectionSummaries.sec6AuditCompliance = ai.sec6AuditCompliance.summary.trim();
  }
  if (ai.sec7Security?.summary?.trim()) {
    sectionSummaries.sec7Security = ai.sec7Security.summary.trim();
  }
  if (ai.sec9HoSanctions?.summary?.trim()) {
    sectionSummaries.sec9HoSanctions = ai.sec9HoSanctions.summary.trim();
  }
  if (ai.sec10ClientParticulars?.summary?.trim()) {
    sectionSummaries.sec10ClientParticulars = ai.sec10ClientParticulars.summary.trim();
  }
  if (ai.sec11Financials?.summary?.trim()) {
    sectionSummaries.sec11Financials = ai.sec11Financials.summary.trim();
  }

  return {
    placeholders: resolved,
    missingFields,
    sourceOfRepayment:
      manual.sourceOfRepayment.trim() || (ai.sec8SourceOfRepayment ?? '').trim(),
    justificationLines: resolved['#51#'] || '',
    branchVisitReport: ai.branchVisit !== null ? ai.branchVisit.trim() : '',
    samdObservation: ai.samdObservation !== null ? ai.samdObservation.trim() : '',
    sec13BranchRecommendation:
      ai.sec13BranchRecommendation !== null ? ai.sec13BranchRecommendation.trim() : '',
    sec14IccdRecommendation:
      ai.sec14IccdRecommendation !== null ? ai.sec14IccdRecommendation.trim() : '',
    sectionSummaries,
    sec2NonFundedNote: ai.sec2LiabilityOurBank?.nonFundedNote?.trim() || '',
    sec7OthersNote: ai.sec7Security?.othersNote?.trim() || '',
    branchProposal: mergedBp,
  };
}

export const INITIAL_STAGE_INPUTS: StageMemoInputs = {
  icMemoNumber: '',
  icMemoDate: '',
  mecMemoNumber: '',
  mecMemoDate: '',
  boardMemoNumber: '',
  boardMemoDate: '',
  sanctionRefNumber: '',
  sanctionDate: '',
};

export const INITIAL_STAGE_AI_SECTIONS: StageAiSectionsData = {
  mecIcRecommendation: null,
  boardMecRecommendation: null,
  sanctionCrossVerifiedSummary: null,
};

export const STAGE_SECTIONS_BY_DOC: Record<StageMemoDocType, StageScrutinySectionKey[]> = {
  mec: ['mecIcRecommendation'],
  board: ['boardMecRecommendation'],
  sanction: ['sanctionCrossVerifiedSummary'],
};

export const STAGE_SECTION_LABELS: Record<StageScrutinySectionKey, string> = {
  mecIcRecommendation: 'Recommendation of the Investment Committee (IC)',
  boardMecRecommendation: 'Management Executive Committee (MEC) Recommendation',
  sanctionCrossVerifiedSummary: 'AI Cross-Verified Facility & Liability Confirmation',
};

export function formatStageOrder26(rawOrder: string, fallbackToken: string): string {
  const clean = rawOrder.trim();
  if (!clean) return `${fallbackToken}/26`;
  return /\/26$/i.test(clean) ? clean : `${clean}/26`;
}

export function buildMecSection16Paragraph(icMemoNumber: string, icMemoDate: string): string {
  const order = formatStageOrder26(icMemoNumber, '[Chronologic Order of the IC Memo]');
  const dt = icMemoDate.trim() || '[IC Memo Date]';
  return `This proposal was placed before the Investment Committee (IC) in its ${order} meeting held on ${dt}. The Committee recommended the proposal as presented.`;
}

export function buildBoardSection17Paragraph(mecMemoNumber: string, mecMemoDate: string): string {
  const order = formatStageOrder26(mecMemoNumber, '[Chronologic Order of the MEC Memo]');
  const dt = mecMemoDate.trim() || '[MEC Memo Date]';
  return `This proposal was placed before the Management Executive Committee (MEC) in its ${order} meeting held on ${dt}. The Committee recommended the proposal as presented.`;
}

export function resolveStageMemo(
  docType: StageMemoDocType,
  icMemo: ResolvedICMemo,
  stageInputs: StageMemoInputs,
  stageAi: StageAiSectionsData,
  stageManualEditedSections?: Partial<Record<StageScrutinySectionKey, boolean>>
): ResolvedStageMemo {
  const cleanInputs: StageMemoInputs = {
    icMemoNumber: stageInputs.icMemoNumber.trim(),
    icMemoDate: stageInputs.icMemoDate.trim(),
    mecMemoNumber: stageInputs.mecMemoNumber.trim(),
    mecMemoDate: stageInputs.mecMemoDate.trim(),
    boardMemoNumber: stageInputs.boardMemoNumber.trim(),
    boardMemoDate: stageInputs.boardMemoDate.trim(),
    sanctionRefNumber: stageInputs.sanctionRefNumber.trim(),
    sanctionDate: stageInputs.sanctionDate.trim(),
  };

  const manualMecIc = Boolean(stageManualEditedSections?.mecIcRecommendation);
  const manualBoardMec = Boolean(stageManualEditedSections?.boardMecRecommendation);

  const mecIcText =
    manualMecIc && (stageAi.mecIcRecommendation ?? '').trim()
      ? (stageAi.mecIcRecommendation ?? '').trim()
      : buildMecSection16Paragraph(cleanInputs.icMemoNumber, cleanInputs.icMemoDate);

  const boardMecText =
    manualBoardMec && (stageAi.boardMecRecommendation ?? '').trim()
      ? (stageAi.boardMecRecommendation ?? '').trim()
      : buildBoardSection17Paragraph(cleanInputs.mecMemoNumber, cleanInputs.mecMemoDate);

  const stageSections: Record<StageScrutinySectionKey, string> = {
    mecIcRecommendation: mecIcText,
    boardMecRecommendation: boardMecText,
    sanctionCrossVerifiedSummary: (stageAi.sanctionCrossVerifiedSummary ?? '').trim(),
  };

  return {
    docType,
    icMemo,
    stageInputs: cleanInputs,
    stageSections,
  };
}

