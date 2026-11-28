import React from 'react';
import type { ResolvedICMemo } from '../types/memo';

export interface CarriedStageInsertSection {
  sectionNumber: number;
  heading: string;
  text: string;
}

interface CarriedICMemoBodyProps {
  memo: ResolvedICMemo;
  insertedAfterSec14?: CarriedStageInsertSection[];
  insertedAfterSec15?: CarriedStageInsertSection[];
  particularsSectionNumber?: number;
  termsSectionNumber?: number;
}

const TokenVal: React.FC<{ ph: Record<string, string>; code: string; bold?: boolean }> = ({
  ph,
  code,
  bold = true,
}) => {
  const val = ph[code];
  if (!val || val.trim() === '') {
    return (
      <span className="bg-amber-100 text-amber-900 px-1 rounded font-mono text-[8.5pt] font-semibold">
        {code}
      </span>
    );
  }
  return <span className={bold ? 'font-bold' : ''}>{val}</span>;
};

export const CarriedICMemoBody: React.FC<CarriedICMemoBodyProps> = ({
  memo,
  insertedAfterSec14,
  insertedAfterSec15,
  particularsSectionNumber = 15,
  termsSectionNumber = 16,
}) => {
  const insertedSections = insertedAfterSec14 ?? insertedAfterSec15 ?? [];
  const ph = memo.placeholders;
  const bp = memo.branchProposal;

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

  const hasSec3Data = Boolean(bp?.section3Rows && bp.section3Rows.length > 0);
  const rawSec3Rows = hasSec3Data
    ? bp!.section3Rows
    : [
        { sl: '1', nameOfConcern: 'N/A', bankOrNbfi: '-', natureOfFacility: '-', limit: '-', outstanding: '-', overdueEol: '-', expiryDate: '-', clStatus: '-' },
        { sl: '2', nameOfConcern: '', bankOrNbfi: '-', natureOfFacility: '-', limit: '-', outstanding: '-', overdueEol: '-', expiryDate: '-', clStatus: '-' },
        { sl: '3', nameOfConcern: '', bankOrNbfi: '-', natureOfFacility: '-', limit: '-', outstanding: '-', overdueEol: '-', expiryDate: '-', clStatus: '-' },
      ];
  const hasSec3SubTotal = rawSec3Rows.some(
    (r) => /sub[-\s]*total/i.test(r.sl) || /sub[-\s]*total/i.test(r.nameOfConcern)
  );
  const hasSec3GrandTotal = rawSec3Rows.some(
    (r) => /grand\s*total/i.test(r.sl) || /grand\s*total/i.test(r.nameOfConcern)
  );
  const sec3Dash = hasSec3Data ? '' : '-';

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

  const sec5Rows =
    bp?.section5Rows && bp.section5Rows.length > 0
      ? bp.section5Rows
      : [{ sl: '', typeOfCase: '', caseNo: '', filingDate: '', amount: '', previousDate: '', nextDate: '', presentStatus: '' }];

  const defaultSec6 = [
    { sl: '1', authority: 'IC & CD', lastInspectionDate: '', objectionStatus: '', objections: '', branchReply: '' },
    { sl: '2', authority: 'DBI, Bangladesh Bank', lastInspectionDate: '', objectionStatus: '', objections: '', branchReply: '' },
    { sl: '3', authority: 'DOS, Bangladesh Bank', lastInspectionDate: '', objectionStatus: '', objections: '', branchReply: '' },
    { sl: '4', authority: 'BFIU, Bangladesh Bank', lastInspectionDate: '', objectionStatus: '', objections: '', branchReply: '' },
    { sl: '5', authority: 'BRD, Bangladesh Bank', lastInspectionDate: '', objectionStatus: '', objections: '', branchReply: '' },
    { sl: '6', authority: 'ACC(Anti-Corruption Commission)', lastInspectionDate: '', objectionStatus: '', objections: '', branchReply: '' },
  ];
  const sec6Rows = bp?.section6Rows && bp.section6Rows.length > 0 ? bp.section6Rows : defaultSec6;

  const sec7Primary =
    bp?.section7PrimaryRows && bp.section7PrimaryRows.length > 0
      ? bp.section7PrimaryRows
      : [
          { particulars: 'i) Hypothecation of Stock as on …..', value: '' },
          { particulars: 'ii) Hypothecation of Machinery', value: '' },
          { particulars: 'iii) Assignment of Bills against Work Order', value: '' },
          { particulars: 'iv) Margin held against existing LC & BG liability as on……..', value: '' },
        ];

  const hasSec7CollateralData =
    Boolean(bp?.section7CollateralNote?.trim()) ||
    (bp?.section7CollateralSchedules?.length ?? 0) > 0 ||
    Boolean(bp?.section7CoveragePct?.trim()) ||
    Boolean(
      bp?.section7ValuationRows?.some(
        (r) =>
          r.origBranchMv ||
          r.origBranchFsv ||
          r.origSurvMv ||
          r.origSurvFsv ||
          r.presBranchMv ||
          r.presBranchFsv ||
          r.presSurvMv ||
          r.presSurvFsv ||
          r.presAvMv ||
          r.presAvFsv
      )
    );
  const sec7Schedules = bp?.section7CollateralSchedules ?? [];
  const sec7ValRows = bp?.section7ValuationRows ?? [];

  const sec9Rows =
    bp?.section9Rows && bp.section9Rows.length > 0
      ? bp.section9Rows
      : [
          { sl: '', referenceNo: '', date: '', limit: '', remarks: '' },
          { sl: '', referenceNo: '', date: '', limit: '', remarks: '' },
        ];

  const sp = bp?.section10Particulars;
  const dirRows =
    bp?.section10Directors && bp.section10Directors.length > 0
      ? bp.section10Directors
      : [{ name: '', age: '', education: '', designation: '', sharePct: '', experience: '', netWorth: '' }];
  const includeDirNetWorth = dirRows.some((d) => d.netWorth.trim() !== '');
  const hasBankDirData = Boolean(bp?.section10BankDirectors && bp.section10BankDirectors.length > 0);
  const bankDirRows = bp?.section10BankDirectors ?? [];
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

  const rawJustLines = memo.justificationLines
    ? memo.justificationLines
        .split('\n')
        .map((l) => l.replace(/^(?:[1-5a-c]\s*[.)]\s*)/i, '').trim())
        .filter(Boolean)
    : [];
  const justLine1 = rawJustLines[0] || '';
  const justLine2 = rawJustLines[1] || '';
  const justLine3 = rawJustLines.slice(2).join(' ') || '';

  const sec2LimitCode = ph['#56#']?.trim() ? '#56#' : '#6#';

  return (
    <div className="space-y-3">
      {/* Main Settlement Table */}
      <table className="ic-page1-autofit w-full text-[10pt] border border-dotted border-black tabular-nums">
        <colgroup>
          <col className="w-[12%]" />
          <col className="w-[8%]" />
          <col className="w-[7%]" />
          <col className="w-[21%]" />
          <col className="w-[11%]" />
          <col className="w-[11%]" />
          <col className="w-[11%]" />
          <col className="w-[19%]" />
        </colgroup>
        <thead>
          <tr>
            <th colSpan={8} className="border border-dotted border-black px-1.5 py-0.5 text-left font-bold">
              [Proposal for Full &amp; Final Settlement with Waiver]
            </th>
          </tr>
          <tr>
            <th rowSpan={2} className="border border-dotted border-black px-1.5 py-0.5 text-center">Mode</th>
            <th colSpan={2} className="border border-dotted border-black px-1.5 py-0.5 text-center">Limit</th>
            <th rowSpan={2} className="border border-dotted border-black px-1.5 py-0.5 text-center">Particulars</th>
            <th className="border border-dotted border-black px-1.5 py-0.5 text-center">
              O/S as on <TokenVal ph={ph} code="#68#" />
            </th>
            <th className="border border-dotted border-black px-1.5 py-0.5 text-center">Proposed Waiver</th>
            <th className="border border-dotted border-black px-1.5 py-0.5 text-center">Settlement Amount</th>
            <th rowSpan={2} className="border border-dotted border-black px-1.5 py-0.5 text-center">Remarks</th>
          </tr>
          <tr>
            <th className="border border-dotted border-black px-1 py-0.5 text-center">Original</th>
            <th className="border border-dotted border-black px-1 py-0.5 text-center">RSD</th>
            <th className="border border-dotted border-black px-1 py-0.5 text-center">01</th>
            <th className="border border-dotted border-black px-1 py-0.5 text-center">02</th>
            <th className="border border-dotted border-black px-1 py-0.5 text-center">03(01-02)</th>
          </tr>
        </thead>
        <tbody>
          <tr>
            <td rowSpan={7} className="border border-dotted border-black px-1.5 py-0.5 text-center align-top font-bold">
              <TokenVal ph={ph} code="#5#" />
            </td>
            <td rowSpan={7} className="border border-dotted border-black px-1.5 py-0.5 text-center align-top font-bold">
              <TokenVal ph={ph} code="#6#" />
            </td>
            <td rowSpan={7} className="border border-dotted border-black px-1.5 py-0.5 text-center align-top">
              {bp?.limitRSD || '-'}
            </td>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-[9.5pt]">Principal</td>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">
              <TokenVal ph={ph} code="#7#" />
            </td>
            <td className="border border-dotted border-black px-1.5 py-0.5"></td>
            <td className="border border-dotted border-black px-1.5 py-0.5"></td>
            <td rowSpan={7} className="border border-dotted border-black px-1.5 py-0.5 font-bold align-top leading-snug">
              <div>1)Settlement Deadline:</div>
              <div className="mb-2"><TokenVal ph={ph} code="#28#" /></div>
              <div>2) Break up</div>
              <div>Principal: <TokenVal ph={ph} code="#7#" /></div>
              <div>Charges: <TokenVal ph={ph} code="#8#" /></div>
              <div>COF: <TokenVal ph={ph} code="#31#" /></div>
              <div className="mb-2">Total: <TokenVal ph={ph} code="#32#" /></div>
              <div>3)Security Value:</div>
              <div>MV: <TokenVal ph={ph} code="#33#" /></div>
              <div>FSV: <TokenVal ph={ph} code="#34#" /></div>
            </td>
          </tr>
          <tr>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-[9.5pt]">Charges (Legal &amp; Others)</td>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">
              <TokenVal ph={ph} code="#8#" />
            </td>
            <td className="border border-dotted border-black px-1.5 py-0.5"></td>
            <td className="border border-dotted border-black px-1.5 py-0.5"></td>
          </tr>
          <tr>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-[9.5pt]">Gestation Rent</td>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-center">-</td>
            <td className="border border-dotted border-black px-1.5 py-0.5"></td>
            <td className="border border-dotted border-black px-1.5 py-0.5"></td>
          </tr>
          <tr>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-[9.5pt]">Charged Profit</td>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">
              <TokenVal ph={ph} code="#10#" />
            </td>
            <td className="border border-dotted border-black px-1.5 py-0.5"></td>
            <td className="border border-dotted border-black px-1.5 py-0.5"></td>
          </tr>
          <tr>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-[9.5pt]">Compensation</td>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">
              <TokenVal ph={ph} code="#11#" />
            </td>
            <td className="border border-dotted border-black px-1.5 py-0.5"></td>
            <td className="border border-dotted border-black px-1.5 py-0.5"></td>
          </tr>
          <tr>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-[9.5pt]">Uncharged Compensation</td>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">
              <TokenVal ph={ph} code="#12#" />
            </td>
            <td className="border border-dotted border-black px-1.5 py-0.5"></td>
            <td className="border border-dotted border-black px-1.5 py-0.5"></td>
          </tr>
          <tr>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-[9.5pt]">Uncharged Profit (for T/L)</td>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-center">-</td>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-center">-</td>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-center">-</td>
          </tr>
          <tr>
            <td colSpan={4} className="border border-dotted border-black px-2 py-0.5 font-bold text-center">
              Grand-Total
            </td>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">
              <TokenVal ph={ph} code="#25#" />
            </td>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">
              <TokenVal ph={ph} code="#4#" />
            </td>
            <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">
              <TokenVal ph={ph} code="#27#" />
            </td>
            <td className="border border-dotted border-black px-1.5 py-0.5"></td>
          </tr>
        </tbody>
      </table>

      {/* Down Payment Note */}
      <div className="border border-dotted border-black px-2 py-0.5 text-[10pt] font-bold">
        Note: Information Regarding Down payment (Balance Tk.<TokenVal ph={ph} code="#35#" />{' '}
        Million in A/C: <TokenVal ph={ph} code="#36#" /> on <TokenVal ph={ph} code="#68#" />.)
      </div>

      {/* Key Points */}
      <div className="space-y-1">
        <p className="font-bold underline text-[10pt]">Key Points:</p>
        <p className="text-[10pt]">
          This Memo is placed in conformity with{' '}
          <span className="font-bold">BRPD 1 Circular Letter No. 23 dated 29.06.2026</span> under the following contexts:
        </p>
        <table className="ic-page1-autofit w-full text-[10pt] border border-dotted border-black tabular-nums">
          <colgroup>
            <col className="w-[4%]" />
            <col className="w-[44%]" />
            <col className="w-[12%]" />
            <col className="w-[4%]" />
            <col className="w-[21%]" />
            <col className="w-[15%]" />
          </colgroup>
          <thead>
            <tr>
              <th colSpan={3} className="border border-dotted border-black px-2 py-0.5 text-left">Particulars</th>
              <th colSpan={3} className="border border-dotted border-black px-2 py-0.5 text-left">Waiver recommended by:</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5">a.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Total [Profit+ Charges+ Compensation+ Uncharged Comp.]</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 font-bold">: <TokenVal ph={ph} code="#42#" /></td>
              <td className="border border-dotted border-black px-1.5 py-0.5">d.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Client</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 font-bold">: <TokenVal ph={ph} code="#45#" /></td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5">b.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Cost of Fund [After deducting realized profit &amp; comp.]</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 font-bold">: <TokenVal ph={ph} code="#31#" /></td>
              <td className="border border-dotted border-black px-1.5 py-0.5">e.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Branch</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 font-bold">: <TokenVal ph={ph} code="#45#" /></td>
            </tr>
            <tr>
              <td rowSpan={4} className="border border-dotted border-black px-1.5 py-0.5 align-top">c.</td>
              <td rowSpan={4} className="border border-dotted border-black px-1.5 py-0.5 align-top">Maximum Waiver Considering COF [a-b]</td>
              <td rowSpan={4} className="border border-dotted border-black px-1.5 py-0.5 font-bold align-top">: <TokenVal ph={ph} code="#44#" /></td>
              <td className="border border-dotted border-black px-1.5 py-0.5">f.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">SAMD, HO</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 font-bold">: <TokenVal ph={ph} code="#47#" /></td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5">g.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">HOIC</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">: ……</td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5">h.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">MEC</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">: ……</td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5">i.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">IC &amp; CD</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">: ……</td>
            </tr>
          </tbody>
        </table>
      </div>

      {/* Justification */}
      <div className="space-y-1 text-[10pt]">
        <p className="font-bold underline">Justification of The Proposed Facility:</p>
        <div className="pl-2 space-y-0.5">
          <p>1. {justLine1}</p>
          <p>2. {justLine2}</p>
          <p>3. {justLine3}</p>
          <p>4. Investment was not created against any fraud and forgery.</p>
          <p>5. The client is not a willful defaulter.</p>
        </div>
      </div>

      <p className="font-bold text-[10pt]">
        Previous Board Decision(s) Regarding Rescheduling/Waiver/Written-Off: {bp?.previousBoardDecisions?.trim() || 'Nil'}
      </p>

      {/* Section 1 */}
      <div className="border border-dotted border-black px-2 py-0.5 font-bold text-[10pt]">
        1. Nature of Business:{ph['#54#']?.trim() ? ` ${ph['#54#'].trim()}` : ''}
      </div>

      {/* Section 2 */}
      <div className="space-y-1">
        <p className="font-bold text-[10pt]">
          2. Liability Position of the Clients and Its Sister Concerns with Our Bank as on{' '}
          <TokenVal ph={ph} code="#68#" />:
        </p>
        <table className="ic-page1-autofit w-full text-[10pt] border border-dotted border-black tabular-nums">
          <colgroup>
            <col className="w-[14%]" />
            <col className="w-[17%]" />
            <col className="w-[10%]" />
            <col className="w-[11%]" />
            <col className="w-[11%]" />
            <col className="w-[10%]" />
            <col className="w-[17%]" />
            <col className="w-[10%]" />
          </colgroup>
          <thead>
            <tr>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Name of the Concern</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Mode of Investment</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Limit</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Outstanding</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Validity</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Overdue</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Recovery in existing deals [Mode wise]</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Remarks</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td rowSpan={2} className="border border-dotted border-black px-1.5 py-0.5 font-bold align-top">
                <TokenVal ph={ph} code="#2#" />
              </td>
              <td className="border border-dotted border-black px-1.5 py-0.5 font-bold">
                <div><TokenVal ph={ph} code="#55#" /></div>
                <div>Funded</div>
              </td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold"><TokenVal ph={ph} code={sec2LimitCode} /></td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold"><TokenVal ph={ph} code="#25#" /></td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold"><TokenVal ph={ph} code="#58#" /></td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold"><TokenVal ph={ph} code="#59#" /></td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold"><TokenVal ph={ph} code="#60#" /></td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{bp?.sec2Remarks || ''}</td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5">Non Funded</td>
              <td className="border border-dotted border-black px-1.5 py-0.5"></td>
              <td className="border border-dotted border-black px-1.5 py-0.5"></td>
              <td className="border border-dotted border-black px-1.5 py-0.5"></td>
              <td className="border border-dotted border-black px-1.5 py-0.5"></td>
              <td className="border border-dotted border-black px-1.5 py-0.5"></td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{memo.sec2NonFundedNote || ''}</td>
            </tr>
            <tr>
              <td colSpan={2} className="border border-dotted border-black px-1.5 py-0.5 font-bold text-right">Total</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold"><TokenVal ph={ph} code={sec2LimitCode} /></td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold"><TokenVal ph={ph} code="#25#" /></td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center"></td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold"><TokenVal ph={ph} code="#59#" /></td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold"><TokenVal ph={ph} code="#60#" /></td>
              <td className="border border-dotted border-black px-1.5 py-0.5"></td>
            </tr>
          </tbody>
        </table>
      </div>

      {/* Section 3 */}
      <div className="space-y-1">
        <p className="font-bold text-[10pt]">
          <span className="underline">3. Liability of the Client &amp; Its Sister/Allied Concerns with Other Units of SIB:</span>{' '}
          as on {bp?.section3AsOnDate?.trim() || '…….'}
        </p>
        <table className="w-full table-fixed text-[9.5pt] border border-dotted border-black tabular-nums">
          <colgroup>
            <col className="w-[5%]" />
            <col className="w-[13%]" />
            <col className="w-[17%]" />
            <col className="w-[11%]" />
            <col className="w-[8%]" />
            <col className="w-[17%]" />
            <col className="w-[11%]" />
            <col className="w-[10%]" />
            <col className="w-[8%]" />
          </colgroup>
          <thead>
            <tr>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">SL</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Name of Concern</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Name of the Banks/NBFIs</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Nature of Facility</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Limit</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Outstanding with profit/Interest</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Overdue/EOL</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Expiry Date</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">CL Status</th>
            </tr>
          </thead>
          <tbody>
            {rawSec3Rows.map((r, i) => (
              <tr key={i}>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.sl}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.nameOfConcern}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.bankOrNbfi}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.natureOfFacility}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.limit}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.outstanding}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.overdueEol}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.expiryDate}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.clStatus}</td>
              </tr>
            ))}
            {!hasSec3SubTotal && (
              <tr>
                <td colSpan={4} className="border border-dotted border-black px-1 py-0.5 font-bold text-center">Sub-Total</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{sec3Dash}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{sec3Dash}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{sec3Dash}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{sec3Dash}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{sec3Dash}</td>
              </tr>
            )}
            {!hasSec3GrandTotal && (
              <tr>
                <td colSpan={4} className="border border-dotted border-black px-1 py-0.5 font-bold text-center">Grand Total</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{sec3Dash}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{sec3Dash}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{sec3Dash}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{sec3Dash}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{sec3Dash}</td>
              </tr>
            )}
          </tbody>
        </table>
      </div>

      {/* Section 4 */}
      <div className="space-y-1">
        <p className="font-bold text-[10pt]">
          <span className="underline">4. CIB Status:</span> Report dated {ph['#62#']?.trim() || '……..'} shows:
        </p>
        <table className="w-full table-fixed text-[10pt] border border-dotted border-black tabular-nums">
          <colgroup>
            <col className="w-[18%]" />
            <col className="w-[13%]" />
            <col className="w-[13%]" />
            <col className="w-[13%]" />
            <col className="w-[13%]" />
            <col className="w-[30%]" />
          </colgroup>
          <thead>
            <tr>
              <th rowSpan={2} className="border border-dotted border-black px-1 py-0.5 text-left">STATUS</th>
              <th colSpan={2} className="border border-dotted border-black px-1 py-0.5 text-center">With Union Bank Unit</th>
              <th colSpan={2} className="border border-dotted border-black px-1 py-0.5 text-center">With Other Bank</th>
              <th rowSpan={2} className="border border-dotted border-black px-1 py-0.5 text-center">Remarks<br />(Pls. give concern wise Breakup)</th>
            </tr>
            <tr>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Borrower</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Guarantor</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Borrower</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Guarantor</th>
            </tr>
          </thead>
          <tbody>
            {sec4Rows.map((r, i) => (
              <tr key={i} className={/TOTAL/i.test(r.status) ? 'font-bold' : ''}>
                <td className="border border-dotted border-black px-1.5 py-0.5">{r.status}</td>
                <td className="border border-dotted border-black px-1.5 py-0.5 text-center">{r.unitBorrower}</td>
                <td className="border border-dotted border-black px-1.5 py-0.5 text-center">{r.unitGuarantor}</td>
                <td className="border border-dotted border-black px-1.5 py-0.5 text-center">{r.otherBorrower}</td>
                <td className="border border-dotted border-black px-1.5 py-0.5 text-center">{r.otherGuarantor}</td>
                <td className="border border-dotted border-black px-1.5 py-0.5">{r.remarks}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Section 5 */}
      <div className="space-y-1">
        <p className="font-bold text-[10pt]">
          <span className="underline">5. Legal Action Status as on Memo Date:</span> {bp?.section5StatusNote || ''}
        </p>
        <table className="w-full table-fixed text-[9.5pt] border border-dotted border-black tabular-nums">
          <colgroup>
            <col className="w-[5%]" />
            <col className="w-[16%]" />
            <col className="w-[13%]" />
            <col className="w-[12%]" />
            <col className="w-[12%]" />
            <col className="w-[12%]" />
            <col className="w-[12%]" />
            <col className="w-[18%]" />
          </colgroup>
          <thead>
            <tr>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Sl</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-left">Type of Case</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-left">Case No.</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Filling date</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Amount</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Previous date</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Next date</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-left">Present status</th>
            </tr>
          </thead>
          <tbody>
            {sec5Rows.map((r, i) => (
              <tr key={i}>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.sl}</td>
                <td className="border border-dotted border-black px-1 py-0.5">{r.typeOfCase}</td>
                <td className="border border-dotted border-black px-1 py-0.5">{r.caseNo}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.filingDate}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.amount}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.previousDate}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.nextDate}</td>
                <td className="border border-dotted border-black px-1 py-0.5">{r.presentStatus}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Section 6 */}
      <div className="space-y-1">
        <p className="font-bold text-[10pt]">
          <span className="underline">6. Audit, Compliance and Regulatory Authority Related Status:</span>{' '}
          {bp?.section6StatusNote || ''}
        </p>
        <table className="w-full table-fixed text-[9.5pt] border border-dotted border-black">
          <colgroup>
            <col className="w-[5%]" />
            <col className="w-[24%]" />
            <col className="w-[18%]" />
            <col className="w-[15%]" />
            <col className="w-[19%]" />
            <col className="w-[19%]" />
          </colgroup>
          <thead>
            <tr>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Sl</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-left">Name of the Authority</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Last Inspection /Report Date</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Objection Status</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-left">Objections (If yes)</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-left">Branch Reply/ Current Position</th>
            </tr>
          </thead>
          <tbody>
            {sec6Rows.map((r, i) => (
              <tr key={i}>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.sl}</td>
                <td className="border border-dotted border-black px-1 py-0.5">{r.authority}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.lastInspectionDate}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.objectionStatus}</td>
                <td className="border border-dotted border-black px-1 py-0.5">{r.objections}</td>
                <td className="border border-dotted border-black px-1 py-0.5">{r.branchReply}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Section 7 */}
      <div className="space-y-1.5 text-[10pt]">
        <p className="font-bold underline">7. Security:</p>
        <p className="font-bold pl-2">
          (i) <span className="underline">Primary:</span> {bp?.section7PrimaryNote || ''}
        </p>
        <table className="w-full table-fixed text-[10pt] border border-dotted border-black tabular-nums">
          <colgroup>
            <col className="w-[75%]" />
            <col className="w-[25%]" />
          </colgroup>
          <thead>
            <tr>
              <th className="border border-dotted border-black px-2 py-0.5 text-center">Particulars</th>
              <th className="border border-dotted border-black px-2 py-0.5 text-center">Value</th>
            </tr>
          </thead>
          <tbody>
            {sec7Primary.map((r, i) => (
              <tr key={i}>
                <td className="border border-dotted border-black px-2 py-0.5">{r.particulars}</td>
                <td className="border border-dotted border-black px-2 py-0.5 text-center">{r.value}</td>
              </tr>
            ))}
            <tr className="font-bold">
              <td className="border border-dotted border-black px-2 py-0.5 text-center">Total value of primary security</td>
              <td className="border border-dotted border-black px-2 py-0.5 text-center">{bp?.section7PrimaryTotal || ''}</td>
            </tr>
          </tbody>
        </table>

        <p className="font-bold pl-2">
          (ii) <span className="underline">Collateral:</span> {bp?.section7CollateralNote || ''}
        </p>
        {hasSec7CollateralData && (
          <>
            {sec7Schedules.length > 0 && (
              <div className="pl-2 space-y-0.5 text-[10pt]">
                {sec7Schedules.map((s, i) => (
                  <p key={i}>{s}</p>
                ))}
              </div>
            )}
            {sec7ValRows.length > 0 && (
              <table className="w-full table-fixed text-[9pt] border border-dotted border-black tabular-nums">
                <colgroup>
                  <col className="w-[13%]" />
                  <col className="w-[8.7%]" />
                  <col className="w-[8.7%]" />
                  <col className="w-[8.7%]" />
                  <col className="w-[8.7%]" />
                  <col className="w-[8.7%]" />
                  <col className="w-[8.7%]" />
                  <col className="w-[8.7%]" />
                  <col className="w-[8.7%]" />
                  <col className="w-[8.7%]" />
                  <col className="w-[8.7%]" />
                </colgroup>
                <thead>
                  <tr>
                    <th rowSpan={2} className="border border-dotted border-black px-1 py-1 text-center">Schedule</th>
                    <th colSpan={2} className="border border-dotted border-black px-1 py-0.5 text-center">Orig. Branch</th>
                    <th colSpan={2} className="border border-dotted border-black px-1 py-0.5 text-center">Orig. Surveyor</th>
                    <th colSpan={2} className="border border-dotted border-black px-1 py-0.5 text-center">Pres. Branch</th>
                    <th colSpan={2} className="border border-dotted border-black px-1 py-0.5 text-center">Pres. Surveyor</th>
                    <th colSpan={2} className="border border-dotted border-black px-1 py-0.5 text-center">Pres. AV Cell</th>
                  </tr>
                  <tr>
                    <th className="border border-dotted border-black px-1 py-0.5 text-center">MV</th>
                    <th className="border border-dotted border-black px-1 py-0.5 text-center">FSV</th>
                    <th className="border border-dotted border-black px-1 py-0.5 text-center">MV</th>
                    <th className="border border-dotted border-black px-1 py-0.5 text-center">FSV</th>
                    <th className="border border-dotted border-black px-1 py-0.5 text-center">MV</th>
                    <th className="border border-dotted border-black px-1 py-0.5 text-center">FSV</th>
                    <th className="border border-dotted border-black px-1 py-0.5 text-center">MV</th>
                    <th className="border border-dotted border-black px-1 py-0.5 text-center">FSV</th>
                    <th className="border border-dotted border-black px-1 py-0.5 text-center">MV</th>
                    <th className="border border-dotted border-black px-1 py-0.5 text-center">FSV</th>
                  </tr>
                </thead>
                <tbody>
                  {sec7ValRows.map((r, i) => (
                    <tr key={i} className={/Grand/i.test(r.schedule) ? 'font-bold' : ''}>
                      <td className="border border-dotted border-black px-1 py-0.5">{r.schedule}</td>
                      <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.origBranchMv}</td>
                      <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.origBranchFsv}</td>
                      <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.origSurvMv}</td>
                      <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.origSurvFsv}</td>
                      <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.presBranchMv}</td>
                      <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.presBranchFsv}</td>
                      <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.presSurvMv}</td>
                      <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.presSurvFsv}</td>
                      <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.presAvMv}</td>
                      <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.presAvFsv}</td>
                    </tr>
                  ))}
                  <tr>
                    <td colSpan={11} className="border border-dotted border-black px-2 py-0.5 text-center font-bold">
                      Outstanding to Lowest Security value Coverage (%): {bp?.section7CoveragePct || '—'}
                    </td>
                  </tr>
                </tbody>
              </table>
            )}
          </>
        )}

        <p className="font-bold pl-2">(iii) Others:</p>
        <div className="pl-8 font-bold space-y-0.5">
          <p>a. Usual Charge documents.</p>
          <p>b. Acceptance of Branch Sanction by the Client.</p>
          {memo.sec7OthersNote && (
            <p className="font-normal whitespace-pre-line">{memo.sec7OthersNote}</p>
          )}
        </div>
      </div>

      {/* Section 8 */}
      <div className="space-y-1 text-[10pt]">
        <p className="font-bold underline">8. Source of Repayment:</p>
        <p className="whitespace-pre-line">{memo.sourceOfRepayment || '—'}</p>
      </div>

      {/* Section 9 */}
      <div className="space-y-1">
        <p className="font-bold underline text-[10pt]">9. Sequence of Head Office Sanction(S):</p>
        <table className="w-full table-fixed text-[10pt] border border-dotted border-black tabular-nums">
          <colgroup>
            <col className="w-[7%]" />
            <col className="w-[36%]" />
            <col className="w-[16%]" />
            <col className="w-[15%]" />
            <col className="w-[26%]" />
          </colgroup>
          <thead>
            <tr>
              <th className="border border-dotted border-black px-1.5 py-0.5 text-center">SL</th>
              <th className="border border-dotted border-black px-1.5 py-0.5 text-left">HO Sanction Reference No.</th>
              <th className="border border-dotted border-black px-1.5 py-0.5 text-center">Date</th>
              <th className="border border-dotted border-black px-1.5 py-0.5 text-center">Limit</th>
              <th className="border border-dotted border-black px-1.5 py-0.5 text-left">Remarks</th>
            </tr>
          </thead>
          <tbody>
            {sec9Rows.map((r, i) => (
              <tr key={i}>
                <td className="border border-dotted border-black px-1.5 py-0.5 text-center">{r.sl}</td>
                <td className="border border-dotted border-black px-1.5 py-0.5">{r.referenceNo}</td>
                <td className="border border-dotted border-black px-1.5 py-0.5 text-center">{r.date}</td>
                <td className="border border-dotted border-black px-1.5 py-0.5 text-center">{r.limit}</td>
                <td className="border border-dotted border-black px-1.5 py-0.5">{r.remarks}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Section 10 */}
      <div className="space-y-2">
        <p className="font-bold underline text-[10pt]">10. Brief Particulars of the Client:</p>
        <table className="w-full table-fixed text-[10pt] border border-dotted border-black">
          <colgroup>
            <col className="w-[6%]" />
            <col className="w-[37%]" />
            <col className="w-[4%]" />
            <col className="w-[53%]" />
          </colgroup>
          <tbody>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">01</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Name of the Client</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">:</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{sp?.nameOfClient || ''}</td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">02</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Unique Customer ID</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">:</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{sp?.uniqueCustomerId || ''}</td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">03</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">AWCD/MSD Account with opening date</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">:</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{sp?.awcdMsdAccount || ''}</td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">04</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Business Type/Nature</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">:</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{sp?.businessTypeNature || ''}</td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">05</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Business Management Type</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">:</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{sp?.businessManagementType || ''}</td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">06</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Client Type</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">:</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{sp?.clientType || ''}</td>
            </tr>
            <tr>
              <td rowSpan={2} className="border border-dotted border-black px-1.5 py-0.5 text-center align-middle">07</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Key Person with Phone No.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">:</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{sp?.keyPersonPhone || ''}</td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5">Address</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">:</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{sp?.address || ''}</td>
            </tr>
            <tr>
              <td rowSpan={2} className="border border-dotted border-black px-1.5 py-0.5 text-center align-middle">08</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Office/Business Address</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">:</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{sp?.officeBusinessAddress || ''}</td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5">Factory Address</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">:</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{sp?.factoryAddress || ''}</td>
            </tr>
            {[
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
            ].map(([idx, label, val]) => (
              <tr key={idx}>
                <td className="border border-dotted border-black px-1.5 py-0.5 text-center">{idx}</td>
                <td className="border border-dotted border-black px-1.5 py-0.5">{label}</td>
                <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">:</td>
                <td className="border border-dotted border-black px-1.5 py-0.5">{val}</td>
              </tr>
            ))}
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">20</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">
                1<sup>st</sup> Disbursement Manager
              </td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">:</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{sp?.firstDisbursementManager || ''}</td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">21</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">First Date of Classification with Status</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center font-bold">
                {sp?.firstDateOfClassification ? ':' : ''}
              </td>
              <td className="border border-dotted border-black px-1.5 py-0.5">{sp?.firstDateOfClassification || ''}</td>
            </tr>
          </tbody>
        </table>

        <p className="font-bold underline text-[10pt]">•  Particular of the ✓Proprietor/Partner/Directors:</p>
        <table className="w-full table-fixed text-[9.5pt] border border-dotted border-black tabular-nums">
          {includeDirNetWorth ? (
            <colgroup>
              <col className="w-[24%]" />
              <col className="w-[8%]" />
              <col className="w-[15%]" />
              <col className="w-[16%]" />
              <col className="w-[11%]" />
              <col className="w-[14%]" />
              <col className="w-[12%]" />
            </colgroup>
          ) : (
            <colgroup>
              <col className="w-[28%]" />
              <col className="w-[9%]" />
              <col className="w-[17%]" />
              <col className="w-[17%]" />
              <col className="w-[13%]" />
              <col className="w-[16%]" />
            </colgroup>
          )}
          <thead>
            <tr>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Name of the Proprietor</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Age</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Education</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Designation</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Share (%)</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Experience</th>
              {includeDirNetWorth && (
                <th className="border border-dotted border-black px-1 py-0.5 text-center">Net worth</th>
              )}
            </tr>
          </thead>
          <tbody>
            {dirRows.map((d, i) => (
              <tr key={i}>
                <td className="border border-dotted border-black px-1 py-0.5">{d.name}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{d.age}</td>
                <td className="border border-dotted border-black px-1 py-0.5">{d.education}</td>
                <td className="border border-dotted border-black px-1 py-0.5">{d.designation}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{d.sharePct}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{d.experience}</td>
                {includeDirNetWorth && (
                  <td className="border border-dotted border-black px-1 py-0.5 text-center">{d.netWorth}</td>
                )}
              </tr>
            ))}
          </tbody>
        </table>

        <p className="font-bold underline text-[10pt]">•  Remarks: Director of any Bank/ FI/ Insurance company:</p>
        <table className="w-full table-fixed text-[9.5pt] border border-dotted border-black tabular-nums">
          <colgroup>
            <col className="w-[22%]" />
            <col className="w-[22%]" />
            <col className="w-[18%]" />
            <col className="w-[19%]" />
            <col className="w-[19%]" />
          </colgroup>
          <thead>
            <tr>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Name of the Director</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Name of the bank/NBFIs</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Designation/Position</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Percentage of Shares</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Number of Shares</th>
            </tr>
          </thead>
          <tbody>
            {hasBankDirData ? (
              bankDirRows.map((d, i) => (
                <tr key={i}>
                  <td className="border border-dotted border-black px-1 py-0.5">{d.name}</td>
                  <td className="border border-dotted border-black px-1 py-0.5">{d.bankNbfi}</td>
                  <td className="border border-dotted border-black px-1 py-0.5">{d.designation}</td>
                  <td className="border border-dotted border-black px-1 py-0.5 text-center">{d.sharePct}</td>
                  <td className="border border-dotted border-black px-1 py-0.5 text-center">{d.numShares}</td>
                </tr>
              ))
            ) : (
              <>
                <tr>
                  <td className="border border-dotted border-black px-1 py-0.5 text-center">-</td>
                  <td rowSpan={2} className="border border-dotted border-black px-1 py-0.5 text-center align-middle">
                    N/A
                  </td>
                  <td className="border border-dotted border-black px-1 py-0.5 text-center">-</td>
                  <td className="border border-dotted border-black px-1 py-0.5 text-center">-</td>
                  <td className="border border-dotted border-black px-1 py-0.5 text-center">-</td>
                </tr>
                <tr>
                  <td className="border border-dotted border-black px-1 py-0.5 text-center">-</td>
                  <td className="border border-dotted border-black px-1 py-0.5 text-center">-</td>
                  <td className="border border-dotted border-black px-1 py-0.5 text-center">-</td>
                  <td className="border border-dotted border-black px-1 py-0.5 text-center">-</td>
                </tr>
              </>
            )}
          </tbody>
        </table>
      </div>

      {/* Section 11 */}
      <div className="space-y-1">
        <p className="font-bold underline text-[10pt]">11. Financials of The Client:</p>
        <table className="w-full table-fixed text-[10pt] border border-dotted border-black tabular-nums">
          <colgroup>
            <col className="w-[10%]" />
            <col className="w-[15%]" />
            <col className="w-[15%]" />
            <col className="w-[15%]" />
            <col className="w-[15%]" />
            <col className="w-[15%]" />
            <col className="w-[15%]" />
          </colgroup>
          <thead>
            <tr>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Year</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Gross Sales</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Gross Profit</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Net Profit</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Total Asset</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Total liabilities</th>
              <th className="border border-dotted border-black px-1 py-0.5 text-center">Net Worth</th>
            </tr>
          </thead>
          <tbody>
            {finRows.map((r, i) => (
              <tr key={i}>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.year}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.grossSales}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.grossProfit}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.netProfit}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.totalAsset}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.totalLiabilities}</td>
                <td className="border border-dotted border-black px-1 py-0.5 text-center">{r.netWorth}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Sections 12–14 (+ Stage Inserted Sections) */}
      <div className="space-y-1.5 text-[10pt]">
        <div>
          <p>
            <span className="font-bold underline">12. Recommendation of The Branch:</span>
            {(ph['#64#']?.trim() || ph['#65#']?.trim()) && (
              <>
                {' '}The Branch Recommended the following vide Proposal Ref: <TokenVal ph={ph} code="#64#" /> dated{' '}
                <TokenVal ph={ph} code="#65#" />
              </>
            )}
          </p>
          {memo.sec13BranchRecommendation && (
            <p className="pl-4 whitespace-pre-line">{memo.sec13BranchRecommendation}</p>
          )}
        </div>
        <div>
          <p>
            <span className="font-bold underline">13. Branch Visit Report:</span>
            {memo.branchVisitReport ? ` ${memo.branchVisitReport}` : ''}
          </p>
        </div>
        <div>
          <p className="font-bold underline">14. Observation and Recommendation of SAMD:</p>
          {memo.samdObservation && <div className="pl-4 whitespace-pre-line">{memo.samdObservation}</div>}
        </div>
        {memo.clientPrayer && memo.clientPrayer.trim() && (
          <div>
            <p>
              <span className="font-bold underline">Contents of the Client’s Prayer:</span>{' '}
              <span className="whitespace-pre-line">{memo.clientPrayer.trim()}</span>
            </p>
          </div>
        )}
        {memo.sec14IccdRecommendation &&
          memo.sec14IccdRecommendation.trim() &&
          !/^n\/a$/i.test(memo.sec14IccdRecommendation.trim()) && (
            <div>
              <p>
                <span className="font-bold underline">Recommendation of Internal Control &amp; Compliance Division:</span>{' '}
                <span className="whitespace-pre-line">{memo.sec14IccdRecommendation.trim()}</span>
              </p>
            </div>
          )}
        {insertedSections.map((sec) => (
          <div key={`${sec.sectionNumber}-${sec.heading}`}>
            <p className="font-bold underline">
              {sec.sectionNumber}. {sec.heading}:
            </p>
            <div className="pl-4 whitespace-pre-line">{sec.text || '—'}</div>
          </div>
        ))}
      </div>

      {/* Section 15 (or 16/17 in MEC/Board) */}
      <div className="space-y-1">
        <p className="font-bold underline text-[10pt]">
          {particularsSectionNumber}. Particulars of the facility:
        </p>
        <table className="w-full table-fixed text-[10pt] border border-dotted border-black">
          <colgroup>
            <col className="w-[5%]" />
            <col className="w-[24%]" />
            <col className="w-[71%]" />
          </colgroup>
          <tbody>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">1.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Facility</td>
              <td className="border border-dotted border-black px-1.5 py-0.5 font-bold">
                Exit with Waiver under BRPD 1 Circular Letter No. 23 dated 29.06.2026
              </td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">2.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Outstanding</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">
                Tk. <TokenVal ph={ph} code="#25#" bold={false} /> million as on <TokenVal ph={ph} code="#68#" bold={false} />.
              </td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">3.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Down Payment</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">
                Down-payment of Tk. <TokenVal ph={ph} code="#35#" bold={false} /> Million is kept in A/C{' '}
                <TokenVal ph={ph} code="#36#" bold={false} />
              </td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">4.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Waiver</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">
                Tk. <TokenVal ph={ph} code="#4#" bold={false} /> million as on <TokenVal ph={ph} code="#68#" bold={false} />
              </td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">5.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Settlement/Exit amount</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">
                Tk. <TokenVal ph={ph} code="#27#" bold={false} /> Million as on <TokenVal ph={ph} code="#68#" bold={false} />
              </td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">6.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Settlement period</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">
                <TokenVal ph={ph} code="#28#" bold={false} />
              </td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">7.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Profit/Rent rate</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Without charging further profit.</td>
            </tr>
            <tr>
              <td className="border border-dotted border-black px-1.5 py-0.5 text-center">8.</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Repayment Method</td>
              <td className="border border-dotted border-black px-1.5 py-0.5">Lump sum.</td>
            </tr>
          </tbody>
        </table>
      </div>

      {/* Section 16 (or 17/18 in MEC/Board) */}
      <div className="space-y-1 text-[10pt]">
        <p className="font-bold underline">
          {termsSectionNumber}.Special Term(s) &amp; Condition(s):
        </p>
        <p className="pl-4">
          If the proposal approved, the branch is advised to comply the following special terms and conditions:
        </p>
        <ol className="pl-8 space-y-1 list-none leading-snug text-[9.5pt]">
          <li className="flex gap-2">
            <span className="shrink-0 w-7">i.</span>
            <span>The final settlement amount will be determined at the date of execution of settlement considering up to date liability position.</span>
          </li>
          <li className="flex gap-2">
            <span className="shrink-0 w-7">ii.</span>
            <span>The Branch must ensure adjustment of all non-funded liabilities (L/C, Bank Guarantee, Credit Card etc.) before allowing final redemption of the mortgaged collateral security(s). The Branch must also ensure that any encashable security (Margin for Bank Guarantee, L/C, MTDR, Scheme deposit in the name of the client) including collateral is properly mentioned in the proposal. If any encashable security (Margin for Bank Guarantee, L/C, MTDR, Scheme deposit in the name of the client) is found not mentioned in the proposal and later encashed in favor of the client, the Manager will be held responsible.</span>
          </li>
          <li className="flex gap-2">
            <span className="shrink-0 w-7">iii.</span>
            <span>Branch should be utmost sincere to protect bank interest in the course of execution partial redemption.</span>
          </li>
          <li className="flex gap-2">
            <span className="shrink-0 w-7">iv.</span>
            <span>The client shall settle the approved settlement amount in full from its own source within 7 days from receiving the sanction advice.</span>
          </li>
          <li className="flex gap-2">
            <span className="shrink-0 w-7">v.</span>
            <span>No portion of the principal amount and Other Govt. Charges/Taxes shall be waived.</span>
          </li>
          <li className="flex gap-2">
            <span className="shrink-0 w-7">vi.</span>
            <span>The waiver shall be effective only upon realization of the full approved settlement amount within the stipulated period.</span>
          </li>
          <li className="flex gap-2">
            <span className="shrink-0 w-7">vii.</span>
            <span>Accrued Compensation/unapplied profit up to final adjustment shall be dealt with as per sanction terms and Bangladesh Bank instructions.</span>
          </li>
          <li className="flex gap-2">
            <span className="shrink-0 w-7">viii.</span>
            <span>The branch shall ensure recovery of legal costs, excise duties, etc. from the client’s account. No NOC shall be issued until full realization of all such dues.</span>
          </li>
          <li className="flex gap-2">
            <span className="shrink-0 w-7">ix.</span>
            <span>If the customer fails to repay the dues within the stipulated time, the bank will take necessary legal action to recover the investment outstanding.</span>
          </li>
          <li className="flex gap-2">
            <span className="shrink-0 w-7">x.</span>
            <span>In the event of failure to settle the outstanding liability as per the sanctioned terms, the waiver facility shall cease to be effective, and recovery shall continue in accordance with the applicable rules, regulations, and policies of the Bank.</span>
          </li>
          <li className="flex gap-2">
            <span className="shrink-0 w-7">xi.</span>
            <span>The approval shall be effective subject to the branch’s compliance with all applicable regulatory norms, including directives of Bangladesh Bank and guidelines, circulars, letters, and instructions issued by Union Bank Unit of Sammilito Islami Bank PLC from time to time.</span>
          </li>
          <li className="flex gap-2">
            <span className="shrink-0 w-7">xii.</span>
            <span>The Branch shall complete all necessary accounting, classification, documentation and compliance formalities after full settlement of the liability.</span>
          </li>
          <li className="flex gap-2">
            <span className="shrink-0 w-7">xiii.</span>
            <span>The exit formalities shall be completed under the guidance of the FAD, ICT, and CIB cell under IAD division of Union Bank Unit of Sammilito Islami Bank PLC</span>
          </li>
          <li className="flex gap-2">
            <span className="shrink-0 w-7">xiv.</span>
            <span>The branch shall release the original title deed and other property-related documents only after full settlement of all investment and other liabilities with the branch and any other branches of Union Bank Unit of Sammilito Islami Bank PLC.</span>
          </li>
        </ol>
      </div>
    </div>
  );
};
