import { PDFDocument, PDFFont, PDFPage, rgb, StandardFonts } from 'pdf-lib';
import {
  AUSTRALIAN_STATES,
  LEGAL_DOCUMENT_CATALOG
} from '../../../common/constants/onboardingConstants';
import {
  formatAbn,
  formatAud,
  formatAustralianDate,
  sanitizeSharePointName
} from '../../../common/utils/validationUtils';
import {
  ICompanySettings,
  IEmployeePrefillData,
  IGeneratedPdfFile,
  ILifecyclePackInput
} from '../models/IOnboardingModels';

const PAGE_WIDTH = 595.28; // A4 width in pt
const PAGE_HEIGHT = 841.89; // A4 height in pt
const MARGIN_X = 50;
const MARGIN_TOP = 55;
const MARGIN_BOTTOM = 55;
const CONTENT_WIDTH = PAGE_WIDTH - MARGIN_X * 2;

const COLOR_NAVY = rgb(0.08, 0.16, 0.30);
const COLOR_TEAL = rgb(0.0, 0.45, 0.48);
const COLOR_TEXT = rgb(0.15, 0.15, 0.18);
const COLOR_MUTED = rgb(0.42, 0.44, 0.48);
const COLOR_BORDER = rgb(0.82, 0.85, 0.88);
const COLOR_BG_LIGHT = rgb(0.95, 0.97, 0.98);

/**
 * Ensures text is safe for pdf-lib StandardFonts (WinAnsi encoding).
 */
function toWinAnsiSafe(text: string): string {
  return (text || '')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/[\u2013\u2014]/g, '-')
    .replace(/\u2022/g, '*')
    .replace(/[^\x20-\x7E\xA0-\xFF\n]/g, ' ');
}

class PdfDocBuilder {
  private _doc: PDFDocument;
  private _fontRegular: PDFFont;
  private _fontBold: PDFFont;
  private _page: PDFPage;
  private _cursorY: number;
  private _docTitle: string;
  private _envelopeId: string;

  private constructor(
    doc: PDFDocument,
    fontRegular: PDFFont,
    fontBold: PDFFont,
    docTitle: string,
    envelopeId: string
  ) {
    this._doc = doc;
    this._fontRegular = fontRegular;
    this._fontBold = fontBold;
    this._docTitle = toWinAnsiSafe(docTitle);
    this._envelopeId = toWinAnsiSafe(envelopeId);
    this._page = this._doc.addPage([PAGE_WIDTH, PAGE_HEIGHT]);
    this._cursorY = PAGE_HEIGHT - MARGIN_TOP;
  }

  public static async create(docTitle: string, envelopeId: string): Promise<PdfDocBuilder> {
    const doc = await PDFDocument.create();
    const fontRegular = await doc.embedFont(StandardFonts.Helvetica);
    const fontBold = await doc.embedFont(StandardFonts.HelveticaBold);
    return new PdfDocBuilder(doc, fontRegular, fontBold, docTitle, envelopeId);
  }

  private _ensureSpace(neededHeight: number): void {
    if (this._cursorY - neededHeight < MARGIN_BOTTOM) {
      this._page = this._doc.addPage([PAGE_WIDTH, PAGE_HEIGHT]);
      this._cursorY = PAGE_HEIGHT - MARGIN_TOP;
    }
  }

  private _wrapLines(text: string, font: PDFFont, size: number, maxWidth: number): string[] {
    const safe = toWinAnsiSafe(text);
    const paragraphs = safe.split('\n');
    const lines: string[] = [];

    for (const para of paragraphs) {
      const words = para.split(/\s+/).filter(Boolean);
      if (words.length === 0) {
        lines.push('');
        continue;
      }

      let current = words[0];
      for (let i = 1; i < words.length; i++) {
        const candidate = `${current} ${words[i]}`;
        if (font.widthOfTextAtSize(candidate, size) <= maxWidth) {
          current = candidate;
        } else {
          lines.push(current);
          current = words[i];
        }
      }
      lines.push(current);
    }

    return lines;
  }

  public addHeaderBanner(companyName: string, abn: string, subtitle: string): void {
    const bannerHeight = 64;
    this._page.drawRectangle({
      x: 0,
      y: PAGE_HEIGHT - bannerHeight,
      width: PAGE_WIDTH,
      height: bannerHeight,
      color: COLOR_NAVY
    });

    this._page.drawText(toWinAnsiSafe(companyName || 'Employer Organisation'), {
      x: MARGIN_X,
      y: PAGE_HEIGHT - 26,
      size: 13,
      font: this._fontBold,
      color: rgb(1, 1, 1)
    });

    this._page.drawText(toWinAnsiSafe(`ABN: ${formatAbn(abn || 'Not Provided')}   |   ${subtitle}`), {
      x: MARGIN_X,
      y: PAGE_HEIGHT - 44,
      size: 9,
      font: this._fontRegular,
      color: rgb(0.82, 0.88, 0.94)
    });

    this._cursorY = PAGE_HEIGHT - bannerHeight - 28;
  }

  public addTitle(title: string, badge?: string): void {
    this._ensureSpace(50);
    if (badge) {
      this._page.drawText(toWinAnsiSafe(badge.toUpperCase()), {
        x: MARGIN_X,
        y: this._cursorY,
        size: 8.5,
        font: this._fontBold,
        color: COLOR_TEAL
      });
      this._cursorY -= 16;
    }

    const lines = this._wrapLines(title, this._fontBold, 16, CONTENT_WIDTH);
    for (const line of lines) {
      this._page.drawText(line, {
        x: MARGIN_X,
        y: this._cursorY,
        size: 16,
        font: this._fontBold,
        color: COLOR_NAVY
      });
      this._cursorY -= 21;
    }

    this._page.drawLine({
      start: { x: MARGIN_X, y: this._cursorY + 4 },
      end: { x: PAGE_WIDTH - MARGIN_X, y: this._cursorY + 4 },
      thickness: 1.2,
      color: COLOR_TEAL
    });
    this._cursorY -= 14;
  }

  public addSectionHeading(heading: string): void {
    this._ensureSpace(28);
    this._cursorY -= 6;
    this._page.drawText(toWinAnsiSafe(heading), {
      x: MARGIN_X,
      y: this._cursorY,
      size: 11.5,
      font: this._fontBold,
      color: COLOR_NAVY
    });
    this._cursorY -= 16;
  }

  public addParagraph(text: string, size: number = 9.5, muted: boolean = false): void {
    const lineHeight = size + 4.5;
    const lines = this._wrapLines(text, this._fontRegular, size, CONTENT_WIDTH);
    for (const line of lines) {
      this._ensureSpace(lineHeight + 4);
      if (line) {
        this._page.drawText(line, {
          x: MARGIN_X,
          y: this._cursorY,
          size,
          font: this._fontRegular,
          color: muted ? COLOR_MUTED : COLOR_TEXT
        });
      }
      this._cursorY -= lineHeight;
    }
    this._cursorY -= 5;
  }

  public addBullet(text: string): void {
    const size = 9.5;
    const lineHeight = 14;
    const lines = this._wrapLines(text, this._fontRegular, size, CONTENT_WIDTH - 14);
    lines.forEach((line, idx) => {
      this._ensureSpace(lineHeight + 2);
      if (idx === 0) {
        this._page.drawText('-', {
          x: MARGIN_X + 2,
          y: this._cursorY,
          size,
          font: this._fontBold,
          color: COLOR_TEAL
        });
      }
      this._page.drawText(line, {
        x: MARGIN_X + 14,
        y: this._cursorY,
        size,
        font: this._fontRegular,
        color: COLOR_TEXT
      });
      this._cursorY -= lineHeight;
    });
    this._cursorY -= 2;
  }

  public addKeyValueTable(rows: Array<[string, string]>): void {
    const labelWidth = 170;
    const valueWidth = CONTENT_WIDTH - labelWidth - 16;
    const rowPadding = 6;

    for (const [label, value] of rows) {
      const valueLines = this._wrapLines(value || '-', this._fontRegular, 9.2, valueWidth);
      const rowHeight = Math.max(20, valueLines.length * 13 + rowPadding * 2);
      this._ensureSpace(rowHeight + 4);

      this._page.drawRectangle({
        x: MARGIN_X,
        y: this._cursorY - rowHeight + 12,
        width: CONTENT_WIDTH,
        height: rowHeight,
        color: COLOR_BG_LIGHT,
        borderColor: COLOR_BORDER,
        borderWidth: 0.6
      });

      this._page.drawText(toWinAnsiSafe(label), {
        x: MARGIN_X + 8,
        y: this._cursorY - 2,
        size: 9.2,
        font: this._fontBold,
        color: COLOR_NAVY
      });

      valueLines.forEach((line, idx) => {
        this._page.drawText(line, {
          x: MARGIN_X + labelWidth + 8,
          y: this._cursorY - 2 - idx * 13,
          size: 9.2,
          font: this._fontRegular,
          color: COLOR_TEXT
        });
      });

      this._cursorY -= rowHeight + 3;
    }

    this._cursorY -= 8;
  }

  public addCalloutBox(title: string, body: string): void {
    const bodyLines = this._wrapLines(body, this._fontRegular, 9, CONTENT_WIDTH - 20);
    const boxHeight = 24 + bodyLines.length * 13 + 8;
    this._ensureSpace(boxHeight + 8);

    this._page.drawRectangle({
      x: MARGIN_X,
      y: this._cursorY - boxHeight + 12,
      width: CONTENT_WIDTH,
      height: boxHeight,
      color: rgb(0.93, 0.97, 0.97),
      borderColor: COLOR_TEAL,
      borderWidth: 1
    });

    this._page.drawText(toWinAnsiSafe(title), {
      x: MARGIN_X + 10,
      y: this._cursorY - 4,
      size: 9.5,
      font: this._fontBold,
      color: COLOR_TEAL
    });

    bodyLines.forEach((line, idx) => {
      this._page.drawText(line, {
        x: MARGIN_X + 10,
        y: this._cursorY - 19 - idx * 13,
        size: 9,
        font: this._fontRegular,
        color: COLOR_TEXT
      });
    });

    this._cursorY -= boxHeight + 10;
  }

  public addSignatureBlock(employerRep: string, employerTitle: string, employeeName: string): void {
    this._ensureSpace(135);
    this._cursorY -= 8;
    this.addSectionHeading('Execution & Electronic Signature');
    this.addParagraph(
      'By signing below (including electronically pursuant to the Electronic Transactions Act 1999 (Cth) and applicable state/territory legislation), the parties confirm their consent to electronic execution and agree to be bound by this document.',
      8.8,
      true
    );

    const boxTop = this._cursorY - 6;
    const colWidth = (CONTENT_WIDTH - 20) / 2;

    // Left: Employer
    this._page.drawRectangle({
      x: MARGIN_X,
      y: boxTop - 78,
      width: colWidth,
      height: 78,
      borderColor: COLOR_BORDER,
      borderWidth: 0.8
    });
    this._page.drawText('SIGNED FOR AND ON BEHALF OF EMPLOYER:', {
      x: MARGIN_X + 8,
      y: boxTop - 15,
      size: 8,
      font: this._fontBold,
      color: COLOR_NAVY
    });
    this._page.drawText(`Name: ${toWinAnsiSafe(employerRep || 'Authorised Representative')}`, {
      x: MARGIN_X + 8,
      y: boxTop - 30,
      size: 8.5,
      font: this._fontRegular,
      color: COLOR_TEXT
    });
    this._page.drawText(`Title: ${toWinAnsiSafe(employerTitle || 'HR Manager')}`, {
      x: MARGIN_X + 8,
      y: boxTop - 43,
      size: 8.5,
      font: this._fontRegular,
      color: COLOR_TEXT
    });
    this._page.drawText('Signature: _________________________   Date: ___/___/______', {
      x: MARGIN_X + 8,
      y: boxTop - 66,
      size: 8,
      font: this._fontRegular,
      color: COLOR_MUTED
    });

    // Right: Employee
    const rightX = MARGIN_X + colWidth + 20;
    this._page.drawRectangle({
      x: rightX,
      y: boxTop - 78,
      width: colWidth,
      height: 78,
      borderColor: COLOR_BORDER,
      borderWidth: 0.8
    });
    this._page.drawText('SIGNED BY EMPLOYEE / CONTRACTOR:', {
      x: rightX + 8,
      y: boxTop - 15,
      size: 8,
      font: this._fontBold,
      color: COLOR_NAVY
    });
    this._page.drawText(`Name: ${toWinAnsiSafe(employeeName)}`, {
      x: rightX + 8,
      y: boxTop - 30,
      size: 8.5,
      font: this._fontRegular,
      color: COLOR_TEXT
    });
    this._page.drawText('Status: Pending E-Signature', {
      x: rightX + 8,
      y: boxTop - 43,
      size: 8.5,
      font: this._fontRegular,
      color: COLOR_TEAL
    });
    this._page.drawText('Signature: _________________________   Date: ___/___/______', {
      x: rightX + 8,
      y: boxTop - 66,
      size: 8,
      font: this._fontRegular,
      color: COLOR_MUTED
    });

    this._cursorY = boxTop - 92;
  }

  public async finalize(): Promise<Uint8Array> {
    const pages = this._doc.getPages();
    const total = pages.length;

    pages.forEach((p, idx) => {
      p.drawLine({
        start: { x: MARGIN_X, y: 36 },
        end: { x: PAGE_WIDTH - MARGIN_X, y: 36 },
        thickness: 0.5,
        color: COLOR_BORDER
      });
      p.drawText(`${this._docTitle}  |  Envelope: ${this._envelopeId}`, {
        x: MARGIN_X,
        y: 23,
        size: 7.5,
        font: this._fontRegular,
        color: COLOR_MUTED
      });
      p.drawText(`Page ${idx + 1} of ${total}`, {
        x: PAGE_WIDTH - MARGIN_X - 48,
        y: 23,
        size: 7.5,
        font: this._fontRegular,
        color: COLOR_MUTED
      });
    });

    return this._doc.save();
  }
}

export class PdfPrefillService {
  public async generateOnboardingPack(
    envelopeId: string,
    selectedDocCodes: string[],
    company: ICompanySettings,
    employee: IEmployeePrefillData,
    officialPdfOverrides?: Record<string, Uint8Array>
  ): Promise<IGeneratedPdfFile[]> {
    const results: IGeneratedPdfFile[] = [];

    for (const code of selectedDocCodes) {
      const def = LEGAL_DOCUMENT_CATALOG.find(d => d.code === code);
      if (!def) {
        continue;
      }

      let bytes = await this._generateSinglePdf(code, envelopeId, company, employee);
      const officialBytes = officialPdfOverrides?.[code];
      if (officialBytes && officialBytes.byteLength > 100) {
        bytes = await this._appendOfficialPdf(bytes, officialBytes);
      }

      const safeEmployee = sanitizeSharePointName(`${employee.firstName} ${employee.lastName}`);
      const safeDoc = sanitizeSharePointName(def.shortTitle);
      const fileName = `${safeDoc} - ${safeEmployee}.pdf`;

      results.push({
        docCode: code,
        fileName,
        title: def.title,
        requiresSignature: def.requiresSignature,
        bytes,
        sizeBytes: bytes.byteLength
      });
    }

    return results;
  }

  /**
   * Appends all pages of an official synced government PDF (e.g. FWIS, CEIS, FTCIS, ATO Super Choice)
   * directly behind our prefilled cover/acknowledgement PDF.
   */
  private async _appendOfficialPdf(
    coverBytes: Uint8Array,
    officialBytes: Uint8Array
  ): Promise<Uint8Array> {
    try {
      const merged = await PDFDocument.load(coverBytes);
      const officialDoc = await PDFDocument.load(officialBytes, { ignoreEncryption: true });
      const copiedPages = await merged.copyPages(officialDoc, officialDoc.getPageIndices());
      copiedPages.forEach(p => merged.addPage(p));
      return merged.save();
    } catch {
      // If the official PDF uses unsupported encryption/XFA, fall back cleanly to our generated pack
      return coverBytes;
    }
  }

  private async _generateSinglePdf(
    docCode: string,
    envelopeId: string,
    company: ICompanySettings,
    employee: IEmployeePrefillData
  ): Promise<Uint8Array> {
    switch (docCode) {
      case 'CONTRACT_EMPLOYMENT':
        return this._buildEmploymentContract(envelopeId, company, employee);
      case 'NDA_IP_DEED':
        return this._buildNdaIpDeed(envelopeId, company, employee);
      case 'FWIS':
        return this._buildFairWorkStatementPack(
          envelopeId,
          company,
          employee,
          'Fair Work Information Statement (FWIS) & Acknowledgement',
          'Fair Work Act 2009 (Cth) - Section 125',
          [
            'The National Employment Standards (NES) set out 11 minimum workplace entitlements including maximum weekly hours (38 hours for full-time), requests for flexible working arrangements, parental leave, 4 weeks paid annual leave, paid personal/carer\'s leave, family and domestic violence leave, community service leave, long service leave, public holidays, notice of termination, and redundancy pay.',
            'Modern Awards and Enterprise Agreements provide additional minimum pay rates, penalty rates, overtime, and allowances relevant to your industry and role.',
            'You have workplace rights protected under the Fair Work Act 2009, including protection against adverse action, unlawful discrimination, and unfair dismissal (subject to qualifying periods).',
            'The latest official Fair Work Information Statement can also be viewed anytime at www.fairwork.gov.au/fwis.'
          ]
        );
      case 'CEIS':
        return this._buildFairWorkStatementPack(
          envelopeId,
          company,
          employee,
          'Casual Employment Information Statement (CEIS) & Acknowledgement',
          'Fair Work Act 2009 (Cth) - Section 125B',
          [
            'Under the Fair Work Act 2009, a person is a casual employee if there is no firm advance commitment to continuing and indefinite work, and the employee is entitled to a casual loading (typically 25%) or specific casual pay rate.',
            'Casual employees have a pathway to notify their employer to change to permanent (full-time or part-time) employment after 6 months of employment (or 12 months for small business employers) if they believe they no longer meet the definition of a casual employee.',
            'The employer must provide this statement before or as soon as practicable after starting casual employment and at statutory intervals thereafter. Official resource: www.fairwork.gov.au/ceis.'
          ]
        );
      case 'FTCIS':
        return this._buildFairWorkStatementPack(
          envelopeId,
          company,
          employee,
          'Fixed Term Contract Information Statement (FTCIS) & Acknowledgement',
          'Fair Work Act 2009 (Cth) - Section 333K',
          [
            'Fixed-term contracts are subject to statutory limitations under the Fair Work Act 2009, including a general 2-year maximum duration, limits on consecutive renewals, and anti-avoidance protections.',
            'Certain statutory exceptions apply (such as specialised tasks, training arrangements, peak demand, government-funded work, or high-income threshold earners).',
            'If a fixed-term contract breaches the statutory limits, the end-date term may have no effect while the rest of the contract remains valid. Official resource: www.fairwork.gov.au/ftcis.'
          ]
        );
      case 'ATO_TFN':
        return this._buildAtoTfnPack(envelopeId, company, employee);
      case 'ATO_SUPER':
        return this._buildAtoSuperChoicePack(envelopeId, company, employee);
      case 'WHS_INDUCTION':
        return this._buildWhsInduction(envelopeId, company, employee);
      case 'VEVO_CONSENT':
        return this._buildVevoConsent(envelopeId, company, employee);
      default:
        return this._buildEmploymentContract(envelopeId, company, employee);
    }
  }

  private async _buildEmploymentContract(
    envelopeId: string,
    company: ICompanySettings,
    employee: IEmployeePrefillData
  ): Promise<Uint8Array> {
    const fullName = `${employee.firstName} ${employee.lastName}`.trim();
    const isContractor = employee.employmentType === 'Contractor';
    const docTitle = isContractor
      ? 'Independent Contractor Services Agreement'
      : `Employment Agreement (${employee.employmentType})`;

    const builder = await PdfDocBuilder.create(docTitle, envelopeId);
    builder.addHeaderBanner(company.legalEntityName, company.abn, `Jurisdiction: ${employee.state}, Australia`);
    builder.addTitle(docTitle, 'Australian Workplace Agreement');

    builder.addParagraph(
      `This Agreement is made between ${company.legalEntityName} (ABN ${formatAbn(company.abn)}) of ${company.registeredAddress} ("Employer") and ${fullName} of ${employee.residentialAddress || 'address on file'} ("${isContractor ? 'Contractor' : 'Employee'}").`
    );

    builder.addSectionHeading('1. Schedule of Employment Particulars');
    const scheduleRows: Array<[string, string]> = [
      ['Employee / Party Name', fullName],
      ['Email / Phone', `${employee.email}${employee.phone ? `  |  ${employee.phone}` : ''}`],
      ['Position / Job Title', employee.jobTitle],
      ['Department / Location', `${employee.department || 'General'}  |  ${employee.workLocation || employee.state}`],
      ['Reporting To', employee.reportingManager || company.hrContactName || 'Management'],
      ['Employment Basis', employee.employmentType],
      ['Commencement Date', formatAustralianDate(employee.startDate)],
      ...(employee.endDate ? [['Contract End Date', formatAustralianDate(employee.endDate)] as [string, string]] : []),
      ['Industrial Instrument', `${employee.awardName} (${employee.awardCode})`],
      ['Award Classification', employee.awardClassification || 'As agreed'],
      ['Remuneration', `${formatAud(employee.payAmountAud)} (${employee.payFrequency})${employee.employmentType === 'Casual' ? ' incl. casual loading where applicable' : ''}`],
      ['Superannuation', `${employee.superRatePercent || '12.0'}% Superannuation Guarantee (where eligible)`],
      ['Ordinary Hours', `${employee.ordinaryHoursPerWeek || '38'} hours per week`],
      ['Probation Period', isContractor ? 'Not Applicable' : `${employee.probationMonths || '6'} months`],
      ['Notice of Termination', `${employee.noticePeriodWeeks || '4'} weeks (subject to Fair Work Act 2009 minimums)`],
      ['Governing Law', `State/Territory of ${employee.state}, Australia`]
    ];
    builder.addKeyValueTable(scheduleRows);

    builder.addSectionHeading('2. Duties & Standards of Performance');
    builder.addParagraph(
      `You are engaged in the position of ${employee.jobTitle}. You must perform your duties diligently, lawfully, and in accordance with all reasonable directions and workplace policies of ${company.legalEntityName}.`
    );

    builder.addSectionHeading('3. Remuneration, Superannuation & Tax');
    builder.addParagraph(
      `Your remuneration is ${formatAud(employee.payAmountAud)} (${employee.payFrequency}), paid electronically into your nominated Australian bank account. In addition, the Employer will make Superannuation Guarantee contributions at the statutory rate (currently ${employee.superRatePercent || '12.0'}%) into your nominated or ATO stapled complying superannuation fund in accordance with the Superannuation Guarantee (Administration) Act 1992 (Cth).`
    );

    builder.addSectionHeading('4. National Employment Standards (NES) & Leave');
    if (employee.employmentType === 'Casual') {
      builder.addParagraph(
        'As a casual employee, your hourly rate includes a casual loading in lieu of paid annual leave, paid personal/carer\'s leave, and notice of termination. You remain entitled to unpaid carer\'s leave, unpaid compassionate leave, paid family and domestic violence leave, and casual conversion pathways under the Fair Work Act 2009 (Cth).'
      );
    } else if (isContractor) {
      builder.addParagraph(
        'As an independent contractor, you are responsible for your own taxation, insurances, and statutory obligations unless otherwise required by law. Nothing in this Agreement creates an employment relationship.'
      );
    } else {
      builder.addParagraph(
        'Your employment is governed by the National Employment Standards (NES) under the Fair Work Act 2009 (Cth), including paid annual leave (4 weeks pro-rata), paid personal/carer\'s leave (10 days pro-rata), compassionate leave, paid family and domestic violence leave, community service leave, and public holidays.'
      );
    }

    builder.addSectionHeading('5. Confidentiality & Intellectual Property');
    builder.addParagraph(
      'During and after your engagement, you must keep strictly confidential all trade secrets, client lists, pricing, source code, and proprietary information of the Employer. All intellectual property created by you in the course of your employment vests automatically in the Employer.'
    );

    builder.addSectionHeading('6. Termination & Record Keeping');
    builder.addParagraph(
      `Either party may terminate this Agreement by providing ${employee.noticePeriodWeeks || '4'} weeks written notice (or payment in lieu by the Employer), subject to minimum notice periods under section 117 of the Fair Work Act 2009 (Cth). The Employer may terminate immediately without notice for serious misconduct. This signed record will be retained for at least 7 years in compliance with Fair Work record-keeping laws.`
    );

    if (employee.specialConditions.trim()) {
      builder.addSectionHeading('7. Special Conditions');
      builder.addParagraph(employee.specialConditions.trim());
    }

    builder.addSignatureBlock(company.hrContactName, company.hrContactTitle, fullName);
    return builder.finalize();
  }

  private async _buildNdaIpDeed(
    envelopeId: string,
    company: ICompanySettings,
    employee: IEmployeePrefillData
  ): Promise<Uint8Array> {
    const fullName = `${employee.firstName} ${employee.lastName}`.trim();
    const builder = await PdfDocBuilder.create('Confidentiality & IP Assignment Deed', envelopeId);
    builder.addHeaderBanner(company.legalEntityName, company.abn, `Deed Poll / Bilateral Deed (${employee.state})`);
    builder.addTitle('Confidentiality & Intellectual Property Assignment Deed', 'Executed as a Deed');

    builder.addKeyValueTable([
      ['Company', `${company.legalEntityName} (ABN ${formatAbn(company.abn)})`],
      ['Recipient / Employee', `${fullName} (${employee.email})`],
      ['Role & Start Date', `${employee.jobTitle}  |  Commencing ${formatAustralianDate(employee.startDate)}`],
      ['Governing Jurisdiction', `${employee.state}, Australia`]
    ]);

    builder.addSectionHeading('1. Confidential Information');
    builder.addParagraph(
      'Confidential Information means all non-public technical, commercial, financial, client, employee, software, and operational information disclosed to or developed by you during your engagement. You must not use or disclose Confidential Information except as strictly required to perform your duties or as required by law.'
    );

    builder.addSectionHeading('2. Assignment of Intellectual Property');
    builder.addParagraph(
      `You irrevocably assign to ${company.legalEntityName} all present and future right, title, and interest worldwide in any inventions, software, designs, documents, and other works created by you (alone or jointly) in connection with your engagement or using Company resources.`
    );

    builder.addSectionHeading('3. Moral Rights Consent');
    builder.addParagraph(
      'To the fullest extent permitted by the Copyright Act 1968 (Cth), you genuinely consent to the Company (and its licensees and successors) reproducing, modifying, adapting, or publishing any works created during your engagement with or without attribution.'
    );

    builder.addSectionHeading('4. Return of Property & Continuing Obligations');
    builder.addParagraph(
      'Upon termination or request, you must immediately return or permanently delete all Company documents, credentials, devices, and copies of Confidential Information. Your obligations under this Deed survive termination of employment.'
    );

    builder.addSectionHeading('5. Electronic Execution as a Deed');
    builder.addParagraph(
      `This document is executed as a Deed in accordance with section 127 of the Corporations Act 2001 (Cth) (for company execution) and the applicable electronic transactions legislation in ${employee.state}.`
    );

    builder.addSignatureBlock(company.hrContactName, company.hrContactTitle, fullName);
    return builder.finalize();
  }

  private async _buildFairWorkStatementPack(
    envelopeId: string,
    company: ICompanySettings,
    employee: IEmployeePrefillData,
    title: string,
    authority: string,
    bullets: string[]
  ): Promise<Uint8Array> {
    const fullName = `${employee.firstName} ${employee.lastName}`.trim();
    const builder = await PdfDocBuilder.create(title, envelopeId);
    builder.addHeaderBanner(company.legalEntityName, company.abn, authority);
    builder.addTitle(title, 'Fair Work Statutory Notice & Receipt');

    builder.addKeyValueTable([
      ['Employee Name', fullName],
      ['Employment Type', employee.employmentType],
      ['Commencement Date', formatAustralianDate(employee.startDate)],
      ['Employer', `${company.legalEntityName} (ABN ${formatAbn(company.abn)})`]
    ]);

    builder.addSectionHeading('Summary of Statutory Information');
    for (const b of bullets) {
      builder.addBullet(b);
    }

    builder.addCalloutBox(
      'Employee Receipt Acknowledgement',
      `I, ${fullName}, acknowledge that ${company.legalEntityName} has provided me with the ${title} prior to or as soon as practicable after my commencement of employment.`
    );

    builder.addSignatureBlock(company.hrContactName, company.hrContactTitle, fullName);
    return builder.finalize();
  }

  private async _buildAtoTfnPack(
    envelopeId: string,
    company: ICompanySettings,
    employee: IEmployeePrefillData
  ): Promise<Uint8Array> {
    const fullName = `${employee.firstName} ${employee.lastName}`.trim();
    const builder = await PdfDocBuilder.create('ATO TFN Declaration - Employer Prefill', envelopeId);
    builder.addHeaderBanner(company.legalEntityName, company.abn, 'ATO Form NAT 3092 Reference Pack');
    builder.addTitle('Tax File Number (TFN) Declaration - Prefill Pack', 'Section B Prefilled by Employer');

    builder.addSectionHeading('Section B: Payer (Employer) Details - Prefilled');
    builder.addKeyValueTable([
      ['Australian Business Number (ABN)', formatAbn(company.abn)],
      ['Registered Business Name', company.legalEntityName],
      ['Business Address', company.registeredAddress],
      ['HR / Payroll Contact', `${company.hrContactName} (${company.hrContactEmail})`]
    ]);

    builder.addSectionHeading('Section A: Payee (Employee) Details - To Verify & Complete');
    builder.addKeyValueTable([
      ['Full Legal Name', fullName],
      ['Email & Phone', `${employee.email}  |  ${employee.phone || 'To be confirmed'}`],
      ['Residential Address', employee.residentialAddress || 'To be completed by employee'],
      ['Basis of Payment', employee.employmentType],
      ['Tax File Number (9 digits)', '___ ___ ___  (Employee to complete securely / via ATO Online)'],
      ['Australian Resident for Tax Purposes?', '[  ] Yes    [  ] No    [  ] Working Holiday Maker'],
      ['Claim Tax-Free Threshold from this Payer?', '[  ] Yes    [  ] No'],
      ['HELP / VSL / FS / SSL / TSL Debt?', '[  ] Yes    [  ] No']
    ]);

    builder.addCalloutBox(
      'Privacy (Tax File Number) Rule 2015 Notice',
      'You are not legally required to quote your TFN, however if you do not quote it your employer must withhold tax at the top marginal rate. Your TFN will be stored securely in restricted HR/Payroll systems and reported via Single Touch Payroll (STP Phase 2) only.'
    );

    builder.addSignatureBlock(company.hrContactName, company.hrContactTitle, fullName);
    return builder.finalize();
  }

  private async _buildAtoSuperChoicePack(
    envelopeId: string,
    company: ICompanySettings,
    employee: IEmployeePrefillData
  ): Promise<Uint8Array> {
    const fullName = `${employee.firstName} ${employee.lastName}`.trim();
    const builder = await PdfDocBuilder.create('ATO Superannuation Standard Choice Form', envelopeId);
    builder.addHeaderBanner(company.legalEntityName, company.abn, 'ATO Form NAT 13080 Reference Pack');
    builder.addTitle('Superannuation Standard Choice Form - Prefill Pack', 'Employer Default Fund Prefilled');

    builder.addSectionHeading('Section B: Employer Nominated Default Super Fund');
    builder.addKeyValueTable([
      ['Employer Name', company.legalEntityName],
      ['Employer ABN', formatAbn(company.abn)],
      ['Default Super Fund Name', company.defaultSuperFundName || 'To be confirmed by Payroll'],
      ['Default Fund USI', company.defaultSuperFundUsi || 'To be confirmed by Payroll'],
      ['Superannuation Guarantee Rate', `${employee.superRatePercent || '12.0'}%`]
    ]);

    builder.addSectionHeading('Section A: Employee Superannuation Choice');
    builder.addKeyValueTable([
      ['Employee Full Name', fullName],
      ['Choice Option', '[  ] My own APRA super fund   [  ] SMSF   [  ] Employer default / ATO Stapled Fund'],
      ['Chosen Fund Name', '______________________________________________'],
      ['Fund ABN & USI', 'ABN: _____________________   USI: _____________________'],
      ['Member Account Number', '______________________________________________']
    ]);

    builder.addCalloutBox(
      'ATO Stapled Super Fund Rule',
      'If you do not nominate a super fund, your employer is legally required to request your existing "stapled super fund" from the ATO before paying contributions into the employer default fund.'
    );

    builder.addSignatureBlock(company.hrContactName, company.hrContactTitle, fullName);
    return builder.finalize();
  }

  private async _buildWhsInduction(
    envelopeId: string,
    company: ICompanySettings,
    employee: IEmployeePrefillData
  ): Promise<Uint8Array> {
    const fullName = `${employee.firstName} ${employee.lastName}`.trim();
    const stateInfo = AUSTRALIAN_STATES.find(s => s.key === employee.state);
    const whsAct = stateInfo ? stateInfo.whsAct : 'applicable Work Health and Safety legislation';

    const builder = await PdfDocBuilder.create('WHS Induction & Policy Acknowledgement', envelopeId);
    builder.addHeaderBanner(company.legalEntityName, company.abn, whsAct);
    builder.addTitle('Work Health & Safety (WHS) Induction & Policy Acknowledgement', `Compliance Record - ${employee.state}`);

    builder.addKeyValueTable([
      ['Worker Name', fullName],
      ['Role & Work Location', `${employee.jobTitle}  |  ${employee.workLocation || employee.state}`],
      ['Applicable Legislation', whsAct],
      ['Commencement Date', formatAustralianDate(employee.startDate)]
    ]);

    builder.addSectionHeading('Mandatory Safety & Workplace Policies');
    builder.addBullet('Take reasonable care for your own health and safety and ensure your acts or omissions do not adversely affect the health and safety of others.');
    builder.addBullet('Immediately report any workplace hazards, near misses, incidents, or injuries to your manager or WHS officer.');
    builder.addBullet('Familiarise yourself with emergency exits, evacuation assembly points, first aid kits, and remote/home-office ergonomic safety guidelines.');
    builder.addBullet('Comply with the Company Code of Conduct, Anti-Bullying, Discrimination & Sexual Harassment Policy (Respect@Work positive duty), and IT / Cyber Security Policy.');

    builder.addSignatureBlock(company.hrContactName, company.hrContactTitle, fullName);
    return builder.finalize();
  }

  private async _buildVevoConsent(
    envelopeId: string,
    company: ICompanySettings,
    employee: IEmployeePrefillData
  ): Promise<Uint8Array> {
    const fullName = `${employee.firstName} ${employee.lastName}`.trim();
    const builder = await PdfDocBuilder.create('Right-to-Work (VEVO) Consent Form', envelopeId);
    builder.addHeaderBanner(company.legalEntityName, company.abn, 'Migration Act 1958 (Cth) s 245AB');
    builder.addTitle('Right-to-Work (VEVO) & Pre-Employment Check Consent', 'Verification Authorisation');

    builder.addKeyValueTable([
      ['Candidate Full Name', fullName],
      ['Email', employee.email],
      ['Position', employee.jobTitle],
      ['Employer', `${company.legalEntityName} (ABN ${formatAbn(company.abn)})`]
    ]);

    builder.addParagraph(
      `I, ${fullName}, authorise ${company.legalEntityName} to verify my legal right to work in Australia through the Department of Home Affairs Visa Entitlement Verification Online (VEVO) system and to retain a record of my citizenship, passport, visa, or mandatory role-specific licences/checks (such as Working With Children Check or National Police Check) strictly for employment compliance purposes.`
    );

    builder.addSignatureBlock(company.hrContactName, company.hrContactTitle, fullName);
    return builder.finalize();
  }

  /**
   * Generates Australian Employee Lifecycle PDFs (Pay Rise, Casual Conversion, Formal Warning, Offboarding + Deed of Release).
   */
  public async generateLifecyclePack(
    packId: string,
    company: ICompanySettings,
    input: ILifecyclePackInput
  ): Promise<IGeneratedPdfFile[]> {
    const files: IGeneratedPdfFile[] = [];
    const safeEmp = sanitizeSharePointName(input.employeeName);

    if (input.packType === 'Pay Rise & Contract Variation') {
      const bytes = await this._buildVariationLetter(packId, company, input);
      files.push({
        docCode: 'LIFECYCLE_VARIATION',
        fileName: `Contract Variation Letter - ${safeEmp}.pdf`,
        title: 'Letter of Contract Variation / Pay Review',
        requiresSignature: true,
        bytes,
        sizeBytes: bytes.byteLength
      });
    } else if (input.packType === 'Casual-to-Permanent Conversion') {
      const bytes = await this._buildCasualConversionOffer(packId, company, input);
      files.push({
        docCode: 'LIFECYCLE_CASUAL_CONVERSION',
        fileName: `Casual Conversion Offer - ${safeEmp}.pdf`,
        title: 'Casual-to-Permanent Conversion Offer Letter',
        requiresSignature: true,
        bytes,
        sizeBytes: bytes.byteLength
      });
    } else if (input.packType === 'Formal Warning Letter') {
      const bytes = await this._buildFormalWarningLetter(packId, company, input);
      files.push({
        docCode: 'LIFECYCLE_WARNING',
        fileName: `${sanitizeSharePointName(input.warningLevel || 'Formal Warning')} - ${safeEmp}.pdf`,
        title: input.warningLevel || 'Formal Warning Letter',
        requiresSignature: true,
        bytes,
        sizeBytes: bytes.byteLength
      });
    } else if (input.packType === 'Offboarding & Termination Pack') {
      const noticeBytes = await this._buildTerminationLetter(packId, company, input);
      files.push({
        docCode: 'LIFECYCLE_TERMINATION',
        fileName: `Termination & Offboarding Notice - ${safeEmp}.pdf`,
        title: 'Notice of Termination & Final Pay Summary',
        requiresSignature: true,
        bytes: noticeBytes,
        sizeBytes: noticeBytes.byteLength
      });

      if (input.includeDeedOfRelease) {
        const deedBytes = await this._buildDeedOfRelease(packId, company, input);
        files.push({
          docCode: 'LIFECYCLE_DEED_RELEASE',
          fileName: `Deed of Release - ${safeEmp}.pdf`,
          title: 'Deed of Release & Separation',
          requiresSignature: true,
          bytes: deedBytes,
          sizeBytes: deedBytes.byteLength
        });
      }
    }

    return files;
  }

  private async _buildVariationLetter(
    packId: string,
    company: ICompanySettings,
    input: ILifecyclePackInput
  ): Promise<Uint8Array> {
    const builder = await PdfDocBuilder.create('Contract Variation & Pay Review', packId);
    builder.addHeaderBanner(company.legalEntityName, company.abn, `Variation Record (${input.state})`);
    builder.addTitle('Letter of Contract Variation & Remuneration Review', 'Employment Agreement Addendum');

    builder.addKeyValueTable([
      ['Employee Name', `${input.employeeName} (${input.employeeEmail})`],
      ['Effective Date', formatAustralianDate(input.effectiveDate)],
      ['Position / Title', input.newJobTitle || input.currentJobTitle],
      ['Revised Remuneration', `${formatAud(input.newPayAmountAud || '0')} (${input.newPayFrequency || 'Annual Salary'})`],
      ['Ordinary Hours', `${input.newOrdinaryHours || '38'} hours per week`],
      ['Superannuation', 'Statutory Superannuation Guarantee continues to apply']
    ]);

    builder.addParagraph(
      `Dear ${input.employeeName}, we are pleased to confirm the above variation to your employment terms with ${company.legalEntityName} effective ${formatAustralianDate(input.effectiveDate)}.`
    );

    if (input.reasonOrNotes?.trim()) {
      builder.addSectionHeading('Variation Notes');
      builder.addParagraph(input.reasonOrNotes.trim());
    }

    builder.addParagraph(
      'All other terms and conditions of your existing Employment Agreement remain unchanged and in full force and effect.'
    );

    builder.addSignatureBlock(company.hrContactName, company.hrContactTitle, input.employeeName);
    return builder.finalize();
  }

  private async _buildCasualConversionOffer(
    packId: string,
    company: ICompanySettings,
    input: ILifecyclePackInput
  ): Promise<Uint8Array> {
    const builder = await PdfDocBuilder.create('Casual-to-Permanent Conversion Offer', packId);
    builder.addHeaderBanner(company.legalEntityName, company.abn, 'Fair Work Act 2009 (Cth) s 66AAB / s 66B');
    builder.addTitle('Offer of Conversion to Permanent Employment', 'Casual Conversion Notice');

    builder.addKeyValueTable([
      ['Employee Name', `${input.employeeName} (${input.employeeEmail})`],
      ['New Employment Basis', input.newEmploymentType || 'Full-Time'],
      ['Position', input.newJobTitle || input.currentJobTitle],
      ['Conversion Effective Date', formatAustralianDate(input.effectiveDate)],
      ['New Permanent Pay Rate', `${formatAud(input.newPayAmountAud || '0')} (${input.newPayFrequency || 'Annual Salary'})`],
      ['Ordinary Hours', `${input.newOrdinaryHours || '38'} hours per week`]
    ]);

    builder.addParagraph(
      `Pursuant to the casual conversion provisions of the Fair Work Act 2009 (Cth), ${company.legalEntityName} confirms your transition from casual to ${input.newEmploymentType || 'Full-Time'} permanent employment effective ${formatAustralianDate(input.effectiveDate)}.`
    );
    builder.addParagraph(
      'Upon conversion, the 25% casual loading ceases to apply, and you will accrue paid annual leave, paid personal/carer\'s leave, paid public holidays, and statutory notice of termination entitlements under the National Employment Standards (NES).'
    );

    builder.addSignatureBlock(company.hrContactName, company.hrContactTitle, input.employeeName);
    return builder.finalize();
  }

  private async _buildFormalWarningLetter(
    packId: string,
    company: ICompanySettings,
    input: ILifecyclePackInput
  ): Promise<Uint8Array> {
    const level = input.warningLevel || 'First Written Warning';
    const builder = await PdfDocBuilder.create(level, packId);
    builder.addHeaderBanner(company.legalEntityName, company.abn, 'Confidential HR Performance Record');
    builder.addTitle(level, 'Fair Work Procedural Fairness Record');

    builder.addKeyValueTable([
      ['Employee Name', `${input.employeeName} (${input.employeeEmail})`],
      ['Position', input.currentJobTitle],
      ['Letter Date', formatAustralianDate(input.effectiveDate)],
      ['Disciplinary Meeting Date', formatAustralianDate(input.meetingDate || input.effectiveDate)],
      ['Support Person Offered?', input.supportPersonOffered ? 'Yes - employee advised of right to bring a support person' : 'Confirmed in meeting'],
      ['Scheduled Review Date', formatAustralianDate(input.reviewDate || '') || 'To be confirmed (30 days)']
    ]);

    builder.addSectionHeading('1. Summary of Performance / Conduct Concerns');
    builder.addParagraph(
      input.issueSummary?.trim() ||
        'Following our formal meeting, this letter confirms concerns regarding workplace performance or conduct standards.'
    );

    builder.addSectionHeading('2. Required Improvements & Support');
    builder.addParagraph(
      input.expectedImprovement?.trim() ||
        'You are required to demonstrate sustained improvement in line with your role description and company policies prior to the scheduled review date.'
    );

    builder.addCalloutBox(
      'Important Notice',
      'Failure to achieve and sustain the required standard of performance or conduct may result in further disciplinary action, up to and including termination of employment. Your signature below acknowledges receipt of this letter (not necessarily agreement with its contents).'
    );

    builder.addSignatureBlock(company.hrContactName, company.hrContactTitle, input.employeeName);
    return builder.finalize();
  }

  private async _buildTerminationLetter(
    packId: string,
    company: ICompanySettings,
    input: ILifecyclePackInput
  ): Promise<Uint8Array> {
    const builder = await PdfDocBuilder.create('Notice of Termination & Offboarding', packId);
    builder.addHeaderBanner(company.legalEntityName, company.abn, 'Fair Work Act 2009 (Cth) s 117');
    builder.addTitle('Notice of Termination & Offboarding Summary', input.terminationReason || 'Separation Record');

    builder.addKeyValueTable([
      ['Employee Name', `${input.employeeName} (${input.employeeEmail})`],
      ['Position', input.currentJobTitle],
      ['Separation Reason', input.terminationReason || 'Termination with Notice'],
      ['Final Day of Employment', formatAustralianDate(input.effectiveDate)],
      ['Notice Period Provided', `${input.noticeWeeks || '2'} week(s) (per Fair Work Act s 117 / contract)`],
      ['Ex-Gratia / Redundancy Payment', input.exGratiaAmountAud ? formatAud(input.exGratiaAmountAud) : 'Statutory entitlements only']
    ]);

    builder.addSectionHeading('1. Final Pay & Entitlements');
    builder.addParagraph(
      'Your final pay will include all wages worked up to your final day, accrued unused annual leave (plus leave loading if applicable), any applicable long service leave or redundancy pay, and payment in lieu of notice where applicable. Superannuation will be paid on ordinary time earnings.'
    );

    builder.addSectionHeading('2. Return of Company Property & Continuing Obligations');
    builder.addBullet('Return all company laptops, phones, access passes, keys, vehicles, and documents on or before your final day.');
    builder.addBullet('Your post-employment obligations regarding Confidentiality and Intellectual Property survive the end of your employment.');
    builder.addBullet('A Separation Certificate will be provided upon request for Services Australia (Centrelink) purposes.');

    builder.addSignatureBlock(company.hrContactName, company.hrContactTitle, input.employeeName);
    return builder.finalize();
  }

  private async _buildDeedOfRelease(
    packId: string,
    company: ICompanySettings,
    input: ILifecyclePackInput
  ): Promise<Uint8Array> {
    const builder = await PdfDocBuilder.create('Deed of Release & Separation', packId);
    builder.addHeaderBanner(company.legalEntityName, company.abn, `Executed as a Deed (${input.state})`);
    builder.addTitle('Deed of Release & Separation', 'Confidential Settlement Deed');

    builder.addKeyValueTable([
      ['Employer', `${company.legalEntityName} (ABN ${formatAbn(company.abn)})`],
      ['Employee', `${input.employeeName} (${input.employeeEmail})`],
      ['Separation Date', formatAustralianDate(input.effectiveDate)],
      ['Settlement / Ex-Gratia Sum', input.exGratiaAmountAud ? formatAud(input.exGratiaAmountAud) : 'As agreed in Schedule'],
      ['Governing Law', `${input.state}, Australia`]
    ]);

    builder.addSectionHeading('1. Settlement Payment');
    builder.addParagraph(
      `Subject to the Employee executing this Deed and returning all Company property, ${company.legalEntityName} will pay the agreed settlement sum (less applicable PAYG tax) within 14 days of the Separation Date or execution of this Deed, whichever is later.`
    );

    builder.addSectionHeading('2. Mutual Release & Bar to Proceedings');
    builder.addParagraph(
      'In consideration of the Settlement Payment, the Employee releases and discharges the Employer and its officers from all claims arising out of or in connection with the Employee\'s employment or its termination (excluding statutory workers compensation and superannuation entitlements that cannot legally be released).'
    );

    builder.addSectionHeading('3. Confidentiality & Non-Disparagement');
    builder.addParagraph(
      'Both parties agree to keep the terms of this Deed strictly confidential (save for legal, financial, or tax advisers, immediate family, or as required by law) and must not make disparaging statements about the other party.'
    );

    builder.addSectionHeading('4. Independent Legal Advice & Electronic Execution');
    builder.addParagraph(
      `The Employee confirms they have had a reasonable opportunity to obtain independent legal advice prior to signing. This Deed may be executed electronically under section 127 of the Corporations Act 2001 (Cth) and applicable ${input.state} electronic transactions legislation.`
    );

    builder.addSignatureBlock(company.hrContactName, company.hrContactTitle, input.employeeName);
    return builder.finalize();
  }
}
