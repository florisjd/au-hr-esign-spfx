import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPFI } from '@pnp/sp';
import {
  SP_LIBRARIES,
  SP_LISTS
} from '../../../common/constants/onboardingConstants';
import { DEFAULT_AUSTRALIAN_AWARDS } from '../../../common/data/australianAwards';
import {
  calculateRetentionDateIso,
  sanitizeSharePointName
} from '../../../common/utils/validationUtils';
import {
  ComplianceCheckStatus,
  ICompanySettings,
  IEmployeeComplianceCheck,
  IEmployeePrefillData,
  IGeneratedPdfFile,
  ILegalTemplateFileItem,
  ILifecyclePackInput,
  IModernAward,
  IOnboardingEnvelopeRecord,
  IProvisioningStatus,
  ISavePackResult,
  PackStatus
} from '../models/IOnboardingModels';
import { getSP } from './pnpjsConfig';

export class SharePointOnboardingService {
  private _sp: SPFI;
  private _webServerRelativeUrl: string;
  private _webAbsoluteUrl: string;

  constructor(context: WebPartContext) {
    this._sp = getSP(context);
    this._webServerRelativeUrl = context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');
    this._webAbsoluteUrl = context.pageContext.web.absoluteUrl.replace(/\/$/, '');
  }

  public async checkProvisioning(): Promise<IProvisioningStatus> {
    const requiredTitles: string[] = [
      SP_LIBRARIES.ONBOARDING_PACKS,
      SP_LIBRARIES.LEGAL_TEMPLATES,
      SP_LISTS.ONBOARDING_ENVELOPES,
      SP_LISTS.COMPANY_SETTINGS,
      SP_LISTS.COMPLIANCE_CHECKS
    ];

    try {
      const lists = await this._sp.web.lists.select('Title')();
      const existingTitles = new Set(lists.map(l => l.Title));
      const missing = requiredTitles.filter(t => !existingTitles.has(t));

      return {
        isChecked: true,
        isProvisioned: missing.length === 0,
        missingArtifacts: missing
      };
    } catch {
      return {
        isChecked: true,
        isProvisioned: false,
        missingArtifacts: requiredTitles
      };
    }
  }

  /**
   * One-click idempotent provisioning of SharePoint Document Libraries, Lists, and Metadata Columns.
   */
  public async provisionSchema(): Promise<void> {
    // 1. Document Library: Employee Onboarding Packs (Template 101)
    const packsRes = await this._sp.web.lists.ensure(
      SP_LIBRARIES.ONBOARDING_PACKS,
      'Generated and signed Australian employee onboarding packs (7-year Fair Work retention).',
      101,
      true
    );
    await this._ensureTextField(packsRes.list, 'EnvelopeId');
    await this._ensureTextField(packsRes.list, 'EmployeeName');
    await this._ensureTextField(packsRes.list, 'EmployeeEmail');
    await this._ensureTextField(packsRes.list, 'DocCode');
    await this._ensureTextField(packsRes.list, 'DocumentStatus');
    await this._ensureDateField(packsRes.list, 'RetentionUntil');

    // 2. Document Library: HR Legal Templates (Template 101)
    const templatesRes = await this._sp.web.lists.ensure(
      SP_LIBRARIES.LEGAL_TEMPLATES,
      'Master Australian legal PDFs and optional awards.json override.',
      101,
      true
    );
    await this._ensureTextField(templatesRes.list, 'DocCode');
    await this._ensureTextField(templatesRes.list, 'TemplateVersion');

    // 3. List: Onboarding Envelopes (Template 100)
    const envRes = await this._sp.web.lists.ensure(
      SP_LISTS.ONBOARDING_ENVELOPES,
      'Tracks HR onboarding packs, award snapshots, and e-signature statuses.',
      100,
      false
    );
    await this._ensureTextField(envRes.list, 'EnvelopeId');
    await this._ensureTextField(envRes.list, 'EmployeeName');
    await this._ensureTextField(envRes.list, 'EmployeeEmail');
    await this._ensureTextField(envRes.list, 'EmploymentType');
    await this._ensureTextField(envRes.list, 'AuState');
    await this._ensureTextField(envRes.list, 'StartDateText');
    await this._ensureTextField(envRes.list, 'AwardCode');
    await this._ensureTextField(envRes.list, 'AwardClassification');
    await this._ensureTextField(envRes.list, 'PaySummary');
    await this._ensureTextField(envRes.list, 'ProbationMonths');
    await this._ensureTextField(envRes.list, 'EndDateText');
    await this._ensureMultilineField(envRes.list, 'SelectedDocsJson');
    await this._ensureTextField(envRes.list, 'FolderServerRelativeUrl');
    await this._ensureTextField(envRes.list, 'PackStatus');

    // 4. List: Company Settings (Template 100)
    const compRes = await this._sp.web.lists.ensure(
      SP_LISTS.COMPANY_SETTINGS,
      'Stores Australian employer ABN, registered address, default super fund, and HR signatory.',
      100,
      false
    );
    await this._ensureTextField(compRes.list, 'TradingName');
    await this._ensureTextField(compRes.list, 'EmployerAbn');
    await this._ensureMultilineField(compRes.list, 'RegisteredAddress');
    await this._ensureTextField(compRes.list, 'DefaultSuperFundName');
    await this._ensureTextField(compRes.list, 'DefaultSuperFundUsi');
    await this._ensureTextField(compRes.list, 'HrContactName');
    await this._ensureTextField(compRes.list, 'HrContactTitle');
    await this._ensureTextField(compRes.list, 'HrContactEmail');

    // 5. List: Employee Compliance Checks (Template 100)
    const checksRes = await this._sp.web.lists.ensure(
      SP_LISTS.COMPLIANCE_CHECKS,
      'Tracks employee WWCC, Police Checks, VEVO Visa rights, White Cards, and licence expiry dates.',
      100,
      false
    );
    await this._ensureTextField(checksRes.list, 'EnvelopeId');
    await this._ensureTextField(checksRes.list, 'EmployeeName');
    await this._ensureTextField(checksRes.list, 'EmployeeEmail');
    await this._ensureTextField(checksRes.list, 'CheckType');
    await this._ensureTextField(checksRes.list, 'ReferenceNumber');
    await this._ensureTextField(checksRes.list, 'IssueDateText');
    await this._ensureTextField(checksRes.list, 'ExpiryDateText');
    await this._ensureTextField(checksRes.list, 'CheckStatus');
    await this._ensureMultilineField(checksRes.list, 'CheckNotes');
  }

  public async getCompanySettings(): Promise<ICompanySettings | undefined> {
    try {
      const items = await this._sp.web.lists
        .getByTitle(SP_LISTS.COMPANY_SETTINGS)
        .items.top(1)();
      if (!items || items.length === 0) {
        return undefined;
      }
      const item = items[0];
      return {
        id: item.Id,
        legalEntityName: item.Title || '',
        tradingName: item.TradingName || '',
        abn: item.EmployerAbn || '',
        registeredAddress: item.RegisteredAddress || '',
        defaultSuperFundName: item.DefaultSuperFundName || '',
        defaultSuperFundUsi: item.DefaultSuperFundUsi || '',
        hrContactName: item.HrContactName || '',
        hrContactTitle: item.HrContactTitle || '',
        hrContactEmail: item.HrContactEmail || ''
      };
    } catch {
      return undefined;
    }
  }

  public async saveCompanySettings(settings: ICompanySettings): Promise<ICompanySettings> {
    const list = this._sp.web.lists.getByTitle(SP_LISTS.COMPANY_SETTINGS);
    const payload = {
      Title: settings.legalEntityName,
      TradingName: settings.tradingName,
      EmployerAbn: settings.abn,
      RegisteredAddress: settings.registeredAddress,
      DefaultSuperFundName: settings.defaultSuperFundName,
      DefaultSuperFundUsi: settings.defaultSuperFundUsi,
      HrContactName: settings.hrContactName,
      HrContactTitle: settings.hrContactTitle,
      HrContactEmail: settings.hrContactEmail
    };

    if (settings.id) {
      await list.items.getById(settings.id).update(payload);
      return settings;
    }

    const added = await list.items.add(payload);
    return {
      ...settings,
      id: added.Id
    };
  }

  /**
   * Loads optional `awards.json` override from `HR Legal Templates` library,
   * falling back seamlessly to the bundled Australian Modern Awards dataset.
   */
  public async getModernAwards(): Promise<{ awards: IModernAward[]; source: 'SharePoint Override' | 'Bundled Snapshot' }> {
    try {
      const templatesLib = this._sp.web.lists.getByTitle(SP_LIBRARIES.LEGAL_TEMPLATES);
      const rootFolder = await templatesLib.rootFolder.select('ServerRelativeUrl')();
      const filePath = `${rootFolder.ServerRelativeUrl}/awards.json`;
      const jsonText = await this._sp.web.getFileByServerRelativePath(filePath).getText();
      const parsed = JSON.parse(jsonText) as IModernAward[];
      if (Array.isArray(parsed) && parsed.length > 0) {
        return { awards: parsed, source: 'SharePoint Override' };
      }
    } catch {
      // No custom awards.json uploaded yet — fall back to built-in snapshot.
    }
    return { awards: DEFAULT_AUSTRALIAN_AWARDS, source: 'Bundled Snapshot' };
  }

  public async saveOnboardingPack(
    envelopeId: string,
    employee: IEmployeePrefillData,
    generatedFiles: IGeneratedPdfFile[]
  ): Promise<ISavePackResult> {
    const packsList = this._sp.web.lists.getByTitle(SP_LIBRARIES.ONBOARDING_PACKS);
    const rootFolder = await packsList.rootFolder.select('ServerRelativeUrl')();
    const yearFolderName = String(new Date().getFullYear());
    const fullName = `${employee.firstName} ${employee.lastName}`.trim();
    const hireFolderName = sanitizeSharePointName(`${fullName} - ${envelopeId}`);

    const yearFolderPath = `${rootFolder.ServerRelativeUrl}/${yearFolderName}`;
    const hireFolderPath = `${yearFolderPath}/${hireFolderName}`;

    await this._ensureFolderPath(rootFolder.ServerRelativeUrl, yearFolderName);
    await this._ensureFolderPath(yearFolderPath, hireFolderName);

    const retentionIso = calculateRetentionDateIso(employee.startDate);
    const uploadedFiles: ISavePackResult['uploadedFiles'] = [];

    for (const file of generatedFiles) {
      const fileBuffer = file.bytes.buffer.slice(
        file.bytes.byteOffset,
        file.bytes.byteOffset + file.bytes.byteLength
      );

      const uploadResult = await this._sp.web
        .getFolderByServerRelativePath(hireFolderPath)
        .files.addUsingPath(file.fileName, fileBuffer as ArrayBuffer, { Overwrite: true });

      const serverRelUrl = uploadResult.ServerRelativeUrl || `${hireFolderPath}/${file.fileName}`;

      // Stamp SharePoint library metadata for compliance & 7-year retention
      try {
        const listItem = await this._sp.web
          .getFileByServerRelativePath(serverRelUrl)
          .getItem();
        await listItem.update({
          EnvelopeId: envelopeId,
          EmployeeName: fullName,
          EmployeeEmail: employee.email,
          DocCode: file.docCode,
          DocumentStatus: file.requiresSignature ? 'Ready for Signature' : 'Provided',
          RetentionUntil: retentionIso
        });
      } catch {
        // Non-blocking if custom columns were manually modified
      }

      uploadedFiles.push({
        docCode: file.docCode,
        fileName: file.fileName,
        title: file.title,
        serverRelativeUrl: serverRelUrl,
        absoluteUrl: this._toAbsoluteUrl(serverRelUrl),
        requiresSignature: file.requiresSignature
      });
    }

    // Log envelope in `Onboarding Envelopes` SharePoint List
    const paySummary = `${employee.payAmountAud} (${employee.payFrequency})`;
    await this._sp.web.lists.getByTitle(SP_LISTS.ONBOARDING_ENVELOPES).items.add({
      Title: `${fullName} - ${employee.jobTitle}`,
      EnvelopeId: envelopeId,
      EmployeeName: fullName,
      EmployeeEmail: employee.email,
      EmploymentType: employee.employmentType,
      AuState: employee.state,
      StartDateText: employee.startDate,
      AwardCode: employee.awardCode,
      AwardClassification: employee.awardClassification,
      PaySummary: paySummary,
      ProbationMonths: employee.probationMonths || '6',
      EndDateText: employee.endDate || '',
      SelectedDocsJson: JSON.stringify(generatedFiles.map(f => f.docCode)),
      FolderServerRelativeUrl: hireFolderPath,
      PackStatus: 'Saved to SharePoint'
    });

    return {
      envelopeId,
      folderServerRelativeUrl: hireFolderPath,
      folderAbsoluteUrl: this._toAbsoluteUrl(hireFolderPath),
      uploadedFiles
    };
  }

  public async getRecentEnvelopes(limit: number = 10): Promise<IOnboardingEnvelopeRecord[]> {
    try {
      const items = await this._sp.web.lists
        .getByTitle(SP_LISTS.ONBOARDING_ENVELOPES)
        .items.orderBy('Id', false)
        .top(limit)();

      return items.map(item => {
        let selectedDocCodes: string[] = [];
        try {
          selectedDocCodes = JSON.parse(item.SelectedDocsJson || '[]');
        } catch {
          selectedDocCodes = [];
        }
        const folderRel = item.FolderServerRelativeUrl || '';
        return {
          id: item.Id,
          envelopeId: item.EnvelopeId || `ID-${item.Id}`,
          title: item.Title || '',
          employeeName: item.EmployeeName || '',
          employeeEmail: item.EmployeeEmail || '',
          employmentType: item.EmploymentType || 'Full-Time',
          state: item.AuState || 'NSW',
          startDate: item.StartDateText || '',
          awardCode: item.AwardCode || '',
          awardClassification: item.AwardClassification || '',
          paySummary: item.PaySummary || '',
          probationMonths: item.ProbationMonths ? parseInt(item.ProbationMonths, 10) : 6,
          endDate: item.EndDateText || '',
          selectedDocCodes,
          folderServerRelativeUrl: folderRel,
          folderAbsoluteUrl: folderRel ? this._toAbsoluteUrl(folderRel) : '',
          packStatus: item.PackStatus || 'Saved to SharePoint',
          createdDate: item.Created
        };
      });
    } catch {
      return [];
    }
  }

  public async updateEnvelopeStatus(itemId: number, status: PackStatus): Promise<void> {
    await this._sp.web.lists
      .getByTitle(SP_LISTS.ONBOARDING_ENVELOPES)
      .items.getById(itemId)
      .update({ PackStatus: status });
  }

  public async getComplianceChecks(limit: number = 100): Promise<IEmployeeComplianceCheck[]> {
    try {
      const items = await this._sp.web.lists
        .getByTitle(SP_LISTS.COMPLIANCE_CHECKS)
        .items.orderBy('Id', false)
        .top(limit)();

      return items.map(item => ({
        id: item.Id,
        title: item.Title || '',
        envelopeId: item.EnvelopeId || '',
        employeeName: item.EmployeeName || '',
        employeeEmail: item.EmployeeEmail || '',
        checkType: item.CheckType || 'National Police Check',
        referenceNumber: item.ReferenceNumber || '',
        issueDate: item.IssueDateText || '',
        expiryDate: item.ExpiryDateText || '',
        status: item.CheckStatus || 'Active',
        notes: item.CheckNotes || ''
      }));
    } catch {
      return [];
    }
  }

  public async addComplianceCheck(
    check: Omit<IEmployeeComplianceCheck, 'id'>
  ): Promise<IEmployeeComplianceCheck> {
    const added = await this._sp.web.lists.getByTitle(SP_LISTS.COMPLIANCE_CHECKS).items.add({
      Title: check.title || `${check.employeeName} - ${check.checkType}`,
      EnvelopeId: check.envelopeId,
      EmployeeName: check.employeeName,
      EmployeeEmail: check.employeeEmail,
      CheckType: check.checkType,
      ReferenceNumber: check.referenceNumber,
      IssueDateText: check.issueDate,
      ExpiryDateText: check.expiryDate,
      CheckStatus: check.status,
      CheckNotes: check.notes || ''
    });

    return {
      ...check,
      id: added.Id
    };
  }

  public async updateComplianceCheckStatus(
    itemId: number,
    status: ComplianceCheckStatus
  ): Promise<void> {
    await this._sp.web.lists
      .getByTitle(SP_LISTS.COMPLIANCE_CHECKS)
      .items.getById(itemId)
      .update({ CheckStatus: status });
  }

  /**
   * Lists all files uploaded to the `HR Legal Templates` document library.
   */
  public async getLegalTemplateFiles(): Promise<ILegalTemplateFileItem[]> {
    try {
      const items = await this._sp.web.lists
        .getByTitle(SP_LIBRARIES.LEGAL_TEMPLATES)
        .items.select('Id', 'DocCode', 'TemplateVersion', 'Modified', 'File/Name', 'File/ServerRelativeUrl', 'File/Length')
        .expand('File')
        .orderBy('Modified', false)
        .top(100)();

      return items
        .filter(item => !!item.File)
        .map(item => {
          const serverRel = item.File.ServerRelativeUrl || '';
          return {
            id: item.Id,
            fileName: item.File.Name || '',
            serverRelativeUrl: serverRel,
            absoluteUrl: serverRel ? this._toAbsoluteUrl(serverRel) : '',
            docCode: item.DocCode || '',
            templateVersion: item.TemplateVersion || '',
            modifiedDate: item.Modified || '',
            sizeBytes: Number(item.File.Length || 0)
          };
        });
    } catch {
      return [];
    }
  }

  /**
   * Uploads or replaces an official legal PDF or custom template in `HR Legal Templates`.
   */
  public async uploadLegalTemplateFile(
    fileName: string,
    content: ArrayBuffer,
    docCode: string,
    templateVersion: string
  ): Promise<void> {
    const templatesLib = this._sp.web.lists.getByTitle(SP_LIBRARIES.LEGAL_TEMPLATES);
    const rootFolder = await templatesLib.rootFolder.select('ServerRelativeUrl')();
    const safeName = sanitizeSharePointName(fileName);

    const uploadRes = await this._sp.web
      .getFolderByServerRelativePath(rootFolder.ServerRelativeUrl)
      .files.addUsingPath(safeName, content, { Overwrite: true });

    const serverRel = uploadRes.ServerRelativeUrl || `${rootFolder.ServerRelativeUrl}/${safeName}`;
    try {
      const item = await this._sp.web.getFileByServerRelativePath(serverRel).getItem();
      await item.update({
        DocCode: docCode,
        TemplateVersion: templateVersion
      });
    } catch {
      // Non-blocking if metadata columns were removed
    }
  }

  /**
   * Saves an updated `awards.json` directly into `HR Legal Templates` so both web parts immediately use it.
   */
  public async saveAwardsJsonOverride(awards: IModernAward[], versionLabel: string): Promise<void> {
    const jsonString = JSON.stringify(awards, null, 2);
    const encoder = new TextEncoder();
    const bytes = encoder.encode(jsonString);
    const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
    await this.uploadLegalTemplateFile('awards.json', buffer, 'MODERN_AWARDS_JSON', versionLabel);
  }

  /**
   * Loads official uploaded PDF bytes from `HR Legal Templates` for matching DocCodes
   * so PdfPrefillService can automatically merge official Fair Work / ATO PDFs into hire packs.
   */
  public async getOfficialTemplatePdfMap(docCodes: string[]): Promise<Record<string, Uint8Array>> {
    const result: Record<string, Uint8Array> = {};
    try {
      const files = await this.getLegalTemplateFiles();
      for (const code of docCodes) {
        const match = files.find(
          f =>
            f.docCode.toUpperCase() === code.toUpperCase() &&
            f.fileName.toLowerCase().endsWith('.pdf')
        );
        if (match?.serverRelativeUrl) {
          try {
            const buf = await this._sp.web
              .getFileByServerRelativePath(match.serverRelativeUrl)
              .getBuffer();
            result[code] = new Uint8Array(buf);
          } catch {
            // Skip unreadable template file
          }
        }
      }
    } catch {
      // Non-blocking
    }
    return result;
  }

  /**
   * Saves a Phase 5 Lifecycle Document Pack (Pay Rise, Casual Conversion, Warning, Offboarding)
   * into the linked employee's SharePoint folder (or a new year/employee folder if standalone).
   */
  public async saveLifecyclePack(
    packId: string,
    input: ILifecyclePackInput,
    generatedFiles: IGeneratedPdfFile[]
  ): Promise<ISavePackResult> {
    let targetFolderPath = input.linkedFolderServerRelativeUrl || '';

    if (!targetFolderPath) {
      const packsList = this._sp.web.lists.getByTitle(SP_LIBRARIES.ONBOARDING_PACKS);
      const rootFolder = await packsList.rootFolder.select('ServerRelativeUrl')();
      const yearFolderName = String(new Date().getFullYear());
      const empFolderName = sanitizeSharePointName(`${input.employeeName} - ${packId}`);
      const yearPath = `${rootFolder.ServerRelativeUrl}/${yearFolderName}`;
      await this._ensureFolderPath(rootFolder.ServerRelativeUrl, yearFolderName);
      await this._ensureFolderPath(yearPath, empFolderName);
      targetFolderPath = `${yearPath}/${empFolderName}`;
    }

    const retentionIso = calculateRetentionDateIso(input.effectiveDate);
    const uploadedFiles: ISavePackResult['uploadedFiles'] = [];

    for (const file of generatedFiles) {
      const fileBuffer = file.bytes.buffer.slice(
        file.bytes.byteOffset,
        file.bytes.byteOffset + file.bytes.byteLength
      ) as ArrayBuffer;

      const uploadResult = await this._sp.web
        .getFolderByServerRelativePath(targetFolderPath)
        .files.addUsingPath(file.fileName, fileBuffer, { Overwrite: true });

      const serverRelUrl = uploadResult.ServerRelativeUrl || `${targetFolderPath}/${file.fileName}`;
      try {
        const listItem = await this._sp.web.getFileByServerRelativePath(serverRelUrl).getItem();
        await listItem.update({
          EnvelopeId: input.linkedEnvelopeId || packId,
          EmployeeName: input.employeeName,
          EmployeeEmail: input.employeeEmail,
          DocCode: file.docCode,
          DocumentStatus: 'Ready for Signature',
          RetentionUntil: retentionIso
        });
      } catch {
        // Non-blocking
      }

      uploadedFiles.push({
        docCode: file.docCode,
        fileName: file.fileName,
        title: file.title,
        serverRelativeUrl: serverRelUrl,
        absoluteUrl: this._toAbsoluteUrl(serverRelUrl),
        requiresSignature: file.requiresSignature
      });
    }

    return {
      envelopeId: input.linkedEnvelopeId || packId,
      folderServerRelativeUrl: targetFolderPath,
      folderAbsoluteUrl: this._toAbsoluteUrl(targetFolderPath),
      uploadedFiles
    };
  }

  private async _ensureFolderPath(parentServerRelativePath: string, childFolderName: string): Promise<void> {
    try {
      await this._sp.web
        .getFolderByServerRelativePath(parentServerRelativePath)
        .folders.addUsingPath(childFolderName);
    } catch {
      // Folder likely already exists
    }
  }

  private _toAbsoluteUrl(serverRelativeUrl: string): string {
    const origin = this._webAbsoluteUrl.replace(this._webServerRelativeUrl, '');
    return `${origin}${serverRelativeUrl}`;
  }

  private async _ensureTextField(list: ReturnType<SPFI['web']['lists']['getByTitle']>, internalName: string): Promise<void> {
    try {
      await list.fields.getByInternalNameOrTitle(internalName)();
    } catch {
      await list.fields.addText(internalName, { MaxLength: 255 });
    }
  }

  private async _ensureMultilineField(list: ReturnType<SPFI['web']['lists']['getByTitle']>, internalName: string): Promise<void> {
    try {
      await list.fields.getByInternalNameOrTitle(internalName)();
    } catch {
      await list.fields.addMultilineText(internalName, { NumberOfLines: 4, RichText: false });
    }
  }

  private async _ensureDateField(list: ReturnType<SPFI['web']['lists']['getByTitle']>, internalName: string): Promise<void> {
    try {
      await list.fields.getByInternalNameOrTitle(internalName)();
    } catch {
      await list.fields.addDateTime(internalName);
    }
  }
}
