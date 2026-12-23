# Supplier Checking Tool — VBA maintenance guide

**Source reviewed:** `ashevelendar/Master-Data-Project-Files`, branch `ashevelendar-patch-2`  
**Scope:** all 18 `.bas` modules and both `.cls` form code modules in the repository tree. This guide describes the code as checked in; Access forms, queries, linked tables, SharePoint configuration and workbook layouts are external dependencies.

## System map

The application is an Access supplier onboarding tool. `Form_Main.cls` imports a request into `SUPP_tblSupplierArchive`, assigns supplier AX codes, starts validation and launches bank checks. Companies House and VAT routines persist audit/results into the archive. AX preparation copies and normalises archive fields into `SUPP_tblSupplierAXPrepared`; export writes AX templates. Archive export is a separate CSV workflow.

Major shared data objects are the linked SharePoint table `App Main`, AX-linked `dbo_VENDTABLE`, local `SUPP_tblSupplierArchive`, prepared table `SUPP_tblSupplierAXPrepared`, and settings table `SUPP_tblSettings`. Form names and field names are literal strings throughout; changing one requires coordinated updates.

## File reference

### HMRC VAT

**`CheckHMRCVAT_mod.bas` — live VAT lookup.** Public entry point `CheckHMRCVAT(VATNumber, registeredName, registeredAddress, details)` returns VALID, INVALID or UNABLE TO VERIFY and fills the ByRef outputs. It normalises a UK number, uses late-bound WinHTTP to fetch and submit HMRC’s public form, follows validated gov.uk redirects, then parses result HTML. Key constants: `HMRC_CHECK_FORM_URL`, `HMRC_CHECK_AGENT`. Main local state: `http`, `cookies`, `csrfToken`, `currentUrl`, `responseText`, `resultHeading`. Helpers handle headers, number cleanup, CSRF/cookie extraction, URL resolution and host validation, HTML parsing and text conversion. The parser depends on HMRC page labels/markup and is the main fragility point.

**`HMRC_RedactAttribute.bas` — HMRC diagnostics.** Diagnostic macros `TestHMRCConnection`, `InspectHMRCStartLink`, `InspectHMRCVATForm`, `InspectHMRCFormFields`, `INSPECT_HMRC_RESPONSE_ERRORS`; helper `HMRC_RedactAttribute` masks an HTML attribute in output. Constants `HMRC_DIAG_FORM_URL`, `HMRC_DIAG_AGENT`; locals mostly `http`, `html`, regex matches and report path. Diagnostic output may include response details; use it to diagnose markup/connectivity, not as the production validator.

**`SUPP_BuildVATCheckForm_mod.bas` — VAT form builder and workflow.** Builds/configures `SUPP_frmVATCheck`, wires it into Main/verification centre, ensures audit fields, loads an archive record, calls `CheckHMRCVAT`, compares supplier name/address and saves results. Main entry points: `SUPP_BuildVATCheckForm`, `SUPP_EnsureUnifiedValidationFields`, `SUPP_OpenVATCheck`, `SUPP_OpenVATCheckForCurrent`, `SUPP_OpenVATCheckForID`, `SUPP_VATFormLoad`, `SUPP_RunVATCheck`, `SUPP_CalculateOverall`. Layout constants: `SUPP_VAT_FORM`, `SUPP_MAIN_FORM`, `SUPP_ARCHIVE_TABLE`, `SUPP_MARGIN`, `SUPP_GAP`, label/text/button heights. Key workflow state: `archiveID`, VAT/name/address input and returned values, `result`, `nameComparison`, `addressComparison`, `overallResult`, recordset `rs`. Helpers create controls, normalise/compare values, colour statuses and add fields. Depends on the named form controls and archive fields referenced in code.

### Supplier import, validation and AX

**`SUPP_CreateSupplierArchiveTable.bas` — initial archive schema.** `SUPP_CreateSupplierArchiveTable` copies field definitions from linked `App Main` into local `SUPP_tblSupplierArchive`, converts ID to Long, and adds `SUPP_ImportedDate` and `SUPP_ImportedBy`. Key locals: database/tabledefs, source/target tables, field, `tableExists`. It exits if the archive table already exists; it is not a migration routine.

**`SUPP_ImportSupplierRequest_Mod.bas` — import one request.** `SUPP_ImportSupplierRequest` prompts for Title/request reference, reads matching `App Main` row, rejects duplicates, copies fields except Attachments, and stamps import date/user. Key locals: `requestRef`, `SourceID`, source/archive recordsets, `stage` for error reporting.

**`Form_Main.cls` — main form events.** Button events delegate to import, bank verification, archive export and Companies House validation. `ButtonUpAxId_Click` assigns sequential AX supplier codes to pending archive rows, skipping IDs already in AX/archive and keeping prepared rows in sync within a transaction. Important locals: `pendingCount`, `nextCode`, `startingCode`, `assignedCount`, `archiveID`, `transactionStarted`. It depends on `SUPP_qryNewAXSuppliers`, `SUPP_qryNextSupplierCode`, `dbo_VENDTABLE`, plus the modules called by button handlers.

**`modSUPP_AXPreparation1.bas` — canonical AX preparation.** Creates/ensures `SUPP_tblSupplierAXPrepared`, selects an archive row by reference or ID, maps and normalises values into an AX-ready record, and can sync an assigned supplier code. Public entry points: `SUPP_CreateAXPreparedTable`, `SUPP_PrepareSupplierByReference`, `SUPP_PrepareSupplierForAX`, `SUPP_SyncPreparedSupplierCode`. Main mapping state includes `archiveID`, `requestRef`, `SupplierCode`, supplier name/alias/type, country/state, sort code, street, payment terms/mode, tax group, invoice type, organisation number, notes and prep status. Helper families read preferred field values, clean text, format VAT/country/street/bank values and ensure table fields/indexes. Check field mappings here when source or AX schemas change.

**`modSUPP_AXExport.bas` — prepared supplier export.** `SUPP_ExportLatestImportedSupplier` and `SUPP_ExportPreparedSupplier(archiveID)` write prepared supplier data into Excel export templates/files. Constant paths: `PREP_TABLE`, `ARCHIVE_TABLE`, `AX_EXPORT_FOLDER`. Main variables: `archiveID`, `SupplierCode`, output/template paths, workbook/sheet objects, `headers`, `sheetNames`, `currencyCode`. Writer helpers output main/address/contact/bank/purchasing fields and resolve currency/phone formatting. Export folder and workbook/template names are operational dependencies.

**`modSUPP_ArchiveExport.bas` — verified CSV and archive clearing.** `SUPP_ExportAndClearArchive` exports all archive fields to UTF-8 CSV, reads it back, verifies records, asks for review, then deletes only captured IDs in a transaction after confirmation. Constant `SUPP_AR_TABLE`; key state: `ids`, `filePath`, `exportedCount`, `logicalRecordCount`, `deletedCount`, `currentStage`, `transactionStarted`. Helpers select path, quote CSV values and count logical records. This operation is destructive after confirmation; preserve the ID capture/verification/transaction safeguards when editing.

### Companies House and form code

**`SUPP_SetCompaniesHouseAPIKey.bas` — API credentials, company profile and duplicate checks.** Stores/retrieves Companies House key in `SUPP_tblSettings`, ensures schema/archive fields, calls the company-information API, normalises company number/name, parses JSON values/address, and checks proposed supplier against AX/archive duplicates. Constants identify settings row/key, application and API root. Key request state: `apiKey`, `cleanNumber`, `requestUrl`, `http`, `authHeader`, `requestStage`; duplicate state includes proposed/existing AX code and company number, legal entity, match flags/count and result. Do not log or include the API key in diagnostics.

**`Form_GTIN.cls` — Companies House verification form code.** On load, validates OpenArgs as archive ID, ensures fields, loads submitted supplier data, then calls Companies House. Private state: `mArchiveID`, `mCompanyNumber`, `mHttpStatus`, `mStatusMessage`, `mResponseJson`, company name/number/status/type/address, match flags and overall result. Persists audit/results and provides retry/open/close actions. Depends on form controls and subform `SUPP_subCompanyComparison`; helper functions load recordset text and normalise names.

**`modSUPP_FormBuilder.bas` — Companies House UI builder.** `SUPP_BuildCompaniesHouseInterface` configures existing `GTIN` and `ExistingItemGTIN` forms; `SUPP_RebuildComparisonSubform` and `SUPP_RestoreExistingItemGTIN` manage the comparison subform/backup. Constants define form/subform names and layout dimensions. Helpers locate/create controls, set captions/layout/styles, and make backups. Form/control names are contracts with `Form_GTIN.cls`.

### Address verification and centre

**`modSUPP_AddressCheckup.bas` — address correction form.** Builds `SUPP_frmAddressCheckup`, loads/saves prepared supplier address fields and can cancel. Entry points `SUPP_AC_BuildAddressCheckupForm`, `SUPP_AC_OpenAddressCheckup`, `SUPP_AC_LoadForm`, `SUPP_AC_Save`, `SUPP_AC_Cancel`. Constants specify forms, tables and layout. Key values: `archiveID`, recordset, SQL, `locationName`. Helpers create/style controls and ensure country field/table/form existence. Verify prepared/archive field names when modifying.

**`mod_BuildVerificationCentreForm.bas` — combined validation dashboard.** Builds verification centre form; ensures audit fields; opens/loads/refreshes centre; launches Companies House, VAT and bank checks; marks run timestamps. Constants: `SUPP_VC_FORM`, main form, archive table and layout. State commonly includes `archiveID`, `requestRef`, recordset, `dateField`, status fields. Helpers manage TempVars, controls, form/table existence and backups. It calls the CH/VAT/bank module entry points, so it is the workflow coordinator.

### Bank verification

**`modSUPP_BankComparison.bas` — comparison rules.** `SUPP_NormaliseBankValue` keeps digits; `SUPP_CompareBankValue` compares App Main, external form and PDF values with expected length (6 sort-code / 8 account); `SUPP_GetBankOverallResult` combines results; `SUPP_GetAppMainBankDetails` reads New* values, falling back to Current* values. Test macro `SUPP_TestBankComparisonEngine`. Key variables: three normalised values, expected digit count, request ref and per-field/overall result.

**`modSUPP_BankSharePoint.bas` — source discovery/extraction.** Extracts bank details from linked SharePoint request attachments: Excel via late-bound Excel automation, PDF via Word text extraction. Also resolves request folder URL and includes diagnostic/test macros. Public core: `SUPP_ExtractExcelBankDetails`, `SUPP_ExtractPDFBankDetails`, `SUPP_GetRequestFolderURL`, `SUPP_NormaliseSortCode`; PDF parsing helpers find labeled values and digits. Key variables: requestRef, fileURL, candidate URL/name, sort/account values, PDF text, file counts, stage/error info. Depends on `RequestFolders`/SharePoint link metadata, installed Office automation and attachment naming/content.

**`modSUPP_BankIntegration.bas` — bank workflow coordinator.** `SUPP_RunBankVerification(Optional requestRef)` resolves archive context (latest row if blank), reads App Main bank values, extracts Excel/PDF values, restores saved PDF values if a fresh extraction is missing, saves extraction results and opens verification form. `SUPP_DiagnoseBankSources` is diagnostic. Main state: archive ID, supplier/request, each source’s sort/account, URL/name/details/OK flags and whether PDF values came from archive. It coordinates the three bank modules and verification centre audit.

**`modSUPP_BankVerificationForm.bas` — review UI and result display.** Builds/shows bank verification form, displays source values, comparisons and overall status, allows manual PDF values to be saved, and includes test procedures. Constant `SUPP_BVF_FORM`; colour constants define result palette. Key values are archive ID, sort/account source values, comparison results and PDF readability. Helpers create labels/value/manual-input controls, format/colour rows and compute overall result.

### Utility and maintenance modules

**`SUPP_ListComparisonControls.bas` — UI inspection.** Opens `ExistingItemGTIN` in design view and prints each control’s name/type/position to the Immediate window. Variables: form and control.

**`SUPP_RepairComparisonControls.bas` — form cleanup and linked-table diagnostics.** `SUPP_RepairComparisonControls` hides a hard-coded list of duplicate controls and saves `ExistingItemGTIN`; `SUPP_ListBankSourceTables` prints local/source table names and links. Variables: form, duplicate-name array/index; database/tabledef. Recheck the hard-coded duplicate list against the current form before reuse.

## Change and troubleshooting guide

1. Start with the owning module above, then follow its named calls. Use the public entry point to trace a workflow; private helpers generally implement parsing/mapping/UI details.
2. Before changing a table field, check every string-based field reference in the modules and the linked Access query/table schema. The app uses DAO and many dynamic field/control lookups.
3. For HMRC/Companies House changes, inspect HTTP status/details and response parsing separately from comparison logic. APIs/page HTML and authentication settings can change independently.
4. For bank discrepancies, inspect extracted source values first, then the three-way comparison result, then the form display/save path.
5. For AX mapping/export changes, trace archive → prepared table → export template. Confirm destination folder, template layout, currency mapping and AX field requirements.
6. Form-builder code and form event code must agree on form, control and subform names. Keep backups and test changes in a copy of the Access database.
7. The repository snapshot does not include the live Access database schema/forms, linked SharePoint setup, AX template files or API settings. Those must be checked in the deployment environment.

## Completeness

Repository tree at the reviewed branch contained 20 source files in scope: 18 `.bas` and 2 `.cls`. Each listed module was opened for this guide. The guide focuses on module-level constants, workflow state and principal routine responsibilities; many short-lived local parsing/layout variables are intentionally represented by functional groups rather than exhaustively repeated.


