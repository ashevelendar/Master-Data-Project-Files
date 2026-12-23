Attribute VB_Name = "modSupplierToolDocumentation"
Option Compare Database
Option Explicit

'
'
' # 1. What the tool actually does
'
' The Supplier Checking Tool is an Access-based workflow for bringing supplier requests into a controlled local archive, validating key supplier information, preparing records for AX, and exporting the data in the formats required by the downstream process.
'
' It is not just an import button or a collection of unrelated macros. The modules form a pipeline:
'
' 1. **Receive a supplier request** from the SharePoint-backed `App Main` list.
' 2. **Import and preserve the request** in the local supplier archive.
' 3. **Assign or manage the supplier AX account code** where required.
' 4. **Run validation checks**, including Companies House, VAT and bank-detail checks.
' 5. **Review and correct data**, for example using the address check-up form or manual bank-detail entry.
' 6. **Prepare the supplier record for AX**, mapping archive values into an AX-specific prepared table.
' 7. **Export the prepared record** into the AX import workbook/template.
' 8. **Export and clear archived requests** only through the separate archive-export process and its confirmation safeguards.
'
' The archive is the working record of the imported request and its validation history. The AX prepared table is a separate staging area containing the values mapped for AX. Keeping those two purposes separate is important: validation and preparation should not silently rewrite the original submitted request.
'
' ## 1.1 The main data objects
'
' | Object | Role in the tool |
' |---|---|
' | `App Main` | SharePoint-linked source list containing submitted supplier requests. |
' | `RequestFolders` | SharePoint-linked document library metadata, used to locate request attachments and open the request folder. |
' | `SUPP_tblSupplierArchive` | Local working archive. Holds imported request data and the audit/check fields used by the tool. |
' | `SUPP_tblSupplierAXPrepared` | Local AX staging table. Holds the normalised, AX-ready supplier record. |
' | `SUPP_tblSettings` | Local settings table, including the Companies House API key. |
' | `dbo_VENDTABLE` | AX-linked supplier data used by supplier-code/duplicate checks where referenced. |
' | `SUPP_qryNewAXSuppliers` | Query used by the main form's AX code assignment process. |
' | `SUPP_qryNextSupplierCode` | Query used to determine the next supplier code. |
'
' The names above are code-level dependencies. If a linked table, query, form or field is renamed in Access, the VBA references must be reviewed as well.
'
' ## 1.2 The three important layers
'
' **Request/archive layer**
'
' This is where the submitted request is imported and retained. Validation results, timestamps and audit fields are associated with the archive record. The archive is not the same thing as the AX export.
'
' **Verification layer**
'
' This is where the tool compares submitted information with independent sources. It records that a check was run and stores results where the relevant workflow supports it. A result such as `PASS`, `REVIEW REQUIRED` or `MANUAL INTERVENTION NEEDED` is a workflow outcome, not proof that a bank or government authority has guaranteed the supplier's identity.
'
' **AX preparation/export layer**
'
' This takes the relevant archive data, applies AX field mappings and formatting rules, stores the result in the prepared table, and writes it to the AX import workbook/template. This is deliberately separate from the original request data.
'
' ---
'
' # 2. End-to-end workflows
'
' ## 2.1 Importing a supplier request
'
' 1. A request is submitted through the SharePoint-backed `App Main` list.
' 2. The user starts the import from the main Access form.
' 3. The import routine asks for or receives the request reference (the `Title` value).
' 4. The matching `App Main` record is read.
' 5. The routine checks whether the request has already been imported.
' 6. If it is new, its fields are copied into `SUPP_tblSupplierArchive`. The Attachments field is excluded, and import date/user audit values are recorded.
' 7. The archive becomes the local working record used by the later verification and preparation routines.
'
' **Important:** The archive-table creation routine is an initial setup routine. It creates the table from the linked source structure when the table does not exist. It is not a general-purpose schema migration tool for an existing archive.
'
' ## 2.2 Supplier AX code assignment
'
' The main form's AX-code button handles pending archive suppliers. The code uses the new-supplier and next-code queries, checks existing AX supplier codes and archive assignments, and assigns codes to eligible records. It also synchronises the assigned code into the prepared supplier record where applicable.
'
' This is a controlled assignment process, not simply a formula that increments the last visible number. The query definitions and AX-linked supplier data are part of the process and must be checked if code assignment behaves unexpectedly.
'
' ## 2.3 Verification Centre
'
' The Verification Centre is the central place to run and review the available supplier checks for the selected archive record.
'
' It provides access to:
'
' - **Companies House:** company profile lookup and comparison with submitted supplier details.
' - **VAT:** HMRC VAT-number validation and comparison of the returned registered name/address with the submitted details.
' - **Bank verification:** comparison of bank details from App Main, the External Supplier Form and supporting PDF/document evidence.
' - **Address Check-up:** review and correction of the prepared AX address values.
'
' The centre also manages check-run audit fields and displays the recorded status/timestamp information. It is a coordinator: the detailed logic lives in the relevant validation modules.
'
' ## 2.4 Companies House check
'
' The Companies House workflow reads the supplier's submitted company number, calls the Companies House company-information API, retrieves the company profile and compares the returned information with the submitted supplier details.
'
' The workflow stores relevant lookup results and audit information in the archive. It also checks for potential duplicate suppliers using the company number/name information and existing AX/archive records.
'
' The API key is stored in `SUPP_tblSettings`, not hard-coded into the VBA source. Do not print the key to the Immediate Window, put it in a diagnostic message, or commit it to GitHub.
'
' ## 2.5 VAT check
'
' The VAT workflow sends a UK VAT number to HMRC's public VAT-checking page, handles the page/session requirements, parses the response and returns a validation outcome with registered name/address information where available.
'
' The returned name and address are compared with the submitted supplier details. The form displays the check and stores the results/audit fields.
'
' The HMRC integration is based on the current page flow and HTML structure. If HMRC changes its page markup, form fields, redirects or session behaviour, the HTTP/parser code may need maintenance even if the rest of the supplier tool is working.
'
' ## 2.6 Bank verification
'
' Bank verification compares three sources:
'
' | Source | Where it comes from | Purpose |
' |---|---|---|
' | App Main | The imported request in the SharePoint-linked `App Main` list | The bank details submitted through the request process. |
' | External Supplier Form | The Excel supplier form stored in the request's SharePoint folder | An independent supplier-provided bank-details source. |
' | Supporting PDF | A PDF/document in the same request folder, or values manually entered after reviewing the document | Supporting evidence, such as a bank confirmation or an invoice containing bank details. |
'
' The live entry point is `SUPP_RunBankVerification(requestRef)` in `modSUPP_BankIntegration.bas`.
'
' The workflow:
'
' 1. Resolves the request reference, supplier name and archive record ID.
' 2. Marks the bank check as run for the selected archive record.
' 3. Reads the App Main sort code and account number. New values are preferred; current values are used as a fallback when the new fields are blank.
' 4. Searches the request's SharePoint folder for the External Supplier Form and extracts its bank values from the workbook.
' 5. Attempts the restricted automatic PDF extraction for recognisable bank-document filenames.
' 6. Resolves the URL for the request folder itself. The form's link opens the folder, not one preselected PDF.
' 7. If the current PDF scan does not produce valid values, reloads previously saved PDF values from the archive where available.
' 8. Saves newly extracted source values to the relevant archive fields.
' 9. Opens the verification form and compares the three sources.
'
' ### Manual PDF entry
'
' A supporting document may be an invoice rather than a file named “Bank Details” or “Bank Confirmation”. The tool intentionally does not open and inspect every PDF in the folder because doing so caused unacceptable Access performance.
'
' For an invoice or other document that the automatic search does not identify:
'
' 1. Use **OPEN REQUEST FOLDER** in the bank verification form.
' 2. Open the appropriate supporting document in SharePoint.
' 3. Read the sort code and account number from the document.
' 4. Enter the six-digit sort code and eight-digit account number in the manual PDF fields.
' 5. Press Enter or use **SAVE PDF VALUES**.
' 6. The tool validates the digit lengths, writes the values to `SUPP_PDF_SortCode` and `SUPP_PDF_AccountNo` in `SUPP_tblSupplierArchive`, refreshes the comparisons and recalculates the overall result.
'
' The manual values are stored against the archive record. If a later run cannot automatically extract the PDF values, previously saved values are restored rather than being replaced by blanks. The form indicates when restored archive values are being shown so that the reviewer can check them against the evidence again.
'
' ### Bank comparison rules
'
' Sort codes are normalised to six digits and account numbers to eight digits. The comparison engine evaluates each field across all three sources:
'
' - **MATCH:** all three valid values agree.
' - **REVIEW REQUIRED:** two sources agree and one differs.
' - **MISMATCH:** all three values differ.
' - **MANUAL INTERVENTION NEEDED:** one or more values are missing or do not have the expected digit count.
'
' The overall result combines the sort-code and account-number outcomes. A mismatch produces a failure; missing values require manual intervention; a two-to-one disagreement requires review; both fields must agree across all three sources for a pass.
'
' A comparison result is a control to help a reviewer identify agreement/disagreement. It does not independently establish that the account belongs to the supplier. The supporting document and the organisation's verification policy still matter.
'
' ## 2.7 Address Check-up
'
' The Address Check-up form is used to review and correct the address values that will be sent to AX. It works with the prepared supplier record rather than rewriting the original submitted SharePoint request.
'
' The user can amend the prepared address fields, including the location name/description, postcode, street, city and relevant regional fields. The country/region value is fixed to `GBR` in this workflow. Saving updates the prepared values used by the AX export; cancelling leaves the prepared record unchanged.
'
' This separation means the original submitted address remains available for reference while the AX-ready version can be corrected.
'
' ## 2.8 AX preparation and export
'
' The AX process has two distinct steps:
'
' **Preparation**
'
' `modSUPP_AXPreparation1.bas` reads the selected archive record and maps its values into `SUPP_tblSupplierAXPrepared`. It applies the code's normalisation and mapping rules for the fields required by AX, including supplier identity, address, contact, payment, tax, currency and bank-related values. The prepared table is the staging record for export.
'
' **Export**
'
' `modSUPP_AXExport.bas` reads the prepared record and writes the required AX import workbook/template output. It writes the relevant main, address, contact, bank and purchasing data and applies formatting/normalisation such as currency and telephone handling.
'
' If an AX output value is wrong, trace it in this order:
'
' 1. Was the source value correct in `SUPP_tblSupplierArchive`?
' 2. Was it mapped correctly into `SUPP_tblSupplierAXPrepared`?
' 3. Did the export writer put the prepared value into the correct template field/column?
' 4. Does the AX template and destination environment still expect that field and format?
'
' Do not try to fix an AX export problem by changing the original imported request unless the source request itself is genuinely wrong.
'
' ## 2.9 Archive CSV export and clearing
'
' The archive export is a separate administrative operation. It exports archive records to a UTF-8 CSV, reads the output back and checks the record count. The user is then asked to review/confirm before the captured records are deleted.
'
' The delete step is destructive. Preserve the record-ID capture, export verification, confirmation and transaction/rollback safeguards if this module is changed. Do not use it as a substitute for the AX supplier export.
'
' ---
'
' # 3. VBA file-by-file reference
'
' There are **18 standard modules (`.bas`) and 2 class modules (`.cls`)** in the source set covered by this guide.
'
' A standard module contains reusable procedures/functions. A class module such as `Form_Main.cls` or `Form_GTIN.cls` contains event code associated with an Access form. The form objects, their controls and their event-property assignments live in the Access database, so the class code alone is not the complete form.
'
' ## 3.1 Request import and main form
'
' ### `SUPP_CreateSupplierArchiveTable.bas`
' **Role:** Initial creation of the local archive table.
'
' - Public entry point: `SUPP_CreateSupplierArchiveTable`.
' - Uses the linked `App Main` structure as the basis for `SUPP_tblSupplierArchive`.
' - Converts the source ID field to a local Long field and adds import audit fields such as imported date and imported by.
' - Checks whether the archive table already exists and exits when it does.
'
' **When to use it:** Initial database setup or when recreating the archive table in a clean development database.
'
' **Do not assume:** Running it against an existing archive will add newly introduced fields. Existing-table schema changes need a deliberate migration/ensure-fields routine.
'
' ### `SUPP_ImportSupplierRequest_Mod.bas`
' **Role:** Imports one selected supplier request from `App Main` into the local archive.
'
' - Public entry point: `SUPP_ImportSupplierRequest`.
' - Uses the request reference/Title to locate the source record.
' - Checks for an existing archive copy to prevent duplicate imports.
' - Copies the request fields while excluding the SharePoint Attachments field.
' - Records import date and importing user.
'
' **When to change it:** The import source, duplicate rule, copied fields or import audit behaviour changes.
'
' **Check alongside it:** `SUPP_CreateSupplierArchiveTable.bas` and the live `App Main`/archive schemas. The import routine and archive table must agree on field names and data types.
'
' ### `Form_Main.cls`
' **Role:** Event code for the main Supplier Checking Tool form.
'
' The button events delegate to the underlying modules and coordinate the main user journey:
'
' - `ButtonImp_Click`: imports a supplier request.
' - `ButtonUpAxId_Click`: assigns supplier AX codes to eligible pending records and synchronises prepared records.
' - `ButtonVal_Click`: launches the validation/verification workflow.
' - `ButtonBankDetails_Click`: launches bank verification.
' - `ButtonSaveArchive_Click`: runs the archive export/clear workflow.
' - `ButtonExp_Click`: launches the supplier/AX export path.
'
' The exact form layout, button names and event assignments are Access objects. If a button appears but does nothing, check both the class procedure name and the button's event property in the database.
'
' ---
'
' ## 3.2 Companies House validation
'
' ### `SUPP_SetCompaniesHouseAPIKey.bas`
' **Role:** Companies House configuration, API access and duplicate-supplier checks.
'
' Main responsibilities:
'
' - Stores and retrieves the Companies House API key in `SUPP_tblSettings`.
' - Ensures the required settings and archive fields exist.
' - Calls the Companies House company-information API.
' - Normalises company numbers and names.
' - Extracts company profile/address values from the JSON response.
' - Retrieves submitted address information for comparison.
' - Checks for possible duplicates against existing AX/archive supplier information.
'
' Important public routines include:
'
' - `SUPP_SetCompaniesHouseAPIKey`
' - `SUPP_GetCompaniesHouseAPIKey`
' - `SUPP_EnsureCompaniesHouseArchiveFields`
' - `SUPP_GetCompaniesHouseProfile`
' - `SUPP_NormaliseCompanyNumber`
' - `SUPP_NormaliseCompanyName`
' - `SUPP_CheckAXSupplierDuplicates`
'
' **When to change it:** API configuration, Companies House response fields, company-number/name normalisation, duplicate rules or archive audit fields.
'
' **Security:** Never commit the API key or print it in diagnostics.
'
' ### `Form_GTIN.cls`
' **Role:** Event and workflow code for the Companies House verification form.
'
' - Reads the archive ID passed to the form through OpenArgs.
' - Loads the submitted supplier details.
' - Runs the Companies House lookup.
' - Displays the company profile and comparisons.
' - Saves lookup/audit results to the archive.
' - Supports retry, opening the Companies House record and closing the form.
'
' Important routines include `Form_Load`, `LoadSubmittedSupplierDetails`, `RunCompaniesHouseLookup` and `SaveCompaniesHouseAudit`.
'
' **When to change it:** The Companies House form's loading, display, retry or save behaviour.
'
' ### `modSUPP_FormBuilder.bas`
' **Role:** Builds/configures the Companies House user interface.
'
' - Configures the `GTIN` and `ExistingItemGTIN` forms.
' - Ensures the expected controls and labels exist and are positioned/styled.
' - Rebuilds the comparison subform.
' - Provides backup/restore support for the comparison form.
'
' Important entry points include `SUPP_BuildCompaniesHouseInterface`, `SUPP_RebuildComparisonSubform` and `SUPP_RestoreExistingItemGTIN`.
'
' **Dependency:** Control names and the `SUPP_subCompanyComparison` subform control must remain aligned with `Form_GTIN.cls`.
'
' ---
'
' ## 3.3 VAT validation
'
' ### `CheckHMRCVAT_mod.bas`
' **Role:** Low-level HMRC VAT validation.
'
' - Public entry point: `CheckHMRCVAT`.
' - Normalises the VAT number.
' - Uses late-bound HTTP requests to submit the HMRC VAT-check form.
' - Manages session cookies and CSRF tokens.
' - Follows redirects only when the destination passes the allowed GOV.UK host check.
' - Parses the result heading and labelled registered-name/address values.
' - Returns a validation outcome and details to the calling form/module.
'
' The HTML parser depends on HMRC's current page structure. If the page changes, inspect the response and parser helpers before changing the higher-level comparison form.
'
' ### `HMRC_RedactAttribute.bas`
' **Role:** HMRC connectivity and page-structure diagnostics.
'
' Contains test/inspection routines for the connection, start link, VAT form, form fields and response errors. `HMRC_RedactAttribute` masks a selected HTML attribute in diagnostic output.
'
' **Use it for:** Diagnosing connectivity, session, redirect or page-markup changes.
'
' **Not the production validator:** The production validation call is in `CheckHMRCVAT_mod.bas`. Diagnostic output should be reviewed carefully and should not expose sensitive response data.
'
' ### `SUPP_BuildVATCheckForm_mod.bas`
' **Role:** VAT verification form builder and workflow.
'
' - Builds/configures `SUPP_frmVATCheck`.
' - Ensures unified validation/audit fields exist.
' - Opens the form for the current supplier or a selected archive ID.
' - Loads submitted VAT/name/address details.
' - Calls `CheckHMRCVAT`.
' - Compares submitted and registered name/address information.
' - Colours the displayed results and calculates the overall validation outcome.
' - Saves the results/audit information to the archive.
'
' Important public entry points include `SUPP_BuildVATCheckForm`, `SUPP_EnsureUnifiedValidationFields`, `SUPP_OpenVATCheck`, `SUPP_OpenVATCheckForCurrent`, `SUPP_OpenVATCheckForID`, `SUPP_VATFormLoad`, `SUPP_RunVATCheck` and `SUPP_CalculateOverall`.
'
' **When to change it:** VAT form layout, archive audit fields, comparison/normalisation rules or VAT workflow orchestration.
'
' ---
'
' ## 3.4 Verification Centre and address correction
'
' ### `mod_BuildVerificationCentreForm.bas`
' **Role:** Central validation dashboard and workflow launcher.
'
' - Builds/configures `SUPP_frmVerificationCentre`.
' - Ensures check audit fields exist.
' - Loads the selected archive supplier and displays check status/timestamps.
' - Refreshes the displayed status.
' - Launches Companies House, VAT and bank verification.
' - Marks the relevant check-run field against the archive ID.
' - Manages the selected archive ID passed between forms.
'
' Important entry points include `SUPP_BuildVerificationCentreForm`, `SUPP_VC_EnsureAuditFields`, `SUPP_VC_MarkCheckRun`, `SUPP_OpenVerificationCentre`, `SUPP_VC_RefreshCentre`, `SUPP_VC_RunCompaniesHouse`, `SUPP_VC_RunVAT` and `SUPP_VC_RunBank`.
'
' **This is the coordinator, not the owner of every check.** For a VAT parsing problem, go to the VAT modules. For bank source extraction, go to the bank modules. For dashboard layout or audit status, start here.
'
' ### `modSUPP_AddressCheckup.bas`
' **Role:** Edit the AX-prepared address without changing the original submitted request.
'
' - Builds `SUPP_frmAddressCheckup`.
' - Opens the form for the selected prepared supplier.
' - Loads prepared address values.
' - Allows the user to amend the AX-ready location/address fields.
' - Saves the corrected values to `SUPP_tblSupplierAXPrepared`.
' - Supports cancelling without saving.
' - Ensures the country/region field is available and applies the fixed `GBR` value used by this workflow.
'
' Important entry points include `SUPP_AC_BuildAddressCheckupForm`, `SUPP_AC_OpenAddressCheckup`, `SUPP_AC_LoadForm`, `SUPP_AC_Save` and `SUPP_AC_Cancel`.
'
' **Important distinction:** This is an AX preparation correction step. It does not rewrite the source SharePoint request or the original imported address in the archive.
'
' ---
'
' ## 3.5 Bank verification
'
' ### `modSUPP_BankComparison.bas`
' **Role:** Bank-value normalisation, comparison rules and App Main retrieval.
'
' - Removes non-digit characters from bank values.
' - Validates expected lengths: six digits for sort code and eight for account number.
' - Compares App Main, External Supplier Form and PDF values.
' - Returns the per-field result and combined overall result.
' - Reads App Main bank details, preferring New* values and falling back to Current* values.
'
' Important routines include `SUPP_NormaliseBankValue`, `SUPP_CompareBankValue`, `SUPP_GetBankOverallResult` and `SUPP_GetAppMainBankDetails`.
'
' Contains `SUPP_TestBankComparisonEngine` for development/testing. The test routine is not the live verification entry point.
'
' ### `modSUPP_BankSharePoint.bas`
' **Role:** Find and extract supporting bank data from the SharePoint request folder.
'
' Main responsibilities:
'
' - Finds the External Supplier Form workbook in `RequestFolders`.
' - Uses the SharePoint URL metadata to open the workbook through late-bound Excel automation.
' - Extracts the sort code and account number from the expected supplier-form layout.
' - Attempts restricted PDF extraction for recognisable bank-document names using Word PDF-to-text automation.
' - Provides a request-folder URL for the verification form's **OPEN REQUEST FOLDER** link.
' - Includes diagnostic routines to inspect the SharePoint-linked metadata and troubleshoot file discovery.
'
' Important routines include `SUPP_ExtractExcelBankDetails`, `SUPP_ExtractPDFBankDetails`, `SUPP_GetRequestFolderURL`, `SUPP_DiagnoseExternalSupplierForm` and the PDF parsing helpers.
'
' **Why PDF discovery is restricted:** Searching every PDF in a request folder was too expensive and caused Access to become unresponsive. An invoice can still be used as evidence, but the reviewer enters its values manually in the bank form.
'
' **Dependencies:** The linked `RequestFolders` library, SharePoint access, valid file URLs, and installed Excel/Word automation.
'
' ### `modSUPP_BankIntegration.bas`
' **Role:** The live bank-verification coordinator.
'
' Public entry point: `SUPP_RunBankVerification`.
'
' It resolves the selected request/archive record, retrieves App Main values, calls the Excel/PDF extraction routines, restores previously saved PDF values when necessary, writes extracted values to the archive and opens the bank verification form.
'
' Also contains:
'
' - `SUPP_DiagnoseBankSources` for inspecting source availability and extracted values.
' - Archive-context lookup helpers.
' - Saved-PDF-value reload logic.
' - Archive persistence for extracted External Supplier Form and PDF values.
'
' **When a bank check fails:** Start with the Immediate Window output from this module. It reports the request, archive ID, source results and URLs/details needed to identify which stage failed.
'
' ### `modSUPP_BankVerificationForm.bas`
' **Role:** Builds and displays the bank comparison screen and saves manually entered PDF values.
'
' The generated form displays:
'
' - App Main sort code/account number.
' - External Supplier Form sort code/account number.
' - PDF sort code/account number.
' - Per-source comparison colours and statuses.
' - Overall bank verification result.
' - A link to open the request's SharePoint folder.
' - Manual PDF sort-code/account-number inputs.
'
' The manual-entry save routine validates the six/eight digit lengths, updates `SUPP_PDF_SortCode` and `SUPP_PDF_AccountNo` in the selected archive record, refreshes the comparison display and recalculates the overall result.
'
' The form builder checks whether an older saved form is missing the manual-entry controls and rebuilds it when needed. This matters because the form is generated dynamically and an existing saved Access form can otherwise remain on an older layout after the VBA module is updated.
'
' Important entry points include `SUPP_BuildBankVerificationForm`, `SUPP_ShowBankVerificationForm` and `SUPP_BVF_SaveManualPDFValues`. Demonstration/test procedures are separate from the live workflow.
'
' ---
'
' ## 3.6 AX preparation and export
'
' ### `modSUPP_AXPreparation1.bas`
' **Role:** Maps archive supplier data into the AX prepared table.
'
' - Creates/ensures `SUPP_tblSupplierAXPrepared`.
' - Selects a supplier by request reference or archive ID.
' - Reads source fields and applies preferred-value rules.
' - Normalises text, VAT, country, address, bank and other AX-facing values.
' - Writes the prepared record.
' - Synchronises supplier-code changes where required.
' - Ensures required prepared-table fields exist.
'
' Important entry points include `SUPP_CreateAXPreparedTable`, `SUPP_PrepareSupplierByReference`, `SUPP_PrepareSupplierForAX` and `SUPP_SyncPreparedSupplierCode`.
'
' This is the main place to investigate a wrong or missing AX-prepared value. Check the archive source field, the mapping rule and the prepared table field before changing the export writer.
'
' ### `modSUPP_AXExport.bas`
' **Role:** Writes a prepared supplier record into the AX import workbook/template.
'
' - Exports the latest imported supplier or a selected prepared archive record.
' - Writes the main supplier, address, contact, bank and purchasing sections.
' - Resolves/normalises currency values and phone numbers.
' - Checks relevant validation/audit state where the export logic requires it.
' - Writes output to the configured AX working folder.
'
' The export folder is configured in the module constant `AX_EXPORT_FOLDER`. This is an environment-specific network location and must be valid for the machine running Access.
'
' **When an exported field is wrong:** First inspect `SUPP_tblSupplierAXPrepared`. If the prepared value is already wrong, fix the preparation mapping. If the prepared value is right but the workbook is wrong, inspect the corresponding writer routine and template header mapping.
'
' ### `modSUPP_ArchiveExport.bas`
' **Role:** Exports the local supplier archive to CSV and optionally clears the exported records after verification/confirmation.
'
' - Captures the record IDs to be exported.
' - Writes a UTF-8 CSV.
' - Reads the exported file back and checks the logical record count.
' - Requests user review/confirmation.
' - Deletes only the captured records inside a transaction after confirmation.
'
' This is not the AX supplier export. It is the separate archive housekeeping/export process.
'
' **Caution:** Do not remove the export verification, user confirmation, ID capture or transaction safeguards. This module can delete archive records.
'
' ---
'
' ## 3.7 Diagnostics and maintenance
'
' ### `SUPP_ListComparisonControls.bas`
' **Role:** Prints the names, types and positions of controls on `ExistingItemGTIN` to the Immediate Window. Useful when diagnosing duplicated, missing or mispositioned Companies House comparison controls.
'
' ### `SUPP_RepairComparisonControls.bas`
' **Role:** Contains maintenance routines for the Companies House comparison form and linked bank-source table inspection.
'
' - `SUPP_RepairComparisonControls` hides a known set of duplicate controls on `ExistingItemGTIN`.
' - `SUPP_ListBankSourceTables` lists local/source table information to help diagnose the bank-source links.
'
' The duplicate-control list is hard-coded. Inspect the current form before running or adapting it in a different database version.
'
' ---
'
' # 4. Where to make a change
'
' Use this table to find the correct starting point rather than editing the first module that mentions a field.
'
' | If you need to change... | Start here | Also check |
' |---|---|---|
' | How a request is imported | `SUPP_ImportSupplierRequest_Mod.bas` | `SUPP_CreateSupplierArchiveTable.bas`, `App Main`, archive schema |
' | Main-form button behaviour | `Form_Main.cls` | The module called by that button |
' | AX supplier-code assignment | `Form_Main.cls` | `SUPP_qryNewAXSuppliers`, `SUPP_qryNextSupplierCode`, `dbo_VENDTABLE`, AX prepared table |
' | Companies House API or duplicate logic | `SUPP_SetCompaniesHouseAPIKey.bas` | `Form_GTIN.cls`, `modSUPP_FormBuilder.bas`, archive fields |
' | Companies House form layout | `modSUPP_FormBuilder.bas` | `Form_GTIN.cls`, form/subform control names |
' | HMRC VAT request/parsing | `CheckHMRCVAT_mod.bas` | `HMRC_RedactAttribute.bas`, VAT form module |
' | VAT comparison/form behaviour | `SUPP_BuildVATCheckForm_mod.bas` | `CheckHMRCVAT_mod.bas`, archive fields |
' | Verification Centre layout/status | `mod_BuildVerificationCentreForm.bas` | Called check modules, archive audit fields |
' | AX address correction | `modSUPP_AddressCheckup.bas` | `SUPP_tblSupplierAXPrepared`, AX export |
' | Bank comparison rules | `modSUPP_BankComparison.bas` | Bank form and integration |
' | External Supplier Form discovery/extraction | `modSUPP_BankSharePoint.bas` | `RequestFolders`, SharePoint URL metadata |
' | PDF discovery/extraction | `modSUPP_BankSharePoint.bas` | `modSUPP_BankIntegration.bas`, manual-entry form |
' | Bank workflow sequence/archive save | `modSUPP_BankIntegration.bas` | Comparison, SharePoint and form modules |
' | Bank verification screen/manual entry | `modSUPP_BankVerificationForm.bas` | Archive fields and integration call |
' | AX field mapping/normalisation | `modSUPP_AXPreparation1.bas` | Archive schema, prepared table |
' | AX workbook output | `modSUPP_AXExport.bas` | Prepared table, workbook template, export path |
' | Archive CSV/deletion behaviour | `modSUPP_ArchiveExport.bas` | Archive schema and confirmation process |
' | Companies House duplicate controls | `SUPP_ListComparisonControls.bas`, `SUPP_RepairComparisonControls.bas` | `ExistingItemGTIN` form |
'
' ---
'
' # 5. Important dependencies and contracts
'
' The VBA is only one part of the working application. The following items must remain aligned.
'
' ## 5.1 Access object names
'
' Many modules refer to forms, controls, tables, queries and fields by literal string names. Examples include:
'
' - `SUPP_tblSupplierArchive`
' - `SUPP_tblSupplierAXPrepared`
' - `SUPP_frmVerificationCentre`
' - `SUPP_frmBankVerification`
' - `SUPP_frmAddressCheckup`
' - `SUPP_frmVATCheck`
' - `GTIN`
' - `ExistingItemGTIN`
' - `SUPP_subCompanyComparison`
'
' Changing an object name in Access without changing its VBA references can cause runtime errors such as “can't find the field” or “can't find the object”.
'
' ## 5.2 SharePoint and linked tables
'
' The tool expects working Access links to:
'
' - `App Main`, the submitted request list.
' - `RequestFolders`, the request document library.
'
' Bank source discovery relies on metadata such as `Path`, `URL Path`, `File Type` and `Encoded Absolute URL`. In the current SharePoint link, the `Name` field can be blank, so file discovery uses the URL path to identify the actual filename. Do not revert the filename matching to `Name` without checking the linked-table data.
'
' ## 5.3 Office automation
'
' The bank extraction routines use late-bound Office automation:
'
' - Excel automation to open and read the External Supplier Form workbook.
' - Word automation to open/convert a PDF to text when the restricted PDF extraction path is used.
'
' The relevant Office applications must be installed and available to the Access process. SharePoint URLs must be accessible from the same signed-in Windows/Office session.
'
' ## 5.4 AX environment
'
' AX preparation and export depend on the current AX field mappings, linked AX data and the workbook/template structure. The export destination is configured in the VBA source. A change to an AX template header, required field or output location must be reflected in the export module and tested against the target import process.
'
' ## 5.5 API and external website dependencies
'
' - Companies House requires a valid API key in `SUPP_tblSettings` and an available API endpoint.
' - HMRC VAT validation depends on the public VAT-check page's current request/session and HTML structure.
'
' A website/API outage or markup change can affect validation without indicating a problem in the archive or AX preparation workflows.
'
' ---
'
' # 6. Safe development and deployment procedure
'
' Use this process when changing the VBA source.
'
' 1. **Identify the owning module.** Start with the table in section 4.
' 2. **Trace the call chain.** Check the form event, public entry point and helper functions that it calls.
' 3. **Check the data contract.** Confirm the Access table/query/field/control names and data types used by the code.
' 4. **Check the source and destination.** For a data change, identify whether the value belongs in the archive, prepared table, external source or export template.
' 5. **Update the relevant source module(s).** Avoid changing unrelated modules just because they are part of the same form.
' 6. **Import/replace the module in a development copy of the Access database.**
' 7. **Run Debug → Compile.** Resolve compile errors before running the workflow.
' 8. **Rebuild generated forms when their layout/control structure changes.** A saved Access form can remain on an older design even after the builder module has been updated. Use the relevant builder procedure or its documented automatic rebuild check.
' 9. **Test with a known request.** Check both a normal case and a missing/invalid-data case.
' 10. **Check the saved result.** Confirm the expected archive/prepared fields changed and unrelated source fields did not.
' 11. **Check the output.** For AX changes, inspect the generated workbook/template. For archive export, verify the CSV and deletion confirmation behaviour.
' 12. **Commit the tested source and update this guide** when the workflow or module responsibilities change.
'
' Do not treat a successful compile as proof that a workflow works. Compilation checks syntax and references that can be resolved at compile time; SharePoint links, API responses, form controls, data types and workbook layouts still need runtime testing.
'
' ---
'
' # 7. Troubleshooting guide
'
' ## “The field ... can't be found” (Access error 2465)
'
' Usually means the code refers to a control or field that is not present under that exact name in the currently loaded form/recordset.
'
' Check:
'
' 1. Is the expected control actually on the saved form?
' 2. Is the form an older generated version?
' 3. Does the code use the exact control name, including spelling?
' 4. Is the code referring to a form control when it should be referring to a recordset field, or vice versa?
'
' For dynamically generated forms, check whether the builder recreates an older form when required controls are missing.
'
' ## “The object is closed or doesn't exist” (Access error 2467)
'
' Check the form lifecycle:
'
' - Is the form open when the code accesses `Forms(...)`?
' - Did a helper open it in Design View and close it before another routine used it?
' - Is the code trying to access a form object after closing or renaming it?
' - Does the saved form object exist in the current database?
'
' Keep form-open/close ownership clear. A routine should only close a form it opened itself.
'
' ## “Invalid reference to property MaxLength” (Access error 2455)
'
' Dynamically created controls do not always expose every property in the same way as controls already saved in a form. The bank manual-entry textboxes validate digit counts in the save routine, so the builder does not need to set `MaxLength` to enforce the six/eight digit rules.
'
' ## Bank verification finds the Excel form but not the PDF
'
' The automatic PDF search is intentionally restricted to recognisable bank-document names. It does not scan every invoice or PDF in the folder.
'
' Open the request folder from the bank verification form, review the appropriate document and enter the values manually. The manual values are stored in the archive and restored on later verification runs if automatic extraction cannot find them.
'
' ## Bank verification cannot find the External Supplier Form
'
' Check the Immediate Window output from `SUPP_DiagnoseExternalSupplierForm` and `SUPP_DiagnoseBankSources`.
'
' The `RequestFolders` linked table may have blank `Name` values. The actual filename is available in `URL Path`, with the encoded file URL in `Encoded Absolute URL`. Check the request `Path`, `File Type` and URL fields before changing the matching logic.
'
' ## A bank value appears blank or wrong
'
' Trace it by source:
'
' 1. App Main fields and fallback selection.
' 2. External Supplier Form filename, URL, workbook and expected cell/label layout.
' 3. PDF filename discovery and text extraction, or the manually entered archive value.
' 4. Normalised values passed to `SUPP_CompareBankValue`.
' 5. Archive persistence and the form's displayed values.
'
' Do not assume the comparison engine is wrong until the three input values have been checked.
'
' ## AX export is wrong
'
' Compare the archive value with the prepared-table value, then compare the prepared-table value with the generated workbook. This identifies whether the problem is in source data, AX preparation mapping or export writing.
'
' ## HMRC/Companies House lookup fails
'
' Separate connectivity/API response problems from form/comparison problems. Check the HTTP status, response stage and parser output without exposing credentials or unnecessary personal data. For HMRC, use the diagnostic module to inspect page/form changes. For Companies House, confirm the API key exists in settings and the request returns a usable company profile.
'
' ---
'
' # 8. Important operating principles
'
' - **Do not overwrite the submitted request to fix an AX-prepared value.** Use the prepared layer for AX-specific corrections.
' - **Do not use the AX export as the archive export.** They have different purposes and different safeguards.
' - **Do not expand PDF searching to every file without measuring the impact.** The current restricted search plus manual review is intentional.
' - **Do not treat a missing automatic result as a confirmed mismatch.** Missing evidence requires manual intervention.
' - **Do not remove archive-export safeguards.** That workflow deletes records after confirmation.
' - **Do not hard-code API secrets.** Keep credentials in the settings mechanism.
' - **Do not rename Access controls/tables casually.** Their names are part of the VBA interface.
' - **Do not assume a generated form updates itself when its builder code changes.** Check whether the saved form needs rebuilding.
' - **Keep the archive and prepared table conceptually separate.** The archive retains the request/check history; the prepared table holds AX-ready values.
'
' ---
'
' # 9. Source inventory
'
' The source set covered by this guide contains these 20 files:
'
' | File | Type | Main responsibility |
' |---|---|---|
' | `CheckHMRCVAT_mod.bas` | Standard module | HMRC VAT request and response parsing |
' | `HMRC_RedactAttribute.bas` | Standard module | HMRC diagnostics |
' | `SUPP_BuildVATCheckForm_mod.bas` | Standard module | VAT form builder and workflow |
' | `SUPP_CreateSupplierArchiveTable.bas` | Standard module | Initial archive table creation |
' | `SUPP_ImportSupplierRequest_Mod.bas` | Standard module | Import a SharePoint request into the archive |
' | `Form_Main.cls` | Form class module | Main form button/event handling |
' | `modSUPP_AXPreparation1.bas` | Standard module | Archive-to-AX prepared mapping |
' | `modSUPP_AXExport.bas` | Standard module | AX workbook/template export |
' | `modSUPP_ArchiveExport.bas` | Standard module | Archive CSV export and confirmed clearing |
' | `SUPP_SetCompaniesHouseAPIKey.bas` | Standard module | Companies House settings, API and duplicate checks |
' | `Form_GTIN.cls` | Form class module | Companies House form event/workflow code |
' | `modSUPP_FormBuilder.bas` | Standard module | Companies House form/subform builder |
' | `modSUPP_AddressCheckup.bas` | Standard module | AX-prepared address correction |
' | `mod_BuildVerificationCentreForm.bas` | Standard module | Verification Centre and audit coordination |
' | `modSUPP_BankComparison.bas` | Standard module | Bank normalisation and comparison rules |
' | `modSUPP_BankSharePoint.bas` | Standard module | SharePoint attachment discovery and extraction |
' | `modSUPP_BankIntegration.bas` | Standard module | Live bank verification orchestration and archive persistence |
' | `modSUPP_BankVerificationForm.bas` | Standard module | Bank verification UI and manual PDF entry |
' | `SUPP_ListComparisonControls.bas` | Standard module | Companies House comparison-form inspection |
' | `SUPP_RepairComparisonControls.bas` | Standard module | Comparison-form repair and bank-source diagnostics |
'
' This inventory describes the source files reviewed on the branch named at the top. If modules are added, removed or renamed, update this table and the workflow sections so the guide remains a reliable map of the codebase.
'
