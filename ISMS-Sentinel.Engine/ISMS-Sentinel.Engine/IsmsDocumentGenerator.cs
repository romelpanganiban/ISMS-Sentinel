using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace ISMS_Sentinel.Engine
{
    [DataContract]
    internal sealed class IsmsFieldValuesDocument
    {
        [DataMember(Name = "schemaVersion", IsRequired = true)]
        public int SchemaVersion { get; set; }

        [DataMember(Name = "draft", IsRequired = true)]
        public bool Draft { get; set; }

        [DataMember(Name = "values", IsRequired = true)]
        public List<IsmsFieldValue> Values { get; set; }
    }

    [DataContract]
    internal sealed class IsmsFieldValue
    {
        [DataMember(Name = "fieldId", IsRequired = true)]
        public string FieldId { get; set; }

        [DataMember(Name = "proposedValue", IsRequired = true)]
        public string ProposedValue { get; set; }

        [DataMember(Name = "dataType", IsRequired = true)]
        public string DataType { get; set; }

        [DataMember(Name = "evidenceIds", IsRequired = true)]
        public List<string> EvidenceIds { get; set; }

        [DataMember(Name = "sourceType", IsRequired = false)]
        public string SourceType { get; set; }

        [DataMember(Name = "reviewStatus", IsRequired = true)]
        public string ReviewStatus { get; set; }
    }

    [DataContract]
    internal sealed class IsmsGenerationReport
    {
        [DataMember(Name = "schemaVersion", Order = 1)]
        public int SchemaVersion { get; set; }

        [DataMember(Name = "draft", Order = 2)]
        public bool Draft { get; set; }

        [DataMember(Name = "templateSha256", Order = 3)]
        public string TemplateSha256 { get; set; }

        [DataMember(Name = "populatedFieldIds", Order = 4)]
        public List<string> PopulatedFieldIds { get; set; }

        [DataMember(Name = "skippedFieldIds", Order = 5)]
        public List<string> SkippedFieldIds { get; set; }

        [DataMember(Name = "pendingFieldIds", Order = 6)]
        public List<string> PendingFieldIds { get; set; }

        [DataMember(Name = "evidenceReferences", Order = 7)]
        public List<string> EvidenceReferences { get; set; }

        [DataMember(Name = "errors", Order = 8)]
        public List<string> Errors { get; set; }

        [DataMember(Name = "pendingFieldReasons", Order = 9)]
        public List<IsmsPendingFieldReason> PendingFieldReasons { get; set; }

        [DataMember(Name = "sheetCoverage", Order = 10)]
        public List<IsmsSheetCoverage> SheetCoverage { get; set; }

        [DataMember(Name = "fitChecks", Order = 11)]
        public List<IsmsFitCheck> FitChecks { get; set; }

        [DataMember(Name = "preflightStatus", Order = 12)]
        public string PreflightStatus { get; set; }
    }

    [DataContract]
    internal sealed class IsmsPendingFieldReason
    {
        [DataMember(Name = "fieldId", Order = 1)]
        public string FieldId { get; set; }

        [DataMember(Name = "sheet", Order = 2)]
        public string Sheet { get; set; }

        [DataMember(Name = "reason", Order = 3)]
        public string Reason { get; set; }
    }

    [DataContract]
    internal sealed class IsmsSheetCoverage
    {
        [DataMember(Name = "sheet", Order = 1)]
        public string Sheet { get; set; }

        [DataMember(Name = "mappedFieldCount", Order = 2)]
        public int MappedFieldCount { get; set; }

        [DataMember(Name = "populatedFieldCount", Order = 3)]
        public int PopulatedFieldCount { get; set; }

        [DataMember(Name = "skippedFieldCount", Order = 4)]
        public int SkippedFieldCount { get; set; }

        [DataMember(Name = "invalidFieldCount", Order = 5)]
        public int InvalidFieldCount { get; set; }

        [DataMember(Name = "pendingFieldCount", Order = 6)]
        public int PendingFieldCount { get; set; }
    }

    internal static class IsmsDocumentGenerator
    {
        private const int SupportedSchemaVersion = 1;
        private static readonly Regex ExternalLink = new Regex(
            @"(?i)(^|[\s:])(https?://|ftp://|file://|mailto:|www\.)",
            RegexOptions.Compiled);

        public static int Run(string templatePath, string mappingPath, string evidencePath,
            string fieldValuesPath, string outputDirectory)
        {
            string template = Path.GetFullPath(templatePath);
            string mappingFile = Path.GetFullPath(mappingPath);
            string evidenceFile = Path.GetFullPath(evidencePath);
            string valuesFile = Path.GetFullPath(fieldValuesPath);
            string output = Path.GetFullPath(outputDirectory);

            ValidateInputs(template, mappingFile, evidenceFile, valuesFile, output);

            TemplateMapping mapping = ReadJson<TemplateMapping>(mappingFile);
            SystemEvidenceDocument evidence = SystemEvidenceDocument.Read(evidenceFile);
            IsmsFieldValuesDocument fieldValues = ReadJson<IsmsFieldValuesDocument>(valuesFile);

            List<string> errors = ValidateDocuments(template, mapping, evidence, fieldValues);
            if (errors.Count > 0)
                return ReportFailure(errors, mapping == null || mapping.Fields == null ? 0 : mapping.Fields.Count);

            Directory.CreateDirectory(output);
            EnsureWritableOutput(output);

            string originalHash = ComputeSha256(template);
            string extension = Path.GetExtension(template);
            if (!string.Equals(extension, ".xlsx", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(extension, ".xlsm", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(extension, ".xlsb", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Template must be an .xlsx, .xlsm, or .xlsb workbook.");

            string timestamp = DateTime.UtcNow.ToString("yyyyMMdd-HHmmssfff", CultureInfo.InvariantCulture);
            string finalPath = Path.Combine(output, Path.GetFileNameWithoutExtension(template)
                + "-ISMS-DRAFT-" + timestamp + extension);
            string temporaryPath = Path.Combine(output, "isms-draft-" + Guid.NewGuid().ToString("N") + extension);
            string reportPath = Path.Combine(output, "generation-report-" + timestamp + ".json");
            string reportTemp = reportPath + ".tmp";

            File.Copy(template, temporaryPath, false);

            Excel.Application app = null;
            Excel.Workbooks books = null;
            Excel.Workbook book = null;
            Excel.Sheets sheets = null;
            ExcelFitInspector fitInspector = null;
            IsmsGenerationReport report = new IsmsGenerationReport
            {
                SchemaVersion = SupportedSchemaVersion,
                Draft = true,
                TemplateSha256 = originalHash,
                PopulatedFieldIds = new List<string>(),
                SkippedFieldIds = new List<string>(),
                PendingFieldIds = new List<string>(),
                EvidenceReferences = new List<string>(),
                PendingFieldReasons = new List<IsmsPendingFieldReason>(),
                SheetCoverage = new List<IsmsSheetCoverage>(),
                Errors = new List<string>(),
                FitChecks = new List<IsmsFitCheck>(),
                PreflightStatus = "DISPOSABLE_COPY"
            };
            bool draftPublished = false;

            try
            {
                app = new Excel.Application();
                app.Visible = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;
                app.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                books = app.Workbooks;
                book = books.Open(temporaryPath, UpdateLinks: 0, ReadOnly: false);
                sheets = book.Worksheets;
                fitInspector = new ExcelFitInspector(books);
                Dictionary<string, string[]> shapeStates = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);

                HashSet<string> writtenTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                Dictionary<string, IsmsSheetCoverage> coverageBySheet =
                    new Dictionary<string, IsmsSheetCoverage>(StringComparer.OrdinalIgnoreCase);
                foreach (TemplateMappingField field in mapping.Fields)
                {
                    IsmsSheetCoverage coverage;
                    if (!coverageBySheet.TryGetValue(field.Sheet, out coverage))
                    {
                        coverage = new IsmsSheetCoverage { Sheet = field.Sheet };
                        coverageBySheet.Add(field.Sheet, coverage);
                    }
                    coverage.MappedFieldCount++;
                }
                Dictionary<string, IsmsFieldValue> valueByField =
                    new Dictionary<string, IsmsFieldValue>(StringComparer.OrdinalIgnoreCase);
                foreach (IsmsFieldValue value in fieldValues.Values)
                    valueByField[value.FieldId.Trim()] = value;

                foreach (TemplateMappingField field in mapping.Fields)
                {
                    IsmsSheetCoverage coverage = coverageBySheet[field.Sheet];
                    IsmsFieldValue value;
                    bool hasValue = valueByField.TryGetValue(field.Id.Trim(), out value);

                    if (string.Equals(ExcelTarget.GetTargetType(field), "unsupportedShape", StringComparison.OrdinalIgnoreCase))
                    {
                        AddPending(report, coverage, field, "unsupported-drawing-target");
                        continue;
                    }
                    if (string.Equals(field.Classification, "STATIC_CONTENT", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(field.Classification, "FORMULA", StringComparison.OrdinalIgnoreCase)
                        || !IsWritable(field))
                    {
                        report.SkippedFieldIds.Add(field.Id);
                        coverage.SkippedFieldCount++;
                        continue;
                    }

                    bool approved = string.Equals(field.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase)
                        && (!hasValue || string.Equals(value.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase));
                    if (!approved)
                    {
                        AddPending(report, coverage, field, "mapping-or-proposal-review-required");
                        continue;
                    }

                    if (!hasValue)
                    {
                        if (field.Required == true)
                            AddPending(report, coverage, field, "required-value-not-proposed");
                        else
                            AddPending(report, coverage, field, "no-approved-proposal");
                        continue;
                    }

                    if (WorkbookDiagram.IsTarget(field))
                    {
                        Excel.Worksheet diagramSheet = null;
                        try
                        {
                            diagramSheet = (Excel.Worksheet)sheets.get_Item(field.Sheet);
                            WorkbookDiagram.Insert(diagramSheet, field, value, temporaryPath + ".png");
                            report.PopulatedFieldIds.Add(field.Id);
                            report.EvidenceReferences.AddRange(value.EvidenceIds);
                            coverage.PopulatedFieldCount++;
                        }
                        catch (Exception ex) when (ex is InvalidOperationException || ex is COMException)
                        {
                            AddDiagramFailure(report, coverage, field, "diagram-insertion-failed: " + ex.Message);
                        }
                        finally { Release(diagramSheet); }
                        continue;
                    }
                    WriteField(sheets, field, value, writtenTargets, report, shapeStates);
                    IsmsFitCheck fit = InspectWrittenField(sheets, field, fitInspector, shapeStates);
                    report.FitChecks.Add(fit);
                    if (fit.Status == "FAILED")
                        report.Errors.Add(field.Sheet + "!" + fit.Target + ": " + fit.Reason);
                    if (fit.Status == "UNVERIFIED")
                        AddPending(report, coverage, field, "content-fit-unverified: " + fit.Reason);
                    else
                        coverage.PopulatedFieldCount++;
                }
                report.SheetCoverage.AddRange(coverageBySheet.Values);
                if (report.Errors.Count > 0)
                    return RejectPreflight(reportPath, reportTemp, report, mapping, coverageBySheet);

                book.Save();

                fitInspector.Dispose();
                fitInspector = null;
                Release(sheets);
                sheets = null;
                book.Close(true);
                Release(book);
                book = null;
                Release(books);
                books = null;
                app.Quit();
                Release(app);
                app = null;

                VerifyWorkbook(temporaryPath, mapping, report, shapeStates, valueByField, coverageBySheet);
                if (!string.Equals(ComputeSha256(template), originalHash, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("The original template changed during generation.");
                if (report.Errors.Count > 0)
                    return RejectPreflight(reportPath, reportTemp, report, mapping, coverageBySheet);
                report.PreflightStatus = report.PendingFieldIds.Count == 0 ? "SCREEN_LAYOUT_VERIFIED" : "REVIEW_REQUIRED";

                if (File.Exists(finalPath))
                    throw new IOException("A generated draft with the same name already exists.");
                if (File.Exists(reportPath))
                    throw new IOException("A generation report with the same name already exists.");

                WriteReport(reportPath, reportTemp, report);
                File.Move(temporaryPath, finalPath);
                draftPublished = true;
                File.Move(reportTemp, reportPath);

                Console.WriteLine("Populated fields: " + report.PopulatedFieldIds.Count);
                Console.WriteLine("Skipped fields: " + report.SkippedFieldIds.Count);
                Console.WriteLine("Pending fields: " + report.PendingFieldIds.Count);
                Console.WriteLine("Draft workbook: " + finalPath);
                Console.WriteLine("Generation report: " + reportPath);
                Console.WriteLine(report.PendingFieldIds.Count > 0
                    ? "Status: NEEDS_REVIEW - DRAFT ONLY"
                    : "Status: READY - DRAFT ONLY");
                return 0;
            }
            catch
            {
                if (draftPublished)
                    DeleteIfExists(finalPath);
                DeleteIfExists(reportTemp);
                throw;
            }
            finally
            {
                if (fitInspector != null) fitInspector.Dispose();
                Release(sheets);
                if (book != null)
                {
                    try { book.Close(false); }
                    catch { }
                }
                Release(book);
                Release(books);
                if (app != null)
                {
                    try { app.Quit(); }
                    catch { }
                }
                Release(app);
                DeleteIfExists(temporaryPath);
            }
        }

        private static int RejectPreflight(string reportPath, string reportTemp, IsmsGenerationReport report,
            TemplateMapping mapping, Dictionary<string, IsmsSheetCoverage> coverageBySheet)
        {
            report.PreflightStatus = "REJECTED_NO_DRAFT";
            var accountedFor = new HashSet<string>(report.PendingFieldIds, StringComparer.OrdinalIgnoreCase);
            accountedFor.UnionWith(report.SkippedFieldIds);
            var failedFitReasons = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (IsmsFitCheck fit in report.FitChecks)
                if (fit.Status == "FAILED")
                    failedFitReasons.Add(fit.FieldId, "content-fit-failed: " + fit.Reason);
            foreach (IsmsPendingFieldReason pending in report.PendingFieldReasons)
            {
                string reason;
                if (failedFitReasons.TryGetValue(pending.FieldId, out reason))
                    pending.Reason = reason;
            }

            foreach (TemplateMappingField field in mapping.Fields)
                if (!accountedFor.Contains(field.Id))
                {
                    string reason;
                    AddPending(report, coverageBySheet[field.Sheet], field,
                        failedFitReasons.TryGetValue(field.Id, out reason)
                            ? reason
                            : "Proposal not published because disposable-copy preflight rejected the draft.");
                }
            report.PopulatedFieldIds.Clear();
            report.EvidenceReferences.Clear();
            foreach (IsmsSheetCoverage coverage in report.SheetCoverage)
                coverage.PopulatedFieldCount = 0;
            WriteReport(reportPath, reportTemp, report);
            File.Move(reportTemp, reportPath);
            foreach (string error in report.Errors) Console.Error.WriteLine("Preflight: " + error);
            Console.Error.WriteLine("Status: FAILED - disposable-copy preflight rejected; no draft generated.");
            Console.WriteLine("Generation report: " + reportPath);
            return 1;
        }

        private static void ValidateInputs(string template, string mapping, string evidence,
            string fieldValues, string output)
        {
            if (!File.Exists(template)) throw new FileNotFoundException("Template file not found.", template);
            if (!File.Exists(mapping)) throw new FileNotFoundException("Mapping file not found.", mapping);
            if (!File.Exists(evidence)) throw new FileNotFoundException("Evidence file not found.", evidence);
            if (!File.Exists(fieldValues)) throw new FileNotFoundException("Field-values file not found.", fieldValues);
            if (IsSameOrChild(output, Path.GetDirectoryName(template)))
                throw new ArgumentException("Output directory must not be inside the template directory.");
            EnsureNoReparse(output);
        }

        private static void EnsureWritableOutput(string output)
        {
            if (!Directory.Exists(output))
                throw new ArgumentException("Output directory could not be created.");
        }

        private static List<string> ValidateDocuments(string template, TemplateMapping mapping,
            SystemEvidenceDocument evidence, IsmsFieldValuesDocument fieldValues)
        {
            List<string> errors = new List<string>();
            if (mapping == null) return AddError(errors, "Mapping document is empty.");
            if (mapping.SchemaVersion != SupportedSchemaVersion)
                errors.Add("Mapping schemaVersion must be " + SupportedSchemaVersion + ".");
            if (!string.Equals(mapping.TemplateSha256, ComputeSha256(template), StringComparison.OrdinalIgnoreCase))
                errors.Add("templateSha256 does not match the supplied workbook.");
            if (mapping.Fields == null)
            {
                errors.Add("Mapping fields must be an array.");
                return errors;
            }

            HashSet<string> fieldIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            bool hasDiagram = false;
            foreach (TemplateMappingField field in mapping.Fields)
            {
                if (field == null || string.IsNullOrWhiteSpace(field.Id))
                {
                    errors.Add("Every mapping field must have an id.");
                    continue;
                }
                if (!fieldIds.Add(field.Id.Trim()))
                    errors.Add("Mapping field IDs must be unique.");
                if (WorkbookDiagram.IsTarget(field))
                {
                    if (hasDiagram || !WorkbookDiagram.IsValidMapping(field)
                        || !string.Equals(Path.GetExtension(template), ".xlsx", StringComparison.OrdinalIgnoreCase))
                        errors.Add("Only one valid diagram insertion target in an .xlsx workbook is supported.");
                    hasDiagram = true;
                }
            }

            if (evidence == null)
                errors.Add("Evidence document is empty.");
            else if (evidence.SchemaVersion != 1)
                errors.Add("Evidence schemaVersion must be 1.");
            else
            {
                string provenanceError;
                if (!SystemEvidenceValidation.Validate(evidence, null, out provenanceError))
                    errors.Add(provenanceError);
            }

            Dictionary<string, TemplateMappingField> mappingById =
                new Dictionary<string, TemplateMappingField>(StringComparer.OrdinalIgnoreCase);
            foreach (TemplateMappingField field in mapping.Fields)
                if (field != null && !string.IsNullOrWhiteSpace(field.Id))
                    mappingById[field.Id.Trim()] = field;

            if (fieldValues == null)
                errors.Add("Field-values document is empty.");
            else
            {
                if (fieldValues.SchemaVersion != SupportedSchemaVersion)
                    errors.Add("Field-values schemaVersion must be " + SupportedSchemaVersion + ".");
                if (!fieldValues.Draft)
                    errors.Add("Field-values draft must be true.");
                if (fieldValues.Values == null)
                    errors.Add("Field-values values must be an array.");
                else
                {
                    HashSet<string> valueIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (IsmsFieldValue value in fieldValues.Values)
                    {
                        if (value == null || string.IsNullOrWhiteSpace(value.FieldId))
                        {
                            errors.Add("Every field value must have a fieldId.");
                            continue;
                        }
                        if (!valueIds.Add(value.FieldId.Trim()))
                            errors.Add("Field-value fieldIds must be unique.");
                        if (!fieldIds.Contains(value.FieldId.Trim()))
                            errors.Add("Field value references unknown field '" + value.FieldId + "'.");
                        if (!string.Equals(value.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase)
                            && !string.Equals(value.ReviewStatus, "pending_review", StringComparison.OrdinalIgnoreCase))
                            errors.Add("Field value '" + value.FieldId + "' has an invalid reviewStatus.");
                        if (value.EvidenceIds == null)
                        {
                            errors.Add("Field value '" + value.FieldId + "' must contain an evidenceIds array.");
                        }
                        else
                        {
                            if (HasUnsafeValue(value.ProposedValue))
                                errors.Add("Field value '" + value.FieldId + "' is formula or external-link unsafe.");
                            if (!IsValidTypedValue(value.ProposedValue, value.DataType))
                                errors.Add("Field value '" + value.FieldId + "' has an invalid typed value.");
                            TemplateMappingField mappedField;
                            if (!mappingById.TryGetValue(value.FieldId.Trim(), out mappedField)
                                || !SystemEvidenceValidation.HasValidEvidenceSource(mappedField, value, evidence))
                                errors.Add("Field value '" + value.FieldId + "' has no valid, relevant evidence or human-input source.");
                        }
                    }
                }
            }
            return errors;
        }

        private static List<string> AddError(List<string> errors, string message)
        {
            errors.Add(message);
            return errors;
        }

        private static void WriteField(Excel.Sheets sheets, TemplateMappingField field,
            IsmsFieldValue value, HashSet<string> writtenTargets, IsmsGenerationReport report,
            Dictionary<string, string[]> shapeStates)
        {
            Excel.Worksheet worksheet = null;
            Excel.Range target = null;
            Excel.Range cells = null;
            Excel.Range merge = null;
            try
            {
                worksheet = (Excel.Worksheet)sheets.get_Item(field.Sheet);
                if (!ExcelTarget.IsCell(field))
                {
                    string shapeError;
                    if (!ExcelTarget.ValidateShape(worksheet, field, true, out shapeError))
                        throw new InvalidOperationException(shapeError);

                    Excel.Shape shape = ExcelTarget.FindShape(worksheet, field.ShapeName);
                    if (shape == null)
                        throw new InvalidOperationException("Approved shape target was not found.");
                    try
                    {
                        string shapeKey = ExcelTarget.GetIdentity(field, worksheet.Name, null);
                        if (!writtenTargets.Add(shapeKey))
                            throw new InvalidOperationException("A workbook target is duplicated.");
                        shapeStates.Add(field.Id, new[]
                        {
                            ExcelTarget.GetShapeGeometrySignature(shape), ExcelTarget.GetShapeStyleSignature(shape)
                        });
                        ExcelTarget.WriteShapeText(shape, value.ProposedValue);
                    }
                    finally
                    {
                        Release(shape);
                    }

                    report.PopulatedFieldIds.Add(field.Id);
                    foreach (string evidenceId in value.EvidenceIds)
                        report.EvidenceReferences.Add(evidenceId);
                    return;
                }

                target = worksheet.get_Range(field.Address.Trim(), Type.Missing);
                cells = target.Cells;
                if (cells.Count != 1)
                    throw new InvalidOperationException("Writable field does not target one cell.");

                if (Convert.ToBoolean(target.MergeCells))
                {
                    merge = target.MergeArea;
                    Excel.Range mergeCells = merge.Cells;
                    Excel.Range anchor = null;
                    try
                    {
                        anchor = (Excel.Range)mergeCells[1, 1];
                        if (target.Row != anchor.Row || target.Column != anchor.Column)
                            throw new InvalidOperationException("Writable field does not target a merged-cell anchor.");
                    }

                    finally
                    {
                        Release(anchor);
                        Release(mergeCells);
                    }
                }

                if (Convert.ToBoolean(target.HasFormula))
                    throw new InvalidOperationException("A proposed value targets a formula cell.");
                if (worksheet.ProtectContents && Convert.ToBoolean(target.Locked))
                    throw new InvalidOperationException("A proposed value targets a locked cell.");

                string targetAddress = ExcelTarget.GetAddress(target);
                string key = ExcelTarget.GetIdentity(field, worksheet.Name, targetAddress);
                if (!writtenTargets.Add(key))
                    throw new InvalidOperationException("A workbook target is duplicated.");

                target.Value2 = value.ProposedValue;
                report.PopulatedFieldIds.Add(field.Id);
                foreach (string evidenceId in value.EvidenceIds)
                    report.EvidenceReferences.Add(evidenceId);
            }
            finally
            {
                Release(merge);
                Release(cells);
                Release(target);
                Release(worksheet);
            }
        }

        private static void AddPending(IsmsGenerationReport report, IsmsSheetCoverage coverage,
            TemplateMappingField field, string reason)
        {
            report.PendingFieldIds.Add(field.Id);
            report.PendingFieldReasons.Add(new IsmsPendingFieldReason
            {
                FieldId = field.Id,
                Sheet = field.Sheet,
                Reason = reason
            });
            coverage.PendingFieldCount++;
        }

        private static void AddDiagramFailure(IsmsGenerationReport report, IsmsSheetCoverage coverage,
            TemplateMappingField field, string reason)
        {
            report.Errors.Add(field.Sheet + "!" + field.Address + ": " + reason);
            AddPending(report, coverage, field, reason);
        }

        private static bool IsWritable(TemplateMappingField field)
        {
            if (field == null || string.IsNullOrWhiteSpace(field.PopulationMethod))
                return false;
            string method = field.PopulationMethod.Trim();
            return !string.Equals(method, "NONE", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(method, "PRESERVE", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(method, "READ_ONLY", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(method, "READONLY", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsValidTypedValue(string proposedValue, string dataType)
        {
            if (proposedValue == null) return false;
            if (string.IsNullOrWhiteSpace(dataType) || string.Equals(dataType, "text", StringComparison.OrdinalIgnoreCase)
                || string.Equals(dataType, "string", StringComparison.OrdinalIgnoreCase))
                return proposedValue.Length <= 32767;
            if (string.Equals(dataType, "boolean", StringComparison.OrdinalIgnoreCase))
                return string.Equals(proposedValue, "true", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(proposedValue, "false", StringComparison.OrdinalIgnoreCase);
            if (string.Equals(dataType, "integer", StringComparison.OrdinalIgnoreCase))
                return Regex.IsMatch(proposedValue, @"^[+-]?\d+$");
            if (string.Equals(dataType, "number", StringComparison.OrdinalIgnoreCase)
                || string.Equals(dataType, "decimal", StringComparison.OrdinalIgnoreCase))
            {
                decimal number;
                return decimal.TryParse(proposedValue, NumberStyles.Number, CultureInfo.InvariantCulture, out number);
            }
            if (string.Equals(dataType, "date", StringComparison.OrdinalIgnoreCase))
            {
                DateTime date;
                return DateTime.TryParse(proposedValue, CultureInfo.InvariantCulture,
                    DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeUniversal, out date);
            }
            return false;
        }

        private static bool HasUnsafeValue(string value)
        {
            if (string.IsNullOrEmpty(value)) return false;
            string trimmed = value.TrimStart();
            if (trimmed.Length > 0 && (trimmed[0] == '=' || trimmed[0] == '+' || trimmed[0] == '-' || trimmed[0] == '@'))
                return true;
            if (ExternalLink.IsMatch(trimmed))
                return true;
            return false;
        }

        private static T ReadJson<T>(string path)
        {
            DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(T),
                new DataContractJsonSerializerSettings { MaxItemsInObjectGraph = 100000 });
            using (FileStream stream = File.OpenRead(path))
                return (T)serializer.ReadObject(stream);
        }

        private static IsmsFitCheck InspectWrittenField(Excel.Sheets sheets, TemplateMappingField field,
            ExcelFitInspector inspector, Dictionary<string, string[]> shapeStates)
        {
            Excel.Worksheet worksheet = null;
            Excel.Range cell = null;
            Excel.Shape shape = null;
            try
            {
                worksheet = (Excel.Worksheet)sheets.get_Item(field.Sheet);
                if (ExcelTarget.IsCell(field))
                {
                    cell = worksheet.get_Range(field.Address, Type.Missing);
                    return inspector.CheckCell(field, cell);
                }
                shape = ExcelTarget.FindShape(worksheet, field.ShapeName);
                if (shape == null) throw new InvalidOperationException("Written shape is missing.");
                string[] before = shapeStates[field.Id];
                string geometry = ExcelTarget.GetShapeGeometrySignature(shape);
                string style = ExcelTarget.GetShapeStyleSignature(shape);
                if (before[0] != geometry || before[1] != style)
                    return ExcelFitInspector.Result(field, "FAILED",
                        "Proposed text changes original shape geometry or style (including AutoSize/wrap). Before: "
                        + before[0] + "; after: " + geometry + "; style changed: " + (before[1] != style) + ".");
                return inspector.CheckShape(field, shape);
            }
            finally { Release(shape); Release(cell); Release(worksheet); }
        }

        private static void VerifyWorkbook(string path, TemplateMapping mapping, IsmsGenerationReport report,
            Dictionary<string, string[]> shapeStates, Dictionary<string, IsmsFieldValue> values,
            Dictionary<string, IsmsSheetCoverage> coverageBySheet)
        {
            Excel.Application app = null;
            Excel.Workbooks books = null;
            Excel.Workbook book = null;
            Excel.Sheets sheets = null;
            ExcelFitInspector inspector = null;
            try
            {
                app = new Excel.Application();
                app.Visible = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;
                app.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                books = app.Workbooks;
                book = books.Open(path, UpdateLinks: 0, ReadOnly: true);
                sheets = book.Worksheets;
                inspector = new ExcelFitInspector(books);
                report.FitChecks.Clear();
                foreach (TemplateMappingField field in mapping.Fields)
                    if (report.PopulatedFieldIds.Contains(field.Id))
                    {
                        if (WorkbookDiagram.IsTarget(field))
                        {
                            Excel.Worksheet worksheet = null;
                            string failure = null;
                            try
                            {
                                worksheet = (Excel.Worksheet)sheets.get_Item(field.Sheet);
                                if (!WorkbookDiagram.Matches(worksheet, field, values[field.Id.Trim()], path))
                                    failure = "Inserted diagram did not match approved graph or placement.";
                            }
                            catch (Exception ex) when (ex is InvalidOperationException || ex is COMException)
                            {
                                failure = ex.Message;
                            }
                            finally { Release(worksheet); }
                            if (failure != null)
                                AddDiagramFailure(report, coverageBySheet[field.Sheet], field,
                                    "diagram-verification-failed: " + failure);
                            continue;
                        }
                        IsmsFitCheck fit = InspectWrittenField(sheets, field, inspector, shapeStates);
                        report.FitChecks.Add(fit);
                        if (fit.Status == "FAILED")
                            report.Errors.Add(field.Sheet + "!" + fit.Target + ": " + fit.Reason);
                        if (fit.Status == "UNVERIFIED" && !report.PendingFieldIds.Contains(field.Id))
                        {
                            IsmsSheetCoverage coverage = coverageBySheet[field.Sheet];
                            coverage.PopulatedFieldCount--;
                            AddPending(report, coverage, field, "content-fit-unverified after reopen: " + fit.Reason);
                        }
                    }
            }
            finally
            {
                if (inspector != null) inspector.Dispose();
                Release(sheets);
                if (book != null)
                {
                    try { book.Close(false); }
                    catch { }
                }
                Release(book);
                Release(books);
                if (app != null)
                {
                    try { app.Quit(); }
                    catch { }
                }
                Release(app);
            }
        }

        private static void WriteReport(string reportPath, string reportTemp, IsmsGenerationReport report)
        {
            report.EvidenceReferences.Sort(StringComparer.OrdinalIgnoreCase);
            report.PopulatedFieldIds.Sort(StringComparer.OrdinalIgnoreCase);
            report.SkippedFieldIds.Sort(StringComparer.OrdinalIgnoreCase);
            report.PendingFieldIds.Sort(StringComparer.OrdinalIgnoreCase);

            DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(IsmsGenerationReport),
                new DataContractJsonSerializerSettings { MaxItemsInObjectGraph = 100000 });
            using (FileStream stream = File.Create(reportTemp))
                serializer.WriteObject(stream, report);
        }

        private static int ReportFailure(List<string> errors, int fieldCount)
        {
            Console.WriteLine("Fields: " + fieldCount);
            Console.WriteLine("Errors: " + errors.Count);
            foreach (string error in errors)
                Console.Error.WriteLine("Error: " + error);
            Console.WriteLine("Status: FAILED");
            return 1;
        }

        private static string ComputeSha256(string path)
        {
            using (SHA256 sha256 = SHA256.Create())
            using (FileStream stream = File.OpenRead(path))
            {
                byte[] hash = sha256.ComputeHash(stream);
                StringBuilder result = new StringBuilder(hash.Length * 2);
                foreach (byte value in hash)
                    result.Append(value.ToString("x2"));
                return result.ToString();
            }
        }

        private static bool IsSameOrChild(string candidate, string parent)
        {
            if (string.IsNullOrWhiteSpace(candidate) || string.IsNullOrWhiteSpace(parent))
                return false;
            string candidateFull = Path.GetFullPath(candidate).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                + Path.DirectorySeparatorChar;
            string parentFull = Path.GetFullPath(parent).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                + Path.DirectorySeparatorChar;
            return candidateFull.StartsWith(parentFull, StringComparison.OrdinalIgnoreCase);
        }

        private static void EnsureNoReparse(string path)
        {
            string full = Path.GetFullPath(path);
            DirectoryInfo directory = Directory.Exists(full) ? new DirectoryInfo(full) : new DirectoryInfo(Path.GetDirectoryName(full));
            while (directory != null)
            {
                if ((directory.Attributes & FileAttributes.ReparsePoint) != 0)
                    throw new ArgumentException("Output or its ancestors cannot be reparse points.");
                directory = directory.Parent;
            }
        }

        private static void DeleteIfExists(string path)
        {
            if (File.Exists(path))
                File.Delete(path);
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value))
                Marshal.ReleaseComObject(value);
        }

        public static string SanitizeFailure(Exception exception)
        {
            if (exception is ArgumentException)
                return "Invalid generator input or output path.";
            if (exception is UnauthorizedAccessException || exception is SecurityException)
                return "Access denied while opening or writing the template draft.";
            if (exception is IOException)
                return "I/O failure while generating or publishing the draft.";
            if (exception is InvalidOperationException)
                return "Generation validation failed.";
            return "Document generation failed (" + exception.GetType().Name + ").";
        }
    }
}
