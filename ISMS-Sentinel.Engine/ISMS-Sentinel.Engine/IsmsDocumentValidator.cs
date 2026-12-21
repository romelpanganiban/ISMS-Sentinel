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
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace ISMS_Sentinel.Engine
{
    [DataContract]
    internal sealed class IsmsGenerationReportForValidation
    {
        [DataMember(Name = "schemaVersion")]
        public int SchemaVersion { get; set; }

        [DataMember(Name = "draft")]
        public bool Draft { get; set; }

        [DataMember(Name = "templateSha256")]
        public string TemplateSha256 { get; set; }

        [DataMember(Name = "populatedFieldIds")]
        public List<string> PopulatedFieldIds { get; set; }

        [DataMember(Name = "skippedFieldIds")]
        public List<string> SkippedFieldIds { get; set; }

        [DataMember(Name = "pendingFieldIds")]
        public List<string> PendingFieldIds { get; set; }

        [DataMember(Name = "evidenceReferences")]
        public List<string> EvidenceReferences { get; set; }

        [DataMember(Name = "pendingFieldReasons")]
        public List<IsmsPendingFieldReason> PendingFieldReasons { get; set; }
    }

    [DataContract]
    internal sealed class IsmsValidationIssue
    {
        [DataMember(Name = "severity", Order = 1)]
        public string Severity { get; set; }

        [DataMember(Name = "category", Order = 2)]
        public string Category { get; set; }

        [DataMember(Name = "fieldId", Order = 3)]
        public string FieldId { get; set; }

        [DataMember(Name = "evidenceIds", Order = 4)]
        public List<string> EvidenceIds { get; set; }

        [DataMember(Name = "message", Order = 5)]
        public string Message { get; set; }
    }

    [DataContract]
    internal sealed class IsmsValidationReport
    {
        [DataMember(Name = "schemaVersion", Order = 1)]
        public int SchemaVersion { get; set; }

        [DataMember(Name = "status", Order = 2)]
        public string Status { get; set; }

        [DataMember(Name = "templateSha256", Order = 3)]
        public string TemplateSha256 { get; set; }

        [DataMember(Name = "validFieldCount", Order = 4)]
        public int ValidFieldCount { get; set; }

        [DataMember(Name = "invalidFieldCount", Order = 5)]
        public int InvalidFieldCount { get; set; }

        [DataMember(Name = "pendingFieldCount", Order = 6)]
        public int PendingFieldCount { get; set; }

        [DataMember(Name = "evidenceReferenceCount", Order = 7)]
        public int EvidenceReferenceCount { get; set; }

        [DataMember(Name = "issues", Order = 8)]
        public List<IsmsValidationIssue> Issues { get; set; }

        [DataMember(Name = "pendingFieldReasons", Order = 9)]
        public List<IsmsPendingFieldReason> PendingFieldReasons { get; set; }

        [DataMember(Name = "sheetCoverage", Order = 10)]
        public List<IsmsSheetCoverage> SheetCoverage { get; set; }

        [DataMember(Name = "fitChecks", Order = 11)]
        public List<IsmsFitCheck> FitChecks { get; set; }

        [DataMember(Name = "mappedFieldCount", Order = 12)]
        public int MappedFieldCount { get; set; }

        [DataMember(Name = "skippedFieldCount", Order = 13)]
        public int SkippedFieldCount { get; set; }

        [DataMember(Name = "readbackMatchFieldCount", Order = 14)]
        public int ReadbackMatchFieldCount { get; set; }

        [DataMember(Name = "readbackMatchFieldIds", Order = 15)]
        public List<string> ReadbackMatchFieldIds { get; set; }

        [DataMember(Name = "errorIssueCount", Order = 16)]
        public int ErrorIssueCount { get; set; }

        [DataMember(Name = "reviewIssueCount", Order = 17)]
        public int ReviewIssueCount { get; set; }

        [DataMember(Name = "errorFieldIds", Order = 18)]
        public List<string> ErrorFieldIds { get; set; }

        [DataMember(Name = "reviewFieldIds", Order = 19)]
        public List<string> ReviewFieldIds { get; set; }

        [DataMember(Name = "workbookErrorIssueCount", Order = 20)]
        public int WorkbookErrorIssueCount { get; set; }

        [DataMember(Name = "workbookReviewIssueCount", Order = 21)]
        public int WorkbookReviewIssueCount { get; set; }
    }

    internal static class IsmsDocumentValidator
    {
        private const int SupportedSchemaVersion = 1;
        private const int MaximumComparedCells = 100000;

        public static int Run(string templatePath, string mappingPath, string evidencePath,
            string fieldValuesPath, string generatedWorkbookPath, string generationReportPath,
            string outputDirectory)
        {
            string template = Path.GetFullPath(templatePath);
            string mappingFile = Path.GetFullPath(mappingPath);
            string evidenceFile = Path.GetFullPath(evidencePath);
            string valuesFile = Path.GetFullPath(fieldValuesPath);
            string generated = Path.GetFullPath(generatedWorkbookPath);
            string reportFile = Path.GetFullPath(generationReportPath);
            string output = Path.GetFullPath(outputDirectory);

            ValidateInputFiles(template, mappingFile, evidenceFile, valuesFile, generated, reportFile, output);

            TemplateMapping mapping = ReadJson<TemplateMapping>(mappingFile);
            SystemEvidenceDocument evidence = ReadJson<SystemEvidenceDocument>(evidenceFile);
            IsmsFieldValuesDocument values = ReadJson<IsmsFieldValuesDocument>(valuesFile);
            IsmsGenerationReportForValidation generationReport =
                ReadJson<IsmsGenerationReportForValidation>(reportFile);

            IsmsValidationReport report = new IsmsValidationReport
            {
                SchemaVersion = SupportedSchemaVersion,
                Status = "INVALID",
                TemplateSha256 = ComputeSha256(template),
                ValidFieldCount = 0,
                InvalidFieldCount = 0,
                PendingFieldCount = 0,
                EvidenceReferenceCount = 0,
                Issues = new List<IsmsValidationIssue>(),
                PendingFieldReasons = new List<IsmsPendingFieldReason>(),
                SheetCoverage = new List<IsmsSheetCoverage>(),
                FitChecks = new List<IsmsFitCheck>(),
                ReadbackMatchFieldIds = new List<string>(),
                ErrorFieldIds = new List<string>(),
                ReviewFieldIds = new List<string>()
            };

            ValidateDocumentInputs(template, mapping, evidence, values, generationReport, report);

            Excel.Application app = null;
            Excel.Application originalApp = null;
            Excel.Workbooks books = null;
            Excel.Workbooks originalBooks = null;
            Excel.Workbook originalBook = null;
            Excel.Workbook generatedBook = null;
            Excel.Sheets originalSheets = null;
            Excel.Sheets generatedSheets = null;
            ExcelFitInspector fitInspector = null;
            try
            {
                app = new Excel.Application();
                app.Visible = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;
                app.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                books = app.Workbooks;
                // Excel can leak drawing-coordinate context between open workbooks.
                originalApp = new Excel.Application();
                originalApp.Visible = false;
                originalApp.DisplayAlerts = false;
                originalApp.EnableEvents = false;
                originalApp.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                originalBooks = originalApp.Workbooks;
                originalBook = originalBooks.Open(template, UpdateLinks: 0, ReadOnly: true);
                generatedBook = books.Open(generated, UpdateLinks: 0, ReadOnly: true);
                originalSheets = originalBook.Worksheets;
                generatedSheets = generatedBook.Worksheets;
                fitInspector = new ExcelFitInspector(books);

                ValidateWorkbookStructure(originalSheets, generatedSheets, report);
                ValidateApprovedValues(originalSheets, generatedSheets, mapping, evidence, values, report, fitInspector, generated);
                fitInspector.Dispose();
                fitInspector = null;
                ValidatePreservation(originalSheets, generatedSheets, mapping, values, generationReport, report);
            }
            finally
            {
                if (fitInspector != null) fitInspector.Dispose();
                Release(generatedSheets);
                Release(originalSheets);
                CloseReadOnly(generatedBook);
                CloseReadOnly(originalBook);
                Release(generatedBook);
                Release(originalBook);
                Release(originalBooks);
                Release(books);
                if (app != null)
                {
                    try { app.Quit(); }
                    catch { }
                }
                Release(app);
                if (originalApp != null)
                {
                    try { originalApp.Quit(); }
                    finally { Release(originalApp); }
                }
            }

            BuildCoverage(mapping, generationReport, report);
            SetStatus(report);
            Directory.CreateDirectory(output);
            EnsureNoReparse(output);
            WriteReports(output, report);

            Console.WriteLine("Valid fields: " + report.ValidFieldCount);
            Console.WriteLine("Invalid fields: " + report.InvalidFieldCount);
            Console.WriteLine("Pending fields: " + report.PendingFieldCount);
            Console.WriteLine("Skipped fields: " + report.SkippedFieldCount);
            Console.WriteLine("Readback-matched fields (independent of fit): " + report.ReadbackMatchFieldCount);
            Console.WriteLine("Error issues: " + report.ErrorIssueCount);
            Console.WriteLine("Review issues: " + report.ReviewIssueCount);
            Console.WriteLine("Evidence references: " + report.EvidenceReferenceCount);
            Console.WriteLine("Status: " + report.Status);

            if (report.Status == "INVALID")
                return 1;
            if (report.Status == "NEEDS_REVIEW")
                return 2;
            return 0;
        }

        private static void ValidateDocumentInputs(string template, TemplateMapping mapping,
            SystemEvidenceDocument evidence, IsmsFieldValuesDocument values,
            IsmsGenerationReportForValidation generationReport, IsmsValidationReport report)
        {
            string hash = ComputeSha256(template);
            if (mapping == null)
                AddIssue(report, "ERROR", "mapping", null, null, "Mapping document is empty.");
            else
            {
                if (mapping.SchemaVersion != 1)
                    AddIssue(report, "ERROR", "mapping", null, null, "Unsupported mapping schema.");
                if (!string.Equals(mapping.TemplateSha256, hash, StringComparison.OrdinalIgnoreCase))
                    AddIssue(report, "ERROR", "hash", null, null, "Mapping template hash mismatch.");
                if (mapping.Fields == null)
                    AddIssue(report, "ERROR", "mapping", null, null, "Mapping fields are missing.");
            }
            if (evidence == null || evidence.SchemaVersion != 1)
                AddIssue(report, "ERROR", "evidence", null, null, "Evidence document is missing or unsupported.");
            else
            {
                string provenanceError;
                if (!SystemEvidenceValidation.Validate(evidence, null, out provenanceError))
                    AddIssue(report, "ERROR", "evidence-provenance", null, null, provenanceError);
            }
            if (values == null)
                AddIssue(report, "ERROR", "field-values", null, null, "Field-values document is missing.");
            else
            {
                if (values.SchemaVersion != 1)
                    AddIssue(report, "ERROR", "field-values", null, null, "Unsupported field-values schema.");
                if (!values.Draft)
                    AddIssue(report, "ERROR", "field-values", null, null, "Field-values document is not marked draft.");
            }
            if (generationReport == null)
            {
                AddIssue(report, "ERROR", "generation-report", null, null, "Generation report is missing.");
            }
            else
            {
                if (generationReport.SchemaVersion != 1)
                    AddIssue(report, "ERROR", "generation-report", null, null, "Unsupported generation-report schema.");
                if (!generationReport.Draft)
                    AddIssue(report, "ERROR", "generation-report", null, null, "Generation report is not marked draft.");
                if (!string.Equals(generationReport.TemplateSha256, hash, StringComparison.OrdinalIgnoreCase))
                    AddIssue(report, "ERROR", "hash", null, null, "Generation report template hash mismatch.");
            }
        }

        private static void ValidateWorkbookStructure(Excel.Sheets original, Excel.Sheets generated,
            IsmsValidationReport report)
        {
            if (original.Count != generated.Count)
            {
                AddIssue(report, "ERROR", "structure", null, null, "Worksheet count differs.");
                return;
            }
            for (int i = 1; i <= original.Count; i++)
            {
                Excel.Worksheet originalSheet = null;
                Excel.Worksheet generatedSheet = null;
                try
                {
                    originalSheet = (Excel.Worksheet)original[i];
                    generatedSheet = (Excel.Worksheet)generated[i];
                    if (!string.Equals(originalSheet.Name, generatedSheet.Name, StringComparison.Ordinal))
                        AddIssue(report, "ERROR", "structure", null, null,
                            "Worksheet order or name differs at position " + i.ToString(CultureInfo.InvariantCulture) + ".");
                    if (Convert.ToBoolean(originalSheet.ProtectContents) != Convert.ToBoolean(generatedSheet.ProtectContents))
                        AddIssue(report, "ERROR", "protection", null, null,
                            "Worksheet protection differs on " + originalSheet.Name + ".");
                }
                finally
                {
                    Release(generatedSheet);
                    Release(originalSheet);
                }
            }
        }

        private static void ValidateApprovedValues(Excel.Sheets original, Excel.Sheets generated,
            TemplateMapping mapping, SystemEvidenceDocument evidence, IsmsFieldValuesDocument values,
            IsmsValidationReport report, ExcelFitInspector fitInspector, string generatedPath)
        {
            if (mapping == null || mapping.Fields == null || values == null || values.Values == null)
            {
                AddIssue(report, "ERROR", "field-values", null, null,
                    "Mapped values could not be validated because mapping fields or proposed values are missing.");
                return;
            }

            HashSet<string> evidenceIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (evidence != null && evidence.Findings != null)
                foreach (SystemEvidenceFinding finding in evidence.Findings)
                    if (finding != null && !string.IsNullOrWhiteSpace(finding.EvidenceId))
                        evidenceIds.Add(finding.EvidenceId.Trim());

            Dictionary<string, IsmsFieldValue> valueById =
                new Dictionary<string, IsmsFieldValue>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> duplicateValues = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (IsmsFieldValue value in values.Values)
            {
                if (value == null || string.IsNullOrWhiteSpace(value.FieldId))
                {
                    AddIssue(report, "ERROR", "field-values", null, null, "A proposed value has no field ID.");
                    continue;
                }
                if (!duplicateValues.Add(value.FieldId.Trim()))
                    AddIssue(report, "ERROR", "field-values", value.FieldId, null, "Duplicate proposed value.");
                valueById[value.FieldId.Trim()] = value;
            }

            foreach (TemplateMappingField field in mapping.Fields)
            {
                if (field == null || string.IsNullOrWhiteSpace(field.Id) || string.IsNullOrWhiteSpace(field.Sheet))
                {
                    AddIssue(report, "ERROR", "mapping", null, null,
                        "A mapping entry has no field ID or worksheet identity.");
                    continue;
                }

                IsmsFieldValue value;
                bool hasValue = valueById.TryGetValue(field.Id, out value);
                bool writable = IsWritable(field);
                if (string.Equals(ExcelTarget.GetTargetType(field), "unsupportedShape", StringComparison.OrdinalIgnoreCase))
                {
                    AddIssue(report, "NEEDS_REVIEW", "unsupported-target", field.Id, null,
                        "Drawing target is explicitly unsupported and remains pending.");
                    continue;
                }
                bool pending = !string.Equals(field.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase)
                    || (hasValue && !string.Equals(value.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase))
                    || string.Equals(field.Classification, "UNKNOWN", StringComparison.OrdinalIgnoreCase);

                if (!writable)
                {
                    continue;
                }
                if (pending)
                {
                    AddIssue(report, "NEEDS_REVIEW", "pending", field.Id,
                        hasValue && value.EvidenceIds != null ? value.EvidenceIds : new List<string>(),
                        "Field is pending review or approval.");
                    continue;
                }
                if (!hasValue)
                {
                    if (field.Required == true)
                    {
                        AddIssue(report, "NEEDS_REVIEW", "required-missing", field.Id, null,
                            "Required field has no approved proposal; human input is required.");
                    }
                    else
                    {
                        AddIssue(report, "NEEDS_REVIEW", "missing", field.Id, null, "Optional field has no proposed value.");
                    }
                    continue;
                }

                List<string> missingEvidence = new List<string>();
                if (value.EvidenceIds == null)
                {
                    missingEvidence.Add("missing-evidence-array");
                }
                else
                {
                    foreach (string evidenceId in value.EvidenceIds)
                        if (string.IsNullOrWhiteSpace(evidenceId) || !evidenceIds.Contains(evidenceId.Trim()))
                            missingEvidence.Add(string.IsNullOrWhiteSpace(evidenceId) ? "missing" : evidenceId);
                }
                if (missingEvidence.Count > 0)
                {
                    AddIssue(report, "ERROR", "evidence", field.Id, missingEvidence,
                        "Approved value references unknown or missing evidence.");
                    continue;
                }
                if (!SystemEvidenceValidation.HasValidEvidenceSource(field, value, evidence))
                {
                    AddIssue(report, "ERROR", "evidence-relevance", field.Id, value.EvidenceIds,
                        "Evidence or human-input provenance does not support the mapped field.");
                    continue;
                }
                if (!IsValidTypedValue(value.ProposedValue, value.DataType))
                {
                    AddIssue(report, "ERROR", "value-type", field.Id, value.EvidenceIds,
                        "Unsupported or invalid proposed value type.");
                    continue;
                }
                if (value.EvidenceIds != null)
                    foreach (string evidenceId in value.EvidenceIds)
                        report.EvidenceReferenceCount++;

                Excel.Worksheet worksheet = null;
                Excel.Worksheet originalWorksheet = null;
                Excel.Range target = null;
                Excel.Shape shape = null;
                Excel.Shape originalShape = null;
                try
                {
                    worksheet = (Excel.Worksheet)generated.get_Item(field.Sheet);
                    if (WorkbookDiagram.IsTarget(field))
                    {
                        originalWorksheet = (Excel.Worksheet)original.get_Item(field.Sheet);
                        WorkbookDiagram.CheckTarget(originalWorksheet, field);
                        if (WorkbookDiagram.Matches(worksheet, field, value, generatedPath))
                            report.ReadbackMatchFieldIds.Add(field.Id.Trim());
                        else
                            AddIssue(report, "ERROR", "diagram-readback", field.Id, value.EvidenceIds,
                                "The approved diagram picture, graph, or placement does not match.");
                        continue;
                    }
                    string draftText;
                    if (ExcelTarget.IsCell(field))
                    {
                        target = worksheet.get_Range(field.Address.Trim(), Type.Missing);
                        object draftValue = target.Value2;
                        draftText = draftValue == null ? string.Empty : Convert.ToString(draftValue, CultureInfo.InvariantCulture);
                    }
                    else
                    {
                        string targetError;
                        if (!ExcelTarget.ValidateShape(worksheet, field, true, out targetError))
                        {
                            AddIssue(report, "ERROR", "target", field.Id, value.EvidenceIds, targetError);
                            continue;
                        }
                        shape = ExcelTarget.FindShape(worksheet, field.ShapeName);
                        if (shape == null)
                            throw new InvalidOperationException("Mapped shape target is missing.");
                        originalWorksheet = (Excel.Worksheet)original.get_Item(field.Sheet);
                        originalShape = ExcelTarget.FindShape(originalWorksheet, field.ShapeName);
                        if (originalShape == null)
                            throw new InvalidOperationException("Original mapped shape target is missing.");
                        draftText = ExcelTarget.ReadShapeText(shape);
                    }
                    if (!string.Equals(draftText, value.ProposedValue, StringComparison.Ordinal))
                    {
                        AddIssue(report, "ERROR", "value", field.Id, value.EvidenceIds,
                            "Generated value does not match the approved proposed value.");
                    }
                    else
                    {
                        report.ReadbackMatchFieldIds.Add(field.Id.Trim());
                        IsmsFitCheck fit = ExcelTarget.IsCell(field)
                            ? fitInspector.CheckCell(field, target)
                            : fitInspector.CheckShape(field, shape, originalShape);
                        report.FitChecks.Add(fit);
                        if (fit.Status != "VERIFIED")
                            AddIssue(report, fit.Status == "FAILED" ? "ERROR" : "NEEDS_REVIEW",
                                "content-fit", field.Id, value.EvidenceIds,
                                field.Sheet + "!" + fit.Target + ": " + fit.Reason);
                    }
                }
                catch (Exception)
                {
                    AddIssue(report, "ERROR", "target", field.Id, value.EvidenceIds,
                        "Generated workbook target could not be validated.");
                }
                finally
                {
                    Release(originalShape);
                    Release(originalWorksheet);
                    Release(shape);
                    Release(target);
                    Release(worksheet);
                }
            }
        }

        private static void ValidatePreservation(Excel.Sheets original, Excel.Sheets generated,
            TemplateMapping mapping, IsmsFieldValuesDocument values,
            IsmsGenerationReportForValidation generationReport, IsmsValidationReport report)
        {
            if (original.Count != generated.Count)
                return;

            HashSet<string> writableTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> populatedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (generationReport != null && generationReport.PopulatedFieldIds != null)
                foreach (string id in generationReport.PopulatedFieldIds)
                    if (!string.IsNullOrWhiteSpace(id))
                        populatedIds.Add(id.Trim());

            Dictionary<string, IsmsFieldValue> valuesById =
                new Dictionary<string, IsmsFieldValue>(StringComparer.OrdinalIgnoreCase);
            if (values != null && values.Values != null)
                foreach (IsmsFieldValue value in values.Values)
                    if (value != null && !string.IsNullOrWhiteSpace(value.FieldId))
                        valuesById[value.FieldId.Trim()] = value;

            if (mapping != null && mapping.Fields != null)
                foreach (TemplateMappingField field in mapping.Fields)
                    if (field != null && IsWritable(field)
                        && string.Equals(field.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase)
                        && populatedIds.Contains(field.Id.Trim()))
                    {
                        IsmsFieldValue value;
                        if (!valuesById.TryGetValue(field.Id.Trim(), out value)
                            || !string.Equals(value.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase))
                            continue;
                        string key = ExcelTarget.IsCell(field)
                            ? "cell|" + field.Sheet + "!" + ExcelTarget.NormalizeAddress(field.Address)
                            : ExcelTarget.GetIdentity(field, field.Sheet, null);
                        writableTargets.Add(key);
                    }

            for (int i = 1; i <= original.Count; i++)
            {
                Excel.Worksheet originalSheet = null;
                Excel.Worksheet generatedSheet = null;
                Excel.Range originalUsed = null;
                Excel.Range generatedUsed = null;
                try
                {
                    originalSheet = (Excel.Worksheet)original[i];
                    generatedSheet = (Excel.Worksheet)generated[i];
                    originalUsed = originalSheet.UsedRange;
                    generatedUsed = generatedSheet.UsedRange;
                    int rowCount = originalUsed.Rows.Count;
                    int columnCount = originalUsed.Columns.Count;
                    long cells = (long)rowCount * columnCount;
                    if (cells > MaximumComparedCells)
                    {
                        AddIssue(report, "NEEDS_REVIEW", "unsupported", null, null,
                            "Used range is too large for complete preservation inspection.");
                        continue;
                    }

                    for (int r = 1; r <= rowCount; r++)
                        for (int c = 1; c <= columnCount; c++)
                        {
                            Excel.Range originalCell = null;
                            Excel.Range generatedCell = null;
                            try
                            {
                                originalCell = (Excel.Range)originalUsed.Cells[r, c];
                                generatedCell = (Excel.Range)generatedUsed.Cells[r, c];
                                string address = originalCell.get_Address(false, false,
                                    Excel.XlReferenceStyle.xlA1, false, Type.Missing);
                                string key = "cell|" + originalSheet.Name + "!" + address;
                                bool writable = writableTargets.Contains(key);

                                object originalValue = originalCell.Value2;
                                object generatedValue = generatedCell.Value2;
                                object originalFormula = originalCell.Formula;
                                object generatedFormula = generatedCell.Formula;
                                string originalFormat = Convert.ToString(originalCell.NumberFormat, CultureInfo.InvariantCulture);
                                string generatedFormat = Convert.ToString(generatedCell.NumberFormat, CultureInfo.InvariantCulture);
                                string originalStyle = Convert.ToString(originalCell.Style, CultureInfo.InvariantCulture);
                                string generatedStyle = Convert.ToString(generatedCell.Style, CultureInfo.InvariantCulture);

                                if ((!writable && (!Equals(originalValue, generatedValue)
                                        || !Equals(originalFormula, generatedFormula)))
                                    || !string.Equals(originalFormat, generatedFormat, StringComparison.Ordinal)
                                    || !string.Equals(originalStyle, generatedStyle, StringComparison.Ordinal)
                                    || (writable && !string.Equals(ExcelTarget.GetCellStyleSignature(originalCell),
                                        ExcelTarget.GetCellStyleSignature(generatedCell), StringComparison.Ordinal))
                                    || Convert.ToBoolean(originalCell.Locked) != Convert.ToBoolean(generatedCell.Locked)
                                    || Convert.ToBoolean(originalCell.MergeCells) != Convert.ToBoolean(generatedCell.MergeCells))
                                {
                                    AddIssue(report, "ERROR", "preservation", null, null,
                                        "Static/formula/style/protection content differs at " + originalSheet.Name + "!" + address + ".");
                                }
                            }
                            finally
                            {
                                Release(generatedCell);
                                Release(originalCell);
                            }
                        }
                }
                finally
                {
                    Release(generatedUsed);
                    Release(originalUsed);
                    Release(generatedSheet);
                    Release(originalSheet);
                }
            }

            ValidateDrawingPreservation(original, generated, mapping, valuesById, populatedIds, report);
        }

        private static void ValidateDrawingPreservation(Excel.Sheets original, Excel.Sheets generated,
            TemplateMapping mapping, Dictionary<string, IsmsFieldValue> valuesById,
            HashSet<string> populatedIds, IsmsValidationReport report)
        {
            for (int i = 1; i <= original.Count; i++)
            {
                Excel.Worksheet originalSheet = null;
                Excel.Worksheet generatedSheet = null;
                Excel.Shapes originalShapes = null;
                Excel.Shapes generatedShapes = null;
                try
                {
                    originalSheet = (Excel.Worksheet)original[i];
                    generatedSheet = (Excel.Worksheet)generated[i];
                    originalShapes = originalSheet.Shapes;
                    generatedShapes = generatedSheet.Shapes;
                    int approvedInsertions = mapping?.Fields?.FindAll(field => field != null
                        && WorkbookDiagram.IsTarget(field) && field.Sheet == originalSheet.Name
                        && field.Id != null && report.ReadbackMatchFieldIds.Contains(field.Id.Trim())).Count ?? 0;
                    if (originalShapes.Count + approvedInsertions != generatedShapes.Count)
                    {
                        AddIssue(report, "ERROR", "drawing-preservation", null, null,
                            "Drawing count differs on " + originalSheet.Name + ".");
                    }

                    for (int n = 1; n <= originalShapes.Count; n++)
                    {
                        Excel.Shape originalShape = null;
                        Excel.Shape generatedShape = null;
                        try
                        {
                            originalShape = originalShapes.Item(n);
                            generatedShape = ExcelTarget.FindShape(generatedSheet, originalShape.Name);
                            if (generatedShape == null)
                            {
                                AddIssue(report, "ERROR", "drawing-preservation", null, null,
                                    "A drawing is missing from " + originalSheet.Name + ".");
                                continue;
                            }

                            string originalGeometry = ExcelTarget.GetShapeGeometrySignature(originalShape);
                            string generatedGeometry = ExcelTarget.GetShapeGeometrySignature(generatedShape);
                            string identity = originalSheet.Name + "!" + originalShape.Name;
                            if (!string.Equals(originalGeometry, generatedGeometry, StringComparison.Ordinal))
                            {
                                AddIssue(report, "ERROR", "drawing-preservation", null, null,
                                    "Drawing identity or layout differs at " + identity
                                    + ". Original: " + originalGeometry + "; generated: " + generatedGeometry + ".");
                            }

                            if (IsTextShape(originalShape))
                            {
                                string originalText = ExcelTarget.ReadShapeText(originalShape);
                                if (!string.Equals(ExcelTarget.GetShapeStyleSignature(originalShape),
                                        ExcelTarget.GetShapeStyleSignature(generatedShape), StringComparison.Ordinal))
                                {
                                    AddIssue(report, "ERROR", "drawing-preservation", null, null,
                                        "Drawing text layout or formatting differs at " + identity + ".");
                                }

                                string expectedText = originalText;
                                TemplateMappingField mappedField = FindShapeField(mapping, originalSheet.Name, originalShape);
                                if (mappedField != null && populatedIds.Contains(mappedField.Id.Trim()))
                                {
                                    IsmsFieldValue value;
                                    if (valuesById.TryGetValue(mappedField.Id.Trim(), out value)
                                        && string.Equals(value.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase))
                                        expectedText = value.ProposedValue;
                                }

                                if (!string.Equals(expectedText, ExcelTarget.ReadShapeText(generatedShape), StringComparison.Ordinal))
                                {
                                    AddIssue(report, "ERROR", "drawing-preservation", null, null,
                                        "Drawing text differs outside the approved replacement at " + identity + ".");
                                }
                            }
                            else
                            {
                                AddIssue(report, "NEEDS_REVIEW", "drawing-preservation", null, null,
                                    "Embedded drawing internals could not be independently verified at " + identity
                                    + " (type " + Convert.ToInt32(originalShape.Type) + ").");
                            }
                        }
                        finally
                        {
                            Release(generatedShape);
                            Release(originalShape);
                        }
                    }
                }
                finally
                {
                    Release(generatedShapes);
                    Release(originalShapes);
                    Release(generatedSheet);
                    Release(originalSheet);
                }
            }
        }

        private static bool IsTextShape(Excel.Shape shape)
        {
            int type = Convert.ToInt32(shape.Type);
            return type == 1 || type == 17;
        }

        private static TemplateMappingField FindShapeField(TemplateMapping mapping, string sheetName,
            Excel.Shape shape)
        {
            if (mapping == null || mapping.Fields == null)
                return null;
            foreach (TemplateMappingField field in mapping.Fields)
            {
                if (field == null || ExcelTarget.IsCell(field)
                    || !string.Equals(field.Sheet, sheetName, StringComparison.OrdinalIgnoreCase)
                    || !string.Equals(field.ShapeName, shape.Name, StringComparison.Ordinal))
                    continue;
                return field;
            }
            return null;
        }

        private static void BuildCoverage(TemplateMapping mapping,
            IsmsGenerationReportForValidation generationReport, IsmsValidationReport report)
        {
            HashSet<string> readbackMatches = new HashSet<string>(
                report.ReadbackMatchFieldIds, StringComparer.OrdinalIgnoreCase);
            report.ReadbackMatchFieldIds = new List<string>(readbackMatches);
            report.ReadbackMatchFieldCount = readbackMatches.Count;
            HashSet<string> errorFields = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> reviewFields = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (IsmsValidationIssue issue in report.Issues)
            {
                bool workbookIssue = string.IsNullOrWhiteSpace(issue.FieldId);
                if (issue.Severity == "ERROR")
                {
                    report.ErrorIssueCount++;
                    if (workbookIssue) report.WorkbookErrorIssueCount++;
                    else errorFields.Add(issue.FieldId.Trim());
                }
                else if (issue.Severity == "NEEDS_REVIEW")
                {
                    report.ReviewIssueCount++;
                    if (workbookIssue) report.WorkbookReviewIssueCount++;
                    else reviewFields.Add(issue.FieldId.Trim());
                }
            }
            report.ErrorFieldIds.AddRange(errorFields);
            report.ReviewFieldIds.AddRange(reviewFields);
            if (mapping == null || mapping.Fields == null)
                return;

            Dictionary<string, IsmsSheetCoverage> coverageBySheet =
                new Dictionary<string, IsmsSheetCoverage>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> populated = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> skipped = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (generationReport != null)
            {
                if (generationReport.PopulatedFieldIds != null)
                    foreach (string id in generationReport.PopulatedFieldIds)
                        if (!string.IsNullOrWhiteSpace(id)) populated.Add(id.Trim());
                if (generationReport.SkippedFieldIds != null)
                    foreach (string id in generationReport.SkippedFieldIds)
                        if (!string.IsNullOrWhiteSpace(id)) skipped.Add(id.Trim());
                if (generationReport.PendingFieldReasons != null)
                    report.PendingFieldReasons.AddRange(generationReport.PendingFieldReasons);
            }

            foreach (TemplateMappingField field in mapping.Fields)
            {
                if (field == null || string.IsNullOrWhiteSpace(field.Id) || string.IsNullOrWhiteSpace(field.Sheet))
                    continue;

                IsmsSheetCoverage coverage;
                if (!coverageBySheet.TryGetValue(field.Sheet, out coverage))
                {
                    coverage = new IsmsSheetCoverage { Sheet = field.Sheet };
                    coverageBySheet.Add(field.Sheet, coverage);
                }
                coverage.MappedFieldCount++;
                bool pending = false;
                if (HasIssue(report, field.Id, "ERROR"))
                    coverage.InvalidFieldCount++;
                else if (HasIssue(report, field.Id, "NEEDS_REVIEW"))
                {
                    coverage.PendingFieldCount++;
                    pending = true;
                }
                else if (populated.Contains(field.Id.Trim()) && readbackMatches.Contains(field.Id.Trim()))
                    coverage.PopulatedFieldCount++;
                else if (skipped.Contains(field.Id.Trim()))
                    coverage.SkippedFieldCount++;
                else
                {
                    coverage.PendingFieldCount++;
                    pending = true;
                }
                if (pending && !ContainsPendingReason(report, field.Id))
                {
                    IsmsValidationIssue issue = FindPendingIssue(report, field.Id);
                    report.PendingFieldReasons.Add(new IsmsPendingFieldReason
                    {
                        FieldId = field.Id,
                        Sheet = field.Sheet,
                        Reason = issue == null
                            ? "No independently verified population or reported skip outcome; requires human review."
                            : issue.Message
                    });
                }
            }
            report.SheetCoverage.AddRange(coverageBySheet.Values);
            foreach (IsmsSheetCoverage coverage in report.SheetCoverage)
            {
                report.MappedFieldCount += coverage.MappedFieldCount;
                report.ValidFieldCount += coverage.PopulatedFieldCount;
                report.InvalidFieldCount += coverage.InvalidFieldCount;
                report.PendingFieldCount += coverage.PendingFieldCount;
                report.SkippedFieldCount += coverage.SkippedFieldCount;
            }
        }

        private static bool HasIssue(IsmsValidationReport report, string fieldId, string severity)
        {
            foreach (IsmsValidationIssue issue in report.Issues)
                if (string.Equals(issue.Severity, severity, StringComparison.Ordinal)
                    && string.Equals(issue.FieldId == null ? null : issue.FieldId.Trim(),
                        fieldId.Trim(), StringComparison.OrdinalIgnoreCase))
                    return true;
            return false;
        }

        private static IsmsValidationIssue FindPendingIssue(IsmsValidationReport report, string fieldId)
        {
            foreach (IsmsValidationIssue issue in report.Issues)
                if (issue.Severity == "NEEDS_REVIEW"
                    && string.Equals(issue.FieldId, fieldId, StringComparison.OrdinalIgnoreCase))
                    return issue;
            return null;
        }

        private static bool ContainsPendingReason(IsmsValidationReport report, string fieldId)
        {
            foreach (IsmsPendingFieldReason reason in report.PendingFieldReasons)
                if (string.Equals(reason.FieldId, fieldId, StringComparison.OrdinalIgnoreCase))
                    return true;
            return false;
        }

        private static bool IsValidTypedValue(string proposedValue, string dataType)
        {
            if (proposedValue == null)
                return false;
            string trimmed = proposedValue.TrimStart();
            if (trimmed.StartsWith("=", StringComparison.Ordinal)
                || trimmed.StartsWith("+", StringComparison.Ordinal)
                || trimmed.StartsWith("-", StringComparison.Ordinal)
                || trimmed.StartsWith("@", StringComparison.Ordinal))
                return false;
            if (trimmed.IndexOf("http://", StringComparison.OrdinalIgnoreCase) >= 0
                || trimmed.IndexOf("https://", StringComparison.OrdinalIgnoreCase) >= 0
                || trimmed.IndexOf("file://", StringComparison.OrdinalIgnoreCase) >= 0
                || trimmed.IndexOf("ftp://", StringComparison.OrdinalIgnoreCase) >= 0)
                return false;
            if (string.IsNullOrWhiteSpace(dataType)
                || string.Equals(dataType, "text", StringComparison.OrdinalIgnoreCase)
                || string.Equals(dataType, "string", StringComparison.OrdinalIgnoreCase)
                || string.Equals(dataType, "unknown", StringComparison.OrdinalIgnoreCase))
                return proposedValue.Length <= 32767;
            if (string.Equals(dataType, "boolean", StringComparison.OrdinalIgnoreCase))
                return string.Equals(proposedValue, "true", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(proposedValue, "false", StringComparison.OrdinalIgnoreCase);
            if (string.Equals(dataType, "integer", StringComparison.OrdinalIgnoreCase))
            {
                long integer;
                return long.TryParse(proposedValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out integer);
            }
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

        private static void SetStatus(IsmsValidationReport report)
        {
            bool invalid = report.InvalidFieldCount > 0;
            bool needsReview = report.PendingFieldCount > 0;
            foreach (IsmsValidationIssue issue in report.Issues)
            {
                if (issue.Severity == "ERROR")
                    invalid = true;
                if (issue.Severity == "NEEDS_REVIEW")
                    needsReview = true;
            }
            if (invalid)
                report.Status = "INVALID";
            else if (needsReview)
                report.Status = "NEEDS_REVIEW";
            else
                report.Status = "READY_FOR_HUMAN_REVIEW";
        }

        private static void AddIssue(IsmsValidationReport report, string severity, string category,
            string fieldId, List<string> evidenceIds, string message)
        {
            report.Issues.Add(new IsmsValidationIssue
            {
                Severity = severity,
                Category = category,
                FieldId = fieldId,
                EvidenceIds = evidenceIds,
                Message = message
            });
        }

        private static void ValidateInputFiles(string template, string mapping, string evidence,
            string values, string generated, string report, string output)
        {
            if (!File.Exists(template)) throw new FileNotFoundException("Template file not found.", template);
            if (!File.Exists(mapping)) throw new FileNotFoundException("Mapping file not found.", mapping);
            if (!File.Exists(evidence)) throw new FileNotFoundException("Evidence file not found.", evidence);
            if (!File.Exists(values)) throw new FileNotFoundException("Field-values file not found.", values);
            if (!File.Exists(generated)) throw new FileNotFoundException("Generated workbook not found.", generated);
            if (!File.Exists(report)) throw new FileNotFoundException("Generation report not found.", report);
            EnsureNoReparse(output);
        }

        private static T ReadJson<T>(string path)
        {
            DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(T),
                new DataContractJsonSerializerSettings { MaxItemsInObjectGraph = 100000 });
            using (FileStream stream = File.OpenRead(path))
                return (T)serializer.ReadObject(stream);
        }

        private static void WriteReports(string output, IsmsValidationReport report)
        {
            string jsonPath = Path.Combine(output, "validation-report.json");
            string mdPath = Path.Combine(output, "validation-report.md");
            if (File.Exists(jsonPath) || File.Exists(mdPath))
                throw new IOException("Validation reports already exist in the selected output directory.");

            DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(IsmsValidationReport),
                new DataContractJsonSerializerSettings { MaxItemsInObjectGraph = 100000 });
            using (FileStream stream = File.Create(jsonPath + ".tmp"))
                serializer.WriteObject(stream, report);
            File.Move(jsonPath + ".tmp", jsonPath);

            StringBuilder markdown = new StringBuilder();
            markdown.AppendLine("# ISMS Document Validation Report");
            markdown.AppendLine();
            markdown.AppendLine("- Status: " + report.Status);
            markdown.AppendLine("- Valid fields: " + report.ValidFieldCount);
            markdown.AppendLine("- Invalid fields: " + report.InvalidFieldCount);
            markdown.AppendLine("- Pending fields: " + report.PendingFieldCount);
            markdown.AppendLine("- Skipped fields: " + report.SkippedFieldCount);
            markdown.AppendLine("- Mapped fields: " + report.MappedFieldCount);
            markdown.AppendLine("- Readback-matched fields (independent of fit): " + report.ReadbackMatchFieldCount);
            markdown.AppendLine("- Error issues: " + report.ErrorIssueCount
                + "; distinct affected field IDs: " + report.ErrorFieldIds.Count
                + "; workbook-level issues: " + report.WorkbookErrorIssueCount);
            markdown.AppendLine("- Review issues: " + report.ReviewIssueCount
                + "; distinct affected field IDs: " + report.ReviewFieldIds.Count
                + "; workbook-level issues: " + report.WorkbookReviewIssueCount);
            markdown.AppendLine("- Evidence references: " + report.EvidenceReferenceCount);
            markdown.AppendLine();
            markdown.AppendLine("## Worksheet coverage");
            markdown.AppendLine();
            markdown.AppendLine("| Worksheet | Mapped | Verified populated | Skipped | Pending | Invalid |");
            markdown.AppendLine("|---|---:|---:|---:|---:|---:|");
            foreach (IsmsSheetCoverage sheet in report.SheetCoverage)
                markdown.AppendLine("| " + sheet.Sheet + " | " + sheet.MappedFieldCount
                    + " | " + sheet.PopulatedFieldCount + " | " + sheet.SkippedFieldCount
                    + " | " + sheet.PendingFieldCount + " | " + sheet.InvalidFieldCount + " |");
            markdown.AppendLine();
            markdown.AppendLine("## Pending field reasons");
            markdown.AppendLine();
            foreach (IsmsPendingFieldReason reason in report.PendingFieldReasons)
                markdown.AppendLine("- " + reason.Sheet + " / " + reason.FieldId + ": " + reason.Reason);
            markdown.AppendLine();
            foreach (IsmsValidationIssue issue in report.Issues)
            {
                markdown.AppendLine("- [" + issue.Severity + "] " + issue.Category
                    + ": " + issue.Message);
            }
            File.WriteAllText(mdPath + ".tmp", markdown.ToString(), new UTF8Encoding(false));
            File.Move(mdPath + ".tmp", mdPath);
        }

        private static void CloseReadOnly(Excel.Workbook workbook)
        {
            if (workbook != null)
            {
                try { workbook.Close(false); }
                catch { }
            }
        }

        private static void EnsureNoReparse(string path)
        {
            DirectoryInfo directory = Directory.Exists(path)
                ? new DirectoryInfo(path)
                : new DirectoryInfo(Path.GetDirectoryName(path));
            while (directory != null)
            {
                if ((directory.Attributes & FileAttributes.ReparsePoint) != 0)
                    throw new ArgumentException("Output or its ancestors cannot be reparse points.");
                directory = directory.Parent;
            }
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

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value))
                Marshal.ReleaseComObject(value);
        }

        public static string SanitizeFailure(Exception exception)
        {
            if (exception is ArgumentException)
                return "Invalid validation input or output path.";
            if (exception is UnauthorizedAccessException || exception is SecurityException)
                return "Access denied while opening or writing validation files.";
            if (exception is IOException)
                return "I/O failure while validating or publishing reports.";
            if (exception is InvalidOperationException)
                return "Workbook validation failed.";
            return "Document validation failed (" + exception.GetType().Name + ").";
        }
    }
}
