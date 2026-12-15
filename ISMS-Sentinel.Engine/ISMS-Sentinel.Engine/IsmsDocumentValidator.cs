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
                Issues = new List<IsmsValidationIssue>()
            };

            ValidateDocumentInputs(template, mapping, evidence, values, generationReport, report);

            Excel.Application app = null;
            Excel.Workbooks books = null;
            Excel.Workbook originalBook = null;
            Excel.Workbook generatedBook = null;
            Excel.Sheets originalSheets = null;
            Excel.Sheets generatedSheets = null;
            try
            {
                app = new Excel.Application();
                app.Visible = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;
                app.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                books = app.Workbooks;
                originalBook = books.Open(template, UpdateLinks: 0, ReadOnly: true);
                generatedBook = books.Open(generated, UpdateLinks: 0, ReadOnly: true);
                originalSheets = originalBook.Worksheets;
                generatedSheets = generatedBook.Worksheets;

                ValidateWorkbookStructure(originalSheets, generatedSheets, report);
                ValidateApprovedValues(originalSheets, generatedSheets, mapping, evidence, values, report);
                ValidatePreservation(originalSheets, generatedSheets, mapping, report);
            }
            finally
            {
                Release(generatedSheets);
                Release(originalSheets);
                CloseReadOnly(generatedBook);
                CloseReadOnly(originalBook);
                Release(generatedBook);
                Release(originalBook);
                Release(books);
                if (app != null)
                {
                    try { app.Quit(); }
                    catch { }
                }
                Release(app);
            }

            SetStatus(report);
            Directory.CreateDirectory(output);
            EnsureNoReparse(output);
            WriteReports(output, report);

            Console.WriteLine("Valid fields: " + report.ValidFieldCount);
            Console.WriteLine("Invalid fields: " + report.InvalidFieldCount);
            Console.WriteLine("Pending fields: " + report.PendingFieldCount);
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
            IsmsValidationReport report)
        {
            if (mapping == null || mapping.Fields == null || values == null || values.Values == null)
            {
                report.InvalidFieldCount++;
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
                if (field == null || string.IsNullOrWhiteSpace(field.Id))
                {
                    report.InvalidFieldCount++;
                    continue;
                }

                IsmsFieldValue value;
                bool hasValue = valueById.TryGetValue(field.Id, out value);
                bool writable = IsWritable(field);
                bool pending = !string.Equals(field.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase)
                    || (hasValue && !string.Equals(value.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase))
                    || string.Equals(field.Classification, "UNKNOWN", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(field.Classification, "MANUAL_INPUT", StringComparison.OrdinalIgnoreCase)
                    || field.RequiresApproval;

                if (!writable)
                {
                    report.ValidFieldCount++;
                    continue;
                }
                if (pending)
                {
                    report.PendingFieldCount++;
                    AddIssue(report, "NEEDS_REVIEW", "pending", field.Id,
                        hasValue && value.EvidenceIds != null ? value.EvidenceIds : new List<string>(),
                        "Field is pending review or approval.");
                    continue;
                }
                if (!hasValue)
                {
                    if (field.Required == true)
                    {
                        report.InvalidFieldCount++;
                        AddIssue(report, "ERROR", "required", field.Id, null, "Required approved field is missing.");
                    }
                    else
                    {
                        report.PendingFieldCount++;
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
                    report.InvalidFieldCount++;
                    AddIssue(report, "ERROR", "evidence", field.Id, missingEvidence,
                        "Approved value references unknown or missing evidence.");
                    continue;
                }
                if (!IsValidTypedValue(value.ProposedValue, value.DataType))
                {
                    report.InvalidFieldCount++;
                    AddIssue(report, "ERROR", "value-type", field.Id, value.EvidenceIds,
                        "Unsupported or invalid proposed value type.");
                    continue;
                }
                if (value.EvidenceIds != null)
                    foreach (string evidenceId in value.EvidenceIds)
                        report.EvidenceReferenceCount++;

                Excel.Worksheet worksheet = null;
                Excel.Range target = null;
                try
                {
                    worksheet = (Excel.Worksheet)generated.get_Item(field.Sheet);
                    target = worksheet.get_Range(field.Address.Trim(), Type.Missing);
                    object draftValue = target.Value2;
                    string draftText = draftValue == null ? string.Empty : Convert.ToString(draftValue, CultureInfo.InvariantCulture);
                    if (!string.Equals(draftText, value.ProposedValue, StringComparison.Ordinal))
                    {
                        report.InvalidFieldCount++;
                        AddIssue(report, "ERROR", "value", field.Id, value.EvidenceIds,
                            "Generated value does not match the approved proposed value.");
                    }
                    else
                    {
                        report.ValidFieldCount++;
                    }
                }
                catch (Exception)
                {
                    report.InvalidFieldCount++;
                    AddIssue(report, "ERROR", "target", field.Id, value.EvidenceIds,
                        "Generated workbook target could not be validated.");
                }
                finally
                {
                    Release(target);
                    Release(worksheet);
                }
            }
        }

        private static void ValidatePreservation(Excel.Sheets original, Excel.Sheets generated,
            TemplateMapping mapping, IsmsValidationReport report)
        {
            if (original.Count != generated.Count)
                return;

            HashSet<string> writableTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (mapping != null && mapping.Fields != null)
                foreach (TemplateMappingField field in mapping.Fields)
                    if (field != null && IsWritable(field)
                        && string.Equals(field.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase))
                        writableTargets.Add(field.Sheet.Trim() + "!" + field.Address.Trim());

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
                                string key = originalSheet.Name + "!" + address;
                                if (writableTargets.Contains(key))
                                    continue;

                                object originalValue = originalCell.Value2;
                                object generatedValue = generatedCell.Value2;
                                object originalFormula = originalCell.Formula;
                                object generatedFormula = generatedCell.Formula;
                                string originalFormat = Convert.ToString(originalCell.NumberFormat, CultureInfo.InvariantCulture);
                                string generatedFormat = Convert.ToString(generatedCell.NumberFormat, CultureInfo.InvariantCulture);
                                string originalStyle = Convert.ToString(originalCell.Style, CultureInfo.InvariantCulture);
                                string generatedStyle = Convert.ToString(generatedCell.Style, CultureInfo.InvariantCulture);

                                if (!Equals(originalValue, generatedValue)
                                    || !Equals(originalFormula, generatedFormula)
                                    || !string.Equals(originalFormat, generatedFormat, StringComparison.Ordinal)
                                    || !string.Equals(originalStyle, generatedStyle, StringComparison.Ordinal)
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
            bool invalid = false;
            bool needsReview = false;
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
            markdown.AppendLine("- Evidence references: " + report.EvidenceReferenceCount);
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
