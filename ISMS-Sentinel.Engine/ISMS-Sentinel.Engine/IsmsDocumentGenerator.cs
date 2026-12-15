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
            SystemEvidenceDocument evidence = ReadJson<SystemEvidenceDocument>(evidenceFile);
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
            IsmsGenerationReport report = new IsmsGenerationReport
            {
                SchemaVersion = SupportedSchemaVersion,
                Draft = true,
                TemplateSha256 = originalHash,
                PopulatedFieldIds = new List<string>(),
                SkippedFieldIds = new List<string>(),
                PendingFieldIds = new List<string>(),
                EvidenceReferences = new List<string>(),
                Errors = new List<string>()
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

                HashSet<string> writtenTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                Dictionary<string, IsmsFieldValue> valueByField =
                    new Dictionary<string, IsmsFieldValue>(StringComparer.OrdinalIgnoreCase);
                foreach (IsmsFieldValue value in fieldValues.Values)
                    valueByField[value.FieldId.Trim()] = value;

                foreach (TemplateMappingField field in mapping.Fields)
                {
                    IsmsFieldValue value;
                    bool hasValue = valueByField.TryGetValue(field.Id.Trim(), out value);

                    if (string.Equals(field.Classification, "STATIC_CONTENT", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(field.Classification, "FORMULA", StringComparison.OrdinalIgnoreCase)
                        || !IsWritable(field))
                    {
                        report.SkippedFieldIds.Add(field.Id);
                        continue;
                    }

                    bool approved = string.Equals(field.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase)
                        && (!hasValue || string.Equals(value.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase));
                    if (!approved)
                    {
                        report.PendingFieldIds.Add(field.Id);
                        continue;
                    }

                    if (!hasValue)
                    {
                        if (field.Required == true)
                            throw new InvalidOperationException("A required approved field has no approved proposed value.");
                        report.SkippedFieldIds.Add(field.Id);
                        continue;
                    }

                    WriteField(sheets, field, value, writtenTargets, report);
                }

                bool preserveMacros = string.Equals(extension, ".xlsm", StringComparison.OrdinalIgnoreCase);
                if (preserveMacros)
                    book.Save();
                else
                    book.Save();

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

                VerifyWorkbook(temporaryPath);
                if (!string.Equals(ComputeSha256(template), originalHash, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("The original template changed during generation.");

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
                Console.WriteLine("Status: READY - DRAFT ONLY");
                return 0;
            }
            catch
            {
                if (draftPublished)
                    DeleteIfExists(finalPath);
                DeleteIfExists(reportTemp);
                DeleteIfExists(temporaryPath);
                throw;
            }
            finally
            {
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
            foreach (TemplateMappingField field in mapping.Fields)
            {
                if (field == null || string.IsNullOrWhiteSpace(field.Id))
                {
                    errors.Add("Every mapping field must have an id.");
                    continue;
                }
                if (!fieldIds.Add(field.Id.Trim()))
                    errors.Add("Mapping field IDs must be unique.");
            }

            if (evidence == null)
                errors.Add("Evidence document is empty.");
            else if (evidence.SchemaVersion != 1)
                errors.Add("Evidence schemaVersion must be 1.");

            HashSet<string> evidenceIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (evidence != null && evidence.Findings != null)
            {
                foreach (SystemEvidenceFinding finding in evidence.Findings)
                {
                    if (finding != null && !string.IsNullOrWhiteSpace(finding.EvidenceId))
                        evidenceIds.Add(finding.EvidenceId.Trim());
                }
            }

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
                            foreach (string evidenceId in value.EvidenceIds)
                            {
                                if (string.IsNullOrWhiteSpace(evidenceId)
                                    || !evidenceIds.Contains(evidenceId.Trim()))
                                    errors.Add("Field value '" + value.FieldId + "' references unknown evidence.");
                            }
                            if (value.EvidenceIds.Count == 0
                                && string.Equals(value.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase))
                                errors.Add("Approved field value '" + value.FieldId + "' has no evidence.");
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
            IsmsFieldValue value, HashSet<string> writtenTargets, IsmsGenerationReport report)
        {
            Excel.Worksheet worksheet = null;
            Excel.Range target = null;
            Excel.Range cells = null;
            Excel.Range merge = null;
            try
            {
                worksheet = (Excel.Worksheet)sheets.get_Item(field.Sheet);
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

                string targetAddress = target.get_Address(true, true, Excel.XlReferenceStyle.xlA1, false, Type.Missing);
                string key = worksheet.Name + "!" + targetAddress;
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

        private static void VerifyWorkbook(string path)
        {
            Excel.Application app = null;
            Excel.Workbooks books = null;
            Excel.Workbook book = null;
            try
            {
                app = new Excel.Application();
                app.Visible = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;
                app.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                books = app.Workbooks;
                book = books.Open(path, UpdateLinks: 0, ReadOnly: true);
            }
            finally
            {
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
