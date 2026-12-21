using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace ISMS_Sentinel.Engine
{
    [DataContract]
    internal sealed class TemplateMapping
    {
        [DataMember(Name = "schemaVersion", IsRequired = true)]
        public int SchemaVersion { get; set; }

        [DataMember(Name = "templateSha256", IsRequired = true)]
        public string TemplateSha256 { get; set; }

        [DataMember(Name = "fields", IsRequired = true)]
        public List<TemplateMappingField> Fields { get; set; }
    }

    [DataContract]
    internal sealed class TemplateMappingField
    {
        [DataMember(Name = "id", IsRequired = true)]
        public string Id { get; set; }

        [DataMember(Name = "sheet", IsRequired = true)]
        public string Sheet { get; set; }

        [DataMember(Name = "address", IsRequired = true)]
        public string Address { get; set; }

        [DataMember(Name = "targetType", IsRequired = false)]
        public string TargetType { get; set; }

        [DataMember(Name = "shapeName", IsRequired = false)]
        public string ShapeName { get; set; }

        [DataMember(Name = "shapeType", IsRequired = false)]
        public int? ShapeType { get; set; }

        [DataMember(Name = "autoShapeType", IsRequired = false)]
        public int? AutoShapeType { get; set; }

        [DataMember(Name = "anchorAddress", IsRequired = false)]
        public string AnchorAddress { get; set; }

        [DataMember(Name = "label", IsRequired = true)]
        public string Label { get; set; }

        [DataMember(Name = "classification", IsRequired = true)]
        public string Classification { get; set; }

        [DataMember(Name = "dataType", IsRequired = true)]
        public string DataType { get; set; }

        [DataMember(Name = "required", IsRequired = true)]
        public bool? Required { get; set; }

        [DataMember(Name = "evidenceSources", IsRequired = true)]
        public List<string> EvidenceSources { get; set; }

        [DataMember(Name = "populationMethod", IsRequired = true)]
        public string PopulationMethod { get; set; }

        [DataMember(Name = "requiresApproval", IsRequired = true)]
        public bool RequiresApproval { get; set; }

        [DataMember(Name = "reviewStatus", IsRequired = true)]
        public string ReviewStatus { get; set; }
    }

    internal static class TemplateMappingValidator
    {
        private const int SupportedSchemaVersion = 1;

        public static int Validate(string templatePath, string mappingPath)
        {
            string fullTemplatePath = Path.GetFullPath(templatePath);
            string fullMappingPath = Path.GetFullPath(mappingPath);
            if (!File.Exists(fullTemplatePath))
                throw new FileNotFoundException("Template file not found.", fullTemplatePath);
            if (!File.Exists(fullMappingPath))
                throw new FileNotFoundException("Mapping file not found.", fullMappingPath);

            TemplateMapping mapping;
            DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(TemplateMapping));
            using (FileStream stream = File.OpenRead(fullMappingPath))
                mapping = (TemplateMapping)serializer.ReadObject(stream);

            List<string> errors = ValidateMappingShape(mapping);
            if (errors.Count > 0)
                return Report(mapping == null || mapping.Fields == null ? 0 : mapping.Fields.Count, 0, errors);

            string actualHash = ComputeSha256(fullTemplatePath);
            if (!string.Equals(mapping.TemplateSha256, actualHash, StringComparison.OrdinalIgnoreCase))
            {
                errors.Add("templateSha256 does not match the supplied workbook.");
                return Report(mapping.Fields.Count, CountPendingReviews(mapping), errors);
            }

            Excel.Application app = null;
            Excel.Workbooks books = null;
            Excel.Workbook book = null;
            Excel.Sheets sheets = null;
            try
            {
                app = new Excel.Application();
                app.Visible = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;
                app.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                books = app.Workbooks;
                book = books.Open(fullTemplatePath, UpdateLinks: 0, ReadOnly: true);
                sheets = book.Worksheets;

                HashSet<string> sheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int i = 1; i <= sheets.Count; i++)
                {
                    Excel.Worksheet worksheet = null;
                    try
                    {
                        worksheet = (Excel.Worksheet)sheets[i];
                        sheetNames.Add(worksheet.Name);
                    }
                    finally
                    {
                        Release(worksheet);
                    }
                }

                HashSet<string> writableTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (TemplateMappingField field in mapping.Fields)
                {
                    if (!sheetNames.Contains(field.Sheet))
                    {
                        errors.Add("Field '" + field.Id + "' refers to a worksheet that does not exist.");
                        continue;
                    }

                    Excel.Worksheet worksheet = null;
                    Excel.Range target = null;
                    Excel.Range targetCells = null;
                    Excel.Range mergeArea = null;
                    Excel.Range mergeCells = null;
                    Excel.Range anchor = null;
                    try
                    {
                        worksheet = (Excel.Worksheet)sheets.get_Item(field.Sheet);
                        if (WorkbookDiagram.IsTarget(field))
                        {
                            try { WorkbookDiagram.CheckTarget(worksheet, field); }
                            catch (InvalidOperationException ex) { errors.Add("Field '" + field.Id + "': " + ex.Message); }
                            continue;
                        }
                        if (!ExcelTarget.IsCell(field))
                        {
                            bool writableShape = IsWritable(field);
                            string shapeError;
                            if (!ExcelTarget.IsShape(field))
                            {
                                errors.Add("Field '" + field.Id + "' has an unsupported targetType.");
                                continue;
                            }
                            if (!ExcelTarget.ValidateShape(worksheet, field, writableShape, out shapeError))
                            {
                                errors.Add(shapeError);
                                continue;
                            }

                            if (writableShape)
                            {
                                if (string.Equals(field.Classification.Trim(), "STATIC_CONTENT", StringComparison.OrdinalIgnoreCase)
                                    || string.Equals(field.Classification.Trim(), "FORMULA", StringComparison.OrdinalIgnoreCase))
                                    errors.Add("Field '" + field.Id + "' declares static or formula drawing text as writable.");
                                string shapeKey = ExcelTarget.GetIdentity(field, worksheet.Name, null);
                                if (!writableTargets.Add(shapeKey))
                                    errors.Add("Field '" + field.Id + "' duplicates a writable target.");
                            }
                            continue;
                        }

                        try
                        {
                            target = worksheet.get_Range(field.Address.Trim(), Type.Missing);
                        }
                        catch (COMException)
                        {
                            errors.Add("Field '" + field.Id + "' has an invalid cell address.");
                            continue;
                        }

                        targetCells = target.Cells;
                        if (targetCells.Count != 1)
                        {
                            errors.Add("Field '" + field.Id + "' must target a single cell.");
                            continue;
                        }

                        bool writable = IsWritable(field);
                        bool isMerged = target.MergeCells != null && Convert.ToBoolean(target.MergeCells);
                        if (isMerged)
                        {
                            mergeArea = target.MergeArea;
                            mergeCells = mergeArea.Cells;
                            anchor = (Excel.Range)mergeCells[1, 1];
                            if (target.Row != anchor.Row || target.Column != anchor.Column)
                                errors.Add("Field '" + field.Id + "' does not target its merged area's anchor cell.");
                        }

                        string address = ExcelTarget.GetAddress(target);
                        string targetKey = ExcelTarget.GetIdentity(field, worksheet.Name, address);
                        if (writable && !writableTargets.Add(targetKey))
                            errors.Add("Field '" + field.Id + "' duplicates a writable target.");

                        if (!writable)
                            continue;

                        if (string.Equals(field.Classification.Trim(), "STATIC_CONTENT", StringComparison.OrdinalIgnoreCase)
                            || string.Equals(field.Classification.Trim(), "FORMULA", StringComparison.OrdinalIgnoreCase))
                        {
                            errors.Add("Field '" + field.Id + "' declares a static or formula cell as writable.");
                        }
                        if (Convert.ToBoolean(target.HasFormula))
                            errors.Add("Field '" + field.Id + "' targets a formula cell.");
                        if (worksheet.ProtectContents && Convert.ToBoolean(target.Locked))
                            errors.Add("Field '" + field.Id + "' targets a locked cell on a protected worksheet.");
                    }
                    finally
                    {
                        Release(anchor);
                        Release(mergeCells);
                        Release(mergeArea);
                        Release(targetCells);
                        Release(target);
                        Release(worksheet);
                    }
                }
            }
            finally
            {
                Release(sheets);
                try { if (book != null) book.Close(false); }
                finally
                {
                    Release(book);
                    Release(books);
                    try { if (app != null) app.Quit(); }
                    finally { Release(app); }
                }
            }

            return Report(mapping.Fields.Count, CountPendingReviews(mapping), errors);
        }

        private static List<string> ValidateMappingShape(TemplateMapping mapping)
        {
            List<string> errors = new List<string>();
            if (mapping == null)
            {
                errors.Add("Mapping document is empty.");
                return errors;
            }
            if (mapping.SchemaVersion != SupportedSchemaVersion)
                errors.Add("schemaVersion must be " + SupportedSchemaVersion + ".");
            if (string.IsNullOrWhiteSpace(mapping.TemplateSha256) || mapping.TemplateSha256.Length != 64)
                errors.Add("templateSha256 must be a 64-character SHA-256 value.");
            if (mapping.Fields == null)
            {
                errors.Add("fields must be an array.");
                return errors;
            }
            if (mapping.Fields.Count == 0)
                errors.Add("fields must contain at least one mapping.");

            HashSet<string> ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            bool hasDiagram = false;
            foreach (TemplateMappingField field in mapping.Fields)
            {
                if (field == null)
                {
                    errors.Add("fields cannot contain null entries.");
                    continue;
                }
                if (string.IsNullOrWhiteSpace(field.Id))
                    errors.Add("Every field must have a non-empty id.");
                else if (!ids.Add(field.Id.Trim()))
                    errors.Add("Field IDs must be unique: '" + field.Id + "'.");
                if (string.IsNullOrWhiteSpace(field.Sheet))
                    errors.Add("Field '" + field.Id + "' must have a worksheet name.");
                if (!string.IsNullOrWhiteSpace(field.TargetType)
                    && !string.Equals(field.TargetType.Trim(), "cell", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(field.TargetType.Trim(), "textBox", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(field.TargetType.Trim(), "flowchartNode", StringComparison.OrdinalIgnoreCase)
                    && !WorkbookDiagram.IsTarget(field)
                    && !string.Equals(field.TargetType.Trim(), "unsupportedShape", StringComparison.OrdinalIgnoreCase))
                    errors.Add("Field '" + field.Id + "' has an unsupported targetType.");
                if (WorkbookDiagram.IsTarget(field))
                {
                    if (hasDiagram || !WorkbookDiagram.IsValidMapping(field))
                        errors.Add("Only one approval-required, insert-only diagram region is supported.");
                    hasDiagram = true;
                }
                if (ExcelTarget.IsCell(field) && string.IsNullOrWhiteSpace(field.Address))
                    errors.Add("Field '" + field.Id + "' must have a cell address.");
                if (ExcelTarget.IsShape(field))
                {
                    if (string.IsNullOrWhiteSpace(field.ShapeName))
                        errors.Add("Field '" + field.Id + "' must identify a shapeName.");
                    if (!field.ShapeType.HasValue)
                        errors.Add("Field '" + field.Id + "' must identify a shapeType.");
                    if (string.IsNullOrWhiteSpace(field.AnchorAddress))
                        errors.Add("Field '" + field.Id + "' must identify an anchorAddress.");
                    if (string.Equals(ExcelTarget.GetTargetType(field), "flowchartNode", StringComparison.OrdinalIgnoreCase)
                        && !field.AutoShapeType.HasValue)
                        errors.Add("Field '" + field.Id + "' must identify an autoShapeType.");
                    if (string.Equals(ExcelTarget.GetTargetType(field), "unsupportedShape", StringComparison.OrdinalIgnoreCase)
                        && (IsWritable(field)
                            || !string.Equals(field.ReviewStatus, "pending_review", StringComparison.OrdinalIgnoreCase)))
                        errors.Add("Field '" + field.Id + "' unsupportedShape targets must be read-only and pending review.");
                }
                if (field.Label == null)
                    errors.Add("Field '" + field.Id + "' must have a label value (empty is allowed).");
                if (string.IsNullOrWhiteSpace(field.Classification))
                    errors.Add("Field '" + field.Id + "' must have a classification.");
                if (string.IsNullOrWhiteSpace(field.DataType))
                    errors.Add("Field '" + field.Id + "' must have a dataType.");
                if (field.EvidenceSources == null)
                    errors.Add("Field '" + field.Id + "' must have an evidenceSources array.");
                if (string.IsNullOrWhiteSpace(field.PopulationMethod))
                    errors.Add("Field '" + field.Id + "' must have a populationMethod.");
                if (!string.Equals(field.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(field.ReviewStatus, "pending_review", StringComparison.OrdinalIgnoreCase))
                    errors.Add("Field '" + field.Id + "' reviewStatus must be approved or pending_review.");
                if (ExcelTarget.IsCell(field) && !string.IsNullOrWhiteSpace(field.Address)
                    && (field.Address.IndexOf('!') >= 0 || field.Address.IndexOf('[') >= 0))
                    errors.Add("Field '" + field.Id + "' address must be a worksheet-local cell address.");
                if (ExcelTarget.IsShape(field) && !string.IsNullOrWhiteSpace(field.AnchorAddress)
                    && (field.AnchorAddress.IndexOf('!') >= 0 || field.AnchorAddress.IndexOf('[') >= 0))
                    errors.Add("Field '" + field.Id + "' anchorAddress must be a worksheet-local cell address.");
            }
            return errors;
        }

        private static bool IsWritable(TemplateMappingField field)
        {
            string method = field.PopulationMethod.Trim();
            return !string.Equals(method, "NONE", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(method, "PRESERVE", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(method, "READ_ONLY", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(method, "READONLY", StringComparison.OrdinalIgnoreCase);
        }

        private static int CountPendingReviews(TemplateMapping mapping)
        {
            int count = 0;
            foreach (TemplateMappingField field in mapping.Fields)
                if (!string.Equals(field.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(ExcelTarget.GetTargetType(field), "unsupportedShape", StringComparison.OrdinalIgnoreCase))
                    count++;
            return count;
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

        private static int Report(int fieldCount, int pendingReviews, List<string> errors)
        {
            Console.WriteLine("Fields: " + fieldCount);
            Console.WriteLine("Pending review: " + pendingReviews);
            Console.WriteLine("Errors: " + errors.Count);
            foreach (string error in errors)
                Console.Error.WriteLine("Error: " + error);
            string status = errors.Count > 0
                ? "FAILED"
                : pendingReviews > 0 ? "VALID - REVIEW REQUIRED" : "READY";
            Console.WriteLine("Status: " + status);
            return errors.Count == 0 ? 0 : 1;
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value))
                Marshal.ReleaseComObject(value);
        }
    }
}
