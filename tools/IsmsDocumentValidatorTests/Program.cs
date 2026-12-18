using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;

namespace ISMS_Sentinel.IsmsDocumentValidatorTests
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length != 1 || !File.Exists(args[0]))
            {
                Console.Error.WriteLine("Usage: IsmsDocumentValidatorTests.exe <engine-path>");
                return 2;
            }

            string testRoot = Path.Combine(Path.GetTempPath(), "isms-validator-tests-" + Guid.NewGuid().ToString("N"));
            string template = Path.Combine(testRoot, "validator-fixture.xlsx");
            try
            {
                Directory.CreateDirectory(testRoot);
                CreateFixture(template);
                string originalHash = ComputeSha256(template);

                RunCase("valid-draft", args[0], template, testRoot, "valid", 0);
                RunCase("missing-required", args[0], template, testRoot, "missing", 2);
                RunCase("changed-preservation", args[0], template, testRoot, "preservation", 1);
                RunCase("wrong-evidence", args[0], template, testRoot, "evidence", 1);
                RunCase("wrong-template-hash", args[0], template, testRoot, "hash", 1);
                RunCase("unsupported-value", args[0], template, testRoot, "unsupported", 1);
                RunCase("pending-approval", args[0], template, testRoot, "pending", 2);
                RunCase("exact-sheet-identities", args[0], template, testRoot, "whitespace", 0);
                RunCase("distinct-sheet-unapproved-write", args[0], template, testRoot, "wrong-sheet", 1);
                RunCase("byte-identical-copies", args[0], template, testRoot, "identical", 0);
                RunCase("genuine-drawing-move", args[0], template, testRoot, "move", 1);
                RunCase("genuine-drawing-resize", args[0], template, testRoot, "resize", 1);
                RunCase("initially-empty-box-style", args[0], template, testRoot, "empty-style", 1);
                RunCase("approved-cell-style", args[0], template, testRoot, "cell-style", 1);
                RunCase("unsupported-drawing-retained", args[0], template, testRoot, "drawing-review", 2);
                RunCase("byte-identical-picture-after-fit", args[0], template, testRoot, "picture-identical", 2);
                RunCase("resized-approved-shape-is-not-fit-verified", args[0], template, testRoot, "approved-resize", 1);
                RunCase("pending-with-existing-reason", args[0], template, testRoot, "pending-reason", 2);
                RunCase("missing-optional", args[0], template, testRoot, "optional-missing", 2);
                RunCase("failed-fit-with-matching-readback", args[0], template, testRoot, "failed-fit", 1);
                RunCase("unverified-fit-with-matching-readback", args[0], template, testRoot, "unverified-fit", 2);
                RunCase("multiple-errors-one-field", args[0], template, testRoot, "multiple-issues", 1);
                RunCase("error-over-review-one-field", args[0], template, testRoot, "mixed-issues", 1);
                RunCase("readback-mismatch", args[0], template, testRoot, "readback-mismatch", 1);
                RunCase("missing-population-and-skip-outcome", args[0], template, testRoot, "unreported-skip", 2);

                if (!string.Equals(ComputeSha256(template), originalHash, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Original workbook changed.");

                Console.WriteLine("PASS valid, missing-required, preservation, evidence/hash/value and pending-review");
                Console.WriteLine("PASS original inputs unchanged");
                Console.WriteLine("Tests passed: 25");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Tests failed: " + ex);
                return 1;
            }
            finally
            {
                if (Directory.Exists(testRoot))
                    Directory.Delete(testRoot, true);
                if (Directory.Exists(testRoot + "-output"))
                    Directory.Delete(testRoot + "-output", true);
            }
        }

        private static void CreateFixture(string path)
        {
            Type excelType = Type.GetTypeFromProgID("Excel.Application");
            if (excelType == null)
                throw new InvalidOperationException("Microsoft Excel is unavailable.");

            dynamic excel = null;
            dynamic workbooks = null;
            dynamic workbook = null;
            dynamic sheet = null;
            dynamic formula = null;
            dynamic staticCell = null;
            dynamic trailing = null;
            try
            {
                excel = Activator.CreateInstance(excelType);
                excel.Visible = false;
                excel.DisplayAlerts = false;
                excel.EnableEvents = false;
                excel.AutomationSecurity = 3;
                workbooks = excel.Workbooks;
                workbook = workbooks.Add();
                sheet = workbook.Worksheets.Item(1);
                sheet.Name = "Draft";
                sheet.Range("A1").EntireColumn.ColumnWidth = 36;
                sheet.Range("A1").Value2 = "Original example";
                for (int index = 1; index <= 5; index++)
                {
                    dynamic shape = sheet.Shapes.AddTextbox(1, 63.375 + index * 3.125,
                        31.25 + index * 14.77, 125.3, 28.6);
                    try
                    {
                        shape.Name = "Context " + index;
                        shape.TextFrame.Characters().Font.Name = "Calibri";
                        shape.TextFrame.Characters().Font.Size = 11;
                        shape.TextFrame.Characters().Text = index == 5 ? "" : "Preserve";
                    }
                    finally { Release((object)shape); }
                }
                trailing = workbook.Worksheets.Add();
                trailing.Name = "Draft ";
                trailing.Range("A1").EntireColumn.ColumnWidth = 36;
                trailing.Range("A1").Value2 = "Distinct sheet";
                if ((string)trailing.Name != "Draft ")
                    throw new InvalidOperationException("Excel changed the trailing-space worksheet identity.");
                sheet.Range("C1").Value2 = "Static text";
                formula = sheet.Range("B1");
                formula.Formula = "=1+1";
                staticCell = sheet.Range("D1");
                staticCell.Value2 = "Preserve";
                workbook.SaveAs(path, 51);
            }
            finally
            {
                Release((object)staticCell);
                Release((object)trailing);
                Release((object)formula);
                Release((object)sheet);
                if ((object)workbook != null)
                {
                    try { workbook.Close(false); }
                    catch { }
                    Release((object)workbook);
                }
                Release((object)workbooks);
                if ((object)excel != null)
                {
                    try { excel.Quit(); }
                    catch { }
                    Release((object)excel);
                }
            }
        }

        private static void RunCase(string name, string enginePath, string template, string testRoot,
            string mode, int expectedExitCode)
        {
            string caseRoot = Path.Combine(testRoot, name);
            string output = Path.Combine(testRoot + "-output", name);
            Directory.CreateDirectory(caseRoot);
            Directory.CreateDirectory(output);

            if (mode == "failed-fit" || mode == "multiple-issues" || mode == "unverified-fit" || mode == "mixed-issues")
            {
                string variant = Path.Combine(caseRoot, "fit-fixture.xlsx");
                File.Copy(template, variant);
                EditWorkbook(variant, workbook =>
                {
                    dynamic worksheet = workbook.Worksheets.Item("Draft");
                    dynamic target = null;
                    try
                    {
                        target = worksheet.Range(mode == "unverified-fit" || mode == "mixed-issues" ? "A1:A2" : "A1");
                        if (mode == "unverified-fit" || mode == "mixed-issues") target.Merge();
                        else target.EntireColumn.ColumnWidth = 3;
                    }
                    finally { Release((object)target); Release((object)worksheet); }
                });
                template = variant;
            }
            if (mode == "drawing-review" || mode == "picture-identical")
            {
                string variant = Path.Combine(caseRoot, "object-fixture.xlsx");
                File.Copy(template, variant);
                EditWorkbook(variant, workbook =>
                {
                    dynamic worksheet = workbook.Worksheets.Item("Draft");
                    dynamic drawing = null;
                    try
                    {
                        if (mode == "drawing-review")
                            drawing = worksheet.Shapes.AddFormControl(1, 20, 200, 100, 20);
                        else
                        {
                            string bitmap = Path.Combine(caseRoot, "synthetic.bmp");
                            using (BinaryWriter writer = new BinaryWriter(File.Create(bitmap)))
                            {
                                writer.Write((ushort)0x4d42);
                                writer.Write(58);
                                writer.Write(0);
                                writer.Write(54);
                                writer.Write(40);
                                writer.Write(1);
                                writer.Write(1);
                                writer.Write((ushort)1);
                                writer.Write((ushort)24);
                                writer.Write(0);
                                writer.Write(4);
                                writer.Write(2835);
                                writer.Write(2835);
                                writer.Write(0);
                                writer.Write(0);
                                writer.Write(new byte[] { 255, 255, 255, 0 });
                            }
                            worksheet.Activate();
                            workbook.Windows.Item(1).Zoom = 85;
                            worksheet.Range("F1").EntireColumn.ColumnWidth = 75;
                            worksheet.Range("F2").RowHeight = 110;
                            drawing = worksheet.Shapes.AddPicture(bitmap, 0, -1, 795.25, 15.35, 192.25, 66.4);
                            drawing.Name = "Synthetic Picture";
                            drawing.Placement = 3;
                        }
                    }
                    finally { Release((object)drawing); Release((object)worksheet); }
                });
                template = variant;
            }
            string generated = Path.Combine(caseRoot, "draft.xlsx");
            File.Copy(template, generated, false);
            string hash = ComputeSha256(template);
            if (mode == "hash")
                hash = new string('0', 64);

            string mapping = Path.Combine(caseRoot, "mapping.json");
            string evidence = Path.Combine(caseRoot, "evidence.json");
            string values = Path.Combine(caseRoot, "field-values.json");
            string generationReport = Path.Combine(caseRoot, "generation-report.json");

            bool missing = mode == "missing";
            bool omitted = missing || mode == "optional-missing" || mode == "identical" || mode == "unreported-skip";
            bool pending = mode == "pending" || mode == "pending-reason";
            bool unsupported = mode == "unsupported";
            bool wrongEvidence = mode == "evidence";
            string evidenceId = wrongEvidence ? "EV-UNKNOWN" : "EV-000001";
            string dataType = unsupported ? "unsupported_type" : "text";
            string reviewStatus = pending ? "pending_review" : "approved";
            string mappingReviewStatus = pending ? "pending_review" : "approved";

            File.WriteAllText(evidence,
                "{\"schemaVersion\":1,\"analyzedAtUtc\":\"2026-12-15T00:00:00Z\",\"findings\":[{\"evidenceId\":\"EV-000001\",\"relativeFile\":\"src/Demo.cs\",\"lineStart\":1,\"lineEnd\":1,\"findingType\":\"project_manifest\",\"confidence\":\"observed\",\"status\":\"observed\",\"summary\":\"Project manifest\"}],\"skippedPaths\":[],\"coverage\":{\"filesScanned\":1,\"bytesScanned\":1,\"linesScanned\":1,\"skippedPathCount\":0,\"skippedListTruncated\":false,\"scanLimitReached\":false,\"findingsTruncated\":false,\"limitations\":[]}}",
                new UTF8Encoding(false));
            File.WriteAllText(mapping,
                "{\"schemaVersion\":1,\"templateSha256\":\"" + hash + "\",\"fields\":[{\"id\":\"system-name\",\"sheet\":\"Draft\",\"address\":\"A1\",\"label\":\"System Name\",\"classification\":\"" + (pending ? "APPROVAL_REQUIRED" : "SYSTEM_METADATA") + "\",\"dataType\":\"" + dataType + "\",\"required\":" + (missing ? "true" : "false") + ",\"evidenceSources\":[],\"populationMethod\":\"MANUAL\",\"requiresApproval\":" + (pending ? "true" : "false") + ",\"reviewStatus\":\"" + mappingReviewStatus + "\"},{\"id\":\"static-preserve\",\"sheet\":\"Draft\",\"address\":\"C1\",\"label\":\"Static\",\"classification\":\"STATIC_CONTENT\",\"dataType\":\"text\",\"required\":false,\"evidenceSources\":[],\"populationMethod\":\"NONE\",\"requiresApproval\":false,\"reviewStatus\":\"approved\"}]}",
                new UTF8Encoding(false));
            string valuesJson = omitted
                ? "{\"schemaVersion\":1,\"draft\":true,\"values\":[]}"
                : "{\"schemaVersion\":1,\"draft\":true,\"values\":[{\"fieldId\":\"system-name\",\"proposedValue\":\"Approved system name\",\"dataType\":\"" + dataType + "\",\"evidenceIds\":[\"" + evidenceId + "\"],\"reviewStatus\":\"" + reviewStatus + "\"}]}";
            File.WriteAllText(values, valuesJson, new UTF8Encoding(false));
            File.WriteAllText(generationReport,
                "{\"schemaVersion\":1,\"draft\":true,\"templateSha256\":\"" + hash + "\",\"populatedFieldIds\":[" + (omitted ? "" : "\"system-name\"") + "],\"skippedFieldIds\":[\"static-preserve\"],\"pendingFieldIds\":[" + (pending ? "\"system-name\"" : "") + "],\"evidenceReferences\":[" + (wrongEvidence ? "\"EV-UNKNOWN\"" : "\"EV-000001\"") + "]}",
                new UTF8Encoding(false));
            if (mode == "pending-reason")
                File.WriteAllText(generationReport, File.ReadAllText(generationReport).Replace(
                    "\"evidenceReferences\":", "\"pendingFieldReasons\":[{\"fieldId\":\"system-name\",\"sheet\":\"Draft\",\"reason\":\"Existing approval review reason.\"}],\"evidenceReferences\":"));
            if (mode == "valid")
                File.WriteAllText(generationReport, File.ReadAllText(generationReport).Replace(
                    "\"skippedFieldIds\":[\"static-preserve\"]", "\"skippedFieldIds\":[\"system-name\",\"static-preserve\"]"));
            if (mode == "multiple-issues" || mode == "mixed-issues")
                AppendArrayItem(values, "{\"fieldId\":\"system-name\",\"proposedValue\":\"Approved system name\",\"dataType\":\"text\",\"evidenceIds\":[\"EV-000001\"],\"reviewStatus\":\"approved\"}");

            if (mode == "whitespace")
            {
                AppendArrayItem(mapping, "{\"id\":\"trailing-name\",\"sheet\":\"Draft \",\"address\":\"A1\",\"label\":\"System Name\",\"classification\":\"SYSTEM_METADATA\",\"dataType\":\"text\",\"required\":false,\"evidenceSources\":[],\"populationMethod\":\"MANUAL\",\"requiresApproval\":false,\"reviewStatus\":\"approved\"}");
                AppendArrayItem(values, "{\"fieldId\":\"trailing-name\",\"proposedValue\":\"Distinct approved name\",\"dataType\":\"text\",\"evidenceIds\":[\"EV-000001\"],\"reviewStatus\":\"approved\"}");
                File.WriteAllText(generationReport, File.ReadAllText(generationReport).Replace(
                    "\"populatedFieldIds\":[\"system-name\"]", "\"populatedFieldIds\":[\"system-name\",\"trailing-name\"]"));
            }
            if (mode == "identical" || mode == "unreported-skip")
                File.WriteAllText(mapping, File.ReadAllText(mapping)
                    .Replace("\"SYSTEM_METADATA\"", "\"STATIC_CONTENT\"")
                    .Replace("\"MANUAL\"", "\"NONE\""));
            if (mode == "identical")
                File.WriteAllText(generationReport, File.ReadAllText(generationReport).Replace(
                    "\"skippedFieldIds\":[\"static-preserve\"]", "\"skippedFieldIds\":[\"system-name\",\"static-preserve\"]"));
            if (mode == "picture-identical")
                File.WriteAllText(values, File.ReadAllText(values).Replace("Approved system name", "Original example"));

            if (mode == "preservation")
            {
                ModifyPreservationFixture(generated);
            }
            else if (missing)
            {
                ModifyGeneratedValue(generated, "Original example");
            }
            else if (!omitted && mode != "picture-identical" && mode != "approved-resize")
            {
                ModifyGeneratedValue(generated, pending || mode == "readback-mismatch"
                    ? "Original example" : "Approved system name");
            }
            if ((mode == "identical" || mode == "picture-identical")
                && ComputeSha256(template) != ComputeSha256(generated))
                throw new InvalidOperationException("Geometry control copies are not byte-identical.");
            if (mode == "whitespace" || mode == "wrong-sheet")
                EditWorkbook(generated, workbook => workbook.Worksheets.Item("Draft ").Range("A1").Value2 =
                    mode == "whitespace" ? "Distinct approved name" : "Unapproved change");
            if (mode == "move" || mode == "resize" || mode == "empty-style" || mode == "cell-style")
                EditWorkbook(generated, workbook =>
                {
                    dynamic worksheet = workbook.Worksheets.Item("Draft");
                    try
                    {
                        if (mode == "move") worksheet.Shapes.Item("Context 1").Left += 3;
                        if (mode == "resize") worksheet.Shapes.Item("Context 2").Width += 8;
                        if (mode == "empty-style") worksheet.Shapes.Item("Context 5").TextFrame.Characters().Font.Bold = true;
                        if (mode == "cell-style") worksheet.Range("A1").Font.Bold = true;
                    }
                    finally { Release((object)worksheet); }
                });

            if (mode == "approved-resize")
                EditWorkbook(generated, workbook =>
                {
                    dynamic worksheet = workbook.Worksheets.Item("Draft");
                    dynamic shape = null, anchor = null;
                    try
                    {
                        worksheet.Activate();
                        shape = worksheet.Shapes.Item("Context 1");
                        anchor = shape.TopLeftCell;
                        string address = anchor.Address;
                        File.WriteAllText(mapping, File.ReadAllText(mapping).Replace("\"address\":\"A1\"",
                            "\"address\":\"\",\"targetType\":\"textBox\",\"shapeName\":\"Context 1\",\"shapeType\":17,\"anchorAddress\":\"" + address + "\""));
                        File.WriteAllText(values, File.ReadAllText(values).Replace("Approved system name", "Approved"));
                        shape.TextFrame.Characters().Text = "Approved";
                        shape.Width += 8;
                    }
                    finally { Release((object)anchor); Release((object)shape); Release((object)worksheet); }
                });
            ProcessResult result = Run(enginePath, template, mapping, evidence, values, generated, generationReport, output);
            if (result.ExitCode != expectedExitCode)
                throw new InvalidOperationException("Unexpected exit code " + result.ExitCode + " for " + name + ": "
                    + result.Output + (File.Exists(Path.Combine(output, "validation-report.json"))
                        ? File.ReadAllText(Path.Combine(output, "validation-report.json")) : "No validation report was written."));
            if (!Directory.Exists(output))
                throw new InvalidOperationException("Validation output was not created for " + name + ".");
            if (!File.Exists(Path.Combine(output, "validation-report.json"))
                || !File.Exists(Path.Combine(output, "validation-report.md")))
                throw new InvalidOperationException("Validation reports missing for " + name + ".");
            ValidationSnapshot validation = ReadJson<ValidationSnapshot>(Path.Combine(output, "validation-report.json"));
            AssertSummary(validation, ReadJson<MappingSnapshot>(mapping));
            AssertCaseOutcome(validation, mode);
            if (File.Exists(template + ".modified"))
                throw new InvalidOperationException("Unexpected template sidecar.");
            Console.WriteLine("PASS " + name);
        }

        private static void AssertSummary(ValidationSnapshot report, MappingSnapshot mapping)
        {
            Assert(report.SheetCoverage != null && report.PendingFieldReasons != null
                && report.Issues != null && report.FitChecks != null
                && report.ReadbackMatchFieldIds != null && report.ErrorFieldIds != null
                && report.ReviewFieldIds != null, "Structured report collections are missing.");
            foreach (CoverageSnapshot sheet in report.SheetCoverage)
            {
                Assert(sheet.MappedFieldCount == mapping.Fields.Count(field => field.Sheet == sheet.Sheet),
                    "Exact worksheet identity or mapped total differs for [" + sheet.Sheet + "].");
                Assert(sheet.MappedFieldCount == sheet.PopulatedFieldCount + sheet.InvalidFieldCount
                    + sheet.PendingFieldCount + sheet.SkippedFieldCount, "Worksheet buckets are not exclusive.");
            }
            Assert(report.SheetCoverage.Count == mapping.Fields.Select(field => field.Sheet).Distinct().Count(),
                "Distinct worksheet identities were merged.");
            Assert(report.MappedFieldCount == mapping.Fields.Count
                && report.MappedFieldCount == report.SheetCoverage.Sum(sheet => sheet.MappedFieldCount),
                "Global mapped count differs.");
            Assert(report.ValidFieldCount == report.SheetCoverage.Sum(sheet => sheet.PopulatedFieldCount)
                && report.InvalidFieldCount == report.SheetCoverage.Sum(sheet => sheet.InvalidFieldCount)
                && report.PendingFieldCount == report.SheetCoverage.Sum(sheet => sheet.PendingFieldCount)
                && report.SkippedFieldCount == report.SheetCoverage.Sum(sheet => sheet.SkippedFieldCount),
                "Global outcomes differ from worksheet buckets.");
            Assert(report.MappedFieldCount == report.ValidFieldCount + report.InvalidFieldCount
                + report.PendingFieldCount + report.SkippedFieldCount, "Global buckets are not exclusive.");
            Assert(report.ReadbackMatchFieldCount == report.ReadbackMatchFieldIds.Count
                && report.ReadbackMatchFieldIds.Distinct(StringComparer.OrdinalIgnoreCase).Count()
                    == report.ReadbackMatchFieldCount, "Readback metric is not a distinct-field count.");
            foreach (string severity in new[] { "ERROR", "NEEDS_REVIEW" })
            {
                List<IssueSnapshot> issues = report.Issues.Where(issue => issue.Severity == severity).ToList();
                List<string> fields = issues.Where(issue => !string.IsNullOrWhiteSpace(issue.FieldId))
                    .Select(issue => issue.FieldId.Trim()).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                List<string> actualFields = severity == "ERROR" ? report.ErrorFieldIds : report.ReviewFieldIds;
                Assert(new HashSet<string>(fields, StringComparer.OrdinalIgnoreCase).SetEquals(actualFields)
                    && fields.Count == actualFields.Count, "Affected field identities differ from issues.");
                Assert(issues.Count == (severity == "ERROR" ? report.ErrorIssueCount : report.ReviewIssueCount),
                    "Issue count differs from issue array.");
                Assert(issues.Count(issue => string.IsNullOrWhiteSpace(issue.FieldId))
                    == (severity == "ERROR" ? report.WorkbookErrorIssueCount : report.WorkbookReviewIssueCount),
                    "Workbook findings were assigned invented field IDs.");
            }
            string expectedStatus = report.ErrorIssueCount > 0 || report.InvalidFieldCount > 0 ? "INVALID"
                : report.ReviewIssueCount > 0 || report.PendingFieldCount > 0 ? "NEEDS_REVIEW"
                : "READY_FOR_HUMAN_REVIEW";
            Assert(report.Status == expectedStatus, "Status does not match issues and field outcomes.");
            Assert(report.FitChecks.All(fit => fit.PrintFit == "UNVERIFIED"), "Print-fit limitation was suppressed.");
        }

        private static void AssertCaseOutcome(ValidationSnapshot report, string mode)
        {
            bool pending = mode == "missing" || mode == "optional-missing" || mode == "pending"
                || mode == "pending-reason" || mode == "unverified-fit" || mode == "unreported-skip";
            bool invalid = mode == "evidence" || mode == "unsupported" || mode == "approved-resize"
                || mode == "failed-fit" || mode == "multiple-issues" || mode == "mixed-issues"
                || mode == "readback-mismatch";
            int populated = pending || invalid || mode == "identical" ? 0 : mode == "whitespace" ? 2 : 1;
            Assert(report.ValidFieldCount == populated && report.InvalidFieldCount == (invalid ? 1 : 0)
                && report.PendingFieldCount == (pending ? 1 : 0)
                && report.SkippedFieldCount == (mode == "identical" ? 2 : 1),
                "Unexpected exclusive outcomes for " + mode + ".");
            bool matched = mode != "missing" && mode != "optional-missing" && mode != "pending"
                && mode != "pending-reason" && mode != "identical" && mode != "unreported-skip"
                && mode != "readback-mismatch" && mode != "evidence" && mode != "unsupported";
            Assert(report.ReadbackMatchFieldCount == (matched ? mode == "whitespace" ? 2 : 1 : 0),
                "Readback matches were conflated with validation outcomes for " + mode + ".");
            if (matched)
                Assert(report.ReadbackMatchFieldIds.Contains("system-name"), "Matching readback identity is missing.");
            if (pending)
            {
                Assert(report.PendingFieldReasons.Count(reason => reason.FieldId == "system-name") == 1,
                    "Pending reason was omitted or duplicated.");
                Assert(report.PendingFieldReasons.Single(reason => reason.FieldId == "system-name").Sheet == "Draft",
                    "Pending reason worksheet differs.");
            }
            if (mode == "pending-reason")
                Assert(report.PendingFieldReasons.Single(reason => reason.FieldId == "system-name").Reason
                    == "Existing approval review reason.", "Existing pending reason was replaced.");
            if (mode == "missing" || mode == "optional-missing")
                Assert(report.Issues.Any(issue => issue.FieldId == "system-name" && issue.Severity == "NEEDS_REVIEW"
                    && issue.Category == (mode == "missing" ? "required-missing" : "missing")),
                    "Missing value review was suppressed.");
            if (mode == "unreported-skip")
                Assert(report.Issues.Count == 0 && report.Status == "NEEDS_REVIEW",
                    "An unclassified field was incorrectly reported ready.");
            if (mode == "whitespace")
            {
                Assert(report.SheetCoverage.Single(sheet => sheet.Sheet == "Draft").PopulatedFieldCount == 1
                    && report.SheetCoverage.Single(sheet => sheet.Sheet == "Draft ").PopulatedFieldCount == 1,
                    "Trailing whitespace worksheet identities were merged.");
            }
            if (mode == "failed-fit" || mode == "multiple-issues" || mode == "approved-resize"
                || mode == "unverified-fit" || mode == "mixed-issues")
            {
                string fitStatus = mode == "unverified-fit" || mode == "mixed-issues" ? "UNVERIFIED" : "FAILED";
                Assert(report.FitChecks.Single(fit => fit.FieldId == "system-name").Status == fitStatus
                    && report.Issues.Any(issue => issue.FieldId == "system-name" && issue.Category == "content-fit"
                        && issue.Severity == (fitStatus == "FAILED" ? "ERROR" : "NEEDS_REVIEW")),
                    "Fit finding or matching field identity was suppressed.");
            }
            if (mode == "multiple-issues")
                Assert(report.ErrorIssueCount == 2 && report.ErrorFieldIds.Count == 1
                    && report.Issues.Count(issue => issue.FieldId == "system-name") == 2,
                    "Multiple errors on one field were counted as separate affected fields.");
            if (mode == "mixed-issues")
                Assert(report.ErrorIssueCount == 1 && report.ReviewIssueCount == 1
                    && report.ErrorFieldIds.SequenceEqual(new[] { "system-name" })
                    && report.ReviewFieldIds.SequenceEqual(new[] { "system-name" }),
                    "Error/review overlap was lost instead of assigning the exclusive invalid outcome.");
            if (mode == "move" || mode == "resize" || mode == "empty-style" || mode == "cell-style"
                || mode == "approved-resize")
                Assert(report.Issues.Any(issue => issue.Severity == "ERROR"
                    && issue.Category == (mode == "cell-style" ? "preservation" : "drawing-preservation")
                    && issue.FieldId == null), "Workbook preservation finding was suppressed or assigned a field ID.");
            if (mode == "drawing-review" || mode == "picture-identical")
                Assert(report.WorkbookReviewIssueCount == 1 && report.ReviewFieldIds.Count == 0
                    && report.Issues.Any(issue => issue.Category == "drawing-preservation"
                        && issue.Severity == "NEEDS_REVIEW" && issue.FieldId == null),
                    "Unsupported drawing review was suppressed or assigned a field ID.");
            if (mode == "hash")
                Assert(report.WorkbookErrorIssueCount == 2 && report.ErrorFieldIds.Count == 0,
                    "Workbook hash errors were counted as invalid mapped fields.");
        }

        private static T ReadJson<T>(string path)
        {
            using (FileStream stream = File.OpenRead(path))
                return (T)new DataContractJsonSerializer(typeof(T)).ReadObject(stream);
        }

        private static void Assert(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException(message);
        }

        [DataContract]
        private sealed class ValidationSnapshot
        {
            [DataMember(Name = "status")] public string Status { get; set; }
            [DataMember(Name = "mappedFieldCount")] public int MappedFieldCount { get; set; }
            [DataMember(Name = "validFieldCount")] public int ValidFieldCount { get; set; }
            [DataMember(Name = "invalidFieldCount")] public int InvalidFieldCount { get; set; }
            [DataMember(Name = "pendingFieldCount")] public int PendingFieldCount { get; set; }
            [DataMember(Name = "skippedFieldCount")] public int SkippedFieldCount { get; set; }
            [DataMember(Name = "readbackMatchFieldCount")] public int ReadbackMatchFieldCount { get; set; }
            [DataMember(Name = "readbackMatchFieldIds")] public List<string> ReadbackMatchFieldIds { get; set; }
            [DataMember(Name = "errorIssueCount")] public int ErrorIssueCount { get; set; }
            [DataMember(Name = "reviewIssueCount")] public int ReviewIssueCount { get; set; }
            [DataMember(Name = "errorFieldIds")] public List<string> ErrorFieldIds { get; set; }
            [DataMember(Name = "reviewFieldIds")] public List<string> ReviewFieldIds { get; set; }
            [DataMember(Name = "workbookErrorIssueCount")] public int WorkbookErrorIssueCount { get; set; }
            [DataMember(Name = "workbookReviewIssueCount")] public int WorkbookReviewIssueCount { get; set; }
            [DataMember(Name = "sheetCoverage")] public List<CoverageSnapshot> SheetCoverage { get; set; }
            [DataMember(Name = "issues")] public List<IssueSnapshot> Issues { get; set; }
            [DataMember(Name = "pendingFieldReasons")] public List<PendingSnapshot> PendingFieldReasons { get; set; }
            [DataMember(Name = "fitChecks")] public List<FitSnapshot> FitChecks { get; set; }
        }

        [DataContract]
        private sealed class CoverageSnapshot
        {
            [DataMember(Name = "sheet")] public string Sheet { get; set; }
            [DataMember(Name = "mappedFieldCount")] public int MappedFieldCount { get; set; }
            [DataMember(Name = "populatedFieldCount")] public int PopulatedFieldCount { get; set; }
            [DataMember(Name = "invalidFieldCount")] public int InvalidFieldCount { get; set; }
            [DataMember(Name = "pendingFieldCount")] public int PendingFieldCount { get; set; }
            [DataMember(Name = "skippedFieldCount")] public int SkippedFieldCount { get; set; }
        }

        [DataContract]
        private sealed class IssueSnapshot
        {
            [DataMember(Name = "severity")] public string Severity { get; set; }
            [DataMember(Name = "category")] public string Category { get; set; }
            [DataMember(Name = "fieldId")] public string FieldId { get; set; }
        }

        [DataContract]
        private sealed class PendingSnapshot
        {
            [DataMember(Name = "fieldId")] public string FieldId { get; set; }
            [DataMember(Name = "sheet")] public string Sheet { get; set; }
            [DataMember(Name = "reason")] public string Reason { get; set; }
        }

        [DataContract]
        private sealed class FitSnapshot
        {
            [DataMember(Name = "fieldId")] public string FieldId { get; set; }
            [DataMember(Name = "status")] public string Status { get; set; }
            [DataMember(Name = "printFit")] public string PrintFit { get; set; }
        }

        [DataContract]
        private sealed class MappingSnapshot
        {
            [DataMember(Name = "fields")] public List<FieldSnapshot> Fields { get; set; }
        }

        [DataContract]
        private sealed class FieldSnapshot
        {
            [DataMember(Name = "sheet")] public string Sheet { get; set; }
        }

        private static void AppendArrayItem(string path, string json)
        {
            string current = File.ReadAllText(path);
            File.WriteAllText(path, current.Substring(0, current.Length - 2) + "," + json + "]}",
                new UTF8Encoding(false));
        }

        private static void EditWorkbook(string path, Action<dynamic> action)
        {
            dynamic excel = null, books = null, book = null;
            try
            {
                excel = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
                excel.Visible = false;
                excel.DisplayAlerts = false;
                excel.EnableEvents = false;
                excel.AutomationSecurity = 3;
                books = excel.Workbooks;
                book = books.Open(path, 0, false);
                action(book);
                book.Save();
            }
            finally
            {
                if ((object)book != null) { try { book.Close(false); } finally { Release((object)book); } }
                Release((object)books);
                if ((object)excel != null) { try { excel.Quit(); } finally { Release((object)excel); } }
            }
        }

        private static void ModifyGeneratedValue(string path, string value)
        {
            dynamic excel = null;
            dynamic workbooks = null;
            dynamic workbook = null;
            dynamic sheet = null;
            try
            {
                excel = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
                excel.Visible = false;
                excel.DisplayAlerts = false;
                excel.EnableEvents = false;
                excel.AutomationSecurity = 3;
                workbooks = excel.Workbooks;
                workbook = workbooks.Open(path);
                sheet = workbook.Worksheets.Item("Draft");
                sheet.Range("A1").Value2 = value;
                workbook.Save();
            }
            finally
            {
                Release((object)sheet);
                if ((object)workbook != null)
                {
                    try { workbook.Close(false); }
                    catch { }
                    Release((object)workbook);
                }
                Release((object)workbooks);
                if ((object)excel != null)
                {
                    try { excel.Quit(); }
                    catch { }
                    Release((object)excel);
                }
            }
        }

        private static void ModifyPreservationFixture(string path)
        {
            dynamic excel = null;
            dynamic workbooks = null;
            dynamic workbook = null;
            dynamic sheet = null;
            dynamic formula = null;
            try
            {
                excel = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
                excel.Visible = false;
                excel.DisplayAlerts = false;
                excel.EnableEvents = false;
                excel.AutomationSecurity = 3;
                workbooks = excel.Workbooks;
                workbook = workbooks.Open(path);
                sheet = workbook.Worksheets.Item("Draft");
                sheet.Range("A1").Value2 = "Approved system name";
                sheet.Range("C1").Value2 = "Changed static text";
                formula = sheet.Range("B1");
                formula.Formula = "=2+2";
                sheet.Range("D1").Font.Bold = true;
                workbook.Save();
            }
            finally
            {
                Release((object)formula);
                Release((object)sheet);
                if ((object)workbook != null)
                {
                    try { workbook.Close(false); }
                    catch { }
                    Release((object)workbook);
                }
                Release((object)workbooks);
                if ((object)excel != null)
                {
                    try { excel.Quit(); }
                    catch { }
                    Release((object)excel);
                }
            }
        }

        private static ProcessResult Run(string enginePath, string template, string mapping,
            string evidence, string values, string generated, string report, string output)
        {
            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = Path.GetFullPath(enginePath),
                Arguments = "validate-isms " + Quote(template) + " " + Quote(mapping) + " "
                    + Quote(evidence) + " " + Quote(values) + " " + Quote(generated) + " "
                    + Quote(report) + " " + Quote(output),
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };
            using (Process process = Process.Start(startInfo))
            {
                string standardOutput = process.StandardOutput.ReadToEnd();
                string standardError = process.StandardError.ReadToEnd();
                process.WaitForExit();
                return new ProcessResult { ExitCode = process.ExitCode, Output = standardOutput + standardError };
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

        private static string Quote(string value)
        {
            return "\"" + value.Replace("\"", "\\\"") + "\"";
        }

        private sealed class ProcessResult
        {
            public int ExitCode;
            public string Output;
        }
    }
}
