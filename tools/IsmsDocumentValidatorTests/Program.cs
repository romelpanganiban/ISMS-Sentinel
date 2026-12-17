using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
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

                if (!string.Equals(ComputeSha256(template), originalHash, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Original workbook changed.");

                Console.WriteLine("PASS valid, missing-required, preservation, evidence/hash/value and pending-review");
                Console.WriteLine("PASS original inputs unchanged");
                Console.WriteLine("Tests passed: 17");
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
            bool omitted = missing || mode == "identical";
            bool pending = mode == "pending";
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

            if (mode == "whitespace")
            {
                AppendArrayItem(mapping, "{\"id\":\"trailing-name\",\"sheet\":\"Draft \",\"address\":\"A1\",\"label\":\"System Name\",\"classification\":\"SYSTEM_METADATA\",\"dataType\":\"text\",\"required\":false,\"evidenceSources\":[],\"populationMethod\":\"MANUAL\",\"requiresApproval\":false,\"reviewStatus\":\"approved\"}");
                AppendArrayItem(values, "{\"fieldId\":\"trailing-name\",\"proposedValue\":\"Distinct approved name\",\"dataType\":\"text\",\"evidenceIds\":[\"EV-000001\"],\"reviewStatus\":\"approved\"}");
                File.WriteAllText(generationReport, File.ReadAllText(generationReport).Replace(
                    "\"populatedFieldIds\":[\"system-name\"]", "\"populatedFieldIds\":[\"system-name\",\"trailing-name\"]"));
            }
            if (mode == "identical")
                File.WriteAllText(mapping, File.ReadAllText(mapping)
                    .Replace("\"SYSTEM_METADATA\"", "\"STATIC_CONTENT\"")
                    .Replace("\"MANUAL\"", "\"NONE\""));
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
                ModifyGeneratedValue(generated, pending ? "Original example" : "Approved system name");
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
            string validationJson = File.ReadAllText(Path.Combine(output, "validation-report.json"));
            if (!validationJson.Contains("\"sheetCoverage\"")
                || !validationJson.Contains("\"pendingFieldReasons\""))
                throw new InvalidOperationException("Per-sheet coverage and pending reasons were not reported.");
            if (missing && !validationJson.Contains("required-missing"))
                throw new InvalidOperationException("Missing required input was not reported as pending.");
            if (mode == "whitespace" && (!validationJson.Contains("\"sheet\":\"Draft \"")
                || !validationJson.Contains("\"validFieldCount\":3")))
                throw new InvalidOperationException("Distinct worksheet identities or coverage were merged.");
            if ((mode == "move" || mode == "resize") && !validationJson.Contains("Drawing identity or layout differs"))
                throw new InvalidOperationException("A genuine geometry change was not identified.");
            if ((mode == "drawing-review" || mode == "picture-identical")
                && !validationJson.Contains("Embedded drawing internals could not be independently verified"))
                throw new InvalidOperationException("Unsupported drawing review was suppressed.");
            if ((mode == "empty-style" || mode == "cell-style") && !validationJson.Contains("preservation"))
                throw new InvalidOperationException("A genuine style mutation was not identified.");
            if (mode == "approved-resize" && (!validationJson.Contains("\"status\":\"FAILED\"")
                || !validationJson.Contains("resized bounds cannot establish original-layout fit")))
                throw new InvalidOperationException("A resized approved shape was incorrectly fit-verified.");
            if (File.Exists(template + ".modified"))
                throw new InvalidOperationException("Unexpected template sidecar.");
            Console.WriteLine("PASS " + name);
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
