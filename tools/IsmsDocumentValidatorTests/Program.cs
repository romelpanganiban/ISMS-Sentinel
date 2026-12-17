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

                if (!string.Equals(ComputeSha256(template), originalHash, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Original workbook changed.");

                Console.WriteLine("PASS valid, missing-required, preservation, evidence/hash/value and pending-review");
                Console.WriteLine("PASS original inputs unchanged");
                Console.WriteLine("Tests passed: 7");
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
                sheet.Range("A1").Value2 = "Original example";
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
            string valuesJson = missing
                ? "{\"schemaVersion\":1,\"draft\":true,\"values\":[]}"
                : "{\"schemaVersion\":1,\"draft\":true,\"values\":[{\"fieldId\":\"system-name\",\"proposedValue\":\"Approved system name\",\"dataType\":\"" + dataType + "\",\"evidenceIds\":[\"" + evidenceId + "\"],\"reviewStatus\":\"" + reviewStatus + "\"}]}";
            File.WriteAllText(values, valuesJson, new UTF8Encoding(false));
            File.WriteAllText(generationReport,
                "{\"schemaVersion\":1,\"draft\":true,\"templateSha256\":\"" + hash + "\",\"populatedFieldIds\":[" + (missing ? "" : "\"system-name\"") + "],\"skippedFieldIds\":[\"static-preserve\"],\"pendingFieldIds\":[" + (pending ? "\"system-name\"" : "") + "],\"evidenceReferences\":[" + (wrongEvidence ? "\"EV-UNKNOWN\"" : "\"EV-000001\"") + "]}",
                new UTF8Encoding(false));

            if (mode == "preservation")
            {
                ModifyPreservationFixture(generated);
            }
            else if (missing)
            {
                ModifyGeneratedValue(generated, "Original example");
            }
            else
            {
                ModifyGeneratedValue(generated, pending ? "Original example" : "Approved system name");
            }

            ProcessResult result = Run(enginePath, template, mapping, evidence, values, generated, generationReport, output);
            if (result.ExitCode != expectedExitCode)
                throw new InvalidOperationException("Unexpected exit code " + result.ExitCode + " for " + name + ": " + result.Output);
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
            if (File.Exists(template + ".modified"))
                throw new InvalidOperationException("Unexpected template sidecar.");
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
                sheet = workbook.Worksheets.Item(1);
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
                sheet = workbook.Worksheets.Item(1);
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
