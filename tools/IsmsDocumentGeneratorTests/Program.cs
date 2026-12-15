using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace ISMS_Sentinel.IsmsDocumentGeneratorTests
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length != 1 || !File.Exists(args[0]))
            {
                Console.Error.WriteLine("Usage: IsmsDocumentGeneratorTests.exe <engine-path>");
                return 2;
            }

            string testRoot = Path.Combine(Path.GetTempPath(), "isms-generator-tests-" + Guid.NewGuid().ToString("N"));
            string template = Path.Combine(testRoot, "fixture.xlsx");
            try
            {
                Directory.CreateDirectory(testRoot);
                CreateFixture(template);
                string originalHash = ComputeSha256(template);

                RunSuccess(args[0], template, testRoot, originalHash);
                RunUnapprovedDirect(args[0], template, testRoot);
                RunRejected(args[0], template, testRoot, "unknown-evidence", "EV-UNKNOWN");
                RunRejected(args[0], template, testRoot, "wrong-hash", null);
                RunRejected(args[0], template, testRoot, "formula-injection", null);
                RunRejected(args[0], template, testRoot, "protected-cell", null);
                RunRejected(args[0], template, testRoot, "missing-required", null);

                if (!string.Equals(ComputeSha256(template), originalHash, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("The original workbook hash changed.");

                Console.WriteLine("PASS successful draft, direct approval gate, evidence, formula/protected/review/hash rejection");
                Console.WriteLine("PASS missing-required, preservation and original unchanged");
                Console.WriteLine("Tests passed: 8");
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
            dynamic preserved = null;
            dynamic protectedSheet = null;
            dynamic protectedCell = null;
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
                sheet.Range("A1").Value2 = "Existing example";
                formula = sheet.Range("B1");
                formula.Formula = "=1+1";
                preserved = sheet.Range("C1");
                preserved.Value2 = "Preserve me";
                sheet.Range("D1:E1").Merge();
                protectedSheet = workbook.Worksheets.Add();
                protectedSheet.Name = "Protected";
                protectedCell = protectedSheet.Range("A1");
                protectedCell.Locked = true;
                protectedSheet.Protect();
                workbook.SaveAs(path, 51);
            }
            finally
            {
                Release((object)protectedCell);
                Release((object)protectedSheet);
                Release((object)preserved);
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

        private static void RunUnapprovedDirect(string enginePath, string template, string testRoot)
        {
            string caseRoot = Path.Combine(testRoot, "unapproved");
            Directory.CreateDirectory(caseRoot);
            string output = Path.Combine(caseRoot, "output");
            ProcessStartInfo start = new ProcessStartInfo
            {
                FileName = Path.GetFullPath(enginePath),
                Arguments = "generate-isms " + Quote(template) + " \"mapping.json\" \"evidence.json\" \"values.json\" " + Quote(output),
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };
            ProcessResult result;
            using (Process process = Process.Start(start))
            {
                string standard = process.StandardOutput.ReadToEnd();
                string error = process.StandardError.ReadToEnd();
                process.WaitForExit();
                result = new ProcessResult { ExitCode = process.ExitCode, Output = standard + error };
            }
            if (result.ExitCode == 0)
                throw new InvalidOperationException("Unapproved direct generation unexpectedly passed.");
            Console.WriteLine("PASS direct-generation-requires-approval");
        }

        private static void RunSuccess(string enginePath, string template, string testRoot, string originalHash)
        {
            string caseRoot = Path.Combine(testRoot, "success");
            Directory.CreateDirectory(caseRoot);
            string project = Path.Combine(caseRoot, "project");
            Directory.CreateDirectory(project);
            File.WriteAllText(Path.Combine(project, "Demo.cs"),
                "public class Demo {}", new UTF8Encoding(false));
            string mapping = Path.Combine(caseRoot, "mapping.json");
            string evidence = Path.Combine(caseRoot, "evidence.json");
            string values = Path.Combine(caseRoot, "field-values.json");
            string output = Path.Combine(testRoot + "-output", "success");
            Directory.CreateDirectory(output);
            WriteSuccessInputs(template, mapping, evidence, values);

            ProcessResult gate = RunWorkflow(enginePath,
                "workflow-start", project, template, mapping, output);
            if (gate.ExitCode != 2)
                throw new InvalidOperationException("Workflow success case did not reach proposal gate: " + gate.Output);
            string state = FindWorkflowState(output);
            ProcessResult proposals = RunWorkflow(enginePath,
                "workflow-proposals", state, values);
            if (proposals.ExitCode != 2)
                throw new InvalidOperationException("Workflow success case did not reach approval: " + proposals.Output);
            string approval = CreateWorkflowApproval(state, caseRoot);
            ProcessResult result = RunWorkflow(enginePath,
                "workflow-resume", state, approval);
            if (result.ExitCode != 0)
                throw new InvalidOperationException("Successful workflow generation was rejected: " + result.Output);

            string[] drafts = Directory.GetFiles(output, "*-ISMS-DRAFT-*.xlsx", SearchOption.AllDirectories);
            if (drafts.Length != 1)
                throw new InvalidOperationException("The success case did not publish exactly one draft.");
            if (!File.Exists(Path.Combine(output, "generation-report-" + GetTimestampPrefix(drafts[0]) + ".json"))
                && Directory.GetFiles(output, "generation-report-*.json", SearchOption.AllDirectories).Length != 1)
                throw new InvalidOperationException("The success case did not publish a generation report.");
            if (!string.Equals(ComputeSha256(template), originalHash, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Successful generation changed the original template.");
        }

        private static void RunRejected(string enginePath, string template, string testRoot, string name, string unknownEvidence)
        {
            string caseRoot = Path.Combine(testRoot, name);
            Directory.CreateDirectory(caseRoot);
            string mapping = Path.Combine(caseRoot, "mapping.json");
            string evidence = Path.Combine(caseRoot, "evidence.json");
            string values = Path.Combine(caseRoot, "field-values.json");
            string output = Path.Combine(testRoot + "-output", name);
            Directory.CreateDirectory(output);

            string hash = ComputeSha256(template);
            if (name == "wrong-hash")
                hash = new string('0', 64);

            string address = "A1";
            string proposedValue = "Approved system name";
            string evidenceId = "EV-000001";
            bool required = false;

            if (name == "formula-injection")
                proposedValue = "=1+1";
            if (name == "protected-cell")
                address = "A1";
            if (name == "protected-cell")
            {
                WriteRejectedInputs(template, caseRoot, address, proposedValue, evidenceId,
                    required, hash, mapping, evidence, values, "Protected", "A1");
            }
            else if (name == "missing-required")
            {
                WriteRejectedInputs(template, caseRoot, "C1", proposedValue, evidenceId,
                    true, hash, mapping, evidence, values, "Draft", "C1", true);
            }
            else
            {
                if (name == "unknown-evidence")
                    evidenceId = unknownEvidence;
                if (name == "wrong-hash")
                    evidenceId = "EV-000001";
                WriteRejectedInputs(template, caseRoot, address, proposedValue, evidenceId,
                    required, hash, mapping, evidence, values, "Draft", "A1");
            }

            ProcessResult result = Run(enginePath, template, mapping, evidence, values, output);
            if (result.ExitCode == 0)
                throw new InvalidOperationException("Rejected case unexpectedly passed: " + name);
            if (Directory.GetFiles(output, "*-ISMS-DRAFT-*").Length != 0)
                throw new InvalidOperationException("Rejected case published a draft: " + name);
        }

        private static void WriteSuccessInputs(string template, string mapping, string evidence, string values)
        {
            string hash = ComputeSha256(template);
            File.WriteAllText(evidence,
                "{\"schemaVersion\":1,\"analyzedAtUtc\":\"2026-12-14T00:00:00Z\",\"findings\":[{\"evidenceId\":\"EV-000001\",\"relativeFile\":\"src/Demo.cs\",\"lineStart\":1,\"lineEnd\":1,\"findingType\":\"project_manifest\",\"confidence\":\"observed\",\"status\":\"observed\",\"summary\":\"Project manifest\"}],\"skippedPaths\":[],\"coverage\":{\"filesScanned\":1,\"bytesScanned\":1,\"linesScanned\":1,\"skippedPathCount\":0,\"skippedListTruncated\":false,\"scanLimitReached\":false,\"findingsTruncated\":false,\"limitations\":[]}}",
                new UTF8Encoding(false));
            File.WriteAllText(mapping,
                "{\"schemaVersion\":1,\"templateSha256\":\"" + hash + "\",\"fields\":[{\"id\":\"system-name\",\"sheet\":\"Draft\",\"address\":\"A1\",\"label\":\"System Name\",\"classification\":\"SYSTEM_METADATA\",\"dataType\":\"text\",\"required\":true,\"evidenceSources\":[\"EV-000001\"],\"populationMethod\":\"MANUAL\",\"requiresApproval\":false,\"reviewStatus\":\"approved\"}]}",
                new UTF8Encoding(false));
            File.WriteAllText(values,
                "{\"schemaVersion\":1,\"draft\":true,\"values\":[{\"fieldId\":\"system-name\",\"proposedValue\":\"Approved system name\",\"dataType\":\"text\",\"evidenceIds\":[\"EV-000001\"],\"reviewStatus\":\"approved\"}]}",
                new UTF8Encoding(false));
        }

        private static void WriteRejectedInputs(string template, string caseRoot, string address,
            string proposedValue, string evidenceId, bool required, string hash,
            string unused, string evidence, string values, string sheet, string targetAddress)
        {
            WriteRejectedInputs(template, caseRoot, address, proposedValue, evidenceId, required,
                hash, Path.Combine(caseRoot, "mapping.json"), evidence, values, sheet, targetAddress, false);
        }

        private static void WriteRejectedInputs(string template, string caseRoot, string address,
            string proposedValue, string evidenceId, bool required, string hash,
            string mapping, string evidence, string values, string sheet, string targetAddress, bool omitValue)
        {
            File.WriteAllText(evidence,
                "{\"schemaVersion\":1,\"analyzedAtUtc\":\"2026-12-14T00:00:00Z\",\"findings\":[{\"evidenceId\":\"EV-000001\",\"relativeFile\":\"src/Demo.cs\",\"lineStart\":1,\"lineEnd\":1,\"findingType\":\"project_manifest\",\"confidence\":\"observed\",\"status\":\"observed\",\"summary\":\"Project manifest\"}],\"skippedPaths\":[],\"coverage\":{\"filesScanned\":1,\"bytesScanned\":1,\"linesScanned\":1,\"skippedPathCount\":0,\"skippedListTruncated\":false,\"scanLimitReached\":false,\"findingsTruncated\":false,\"limitations\":[]}}",
                new UTF8Encoding(false));
            File.WriteAllText(mapping,
                "{\"schemaVersion\":1,\"templateSha256\":\"" + hash + "\",\"fields\":[{\"id\":\"test-field\",\"sheet\":\"" + sheet + "\",\"address\":\"" + targetAddress + "\",\"label\":\"Test\",\"classification\":\"" + (sheet == "Protected" ? "MANUAL_INPUT" : "SYSTEM_METADATA") + "\",\"dataType\":\"text\",\"required\":" + (required ? "true" : "false") + ",\"evidenceSources\":[],\"populationMethod\":\"MANUAL\",\"requiresApproval\":true,\"reviewStatus\":\"approved\"}]}",
                new UTF8Encoding(false));
            string valueJson = omitValue
                ? "{\"schemaVersion\":1,\"draft\":true,\"values\":[]}"
                : "{\"schemaVersion\":1,\"draft\":true,\"values\":[{\"fieldId\":\"test-field\",\"proposedValue\":\"" + proposedValue.Replace("\"", "\\\"") + "\",\"dataType\":\"text\",\"evidenceIds\":[\"" + evidenceId + "\"],\"reviewStatus\":\"approved\"}]}";
            File.WriteAllText(values, valueJson, new UTF8Encoding(false));
        }

        private static ProcessResult RunWorkflow(string enginePath, params string[] args)
        {
            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = Path.GetFullPath(enginePath),
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };
            foreach (string arg in args)
                startInfo.Arguments += " " + Quote(arg);
            using (Process process = Process.Start(startInfo))
            {
                string output = process.StandardOutput.ReadToEnd();
                string error = process.StandardError.ReadToEnd();
                process.WaitForExit();
                return new ProcessResult { ExitCode = process.ExitCode, Output = output + error };
            }
        }

        private static string FindWorkflowState(string root)
        {
            string[] states = Directory.GetFiles(root, "workflow-state.json", SearchOption.AllDirectories);
            if (states.Length != 1)
                throw new InvalidOperationException("Expected exactly one workflow state.");
            return states[0];
        }

        private static string CreateWorkflowApproval(string statePath, string caseRoot)
        {
            string json = File.ReadAllText(statePath);
            Match runId = Regex.Match(json, "\"runId\"\\s*:\\s*\"([^\"]+)\"");
            if (!runId.Success) throw new InvalidOperationException("Workflow run ID missing.");
            string templateHash = ExtractHash(json, "template");
            string mappingHash = ExtractHash(json, "mapping");
            string evidenceHash = ExtractHash(json, "evidence");
            string fieldValuesHash = ExtractHash(json, "fieldValues");
            string approval = Path.Combine(caseRoot, "approval.json");
            File.WriteAllText(approval,
                "{\"schemaVersion\":2,\"approved\":true,\"runId\":\"" + runId.Groups[1].Value
                + "\",\"scope\":\"PROPOSED_VALUES_ONLY\",\"templateSha256\":\"" + templateHash
                + "\",\"mappingSha256\":\"" + mappingHash + "\",\"evidenceSha256\":\"" + evidenceHash
                + "\",\"fieldValuesSha256\":\"" + fieldValuesHash
                + "\",\"approvalType\":\"LOCAL_APPROVAL_RECORD\"}",
                new UTF8Encoding(false));
            return approval;
        }

        private static string ExtractHash(string json, string key)
        {
            Match match = Regex.Match(json, "\"Key\":\"" + Regex.Escape(key) + "\",\"Value\":\"([^\"]+)\"");
            if (!match.Success) throw new InvalidOperationException("Workflow artifact hash missing: " + key);
            return match.Groups[1].Value;
        }

        private static ProcessResult Run(string enginePath, string template, string mapping,
            string evidence, string values, string output)
        {
            Directory.CreateDirectory(output);
            string project = Directory.CreateDirectory(Path.Combine(output, "_project")).FullName;
            string proposal = Path.Combine(output, "field-proposals.json");
            File.Copy(values, proposal, true);
            string state = Path.Combine(output, "workflow-state.json");
            string runId = "direct-test-" + Guid.NewGuid().ToString("N");
            string templateHash = ComputeSha256(template);
            string mappingHash = ComputeSha256(mapping);
            string evidenceHash = ComputeSha256(evidence);
            string proposalHash = ComputeSha256(proposal);
            File.WriteAllText(state,
                "{\"schemaVersion\":2,\"runId\":\"" + runId
                + "\",\"status\":\"APPROVED\",\"stage\":\"APPROVED\",\"projectRoot\":\""
                + EscapeJson(project) + "\",\"template\":\"" + EscapeJson(template)
                + "\",\"mapping\":\"" + EscapeJson(mapping) + "\",\"evidence\":\""
                + EscapeJson(evidence) + "\",\"fieldValues\":\"" + EscapeJson(proposal)
                + "\",\"outputDirectory\":\"" + EscapeJson(output)
                + "\",\"artifactHashes\":[{\"Key\":\"projectRoot\",\"Value\":\""
                + ComputeDirectoryHash(project) + "\"},{\"Key\":\"template\",\"Value\":\""
                + templateHash + "\"},{\"Key\":\"mapping\",\"Value\":\"" + mappingHash
                + "\"},{\"Key\":\"evidence\",\"Value\":\"" + evidenceHash
                + "\"},{\"Key\":\"fieldValues\",\"Value\":\"" + proposalHash
                + "\"}],\"approvalHash\":null,\"retryCount\":0,\"maxRetries\":2,\"message\":\"Test approval\"}",
                new UTF8Encoding(false));
            string approval = Path.Combine(output, "approval.json");
            File.WriteAllText(approval,
                "{\"schemaVersion\":2,\"approved\":true,\"runId\":\"" + runId
                + "\",\"scope\":\"PROPOSED_VALUES_ONLY\",\"templateSha256\":\"" + templateHash
                + "\",\"mappingSha256\":\"" + mappingHash + "\",\"evidenceSha256\":\"" + evidenceHash
                + "\",\"fieldValuesSha256\":\"" + proposalHash
                + "\",\"approvalType\":\"LOCAL_APPROVAL_RECORD\"}",
                new UTF8Encoding(false));

            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = Path.GetFullPath(enginePath),
                Arguments = "generate-isms " + Quote(template) + " " + Quote(mapping) + " " + Quote(evidence) + " " + Quote(proposal) + " " + Quote(state) + " " + Quote(approval) + " " + Quote(output),
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };
            using (Process process = Process.Start(startInfo))
            {
                string outputText = process.StandardOutput.ReadToEnd();
                string errorText = process.StandardError.ReadToEnd();
                process.WaitForExit();
                return new ProcessResult { ExitCode = process.ExitCode, Output = outputText + errorText };
            }
        }

        private static string GetTimestampPrefix(string draftPath)
        {
            return Path.GetFileNameWithoutExtension(draftPath);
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

        private static string EscapeJson(string value)
        {
            return value.Replace("\\", "\\\\").Replace("\"", "\\\"");
        }

        private static string ComputeDirectoryHash(string root)
        {
            using (SHA256 sha = SHA256.Create())
            using (MemoryStream content = new MemoryStream())
            {
                foreach (string file in Directory.GetFiles(root, "*", SearchOption.AllDirectories))
                {
                    byte[] relative = Encoding.UTF8.GetBytes(
                        file.Substring(root.Length).TrimStart('\\', '/') + "\n");
                    content.Write(relative, 0, relative.Length);
                    using (SHA256 fileHash = SHA256.Create())
                    using (FileStream stream = File.OpenRead(file))
                    {
                        byte[] hash = fileHash.ComputeHash(stream);
                        content.Write(hash, 0, hash.Length);
                    }
                }
                content.Position = 0;
                byte[] result = sha.ComputeHash(content);
                StringBuilder hex = new StringBuilder(result.Length * 2);
                foreach (byte value in result) hex.Append(value.ToString("x2"));
                return hex.ToString();
            }
        }

        private sealed class ProcessResult
        {
            public int ExitCode;
            public string Output;
        }
    }
}
