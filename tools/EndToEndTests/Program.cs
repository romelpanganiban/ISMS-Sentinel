using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace ISMS_Sentinel.EndToEndTests
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length != 1 || !File.Exists(args[0]))
            {
                Console.Error.WriteLine("Usage: EndToEndTests.exe <engine-path>");
                return 2;
            }

            string root = Path.Combine(Path.GetTempPath(), "isms-e2e-" + Guid.NewGuid().ToString("N"));
            string output = root + "-output";
            try
            {
                Directory.CreateDirectory(root);
                Directory.CreateDirectory(output);
                string project = Path.Combine(root, "project");
                string template = Path.Combine(root, "fixture.xlsx");
                Directory.CreateDirectory(project);
                File.WriteAllText(Path.Combine(project, "Demo.cs"),
                    "using Microsoft.AspNetCore.Mvc;\npublic class DemoController {\nstring DummySecret = \"DUMMY-SECRET-DO-NOT-EXPORT\";\n}",
                    new UTF8Encoding(false));

                CreateFixture(template);
                string templateBefore = Sha(template);
                string projectBefore = Snapshot(project);

                ProcessResult manualEvidence = Run(args[0], "analyze-system", project,
                    Path.Combine(root, "evidence"));
                Assert(manualEvidence.ExitCode == 0, "Manual evidence stage failed.");
                string evidencePath = Path.Combine(root, "evidence", "system-evidence.json");
                string evidenceText = File.ReadAllText(evidencePath);
                Assert(!evidenceText.Contains("DUMMY-SECRET-DO-NOT-EXPORT"), "Dummy secret leaked into evidence.");
                string evidenceId = GetEvidenceId(evidenceText);

                string mapping = Path.Combine(root, "mapping.json");
                string mappingHash = Sha(template);
                File.WriteAllText(mapping,
                    "{\"schemaVersion\":1,\"templateSha256\":\"" + mappingHash + "\",\"fields\":[{\"id\":\"system-name\",\"sheet\":\"Draft\",\"address\":\"A1\",\"label\":\"System Name\",\"classification\":\"SYSTEM_METADATA\",\"dataType\":\"text\",\"required\":true,\"evidenceSources\":[\"" + evidenceId + "\"],\"populationMethod\":\"MANUAL\",\"requiresApproval\":false,\"reviewStatus\":\"approved\"}]}",
                    new UTF8Encoding(false));
                string values = Path.Combine(root, "field-values.json");
                File.WriteAllText(values,
                    "{\"schemaVersion\":1,\"draft\":true,\"values\":[{\"fieldId\":\"system-name\",\"proposedValue\":\"Approved system name\",\"dataType\":\"text\",\"evidenceIds\":[\"" + evidenceId + "\"],\"reviewStatus\":\"approved\"}]}",
                    new UTF8Encoding(false));

                ProcessResult gate = Run(args[0], "workflow-start", project, template, mapping,
                    Path.Combine(output, "success"));
                Assert(gate.ExitCode == 2, "Workflow did not stop for approval.");
                string state = FindState(Path.Combine(output, "success"));
                ProcessResult proposals = Run(args[0], "workflow-proposals", state, values);
                Assert(proposals.ExitCode == 2, "Workflow did not stop for approval after proposals.");
                string approval = CreateApproval(state, root);

                ProcessResult interrupted = Run(args[0], "workflow-status", state);
                Assert(interrupted.ExitCode == 2, "Interrupted workflow status was not resumable.");

                ProcessResult resumed = Run(args[0], "workflow-resume", state, approval);
                Assert(resumed.ExitCode == 0, "End-to-end resume failed: " + resumed.Output);
                Assert(resumed.Output.IndexOf("COMPLETED", StringComparison.OrdinalIgnoreCase) >= 0,
                    "Workflow did not complete.");

                Assert(Snapshot(project) == projectBefore, "Target project changed.");
                Assert(Sha(template) == templateBefore, "Template changed.");
                AssertNoDummySecret(root);

                string missingEvidenceValues = Path.Combine(root, "missing-evidence-values.json");
                File.WriteAllText(missingEvidenceValues,
                    "{\"schemaVersion\":1,\"draft\":true,\"values\":[{\"fieldId\":\"system-name\",\"proposedValue\":\"Approved system name\",\"dataType\":\"text\",\"evidenceIds\":[\"EV-UNKNOWN\"],\"reviewStatus\":\"approved\"}]}",
                    new UTF8Encoding(false));
                ProcessResult missingEvidenceStart = Run(args[0], "workflow-start", project, template, mapping,
                    Path.Combine(output, "missing-evidence"));
                Assert(missingEvidenceStart.ExitCode == 2, "Missing-evidence workflow did not reach proposal stage.");
                string missingEvidenceState = FindState(Path.Combine(output, "missing-evidence"));
                ProcessResult missingEvidence = Run(args[0], "workflow-proposals", missingEvidenceState, missingEvidenceValues);
                Assert(missingEvidence.ExitCode == 1, "Missing evidence was not rejected.");

                ProcessResult staleGate = Run(args[0], "workflow-start", project, template, mapping,
                    Path.Combine(output, "stale"));
                Assert(staleGate.ExitCode == 2, "Stale fixture did not reach approval gate.");
                string staleState = FindState(Path.Combine(output, "stale"));
                ProcessResult staleProposals = Run(args[0], "workflow-proposals", staleState, values);
                Assert(staleProposals.ExitCode == 2, "Stale fixture did not reach approval.");
                File.AppendAllText(mapping, " ", new UTF8Encoding(false));
                string staleApproval = CreateApproval(staleState, root);
                ProcessResult staleResume = Run(args[0], "workflow-resume", staleState, staleApproval);
                Assert(staleResume.ExitCode == 1, "Stale approval was not rejected.");

                ProcessResult invalidOutput = Run(args[0], "workflow-start", project, template, mapping,
                    project);
                Assert(invalidOutput.ExitCode == 1, "Invalid output inside target was accepted.");

                Console.WriteLine("PASS complete approval-gate resume and generated draft");
                Console.WriteLine("PASS interrupted status, missing evidence and stale approval");
                Console.WriteLine("PASS invalid output and unchanged target/template");
                Console.WriteLine("PASS dummy-secret exclusion");
                Console.WriteLine("Tests passed: 7");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Tests failed: " + ex.Message);
                return 1;
            }
            finally
            {
                if (Directory.Exists(root)) Directory.Delete(root, true);
                if (Directory.Exists(output)) Directory.Delete(output, true);
            }
        }

        private static void CreateFixture(string path)
        {
            dynamic excel = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
            dynamic workbooks = null;
            dynamic workbook = null;
            dynamic sheet = null;
            dynamic formula = null;
            dynamic merged = null;
            try
            {
                excel.Visible = false;
                excel.DisplayAlerts = false;
                excel.EnableEvents = false;
                excel.AutomationSecurity = 3;
                workbooks = excel.Workbooks;
                workbook = workbooks.Add();
                sheet = workbook.Worksheets.Item(1);
                sheet.Name = "Draft";
                sheet.Range("A1").Value2 = "Original example";
                formula = sheet.Range("B1");
                formula.Formula = "=1+1";
                sheet.Range("C1").Value2 = "Static text";
                merged = sheet.Range("D1:E1");
                merged.Merge();
                workbook.SaveAs(path, 51);
            }
            finally
            {
                Release((object)merged);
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

        private static string GetEvidenceId(string json)
        {
            Match match = Regex.Match(json, "\"evidenceId\"\\s*:\\s*\"([^\"]+)\"");
            if (!match.Success)
                throw new InvalidOperationException("Evidence ID was not found.");
            return match.Groups[1].Value;
        }

        private static string FindState(string root)
        {
            string[] states = Directory.GetFiles(root, "workflow-state.json", SearchOption.AllDirectories);
            if (states.Length == 0)
                throw new InvalidOperationException("Workflow state was not created.");
            return states[0];
        }

        private static string CreateApproval(string statePath, string root)
        {
            string json = File.ReadAllText(statePath);
            Match runIdMatch = Regex.Match(json, "\"runId\"\\s*:\\s*\"([^\"]+)\"");
            if (!runIdMatch.Success) throw new InvalidOperationException("Workflow run ID missing.");
            string runId = runIdMatch.Groups[1].Value;
            string templateHash = ExtractHash(json, "template");
            string mappingHash = ExtractHash(json, "mapping");
            string evidenceHash = ExtractHash(json, "evidence");
            string fieldValuesHash = ExtractHash(json, "fieldValues");
            string approval = Path.Combine(root, "approval-" + Guid.NewGuid().ToString("N") + ".json");
            File.WriteAllText(approval,
                "{\"schemaVersion\":2,\"approved\":true,\"runId\":\"" + runId + "\",\"scope\":\"PROPOSED_VALUES_ONLY\",\"templateSha256\":\"" + templateHash
                + "\",\"mappingSha256\":\"" + mappingHash + "\",\"evidenceSha256\":\"" + evidenceHash
                + "\",\"fieldValuesSha256\":\"" + fieldValuesHash + "\",\"approvalType\":\"LOCAL_APPROVAL_RECORD\"}",
                new UTF8Encoding(false));
            return approval;
        }

        private static string ExtractHash(string json, string key)
        {
            Match match = Regex.Match(json, "\"Key\":\"" + Regex.Escape(key) + "\",\"Value\":\"([^\"]+)\"");
            if (!match.Success)
                throw new InvalidOperationException("Workflow artifact hash missing: " + key);
            return match.Groups[1].Value;
        }

        private static string Snapshot(string root)
        {
            StringBuilder snapshot = new StringBuilder();
            foreach (string file in Directory.GetFiles(root, "*", SearchOption.AllDirectories))
                snapshot.Append(file.Substring(root.Length)).Append(':').Append(Sha(file)).Append('|');
            return snapshot.ToString();
        }

        private static void AssertNoDummySecret(string root)
        {
            foreach (string file in Directory.GetFiles(root, "*", SearchOption.AllDirectories))
            {
                if (Path.GetExtension(file).ToLowerInvariant() == ".json"
                    || Path.GetExtension(file).ToLowerInvariant() == ".md"
                    || Path.GetExtension(file).ToLowerInvariant() == ".txt")
                {
                    if (File.ReadAllText(file).Contains("DUMMY-SECRET-DO-NOT-EXPORT"))
                        throw new InvalidOperationException("Dummy secret was exported.");
                }
            }
        }

        private static ProcessResult Run(string engine, params string[] args)
        {
            ProcessStartInfo start = new ProcessStartInfo
            {
                FileName = Path.GetFullPath(engine),
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };
            foreach (string arg in args)
                start.Arguments += " " + Quote(arg);
            using (Process process = Process.Start(start))
            {
                string output = process.StandardOutput.ReadToEnd();
                string error = process.StandardError.ReadToEnd();
                process.WaitForExit();
                return new ProcessResult { ExitCode = process.ExitCode, Output = output + error };
            }
        }

        private static void Assert(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException(message);
        }

        private static string Sha(string path)
        {
            using (SHA256 sha = SHA256.Create())
            using (FileStream stream = File.OpenRead(path))
            {
                byte[] hash = sha.ComputeHash(stream);
                StringBuilder result = new StringBuilder();
                foreach (byte value in hash) result.Append(value.ToString("x2"));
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
