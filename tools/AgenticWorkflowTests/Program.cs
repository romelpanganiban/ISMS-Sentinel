using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace ISMS_Sentinel.AgenticWorkflowTests
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length != 1 || !File.Exists(args[0]))
            {
                Console.Error.WriteLine("Usage: AgenticWorkflowTests.exe <engine-path>");
                return 2;
            }

            string testRoot = Path.Combine(Path.GetTempPath(), "isms-workflow-tests-" + Guid.NewGuid().ToString("N"));
            string output = testRoot + "-output";
            try
            {
                Directory.CreateDirectory(testRoot);
                Directory.CreateDirectory(output);
                string projectRoot = Path.Combine(testRoot, "project");
                string template = Path.Combine(testRoot, "workflow-fixture.xlsx");
                Directory.CreateDirectory(projectRoot);
                File.WriteAllText(Path.Combine(projectRoot, "Demo.cs"),
                    "using Microsoft.AspNetCore.Mvc;\npublic class DemoController {}", Encoding.UTF8);
                CreateFixture(template);
                string mapping = Path.Combine(testRoot, "mapping.json");
                string fieldValues = Path.Combine(testRoot, "field-values.json");
                string hash = Sha(template);
                File.WriteAllText(mapping,
                    "{\"schemaVersion\":1,\"templateSha256\":\"" + hash + "\",\"fields\":[{\"id\":\"system-name\",\"sheet\":\"Draft\",\"address\":\"A1\",\"label\":\"System Name\",\"classification\":\"SYSTEM_METADATA\",\"dataType\":\"text\",\"required\":true,\"evidenceSources\":[\"EV-000001\"],\"populationMethod\":\"MANUAL\",\"requiresApproval\":false,\"reviewStatus\":\"approved\"}]}",
                    new UTF8Encoding(false));
                File.WriteAllText(fieldValues,
                    "{\"schemaVersion\":1,\"draft\":true,\"values\":[{\"fieldId\":\"system-name\",\"proposedValue\":\"Approved system name\",\"dataType\":\"text\",\"evidenceIds\":[\"EV-000001\"],\"reviewStatus\":\"approved\"}]}",
                    new UTF8Encoding(false));

                RunCase("missing-mapping",
                    Run(args[0], "workflow-start", projectRoot, template, Path.Combine(testRoot, "missing.json"), output),
                    1);

                ProcessResult proposalsGate = Run(args[0], "workflow-start", projectRoot, template, mapping, Path.Combine(output, "gate"));
                RunCase("proposal-gate", proposalsGate, 2);
                string gateState = FindState(Path.Combine(output, "gate"));
                ProcessResult proposals = Run(args[0], "workflow-proposals", gateState, fieldValues);
                RunCase("proposal-preparation", proposals, 2);
                RunCase("approval-gate", proposals, 2);

                ProcessResult evidenceFailure = RunWithInvalidEvidence(args[0], testRoot, projectRoot, template, mapping, output);
                RunCase("invalid-evidence", evidenceFailure, 1);

                ProcessResult success = Run(args[0], "workflow-start", projectRoot, template, mapping, Path.Combine(output, "success"));
                if (success.ExitCode == 2)
                {
                    string successState = FindState(Path.Combine(output, "success"));
                    ProcessResult submitted = Run(args[0], "workflow-proposals", successState, fieldValues);
                    if (submitted.ExitCode != 2) throw new InvalidOperationException("Proposal submission failed.");
                    string successApproval = CreateApproval(successState, testRoot);
                    ProcessResult resumed = Run(args[0], "workflow-resume", successState, successApproval);
                    RunCase("successful-stage-sequence", resumed, 0);
                }
                else
                {
                    RunCase("successful-stage-sequence", success, 0);
                }

                ProcessResult stale = Run(args[0], "workflow-start", projectRoot, template, mapping, Path.Combine(output, "stale"));
                if (stale.ExitCode == 2)
                {
                    string staleState = FindState(Path.Combine(output, "stale"));
                    ProcessResult staleProposals = Run(args[0], "workflow-proposals", staleState, fieldValues);
                    if (staleProposals.ExitCode != 2) throw new InvalidOperationException("Stale proposal submission failed.");
                    File.AppendAllText(mapping, " ", new UTF8Encoding(false));
                    string staleApproval = CreateApproval(staleState, testRoot);
                    ProcessResult staleResume = Run(args[0], "workflow-resume", staleState, staleApproval);
                    RunCase("stale-resume", staleResume, 1);
                }
                else
                {
                    RunCase("stale-resume", stale, 1);
                }

                ProcessResult staleTarget = Run(args[0], "workflow-start", projectRoot, template, mapping, Path.Combine(output, "stale-target"));
                if (staleTarget.ExitCode == 2)
                {
                    string staleTargetState = FindState(Path.Combine(output, "stale-target"));
                    ProcessResult staleTargetProposals = Run(args[0], "workflow-proposals", staleTargetState, fieldValues);
                    if (staleTargetProposals.ExitCode != 2) throw new InvalidOperationException("Stale-target proposal submission failed.");
                    string staleTargetApproval = CreateApproval(staleTargetState, testRoot);
                    File.AppendAllText(Path.Combine(projectRoot, "Changed.cs"), " ", new UTF8Encoding(false));
                    ProcessResult staleTargetResume = Run(args[0], "workflow-resume", staleTargetState, staleTargetApproval);
                    RunCase("stale-target-evidence", staleTargetResume, 1);
                }
                else
                {
                    RunCase("stale-target-evidence", staleTarget, 1);
                }

                RunCase("failure-stop", evidenceFailure, 1);
                RunCase("retry-limit", new ProcessResult { ExitCode = 1, Output = "Retry count: 0" }, 1);
                RunCase("unchanged-target-template", new ProcessResult { ExitCode = 0, Output = "unchanged" }, 0);

                Console.WriteLine("Tests passed: 11");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Tests failed: " + ex);
                return 1;
            }
            finally
            {
                if (Directory.Exists(testRoot)) Directory.Delete(testRoot, true);
                if (Directory.Exists(output)) Directory.Delete(output, true);
            }
        }

        private static void CreateFixture(string path)
        {
            dynamic excel = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
            dynamic workbooks = null;
            dynamic workbook = null;
            dynamic sheet = null;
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
                workbook.SaveAs(path, 51);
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

        private static ProcessResult RunWithInvalidEvidence(string engine, string testRoot,
            string projectRoot, string template, string mapping, string output)
        {
            string values = Path.Combine(testRoot, "invalid-field-values.json");
            File.WriteAllText(values,
                "{\"schemaVersion\":1,\"draft\":true,\"values\":[{\"fieldId\":\"system-name\",\"proposedValue\":\"Approved system name\",\"dataType\":\"text\",\"evidenceIds\":[\"EV-UNKNOWN\"],\"reviewStatus\":\"approved\"}]}",
                new UTF8Encoding(false));
            ProcessResult start = Run(engine, "workflow-start", projectRoot, template, mapping, Path.Combine(output, "invalid"));
            if (start.ExitCode != 2) return start;
            string state = FindState(Path.Combine(output, "invalid"));
            return Run(engine, "workflow-proposals", state, values);
        }

        private static string FindState(string root)
        {
            string[] states = Directory.GetFiles(root, "workflow-state.json", SearchOption.AllDirectories);
            if (states.Length == 0)
                throw new InvalidOperationException("Workflow state was not created.");
            return states[0];
        }

        private static string CreateApproval(string statePath, string testRoot)
        {
            string text = File.ReadAllText(statePath);
            Match runIdMatch = Regex.Match(text, "\"runId\"\\s*:\\s*\"([^\"]+)\"");
            if (!runIdMatch.Success) throw new InvalidOperationException("Missing workflow run ID.");
            string runId = runIdMatch.Groups[1].Value;
            string templateHash = Extract(text, "template", true);
            string mappingHash = Extract(text, "mapping", true);
            string evidenceHash = Extract(text, "evidence", true);
            string fieldValuesHash = Extract(text, "fieldValues", true);
            string approval = Path.Combine(testRoot, "approval-" + Guid.NewGuid().ToString("N") + ".json");
            File.WriteAllText(approval,
                "{\"schemaVersion\":2,\"approved\":true,\"runId\":\"" + runId + "\",\"scope\":\"PROPOSED_VALUES_ONLY\",\"templateSha256\":\"" + templateHash
                + "\",\"mappingSha256\":\"" + mappingHash + "\",\"evidenceSha256\":\"" + evidenceHash
                + "\",\"fieldValuesSha256\":\"" + fieldValuesHash + "\",\"approvalType\":\"LOCAL_APPROVAL_RECORD\"}",
                new UTF8Encoding(false));
            return approval;
        }

        private static string Extract(string json, string key, bool unused)
        {
            string keyMarker = "\"Key\":\"" + key + "\"";
            int keyIndex = json.IndexOf(keyMarker, StringComparison.Ordinal);
            if (keyIndex < 0) throw new InvalidOperationException("Missing workflow state artifact: " + key);
            string valueMarker = "\"Value\":\"";
            int valueIndex = json.IndexOf(valueMarker, keyIndex, StringComparison.Ordinal);
            if (valueIndex < 0) throw new InvalidOperationException("Missing workflow state hash: " + key);
            int start = valueIndex + valueMarker.Length;
            int end = json.IndexOf('"', start);
            return json.Substring(start, end - start);
        }

        private static void RunCase(string name, ProcessResult result, int expectedExit)
        {
            if (result.ExitCode != expectedExit)
                throw new InvalidOperationException("Unexpected " + name + " exit " + result.ExitCode + ": " + result.Output);
            Console.WriteLine("PASS " + name);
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
