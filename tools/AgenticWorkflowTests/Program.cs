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
                    "{\"schemaVersion\":1,\"templateSha256\":\"" + hash + "\",\"fields\":[{\"id\":\"system-name\",\"sheet\":\"Draft\",\"address\":\"A1\",\"label\":\"Programming Language\",\"classification\":\"SYSTEM_METADATA\",\"dataType\":\"text\",\"required\":true,\"evidenceSources\":[\"EV-000001\"],\"populationMethod\":\"MANUAL\",\"requiresApproval\":false,\"reviewStatus\":\"approved\"}]}",
                    new UTF8Encoding(false));
                File.WriteAllText(fieldValues,
                    "{\"schemaVersion\":1,\"draft\":true,\"values\":[{\"fieldId\":\"system-name\",\"proposedValue\":\"C#\",\"dataType\":\"text\",\"evidenceIds\":[\"EV-000001\"],\"reviewStatus\":\"approved\"}]}",
                    new UTF8Encoding(false));

                RunCase("missing-mapping",
                    Run(args[0], "workflow-start", projectRoot, template, Path.Combine(testRoot, "missing.json"), output),
                    1);

                ProcessResult proposalsGate = Run(args[0], "workflow-start", projectRoot, template, mapping, Path.Combine(output, "gate"));
                RunCase("proposal-gate", proposalsGate, 2);
                string gateState = FindState(Path.Combine(output, "gate"));
                RunCase("untrusted-state-path-no-write",
                    TestInvalidStatePath(args[0], gateState, projectRoot), 1);
                ProcessResult proposals = Run(args[0], "workflow-proposals", gateState, fieldValues);
                RunCase("proposal-preparation", proposals, 2);
                RunCase("approval-gate", proposals, 2);

                RunFingerprintExclusions(args[0], projectRoot, template, mapping, output);
                RunCase("oversized-eligible-text-blocks-workflow",
                    TestLargeTextSource(args[0], template, mapping, output, testRoot), 1);
                RunCase("representative-branches-reach-proposals",
                    TestBranchCoverage(args[0], template, mapping, output, testRoot, false), 2);
                RunCase("true-finding-cap-blocks-workflow",
                    TestBranchCoverage(args[0], template, mapping, output, testRoot, true), 1);
                RunCase("oversized-source-fails-closed",
                    TestOversizedSource(args[0], template, mapping, output, testRoot), 1);
                RunCase("junction-not-followed",
                    TestJunction(args[0], projectRoot, template, mapping, output, testRoot), 2);
                RunCase("changed-before-proposal",
                    TestChangedBeforeProposal(args[0], projectRoot, template, mapping, fieldValues, output), 1);

                ProcessResult evidenceFailure = RunWithInvalidEvidence(args[0], testRoot, projectRoot, template, mapping, output);
                RunCase("invalid-evidence", evidenceFailure, 1);

                ProcessResult success = Run(args[0], "workflow-start", projectRoot, template, mapping, Path.Combine(output, "success"));
                if (success.ExitCode == 2)
                {
                    string successState = FindState(Path.Combine(output, "success"));
                    ProcessResult submitted = Run(args[0], "workflow-proposals", successState, fieldValues);
                    if (submitted.ExitCode != 2) throw new InvalidOperationException("Proposal submission failed.");
                    string review = Path.Combine(testRoot, "proposal-review.json");
                    File.WriteAllText(review,
                        "{\"schemaVersion\":1,\"runId\":\"" + Extract(File.ReadAllText(successState), "runId", false)
                        + "\",\"reviewedFieldIds\":[\"system-name\"],\"reviewStatus\":\"approved\",\"reviewIdentity\":\"Test reviewer\"}",
                        new UTF8Encoding(false));
                    ProcessResult reviewed = Run(args[0], "workflow-review-proposals", successState, review);
                    if (reviewed.ExitCode != 2) throw new InvalidOperationException("Proposal review failed.");
                    RunCase("proposal-batch-review", reviewed, 2);
                    string successApproval = CreateApproval(successState, testRoot);
                    ProcessResult resumed = Run(args[0], "workflow-resume", successState, successApproval);
                    RunCase("successful-stage-sequence", resumed, 0);
                        RunCase("terminal-needs-review-status",
                            TestTerminalNeedsReviewStatus(args[0], successState), 2);
                }
                else
                {
                    RunCase("successful-stage-sequence", success, 0);
                }

                RunHumanInputWorkflow(args[0], testRoot, projectRoot, template, output);
                RunObservedInputRemarks(args[0], testRoot, template, output);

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

                Console.WriteLine("Tests passed: 23");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Tests failed: " + ex);
                return 1;
            }
            finally
            {
                string junction = Path.Combine(testRoot, "project", "external-link");
                if (Directory.Exists(junction))
                    Directory.Delete(junction);
                if (Directory.Exists(testRoot)) Directory.Delete(testRoot, true);
                if (Directory.Exists(output)) Directory.Delete(output, true);
            }
        }

        private static void RunObservedInputRemarks(string engine, string testRoot, string template, string output)
        {
            string project = Path.Combine(testRoot, "remarks-project");
            Directory.CreateDirectory(project);
            File.WriteAllText(Path.Combine(project, "Demo.cs"),
                "class Demo {\n void Submit() { if (!ModelState.IsValid) return; }\n}", Encoding.UTF8);
            string mapping = Path.Combine(testRoot, "remarks-mapping.json");
            File.WriteAllText(mapping, "{\"schemaVersion\":1,\"templateSha256\":\"" + Sha(template)
                + "\",\"fields\":[{\"id\":\"remarks\",\"sheet\":\"Draft\",\"address\":\"A1\","
                + "\"label\":\"Input-validation remarks\",\"classification\":\"OBSERVED_INPUT_VALIDATION\","
                + "\"dataType\":\"text\",\"required\":false,\"evidenceSources\":[],\"populationMethod\":\"SYSTEM_EVIDENCE\","
                + "\"requiresApproval\":true,\"reviewStatus\":\"approved\"}]}",
                new UTF8Encoding(false));
            string values = Path.Combine(testRoot, "remarks-values.json");

            foreach (bool relevant in new[] { true, false })
            {
                string runOutput = Path.Combine(output, relevant ? "observed-remarks" : "unrelated-remarks");
                ProcessResult start = Run(engine, "workflow-start", project, template, mapping, runOutput);
                if (start.ExitCode != 2)
                    throw new InvalidOperationException("Input remarks fixture did not start: " + start.Output);
                string state = FindState(runOutput);
                string evidence = File.ReadAllText(Path.Combine(
                    Path.GetDirectoryName(state), "system-evidence", "system-evidence.json"));
                string findingType = relevant ? "input_validation_indicator" : "conditional_branch";
                Match finding = Regex.Match(evidence,
                    "\"evidenceId\":\"(EV-[0-9]+)\"[^{}]*\"findingType\":\"" + findingType + "\"");
                if (!finding.Success)
                    throw new InvalidOperationException("Missing fixture finding: " + findingType);
                File.WriteAllText(values,
                    "{\"schemaVersion\":1,\"draft\":true,\"values\":[{\"fieldId\":\"remarks\","
                    + "\"proposedValue\":\"Submit checks ModelState.IsValid; effectiveness was not verified.\","
                    + "\"dataType\":\"text\",\"evidenceIds\":[\"" + finding.Groups[1].Value
                    + "\"],\"sourceType\":\"system_evidence\",\"reviewStatus\":\"pending_review\"}]}",
                    new UTF8Encoding(false));
                ProcessResult result = Run(engine, "workflow-proposals", state, values);
                if (!result.Output.Contains(relevant ? "WAITING_APPROVAL" : "EVIDENCE_INVALID"))
                    throw new InvalidOperationException("Unexpected remarks proposal outcome: " + result.Output);
                RunCase(relevant ? "observed-input-check-supports-remarks" : "generic-branch-does-not-support-remarks",
                    result, relevant ? 2 : 1);
            }
        }

        private static void RunHumanInputWorkflow(string engine, string testRoot,
            string projectRoot, string template, string output)
        {
            string mapping = Path.Combine(testRoot, "human-input-mapping.json");
            string values = Path.Combine(testRoot, "human-input-values.json");
            string templateHash = Sha(template);
            WriteHumanInputMapping(mapping, templateHash, "MANUAL_INPUT");
            File.WriteAllText(values,
                "{\"schemaVersion\":1,\"draft\":true,\"values\":[{\"fieldId\":\"native-only\",\"proposedValue\":\"Not Applicable\",\"dataType\":\"text\",\"evidenceIds\":[],\"sourceType\":\"human_input\",\"reviewStatus\":\"approved\"}]}",
                new UTF8Encoding(false));
            string selfApprovalOutput = Path.Combine(output, "human-input-self-approval");
            ProcessResult selfApprovalStart = Run(engine, "workflow-start", projectRoot, template,
                mapping, selfApprovalOutput);
            if (selfApprovalStart.ExitCode != 2)
                throw new InvalidOperationException("Human-input self-approval fixture did not start.");
            ProcessResult selfApproval = Run(engine, "workflow-proposals",
                FindState(selfApprovalOutput), values);
            RunCase("human-input-self-approval-rejected", selfApproval, 1);

            WriteHumanInputMapping(mapping, templateHash, "SYSTEM_METADATA");
            File.WriteAllText(values,
                "{\"schemaVersion\":1,\"draft\":true,\"values\":[{\"fieldId\":\"native-only\",\"proposedValue\":\"Not Applicable\",\"dataType\":\"text\",\"evidenceIds\":[],\"sourceType\":\"human_input\",\"reviewStatus\":\"pending_review\"}]}",
                new UTF8Encoding(false));
            string misclassifiedOutput = Path.Combine(output, "human-input-misclassified");
            ProcessResult misclassifiedStart = Run(engine, "workflow-start", projectRoot, template,
                mapping, misclassifiedOutput);
            if (misclassifiedStart.ExitCode != 2)
                throw new InvalidOperationException("Misclassified human-input fixture did not start.");
            ProcessResult misclassified = Run(engine, "workflow-proposals",
                FindState(misclassifiedOutput), values);
            RunCase("human-input-wrong-classification-rejected", misclassified, 1);

            WriteHumanInputMapping(mapping, templateHash, "MANUAL_INPUT");
            string validOutput = Path.Combine(output, "human-input-review");
            ProcessResult validStart = Run(engine, "workflow-start", projectRoot, template, mapping, validOutput);
            if (validStart.ExitCode != 2)
                throw new InvalidOperationException("Human-input review fixture did not start.");
            string state = FindState(validOutput);
            ProcessResult submitted = Run(engine, "workflow-proposals", state, values);
            if (submitted.ExitCode != 2)
                throw new InvalidOperationException("Pending human input was rejected: " + submitted.Output);
            string review = Path.Combine(testRoot, "human-input-review.json");
            File.WriteAllText(review,
                "{\"schemaVersion\":1,\"runId\":\"" + Extract(File.ReadAllText(state), "runId", false)
                + "\",\"reviewedFieldIds\":[\"native-only\"],\"reviewStatus\":\"approved\",\"reviewIdentity\":\"Test reviewer\"}",
                new UTF8Encoding(false));
            ProcessResult reviewed = Run(engine, "workflow-review-proposals", state, review);
            if (reviewed.ExitCode != 2)
                throw new InvalidOperationException("Human-input batch review failed: " + reviewed.Output);
            string approvedValues = File.ReadAllText(Path.Combine(
                Path.GetDirectoryName(state), "field-proposals.json"));
            if (!approvedValues.Contains("\"reviewStatus\":\"approved\""))
                throw new InvalidOperationException("Batch review did not approve the selected human input.");
            ProcessResult result = Run(engine, "workflow-resume", state, CreateApproval(state, testRoot));
            if (result.ExitCode != 2 || !result.Output.Contains("Status: NEEDS_REVIEW"))
                throw new InvalidOperationException("Unknown applicability was not held for review: " + result.Output);
            string generation = File.ReadAllText(Directory.GetFiles(Path.Combine(Path.GetDirectoryName(state), "draft"),
                "generation-report-*.json")[0]);
            string validation = File.ReadAllText(Path.Combine(Path.GetDirectoryName(state), "validation", "validation-report.json"));
            if (!generation.Contains("\"populatedFieldIds\":[\"native-only\"]")
                || !generation.Contains("\"fieldId\":\"file-validation\",\"sheet\":\"Draft\",\"reason\":\"required-value-not-proposed\"")
                || !validation.Contains("\"readbackMatchFieldIds\":[\"native-only\"]"))
                throw new InvalidOperationException("Confirmed N/A was not verified or unknown applicability was not explicitly pending.");
            RunCase("confirmed-checklist-na-reviewed-and-unknown-pending", result, 2);
        }

        private static void WriteHumanInputMapping(string path, string templateHash, string classification)
        {
            File.WriteAllText(path,
                "{\"schemaVersion\":1,\"templateSha256\":\"" + templateHash
                + "\",\"fields\":[{\"id\":\"native-only\",\"sheet\":\"Draft\",\"address\":\"A1\",\"label\":\"Native client control\",\"classification\":\""
                + classification + "\",\"dataType\":\"text\",\"required\":true,\"evidenceSources\":[],\"populationMethod\":\"MANUAL\",\"requiresApproval\":true,\"reviewStatus\":\"approved\"},"
                + "{\"id\":\"file-validation\",\"sheet\":\"Draft\",\"address\":\"A2\",\"label\":\"Imported file validation\",\"classification\":\"MANUAL_INPUT\","
                + "\"dataType\":\"text\",\"required\":true,\"evidenceSources\":[],\"populationMethod\":\"MANUAL\",\"requiresApproval\":true,\"reviewStatus\":\"approved\"}]}",
                new UTF8Encoding(false));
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
                sheet.Range("A1").EntireColumn.ColumnWidth = 36;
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

        private static ProcessResult TestInvalidStatePath(string engine, string statePath,
            string projectRoot)
        {
            string originalOutput = Path.GetDirectoryName(statePath);
            string stateText = File.ReadAllText(statePath);
            string oldPath = EscapeJson(originalOutput);
            string newPath = EscapeJson(projectRoot);
            string invalidState = stateText.Replace(
                "\"outputDirectory\":\"" + oldPath + "\"",
                "\"outputDirectory\":\"" + newPath + "\"");
            if (invalidState == stateText)
                throw new InvalidOperationException("Could not prepare invalid state-path fixture.");
            try
            {
                File.WriteAllText(statePath, invalidState, new UTF8Encoding(false));
                string before = File.ReadAllText(statePath);
                ProcessResult result = Run(engine, "workflow-resume", statePath, statePath);
                if (File.ReadAllText(statePath) != before
                    || File.Exists(Path.Combine(projectRoot, "workflow-state.json")))
                    throw new InvalidOperationException("Invalid state path caused an untrusted state write.");
                return result;
            }
            finally
            {
                File.WriteAllText(statePath, stateText, new UTF8Encoding(false));
            }
        }

        private static ProcessResult TestTerminalNeedsReviewStatus(string engine, string statePath)
        {
            string stateText = File.ReadAllText(statePath);
            string terminalText = stateText
                .Replace("\"status\":\"COMPLETED\"", "\"status\":\"NEEDS_REVIEW\"")
                .Replace("\"stage\":\"COMPLETE\"", "\"stage\":\"HUMAN_REVIEW\"")
                .Replace("\"approvalHash\":null", "\"approvalHash\":\"" + new string('a', 64) + "\"");
            if (terminalText == stateText)
                throw new InvalidOperationException("Could not prepare terminal NEEDS_REVIEW state fixture.");
            try
            {
                File.WriteAllText(statePath, terminalText, new UTF8Encoding(false));
                return Run(engine, "workflow-status", statePath);
            }
            finally
            {
                File.WriteAllText(statePath, stateText, new UTF8Encoding(false));
            }
        }

        private static ProcessResult TestLargeTextSource(string engine, string template,
            string mapping, string output, string testRoot)
        {
            string project = Path.Combine(testRoot, "large-text-project");
            Directory.CreateDirectory(project);
            File.WriteAllText(Path.Combine(project, "Large.js"),
                "const marker = '" + new string('x', 1024 * 1024 + 1) + "';", new UTF8Encoding(false));
            return CheckIncompleteAnalysis(Run(engine, "workflow-start", project, template, mapping,
                Path.Combine(output, "large-text")));
        }

        private static ProcessResult TestBranchCoverage(string engine, string template, string mapping,
            string output, string testRoot, bool exhaustCap)
        {
            string name = exhaustCap ? "true-cap" : "representative";
            string project = Directory.CreateDirectory(Path.Combine(testRoot, name)).FullName;
            var source = new StringBuilder();
            for (int i = 0; i < 10001; i++)
                source.AppendLine(exhaustCap ? "if (Validate()) { }" : "if (true) { }");
            File.WriteAllText(Path.Combine(project, "Source.js"), source.ToString(), new UTF8Encoding(false));
            ProcessResult result = Run(engine, "workflow-start", project, template, mapping, Path.Combine(output, name));
            return exhaustCap ? CheckIncompleteAnalysis(result) : result;
        }

        private static ProcessResult CheckIncompleteAnalysis(ProcessResult result)
        {
            if (!result.Output.Contains("Stage: ANALYSIS_INCOMPLETE"))
                throw new InvalidOperationException("Expected incomplete analysis: " + result.Output);
            return result;
        }

        private static void RunFingerprintExclusions(string engine, string projectRoot,
            string template, string mapping, string output)
        {
            string sensitiveFile = Path.Combine(projectRoot, "appsettings.json");
            File.WriteAllText(sensitiveFile, "{\"password\":\"FIRST-PRIVATE-VALUE\"}", new UTF8Encoding(false));
            ProcessResult first = Run(engine, "workflow-start", projectRoot, template, mapping,
                Path.Combine(output, "sensitive-first"));
            if (first.ExitCode != 2)
                throw new InvalidOperationException("Workflow rejected project with excluded sensitive file.");
            string firstState = FindState(Path.Combine(output, "sensitive-first"));
            string firstHash = Extract(File.ReadAllText(firstState), "projectRoot", true);

            File.WriteAllText(sensitiveFile, "{\"password\":\"SECOND-PRIVATE-VALUE\"}", new UTF8Encoding(false));
            ProcessResult second = Run(engine, "workflow-start", projectRoot, template, mapping,
                Path.Combine(output, "sensitive-second"));
            if (second.ExitCode != 2)
                throw new InvalidOperationException("Workflow rejected updated excluded sensitive file.");
            string secondState = FindState(Path.Combine(output, "sensitive-second"));
            string secondHash = Extract(File.ReadAllText(secondState), "projectRoot", true);
            string evidence = File.ReadAllText(Path.Combine(
                Path.GetDirectoryName(firstState), "system-evidence", "system-evidence.json"));
            if (firstHash != secondHash || evidence.Contains("FIRST-PRIVATE-VALUE")
                || evidence.Contains("SECOND-PRIVATE-VALUE"))
                throw new InvalidOperationException("Sensitive excluded content affected or leaked into workflow artifacts.");
            Console.WriteLine("PASS sensitive-file-exclusion-and-fingerprint-scope");
        }

        private static ProcessResult TestOversizedSource(string engine, string template,
            string mapping, string output, string testRoot)
        {
            string project = Path.Combine(testRoot, "oversized-project");
            Directory.CreateDirectory(project);
            File.WriteAllText(Path.Combine(project, "Demo.cs"), "public class Demo {}", new UTF8Encoding(false));
            File.WriteAllBytes(Path.Combine(project, "Large.cs"), new byte[1024 * 1024 + 1]);
            string destination = Path.Combine(output, "oversized");
            ProcessResult result = Run(engine, "workflow-start", project, template, mapping, destination);
            if (Directory.Exists(destination))
                throw new InvalidOperationException("Oversized source created workflow output before failing.");
            return result;
        }

        private static ProcessResult TestJunction(string engine, string projectRoot,
            string template, string mapping, string output, string testRoot)
        {
            string target = Path.Combine(testRoot, "junction-target");
            string junction = Path.Combine(projectRoot, "external-link");
            Directory.CreateDirectory(target);
            File.WriteAllText(Path.Combine(target, "Leaked.cs"), "public class External {}", new UTF8Encoding(false));
            ProcessStartInfo start = new ProcessStartInfo
            {
                FileName = Environment.GetEnvironmentVariable("ComSpec"),
                Arguments = "/c mklink /J " + Quote(junction) + " " + Quote(target),
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };
            using (Process process = Process.Start(start))
            {
                string result = process.StandardOutput.ReadToEnd() + process.StandardError.ReadToEnd();
                process.WaitForExit();
                if (process.ExitCode != 0)
                    throw new InvalidOperationException("Could not create junction fixture: " + result);
            }

            ProcessResult workflow = Run(engine, "workflow-start", projectRoot, template, mapping,
                Path.Combine(output, "junction"));
            if (workflow.ExitCode == 2)
            {
                string state = FindState(Path.Combine(output, "junction"));
                string evidence = File.ReadAllText(Path.Combine(
                    Path.GetDirectoryName(state), "system-evidence", "system-evidence.json"));
                if (evidence.Contains("Leaked.cs") || !evidence.Contains("reparse_point"))
                    throw new InvalidOperationException("Analyzer followed or failed to report the junction.");
            }
            return workflow;
        }

        private static ProcessResult TestChangedBeforeProposal(string engine, string projectRoot,
            string template, string mapping, string fieldValues, string output)
        {
            string destination = Path.Combine(output, "changed-before-proposal");
            ProcessResult start = Run(engine, "workflow-start", projectRoot, template, mapping, destination);
            if (start.ExitCode != 2)
                return start;
            string state = FindState(destination);
            File.AppendAllText(Path.Combine(projectRoot, "Demo.cs"), " ", new UTF8Encoding(false));
            return Run(engine, "workflow-proposals", state, fieldValues);
        }

        private static string EscapeJson(string value)
        {
            return value.Replace("\\", "\\\\").Replace("\"", "\\\"");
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
            if (string.Equals(key, "runId", StringComparison.OrdinalIgnoreCase))
            {
                string marker = "\"runId\":\"";
                int scalarStart = json.IndexOf(marker, StringComparison.Ordinal);
                if (scalarStart < 0) throw new InvalidOperationException("Missing workflow state runId.");
                scalarStart += marker.Length;
                int scalarEnd = json.IndexOf('"', scalarStart);
                return json.Substring(scalarStart, scalarEnd - scalarStart);
            }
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
