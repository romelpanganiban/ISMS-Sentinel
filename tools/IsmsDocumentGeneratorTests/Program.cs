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
using System.Text.RegularExpressions;

namespace ISMS_Sentinel.IsmsDocumentGeneratorTests
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length < 1 || args.Length > 2 || !File.Exists(args[0])
                || (args.Length == 2 && args[1] != "--diagram"))
            {
                Console.Error.WriteLine("Usage: IsmsDocumentGeneratorTests.exe <engine-path> [--diagram]");
                return 2;
            }

            string testRoot = Path.Combine(Path.GetTempPath(), "isms-generator-tests-" + Guid.NewGuid().ToString("N"));
            string template = Path.Combine(testRoot, "fixture.xlsx");
            try
            {
                Directory.CreateDirectory(testRoot);
                CreateFixture(template);
                string originalHash = ComputeSha256(template);
                if (args.Length == 2)
                {
                    RunDiagramCases(args[0], template, testRoot, originalHash);
                    return 0;
                }

                RunSuccess(args[0], template, testRoot, originalHash);
                RunUnapprovedDirect(args[0], template, testRoot);
                RunRejected(args[0], template, testRoot, "unknown-evidence", "EV-UNKNOWN");
                RunRejected(args[0], template, testRoot, "wrong-hash", null);
                RunRejected(args[0], template, testRoot, "formula-injection", null);
                RunRejected(args[0], template, testRoot, "protected-cell", null);
                RunRejected(args[0], template, testRoot, "missing-required", null);
                RunLayoutCase(args[0], template, testRoot, "autosize", 1);
                RunLayoutCase(args[0], template, testRoot, "clipped-cell", 1);
                RunLayoutCase(args[0], template, testRoot, "clipped-height", 1);
                RunLayoutCase(args[0], template, testRoot, "merged-clip", 2);
                RunLayoutCase(args[0], template, testRoot, "whitespace", 0);

                if (!string.Equals(ComputeSha256(template), originalHash, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("The original workbook hash changed.");

                Console.WriteLine("PASS approved cell, text-box, flowchart-node replacements and drawing preservation");
                Console.WriteLine("PASS direct approval gate, evidence, formula/protected/review/hash rejection");
                Console.WriteLine("PASS missing-required pending status, preservation and original unchanged");
                Console.WriteLine("Tests passed: 16");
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

            private static void RunDiagramCases(string engine, string template, string root, string templateHash)
            {
                string project = Path.Combine(root, "project");
                string output = Path.Combine(root + "-output", "diagram");
                Directory.CreateDirectory(project);
                File.WriteAllText(Path.Combine(project, "Demo.cs"), "public class Demo {\n if (true) { }\n}");
                string mapping = Path.Combine(root, "diagram-mapping.json");
                const string region = "B8:L34";
                string mappingJson = "{\"schemaVersion\":1,\"templateSha256\":\"" + templateHash
                    + "\",\"fields\":[{\"id\":\"diagram\",\"sheet\":\"Draft\",\"address\":\"" + region
                    + "\",\"targetType\":\"diagram\",\"label\":\"Process diagram\",\"classification\":\"SYSTEM_PROCESS\","
                    + "\"dataType\":\"text\",\"required\":true,\"evidenceSources\":[\"EV-000002\"],"
                    + "\"populationMethod\":\"DIAGRAM_INSERT\",\"requiresApproval\":true,\"reviewStatus\":\"approved\"}]}";
                File.WriteAllText(mapping, mappingJson);
                foreach (string invalidTarget in new[] { "B2:L34", "B8:D10" })
                {
                    string invalid = Path.Combine(root, invalidTarget.Replace(':', '-') + ".json");
                    File.WriteAllText(invalid, mappingJson.Replace(region, invalidTarget));
                    ProcessResult blocked = RunWorkflow(engine, "validate-map", template, invalid);
                    string reason = invalidTarget == "B2:L34" ? "overlaps an existing object" : "too small";
                    if (blocked.ExitCode != 1 || !blocked.Output.Contains(reason))
                        throw new InvalidOperationException("Unsafe target was not rejected: " + blocked.Output);
                }
                string replacement = Path.Combine(root, "replacement.json");
                File.WriteAllText(replacement, mappingJson.Replace("\"targetType\":\"diagram\"",
                    "\"targetType\":\"diagram\",\"shapeName\":\"Flow Node\""));
                if (RunWorkflow(engine, "validate-map", template, replacement).ExitCode != 1)
                    throw new InvalidOperationException("Replacement request was accepted.");
                Console.WriteLine("PASS undersized, occupied and replacement targets rejected");

                const string citation = "\"evidenceIds\":[\"EV-000002\"]";
                string graph = "{\"nodes\":["
                    + "{\"id\":\"start\",\"kind\":\"start\",\"label\":\"Start\",\"row\":0,\"column\":1," + citation + "},"
                    + "{\"id\":\"check\",\"kind\":\"decision\",\"label\":\"Request valid?\",\"row\":1,\"column\":1," + citation + "},"
                    + "{\"id\":\"reject\",\"kind\":\"end\",\"label\":\"Reject\",\"row\":2,\"column\":0," + citation + "},"
                    + "{\"id\":\"accept\",\"kind\":\"end\",\"label\":\"Accept\",\"row\":2,\"column\":2," + citation + "}],\"edges\":["
                    + "{\"from\":\"start\",\"to\":\"check\",\"label\":\"\"," + citation + "},"
                    + "{\"from\":\"check\",\"to\":\"reject\",\"label\":\"No\"," + citation + "},"
                    + "{\"from\":\"check\",\"to\":\"accept\",\"label\":\"Yes\"," + citation + "}]}";
                Func<string, string> proposal = content => "{\"schemaVersion\":1,\"draft\":true,\"values\":["
                    + "{\"fieldId\":\"diagram\",\"proposedValue\":\"" + content.Replace("\"", "\\\"") + "\","
                    + "\"dataType\":\"text\",\"reviewStatus\":\"pending_review\"," + citation + "}]}";
                string values = Path.Combine(root, "diagram-values.json");
                string invalidOutput = Path.Combine(root + "-output", "invalid-graph");
                RequireExit(2, RunWorkflow(engine, "workflow-start", project, template, mapping, invalidOutput));
                File.WriteAllText(values, proposal(graph.Replace("\"to\":\"accept\"", "\"to\":\"missing\"")));
                RequireExit(1, RunWorkflow(engine, "workflow-proposals", FindWorkflowState(invalidOutput), values));
                Console.WriteLine("PASS graph with missing endpoint rejected before approval");

                RequireExit(2, RunWorkflow(engine, "workflow-start", project, template, mapping, output));
                string state = FindWorkflowState(output);
                File.WriteAllText(values, proposal(graph));
                RequireExit(2, RunWorkflow(engine, "workflow-proposals", state, values));
                string runId = Path.GetFileName(Path.GetDirectoryName(state)).Substring("workflow-".Length);
                string review = Path.Combine(root, "review.json");
                File.WriteAllText(review, "{\"schemaVersion\":1,\"runId\":\"" + runId
                    + "\",\"reviewStatus\":\"approved\",\"reviewedFieldIds\":[\"diagram\"]}");
                RequireExit(2, RunWorkflow(engine, "workflow-review-proposals", state, review));
                string run = Path.GetDirectoryName(state);
                string evidence = Path.Combine(run, "system-evidence", "system-evidence.json");
                string reviewedValues = Path.Combine(run, "field-proposals.json");
                string approval = CreateWorkflowApproval(state, root);
                string reviewedGraph = File.ReadAllText(reviewedValues);
                string staleOutput = Path.Combine(root + "-output", "stale");
                string staleFiles = Path.Combine(root, "stale");
                Directory.CreateDirectory(staleFiles);
                RequireExit(2, RunWorkflow(engine, "workflow-start", project, template, mapping, staleOutput));
                string staleState = FindWorkflowState(staleOutput);
                RequireExit(2, RunWorkflow(engine, "workflow-proposals", staleState, values));
                string staleApproval = CreateWorkflowApproval(staleState, staleFiles);
                File.AppendAllText(Path.Combine(Path.GetDirectoryName(staleState), "field-proposals.json"), " ");
                ProcessResult staleResult = RunWorkflow(engine, "workflow-resume", staleState, staleApproval);
                RequireExit(1, staleResult);
                if (!File.ReadAllText(staleState).Contains("STALE_RESUME")
                    || Directory.GetFiles(staleOutput, "*.xlsx", SearchOption.AllDirectories).Length != 0)
                    throw new InvalidOperationException("Stale diagram approval did not fail before generation.");
                RequireExit(0, RunWorkflow(engine, "workflow-resume", state, approval));
                string draftDirectory = Path.Combine(run, "draft");
                string draft = Directory.GetFiles(draftDirectory, "*.xlsx")[0];
                string generationReport = Directory.GetFiles(draftDirectory, "generation-report-*.json")[0];
                string validation = File.ReadAllText(Path.Combine(run, "validation", "validation-report.json"));
                if (!validation.Contains("\"readbackMatchFieldIds\":[\"diagram\"]")
                    || !validation.Contains("\"errorIssueCount\":0") || ComputeSha256(template) != templateHash)
                    throw new InvalidOperationException("Saved diagram, existing workbook objects or master fidelity was not verified.");
                Console.WriteLine("PASS approved inserted diagram readback, unrelated drawing preservation and unchanged template");

                string changedValues = Path.Combine(root, "changed-values.json");
                File.WriteAllText(changedValues, reviewedGraph.Replace("Request valid?", "Request changed?"));
                string changedMapping = Path.Combine(root, "changed-mapping.json");
                File.WriteAllText(changedMapping, mappingJson.Replace(region, "B9:L35"));
                string missingPicture = Path.Combine(root, "missing.xlsx");
                File.Copy(draft, missingPicture);
                EditWorkbook(missingPicture, book => book.Worksheets.Item("Draft").Shapes.Item("ISMS Approved Process Diagram").Delete());
                string croppedPicture = Path.Combine(root, "cropped.xlsx");
                File.Copy(draft, croppedPicture);
                EditWorkbook(croppedPicture, book =>
                    book.Worksheets.Item("Draft").Shapes.Item("ISMS Approved Process Diagram").PictureFormat.CropLeft = 24);
                foreach (var test in new[] { Tuple.Create(mapping, changedValues, draft),
                    Tuple.Create(changedMapping, reviewedValues, draft), Tuple.Create(mapping, reviewedValues, missingPicture),
                    Tuple.Create(mapping, reviewedValues, croppedPicture) })
                {
                    string validationDir = Path.Combine(root, Guid.NewGuid().ToString("N"));
                    RequireExit(1, RunWorkflow(engine, "validate-isms", template, test.Item1, evidence, test.Item2,
                        test.Item3, generationReport, validationDir));
                    if (!File.ReadAllText(Path.Combine(validationDir, "validation-report.json")).Contains("\"category\":\"diagram-readback\""))
                        throw new InvalidOperationException("Independent validator did not report the diagram mismatch.");
                }
                Console.WriteLine("PASS changed approval inputs and changed graph, moved target, missing or cropped artwork rejected");

                RunRejectedDiagramCase(engine, template, root, project, mappingJson, proposal(graph),
                    "insertion", "diagram-insertion-failed: Diagram target contains existing cell content.");
                RunRejectedDiagramCase(engine, template, root, project, mappingJson, proposal(graph),
                    "verification", "diagram-verification-failed: Inserted diagram did not match approved graph or placement.");
                RunRejectedDiagramCase(engine, template, root, project, mappingJson, proposal(graph),
                    "other-field-fit", "Proposal not published because disposable-copy preflight rejected the draft.");
            }

        private static void RunRejectedDiagramCase(string engine, string original, string root, string project,
            string mappingJson, string proposalJson, string mode, string expectedDiagramReason)
        {
            string fixture = Directory.CreateDirectory(Path.Combine(root, "rollback-" + mode)).FullName;
            string template = Path.Combine(fixture, "fixture.xlsx");
            File.Copy(original, template);
            if (mode == "verification")
            {
                string image = Path.Combine(fixture, "fixture.png");
                File.WriteAllBytes(image, Convert.FromBase64String(
                    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0uUAAAAASUVORK5CYII="));
                EditWorkbook(template, book =>
                {
                    // This picture is outside the insertion worksheet, but saved-picture identity must be unique.
                    dynamic sheet = book.Worksheets.Add();
                    dynamic picture = null;
                    try
                    {
                        picture = sheet.Shapes.AddPicture(image, 0, -1, 0, 0, 8, 8);
                        picture.Name = "ISMS Approved Process Diagram";
                    }
                    finally { Release((object)picture); Release((object)sheet); }
                });
            }
            if (mode == "other-field-fit")
                EditWorkbook(template, book => book.Worksheets.Item("Draft").Range("A1").RowHeight = 3);

            string templateHash = ComputeSha256(template);
            string mapping = Path.Combine(fixture, "mapping.json");
            string values = Path.Combine(fixture, "values.json");
            string output = Path.Combine(root + "-output", "rollback-" + mode);
            string otherField = "{\"id\":\"other\",\"sheet\":\"Draft\",\"address\":\""
                + (mode == "insertion" ? "H20" : "A1")
                + "\",\"label\":\"Programming Language\",\"classification\":\"SYSTEM_METADATA\",\"dataType\":\"text\","
                + "\"required\":true,\"evidenceSources\":[\"EV-000001\"],\"populationMethod\":\"MANUAL\","
                + "\"requiresApproval\":false,\"reviewStatus\":\"approved\"}";
            int diagramStart = mappingJson.IndexOf("[{\"id\":\"diagram\"", StringComparison.Ordinal) + 1;
            mappingJson = mode == "insertion"
                ? mappingJson.Insert(diagramStart, otherField + ",")
                : mappingJson.Insert(mappingJson.Length - 2, "," + otherField);
            File.WriteAllText(mapping, mappingJson.Substring(0, mappingJson.Length - 2)
                .Replace(ComputeSha256(original), templateHash)
                + ",{\"id\":\"unknown\",\"sheet\":\"Draft\",\"address\":\"C2\",\"label\":\"Question\","
                + "\"classification\":\"MANUAL_INPUT\",\"dataType\":\"text\",\"requiresApproval\":true,"
                + "\"required\":null,\"evidenceSources\":[],\"populationMethod\":\"MANUAL\",\"reviewStatus\":\"approved\"}"
                + ",{\"id\":\"preserve\",\"sheet\":\"Protected\",\"address\":\"A1\",\"label\":\"Read only\","
                + "\"classification\":\"STATIC_CONTENT\",\"dataType\":\"text\",\"populationMethod\":\"NONE\","
                + "\"required\":false,\"evidenceSources\":[],\"requiresApproval\":false,\"reviewStatus\":\"approved\"}]}");
            File.WriteAllText(values, proposalJson.Substring(0, proposalJson.Length - 2)
                + ",{\"fieldId\":\"other\",\"proposedValue\":\"C#\",\"dataType\":\"text\","
                + "\"evidenceIds\":[\"EV-000001\"],\"reviewStatus\":\"approved\"}]}");

            RequireExit(2, RunWorkflow(engine, "workflow-start", project, template, mapping, output));
            string state = FindWorkflowState(output);
            RequireExit(2, RunWorkflow(engine, "workflow-proposals", state, values));
            string runId = Path.GetFileName(Path.GetDirectoryName(state)).Substring("workflow-".Length);
            string review = Path.Combine(fixture, "review.json");
            File.WriteAllText(review, "{\"schemaVersion\":1,\"runId\":\"" + runId
                + "\",\"reviewStatus\":\"approved\",\"reviewedFieldIds\":[\"diagram\",\"other\"]}");
            RequireExit(2, RunWorkflow(engine, "workflow-review-proposals", state, review));
            RequireExit(1, RunWorkflow(engine, "workflow-resume", state, CreateWorkflowApproval(state, fixture)));

            string[] reports = Directory.GetFiles(output, "generation-report-*.json", SearchOption.AllDirectories);
            if (reports.Length != 1 || Directory.GetFiles(output, "*.xlsx", SearchOption.AllDirectories).Length != 0
                || ComputeSha256(template) != templateHash)
                throw new InvalidOperationException("Rejected generation did not preserve the template or published a workbook: " + mode);
            RejectedReport report;
            using (var stream = File.OpenRead(reports[0]))
                report = (RejectedReport)new DataContractJsonSerializer(typeof(RejectedReport)).ReadObject(stream);
            if (report.preflightStatus != "REJECTED_NO_DRAFT" || report.populatedFieldIds.Count != 0
                || report.evidenceReferences.Count != 0 || !report.skippedFieldIds.SequenceEqual(new[] { "preserve" })
                || !report.pendingFieldIds.SequenceEqual(new[] { "diagram", "other", "unknown" }))
                throw new InvalidOperationException("Wrong rejected outcomes: " + mode);
            var reasons = report.pendingFieldReasons.ToDictionary(reason => reason.fieldId);
            string otherReason = mode == "other-field-fit" ? "content-fit-failed:"
                : "Proposal not published because disposable-copy preflight rejected the draft.";
            if (reasons.Count != 3 || reasons.Values.Any(reason => reason.sheet != "Draft")
                || reasons["diagram"].reason != expectedDiagramReason
                || !reasons["other"].reason.StartsWith(otherReason, StringComparison.Ordinal)
                || reasons["unknown"].reason != "no-approved-proposal")
                throw new InvalidOperationException("Wrong rejected reasons: " + mode + ": " + File.ReadAllText(reports[0]));
            var coverage = report.sheetCoverage.ToDictionary(sheet => sheet.sheet);
            if (coverage.Count != 2 || coverage["Draft"].mappedFieldCount != 3 || coverage["Draft"].pendingFieldCount != 3
                || coverage["Protected"].mappedFieldCount != 1 || coverage["Protected"].skippedFieldCount != 1
                || coverage.Values.Any(sheet => sheet.populatedFieldCount != 0 || sheet.invalidFieldCount != 0
                    || sheet.pendingFieldCount + sheet.skippedFieldCount != sheet.mappedFieldCount))
                throw new InvalidOperationException("Rejected worksheet coverage does not reconcile: " + mode);
            Console.WriteLine("PASS diagram-preflight-rollback-" + mode);
        }

        [DataContract]
        private sealed class RejectedReport
        {
            [DataMember] public string preflightStatus { get; set; }
            [DataMember] public List<string> populatedFieldIds { get; set; }
            [DataMember] public List<string> skippedFieldIds { get; set; }
            [DataMember] public List<string> pendingFieldIds { get; set; }
            [DataMember] public List<string> evidenceReferences { get; set; }
            [DataMember] public List<PendingReason> pendingFieldReasons { get; set; }
            [DataMember] public List<SheetCoverage> sheetCoverage { get; set; }
        }

        [DataContract]
        private sealed class PendingReason
        {
            [DataMember] public string fieldId { get; set; }
            [DataMember] public string sheet { get; set; }
            [DataMember] public string reason { get; set; }
        }

        [DataContract]
        private sealed class SheetCoverage
        {
            [DataMember] public string sheet { get; set; }
            [DataMember] public int mappedFieldCount { get; set; }
            [DataMember] public int populatedFieldCount { get; set; }
            [DataMember] public int skippedFieldCount { get; set; }
            [DataMember] public int invalidFieldCount { get; set; }
            [DataMember] public int pendingFieldCount { get; set; }
        }

            private static void RequireExit(int expected, ProcessResult result)
            {
                if (result.ExitCode != expected)
                    throw new InvalidOperationException("Expected exit " + expected + ", got " + result.ExitCode + ": " + result.Output);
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
            dynamic titleAnchor = null;
            dynamic titleBox = null;
            dynamic nodeAnchor = null;
            dynamic processNode = null;
            dynamic untouchedAnchor = null;
            dynamic untouchedBox = null;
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
                titleAnchor = sheet.Range("A3");
                titleBox = sheet.Shapes.AddTextbox(1, titleAnchor.Left, titleAnchor.Top, 140, 28);
                titleBox.Name = "Title Box";
                titleBox.TextFrame.Characters().Text = "Previous title";
                titleBox.TextFrame.Characters().Font.Bold = true;
                titleBox.TextFrame.Characters().Font.Size = 14;
                titleBox.Fill.ForeColor.RGB = 16777215;
                nodeAnchor = sheet.Range("B3");
                processNode = sheet.Shapes.AddShape(61, nodeAnchor.Left, nodeAnchor.Top, 240, 40);
                processNode.Name = "Flow Node";
                processNode.TextFrame.Characters().Text = "Previous process";
                untouchedAnchor = sheet.Range("A5");
                untouchedBox = sheet.Shapes.AddTextbox(1, untouchedAnchor.Left, untouchedAnchor.Top, 140, 28);
                untouchedBox.Name = "Untouched Box";
                untouchedBox.TextFrame.Characters().Text = "Keep this drawing";
                workbook.SaveAs(path, 51);
            }
            finally
            {
                Release((object)untouchedBox);
                Release((object)untouchedAnchor);
                Release((object)processNode);
                Release((object)nodeAnchor);
                Release((object)titleBox);
                Release((object)titleAnchor);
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
            string mapping = Path.Combine(caseRoot, "mapping.json");
            string evidence = Path.Combine(caseRoot, "evidence.json");
            string values = Path.Combine(caseRoot, "field-values.json");
            string state = Path.Combine(caseRoot, "workflow-state.json");
            string approval = Path.Combine(caseRoot, "approval.json");
            File.WriteAllText(mapping, "{}", new UTF8Encoding(false));
            File.WriteAllText(evidence, "{}", new UTF8Encoding(false));
            File.WriteAllText(values, "{}", new UTF8Encoding(false));
            File.WriteAllText(approval, "{}", new UTF8Encoding(false));
            ProcessStartInfo start = new ProcessStartInfo
            {
                FileName = Path.GetFullPath(enginePath),
                Arguments = "generate-isms " + Quote(template) + " " + Quote(mapping) + " "
                    + Quote(evidence) + " " + Quote(values) + " " + Quote(state) + " "
                    + Quote(approval) + " " + Quote(output),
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
                "public class Demo {\n if (true) { }\n}", new UTF8Encoding(false));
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
            VerifyGeneratedDrawings(drafts[0]);
            string fitReport = File.ReadAllText(Directory.GetFiles(output,
                "generation-report-*.json", SearchOption.AllDirectories)[0]);
            if (!fitReport.Contains("\"preflightStatus\":\"SCREEN_LAYOUT_VERIFIED\"")
                || !fitReport.Contains("\"printFit\":\"UNVERIFIED\""))
                throw new InvalidOperationException("Reopened synthetic shape fit or unverified print status was not reported.");

            string approvedState = File.ReadAllText(state)
                .Replace("\"status\":\"COMPLETED\"", "\"status\":\"APPROVED\"")
                .Replace("\"stage\":\"COMPLETE\"", "\"stage\":\"APPROVED\"");
            File.WriteAllText(state, approvedState, new UTF8Encoding(false));
            string scopedOutput = Path.Combine(Path.GetDirectoryName(state), "direct-generation");
            string generatedEvidence = Path.Combine(Path.GetDirectoryName(state), "system-evidence", "system-evidence.json");
            string submittedValues = Path.Combine(Path.GetDirectoryName(state), "field-proposals.json");
            ProcessResult scopedGeneration = RunWorkflow(enginePath, "generate-isms", template, mapping,
                generatedEvidence, submittedValues, state, approval, scopedOutput);
            if (scopedGeneration.ExitCode != 0
                || Directory.GetFiles(scopedOutput, "*-ISMS-DRAFT-*.xlsx").Length != 1)
                throw new InvalidOperationException("Valid approved direct generation failed: " + scopedGeneration.Output);

            ProcessResult outOfScope = RunWorkflow(enginePath, "generate-isms", template, mapping, generatedEvidence,
                submittedValues, state, approval, Path.GetDirectoryName(state));
            if (outOfScope.ExitCode == 0)
                throw new InvalidOperationException("Direct generation outside the approved run output passed.");

            string stateBeforeStaleApproval = File.ReadAllText(state);
            File.AppendAllText(approval, " ", new UTF8Encoding(false));
            ProcessResult staleApproval = RunWorkflow(enginePath, "generate-isms", template, mapping, generatedEvidence,
                submittedValues, state, approval, scopedOutput);
            if (staleApproval.ExitCode == 0 || File.ReadAllText(state) != stateBeforeStaleApproval)
                throw new InvalidOperationException("Stale direct approval was accepted or modified workflow state.");
        }

        private static void RunLayoutCase(string enginePath, string original, string testRoot, string mode, int expected)
        {
            string root = Path.Combine(testRoot, "layout-" + mode);
            Directory.CreateDirectory(root);
            string template = Path.Combine(root, "fixture.xlsx");
            File.Copy(original, template);
            string longText = "Synthetic content-fit regression with deliberately long complete text. "
                + "This sentence must remain present without truncation, font shrinking or layout changes. "
                + "Additional complete words reproduce a clipped wrapped field in the original-height merged area. "
                + "All approved synthetic content must survive or be explicitly held for review.";
            EditWorkbook(template, workbook =>
            {
                dynamic sheet = workbook.Worksheets.Item("Draft");
                try
                {
                    if (mode == "autosize")
                        foreach (string name in new[] { "Title Box", "Untouched Box" })
                        {
                            dynamic shape = sheet.Shapes.Item(name);
                            try
                            {
                                shape.TextFrame.Characters().Text = "";
                                shape.TextFrame.Characters().Font.Name = "Calibri";
                                shape.TextFrame.Characters().Font.Size = 11;
                                shape.TextFrame.AutoSize = true;
                                shape.TextFrame2.WordWrap = 0;
                                shape.Width = 14.545747756958008;
                                shape.Height = 20.83149528503418;
                            }
                            finally { Release((object)shape); }
                        }
                    if (mode == "clipped-cell") sheet.Range("A1").WrapText = false;
                    if (mode == "clipped-height") sheet.Range("A1").RowHeight = 3;
                    if (mode == "merged-clip")
                    {
                        sheet.Range("G23:H23").Merge();
                        sheet.Range("G23:H23").ColumnWidth = 18.25;
                        sheet.Range("G23").RowHeight = 42.75;
                        sheet.Range("G23").Font.Name = "Calibri";
                        sheet.Range("G23").Font.Size = 10;
                        sheet.Range("G23").WrapText = true;
                    }
                    if (mode == "whitespace")
                    {
                        dynamic trailing = workbook.Worksheets.Add();
                        try
                        {
                            trailing.Name = "Draft ";
                            trailing.Range("A1").EntireColumn.ColumnWidth = 36;
                            trailing.Range("A1").Value2 = "Independent original";
                            if ((string)trailing.Name != "Draft ")
                                throw new InvalidOperationException("Trailing worksheet identity was not preserved.");
                        }
                        finally { Release((object)trailing); }
                    }
                }
                finally { Release((object)sheet); }
            });
            string before = ComputeSha256(template);
            string mapping = Path.Combine(root, "mapping.json");
            string evidence = Path.Combine(root, "evidence.json");
            string values = Path.Combine(root, "values.json");
            WriteSuccessInputs(template, mapping, evidence, values);
            string mapJson = File.ReadAllText(mapping);
            string valueJson = File.ReadAllText(values);
            if (mode == "autosize")
            {
                mapJson = mapJson.Replace("\"targetType\":\"flowchartNode\",\"shapeName\":\"Flow Node\",\"shapeType\":1,\"autoShapeType\":61,\"anchorAddress\":\"B3\"",
                    "\"targetType\":\"textBox\",\"shapeName\":\"Untouched Box\",\"shapeType\":17,\"anchorAddress\":\"A5\"");
                valueJson = valueJson.Replace("\"proposedValue\":\"C#\"", "\"proposedValue\":\"DemoStore\"")
                    .Replace("Human-confirmed process step", "dbo.FixtureRow");
            }
            if (mode == "clipped-cell" || mode == "merged-clip")
            {
                valueJson = valueJson.Replace("\"fieldId\":\"program-language\",\"proposedValue\":\"C#\"",
                    "\"fieldId\":\"program-language\",\"proposedValue\":\"" + longText + "\"");
                if (mode == "merged-clip") mapJson = mapJson.Replace("\"address\":\"A1\"", "\"address\":\"G23\"");
            }
            if (mode == "whitespace")
            {
                mapJson = mapJson.Substring(0, mapJson.Length - 2)
                    + ",{\"id\":\"trailing-name\",\"sheet\":\"Draft \",\"address\":\"A1\",\"label\":\"Programming Language\",\"classification\":\"SYSTEM_METADATA\",\"dataType\":\"text\",\"required\":true,\"evidenceSources\":[\"EV-000001\"],\"populationMethod\":\"MANUAL\",\"requiresApproval\":false,\"reviewStatus\":\"approved\"}]}";
                valueJson = valueJson.Substring(0, valueJson.Length - 2)
                    + ",{\"fieldId\":\"trailing-name\",\"proposedValue\":\"Independent name\",\"dataType\":\"text\",\"evidenceIds\":[\"EV-000001\"],\"reviewStatus\":\"approved\"}]}";
            }
            File.WriteAllText(mapping, mapJson, new UTF8Encoding(false));
            File.WriteAllText(values, valueJson, new UTF8Encoding(false));
            string project = Path.Combine(root, "project");
            Directory.CreateDirectory(project);
            File.WriteAllText(Path.Combine(project, "Demo.cs"), "public class Demo {\n if (true) { }\n}");
            string output = Path.Combine(testRoot + "-output", "layout-" + mode);
            ProcessResult gate = RunWorkflow(enginePath, "workflow-start", project, template, mapping, output);
            if (gate.ExitCode != 2) throw new InvalidOperationException("Layout proposal gate failed: " + gate.Output);
            string state = FindWorkflowState(output);
            ProcessResult proposal = RunWorkflow(enginePath, "workflow-proposals", state, values);
            if (proposal.ExitCode != 2) throw new InvalidOperationException("Layout approval gate failed: " + proposal.Output);
            string approval = CreateWorkflowApproval(state, root);
            ProcessResult result = RunWorkflow(enginePath, "workflow-resume", state, approval);
            if (result.ExitCode != expected)
                throw new InvalidOperationException("Unexpected layout result for " + mode + ": " + result.Output);
            string[] reports = Directory.GetFiles(output, "generation-report-*.json", SearchOption.AllDirectories);
            if (reports.Length != 1) throw new InvalidOperationException("Layout preflight report missing: " + mode);
            string report = File.ReadAllText(reports[0]);
            string[] drafts = Directory.GetFiles(output, "*-ISMS-DRAFT-*.xlsx", SearchOption.AllDirectories);
            if (expected == 1)
            {
                if (drafts.Length != 0 || !report.Contains("\"preflightStatus\":\"REJECTED_NO_DRAFT\"")
                    || report.Contains(".isms-draft-") || !report.Contains("\"populatedFieldIds\":[]"))
                    throw new InvalidOperationException("Failed preflight published a workbook or reported published values.");
                if (mode == "autosize" && Regex.Matches(report, "\"status\":\"FAILED\"").Count != 2)
                    throw new InvalidOperationException("Both original-dimension AutoSize expansions were not rejected.");
            }
            else
            {
                if (drafts.Length != 1) throw new InvalidOperationException("Reviewable/successful synthetic draft missing.");
                if (mode == "merged-clip" && (!report.Contains("\"status\":\"UNVERIFIED\"")
                    || !report.Contains("content-fit-unverified") || !report.Contains("\"printFit\":\"UNVERIFIED\"")))
                    throw new InvalidOperationException("Merged clipping risk was not explicitly held for review.");
                EditWorkbook(drafts[0], workbook =>
                {
                    string sheetName = mode == "whitespace" ? "Draft " : "Draft";
                    string address = mode == "whitespace" ? "A1" : "G23";
                    string expectedValue = mode == "whitespace" ? "Independent name" : longText;
                    if ((string)workbook.Worksheets.Item(sheetName).Range(address).Value2 != expectedValue)
                        throw new InvalidOperationException("Approved synthetic text was omitted or truncated.");
                }, true);
                if (mode == "whitespace" && (!report.Contains("\"sheet\":\"Draft \"")
                    || !report.Contains("\"populatedFieldIds\":[\"flow-node\",\"program-language\",\"title-box\",\"trailing-name\"]")))
                    throw new InvalidOperationException("Generator merged distinct worksheet identities or coverage.");
            }
            if (ComputeSha256(template) != before) throw new InvalidOperationException("Preflight changed its original fixture.");
            Console.WriteLine("PASS disposable-layout-" + mode);
        }

        private static void EditWorkbook(string path, Action<dynamic> action, bool readOnly = false)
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
                book = books.Open(path, 0, readOnly);
                action(book);
                if (!readOnly) book.Save();
            }
            finally
            {
                if ((object)book != null) { try { book.Close(false); } finally { Release((object)book); } }
                Release((object)books);
                if ((object)excel != null) { try { excel.Quit(); } finally { Release((object)excel); } }
            }
        }

        private static void RunRejected(string enginePath, string template, string testRoot, string name, string unknownEvidence)
        {
            string caseRoot = Path.Combine(testRoot, name);
            Directory.CreateDirectory(caseRoot);
            string project = Path.Combine(caseRoot, "project");
            Directory.CreateDirectory(project);
            File.WriteAllText(Path.Combine(project, "Demo.cs"),
                "public class Demo {}", new UTF8Encoding(false));
            string mapping = Path.Combine(caseRoot, "mapping.json");
            string evidence = Path.Combine(caseRoot, "evidence.json");
            string values = Path.Combine(caseRoot, "field-values.json");
            string output = Path.Combine(testRoot + "-output", name);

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

            ProcessResult result = RunWorkflow(enginePath, "workflow-start", project, template, mapping, output);
            if (result.ExitCode == 2)
            {
                string state = FindWorkflowState(output);
                ProcessResult proposal = RunWorkflow(enginePath, "workflow-proposals", state, values);
                if (proposal.ExitCode == 2)
                {
                    string approval = CreateWorkflowApproval(state, caseRoot);
                    result = RunWorkflow(enginePath, "workflow-resume", state, approval);
                }
                else
                {
                    result = proposal;
                }
            }
            if (result.ExitCode == 0)
                throw new InvalidOperationException("Rejected workflow unexpectedly passed: " + name);
            if (name == "missing-required")
            {
                if (result.ExitCode != 2)
                    throw new InvalidOperationException("Missing required input did not remain pending for review.");
                string[] pendingReports = Directory.GetFiles(output, "generation-report-*.json", SearchOption.AllDirectories);
                if (pendingReports.Length != 1
                    || !File.ReadAllText(pendingReports[0]).Contains("required-value-not-proposed"))
                    throw new InvalidOperationException("Missing required input did not include a pending reason.");
                return;
            }
            if (Directory.Exists(output)
                && Directory.GetFiles(output, "*-ISMS-DRAFT-*", SearchOption.AllDirectories).Length != 0)
                throw new InvalidOperationException("Rejected case published a draft: " + name);
        }

        private static void WriteSuccessInputs(string template, string mapping, string evidence, string values)
        {
            string hash = ComputeSha256(template);
            File.WriteAllText(evidence,
                "{\"schemaVersion\":1,\"analyzedAtUtc\":\"2026-12-14T00:00:00Z\",\"findings\":[{\"evidenceId\":\"EV-000001\",\"relativeFile\":\"src/Demo.cs\",\"lineStart\":0,\"lineEnd\":0,\"findingType\":\"language\",\"confidence\":\"medium\",\"status\":\"inferred\",\"summary\":\"C# source file identified by extension.\"},{\"evidenceId\":\"EV-000002\",\"relativeFile\":\"src/Demo.cs\",\"lineStart\":2,\"lineEnd\":2,\"findingType\":\"conditional_branch\",\"confidence\":\"low\",\"status\":\"observed\",\"summary\":\"Conditional control-flow syntax observed; business purpose is unknown.\"}],\"skippedPaths\":[],\"coverage\":{\"filesScanned\":1,\"bytesScanned\":1,\"linesScanned\":2,\"skippedPathCount\":0,\"skippedListTruncated\":false,\"scanLimitReached\":false,\"findingsTruncated\":false,\"limitations\":[]}}",
                new UTF8Encoding(false));
            File.WriteAllText(mapping,
                "{\"schemaVersion\":1,\"templateSha256\":\"" + hash + "\",\"fields\":[{\"id\":\"program-language\",\"sheet\":\"Draft\",\"address\":\"A1\",\"label\":\"Programming Language\",\"classification\":\"SYSTEM_METADATA\",\"dataType\":\"text\",\"required\":true,\"evidenceSources\":[\"EV-000001\"],\"populationMethod\":\"MANUAL\",\"requiresApproval\":false,\"reviewStatus\":\"approved\"},{\"id\":\"title-box\",\"sheet\":\"Draft\",\"address\":\"\",\"targetType\":\"textBox\",\"shapeName\":\"Title Box\",\"shapeType\":17,\"anchorAddress\":\"A3\",\"label\":\"Programming Language\",\"classification\":\"SYSTEM_METADATA\",\"dataType\":\"text\",\"required\":true,\"evidenceSources\":[\"EV-000001\"],\"populationMethod\":\"MANUAL\",\"requiresApproval\":false,\"reviewStatus\":\"approved\"},{\"id\":\"flow-node\",\"sheet\":\"Draft\",\"address\":\"\",\"targetType\":\"flowchartNode\",\"shapeName\":\"Flow Node\",\"shapeType\":1,\"autoShapeType\":61,\"anchorAddress\":\"B3\",\"label\":\"Process Step\",\"classification\":\"SYSTEM_PROCESS\",\"dataType\":\"text\",\"required\":true,\"evidenceSources\":[\"EV-000002\"],\"populationMethod\":\"MANUAL\",\"requiresApproval\":true,\"reviewStatus\":\"approved\"}]}",
                new UTF8Encoding(false));
            File.WriteAllText(values,
                "{\"schemaVersion\":1,\"draft\":true,\"values\":[{\"fieldId\":\"program-language\",\"proposedValue\":\"C#\",\"dataType\":\"text\",\"evidenceIds\":[\"EV-000001\"],\"reviewStatus\":\"approved\"},{\"fieldId\":\"title-box\",\"proposedValue\":\"C#\",\"dataType\":\"text\",\"evidenceIds\":[\"EV-000001\"],\"reviewStatus\":\"approved\"},{\"fieldId\":\"flow-node\",\"proposedValue\":\"Human-confirmed process step\",\"dataType\":\"text\",\"evidenceIds\":[\"EV-000002\"],\"reviewStatus\":\"approved\"}]}",
                new UTF8Encoding(false));
        }

        private static void VerifyGeneratedDrawings(string path)
        {
            dynamic excel = null;
            dynamic workbooks = null;
            dynamic workbook = null;
            dynamic sheet = null;
            dynamic titleBox = null;
            dynamic processNode = null;
            dynamic untouchedBox = null;
            try
            {
                excel = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
                excel.Visible = false;
                excel.DisplayAlerts = false;
                excel.EnableEvents = false;
                excel.AutomationSecurity = 3;
                workbooks = excel.Workbooks;
                workbook = workbooks.Open(path, 0, true);
                sheet = workbook.Worksheets.Item("Draft");
                titleBox = sheet.Shapes.Item("Title Box");
                processNode = sheet.Shapes.Item("Flow Node");
                untouchedBox = sheet.Shapes.Item("Untouched Box");
                if ((string)titleBox.TextFrame.Characters().Text != "C#"
                    || (string)processNode.TextFrame.Characters().Text != "Human-confirmed process step"
                    || (string)untouchedBox.TextFrame.Characters().Text != "Keep this drawing")
                    throw new InvalidOperationException("Drawing text was not replaced or preserved exactly.");
                if (!(bool)titleBox.TextFrame.Characters().Font.Bold
                    || Convert.ToDouble(titleBox.TextFrame.Characters().Font.Size) != 14)
                    throw new InvalidOperationException("Text-box formatting changed during replacement.");
            }
            finally
            {
                Release((object)untouchedBox);
                Release((object)processNode);
                Release((object)titleBox);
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

        private sealed class ProcessResult
        {
            public int ExitCode;
            public string Output;
        }
    }
}
