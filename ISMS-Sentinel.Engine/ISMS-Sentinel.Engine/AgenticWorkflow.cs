using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;

namespace ISMS_Sentinel.Engine
{
    [DataContract]
    internal sealed class WorkflowApproval
    {
        [DataMember(Name = "schemaVersion", IsRequired = true)]
        public int SchemaVersion { get; set; }

        [DataMember(Name = "approved", IsRequired = true)]
        public bool Approved { get; set; }

        [DataMember(Name = "scope", IsRequired = true)]
        public string Scope { get; set; }

        [DataMember(Name = "templateSha256", IsRequired = true)]
        public string TemplateSha256 { get; set; }

        [DataMember(Name = "mappingSha256", IsRequired = true)]
        public string MappingSha256 { get; set; }

        [DataMember(Name = "evidenceSha256", IsRequired = true)]
        public string EvidenceSha256 { get; set; }

        [DataMember(Name = "fieldValuesSha256", IsRequired = true)]
        public string FieldValuesSha256 { get; set; }
    }

    [DataContract]
    internal sealed class WorkflowState
    {
        [DataMember(Name = "schemaVersion", Order = 1)]
        public int SchemaVersion { get; set; }

        [DataMember(Name = "runId", Order = 2)]
        public string RunId { get; set; }

        [DataMember(Name = "status", Order = 3)]
        public string Status { get; set; }

        [DataMember(Name = "stage", Order = 4)]
        public string Stage { get; set; }

        [DataMember(Name = "projectRoot", Order = 5)]
        public string ProjectRoot { get; set; }

        [DataMember(Name = "template", Order = 6)]
        public string Template { get; set; }

        [DataMember(Name = "mapping", Order = 7)]
        public string Mapping { get; set; }

        [DataMember(Name = "evidence", Order = 8)]
        public string Evidence { get; set; }

        [DataMember(Name = "fieldValues", Order = 9)]
        public string FieldValues { get; set; }

        [DataMember(Name = "outputDirectory", Order = 10)]
        public string OutputDirectory { get; set; }

        [DataMember(Name = "generatedWorkbook", Order = 11)]
        public string GeneratedWorkbook { get; set; }

        [DataMember(Name = "generationReport", Order = 12)]
        public string GenerationReport { get; set; }

        [DataMember(Name = "artifactHashes", Order = 13)]
        public Dictionary<string, string> ArtifactHashes { get; set; }

        [DataMember(Name = "approvalHash", Order = 14)]
        public string ApprovalHash { get; set; }

        [DataMember(Name = "retryCount", Order = 15)]
        public int RetryCount { get; set; }

        [DataMember(Name = "maxRetries", Order = 16)]
        public int MaxRetries { get; set; }

        [DataMember(Name = "message", Order = 17)]
        public string Message { get; set; }
    }

    internal static class AgenticWorkflow
    {
        private const int SchemaVersion = 1;
        private const int MaxRetries = 2;

        public static int Start(string[] args)
        {
            string projectRoot = Path.GetFullPath(args[1]);
            string template = Path.GetFullPath(args[2]);
            string mapping = Path.GetFullPath(args[3]);
            string fieldValues = Path.GetFullPath(args[4]);
            string output = Path.GetFullPath(args[5]);
            string approvalFile = args.Length == 7 ? Path.GetFullPath(args[6]) : null;

            ValidateStartPaths(projectRoot, template, mapping, fieldValues, output);

            string runId = DateTime.UtcNow.ToString("yyyyMMdd-HHmmssfff", CultureInfo.InvariantCulture);
            string runOutput = Path.Combine(output, "workflow-" + runId);
            Directory.CreateDirectory(runOutput);

            WorkflowState state = new WorkflowState
            {
                SchemaVersion = SchemaVersion,
                RunId = runId,
                Status = "RUNNING",
                Stage = "ANALYZE_SYSTEM",
                ProjectRoot = projectRoot,
                Template = template,
                Mapping = mapping,
                Evidence = Path.Combine(runOutput, "system-evidence", "system-evidence.json"),
                FieldValues = fieldValues,
                OutputDirectory = runOutput,
                GeneratedWorkbook = null,
                GenerationReport = null,
                ArtifactHashes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase),
                ApprovalHash = null,
                RetryCount = 0,
                MaxRetries = MaxRetries,
                Message = "System analysis started."
            };
            AddArtifactHashes(state);

            int analysisExit = SystemAnalyzer.Run(projectRoot, Path.Combine(runOutput, "system-evidence"));
            if (analysisExit != 0)
                return Fail(state, "ANALYSIS_FAILED", "System analysis did not complete.");
            state.ArtifactHashes["evidence"] = ComputeSha256(state.Evidence);

            state.Stage = "VALIDATE_MAPPING";
            state.Status = "RUNNING";
            state.Message = "Template mapping validation started.";
            SaveState(state);
            int mappingExit = TemplateMappingValidator.Validate(template, mapping);
            if (mappingExit != 0)
                return Fail(state, "MAPPING_INVALID", "Template mapping validation failed.");

            state.Stage = "VALIDATE_EVIDENCE";
            state.Status = "RUNNING";
            state.Message = "Evidence and field-proposal validation started.";
            SaveState(state);
            if (!ValidateEvidenceAndProposals(state))
                return Fail(state, "EVIDENCE_INVALID", "Evidence or field proposals are invalid.");

            state.Stage = "WAITING_FOR_HUMAN_APPROVAL";
            state.Status = "WAITING_APPROVAL";
            state.Message = "No values were changed. Explicit human approval is required.";
            SaveState(state);

            if (string.IsNullOrWhiteSpace(approvalFile))
            {
                Console.WriteLine("Run ID: " + state.RunId);
                Console.WriteLine("Status: WAITING_APPROVAL");
                Console.WriteLine("State: " + GetStatePath(state));
                Console.WriteLine("Message: Explicit human approval is required.");
                return 2;
            }

            if (!ValidateApproval(state, approvalFile))
                return Fail(state, "APPROVAL_INVALID", "Approval scope or artifact hashes are stale or invalid.");

            return GenerateAndValidate(state);
        }

        public static int Status(string statePath)
        {
            string path = Path.GetFullPath(statePath);
            if (!File.Exists(path))
            {
                Console.Error.WriteLine("Status: FAILED - Workflow state not found.");
                return 1;
            }
            WorkflowState state = ReadJson<WorkflowState>(path);
            Console.WriteLine("Run ID: " + state.RunId);
            Console.WriteLine("Status: " + state.Status);
            Console.WriteLine("Stage: " + state.Stage);
            Console.WriteLine("Retry count: " + state.RetryCount);
            Console.WriteLine("Message: " + state.Message);
            return state.Status == "FAILED" ? 1 : state.Status == "WAITING_APPROVAL" ? 2 : 0;
        }

        public static int Resume(string statePath, string approvalFile)
        {
            string path = Path.GetFullPath(statePath);
            if (!File.Exists(path))
                throw new FileNotFoundException("Workflow state not found.", path);

            WorkflowState state = ReadJson<WorkflowState>(path);
            if (state.Status == "COMPLETED")
            {
                Console.WriteLine("Status: COMPLETED");
                return 0;
            }
            if (state.Status == "FAILED")
            {
                Console.WriteLine("Status: FAILED");
                Console.WriteLine("Message: " + state.Message);
                return 1;
            }
            if (!ValidateStateArtifacts(state))
                return Fail(state, "STALE_RESUME", "One or more workflow artifacts changed.");
            if (!ValidateApproval(state, approvalFile))
                return Fail(state, "APPROVAL_INVALID", "Approval scope or artifact hashes are stale or invalid.");
            if (state.Stage == "WAITING_FOR_HUMAN_APPROVAL" || state.Stage == "APPROVED")
                return GenerateAndValidate(state);
            return Fail(state, "RESUME_STOPPED", "This stage cannot be resumed automatically.");
        }

        private static int GenerateAndValidate(WorkflowState state)
        {
            state.Stage = "GENERATE_DRAFT";
            state.Status = "RUNNING";
            state.Message = "ISMS draft generation started.";
            SaveState(state);

            int generationExit = IsmsDocumentGenerator.Run(
                state.Template, state.Mapping, state.Evidence, state.FieldValues,
                Path.Combine(state.OutputDirectory, "draft"));
            if (generationExit != 0)
                return Fail(state, "GENERATION_FAILED", "ISMS draft generation failed.");

            string draftDirectory = Path.Combine(state.OutputDirectory, "draft");
            string[] drafts = Directory.GetFiles(draftDirectory, "*-ISMS-DRAFT-*");
            string[] reports = Directory.GetFiles(draftDirectory, "generation-report-*.json");
            if (drafts.Length != 1 || reports.Length != 1)
                return Fail(state, "GENERATION_INCOMPLETE", "Generated draft or report was not uniquely identified.");
            state.GeneratedWorkbook = drafts[0];
            state.GenerationReport = reports[0];

            state.Stage = "VALIDATE_DRAFT";
            state.Status = "RUNNING";
            state.Message = "Independent draft validation started.";
            SaveState(state);

            int validationExit = IsmsDocumentValidator.Run(
                state.Template, state.Mapping, state.Evidence, state.FieldValues,
                state.GeneratedWorkbook, state.GenerationReport,
                Path.Combine(state.OutputDirectory, "validation"));

            if (validationExit == 0)
            {
                state.Status = "COMPLETED";
                state.Stage = "COMPLETE";
                state.Message = "Draft ready for human review.";
                SaveState(state);
                Console.WriteLine("Run ID: " + state.RunId);
                Console.WriteLine("Status: COMPLETED");
                Console.WriteLine("Stage: READY_FOR_HUMAN_REVIEW");
                return 0;
            }
            if (validationExit == 2)
            {
                state.Status = "NEEDS_REVIEW";
                state.Stage = "HUMAN_REVIEW";
                state.Message = "Independent validation found unresolved review items.";
                SaveState(state);
                Console.WriteLine("Status: NEEDS_REVIEW");
                return 2;
            }

            if (state.RetryCount < state.MaxRetries)
            {
                state.RetryCount++;
                state.Status = "RETRY_STOP";
                state.Stage = "VALIDATION_FAILED";
                state.Message = "Supported automatic repair is unavailable; retry limit is not to be used as approval.";
                SaveState(state);
            }
            return Fail(state, "VALIDATION_INVALID", "ISMS draft validation failed.");
        }

        private static bool ValidateEvidenceAndProposals(WorkflowState state)
        {
            if (!File.Exists(state.Evidence) || !File.Exists(state.FieldValues))
                return false;

            TemplateMapping mapping = ReadJson<TemplateMapping>(state.Mapping);
            SystemEvidenceDocument evidence = ReadJson<SystemEvidenceDocument>(state.Evidence);
            IsmsFieldValuesDocument values = ReadJson<IsmsFieldValuesDocument>(state.FieldValues);

            if (mapping == null || evidence == null || values == null)
                return false;
            if (values.SchemaVersion != 1 || !values.Draft || values.Values == null)
                return false;

            HashSet<string> evidenceIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (SystemEvidenceFinding finding in evidence.Findings)
                if (finding != null && !string.IsNullOrWhiteSpace(finding.EvidenceId))
                    evidenceIds.Add(finding.EvidenceId.Trim());

            foreach (IsmsFieldValue value in values.Values)
            {
                if (value == null || value.EvidenceIds == null)
                    return false;
                foreach (string evidenceId in value.EvidenceIds)
                    if (!evidenceIds.Contains(evidenceId.Trim()))
                        return false;
            }
            return true;
        }

        private static bool ValidateApproval(WorkflowState state, string approvalFile)
        {
            if (!File.Exists(approvalFile))
                return false;
            WorkflowApproval approval = ReadJson<WorkflowApproval>(approvalFile);
            if (approval == null || approval.SchemaVersion != 1 || !approval.Approved)
                return false;
            if (!ValidateStateArtifacts(state))
                return false;

            state.ArtifactHashes["approval"] = ComputeSha256(approvalFile);
            state.ApprovalHash = state.ArtifactHashes["approval"];
            if (!string.Equals(approval.Scope, "PROPOSED_VALUES_ONLY", StringComparison.OrdinalIgnoreCase))
                return false;
            if (!string.Equals(approval.TemplateSha256, state.ArtifactHashes["template"], StringComparison.OrdinalIgnoreCase)
                || !string.Equals(approval.MappingSha256, state.ArtifactHashes["mapping"], StringComparison.OrdinalIgnoreCase)
                || !string.Equals(approval.EvidenceSha256, state.ArtifactHashes["evidence"], StringComparison.OrdinalIgnoreCase)
                || !string.Equals(approval.FieldValuesSha256, state.ArtifactHashes["fieldValues"], StringComparison.OrdinalIgnoreCase))
                return false;

            state.Stage = "APPROVED";
            state.Message = "Human approval scope validated for proposed values.";
            SaveState(state);
            return true;
        }

        private static bool ValidateStateArtifacts(WorkflowState state)
        {
            foreach (KeyValuePair<string, string> artifact in state.ArtifactHashes)
            {
                if (artifact.Key == "approval")
                    continue;
                string path = null;
                switch (artifact.Key)
                {
                    case "template": path = state.Template; break;
                    case "mapping": path = state.Mapping; break;
                    case "evidence": path = state.Evidence; break;
                    case "fieldValues": path = state.FieldValues; break;
                }
                if (path == null || !File.Exists(path)
                    || !string.Equals(ComputeSha256(path), artifact.Value, StringComparison.OrdinalIgnoreCase))
                    return false;
            }
            return true;
        }

        private static void AddArtifactHashes(WorkflowState state)
        {
            state.ArtifactHashes["template"] = ComputeSha256(state.Template);
            state.ArtifactHashes["mapping"] = ComputeSha256(state.Mapping);
            state.ArtifactHashes["fieldValues"] = ComputeSha256(state.FieldValues);
        }

        private static void ValidateStartPaths(string projectRoot, string template, string mapping,
            string fieldValues, string output)
        {
            if (!Directory.Exists(projectRoot))
                throw new ArgumentException("Project root does not exist.");
            if (!File.Exists(template)) throw new FileNotFoundException("Template not found.", template);
            if (!File.Exists(mapping)) throw new FileNotFoundException("Mapping not found.", mapping);
            if (!File.Exists(fieldValues)) throw new FileNotFoundException("Field-values not found.", fieldValues);
            if (IsSameOrChild(output, projectRoot))
                throw new ArgumentException("Output directory must be outside the project root.");
        }

        private static int Fail(WorkflowState state, string status, string message)
        {
            state.Status = "FAILED";
            state.Stage = status;
            state.Message = message;
            SaveState(state);
            Console.WriteLine("Status: FAILED");
            Console.WriteLine("Stage: " + status);
            Console.WriteLine("State: " + GetStatePath(state));
            Console.WriteLine("Message: " + message);
            return 1;
        }

        private static string GetStatePath(WorkflowState state)
        {
            return Path.Combine(state.OutputDirectory, "workflow-state.json");
        }

        private static void SaveState(WorkflowState state)
        {
            Directory.CreateDirectory(state.OutputDirectory);
            string path = GetStatePath(state);
            string temp = path + ".tmp";
            DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(WorkflowState),
                new DataContractJsonSerializerSettings { MaxItemsInObjectGraph = 100000 });
            using (FileStream stream = File.Create(temp))
                serializer.WriteObject(stream, state);
            if (File.Exists(path))
                File.Delete(path);
            File.Move(temp, path);
        }

        private static T ReadJson<T>(string path)
        {
            DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(T),
                new DataContractJsonSerializerSettings { MaxItemsInObjectGraph = 100000 });
            using (FileStream stream = File.OpenRead(path))
                return (T)serializer.ReadObject(stream);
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
            string candidateFull = Path.GetFullPath(candidate).TrimEnd(
                Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
            string parentFull = Path.GetFullPath(parent).TrimEnd(
                Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
            return candidateFull.StartsWith(parentFull, StringComparison.OrdinalIgnoreCase);
        }

        public static string SanitizeFailure(Exception exception)
        {
            if (exception is ArgumentException)
                return "Invalid workflow input or output path.";
            if (exception is UnauthorizedAccessException)
                return "Access denied while reading workflow inputs or writing state.";
            if (exception is IOException)
                return "I/O failure while managing workflow state.";
            if (exception is InvalidOperationException)
                return "Workflow state or artifact validation failed.";
            return "Workflow failed (" + exception.GetType().Name + ").";
        }
    }
}
