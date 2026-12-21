using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security;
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

        [DataMember(Name = "runId", IsRequired = true)]
        public string RunId { get; set; }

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

        [DataMember(Name = "approvalType", IsRequired = true)]
        public string ApprovalType { get; set; }

        [DataMember(Name = "approvalIdentity", IsRequired = false)]
        public string ApprovalIdentity { get; set; }

        [DataMember(Name = "authenticatedIdentity", IsRequired = false)]
        public string AuthenticatedIdentity { get; set; }
    }

    [DataContract]
    internal sealed class ProposalReview
    {
        [DataMember(Name = "schemaVersion", IsRequired = true)]
        public int SchemaVersion { get; set; }

        [DataMember(Name = "runId", IsRequired = true)]
        public string RunId { get; set; }

        [DataMember(Name = "reviewedFieldIds", IsRequired = true)]
        public List<string> ReviewedFieldIds { get; set; }

        [DataMember(Name = "reviewStatus", IsRequired = true)]
        public string ReviewStatus { get; set; }

        [DataMember(Name = "reviewIdentity", IsRequired = false)]
        public string ReviewIdentity { get; set; }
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
        private const int SchemaVersion = 2;
        private const int MaxRetries = 2;

        public static int Start(string[] args)
        {
            string projectRoot = Path.GetFullPath(args[1]);
            string template = Path.GetFullPath(args[2]);
            string mapping = Path.GetFullPath(args[3]);
            string output = Path.GetFullPath(args[4]);

            ValidateStartPaths(projectRoot, template, mapping, output);

            string runId = DateTime.UtcNow.ToString("yyyyMMdd-HHmmssfff", CultureInfo.InvariantCulture);
            string runOutput = Path.Combine(output, "workflow-" + runId);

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
                FieldValues = null,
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
            Directory.CreateDirectory(runOutput);
            EnsureSafeLocalPath(runOutput, true, true);

            int analysisExit = SystemAnalyzer.Run(projectRoot, Path.Combine(runOutput, "system-evidence"));
            if (analysisExit != 0)
                return Fail(state, "ANALYSIS_FAILED", "System analysis did not complete.");
            EnsureSafeLocalPath(state.Evidence, false, true);
            SystemEvidenceDocument evidence = SystemEvidenceDocument.Read(state.Evidence);
            if (evidence == null || evidence.Coverage == null
                || evidence.Coverage.ScanLimitReached || evidence.Coverage.FindingsTruncated
                || evidence.Coverage.AccessIncomplete || evidence.Coverage.EligibleFileSizeLimitReached)
                return Fail(state, "ANALYSIS_INCOMPLETE", "System analysis could not inspect all eligible inputs within configured coverage and access bounds.");
            string currentProjectHash = SystemAnalyzer.ComputeProjectFingerprint(projectRoot);
            if (!string.Equals(currentProjectHash, state.ArtifactHashes["projectRoot"], StringComparison.OrdinalIgnoreCase))
                return Fail(state, "STALE_TARGET", "Project files changed during system analysis.");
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
            state.Message = "System evidence is ready for Copilot proposal preparation.";
            SaveState(state);
            if (!File.Exists(state.Evidence))
                return Fail(state, "EVIDENCE_INVALID", "System evidence was not produced.");

            state.Stage = "PREPARE_PROPOSALS";
            state.Status = "WAITING_PROPOSALS";
            state.Message = "Analysis complete. Copilot may prepare an evidence-backed proposal.";
            SaveState(state);

            Console.WriteLine("Run ID: " + state.RunId);
            Console.WriteLine("Status: WAITING_PROPOSALS");
            Console.WriteLine("Stage: PREPARE_PROPOSALS");
            Console.WriteLine("State: " + GetStatePath(state));
            Console.WriteLine("Message: Prepare evidence-backed proposals, then submit them with workflow-proposals.");
            return 2;
        }

        public static int Status(string statePath)
        {
            string path;
            try
            {
                path = Path.GetFullPath(statePath);
                EnsureSafeLocalPath(path, false, true);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Status: FAILED - " + SanitizeFailure(ex));
                return 1;
            }
            if (!File.Exists(path))
            {
                Console.Error.WriteLine("Status: FAILED - Workflow state not found.");
                return 1;
            }
            WorkflowState state;
            try
            {
                state = ReadJson<WorkflowState>(path);
            }
            catch (SerializationException)
            {
                return ReportInvalidState();
            }
            if (!ValidateStateSchema(state) || !ValidateStatePaths(state, path))
                return ReportInvalidState();
            Console.WriteLine("Run ID: " + state.RunId);
            Console.WriteLine("Status: " + state.Status);
            Console.WriteLine("Stage: " + state.Stage);
            Console.WriteLine("Retry count: " + state.RetryCount);
            Console.WriteLine("Message: " + state.Message);
            return state.Status == "FAILED" ? 1
                : state.Status == "WAITING_PROPOSALS" || state.Status == "WAITING_APPROVAL"
                    || state.Status == "NEEDS_REVIEW" ? 2
                : 0;
        }

        public static bool ValidateDirectGeneration(string statePath, string approvalFile,
            string template, string mapping, string evidence, string fieldValues, string outputDirectory)
        {
            if (string.IsNullOrWhiteSpace(statePath) || string.IsNullOrWhiteSpace(approvalFile))
                return false;
            EnsureSafeLocalPath(Path.GetFullPath(statePath), false, true);
            EnsureSafeLocalPath(Path.GetFullPath(approvalFile), false, true);
            EnsureSafeLocalPath(Path.GetFullPath(template), false, true);
            EnsureSafeLocalPath(Path.GetFullPath(mapping), false, true);
            EnsureSafeLocalPath(Path.GetFullPath(evidence), false, true);
            EnsureSafeLocalPath(Path.GetFullPath(fieldValues), false, true);
            EnsureSafeLocalPath(Path.GetFullPath(outputDirectory), true, false);
            if (!File.Exists(statePath) || !File.Exists(approvalFile))
                return false;

            WorkflowState state = ReadJson<WorkflowState>(statePath);
            if (!ValidateStateSchema(state) || !ValidateStatePaths(state, statePath))
                return false;
            if (state.Status != "APPROVED" || state.Stage != "APPROVED")
                return false;
            if (!PathsEqual(state.Template, template)
                || !PathsEqual(state.Mapping, mapping)
                || !PathsEqual(state.Evidence, evidence)
                || !PathsEqual(state.FieldValues, fieldValues))
                return false;
            string expectedOutput = Path.Combine(state.OutputDirectory, "direct-generation");
            if (!PathsEqual(expectedOutput, outputDirectory)
                || IsSameOrChild(outputDirectory, state.ProjectRoot)
                || !ValidateStateArtifactsComplete(state)
                || !ValidateStateArtifacts(state)
                || !ApprovalMatchesState(state, approvalFile, true))
                return false;

            return true;
        }

        public static int Resume(string statePath, string approvalFile)
        {
            string path = Path.GetFullPath(statePath);
            EnsureSafeLocalPath(path, false, true);
            EnsureSafeLocalPath(Path.GetFullPath(approvalFile), false, true);
            if (!File.Exists(path))
                throw new FileNotFoundException("Workflow state not found.", path);

            WorkflowState state = ReadJson<WorkflowState>(path);
            if (!ValidateStateSchema(state) || !ValidateStatePaths(state, path))
                return ReportInvalidState();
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
            if (!IsApprovalTransition(state))
                return ReportInvalidState();
            if (!ValidateStateArtifacts(state))
                return Fail(state, "STALE_RESUME", "One or more workflow artifacts changed.");
            if (!ValidateStateArtifactsComplete(state))
                return Fail(state, "INVALID_STATE", "Mandatory workflow artifact hashes are missing.");
            if (!ValidateApproval(state, approvalFile))
                return Fail(state, "APPROVAL_INVALID", "Approval scope or artifact hashes are stale or invalid.");
            return GenerateAndValidate(state);
        }

        public static int SubmitProposals(string statePath, string proposalPath)
        {
            string path = Path.GetFullPath(statePath);
            EnsureSafeLocalPath(path, false, true);
            string sourceProposalPath = Path.GetFullPath(proposalPath);
            EnsureSafeLocalPath(sourceProposalPath, false, true);
            if (!File.Exists(path))
                throw new FileNotFoundException("Workflow state not found.", path);
            if (!File.Exists(sourceProposalPath))
                throw new FileNotFoundException("Proposal file not found.", sourceProposalPath);

            WorkflowState state = ReadJson<WorkflowState>(path);
            if (!ValidateStateSchema(state) || !ValidateStatePaths(state, path))
                return ReportInvalidState();
            if (state.Status != "WAITING_PROPOSALS" || state.Stage != "PREPARE_PROPOSALS")
                return ReportInvalidState();
            if (!ValidateStateArtifacts(state))
                return Fail(state, "STALE_RESUME", "One or more workflow artifacts changed.");

            string proposalFile = Path.Combine(state.OutputDirectory, "field-proposals.json");
            string temp = proposalFile + ".tmp";
            EnsureSafeLocalPath(proposalFile, false, false);
            EnsureSafeLocalPath(temp, false, false);
            if (PathsEqual(sourceProposalPath, proposalFile) || PathsEqual(sourceProposalPath, temp))
                return ReportInvalidState();
            File.Copy(sourceProposalPath, temp, true);
            if (File.Exists(proposalFile))
            {
                File.Replace(temp, proposalFile, null);
            }
            else
            {
                File.Move(temp, proposalFile);
            }

            state.FieldValues = proposalFile;
            state.ArtifactHashes["fieldValues"] = ComputeSha256(proposalFile);
            if (!ValidateEvidenceAndProposals(state))
                return Fail(state, "EVIDENCE_INVALID", "Copilot proposals are not evidence-backed.");

            state.Stage = "WAITING_FOR_HUMAN_APPROVAL";
            state.Status = "WAITING_APPROVAL";
            state.Message = "Evidence-backed proposals are validated. Explicit human approval is required.";
            SaveState(state);

            Console.WriteLine("Run ID: " + state.RunId);
            Console.WriteLine("Status: WAITING_APPROVAL");
            Console.WriteLine("State: " + path);
            Console.WriteLine("Message: Explicit human approval is required for proposed values.");
            return 2;
        }

        public static int ReviewProposals(string statePath, string reviewPath)
        {
            string path = Path.GetFullPath(statePath);
            EnsureSafeLocalPath(path, false, true);
            string sourceReviewPath = Path.GetFullPath(reviewPath);
            EnsureSafeLocalPath(sourceReviewPath, false, true);
            if (!File.Exists(path))
                throw new FileNotFoundException("Workflow state not found.", path);
            if (!File.Exists(sourceReviewPath))
                throw new FileNotFoundException("Proposal review file not found.", sourceReviewPath);

            WorkflowState state = ReadJson<WorkflowState>(path);
            if (!ValidateStateSchema(state) || !ValidateStatePaths(state, path))
                return ReportInvalidState();
            if (state.Status != "WAITING_APPROVAL"
                || state.Stage != "WAITING_FOR_HUMAN_APPROVAL")
                return ReportInvalidState();
            if (!ValidateStateArtifacts(state))
                return Fail(state, "STALE_RESUME", "One or more workflow artifacts changed.");

            ProposalReview review = ReadJson<ProposalReview>(sourceReviewPath);
            if (review == null || review.SchemaVersion != 1
                || !string.Equals(review.RunId, state.RunId, StringComparison.Ordinal)
                || !string.Equals(review.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase)
                || review.ReviewedFieldIds == null
                || review.ReviewedFieldIds.Count == 0)
                return ReportInvalidState();

            if (!File.Exists(state.FieldValues))
                return Fail(state, "EVIDENCE_INVALID", "Proposal values are missing.");

            TemplateMapping mapping = ReadJson<TemplateMapping>(state.Mapping);
            SystemEvidenceDocument evidence = SystemEvidenceDocument.Read(state.Evidence);
            IsmsFieldValuesDocument values = ReadJson<IsmsFieldValuesDocument>(state.FieldValues);
            if (mapping == null || mapping.Fields == null
                || evidence == null || evidence.Findings == null
                || values == null || values.Values == null)
                return Fail(state, "EVIDENCE_INVALID", "Proposal review cannot validate its artifacts.");
            string provenanceError;
            if (!SystemEvidenceValidation.Validate(evidence, state.ProjectRoot, out provenanceError))
                return Fail(state, "EVIDENCE_INVALID", provenanceError);

            Dictionary<string, TemplateMappingField> mappingById =
                new Dictionary<string, TemplateMappingField>(StringComparer.OrdinalIgnoreCase);
            foreach (TemplateMappingField field in mapping.Fields)
                if (field != null && !string.IsNullOrWhiteSpace(field.Id))
                    mappingById[field.Id.Trim()] = field;

            Dictionary<string, IsmsFieldValue> valuesById =
                new Dictionary<string, IsmsFieldValue>(StringComparer.OrdinalIgnoreCase);
            foreach (IsmsFieldValue value in values.Values)
                if (value != null && !string.IsNullOrWhiteSpace(value.FieldId))
                    valuesById[value.FieldId.Trim()] = value;

            HashSet<string> selected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string fieldId in review.ReviewedFieldIds)
            {
                if (string.IsNullOrWhiteSpace(fieldId))
                    return ReportInvalidState();
                string id = fieldId.Trim();
                if (!selected.Add(id))
                    return ReportInvalidState();
                TemplateMappingField field;
                IsmsFieldValue value;
                if (!mappingById.TryGetValue(id, out field)
                    || !valuesById.TryGetValue(id, out value)
                    || value.EvidenceIds == null
                    || (SystemEvidenceValidation.IsHumanInput(value)
                        && !string.Equals(value.ReviewStatus, "pending_review", StringComparison.OrdinalIgnoreCase)))
                    return Fail(state, "EVIDENCE_INVALID", "A reviewed proposal is missing or unsupported.");
                if (!SystemEvidenceValidation.HasValidEvidenceSource(field, value, evidence))
                    return Fail(state, "EVIDENCE_INVALID", "A reviewed proposal has no valid, relevant source.");
                value.ReviewStatus = "approved";
            }

            foreach (IsmsFieldValue value in values.Values)
                if (value != null && !selected.Contains(value.FieldId))
                    value.ReviewStatus = "pending_review";

            string temp = state.FieldValues + ".tmp";
            EnsureSafeLocalPath(temp, false, false);
            WriteJsonAtomically(state.FieldValues, temp, values);
            state.ArtifactHashes["fieldValues"] = ComputeSha256(state.FieldValues);
            state.Message = "Selected proposals reviewed and approved. Final workflow approval is still required.";
            SaveState(state);

            Console.WriteLine("Run ID: " + state.RunId);
            Console.WriteLine("Reviewed proposals: " + selected.Count);
            Console.WriteLine("Status: WAITING_APPROVAL");
            Console.WriteLine("Message: Renewed workflow approval is required for the reviewed proposal hashes.");
            return 2;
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
                state.Status = "FAILED";
                state.Stage = "SUPPORTED_CORRECTION_UNAVAILABLE";
                state.Message = "No safe supported correction is available; changed values require renewed approval.";
                SaveState(state);
                Console.WriteLine("Retry count: " + state.RetryCount);
                Console.WriteLine("Status: FAILED");
                Console.WriteLine("Stage: SUPPORTED_CORRECTION_UNAVAILABLE");
            }
            return Fail(state, "VALIDATION_INVALID", "ISMS draft validation failed.");
        }

        private static bool ValidateEvidenceAndProposals(WorkflowState state)
        {
            if (!File.Exists(state.Evidence) || !File.Exists(state.FieldValues))
                return false;

            TemplateMapping mapping = ReadJson<TemplateMapping>(state.Mapping);
            SystemEvidenceDocument evidence = SystemEvidenceDocument.Read(state.Evidence);
            IsmsFieldValuesDocument values = ReadJson<IsmsFieldValuesDocument>(state.FieldValues);

            if (mapping == null || evidence == null || values == null)
                return false;
            if (values.SchemaVersion != 1 || !values.Draft || values.Values == null)
                return false;

            string provenanceError;
            if (!SystemEvidenceValidation.Validate(evidence, state.ProjectRoot, out provenanceError))
                return false;

            Dictionary<string, TemplateMappingField> mappingById =
                new Dictionary<string, TemplateMappingField>(StringComparer.OrdinalIgnoreCase);
            foreach (TemplateMappingField field in mapping.Fields)
                if (field != null && !string.IsNullOrWhiteSpace(field.Id))
                    mappingById[field.Id.Trim()] = field;

            foreach (IsmsFieldValue value in values.Values)
            {
                if (value == null || string.IsNullOrWhiteSpace(value.FieldId) || value.EvidenceIds == null)
                    return false;
                TemplateMappingField field;
                if (!mappingById.TryGetValue(value.FieldId, out field)
                    || (SystemEvidenceValidation.IsHumanInput(value)
                        && !string.Equals(value.ReviewStatus, "pending_review", StringComparison.OrdinalIgnoreCase))
                    || !SystemEvidenceValidation.HasValidEvidenceSource(field, value, evidence))
                    return false;
            }
            return true;
        }

        private static bool ValidateApproval(WorkflowState state, string approvalFile)
        {
            if (!IsApprovalTransition(state) || !ApprovalMatchesState(state, approvalFile, false))
                return false;

            string approvalHash = ComputeSha256(approvalFile);
            if (state.Status == "APPROVED")
                return true;

            state.Status = "APPROVED";
            state.Stage = "APPROVED";
            state.ApprovalHash = approvalHash;
            state.Message = "Local approval record validated for proposed values.";
            SaveState(state);
            return true;
        }

        private static bool ApprovalMatchesState(WorkflowState state, string approvalFile,
            bool requireRecordedHash)
        {
            EnsureSafeLocalPath(Path.GetFullPath(approvalFile), false, true);
            if (!File.Exists(approvalFile) || !ValidateStateArtifacts(state))
                return false;
            WorkflowApproval approval = ReadJson<WorkflowApproval>(approvalFile);
            if (approval == null || approval.SchemaVersion != 2 || !approval.Approved)
                return false;
            string approvalHash = ComputeSha256(approvalFile);
            if (requireRecordedHash || state.Status == "APPROVED")
            {
                if (!string.Equals(state.ApprovalHash, approvalHash, StringComparison.OrdinalIgnoreCase))
                    return false;
            }
            else if (!string.IsNullOrEmpty(state.ApprovalHash))
            {
                return false;
            }

            if (!string.Equals(approval.RunId, state.RunId, StringComparison.Ordinal))
                return false;
            if (!string.Equals(approval.Scope, "PROPOSED_VALUES_ONLY", StringComparison.OrdinalIgnoreCase))
                return false;
            if (!string.Equals(approval.ApprovalType, "LOCAL_APPROVAL_RECORD", StringComparison.OrdinalIgnoreCase))
                return false;
            if (!string.IsNullOrWhiteSpace(approval.AuthenticatedIdentity))
                return false;
            if (!string.Equals(approval.TemplateSha256, state.ArtifactHashes["template"], StringComparison.OrdinalIgnoreCase)
                || !string.Equals(approval.MappingSha256, state.ArtifactHashes["mapping"], StringComparison.OrdinalIgnoreCase)
                || !string.Equals(approval.EvidenceSha256, state.ArtifactHashes["evidence"], StringComparison.OrdinalIgnoreCase)
                || !string.Equals(approval.FieldValuesSha256, state.ArtifactHashes["fieldValues"], StringComparison.OrdinalIgnoreCase))
                return false;
            return true;
        }

        private static bool IsApprovalTransition(WorkflowState state)
        {
            return state.Status == "WAITING_APPROVAL" && state.Stage == "WAITING_FOR_HUMAN_APPROVAL"
                || state.Status == "APPROVED" && state.Stage == "APPROVED";
        }

        private static bool ValidateStateArtifacts(WorkflowState state)
        {
            if (state.ArtifactHashes == null)
                return false;
            foreach (KeyValuePair<string, string> artifact in state.ArtifactHashes)
            {
                if (artifact.Key == "approval")
                    continue;
                string path = null;
                switch (artifact.Key)
                {
                    case "projectRoot": path = state.ProjectRoot; break;
                    case "template": path = state.Template; break;
                    case "mapping": path = state.Mapping; break;
                    case "evidence": path = state.Evidence; break;
                    case "fieldValues": path = state.FieldValues; break;
                }
                if (path == null)
                    return false;
                if (artifact.Key.Equals("projectRoot", StringComparison.OrdinalIgnoreCase))
                {
                    if (!Directory.Exists(path)
                        || !string.Equals(ComputeDirectoryHash(path), artifact.Value, StringComparison.OrdinalIgnoreCase))
                        return false;
                }
                else
                {
                    if (!File.Exists(path)
                        || !string.Equals(ComputeSha256(path), artifact.Value, StringComparison.OrdinalIgnoreCase))
                        return false;
                }
            }
            return true;
        }

        private static void AddArtifactHashes(WorkflowState state)
        {
            state.ArtifactHashes["projectRoot"] = ComputeDirectoryHash(state.ProjectRoot);
            state.ArtifactHashes["template"] = ComputeSha256(state.Template);
            state.ArtifactHashes["mapping"] = ComputeSha256(state.Mapping);
        }

        private static void ValidateStartPaths(string projectRoot, string template, string mapping, string output)
        {
            EnsureSafeLocalPath(projectRoot, true, true);
            EnsureSafeLocalPath(template, false, true);
            EnsureSafeLocalPath(mapping, false, true);
            EnsureSafeLocalPath(output, true, false);
            if (!Directory.Exists(projectRoot))
                throw new ArgumentException("Project root does not exist.");
            if (!File.Exists(template)) throw new FileNotFoundException("Template not found.", template);
            if (!File.Exists(mapping)) throw new FileNotFoundException("Mapping not found.", mapping);
            if (IsSameOrChild(output, projectRoot))
                throw new ArgumentException("Output directory must be outside the project root.");
            if (IsSameOrChild(output, Path.GetDirectoryName(template)))
                throw new ArgumentException("Output directory must be outside the template directory.");
        }

        private static void EnsureSafeLocalPath(string path, bool directory, bool requireExists)
        {
            if (string.IsNullOrWhiteSpace(path))
                throw new ArgumentException("A path is required.");
            string fullPath = Path.GetFullPath(path);
            string volumeRoot = Path.GetPathRoot(fullPath);
            if (fullPath.StartsWith(@"\\", StringComparison.Ordinal) || string.IsNullOrEmpty(volumeRoot)
                || new DriveInfo(volumeRoot).DriveType == DriveType.Network)
                throw new ArgumentException("Network paths are not allowed.");

            bool existsAsDirectory = Directory.Exists(fullPath);
            bool existsAsFile = File.Exists(fullPath);
            if (requireExists && !(directory ? existsAsDirectory : existsAsFile))
                throw new FileNotFoundException(directory ? "Directory not found." : "File not found.", fullPath);
            if (directory && existsAsFile || !directory && existsAsDirectory)
                throw new ArgumentException("Path has an unexpected file or directory type.");

            if (existsAsFile && (File.GetAttributes(fullPath) & FileAttributes.ReparsePoint) != 0)
                throw new ArgumentException("Reparse-point paths are not allowed.");

            string currentPath = directory && existsAsDirectory
                ? fullPath
                : Path.GetDirectoryName(fullPath);
            DirectoryInfo current = string.IsNullOrEmpty(currentPath) ? null : new DirectoryInfo(currentPath);
            while (current != null)
            {
                if (current.Exists && (current.Attributes & FileAttributes.ReparsePoint) != 0)
                    throw new ArgumentException("Path ancestors cannot contain symbolic links or junctions.");
                current = current.Parent;
            }
        }

        private static void EnsureOutputChild(string path, string outputRoot, bool directory, bool requireExists)
        {
            string fullPath = Path.GetFullPath(path);
            string fullRoot = Path.GetFullPath(outputRoot).TrimEnd(
                Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
            if (!fullPath.StartsWith(fullRoot, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Workflow artifacts must remain inside the run output directory.");
            EnsureSafeLocalPath(fullPath, directory, requireExists);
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

        private static int ReportInvalidState()
        {
            Console.Error.WriteLine("Status: FAILED - Workflow state or supplied paths are invalid.");
            return 1;
        }

        private static string GetStatePath(WorkflowState state)
        {
            return Path.Combine(state.OutputDirectory, "workflow-state.json");
        }

        private static bool ValidateStateSchema(WorkflowState state)
        {
            if (state == null || state.SchemaVersion != SchemaVersion
                || string.IsNullOrWhiteSpace(state.RunId)
                || string.IsNullOrWhiteSpace(state.ProjectRoot)
                || string.IsNullOrWhiteSpace(state.Template)
                || string.IsNullOrWhiteSpace(state.Mapping)
                || string.IsNullOrWhiteSpace(state.OutputDirectory)
                || state.ArtifactHashes == null)
                return false;

            HashSet<string> allowedStatuses = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "RUNNING", "WAITING_PROPOSALS", "WAITING_APPROVAL", "APPROVED",
                "COMPLETED", "NEEDS_REVIEW", "FAILED"
            };
            HashSet<string> allowedStages = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "ANALYZE_SYSTEM", "VALIDATE_MAPPING", "VALIDATE_EVIDENCE",
                "PREPARE_PROPOSALS", "WAITING_FOR_HUMAN_APPROVAL", "APPROVED",
                "GENERATE_DRAFT", "VALIDATE_DRAFT", "HUMAN_REVIEW", "COMPLETE",
                "ANALYSIS_FAILED", "ANALYSIS_INCOMPLETE", "MAPPING_INVALID", "EVIDENCE_INVALID",
                "STALE_TARGET",
                "INVALID_STATE", "STALE_RESUME", "APPROVAL_INVALID",
                "RESUME_STOPPED", "GENERATION_FAILED", "GENERATION_INCOMPLETE",
                "VALIDATION_INVALID", "SUPPORTED_CORRECTION_UNAVAILABLE",
                "VALIDATION_FAILED"
            };
            if (!allowedStatuses.Contains(state.Status) || !allowedStages.Contains(state.Stage))
                return false;
            if (state.RetryCount < 0 || state.MaxRetries != MaxRetries
                || state.RetryCount > state.MaxRetries)
                return false;
            if (state.ArtifactHashes.ContainsKey("approval"))
                return false;
            foreach (KeyValuePair<string, string> artifact in state.ArtifactHashes)
                if (!IsKnownArtifactHash(artifact.Key, artifact.Value))
                    return false;
            bool hasApprovalHash = !string.IsNullOrWhiteSpace(state.ApprovalHash);
            if (string.Equals(state.Status, "APPROVED", StringComparison.OrdinalIgnoreCase)
                && !hasApprovalHash)
                return false;
            if (hasApprovalHash
                && !string.Equals(state.Status, "APPROVED", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(state.Status, "NEEDS_REVIEW", StringComparison.OrdinalIgnoreCase))
                return false;
            return IsValidStatusStage(state.Status, state.Stage);
        }

        private static bool IsKnownArtifactHash(string key, string value)
        {
            if (key != "projectRoot" && key != "template" && key != "mapping"
                && key != "evidence" && key != "fieldValues")
                return false;
            if (string.IsNullOrWhiteSpace(value) || value.Length != 64)
                return false;
            foreach (char character in value)
                if (!Uri.IsHexDigit(character))
                    return false;
            return true;
        }

        private static bool IsValidStatusStage(string status, string stage)
        {
            if (string.Equals(status, "RUNNING", StringComparison.OrdinalIgnoreCase))
                return stage == "ANALYZE_SYSTEM" || stage == "VALIDATE_MAPPING"
                    || stage == "VALIDATE_EVIDENCE" || stage == "GENERATE_DRAFT"
                    || stage == "VALIDATE_DRAFT";
            if (string.Equals(status, "WAITING_PROPOSALS", StringComparison.OrdinalIgnoreCase))
                return stage == "PREPARE_PROPOSALS";
            if (string.Equals(status, "WAITING_APPROVAL", StringComparison.OrdinalIgnoreCase))
                return stage == "WAITING_FOR_HUMAN_APPROVAL";
            if (string.Equals(status, "APPROVED", StringComparison.OrdinalIgnoreCase))
                return stage == "APPROVED";
            if (string.Equals(status, "COMPLETED", StringComparison.OrdinalIgnoreCase))
                return stage == "COMPLETE";
            if (string.Equals(status, "NEEDS_REVIEW", StringComparison.OrdinalIgnoreCase))
                return stage == "HUMAN_REVIEW";
            if (string.Equals(status, "FAILED", StringComparison.OrdinalIgnoreCase))
                return stage == "ANALYSIS_FAILED" || stage == "MAPPING_INVALID"
                    || stage == "ANALYSIS_INCOMPLETE"
                    || stage == "EVIDENCE_INVALID" || stage == "INVALID_STATE"
                    || stage == "STALE_TARGET"
                    || stage == "STALE_RESUME" || stage == "APPROVAL_INVALID"
                    || stage == "RESUME_STOPPED" || stage == "GENERATION_FAILED"
                    || stage == "GENERATION_INCOMPLETE" || stage == "VALIDATION_INVALID"
                    || stage == "SUPPORTED_CORRECTION_UNAVAILABLE"
                    || stage == "VALIDATION_FAILED";
            return false;
        }

        private static bool ValidateStatePaths(WorkflowState state, string statePath)
        {
            try
            {
                string root = Path.GetFullPath(state.ProjectRoot);
                string template = Path.GetFullPath(state.Template);
                string mapping = Path.GetFullPath(state.Mapping);
                string output = Path.GetFullPath(state.OutputDirectory);
                string expectedState = Path.Combine(output, "workflow-state.json");
                if (!PathsEqual(statePath, expectedState)
                    || IsSameOrChild(output, root)
                    || IsSameOrChild(output, Path.GetDirectoryName(template)))
                    return false;

                EnsureSafeLocalPath(root, true, true);
                EnsureSafeLocalPath(template, false, true);
                EnsureSafeLocalPath(mapping, false, true);
                EnsureSafeLocalPath(output, true, true);
                EnsureSafeLocalPath(statePath, false, true);

                string expectedEvidence = Path.Combine(output, "system-evidence", "system-evidence.json");
                EnsureSafeLocalPath(expectedEvidence, false, state.ArtifactHashes.ContainsKey("evidence"));
                if (!PathsEqual(state.Evidence, expectedEvidence)
                    || state.ArtifactHashes.ContainsKey("evidence")
                    && !File.Exists(expectedEvidence))
                    return false;

                if (string.IsNullOrWhiteSpace(state.FieldValues))
                {
                    if (state.ArtifactHashes.ContainsKey("fieldValues"))
                        return false;
                }
                else
                {
                    string expectedValues = Path.Combine(output, "field-proposals.json");
                    if (!PathsEqual(state.FieldValues, expectedValues)
                        || !state.ArtifactHashes.ContainsKey("fieldValues"))
                        return false;
                    EnsureSafeLocalPath(state.FieldValues, false, true);
                }

                if (!string.IsNullOrWhiteSpace(state.GeneratedWorkbook))
                    EnsureOutputChild(state.GeneratedWorkbook, output, false, true);
                if (!string.IsNullOrWhiteSpace(state.GenerationReport))
                    EnsureOutputChild(state.GenerationReport, output, false, true);
                return true;
            }
            catch (Exception ex)
            {
                if (ex is ArgumentException || ex is IOException || ex is UnauthorizedAccessException
                    || ex is SecurityException)
                    return false;
                throw;
            }
        }

        private static bool ValidateStateArtifactsComplete(WorkflowState state)
        {
            return state.ArtifactHashes.ContainsKey("projectRoot")
                && state.ArtifactHashes.ContainsKey("template")
                && state.ArtifactHashes.ContainsKey("mapping")
                && state.ArtifactHashes.ContainsKey("evidence")
                && state.ArtifactHashes.ContainsKey("fieldValues");
        }

        private static void WriteJsonAtomically<T>(string finalPath, string tempPath, T value)
        {
            DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(T),
                new DataContractJsonSerializerSettings { MaxItemsInObjectGraph = 100000 });
            using (FileStream stream = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                serializer.WriteObject(stream, value);
                stream.Flush(true);
            }
            if (File.Exists(finalPath))
                File.Replace(tempPath, finalPath, null);
            else
                File.Move(tempPath, finalPath);
        }

        private static void SaveState(WorkflowState state)
        {
            EnsureSafeLocalPath(state.OutputDirectory, true, false);
            EnsureSafeLocalPath(GetStatePath(state), false, false);
            if (IsSameOrChild(state.OutputDirectory, state.ProjectRoot))
                throw new ArgumentException("Workflow state output must remain outside the target project.");
            Directory.CreateDirectory(state.OutputDirectory);
            string path = GetStatePath(state);
            string temp = path + ".tmp";
            DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(WorkflowState),
                new DataContractJsonSerializerSettings { MaxItemsInObjectGraph = 100000 });
            using (FileStream stream = new FileStream(temp, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                serializer.WriteObject(stream, state);
                stream.Flush(true);
            }
            if (File.Exists(path))
                File.Replace(temp, path, null);
            else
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

        private static string ComputeDirectoryHash(string root)
        {
            return SystemAnalyzer.ComputeProjectFingerprint(root);
        }

        private static bool PathsEqual(string left, string right)
        {
            if (string.IsNullOrWhiteSpace(left) || string.IsNullOrWhiteSpace(right))
                return false;
            return string.Equals(Path.GetFullPath(left), Path.GetFullPath(right),
                StringComparison.OrdinalIgnoreCase);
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
