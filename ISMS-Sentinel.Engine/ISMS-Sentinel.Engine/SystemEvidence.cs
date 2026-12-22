using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;

namespace ISMS_Sentinel.Engine
{
    [DataContract]
    internal sealed class SystemEvidenceDocument
    {
        internal const int MaximumFindings = 10000;
        internal const int MaximumSkippedRecords = 1000;

        // Each entry consumes one collection item plus its data members; reserve 128 items for the envelope and coverage.
        private const int MaximumJsonItems = MaximumFindings * (1 + 9) + MaximumSkippedRecords * (1 + 2) + 128;

        internal static DataContractJsonSerializer CreateSerializer()
        {
            return new DataContractJsonSerializer(typeof(SystemEvidenceDocument),
                new DataContractJsonSerializerSettings { MaxItemsInObjectGraph = MaximumJsonItems });
        }

        internal static SystemEvidenceDocument Read(string path)
        {
            using (FileStream stream = File.OpenRead(path))
                return (SystemEvidenceDocument)CreateSerializer().ReadObject(stream);
        }

        [DataMember(Name = "schemaVersion", Order = 1)]
        public int SchemaVersion { get; set; }

        [DataMember(Name = "analyzedAtUtc", Order = 2)]
        public string AnalyzedAtUtc { get; set; }

        [DataMember(Name = "findings", Order = 3)]
        public List<SystemEvidenceFinding> Findings { get; set; }

        [DataMember(Name = "skippedPaths", Order = 4)]
        public List<SystemEvidenceSkippedPath> SkippedPaths { get; set; }

        [DataMember(Name = "coverage", Order = 5)]
        public SystemEvidenceCoverage Coverage { get; set; }
    }

    [DataContract]
    internal sealed class SystemEvidenceFinding
    {
        [DataMember(Name = "evidenceId", Order = 1)]
        public string EvidenceId { get; set; }

        [DataMember(Name = "relativeFile", Order = 1)]
        public string RelativeFile { get; set; }

        [DataMember(Name = "lineStart", Order = 2)]
        public int LineStart { get; set; }

        [DataMember(Name = "lineEnd", Order = 3)]
        public int LineEnd { get; set; }

        [DataMember(Name = "findingType", Order = 4)]
        public string FindingType { get; set; }

        [DataMember(Name = "confidence", Order = 5)]
        public string Confidence { get; set; }

        [DataMember(Name = "status", Order = 6)]
        public string Status { get; set; }

        [DataMember(Name = "summary", Order = 7)]
        public string Summary { get; set; }

        [DataMember(Name = "observedValue", Order = 8)]
        public string ObservedValue { get; set; }
    }

    [DataContract]
    internal sealed class SystemEvidenceSkippedPath
    {
        [DataMember(Name = "relativeFile", Order = 1)]
        public string RelativeFile { get; set; }

        [DataMember(Name = "reason", Order = 2)]
        public string Reason { get; set; }
    }

    [DataContract]
    internal sealed class SystemEvidenceCoverage
    {
        [DataMember(Name = "filesScanned", Order = 1)]
        public int FilesScanned { get; set; }

        [DataMember(Name = "bytesScanned", Order = 2)]
        public long BytesScanned { get; set; }

        [DataMember(Name = "linesScanned", Order = 3)]
        public long LinesScanned { get; set; }

        [DataMember(Name = "skippedPathCount", Order = 4)]
        public int SkippedPathCount { get; set; }

        [DataMember(Name = "skippedListTruncated", Order = 5)]
        public bool SkippedListTruncated { get; set; }

        [DataMember(Name = "scanLimitReached", Order = 6)]
        public bool ScanLimitReached { get; set; }

        [DataMember(Name = "findingsTruncated", Order = 7)]
        public bool FindingsTruncated { get; set; }

        [DataMember(Name = "limitations", Order = 8)]
        public List<string> Limitations { get; set; }

        [DataMember(Name = "standaloneConditionalBranchMatchesOmitted", Order = 9)]
        public int StandaloneConditionalBranchMatchesOmitted { get; set; }

        [DataMember(Name = "accessIncomplete", Order = 10)]
        public bool AccessIncomplete { get; set; }

        [DataMember(Name = "eligibleFileSizeLimitReached", Order = 11)]
        public bool EligibleFileSizeLimitReached { get; set; }
    }

    internal static class SystemEvidenceValidation
    {
        private const int MaximumEvidenceFileBytes = 1024 * 1024;
        private static readonly Regex EvidenceIdPattern = new Regex(@"^EV-\d{6}$", RegexOptions.Compiled);
        public static bool Validate(SystemEvidenceDocument evidence, string projectRoot, out string error)
        {
            error = null;
            if (evidence == null || evidence.Findings == null)
            {
                error = "Evidence document has no findings array.";
                return false;
            }

            string root = null;
            if (!string.IsNullOrWhiteSpace(projectRoot))
                root = Path.GetFullPath(projectRoot);
            Dictionary<string, List<string>> sourceLines =
                new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (SystemEvidenceFinding finding in evidence.Findings)
            {
                if (finding == null || string.IsNullOrWhiteSpace(finding.EvidenceId)
                    || !EvidenceIdPattern.IsMatch(finding.EvidenceId)
                    || !ids.Add(finding.EvidenceId))
                {
                    error = "Evidence IDs must be unique and use the EV-###### form.";
                    return false;
                }
                if (string.IsNullOrWhiteSpace(finding.FindingType)
                    || string.IsNullOrWhiteSpace(finding.Confidence)
                    || string.IsNullOrWhiteSpace(finding.Status)
                    || string.IsNullOrWhiteSpace(finding.Summary)
                    || finding.Summary.Length > 512
                    || finding.Summary.IndexOf('\r') >= 0
                    || finding.Summary.IndexOf('\n') >= 0
                    || finding.LineStart < 0
                    || finding.LineEnd < finding.LineStart)
                {
                    error = "Evidence finding metadata or line range is invalid.";
                    return false;
                }
                if (finding.ObservedValue != null
                    && (!string.Equals(finding.FindingType, "target_framework", StringComparison.Ordinal)
                        || finding.ObservedValue.Length > 128
                        || !Regex.IsMatch(finding.ObservedValue, @"^[A-Za-z0-9._;,-]+$", RegexOptions.CultureInvariant)))
                {
                    error = "Evidence contains an unsupported observed value.";
                    return false;
                }

                if (string.Equals(finding.RelativeFile, "(project)", StringComparison.Ordinal))
                {
                    if (finding.LineStart != 0 || finding.LineEnd != 0)
                    {
                        error = "Project-level unknown evidence must not declare source line numbers.";
                        return false;
                    }
                    continue;
                }

                string relative = finding.RelativeFile == null ? string.Empty : finding.RelativeFile.Replace('\\', '/');
                if (!IsSafeRelativePath(relative))
                {
                    error = "Evidence source path must be a safe project-relative path.";
                    return false;
                }
                if (root == null)
                    continue;

                string fullPath = Path.GetFullPath(Path.Combine(root,
                    relative.Replace('/', Path.DirectorySeparatorChar)));
                if (!IsSameOrChild(fullPath, root))
                {
                    error = "Evidence source resolves outside the selected project.";
                    return false;
                }

                bool directoryEntry = relative.EndsWith("/", StringComparison.Ordinal);
                if (!SystemAnalyzer.IsEvidencePathEligible(relative))
                {
                    error = "Evidence cannot refer to an excluded or sensitive-named path.";
                    return false;
                }
                string checkedPath = directoryEntry ? fullPath.TrimEnd(Path.DirectorySeparatorChar) : fullPath;
                if (directoryEntry)
                {
                    if (!Directory.Exists(checkedPath)
                        || (File.GetAttributes(checkedPath) & FileAttributes.ReparsePoint) != 0
                        || finding.LineStart != 0 || finding.LineEnd != 0
                        || !SystemAnalyzer.IsEvidenceFileType(finding.FindingType, relative))
                    {
                        error = "Directory evidence must identify an existing non-reparse project directory.";
                        return false;
                    }
                    continue;
                }

                if (!File.Exists(fullPath))
                {
                    error = "Evidence source file does not exist in the selected project.";
                    return false;
                }
                if (!SystemAnalyzer.IsEvidenceSourceEligible(relative))
                {
                    error = "Evidence source file is excluded from static analysis.";
                    return false;
                }
                FileInfo info = new FileInfo(fullPath);
                if (info.Length > MaximumEvidenceFileBytes
                    || (File.GetAttributes(fullPath) & FileAttributes.ReparsePoint) != 0
                    || SystemAnalyzer.IsBinaryEvidenceFile(fullPath))
                {
                    error = "Evidence source file is oversized or a reparse point.";
                    return false;
                }

                List<string> lines;
                if (!sourceLines.TryGetValue(fullPath, out lines))
                {
                    EnsureNoReparsePath(fullPath, root);
                    lines = ReadLines(fullPath);
                    sourceLines.Add(fullPath, lines);
                }
                if (finding.LineStart == 0)
                {
                    if (finding.LineEnd != 0)
                    {
                        error = "File-level evidence must not declare a line range.";
                        return false;
                    }
                    if (!SystemAnalyzer.IsEvidenceFileType(finding.FindingType, relative))
                    {
                        error = "File-level evidence type does not match the cited source path.";
                        return false;
                    }
                }
                else if (finding.LineEnd != finding.LineStart || finding.LineStart > lines.Count
                    || !SystemAnalyzer.IsEvidenceLineType(finding.FindingType, lines[finding.LineStart - 1]))
                {
                    error = "Evidence type or line range does not match the cited source line.";
                    return false;
                }
            }
            return true;
        }

        public static bool IsRelevant(TemplateMappingField field, SystemEvidenceFinding finding)
        {
            if (field == null || finding == null
                || string.Equals(finding.Status, "unknown", StringComparison.OrdinalIgnoreCase))
                return false;

            string classification = field.Classification == null ? string.Empty : field.Classification.Trim();
            string label = field.Label == null ? string.Empty : field.Label.ToLowerInvariant();
            string type = finding.FindingType ?? string.Empty;

            if (string.Equals(classification, "SYSTEM_METADATA", StringComparison.OrdinalIgnoreCase))
            {
                if (label.Contains("name") || label.Contains("title"))
                    return IsOneOf(type, "project_manifest", "module_directory", "package_reference");
                if (label.Contains("framework") || label.Contains("version") || label.Contains("application type")
                    || label.Contains("technology") || label.Contains("language"))
                    return IsOneOf(type, "target_framework", "framework_indicator", "language",
                        "project_manifest", "package_reference");
                return IsOneOf(type, "project_manifest", "module_directory", "target_framework",
                    "framework_indicator", "language", "package_reference");
            }

            if (string.Equals(classification, "SYSTEM_ARCHITECTURE", StringComparison.OrdinalIgnoreCase))
                return IsOneOf(type, "project_manifest", "module_directory", "controller_definition",
                    "service_definition", "api_route_indicator", "database_provider_indicator",
                    "orm_model_indicator", "entity_relationship_indicator");

            if (string.Equals(classification, "SYSTEM_DATABASE", StringComparison.OrdinalIgnoreCase))
                return IsOneOf(type, "database_provider_indicator", "database_ddl",
                    "database_migration", "orm_model_indicator", "entity_relationship_indicator",
                    "parameterized_sql_indicator");

            if (string.Equals(classification, "SYSTEM_PROCESS", StringComparison.OrdinalIgnoreCase))
                return IsOneOf(type, "api_route_indicator", "controller_definition", "service_definition",
                    "conditional_branch", "input_validation_indicator", "error_handling_indicator");

            if (string.Equals(classification, "OBSERVED_INPUT_VALIDATION", StringComparison.OrdinalIgnoreCase))
                return string.Equals(finding.Status, "observed", StringComparison.OrdinalIgnoreCase)
                    && IsOneOf(type, "input_validation_indicator");

            return false;
        }

        public static bool AreRelevant(TemplateMappingField field, List<string> evidenceIds,
            SystemEvidenceDocument evidence)
        {
            if (field == null || evidenceIds == null || evidenceIds.Count == 0
                || evidence == null || evidence.Findings == null)
                return false;

            Dictionary<string, SystemEvidenceFinding> findings =
                new Dictionary<string, SystemEvidenceFinding>(StringComparer.OrdinalIgnoreCase);
            foreach (SystemEvidenceFinding finding in evidence.Findings)
                if (finding != null && !string.IsNullOrWhiteSpace(finding.EvidenceId))
                    findings[finding.EvidenceId.Trim()] = finding;

            foreach (string evidenceId in evidenceIds)
            {
                SystemEvidenceFinding finding;
                if (string.IsNullOrWhiteSpace(evidenceId)
                    || !findings.TryGetValue(evidenceId.Trim(), out finding)
                    || !IsRelevant(field, finding))
                    return false;
            }
            return true;
        }

        public static bool IsHumanInput(IsmsFieldValue value)
        {
            return value != null
                && string.Equals(value.SourceType, "human_input", StringComparison.OrdinalIgnoreCase);
        }

        public static bool IsValidHumanInput(TemplateMappingField field, IsmsFieldValue value)
        {
            return field != null && value != null
                && string.Equals(field.Classification, "MANUAL_INPUT", StringComparison.OrdinalIgnoreCase)
                && field.RequiresApproval
                && value.EvidenceIds != null && value.EvidenceIds.Count == 0
                && (string.Equals(value.ReviewStatus, "pending_review", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(value.ReviewStatus, "approved", StringComparison.OrdinalIgnoreCase));
        }

        public static bool HasValidEvidenceSource(TemplateMappingField field, IsmsFieldValue value,
            SystemEvidenceDocument evidence)
        {
            if (field != null && WorkbookDiagram.IsTarget(field) && IsHumanInput(value))
                return false;
            if (IsHumanInput(value))
                return IsValidHumanInput(field, value);
            if (!string.IsNullOrWhiteSpace(value == null ? null : value.SourceType)
                && !string.Equals(value.SourceType, "system_evidence", StringComparison.OrdinalIgnoreCase))
                return false;
            return value != null && AreRelevant(field, value.EvidenceIds, evidence)
                && (!WorkbookDiagram.IsTarget(field) || WorkbookDiagram.HasValidGraph(field, value));
        }

        private static bool IsOneOf(string value, params string[] choices)
        {
            foreach (string choice in choices)
                if (string.Equals(value, choice, StringComparison.OrdinalIgnoreCase))
                    return true;
            return false;
        }

        private static bool IsSafeRelativePath(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || Path.IsPathRooted(path)
                || path.IndexOf(':') >= 0 || path.IndexOf('\0') >= 0)
                return false;
            string trimmed = path.TrimEnd('/');
            string[] segments = trimmed.Split('/');
            foreach (string segment in segments)
                if (segment.Length == 0 || segment == "." || segment == "..")
                    return false;
            return true;
        }

        private static bool IsSameOrChild(string candidate, string parent)
        {
            string normalizedParent = Path.GetFullPath(parent)
                .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            string normalizedCandidate = Path.GetFullPath(candidate)
                .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            return string.Equals(normalizedCandidate, normalizedParent, StringComparison.OrdinalIgnoreCase)
                || normalizedCandidate.StartsWith(normalizedParent + Path.DirectorySeparatorChar,
                    StringComparison.OrdinalIgnoreCase);
        }

        private static List<string> ReadLines(string path)
        {
            List<string> lines = new List<string>();
            using (StreamReader reader = new StreamReader(path))
            {
                string line;
                while ((line = reader.ReadLine()) != null)
                    lines.Add(line);
            }
            return lines;
        }

        private static void EnsureNoReparsePath(string path, string root)
        {
            string current = path;
            while (!string.Equals(current, root, StringComparison.OrdinalIgnoreCase))
            {
                if ((File.GetAttributes(current) & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("Evidence source path includes a reparse point.");
                current = Path.GetDirectoryName(current);
                if (string.IsNullOrWhiteSpace(current) || !IsSameOrChild(current, root))
                    throw new IOException("Evidence source path escaped the selected project.");
            }
        }
    }
}
