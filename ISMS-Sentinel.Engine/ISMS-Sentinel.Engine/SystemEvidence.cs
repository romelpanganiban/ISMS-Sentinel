using System.Collections.Generic;
using System.Runtime.Serialization;

namespace ISMS_Sentinel.Engine
{
    [DataContract]
    internal sealed class SystemEvidenceDocument
    {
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
    }
}
