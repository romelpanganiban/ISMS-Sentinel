using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;

namespace ISMS_Sentinel.SystemAnalyzerTests
{
    [DataContract]
    internal sealed class AnalyzerResult
    {
        [DataMember(Name = "findings")]
        public List<AnalyzerFinding> Findings { get; set; }

        [DataMember(Name = "skippedPaths")]
        public List<AnalyzerSkippedPath> SkippedPaths { get; set; }

        [DataMember(Name = "coverage")]
        public AnalyzerCoverage Coverage { get; set; }
    }

    [DataContract]
    internal sealed class AnalyzerFinding
    {
        [DataMember(Name = "relativeFile")]
        public string RelativeFile { get; set; }

        [DataMember(Name = "lineStart")]
        public int LineStart { get; set; }

        [DataMember(Name = "lineEnd")]
        public int LineEnd { get; set; }

        [DataMember(Name = "findingType")]
        public string FindingType { get; set; }

        [DataMember(Name = "confidence")]
        public string Confidence { get; set; }

        [DataMember(Name = "status")]
        public string Status { get; set; }

        [DataMember(Name = "summary")]
        public string Summary { get; set; }

        [DataMember(Name = "observedValue")]
        public string ObservedValue { get; set; }
    }

    [DataContract]
    internal sealed class AnalyzerSkippedPath
    {
        [DataMember(Name = "relativeFile")]
        public string RelativeFile { get; set; }

        [DataMember(Name = "reason")]
        public string Reason { get; set; }
    }

    [DataContract]
    internal sealed class AnalyzerCoverage
    {
        [DataMember(Name = "filesScanned")]
        public int FilesScanned { get; set; }

        [DataMember(Name = "skippedPathCount")]
        public int SkippedPathCount { get; set; }

        [DataMember(Name = "scanLimitReached")]
        public bool ScanLimitReached { get; set; }

        [DataMember(Name = "findingsTruncated")]
        public bool FindingsTruncated { get; set; }

        [DataMember(Name = "skippedListTruncated")]
        public bool SkippedListTruncated { get; set; }

        [DataMember(Name = "standaloneConditionalBranchMatchesOmitted")]
        public int StandaloneConditionalBranchMatchesOmitted { get; set; }

        [DataMember(Name = "accessIncomplete")]
        public bool AccessIncomplete { get; set; }
    }

    internal static class Program
    {
        private const int SymbolicLinkFlagDirectory = 1;
        private const int SymbolicLinkFlagAllowUnprivilegedCreate = 2;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint = "CreateSymbolicLinkW")]
        private static extern bool CreateSymbolicLink(string linkPath, string targetPath, int flags);

        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length != 1 || !File.Exists(args[0]))
            {
                Console.Error.WriteLine("Usage: SystemAnalyzerTests.exe <engine-path>");
                return 2;
            }

            string testRoot = Path.Combine(Path.GetTempPath(), "isms-system-analyzer-tests-" + Guid.NewGuid().ToString("N"));
            string projectRoot = Path.Combine(testRoot, "project");
            string successOutput = Path.Combine(testRoot, "analysis");
            string outsideTarget = Path.Combine(testRoot, "outside");
            string linkPath = Path.Combine(projectRoot, "linked");
            FileStream lockedFile = null;
            try
            {
                CreateSyntheticProject(projectRoot, outsideTarget);
                CreateDirectoryLink(linkPath, outsideTarget);
                Dictionary<string, string> before = Snapshot(projectRoot);
                lockedFile = new FileStream(Path.Combine(projectRoot, "src", "locked.cs"), FileMode.Open, FileAccess.Read, FileShare.None);

                RunExpectSuccess(args[0], projectRoot, successOutput);
                lockedFile.Dispose();
                lockedFile = null;

                AnalyzerResult result = ReadResult(Path.Combine(successOutput, "system-evidence.json"));
                AssertFinding(result, "C#", "language", "inferred");
                AssertFinding(result, "SQL", "language", "inferred");
                AssertFinding(result, "JavaScript", "language", "inferred");
                AssertFinding(result, "Project manifest", "project_manifest", "observed");
                AssertFinding(result, "ASP.NET Core", "framework_indicator", "observed");
                AssertFinding(result, "Directory boundary", "module_directory", "inferred");
                AssertFinding(result, "SQL Server client", "database_provider_indicator", "observed");
                AssertFinding(result, "API route declaration", "api_route_indicator", "observed");
                AssertFinding(result, "Authentication or authorization API", "authentication_authorization_indicator", "observed");
                AssertFinding(result, "Logging API", "logging_indicator", "observed");
                AssertFinding(result, "Error-handling API", "error_handling_indicator", "observed");
                AssertFinding(result, "Target framework metadata", "target_framework", "observed");
                AssertObservedValue(result, "target_framework", "net8.0");
                AssertFinding(result, "Project dependency declaration", "package_reference", "observed");
                AssertFinding(result, "Controller declaration", "controller_definition", "observed");
                AssertFinding(result, "Service declaration", "service_definition", "observed");
                AssertFinding(result, "Conditional control-flow syntax", "conditional_branch", "observed");
                AssertFinding(result, "Input-validation API", "input_validation_indicator", "observed");
                AssertFinding(result, "Authorization declaration", "authorization_declaration", "observed");
                AssertFinding(result, "Database parameter API", "parameterized_sql_indicator", "observed");
                AssertFinding(result, "Database DDL statement", "database_ddl", "observed");
                AssertFinding(result, "database migration", "database_migration", "inferred");
                AssertFinding(result, "ORM model or context", "orm_model_indicator", "observed");
                AssertFinding(result, "relationship declaration", "entity_relationship_indicator", "observed");
                AssertSkipped(result, "sensitive_file_excluded");
                AssertSkipped(result, "file_size_limit");
                AssertSkipped(result, "generated_file");
                AssertSkipped(result, "unsupported_or_binary_file");
                AssertSkipped(result, "binary_content");
                AssertSkipped(result, "inaccessible_file");
                Assert(result.Coverage.AccessIncomplete, "Inaccessible eligible input was not marked incomplete.");
                AssertSkipped(result, "reparse_point");
                Assert(!ContainsOutput(successOutput, "never-export-this-secret"), "Secret fixture content was written to output.");
                Assert(!ContainsOutput(successOutput, "using Microsoft.Data.SqlClient;"), "Raw source text was written to output.");
                Assert(!ContainsOutput(successOutput, "owner@example.com"), "Personal data in a relative path was written to output.");
                Assert(!ContainsOutput(successOutput, projectRoot), "Absolute project paths were written to output.");
                AssertLocation(result, "api_route_indicator", "web/routes.js");
                AssertNoFindingPath(result, "linked/Outside.cs");
                Assert(SnapshotsEqual(before, Snapshot(projectRoot)), "Analyzer changed the target project.");
                Console.WriteLine("PASS static evidence, language/framework/API/auth/database/logging/error indicators");
                Console.WriteLine("PASS secret exclusion, raw-snippet exclusion, skipped files, reparse-point handling, unchanged target");

                string nestedOutput = Path.Combine(projectRoot, "generated-output");
                RunExpectFailure(args[0], projectRoot, nestedOutput);
                Assert(!Directory.Exists(nestedOutput), "Analyzer created output inside the target.");
                Assert(SnapshotsEqual(before, Snapshot(projectRoot)), "Rejected output path changed the target project.");
                Console.WriteLine("PASS output path traversal rejection");

                TestUnknownStatus(args[0], testRoot);
                Console.WriteLine("PASS unknown status does not imply absence");

                TestFileCountLimit(args[0], testRoot);
                Console.WriteLine("PASS file-count limit");
                TestEvidenceGraphAtScanLimits(args[0], testRoot);
                Console.WriteLine("PASS bounded evidence JSON at finding and skip limits");
                TestRepresentativeBranches(args[0], testRoot);
                Console.WriteLine("PASS representative branches preserve provenance and related indicators");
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
                if (lockedFile != null)
                    lockedFile.Dispose();
                if (Directory.Exists(linkPath))
                    Directory.Delete(linkPath, false);
                if (Directory.Exists(testRoot))
                    Directory.Delete(testRoot, true);
            }
        }

        private static void CreateSyntheticProject(string projectRoot, string outsideTarget)
        {
            WriteFile(projectRoot, "Demo.csproj",
                "<Project><PropertyGroup><TargetFramework>net8.0</TargetFramework></PropertyGroup>\n" +
                "<ItemGroup><PackageReference Include=\"Microsoft.AspNetCore.Mvc\" /></ItemGroup></Project>");
            WriteFile(projectRoot, "src/DemoController.cs",
                "using Microsoft.Data.SqlClient;\n" +
                "using Microsoft.AspNetCore.Authorization;\n" +
                "using Microsoft.AspNetCore.Mvc;\n" +
                "using Microsoft.Extensions.Logging;\n" +
                "[Authorize]\n" +
                "[Required]\n" +
                "[Route(\"api/demo\")]\n" +
                "public sealed class DemoController : ControllerBase {\n" +
                "  private readonly ILogger logger;\n" +
                "  [HttpGet]\n" +
                "  public IActionResult Get() {\n" +
                "    if (ModelState.IsValid) { }\n" +
                "    if (input == null) return BadRequest();\n" +
                "    command.Parameters.Add(new SqlParameter(\"@id\", id));\n" +
                "    try { using (var connection = new SqlConnection()) { } }\n" +
                "    catch (Exception error) { logger.LogError(error, \"failure\"); throw; }\n" +
                "  }\n" +
                "}\n");
            WriteFile(projectRoot, "src/DemoService.cs",
                "public sealed class DemoService : IDemoService { }\n" +
                "public class DemoContext : DbContext { public DbSet<Example> Items { get; set; } }\n" +
                "modelBuilder.Entity<Example>().HasMany(x => x.Items).WithOne().HasForeignKey(x => x.Id);\n");
            WriteFile(projectRoot, "data/schema.sql", "CREATE TABLE Example (Id int NOT NULL);\n");
            WriteFile(projectRoot, "data/Migrations/InitialMigration.cs", "public class InitialMigration {}\n");
            WriteFile(projectRoot, "web/routes.js", "app.get('/api/demo', handler);\n");
            WriteFile(projectRoot, "appsettings.json", "{\"ApiKey\":\"never-export-this-secret\"}");
            WriteFile(projectRoot, "src/SecretFixture.cs", "public sealed class SecretFixture { private string ApiKey = \"never-export-this-secret\"; }\n");
            WriteFile(projectRoot, "src/owner@example.com.cs", "public sealed class ContactFixture {}\n");
            WriteFile(projectRoot, "src/Generated.g.cs", "public class GeneratedMarker {}\n");
            WriteFile(projectRoot, "payload.dll", "binary fixture");
            WriteFile(projectRoot, "src/DisguisedBinary.cs", "not\0source\n");
            WriteFile(projectRoot, "too-large.cs", new string('x', 1024 * 1024 + 1));
            WriteFile(projectRoot, "src/locked.cs", "public class LockedFixture {}\n");
            WriteFile(outsideTarget, "Outside.cs", "public class OutsideMarker {}\n");
        }

        private static void CreateDirectoryLink(string linkPath, string targetPath)
        {
            if (CreateSymbolicLink(linkPath, targetPath, SymbolicLinkFlagDirectory | SymbolicLinkFlagAllowUnprivilegedCreate))
                return;
            if (CreateSymbolicLink(linkPath, targetPath, SymbolicLinkFlagDirectory))
                return;
            throw new InvalidOperationException("The operating system did not permit creation of the reparse-point fixture.");
        }

        private static void WriteFile(string root, string relativePath, string content)
        {
            string path = Path.Combine(root, relativePath.Replace('/', Path.DirectorySeparatorChar));
            string directory = Path.GetDirectoryName(path);
            if (!Directory.Exists(directory))
                Directory.CreateDirectory(directory);
            File.WriteAllText(path, content, new UTF8Encoding(false));
        }

        private static void RunExpectSuccess(string enginePath, string projectRoot, string outputDirectory)
        {
            ProcessResult process = Run(enginePath, projectRoot, outputDirectory);
            if (process.ExitCode != 0)
                throw new InvalidOperationException("Expected analyzer success. " + process.Output);
            if (!File.Exists(Path.Combine(outputDirectory, "system-evidence.json"))
                || !File.Exists(Path.Combine(outputDirectory, "system-analysis.md")))
                throw new InvalidOperationException("Analyzer did not create both expected reports.");
        }

        private static void RunExpectFailure(string enginePath, string projectRoot, string outputDirectory)
        {
            ProcessResult process = Run(enginePath, projectRoot, outputDirectory);
            if (process.ExitCode == 0)
                throw new InvalidOperationException("Analyzer accepted an output path inside the target.");
        }

        private static ProcessResult Run(string enginePath, string projectRoot, string outputDirectory)
        {
            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = Path.GetFullPath(enginePath),
                Arguments = "analyze-system " + Quote(projectRoot) + " " + Quote(outputDirectory),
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
                return new ProcessResult
                {
                    ExitCode = process.ExitCode,
                    Output = standardOutput + standardError
                };
            }
        }

        private static void TestFileCountLimit(string enginePath, string testRoot)
        {
            string projectRoot = Path.Combine(testRoot, "count-limit-project");
            string outputDirectory = Path.Combine(testRoot, "count-limit-output");
            Directory.CreateDirectory(projectRoot);
            for (int i = 0; i <= 5000; i++)
                File.WriteAllText(Path.Combine(projectRoot, "Source" + i.ToString("D5") + ".cs"), string.Empty);

            RunExpectSuccess(enginePath, projectRoot, outputDirectory);
            AnalyzerResult result = ReadResult(Path.Combine(outputDirectory, "system-evidence.json"));
            Assert(result.Coverage.FilesScanned == 5000, "Analyzer did not enforce its file-count limit.");
            Assert(result.Coverage.ScanLimitReached, "Analyzer did not report its file-count limit.");
            AssertSkipped(result, "file_count_limit");
        }

        private static void TestEvidenceGraphAtScanLimits(string enginePath, string testRoot)
        {
            string project = Directory.CreateDirectory(Path.Combine(testRoot, "evidence-quota-project")).FullName;
            string output = Path.Combine(testRoot, "evidence-quota-output");
            for (int i = 0; i < 1001; i++)
                WriteFile(project, "Ignored" + i.ToString("D4") + ".bin", string.Empty);
            var source = new StringBuilder();
            for (int i = 0; i < 10001; i++)
                source.AppendLine("if (Validate()) { }");
            WriteFile(project, "src/Source.cs", source.ToString());

            RunExpectSuccess(enginePath, project, output);
            AnalyzerResult result = ReadResult(Path.Combine(output, "system-evidence.json"));
            Assert(result.Findings.Count == 10000 && result.Coverage.FindingsTruncated
                && result.Coverage.ScanLimitReached, "Finding limit or incomplete coverage was not preserved.");
            Assert(result.SkippedPaths.Count == 1000 && result.Coverage.SkippedPathCount == 1001
                && result.Coverage.SkippedListTruncated, "Skipped-path limit or coverage was not preserved.");
            AssertLocation(result, "conditional_branch", "src/Source.cs");
            Assert(result.Coverage.StandaloneConditionalBranchMatchesOmitted == 0,
                "Branches with validation indicators were sampled.");
        }

        private static void TestRepresentativeBranches(string enginePath, string testRoot)
        {
            string project = Path.Combine(testRoot, "representative-project");
            string output = Path.Combine(testRoot, "representative-output");
            var source = new StringBuilder();
            for (int i = 0; i < 10001; i++)
                source.AppendLine("if (true) { }");
            source.AppendLine("if (Validate()) { }");
            WriteFile(project, "web/ui.js", source.ToString());
            WriteFile(project, "web/second.js", "if (true) { }");
            WriteFile(project, "web/late.js", "app.get('/example', handler);");
            RunExpectSuccess(enginePath, project, output);
            AnalyzerResult result = ReadResult(Path.Combine(output, "system-evidence.json"));
            Assert(!result.Coverage.ScanLimitReached && !result.Coverage.FindingsTruncated
                && result.Coverage.FilesScanned == 3
                && result.Coverage.StandaloneConditionalBranchMatchesOmitted == 9993,
                "Representative evidence did not preserve full inspection or count omitted lines.");
            var lines = result.Findings.FindAll(f => f.FindingType == "conditional_branch" && f.RelativeFile == "web/ui.js")
                .ConvertAll(f => f.LineStart);
            Assert(string.Join(",", lines) == "1,2,3,4,5,6,7,8,10002",
                "Representative lines or the later co-occurring branch were lost.");
            AssertLocation(result, "conditional_branch", "web/second.js");
            AssertLocation(result, "input_validation_indicator", "web/ui.js");
            AssertLocation(result, "api_route_indicator", "web/late.js");
        }

        private static void TestUnknownStatus(string enginePath, string testRoot)
        {
            string projectRoot = Path.Combine(testRoot, "empty-project");
            string outputDirectory = Path.Combine(testRoot, "empty-project-analysis");
            Directory.CreateDirectory(projectRoot);
            RunExpectSuccess(enginePath, projectRoot, outputDirectory);
            AnalyzerResult result = ReadResult(Path.Combine(outputDirectory, "system-evidence.json"));
            AssertFinding(result, "not evidence of absence", "authentication_authorization_indicator", "unknown");
        }

        private static AnalyzerResult ReadResult(string path)
        {
            DataContractJsonSerializer serializer = new DataContractJsonSerializer(
                typeof(AnalyzerResult),
                new DataContractJsonSerializerSettings { MaxItemsInObjectGraph = 104000 });
            using (FileStream stream = File.OpenRead(path))
                return (AnalyzerResult)serializer.ReadObject(stream);
        }

        private static void AssertFinding(AnalyzerResult result, string summary, string type, string status)
        {
            foreach (AnalyzerFinding finding in result.Findings)
                if (finding.FindingType == type
                    && finding.Status == status
                    && finding.Summary.IndexOf(summary, StringComparison.OrdinalIgnoreCase) >= 0)
                    return;
            throw new InvalidOperationException("Expected evidence finding was not present: " + type);
        }

        private static void AssertObservedValue(AnalyzerResult result, string type, string expected)
        {
            foreach (AnalyzerFinding finding in result.Findings)
                if (finding.FindingType == type && finding.ObservedValue == expected)
                    return;
            throw new InvalidOperationException("Expected safe observed metadata was not present: " + type);
        }

        private static void AssertSkipped(AnalyzerResult result, string reason)
        {
            if (result.SkippedPaths == null)
                throw new InvalidOperationException("Skipped-path report was missing.");
            foreach (AnalyzerSkippedPath skipped in result.SkippedPaths)
                if (skipped.Reason == reason)
                    return;
            throw new InvalidOperationException("Expected skipped-file reason was not present: " + reason);
        }

        private static void AssertLocation(AnalyzerResult result, string findingType, string relativeFile)
        {
            foreach (AnalyzerFinding finding in result.Findings)
                if (finding.FindingType == findingType
                    && finding.RelativeFile == relativeFile
                    && finding.LineStart > 0
                    && finding.LineEnd >= finding.LineStart)
                    return;
            throw new InvalidOperationException("Finding did not include a relative path and valid line range: " + findingType);
        }

        private static void AssertNoFindingPath(AnalyzerResult result, string relativeFile)
        {
            foreach (AnalyzerFinding finding in result.Findings)
                if (finding.RelativeFile == relativeFile)
                    throw new InvalidOperationException("Analyzer followed a reparse point.");
        }

        private static Dictionary<string, string> Snapshot(string root)
        {
            Dictionary<string, string> snapshot = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            Stack<string> directories = new Stack<string>();
            directories.Push(root);
            while (directories.Count > 0)
            {
                string current = directories.Pop();
                foreach (string directory in Directory.GetDirectories(current))
                {
                    if ((File.GetAttributes(directory) & FileAttributes.ReparsePoint) == 0)
                        directories.Push(directory);
                }
                foreach (string file in Directory.GetFiles(current))
                {
                    if ((File.GetAttributes(file) & FileAttributes.ReparsePoint) == 0)
                    {
                        string relative = file.Substring(root.Length).TrimStart(Path.DirectorySeparatorChar);
                        snapshot.Add(relative, ComputeSha256(file));
                    }
                }
            }
            return snapshot;
        }

        private static bool SnapshotsEqual(Dictionary<string, string> left, Dictionary<string, string> right)
        {
            if (left.Count != right.Count)
                return false;
            foreach (KeyValuePair<string, string> entry in left)
            {
                string value;
                if (!right.TryGetValue(entry.Key, out value) || value != entry.Value)
                    return false;
            }
            return true;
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

        private static bool ContainsOutput(string directory, string value)
        {
            return File.ReadAllText(Path.Combine(directory, "system-evidence.json")).Contains(value)
                || File.ReadAllText(Path.Combine(directory, "system-analysis.md")).Contains(value);
        }

        private static void Assert(bool condition, string message)
        {
            if (!condition)
                throw new InvalidOperationException(message);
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
