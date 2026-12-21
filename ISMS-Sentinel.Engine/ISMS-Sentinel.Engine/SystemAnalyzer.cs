using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Diagnostics;

namespace ISMS_Sentinel.Engine
{
    internal static class SystemAnalyzer
    {
        private const int MaximumFiles = 5000;
        private const int MaximumDirectoryEntries = 25000;
        private const int MaximumFileBytes = 1024 * 1024;
        private const long MaximumTotalBytes = 25L * 1024L * 1024L;
        private const long MaximumFingerprintFileBytes = 16L * 1024L * 1024L;
        private const long MaximumFingerprintTotalBytes = 100L * 1024L * 1024L;
        private const int MaximumFingerprintMilliseconds = 120000;
        private const int MaximumFindings = SystemEvidenceDocument.MaximumFindings;
        private const int MaximumSkippedRecords = SystemEvidenceDocument.MaximumSkippedRecords;
        private const int RepresentativeBranchesPerFile = 8;

        private static readonly HashSet<string> ExcludedDirectories = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".git", ".vs", "bin", "obj", "node_modules", "vendor", ".venv", "venv",
            "outputs", "reports", "evidence", "logs", "temp", "coverage", "dist", "build"
        };

        private static readonly HashSet<string> TextExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".c", ".cc", ".cpp", ".cs", ".cshtml", ".csproj", ".css", ".go", ".gradle",
            ".h", ".hpp", ".html", ".java", ".js", ".json", ".jsx", ".kt", ".md", ".php",
            ".py", ".rb", ".rs", ".scala", ".sql", ".swift", ".toml", ".ts", ".tsx",
            ".txt", ".xml", ".yaml", ".yml", ".props", ".targets", ".sln"
        };

        private static readonly Regex SensitiveLine = new Regex(
            @"(?i)(password|passwd|pwd|connectionstring|api[_-]?key|client[_-]?secret|access[_-]?token|refresh[_-]?token|authorization|bearer|secret|credential|token)\s*[:=]",
            RegexOptions.Compiled);
        private static readonly Regex[] FrameworkIndicators =
        {
            new Regex(@"(?i)(Microsoft\.AspNetCore|ASP\.NET)", RegexOptions.Compiled),
            new Regex(@"(?i)(Microsoft\.EntityFrameworkCore|EntityFrameworkCore|Entity Framework)", RegexOptions.Compiled),
            new Regex(@"(?i)(\bTargetFrameworks?\b|\.NETCoreApp|\.NETFramework)", RegexOptions.Compiled),
            new Regex(@"(?i)\bDjango\b", RegexOptions.Compiled),
            new Regex(@"(?i)\bFlask\b", RegexOptions.Compiled),
            new Regex(@"(?i)\bFastAPI\b", RegexOptions.Compiled),
            new Regex(@"(?i)\bExpress\b", RegexOptions.Compiled),
            new Regex(@"(?i)\bNestJS\b", RegexOptions.Compiled),
            new Regex(@"(?i)\bReact\b", RegexOptions.Compiled),
            new Regex(@"(?i)\bVue\b", RegexOptions.Compiled),
            new Regex(@"(?i)\bAngular\b", RegexOptions.Compiled),
            new Regex(@"(?i)\bSpring(Boot|Framework)?\b", RegexOptions.Compiled),
            new Regex(@"(?i)\bRails\b", RegexOptions.Compiled),
            new Regex(@"(?i)\bLaravel\b", RegexOptions.Compiled),
            new Regex(@"(?i)\bGin\b", RegexOptions.Compiled),
            new Regex(@"(?i)\bEcho\b", RegexOptions.Compiled)
        };
        private static readonly string[] FrameworkNames =
        {
            "ASP.NET Core", "Entity Framework", ".NET target framework", "Django", "Flask",
            "FastAPI", "Express", "NestJS", "React", "Vue", "Angular", "Spring",
            "Ruby on Rails", "Laravel", "Gin", "Echo"
        };
        private static readonly Regex[] DatabaseIndicators =
        {
            new Regex(@"(?i)(SqlConnection|SqlCommand|SqlClient|Microsoft\.Data\.SqlClient|System\.Data\.SqlClient)", RegexOptions.Compiled),
            new Regex(@"(?i)\bNpgsql(Connection)?\b", RegexOptions.Compiled),
            new Regex(@"(?i)(MySql(Connection|Command)?|MySql\.Data|Pomelo)", RegexOptions.Compiled),
            new Regex(@"(?i)(Sqlite(Connection|Command)?|Microsoft\.Data\.Sqlite)", RegexOptions.Compiled),
            new Regex(@"(?i)\bMongoClient\b", RegexOptions.Compiled),
            new Regex(@"(?i)\bDynamoDb\b", RegexOptions.Compiled),
            new Regex(@"(?i)(JdbcTemplate|java\.sql)", RegexOptions.Compiled),
            new Regex(@"(?i)(\bpsycopg\b|\bsqlalchemy\b)", RegexOptions.Compiled),
            new Regex(@"(?i)\bCREATE\s+TABLE\b", RegexOptions.Compiled)
        };
        private static readonly string[] DatabaseNames =
        {
            "SQL Server client", "PostgreSQL provider", "MySQL provider", "SQLite provider",
            "MongoDB client", "DynamoDB client", "JDBC", "Python SQL provider", "SQL DDL"
        };
        private static readonly Regex ApiIndicator = new Regex(
            @"(?i)(\[\s*(Http(Get|Post|Put|Delete|Patch)|Route)\b|Map(Get|Post|Put|Delete|Patch)\s*\(|\b(app|router)\.(get|post|put|delete|patch)\s*\(|@app\.route\s*\()",
            RegexOptions.Compiled);
        private static readonly Regex AuthenticationIndicator = new Regex(
            @"(?i)(\[\s*Authorize\b|AddAuthentication\s*\(|UseAuthentication\s*\(|UseAuthorization\s*\(|JwtBearer|IAuthentication|User\.Identity)",
            RegexOptions.Compiled);
        private static readonly Regex LoggingIndicator = new Regex(
            @"(?i)(ILogger\b|Log(Trace|Debug|Information|Warning|Error|Critical)\s*\(|\blogger\.)",
            RegexOptions.Compiled);
        private static readonly Regex ErrorHandlingIndicator = new Regex(
            @"(?i)(\btry\s*\{|catch\s*(\([^)]*\))?\s*\{|UseExceptionHandler\s*\(|ProblemDetails|ExceptionHandler)",
            RegexOptions.Compiled);
        private static readonly Regex TargetFrameworkDeclaration = new Regex(
            @"(?i)<TargetFrameworks?>\s*([^<\s]{1,128})\s*</TargetFrameworks?>",
            RegexOptions.Compiled);
        private static readonly Regex PackageReferenceIndicator = new Regex(
            @"(?i)<PackageReference\b|""dependencies""\s*:|""devDependencies""\s*:",
            RegexOptions.Compiled);
        private static readonly Regex ControllerDefinition = new Regex(
            @"(?i)\bclass\s+\w*Controller\b|\bControllerBase\b",
            RegexOptions.Compiled);
        private static readonly Regex ServiceDefinition = new Regex(
            @"(?i)\b(class|interface)\s+I?\w*Service\b|\bAdd(Scoped|Transient|Singleton)\s*<",
            RegexOptions.Compiled);
        private static readonly Regex ConditionalBranch = new Regex(
            @"(?i)\b(if|else\s+if|switch|case|when)\b|\?\s*[^:]+\s*:",
            RegexOptions.Compiled);
        private static readonly Regex InputValidationIndicator = new Regex(
            @"(?i)(ModelState\.IsValid|TryValidateModel|IValidatableObject|\[\s*(Required|Range|StringLength|RegularExpression|MinLength|MaxLength)\b|FluentValidation|Validate(Model|Async)?\s*\()",
            RegexOptions.Compiled);
        private static readonly Regex AuthorizationDeclaration = new Regex(
            @"(?i)(\[\s*(Authorize|AllowAnonymous)\b|RequireAuthorization\s*\(|AddAuthorization\s*\(|AuthorizationPolicy)",
            RegexOptions.Compiled);
        private static readonly Regex ParameterizedSqlIndicator = new Regex(
            @"(?i)(\b(SqlParameter|DbParameter|NpgsqlParameter|MySqlParameter|SqliteParameter)\b|\.Parameters\s*\.\s*Add(WithValue)?\s*\(|\baddWithValue\s*\()",
            RegexOptions.Compiled);
        private static readonly Regex DatabaseDdl = new Regex(
            @"(?i)\b(CREATE|ALTER|DROP)\s+(TABLE|INDEX|VIEW)\b",
            RegexOptions.Compiled);
        private static readonly Regex OrmModelIndicator = new Regex(
            @"(?i)(\bDbSet\s*<|\bDbContext\b|\bModelBuilder\.Entity\s*<|\[\s*Table\s*\()",
            RegexOptions.Compiled);
        private static readonly Regex EntityRelationshipIndicator = new Regex(
            @"(?i)(\bHas(One|Many)\s*<|\bWith(One|Many)\s*\(|\bHasForeignKey\s*<|\[\s*ForeignKey\s*\()",
            RegexOptions.Compiled);
        private static readonly Regex EmailInPath = new Regex(
            @"(?i)[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}",
            RegexOptions.Compiled);

        private static readonly Dictionary<string, string> Languages = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { ".c", "C" }, { ".cc", "C++" }, { ".cpp", "C++" }, { ".cs", "C#" },
            { ".go", "Go" }, { ".h", "C/C++" }, { ".hpp", "C++" }, { ".java", "Java" },
            { ".js", "JavaScript" }, { ".jsx", "JavaScript" }, { ".kt", "Kotlin" },
            { ".php", "PHP" }, { ".py", "Python" }, { ".rb", "Ruby" }, { ".rs", "Rust" },
            { ".scala", "Scala" }, { ".sql", "SQL" }, { ".swift", "Swift" }, { ".ts", "TypeScript" },
            { ".tsx", "TypeScript" }
        };

        public static int Run(string projectRoot, string outputDirectory)
        {
            if (string.IsNullOrWhiteSpace(projectRoot) || string.IsNullOrWhiteSpace(outputDirectory))
                throw new ArgumentException("Both project root and output directory are required.");

            string root = NormalizeDirectory(projectRoot);
            string output = NormalizeDirectory(outputDirectory);
            EnsureLocalPath(root);
            EnsureLocalPath(output);
            if (!Directory.Exists(root))
                throw new ArgumentException("Project root does not exist.");
            if (string.Equals(root, Path.GetPathRoot(root), StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("A project subdirectory is required; volume roots cannot be analyzed.");
            EnsureNoReparseAncestors(root);
            if (IsSameOrChild(output, root))
                throw new ArgumentException("Output directory must be outside the project root.");
            EnsureNoReparseAncestors(output);

            string jsonPath = Path.Combine(output, "system-evidence.json");
            string markdownPath = Path.Combine(output, "system-analysis.md");
            if (File.Exists(jsonPath) || File.Exists(markdownPath))
                throw new ArgumentException("Output files already exist; choose an empty output location.");

            Directory.CreateDirectory(output);
            EnsureNoReparseAncestors(output);

            SystemEvidenceDocument document = new SystemEvidenceDocument
            {
                SchemaVersion = 1,
                AnalyzedAtUtc = DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture),
                Findings = new List<SystemEvidenceFinding>(),
                SkippedPaths = new List<SystemEvidenceSkippedPath>(),
                Coverage = new SystemEvidenceCoverage
                {
                    Limitations = new List<string>
                    {
                        "Static pattern inspection only; target code was not executed.",
                        "Findings are source indicators, not verified runtime behavior or control effectiveness.",
                        "Sensitive, generated, binary, oversized, and inaccessible files are excluded as reported."
                    }
                }
            };

            ScanProject(root, document);
            AddUnknownFindings(document);
            WriteOutputs(output, document);

            Console.WriteLine("Files scanned: " + document.Coverage.FilesScanned);
            Console.WriteLine("Evidence findings: " + document.Findings.Count);
            Console.WriteLine("Skipped paths: " + document.Coverage.SkippedPathCount);
            Console.WriteLine("Scan limit reached: " + document.Coverage.ScanLimitReached);
            string status = document.Coverage.ScanLimitReached || document.Coverage.AccessIncomplete
                || document.Coverage.EligibleFileSizeLimitReached
                ? "READY - INCOMPLETE COVERAGE"
                : document.Coverage.SkippedPathCount > 0 ? "READY - REVIEW SKIPPED PATHS" : "READY";
            Console.WriteLine("Status: " + status);
            return 0;
        }

        internal static string ComputeProjectFingerprint(string projectRoot)
        {
            string root = NormalizeDirectory(projectRoot);
            EnsureLocalPath(root);
            if (!Directory.Exists(root)
                || string.Equals(root, Path.GetPathRoot(root), StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("A local project subdirectory is required for fingerprinting.");
            EnsureNoReparseAncestors(root);

            string first = ComputeProjectFingerprintPass(root);
            string second = ComputeProjectFingerprintPass(root);
            if (!string.Equals(first, second, StringComparison.Ordinal))
                throw new IOException("Project changed while its fingerprint was being computed.");
            return first;
        }

        private static string ComputeProjectFingerprintPass(string root)
        {
            List<string> records = new List<string>();
            Stack<string> directories = new Stack<string>();
            directories.Push(root);
            int entryCount = 0;
            int fileCount = 0;
            long totalBytes = 0;
            Stopwatch stopwatch = Stopwatch.StartNew();

            while (directories.Count > 0)
            {
                string directory = directories.Pop();
                foreach (string path in Directory.EnumerateFileSystemEntries(directory))
                {
                    if (stopwatch.ElapsedMilliseconds > MaximumFingerprintMilliseconds)
                        throw new IOException("Project fingerprint time budget reached.");
                    if (++entryCount > MaximumDirectoryEntries)
                        throw new IOException("Project fingerprint entry limit reached.");

                    string relative = Path.GetFullPath(path).Substring(root.Length)
                        .TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                        .Replace(Path.DirectorySeparatorChar, '/');
                    FileAttributes attributes = File.GetAttributes(path);
                    if ((attributes & FileAttributes.ReparsePoint) != 0)
                    {
                        records.Add("reparse\n" + relative);
                        continue;
                    }

                    if ((attributes & FileAttributes.Directory) != 0)
                    {
                        string name = Path.GetFileName(path);
                        if (ExcludedDirectories.Contains(name) || IsSensitiveName(name))
                        {
                            records.Add("excluded-directory\n" + (IsSensitiveName(name) ? "[sensitive]" : relative));
                            continue;
                        }
                        records.Add("directory\n" + relative);
                        directories.Push(path);
                        continue;
                    }

                    string fileName = Path.GetFileName(path);
                    if (IsSensitiveName(fileName))
                    {
                        records.Add("sensitive-file-excluded");
                        continue;
                    }
                    if (IsGeneratedFile(fileName))
                    {
                        records.Add("generated-file\n" + relative);
                        continue;
                    }
                    if (!IsTextFile(fileName))
                    {
                        records.Add("unsupported-file\n" + relative);
                        continue;
                    }

                    FileInfo before = new FileInfo(path);
                    long length = before.Length;
                    if (length > MaximumFingerprintFileBytes)
                        throw new IOException("Project fingerprint file-size budget reached.");
                    if (fileCount >= MaximumFiles || totalBytes + length > MaximumFingerprintTotalBytes)
                        throw new IOException("Project fingerprint coverage budget reached.");

                    if (HasBinaryPrefix(path))
                    {
                        if (length > MaximumFileBytes)
                            throw new IOException("Project fingerprint oversized binary file limit reached.");
                        records.Add("binary-content\n" + relative);
                        continue;
                    }

                    DateTime lastWrite = before.LastWriteTimeUtc;
                    byte[] contentHash;
                    using (SHA256 fileHasher = SHA256.Create())
                    using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                        contentHash = fileHasher.ComputeHash(stream);

                    FileInfo after = new FileInfo(path);
                    after.Refresh();
                    if (!after.Exists || after.Length != length || after.LastWriteTimeUtc != lastWrite)
                        throw new IOException("Project file changed while its fingerprint was being computed.");

                    records.Add("text-file\n" + relative + "\n" + length.ToString(CultureInfo.InvariantCulture)
                        + "\n" + Convert.ToBase64String(contentHash));
                    fileCount++;
                    totalBytes += length;
                }
            }

            records.Sort(StringComparer.Ordinal);
            using (SHA256 hasher = SHA256.Create())
            {
                byte[] bytes = Encoding.UTF8.GetBytes(string.Join("\n", records));
                byte[] digest = hasher.ComputeHash(bytes);
                StringBuilder hex = new StringBuilder(digest.Length * 2);
                foreach (byte value in digest)
                    hex.Append(value.ToString("x2"));
                return hex.ToString();
            }
        }

        public static string SanitizeFailure(Exception exception)
        {
            if (exception is ArgumentException)
                return "Invalid analyzer input or output path.";
            if (exception is UnauthorizedAccessException || exception is SecurityException)
                return "Access denied while reading the selected project or writing output.";
            if (exception is IOException)
                return "I/O failure while scanning the project or writing output.";
            return "Analyzer failed (" + exception.GetType().Name + ").";
        }

        private static void ScanProject(string root, SystemEvidenceDocument document)
        {
            Stack<string> directories = new Stack<string>();
            HashSet<string> modules = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            directories.Push(root);
            int entryCount = 0;
            bool stop = false;

            while (directories.Count > 0 && !stop)
            {
                string directory = directories.Pop();
                IEnumerator<string> entries = null;
                try
                {
                    entries = Directory.EnumerateFileSystemEntries(directory).GetEnumerator();
                    while (entries.MoveNext())
                    {
                        string path = entries.Current;
                        entryCount++;
                        if (entryCount > MaximumDirectoryEntries)
                        {
                            AddSkipped(document, "(project)", "directory_entry_limit");
                            document.Coverage.ScanLimitReached = true;
                            stop = true;
                            break;
                        }

                        if (!ProcessEntry(root, path, directories, modules, document))
                        {
                            stop = true;
                            break;
                        }
                    }
                }
                catch (UnauthorizedAccessException)
                {
                    AddSkipped(document, RelativePath(root, directory), "inaccessible_directory");
                }
                catch (IOException)
                {
                    AddSkipped(document, RelativePath(root, directory), "inaccessible_directory");
                }
                catch (SecurityException)
                {
                    AddSkipped(document, RelativePath(root, directory), "inaccessible_directory");
                }
                finally
                {
                    if (entries != null)
                        entries.Dispose();
                }
            }

            document.Coverage.Limitations.Add("Files scanned: " + document.Coverage.FilesScanned + "; bytes scanned: " + document.Coverage.BytesScanned + ".");
            if (document.Coverage.ScanLimitReached)
                document.Coverage.Limitations.Add("A configured file, byte, entry, or finding limit was reached; results are incomplete.");
            if (document.Coverage.SkippedListTruncated)
                document.Coverage.Limitations.Add("The skipped-file list was capped at " + MaximumSkippedRecords + " entries.");
            if (document.Coverage.AccessIncomplete)
                document.Coverage.Limitations.Add("One or more inputs could not be accessed; results are incomplete.");
            if (document.Coverage.EligibleFileSizeLimitReached)
                document.Coverage.Limitations.Add("One or more otherwise eligible files exceeded the per-file scan limit; results are incomplete.");
            if (document.Coverage.StandaloneConditionalBranchMatchesOmitted > 0)
                document.Coverage.Limitations.Add("Only the first " + RepresentativeBranchesPerFile
                    + " standalone conditional matches per file are retained. Matches on lines with other indicators are retained; "
                    + "this is not a complete control-flow inventory. Omitted counts cover only inspected lines.");
        }

        private static bool ProcessEntry(
            string root,
            string path,
            Stack<string> directories,
            HashSet<string> modules,
            SystemEvidenceDocument document)
        {
            string relativePath = RelativePath(root, path);
            FileAttributes attributes;
            try
            {
                attributes = File.GetAttributes(path);
            }
            catch (UnauthorizedAccessException)
            {
                AddSkipped(document, relativePath, "inaccessible_path");
                return true;
            }
            catch (IOException)
            {
                AddSkipped(document, relativePath, "inaccessible_path");
                return true;
            }
            catch (SecurityException)
            {
                AddSkipped(document, relativePath, "inaccessible_path");
                return true;
            }

            if ((attributes & FileAttributes.ReparsePoint) != 0)
            {
                AddSkipped(document, relativePath, "reparse_point");
                return true;
            }

            if ((attributes & FileAttributes.Directory) != 0)
            {
                string directoryName = Path.GetFileName(path);
                if (ExcludedDirectories.Contains(directoryName) || IsSensitiveName(directoryName))
                {
                    AddSkipped(document, IsSensitiveName(directoryName) ? "(redacted)" : relativePath + "/", "excluded_directory");
                    return true;
                }

                if (relativePath.IndexOf('/') < 0 && modules.Add(directoryName))
                    AddFinding(document, relativePath + "/", 0, "module_directory", "low", "inferred", "Directory boundary observed; module role is unverified.");
                directories.Push(path);
                return true;
            }

            string fileName = Path.GetFileName(path);
            if (IsSensitiveName(fileName))
            {
                AddSkipped(document, "(redacted)", "sensitive_file_excluded");
                return true;
            }
            if (IsGeneratedFile(fileName))
            {
                AddSkipped(document, relativePath, "generated_file");
                return true;
            }
            if (!IsTextFile(fileName))
            {
                AddSkipped(document, relativePath, "unsupported_or_binary_file");
                return true;
            }

            long fileLength;
            try
            {
                fileLength = new FileInfo(path).Length;
            }
            catch (UnauthorizedAccessException)
            {
                AddSkipped(document, relativePath, "inaccessible_file");
                return true;
            }
            catch (IOException)
            {
                AddSkipped(document, relativePath, "inaccessible_file");
                return true;
            }
            catch (SecurityException)
            {
                AddSkipped(document, relativePath, "inaccessible_file");
                return true;
            }

            if (fileLength > MaximumFileBytes)
            {
                document.Coverage.EligibleFileSizeLimitReached = true;
                AddSkipped(document, relativePath, "file_size_limit");
                return true;
            }
            try
            {
                if (HasBinaryPrefix(path))
                {
                    AddSkipped(document, relativePath, "binary_content");
                    return true;
                }
            }
            catch (UnauthorizedAccessException)
            {
                AddSkipped(document, relativePath, "inaccessible_file");
                return true;
            }
            catch (IOException)
            {
                AddSkipped(document, relativePath, "inaccessible_file");
                return true;
            }
            catch (SecurityException)
            {
                AddSkipped(document, relativePath, "inaccessible_file");
                return true;
            }
            if (document.Coverage.FilesScanned >= MaximumFiles)
            {
                AddSkipped(document, relativePath, "file_count_limit");
                document.Coverage.ScanLimitReached = true;
                return false;
            }
            if (document.Coverage.BytesScanned + fileLength > MaximumTotalBytes)
            {
                AddSkipped(document, relativePath, "total_size_limit");
                document.Coverage.ScanLimitReached = true;
                return false;
            }

            try
            {
                AnalyzeFile(path, relativePath, fileLength, document);
            }
            catch (UnauthorizedAccessException)
            {
                AddSkipped(document, relativePath, "inaccessible_file");
            }
            catch (IOException)
            {
                AddSkipped(document, relativePath, "inaccessible_file");
            }
            catch (SecurityException)
            {
                AddSkipped(document, relativePath, "inaccessible_file");
            }
            return !document.Coverage.ScanLimitReached;
        }

        private static void AnalyzeFile(string path, string relativePath, long fileLength, SystemEvidenceDocument document)
        {
            string extension = Path.GetExtension(path);
            string language;
            bool hasLanguage = Languages.TryGetValue(extension, out language);
            bool manifest = IsManifestFile(Path.GetFileName(path));
            int lineNumber = 0;
            int standaloneBranches = 0;
            bool opened = false;
            using (StreamReader reader = new StreamReader(path, new UTF8Encoding(false, false), true))
            {
                opened = true;
                if (hasLanguage)
                    AddFinding(document, relativePath, 0, "language", "medium", "inferred", language + " source file identified by extension.");
                if (manifest)
                    AddFinding(document, relativePath, 0, "project_manifest", "high", "observed", "Project manifest file observed.");
                if (IsMigrationFile(relativePath))
                    AddFinding(document, relativePath, 0, "database_migration", "low", "inferred",
                        "File path indicates a database migration; execution and application are unverified.");

                string line;
                while ((line = reader.ReadLine()) != null)
                {
                    lineNumber++;
                    document.Coverage.LinesScanned++;
                    if (SensitiveLine.IsMatch(line))
                        continue;
                    int priorFindings = document.Findings.Count;
                    AnalyzeLine(line, relativePath, lineNumber, document);
                    if (!document.Coverage.FindingsTruncated && ConditionalBranch.IsMatch(line))
                    {
                        // Keep every branch that co-occurs with another indicator; only bare syntax is sampled.
                        if (document.Findings.Count != priorFindings || standaloneBranches++ < RepresentativeBranchesPerFile)
                            AddFinding(document, relativePath, lineNumber, "conditional_branch", "low", "observed",
                                "Conditional control-flow syntax observed; business purpose is unknown.");
                        else
                            document.Coverage.StandaloneConditionalBranchMatchesOmitted++;
                    }
                    if (document.Coverage.FindingsTruncated)
                        break;
                }
            }
            if (opened)
            {
                document.Coverage.FilesScanned++;
                document.Coverage.BytesScanned += fileLength;
            }
        }

        private static void AnalyzeLine(string line, string relativePath, int lineNumber, SystemEvidenceDocument document)
        {
            Match frameworkMatch = TargetFrameworkDeclaration.Match(line);
            if (frameworkMatch.Success)
            {
                string framework = frameworkMatch.Groups[1].Value;
                if (Regex.IsMatch(framework, @"^[A-Za-z0-9._;,-]{1,128}$", RegexOptions.CultureInvariant))
                    AddFinding(document, relativePath, lineNumber, "target_framework", "high", "observed",
                        "Target framework metadata observed.", framework);
            }
            AddMatch(PackageReferenceIndicator, line, document, relativePath, lineNumber,
                "package_reference", "medium", "observed", "Project dependency declaration observed; package identity and safety were not evaluated.");
            for (int i = 0; i < DatabaseIndicators.Length; i++)
                AddMatch(DatabaseIndicators[i], line, document, relativePath, lineNumber, "database_provider_indicator", "medium", "observed", "Database/provider indicator observed: " + DatabaseNames[i] + ".");
            AddMatch(ApiIndicator, line, document, relativePath, lineNumber, "api_route_indicator", "medium", "observed", "API route declaration indicator observed.");
            AddMatch(ControllerDefinition, line, document, relativePath, lineNumber,
                "controller_definition", "medium", "observed", "Controller declaration indicator observed; route behavior was not executed.");
            AddMatch(ServiceDefinition, line, document, relativePath, lineNumber,
                "service_definition", "medium", "observed", "Service declaration or registration indicator observed; runtime wiring was not verified.");
            AddMatch(InputValidationIndicator, line, document, relativePath, lineNumber,
                "input_validation_indicator", "medium", "observed", "Input-validation API or declaration observed; validation effectiveness was not verified.");
            AddMatch(AuthorizationDeclaration, line, document, relativePath, lineNumber,
                "authorization_declaration", "medium", "observed", "Authorization declaration indicator observed; enforcement and effectiveness were not verified.");
            AddMatch(AuthenticationIndicator, line, document, relativePath, lineNumber, "authentication_authorization_indicator", "medium", "observed", "Authentication or authorization API indicator observed; enforcement and effectiveness were not verified.");
            AddMatch(ParameterizedSqlIndicator, line, document, relativePath, lineNumber,
                "parameterized_sql_indicator", "medium", "observed", "Database parameter API indicator observed; query coverage and injection resistance were not verified.");
            AddMatch(DatabaseDdl, line, document, relativePath, lineNumber,
                "database_ddl", "medium", "observed", "Database DDL statement indicator observed; applied schema was not verified.");
            AddMatch(OrmModelIndicator, line, document, relativePath, lineNumber,
                "orm_model_indicator", "medium", "observed", "ORM model or context declaration observed; deployed schema was not verified.");
            AddMatch(EntityRelationshipIndicator, line, document, relativePath, lineNumber,
                "entity_relationship_indicator", "medium", "observed", "ORM or database relationship declaration observed; referential behavior was not verified.");
            AddMatch(LoggingIndicator, line, document, relativePath, lineNumber, "logging_indicator", "medium", "observed", "Logging API indicator observed.");
            AddMatch(ErrorHandlingIndicator, line, document, relativePath, lineNumber, "error_handling_indicator", "medium", "observed", "Error-handling API or syntax indicator observed; runtime behavior was not verified.");
            for (int i = 0; i < FrameworkIndicators.Length; i++)
                AddMatch(FrameworkIndicators[i], line, document, relativePath, lineNumber, "framework_indicator", "low", "observed", "Framework indicator observed: " + FrameworkNames[i] + ".");
        }

        internal static bool IsEvidenceFileType(string findingType, string relativePath)
        {
            string normalized = relativePath == null ? string.Empty : relativePath.Replace('\\', '/');
            string fileName = Path.GetFileName(normalized.TrimEnd('/'));
            if (string.Equals(findingType, "language", StringComparison.Ordinal))
                return Languages.ContainsKey(Path.GetExtension(fileName));
            if (string.Equals(findingType, "project_manifest", StringComparison.Ordinal))
                return IsManifestFile(fileName);
            if (string.Equals(findingType, "database_migration", StringComparison.Ordinal))
                return IsMigrationFile(normalized);
            return string.Equals(findingType, "module_directory", StringComparison.Ordinal)
                && normalized.EndsWith("/", StringComparison.Ordinal);
        }

        internal static bool IsEvidenceSourceEligible(string relativePath)
        {
            string fileName = Path.GetFileName(relativePath ?? string.Empty);
            return IsTextFile(fileName) && !IsGeneratedFile(fileName) && !IsSensitiveName(fileName);
        }

        internal static bool IsEvidencePathEligible(string relativePath)
        {
            string[] segments = (relativePath ?? string.Empty).Replace('\\', '/').TrimEnd('/').Split('/');
            foreach (string segment in segments)
                if (ExcludedDirectories.Contains(segment) || IsSensitiveName(segment))
                    return false;
            return true;
        }

        internal static bool IsBinaryEvidenceFile(string path)
        {
            return HasBinaryPrefix(path);
        }

        internal static bool IsEvidenceLineType(string findingType, string line)
        {
            if (string.Equals(findingType, "api_route_indicator", StringComparison.Ordinal))
                return ApiIndicator.IsMatch(line);
            if (string.Equals(findingType, "controller_definition", StringComparison.Ordinal))
                return ControllerDefinition.IsMatch(line);
            if (string.Equals(findingType, "service_definition", StringComparison.Ordinal))
                return ServiceDefinition.IsMatch(line);
            if (string.Equals(findingType, "conditional_branch", StringComparison.Ordinal))
                return ConditionalBranch.IsMatch(line);
            if (string.Equals(findingType, "input_validation_indicator", StringComparison.Ordinal))
                return InputValidationIndicator.IsMatch(line);
            if (string.Equals(findingType, "authorization_declaration", StringComparison.Ordinal))
                return AuthorizationDeclaration.IsMatch(line);
            if (string.Equals(findingType, "authentication_authorization_indicator", StringComparison.Ordinal))
                return AuthenticationIndicator.IsMatch(line);
            if (string.Equals(findingType, "parameterized_sql_indicator", StringComparison.Ordinal))
                return ParameterizedSqlIndicator.IsMatch(line);
            if (string.Equals(findingType, "database_ddl", StringComparison.Ordinal))
                return DatabaseDdl.IsMatch(line);
            if (string.Equals(findingType, "orm_model_indicator", StringComparison.Ordinal))
                return OrmModelIndicator.IsMatch(line);
            if (string.Equals(findingType, "entity_relationship_indicator", StringComparison.Ordinal))
                return EntityRelationshipIndicator.IsMatch(line);
            if (string.Equals(findingType, "logging_indicator", StringComparison.Ordinal))
                return LoggingIndicator.IsMatch(line);
            if (string.Equals(findingType, "error_handling_indicator", StringComparison.Ordinal))
                return ErrorHandlingIndicator.IsMatch(line);
            if (string.Equals(findingType, "target_framework", StringComparison.Ordinal))
                return TargetFrameworkDeclaration.IsMatch(line);
            if (string.Equals(findingType, "package_reference", StringComparison.Ordinal))
                return PackageReferenceIndicator.IsMatch(line);
            if (string.Equals(findingType, "database_provider_indicator", StringComparison.Ordinal))
            {
                foreach (Regex indicator in DatabaseIndicators)
                    if (indicator.IsMatch(line))
                        return true;
                return false;
            }
            if (string.Equals(findingType, "framework_indicator", StringComparison.Ordinal))
            {
                foreach (Regex indicator in FrameworkIndicators)
                    if (indicator.IsMatch(line))
                        return true;
            }
            return false;
        }

        private static void AddMatch(
            Regex pattern,
            string line,
            SystemEvidenceDocument document,
            string relativePath,
            int lineNumber,
            string findingType,
            string confidence,
            string status,
            string summary)
        {
            if (pattern.IsMatch(line))
                AddFinding(document, relativePath, lineNumber, findingType, confidence, status, summary);
        }

        private static void AddFinding(
            SystemEvidenceDocument document,
            string relativePath,
            int lineNumber,
            string findingType,
            string confidence,
            string status,
            string summary,
            string observedValue)
        {
            if (document.Findings.Count >= MaximumFindings)
            {
                document.Coverage.FindingsTruncated = true;
                document.Coverage.ScanLimitReached = true;
                return;
            }
            document.Findings.Add(new SystemEvidenceFinding
            {
                EvidenceId = "EV-" + (document.Findings.Count + 1).ToString("D6", CultureInfo.InvariantCulture),
                RelativeFile = relativePath,
                LineStart = lineNumber,
                LineEnd = lineNumber,
                FindingType = findingType,
                Confidence = confidence,
                Status = status,
                Summary = summary,
                ObservedValue = observedValue
            });
        }

        private static bool IsMigrationFile(string relativePath)
        {
            string normalized = relativePath.Replace('\\', '/');
            return normalized.StartsWith("Migrations/", StringComparison.OrdinalIgnoreCase)
                || normalized.IndexOf("/Migrations/", StringComparison.OrdinalIgnoreCase) >= 0
                || Regex.IsMatch(Path.GetFileName(normalized), @"(?i)(Migration|SchemaChange)\w*\.(cs|sql)$");
        }

        private static void AddUnknownFindings(SystemEvidenceDocument document)
        {
            string[] types =
            {
                "language", "project_manifest", "framework_indicator", "module_directory",
                "database_provider_indicator", "api_route_indicator",
                "authentication_authorization_indicator", "logging_indicator", "error_handling_indicator",
                "target_framework", "package_reference", "controller_definition", "service_definition",
                "conditional_branch", "input_validation_indicator", "authorization_declaration",
                "parameterized_sql_indicator", "database_ddl", "database_migration", "orm_model_indicator",
                "entity_relationship_indicator"
            };
            foreach (string type in types)
            {
                bool found = false;
                foreach (SystemEvidenceFinding finding in document.Findings)
                {
                    if (string.Equals(finding.FindingType, type, StringComparison.Ordinal))
                    {
                        found = true;
                        break;
                    }
                }
                if (!found)
                    AddFinding(document, "(project)", 0, type, "low", "unknown", "No indicator identified within scanned coverage; this is not evidence of absence.");
            }
        }

        private static void AddFinding(
            SystemEvidenceDocument document,
            string relativePath,
            int lineNumber,
            string findingType,
            string confidence,
            string status,
            string summary)
        {
            if (document.Findings.Count >= MaximumFindings)
            {
                document.Coverage.FindingsTruncated = true;
                document.Coverage.ScanLimitReached = true;
                return;
            }
            document.Findings.Add(new SystemEvidenceFinding
            {
                EvidenceId = "EV-" + (document.Findings.Count + 1).ToString("D6", CultureInfo.InvariantCulture),
                RelativeFile = relativePath,
                LineStart = lineNumber,
                LineEnd = lineNumber,
                FindingType = findingType,
                Confidence = confidence,
                Status = status,
                Summary = summary
            });
        }

        private static void AddSkipped(SystemEvidenceDocument document, string relativePath, string reason)
        {
            if (reason.StartsWith("inaccessible_", StringComparison.Ordinal))
                document.Coverage.AccessIncomplete = true;
            document.Coverage.SkippedPathCount++;
            if (document.SkippedPaths.Count >= MaximumSkippedRecords)
            {
                document.Coverage.SkippedListTruncated = true;
                return;
            }
            document.SkippedPaths.Add(new SystemEvidenceSkippedPath
            {
                RelativeFile = relativePath,
                Reason = reason
            });
        }

        private static void WriteOutputs(string outputDirectory, SystemEvidenceDocument document)
        {
            string jsonPath = Path.Combine(outputDirectory, "system-evidence.json");
            string markdownPath = Path.Combine(outputDirectory, "system-analysis.md");
            string token = Guid.NewGuid().ToString("N");
            string jsonTemp = jsonPath + "." + token + ".tmp";
            string markdownTemp = markdownPath + "." + token + ".tmp";
            bool jsonPublished = false;
            try
            {
                using (FileStream stream = new FileStream(jsonTemp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    SystemEvidenceDocument.CreateSerializer().WriteObject(stream, document);
                File.WriteAllText(markdownTemp, CreateMarkdown(document), new UTF8Encoding(false));
                File.Move(jsonTemp, jsonPath);
                jsonPublished = true;
                File.Move(markdownTemp, markdownPath);
            }
            catch
            {
                if (jsonPublished)
                    File.Delete(jsonPath);
                throw;
            }
            finally
            {
                if (File.Exists(jsonTemp))
                    File.Delete(jsonTemp);
                if (File.Exists(markdownTemp))
                    File.Delete(markdownTemp);
            }
        }

        private static string CreateMarkdown(SystemEvidenceDocument document)
        {
            StringBuilder output = new StringBuilder();
            output.AppendLine("# Static system analysis");
            output.AppendLine();
            output.AppendLine("- Files scanned: " + document.Coverage.FilesScanned);
            output.AppendLine("- Bytes scanned: " + document.Coverage.BytesScanned);
            output.AppendLine("- Source lines scanned: " + document.Coverage.LinesScanned);
            output.AppendLine("- Evidence findings: " + document.Findings.Count);
            output.AppendLine("- Skipped files/directories: " + document.Coverage.SkippedPathCount);
            output.AppendLine("- Scan limit reached: " + document.Coverage.ScanLimitReached);
            output.AppendLine("- Inaccessible inputs: " + document.Coverage.AccessIncomplete);
            output.AppendLine("- Eligible file exceeded size limit: " + document.Coverage.EligibleFileSizeLimitReached);
            output.AppendLine("- Standalone conditional-branch matches omitted: "
                + document.Coverage.StandaloneConditionalBranchMatchesOmitted);
            output.AppendLine();
            output.AppendLine("These are static indicators only. They do not prove runtime behavior, implementation completeness, compliance, or the absence of vulnerabilities. Source snippets, credentials, and absolute paths are not included.");
            output.AppendLine();
            output.AppendLine("## Evidence");
            output.AppendLine();
            output.AppendLine("| Type | Status | Confidence | Relative file | Lines | Sanitized observation |");
            output.AppendLine("|---|---|---|---|---:|---|");
            foreach (SystemEvidenceFinding finding in document.Findings)
            {
                string file = EscapeMarkdown(finding.RelativeFile);
                string range = finding.LineStart == 0 ? "-" : finding.LineStart.ToString(CultureInfo.InvariantCulture);
                output.AppendLine("| " + finding.FindingType + " | " + finding.Status + " | " + finding.Confidence + " | " + file + " | " + range + " | " + finding.Summary + " |");
            }

            output.AppendLine();
            output.AppendLine("## Skipped files and paths");
            output.AppendLine();
            output.AppendLine("| Relative path | Reason |");
            output.AppendLine("|---|---|");
            foreach (SystemEvidenceSkippedPath skipped in document.SkippedPaths)
                output.AppendLine("| " + EscapeMarkdown(skipped.RelativeFile) + " | " + skipped.Reason + " |");
            if (document.Coverage.SkippedListTruncated)
                output.AppendLine("| (additional paths omitted) | skipped-list limit |");

            output.AppendLine();
            output.AppendLine("## Coverage limitations");
            output.AppendLine();
            foreach (string limitation in document.Coverage.Limitations)
                output.AppendLine("- " + limitation);
            return output.ToString();
        }

        private static string EscapeMarkdown(string value)
        {
            return (value ?? string.Empty).Replace("|", "\\|").Replace("\r", string.Empty).Replace("\n", string.Empty);
        }

        private static bool IsManifestFile(string fileName)
        {
            string name = fileName.ToLowerInvariant();
            return name.EndsWith(".csproj", StringComparison.Ordinal)
                || name.EndsWith(".sln", StringComparison.Ordinal)
                || name == "package.json"
                || name == "pyproject.toml"
                || name == "requirements.txt"
                || name == "pom.xml"
                || name == "build.gradle"
                || name == "build.gradle.kts"
                || name == "go.mod"
                || name == "cargo.toml"
                || name == "composer.json"
                || name == "gemfile";
        }

        private static bool IsTextFile(string fileName)
        {
            string extension = Path.GetExtension(fileName);
            if (TextExtensions.Contains(extension))
                return true;
            return string.Equals(fileName, "Dockerfile", StringComparison.OrdinalIgnoreCase)
                || string.Equals(fileName, "Makefile", StringComparison.OrdinalIgnoreCase);
        }

        private static bool HasBinaryPrefix(string path)
        {
            byte[] prefix = new byte[4096];
            int bytesRead;
            using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                bytesRead = stream.Read(prefix, 0, prefix.Length);

            bool hasTextEncodingMarker =
                bytesRead >= 4
                    && (prefix[0] == 0xFF && prefix[1] == 0xFE && prefix[2] == 0x00 && prefix[3] == 0x00
                        || prefix[0] == 0x00 && prefix[1] == 0x00 && prefix[2] == 0xFE && prefix[3] == 0xFF)
                || bytesRead >= 2
                    && (prefix[0] == 0xFF && prefix[1] == 0xFE || prefix[0] == 0xFE && prefix[1] == 0xFF);
            if (hasTextEncodingMarker)
                return false;
            for (int i = 0; i < bytesRead; i++)
                if (prefix[i] == 0)
                    return true;
            return false;
        }

        private static bool IsSensitiveName(string name)
        {
            string lower = name.ToLowerInvariant();
            return lower.StartsWith(".env", StringComparison.Ordinal)
                || lower.Contains("secret")
                || lower.Contains("credential")
                || lower.Contains("password")
                || lower.Contains("token")
                || lower == "id_rsa"
                || lower == "id_ed25519"
                || lower == ".npmrc"
                || lower == ".pypirc"
                || lower == "nuget.config"
                || lower.StartsWith("appsettings", StringComparison.Ordinal) && lower.EndsWith(".json", StringComparison.Ordinal)
                || lower == "web.config"
                || lower.EndsWith(".pem", StringComparison.Ordinal)
                || lower.EndsWith(".key", StringComparison.Ordinal)
                || lower.EndsWith(".pfx", StringComparison.Ordinal)
                || lower.EndsWith(".p12", StringComparison.Ordinal);
        }

        private static bool IsGeneratedFile(string fileName)
        {
            string lower = fileName.ToLowerInvariant();
            return lower.EndsWith(".user", StringComparison.Ordinal)
                || lower.EndsWith(".lock", StringComparison.Ordinal)
                || lower == "package-lock.json"
                || lower == "yarn.lock"
                || lower == "pnpm-lock.yaml"
                || lower.EndsWith(".designer.cs", StringComparison.Ordinal)
                || lower.EndsWith(".g.cs", StringComparison.Ordinal)
                || lower.EndsWith(".generated.cs", StringComparison.Ordinal)
                || lower.EndsWith(".min.js", StringComparison.Ordinal)
                || lower.EndsWith(".min.css", StringComparison.Ordinal);
        }

        private static string RelativePath(string root, string path)
        {
            string fullPath = Path.GetFullPath(path);
            string prefix = root.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
                ? root
                : root + Path.DirectorySeparatorChar;
            if (!fullPath.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                throw new IOException("An enumerated path escaped the selected project root.");
            string relative = fullPath.Substring(prefix.Length).Replace(Path.DirectorySeparatorChar, '/');
            if (relative.StartsWith("../", StringComparison.Ordinal) || relative == "..")
                throw new IOException("An enumerated path escaped the selected project root.");
            return EmailInPath.Replace(relative, "[redacted]");
        }

        private static string NormalizeDirectory(string path)
        {
            string fullPath = Path.GetFullPath(path);
            string volumeRoot = Path.GetPathRoot(fullPath);
            if (string.Equals(fullPath, volumeRoot, StringComparison.OrdinalIgnoreCase))
                return fullPath;
            return fullPath.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        }

        private static bool IsSameOrChild(string candidate, string parent)
        {
            if (string.Equals(candidate, parent, StringComparison.OrdinalIgnoreCase))
                return true;
            string prefix = parent.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
                ? parent
                : parent + Path.DirectorySeparatorChar;
            return candidate.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);
        }

        private static void EnsureLocalPath(string path)
        {
            if (path.StartsWith(@"\\", StringComparison.Ordinal))
                throw new ArgumentException("Network paths are not allowed.");
            string volumeRoot = Path.GetPathRoot(path);
            if (string.IsNullOrEmpty(volumeRoot))
                throw new ArgumentException("A local rooted path is required.");
            DriveInfo drive = new DriveInfo(volumeRoot);
            if (drive.DriveType == DriveType.Network)
                throw new ArgumentException("Network paths are not allowed.");
        }

        private static void EnsureNoReparseAncestors(string path)
        {
            DirectoryInfo current = new DirectoryInfo(path);
            while (current != null)
            {
                if (current.Exists && (current.Attributes & FileAttributes.ReparsePoint) != 0)
                    throw new ArgumentException("Selected path cannot contain a symbolic link or junction.");
                current = current.Parent;
            }
        }
    }
}
