using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;

namespace ISMS_Sentinel.MappingValidatorTests
{
    [DataContract]
    internal sealed class TestMapping
    {
        [DataMember(Name = "schemaVersion")]
        public int SchemaVersion { get; set; }

        [DataMember(Name = "templateSha256")]
        public string TemplateSha256 { get; set; }

        [DataMember(Name = "fields")]
        public List<TestField> Fields { get; set; }
    }

    [DataContract]
    internal sealed class TestField
    {
        [DataMember(Name = "id")]
        public string Id { get; set; }

        [DataMember(Name = "sheet")]
        public string Sheet { get; set; }

        [DataMember(Name = "address")]
        public string Address { get; set; }

        [DataMember(Name = "label")]
        public string Label { get; set; }

        [DataMember(Name = "classification")]
        public string Classification { get; set; }

        [DataMember(Name = "dataType")]
        public string DataType { get; set; }

        [DataMember(Name = "required")]
        public bool? Required { get; set; }

        [DataMember(Name = "evidenceSources")]
        public List<string> EvidenceSources { get; set; }

        [DataMember(Name = "populationMethod")]
        public string PopulationMethod { get; set; }

        [DataMember(Name = "requiresApproval")]
        public bool RequiresApproval { get; set; }

        [DataMember(Name = "reviewStatus")]
        public string ReviewStatus { get; set; }
    }

    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length != 1 || !File.Exists(args[0]))
            {
                Console.Error.WriteLine("Usage: MappingValidatorTests.exe <engine-path>");
                return 2;
            }

            string testRoot = Path.Combine(Path.GetTempPath(), "isms-mapping-tests-" + Guid.NewGuid().ToString("N"));
            string templatePath = Path.Combine(testRoot, "validator-fixture.xlsx");
            try
            {
                Directory.CreateDirectory(testRoot);
                CreateFixture(templatePath);
                string hash = ComputeSha256(templatePath);
                TestMapping valid = CreateValidMapping(hash);
                string enginePath = Path.GetFullPath(args[0]);

                RunCase("valid-mapping", enginePath, templatePath, testRoot, valid, true);

                TestMapping approved = Clone(valid);
                foreach (TestField field in approved.Fields)
                    field.ReviewStatus = "approved";
                RunCase("approved-mapping", enginePath, templatePath, testRoot, approved, true);

                TestMapping missingSheet = Clone(valid);
                missingSheet.Fields[0].Sheet = "Missing";
                RunCase("nonexistent-sheet", enginePath, templatePath, testRoot, missingSheet, false);

                TestMapping duplicateTarget = Clone(valid);
                TestField duplicate = CloneField(duplicateTarget.Fields[0]);
                duplicate.Id = "duplicate-target";
                duplicateTarget.Fields.Add(duplicate);
                RunCase("duplicate-target", enginePath, templatePath, testRoot, duplicateTarget, false);

                TestMapping formulaTarget = Clone(valid);
                formulaTarget.Fields[0].Address = "B1";
                RunCase("formula-target", enginePath, templatePath, testRoot, formulaTarget, false);

                TestMapping wrongHash = Clone(valid);
                wrongHash.TemplateSha256 = new string('0', 64);
                RunCase("wrong-template-hash", enginePath, templatePath, testRoot, wrongHash, false);

                TestMapping protectedTarget = Clone(valid);
                protectedTarget.Fields[0].Sheet = "Protected";
                protectedTarget.Fields[0].Address = "A1";
                RunCase("protected-target", enginePath, templatePath, testRoot, protectedTarget, false);

                TestMapping staticTarget = Clone(valid);
                staticTarget.Fields[0].Classification = "STATIC_CONTENT";
                RunCase("static-target-declared-writable", enginePath, templatePath, testRoot, staticTarget, false);

                TestMapping mergedNonAnchor = Clone(valid);
                mergedNonAnchor.Fields[1].Address = "E1";
                RunCase("merged-non-anchor", enginePath, templatePath, testRoot, mergedNonAnchor, false);

                TestMapping multipleCells = Clone(valid);
                multipleCells.Fields[0].Address = "A1:B1";
                RunCase("multi-cell-target", enginePath, templatePath, testRoot, multipleCells, false);

                Console.WriteLine("Tests passed: 10");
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
            }
        }

        private static void CreateFixture(string path)
        {
            Type excelType = Type.GetTypeFromProgID("Excel.Application");
            if (excelType == null)
                throw new InvalidOperationException("Microsoft Excel is unavailable.");

            dynamic excel = null;
            dynamic workbooks = null;
            dynamic workbook = null;
            dynamic controls = null;
            dynamic protectedSheet = null;
            dynamic formulaCell = null;
            dynamic staticCell = null;
            dynamic mergedRange = null;
            dynamic protectedCell = null;
            try
            {
                excel = Activator.CreateInstance(excelType);
                excel.Visible = false;
                excel.DisplayAlerts = false;
                excel.EnableEvents = false;
                excel.AutomationSecurity = 3;
                workbooks = excel.Workbooks;
                workbook = workbooks.Add();
                controls = workbook.Worksheets.Item(1);
                controls.Name = "Controls";
                formulaCell = controls.Range("B1");
                formulaCell.Formula = "=1+1";
                staticCell = controls.Range("C1");
                staticCell.Value2 = "Static fixture";
                mergedRange = controls.Range("D1:E1");
                mergedRange.Merge();
                protectedSheet = workbook.Worksheets.Add();
                protectedSheet.Name = "Protected";
                protectedCell = protectedSheet.Range("A1");
                protectedCell.Locked = true;
                protectedSheet.Protect();
                workbook.SaveAs(path, 51);
            }
            finally
            {
                Release((object)protectedCell);
                Release((object)mergedRange);
                Release((object)staticCell);
                Release((object)formulaCell);
                Release((object)protectedSheet);
                Release((object)controls);
                if ((object)workbook != null)
                {
                    try { workbook.Close(false); }
                    finally { Release((object)workbook); }
                }
                Release((object)workbooks);
                if ((object)excel != null)
                {
                    try { excel.Quit(); }
                    finally { Release((object)excel); }
                }
            }
        }

        private static TestMapping CreateValidMapping(string hash)
        {
            return new TestMapping
            {
                SchemaVersion = 1,
                TemplateSha256 = hash,
                Fields = new List<TestField>
                {
                    NewField("input-field", "Controls", "A1", "MANUAL_INPUT", "MANUAL"),
                    NewField("merged-input", "Controls", "D1", "UNKNOWN", "NONE")
                }
            };
        }

        private static TestField NewField(string id, string sheet, string address, string classification, string populationMethod)
        {
            return new TestField
            {
                Id = id,
                Sheet = sheet,
                Address = address,
                Label = id,
                Classification = classification,
                DataType = "text",
                Required = null,
                EvidenceSources = new List<string>(),
                PopulationMethod = populationMethod,
                RequiresApproval = true,
                ReviewStatus = "pending_review"
            };
        }

        private static TestMapping Clone(TestMapping mapping)
        {
            DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(TestMapping));
            using (MemoryStream stream = new MemoryStream())
            {
                serializer.WriteObject(stream, mapping);
                stream.Position = 0;
                return (TestMapping)serializer.ReadObject(stream);
            }
        }

        private static TestField CloneField(TestField field)
        {
            TestMapping wrapper = new TestMapping
            {
                SchemaVersion = 1,
                TemplateSha256 = new string('0', 64),
                Fields = new List<TestField> { field }
            };
            return Clone(wrapper).Fields[0];
        }

        private static void RunCase(string name, string enginePath, string templatePath, string testRoot, TestMapping mapping, bool shouldPass)
        {
            string mappingPath = Path.Combine(testRoot, name + ".json");
            DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(TestMapping));
            using (FileStream stream = File.Create(mappingPath))
                serializer.WriteObject(stream, mapping);

            ProcessStartInfo startInfo = new ProcessStartInfo();
            startInfo.FileName = enginePath;
            startInfo.Arguments = "validate-map " + Quote(templatePath) + " " + Quote(mappingPath);
            startInfo.UseShellExecute = false;
            startInfo.CreateNoWindow = true;
            startInfo.RedirectStandardOutput = true;
            startInfo.RedirectStandardError = true;

            using (Process process = Process.Start(startInfo))
            {
                string standardOutput = process.StandardOutput.ReadToEnd();
                string standardError = process.StandardError.ReadToEnd();
                process.WaitForExit();
                bool passed = process.ExitCode == 0;
                if (passed != shouldPass)
                    throw new InvalidOperationException("Unexpected result for " + name + ". " + standardOutput + standardError);
            }
            Console.WriteLine("PASS " + name);
        }

        private static string Quote(string value)
        {
            return "\"" + value.Replace("\"", "\\\"") + "\"";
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
    }
}
