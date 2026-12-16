using System;
using System.IO;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Xml;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace ISMS_Sentinel.Engine
{
    internal class Program
    {
        static void Release(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj))
                Marshal.ReleaseComObject(obj);
        }

        static string FindTemplate()
        {
            DirectoryInfo dir = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory);
            while (dir != null)
            {
                string path = Path.Combine(dir.FullName, "SpecsViewer.xlsx");
                if (File.Exists(path)) return path;
                dir = dir.Parent;
            }
            throw new FileNotFoundException("SpecsViewer.xlsx not found. Supply its full path.");
        }

        [STAThread]
        static int Main(string[] args)
        {
            if (args.Length > 0 && string.Equals(args[0], "analyze-system", StringComparison.OrdinalIgnoreCase))
            {
                if (args.Length != 3)
                {
                    Console.Error.WriteLine("Usage: ISMS-Sentinel.Engine.exe analyze-system <project-root> <output-directory>");
                    return 2;
                }

                try
                {
                    return SystemAnalyzer.Run(args[1], args[2]);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Status: FAILED - " + SystemAnalyzer.SanitizeFailure(ex));
                    return 1;
                }
            }

            if (args.Length > 0 && string.Equals(args[0], "validate-map", StringComparison.OrdinalIgnoreCase))
            {
                if (args.Length != 3)
                {
                    Console.Error.WriteLine("Usage: ISMS-Sentinel.Engine.exe validate-map <template-path> <mapping-path>");
                    return 2;
                }

                try
                {
                    return TemplateMappingValidator.Validate(args[1], args[2]);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Status: FAILED - " + ex.Message);
                    return 1;
                }
            }

            if (args.Length > 0 && string.Equals(args[0], "generate-isms", StringComparison.OrdinalIgnoreCase))
            {
                if (args.Length != 8)
                {
                    Console.Error.WriteLine("Status: FAILED - Generation requires workflow state and explicit approval.");
                    Console.Error.WriteLine("Usage: ISMS-Sentinel.Engine.exe generate-isms <template> <mapping> <evidence> <field-values> <state-file> <approval-file> <output-directory>");
                    return 2;
                }

                try
                {
                    if (!AgenticWorkflow.ValidateDirectGeneration(args[5], args[6],
                        args[1], args[2], args[3], args[4], args[7]))
                    {
                        Console.Error.WriteLine("Status: FAILED - APPROVAL_REQUIRED or approval state is stale.");
                        return 1;
                    }
                    return IsmsDocumentGenerator.Run(args[1], args[2], args[3], args[4], args[7]);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Status: FAILED - " + IsmsDocumentGenerator.SanitizeFailure(ex));
                    return 1;
                }
            }

            if (args.Length > 0 && string.Equals(args[0], "validate-isms", StringComparison.OrdinalIgnoreCase))
            {
                if (args.Length != 8)
                {
                    Console.Error.WriteLine("Usage: ISMS-Sentinel.Engine.exe validate-isms <template> <mapping> <evidence> <field-values> <generated-workbook> <generation-report> <output-directory>");
                    return 2;
                }

                try
                {
                    return IsmsDocumentValidator.Run(args[1], args[2], args[3], args[4], args[5], args[6], args[7]);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Status: FAILED - " + IsmsDocumentValidator.SanitizeFailure(ex));
                    return 1;
                }
            }

            if (args.Length > 0 && string.Equals(args[0], "workflow-start", StringComparison.OrdinalIgnoreCase))
            {
                if (args.Length != 5)
                {
                    Console.Error.WriteLine("Usage: ISMS-Sentinel.Engine.exe workflow-start <project-root> <template> <mapping> <output-directory>");
                    return 2;
                }
                try
                {
                    return AgenticWorkflow.Start(args);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Status: FAILED - " + AgenticWorkflow.SanitizeFailure(ex));
                    return 1;
                }
            }

            if (args.Length > 0
                && (string.Equals(args[0], "workflow-proposals", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(args[0], "workflow-prepare-proposals", StringComparison.OrdinalIgnoreCase)))
            {
                if (args.Length != 3)
                {
                    Console.Error.WriteLine("Usage: ISMS-Sentinel.Engine.exe workflow-proposals <state-file> <proposal-file>");
                    return 2;
                }
                try
                {
                    return AgenticWorkflow.SubmitProposals(args[1], args[2]);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Status: FAILED - " + AgenticWorkflow.SanitizeFailure(ex));
                    return 1;
                }
            }

            if (args.Length > 0
                && string.Equals(args[0], "workflow-review-proposals", StringComparison.OrdinalIgnoreCase))
            {
                if (args.Length != 3)
                {
                    Console.Error.WriteLine("Usage: ISMS-Sentinel.Engine.exe workflow-review-proposals <state-file> <review-file>");
                    return 2;
                }
                try
                {
                    return AgenticWorkflow.ReviewProposals(args[1], args[2]);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Status: FAILED - " + AgenticWorkflow.SanitizeFailure(ex));
                    return 1;
                }
            }

            if (args.Length > 0 && string.Equals(args[0], "workflow-status", StringComparison.OrdinalIgnoreCase))
            {
                if (args.Length != 2)
                {
                    Console.Error.WriteLine("Usage: ISMS-Sentinel.Engine.exe workflow-status <state-file>");
                    return 2;
                }
                return AgenticWorkflow.Status(args[1]);
            }

            if (args.Length > 0 && string.Equals(args[0], "workflow-resume", StringComparison.OrdinalIgnoreCase))
            {
                if (args.Length != 3)
                {
                    Console.Error.WriteLine("Usage: ISMS-Sentinel.Engine.exe workflow-resume <state-file> <approval-file>");
                    return 2;
                }
                return AgenticWorkflow.Resume(args[1], args[2]);
            }

            Excel.Application app = null;
            Excel.Workbooks books = null;
            Excel.Workbook book = null;
            Excel.Sheets sheets = null;
            Excel.Names names = null;
            try
            {
                string path = args.Length > 0 ? Path.GetFullPath(args[0]) : FindTemplate();
                string output = Path.Combine(Path.GetDirectoryName(path), "outputs");
                Directory.CreateDirectory(output);
                string report = Path.Combine(output, "template-analysis.xml");
                string temp = report + ".tmp";
                app = new Excel.Application();
                app.Visible = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;
                app.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                books = app.Workbooks;
                book = books.Open(path, UpdateLinks: 0, ReadOnly: true);
                sheets = book.Worksheets;
                names = book.Names;
                using (XmlWriter w = XmlWriter.Create(temp, new XmlWriterSettings { Indent = true }))
                {
                    w.WriteStartElement("workbook");
                    w.WriteAttributeString("name", book.Name);
                    w.WriteAttributeString("worksheetCount", sheets.Count.ToString());
                    w.WriteAttributeString("definedNameCount", names.Count.ToString());
                    w.WriteStartElement("definedNames");
                    for (int n = 1; n <= names.Count; n++)
                    {
                        Excel.Name definedName = null;
                        try
                        {
                            definedName = names.Item(n);
                            w.WriteStartElement("definedName");
                            w.WriteAttributeString("name", definedName.Name);
                            w.WriteAttributeString("refersTo", definedName.RefersTo);
                            w.WriteEndElement();
                        }
                        finally { Release(definedName); }
                    }
                    w.WriteEndElement();
                    for (int i = 1; i <= sheets.Count; i++)
                    {
                        Excel.Worksheet sheet = null;
                        Excel.Range used = null, rows = null, cols = null, cells = null;
                        Excel.ListObjects tables = null;
                        Excel.Shapes shapes = null;
                        Excel.Range validationCells = null;
                        Excel.Areas validationAreas = null;
                        try
                        {
                            sheet = (Excel.Worksheet)sheets[i];
                            used = sheet.UsedRange;
                            rows = used.Rows;
                            cols = used.Columns;
                            cells = used.Cells;
                            int nr = rows.Count, nc = cols.Count;
                            if ((long)nr * nc > 500000)
                                throw new InvalidOperationException("Used range too large; review worksheet " + sheet.Name);
                            Console.WriteLine("Analyzing: " + sheet.Name);
                            w.WriteStartElement("worksheet");
                            w.WriteAttributeString("name", sheet.Name);
                            w.WriteAttributeString("visibility", sheet.Visible.ToString());
                            w.WriteAttributeString("protected", sheet.ProtectContents.ToString());
                            w.WriteAttributeString("range", used.Address);
                            tables = sheet.ListObjects;
                            w.WriteAttributeString("tableCount", tables.Count.ToString());
                            shapes = sheet.Shapes;
                            w.WriteAttributeString("drawingCount", shapes.Count.ToString());
                            for (int r = 1; r <= nr; r++)
                                for (int c = 1; c <= nc; c++)
                                {
                                    Excel.Range cell = null, merge = null;
                                    try
                                    {
                                        cell = (Excel.Range)cells[r, c];
                                        object value = cell.Value2;
                                        bool formula = Convert.ToBoolean(cell.HasFormula);
                                        bool merged = Convert.ToBoolean(cell.MergeCells);
                                        if (value == null && !formula && !merged)
                                        {
                                            w.WriteStartElement("cell");
                                            w.WriteAttributeString("address", cell.Address);
                                            w.WriteAttributeString("empty", "true");
                                            w.WriteAttributeString("locked", Convert.ToString(cell.Locked));
                                            w.WriteEndElement();
                                            continue;
                                        }
                                        w.WriteStartElement("cell");
                                        w.WriteAttributeString("address", cell.Address);
                                        w.WriteAttributeString("locked", Convert.ToString(cell.Locked));
                                        if (merged)
                                        {
                                            merge = cell.MergeArea;
                                            w.WriteAttributeString("mergeRange", merge.Address);
                                        }
                                        if (formula) w.WriteElementString("formula", Convert.ToString(cell.Formula));
                                        if (value != null) w.WriteElementString("value", Convert.ToString(value, CultureInfo.InvariantCulture));
                                        w.WriteEndElement();
                                    }
                                    finally { Release(merge); Release(cell); }
                                }
                            w.WriteStartElement("tables");
                            for (int t = 1; t <= tables.Count; t++)
                            {
                                Excel.ListObject table = null;
                                Excel.Range tableRange = null;
                                try
                                {
                                    table = tables[t];
                                    tableRange = table.Range;
                                    w.WriteStartElement("table");
                                    w.WriteAttributeString("name", table.Name);
                                    w.WriteAttributeString("range", tableRange.Address);
                                    w.WriteEndElement();
                                }
                                finally { Release(tableRange); Release(table); }
                            }
                            w.WriteEndElement();

                            w.WriteStartElement("drawings");
                            w.WriteAttributeString("count", shapes.Count.ToString());
                            for (int s = 1; s <= shapes.Count; s++)
                            {
                                Excel.Shape shape = null;
                                Excel.Range topLeft = null, bottomRight = null;
                                try
                                {
                                    shape = shapes.Item(s);
                                    topLeft = shape.TopLeftCell;
                                    bottomRight = shape.BottomRightCell;
                                    w.WriteStartElement("drawing");
                                    w.WriteAttributeString("name", shape.Name);
                                    w.WriteAttributeString("type", Convert.ToString(shape.Type, CultureInfo.InvariantCulture));
                                    w.WriteAttributeString("range", topLeft.Address + ":" + bottomRight.Address);
                                    w.WriteEndElement();
                                }
                                finally { Release(bottomRight); Release(topLeft); Release(shape); }
                            }
                            w.WriteEndElement();

                            try
                            {
                                validationCells = used.SpecialCells(Excel.XlCellType.xlCellTypeAllValidation, Type.Missing);
                            }
                            catch (COMException ex)
                            {
                                if (ex.ErrorCode != unchecked((int)0x800A03EC))
                                    throw;
                            }
                            if (validationCells == null)
                            {
                                w.WriteStartElement("dataValidations");
                                w.WriteAttributeString("count", "0");
                                w.WriteEndElement();
                            }
                            else
                            {
                                validationAreas = validationCells.Areas;
                                w.WriteStartElement("dataValidations");
                                w.WriteAttributeString("count", validationAreas.Count.ToString());
                                for (int a = 1; a <= validationAreas.Count; a++)
                                {
                                    Excel.Range validationArea = null;
                                    Excel.Validation validation = null;
                                    try
                                    {
                                        validationArea = (Excel.Range)validationAreas[a];
                                        validation = validationArea.Validation;
                                        w.WriteStartElement("validation");
                                        w.WriteAttributeString("range", validationArea.Address);
                                        w.WriteAttributeString("type", Convert.ToString(validation.Type, CultureInfo.InvariantCulture));
                                        w.WriteAttributeString("operator", Convert.ToString(validation.Operator, CultureInfo.InvariantCulture));
                                        w.WriteAttributeString("formula1", Convert.ToString(validation.Formula1, CultureInfo.InvariantCulture));
                                        w.WriteAttributeString("formula2", Convert.ToString(validation.Formula2, CultureInfo.InvariantCulture));
                                        w.WriteEndElement();
                                    }
                                    finally { Release(validation); Release(validationArea); }
                                }
                                w.WriteEndElement();
                            }
                            w.WriteEndElement();
                        }
                        finally
                        {
                            Release(validationAreas);
                            Release(validationCells);
                            Release(shapes);
                            Release(tables);
                            Release(cells);
                            Release(cols);
                            Release(rows);
                            Release(used);
                            Release(sheet);
                        }
                    }
                    w.WriteEndElement();
                }
                if (File.Exists(report)) File.Replace(temp, report, null);
                else File.Move(temp, report);
                Console.WriteLine("Worksheets: " + sheets.Count);
                Console.WriteLine("Report: " + report);
                Console.WriteLine("Status: READY");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Status: FAILED - " + ex.Message);
                return 1;
            }
            finally
            {
                Release(sheets);
                Release(names);
                try { if (book != null) book.Close(false); }
                finally
                {
                    Release(book);
                    Release(books);
                    try { if (app != null) app.Quit(); }
                    finally { Release(app); }
                }
            }
        }
    }
}
