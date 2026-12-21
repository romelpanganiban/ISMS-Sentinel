using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using Excel = Microsoft.Office.Interop.Excel;

namespace ISMS_Sentinel.Engine
{
    [DataContract]
    internal sealed class IsmsFitCheck
    {
        [DataMember(Name = "fieldId")]
        public string FieldId { get; set; }
        [DataMember(Name = "sheet")]
        public string Sheet { get; set; }
        [DataMember(Name = "target")]
        public string Target { get; set; }
        [DataMember(Name = "status")]
        public string Status { get; set; }
        [DataMember(Name = "reason")]
        public string Reason { get; set; }
        [DataMember(Name = "printFit")]
        public string PrintFit { get; set; }
    }

    internal sealed class ExcelFitInspector : IDisposable
    {
        private readonly Excel.Workbooks books;
        private Excel.Workbook measurementBook;
        private Excel.Worksheet measurementSheet;

        public ExcelFitInspector(Excel.Workbooks books)
        {
            this.books = books;
        }

        public static IsmsFitCheck Result(TemplateMappingField field, string status, string reason)
        {
            return new IsmsFitCheck
            {
                FieldId = field.Id, Sheet = field.Sheet,
                Target = ExcelTarget.IsCell(field) ? field.Address : field.ShapeName,
                Status = status, Reason = reason, PrintFit = "UNVERIFIED"
            };
        }

        public IsmsFitCheck CheckShape(TemplateMappingField field, Excel.Shape shape, Excel.Shape original = null)
        {
            Excel.Worksheet worksheet = null;
            dynamic frame = null;
            dynamic text = null;
            try
            {
                if (original != null
                    && (ExcelTarget.GetShapeGeometrySignature(original) != ExcelTarget.GetShapeGeometrySignature(shape)
                        || ExcelTarget.GetShapeStyleSignature(original) != ExcelTarget.GetShapeStyleSignature(shape)))
                    return Result(field, "FAILED",
                        "Original shape geometry/style was not preserved; resized bounds cannot establish original-layout fit.");
                worksheet = (Excel.Worksheet)shape.Parent;
                ExcelTarget.ActivateWorksheet(worksheet);
                frame = shape.TextFrame2;
                text = frame.TextRange;
                if (Convert.ToDouble(shape.Rotation) != 0
                    || Convert.ToInt32(frame.AutoSize) == 2)
                    return Result(field, "UNVERIFIED", "Rotated or font-autofitting shape requires visual review.");
                double left = Convert.ToDouble(text.BoundLeft);
                double top = Convert.ToDouble(text.BoundTop);
                double right = left + Convert.ToDouble(text.BoundWidth);
                double bottom = top + Convert.ToDouble(text.BoundHeight);
                bool fits = left >= shape.Left && top >= shape.Top
                    && right <= (double)shape.Left + shape.Width
                    && bottom <= (double)shape.Top + shape.Height;
                return Result(field, fits ? "VERIFIED" : "FAILED",
                    fits ? "Excel screen text bounds are inside the shape; print fit is unverified."
                    : "Excel screen text bounds exceed the original shape boundary.");
            }
            catch (COMException exception)
            {
                return Result(field, "UNVERIFIED", "Excel text-bound inspection failed (HRESULT "
                    + exception.ErrorCode.ToString("X8", CultureInfo.InvariantCulture) + ").");
            }
            finally
            {
                Release(text);
                Release(frame);
                Release(worksheet);
            }
        }

        public IsmsFitCheck CheckCell(TemplateMappingField field, Excel.Range source)
        {
            Excel.Worksheet worksheet = null;
            Excel.Range area = null, cell = null, column = null, row = null;
            Excel.Font font = null, measuredFont = null;
            try
            {
                worksheet = (Excel.Worksheet)source.Worksheet;
                ExcelTarget.ActivateWorksheet(worksheet);
                area = source.MergeArea;
                double width = Convert.ToDouble(area.Width);
                double height = Convert.ToDouble(area.Height);
                font = source.Font;
                bool merged = Convert.ToBoolean(source.MergeCells);
                int orientation = Convert.ToInt32(source.Orientation);
                if ((orientation != 0 && orientation != (int)Excel.XlOrientation.xlHorizontal)
                    || Convert.ToBoolean(source.ShrinkToFit)
                    || font.Name == null || font.Size == null || !(source.Value2 is string))
                    return Result(field, "UNVERIFIED", "Cell fit requires review: orientation=" + orientation
                        + ", ShrinkToFit=" + Convert.ToString(source.ShrinkToFit, CultureInfo.InvariantCulture)
                        + ", font=" + Convert.ToString(font.Name, CultureInfo.InvariantCulture)
                        + ", size=" + Convert.ToString(font.Size, CultureInfo.InvariantCulture)
                        + ", valueType=" + (source.Value2 == null ? "null" : source.Value2.GetType().Name) + ".");
                if (measurementBook == null)
                {
                    measurementBook = books.Add(Excel.XlWBATemplate.xlWBATWorksheet);
                    Excel.Sheets sheets = measurementBook.Worksheets;
                    try { measurementSheet = (Excel.Worksheet)sheets[1]; }
                    finally { Release(sheets); }
                }
                ExcelTarget.ActivateWorksheet(measurementSheet);
                cell = measurementSheet.get_Range("A1", Type.Missing);
                column = cell.EntireColumn;
                row = cell.EntireRow;
                measuredFont = cell.Font;
                measuredFont.Name = font.Name;
                measuredFont.Size = font.Size;
                measuredFont.Bold = font.Bold;
                measuredFont.Italic = font.Italic;
                measuredFont.Underline = font.Underline;
                cell.NumberFormat = source.NumberFormat;
                cell.HorizontalAlignment = source.HorizontalAlignment;
                cell.VerticalAlignment = source.VerticalAlignment;
                cell.IndentLevel = source.IndentLevel;
                cell.WrapText = source.WrapText;
                cell.ShrinkToFit = false;
                cell.Value2 = source.Value2;
                column.ColumnWidth = 10;
                for (int attempt = 0; attempt < 8 && Convert.ToDouble(cell.Width) != width; attempt++)
                {
                    double next = Convert.ToDouble(column.ColumnWidth) * width / Convert.ToDouble(cell.Width);
                    if (next <= 0 || next > 255)
                        return Result(field, "UNVERIFIED", "Cell width cannot be reproduced safely for measurement.");
                    column.ColumnWidth = next;
                }
                if (Convert.ToDouble(cell.Width) != width)
                    return Result(field, "UNVERIFIED", "Excel could not reproduce the exact cell width for measurement.");
                bool wraps = Convert.ToBoolean(source.WrapText);
                double required;
                if (wraps)
                {
                    row.AutoFit();
                    required = Convert.ToDouble(cell.Height);
                }
                else
                {
                    column.AutoFit();
                    required = Convert.ToDouble(cell.Width);
                }
                row.AutoFit();
                double requiredHeight = Convert.ToDouble(cell.Height);
                string measurement = "Excel AutoFit replica requires "
                    + required.ToString("R", CultureInfo.InvariantCulture) + " pt "
                    + (wraps ? "height" : "width") + "; available "
                    + (wraps ? height : width).ToString("R", CultureInfo.InvariantCulture)
                    + " pt. Required height " + requiredHeight.ToString("R", CultureInfo.InvariantCulture)
                    + " pt; available height " + height.ToString("R", CultureInfo.InvariantCulture) + " pt.";
                if (merged || requiredHeight >= 409.5)
                    return Result(field, "UNVERIFIED", measurement
                        + " Merged/saturated AutoFit is a fit-risk estimate, not verified rendering; visual review required.");
                return Result(field, required <= (wraps ? height : width) && requiredHeight <= height ? "VERIFIED" : "FAILED",
                    measurement + " Screen-layout check only; print fit is unverified.");
            }
            catch (COMException exception)
            {
                return Result(field, "UNVERIFIED", "Excel cell-fit inspection failed (HRESULT "
                    + exception.ErrorCode.ToString("X8", CultureInfo.InvariantCulture) + ").");
            }
            finally
            {
                Release(measuredFont);
                Release(font);
                Release(row);
                Release(column);
                Release(cell);
                Release(area);
                Release(worksheet);
            }
        }

        public void Dispose()
        {
            Release(measurementSheet);
            measurementSheet = null;
            if (measurementBook != null)
            {
                try { measurementBook.Close(false); }
                finally { Release(measurementBook); measurementBook = null; }
            }
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value))
                Marshal.ReleaseComObject(value);
        }
    }
}
