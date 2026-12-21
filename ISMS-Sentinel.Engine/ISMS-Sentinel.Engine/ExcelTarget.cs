using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using Excel = Microsoft.Office.Interop.Excel;

namespace ISMS_Sentinel.Engine
{
    internal static class ExcelTarget
    {
        private const int AutoShapeType = 1;
        private const int TextBoxType = 17;
        private const int FirstFlowchartAutoShape = 60;
        private const int LastFlowchartAutoShape = 79;

        public static string GetTargetType(TemplateMappingField field)
        {
            return string.IsNullOrWhiteSpace(field.TargetType)
                ? "cell"
                : field.TargetType.Trim();
        }

        public static bool IsCell(TemplateMappingField field)
        {
            return string.Equals(GetTargetType(field), "cell", StringComparison.OrdinalIgnoreCase);
        }

        public static bool IsShape(TemplateMappingField field)
        {
            string targetType = GetTargetType(field);
            return string.Equals(targetType, "textBox", StringComparison.OrdinalIgnoreCase)
                || string.Equals(targetType, "flowchartNode", StringComparison.OrdinalIgnoreCase)
                || string.Equals(targetType, "unsupportedShape", StringComparison.OrdinalIgnoreCase);
        }

        public static string GetIdentity(TemplateMappingField field, string sheetName, string cellAddress)
        {
            if (IsCell(field))
                return "cell|" + sheetName + "!" + NormalizeAddress(cellAddress);
            return GetTargetType(field).ToLowerInvariant() + "|" + sheetName + "!"
                + field.ShapeName + "|" + field.ShapeType + "|" + field.AnchorAddress;
        }

        public static bool ValidateShape(Excel.Worksheet worksheet, TemplateMappingField field,
            bool writable, out string error)
        {
            error = null;
            Excel.Shape shape = FindShape(worksheet, field.ShapeName);
            if (shape == null)
            {
                error = "Field '" + field.Id + "' refers to a drawing that does not exist.";
                return false;
            }

            try
            {
                int actualType = Convert.ToInt32(shape.Type);
                if (!field.ShapeType.HasValue || actualType != field.ShapeType.Value)
                {
                    error = "Field '" + field.Id + "' drawing type does not match the mapping.";
                    return false;
                }

                Excel.Range topLeftCell = null;
                Excel.Range expectedAnchor = null;
                Excel.Range anchorCells = null;
                try
                {
                    topLeftCell = shape.TopLeftCell;
                    expectedAnchor = worksheet.get_Range(field.AnchorAddress.Trim(), Type.Missing);
                    anchorCells = expectedAnchor.Cells;
                    if (anchorCells.Count != 1)
                    {
                        error = "Field '" + field.Id + "' anchorAddress must identify one cell.";
                        return false;
                    }

                    string actualAddress = GetAddress(topLeftCell);
                    string expectedAddress = GetAddress(expectedAnchor);
                    if (!string.Equals(actualAddress, expectedAddress, StringComparison.OrdinalIgnoreCase))
                    {
                        error = "Field '" + field.Id + "' drawing anchor does not match the mapping.";
                        return false;
                    }
                }
                catch (COMException)
                {
                    error = "Field '" + field.Id + "' has an invalid shape anchor.";
                    return false;
                }
                finally
                {
                    Release(anchorCells);
                    Release(expectedAnchor);
                    Release(topLeftCell);
                }

                string targetType = GetTargetType(field);
                if (string.Equals(targetType, "textBox", StringComparison.OrdinalIgnoreCase)
                    && actualType != TextBoxType)
                {
                    error = "Field '" + field.Id + "' must target an Excel text box.";
                    return false;
                }

                if (string.Equals(targetType, "flowchartNode", StringComparison.OrdinalIgnoreCase))
                {
                    if (actualType != AutoShapeType
                        || Convert.ToInt32(shape.AutoShapeType) < FirstFlowchartAutoShape
                        || Convert.ToInt32(shape.AutoShapeType) > LastFlowchartAutoShape)
                    {
                        error = "Field '" + field.Id + "' must target a flowchart AutoShape node.";
                        return false;
                    }
                    if (!field.AutoShapeType.HasValue
                        || Convert.ToInt32(shape.AutoShapeType) != field.AutoShapeType.Value)
                    {
                        error = "Field '" + field.Id + "' flowchart node type does not match the mapping.";
                        return false;
                    }
                }

                if (string.Equals(targetType, "unsupportedShape", StringComparison.OrdinalIgnoreCase))
                {
                    if (writable)
                    {
                        error = "Field '" + field.Id + "' targets an explicitly unsupported drawing.";
                        return false;
                    }
                    return true;
                }

                if (IsLinked(shape))
                {
                    error = "Field '" + field.Id + "' targets linked drawing text; linked shapes are read-only.";
                    return false;
                }

                if (!HasTextFrame(shape))
                {
                    error = "Field '" + field.Id + "' drawing does not support text.";
                    return false;
                }
                return true;
            }
            finally
            {
                Release(shape);
            }
        }

        public static string ReadShapeText(Excel.Shape shape)
        {
            dynamic textFrame = null;
            dynamic characters = null;
            try
            {
                textFrame = shape.TextFrame;
                characters = textFrame.Characters(Type.Missing, Type.Missing);
                return Convert.ToString(characters.Text) ?? string.Empty;
            }
            finally
            {
                Release(characters);
                Release(textFrame);
            }
        }

        public static void WriteShapeText(Excel.Shape shape, string value)
        {
            dynamic textFrame = null;
            dynamic characters = null;
            try
            {
                textFrame = shape.TextFrame;
                characters = textFrame.Characters(Type.Missing, Type.Missing);
                characters.Text = value;
            }
            finally
            {
                Release(characters);
                Release(textFrame);
            }
        }

        public static string GetShapeGeometrySignature(Excel.Shape shape)
        {
            Excel.Worksheet worksheet = null;
            Excel.Range topLeft = null;
            Excel.Range bottomRight = null;
            try
            {
                worksheet = (Excel.Worksheet)shape.Parent;
                ActivateWorksheet(worksheet);
                topLeft = shape.TopLeftCell;
                bottomRight = shape.BottomRightCell;
                return shape.Name + "|" + Convert.ToInt32(shape.Type).ToString(CultureInfo.InvariantCulture)
                    + "|" + GetAddress(topLeft) + "|" + GetAddress(bottomRight)
                    + "|" + Convert.ToDouble(shape.Left).ToString("R", CultureInfo.InvariantCulture)
                    + "|" + Convert.ToDouble(shape.Top).ToString("R", CultureInfo.InvariantCulture)
                    + "|" + Convert.ToDouble(shape.Width).ToString("R", CultureInfo.InvariantCulture)
                    + "|" + Convert.ToDouble(shape.Height).ToString("R", CultureInfo.InvariantCulture)
                    + "|" + Convert.ToDouble(shape.Rotation).ToString("R", CultureInfo.InvariantCulture)
                    + "|" + Convert.ToString(shape.Visible, CultureInfo.InvariantCulture)
                    + "|" + Convert.ToString(shape.Placement, CultureInfo.InvariantCulture);
            }
            finally
            {
                Release(bottomRight);
                Release(topLeft);
                Release(worksheet);
            }
        }

        public static void ActivateWorksheet(Excel.Worksheet worksheet)
        {
            Excel.Workbook workbook = null;
            try
            {
                workbook = (Excel.Workbook)worksheet.Parent;
                workbook.Activate();
                worksheet.Activate();
            }
            finally { Release(workbook); }
        }

        public static string GetShapeStyleSignature(Excel.Shape shape)
        {
            dynamic textFrame = null;
            dynamic textFrame2 = null;
            dynamic characters = null;
            dynamic font = null;
            dynamic fill = null;
            dynamic fillColor = null;
            dynamic line = null;
            dynamic lineColor = null;
            try
            {
                textFrame = shape.TextFrame;
                textFrame2 = shape.TextFrame2;
                fill = shape.Fill;
                fillColor = fill.ForeColor;
                line = shape.Line;
                lineColor = line.ForeColor;
                StringBuilder signature = new StringBuilder();
                signature.Append(Convert.ToString(textFrame.HorizontalAlignment, CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToString(textFrame.VerticalAlignment, CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToString(textFrame.Orientation, CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToString(textFrame.AutoSize, CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToString(textFrame2.AutoSize, CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToString(textFrame2.WordWrap, CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToDouble(textFrame.MarginLeft).ToString("R", CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToDouble(textFrame.MarginRight).ToString("R", CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToDouble(textFrame.MarginTop).ToString("R", CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToDouble(textFrame.MarginBottom).ToString("R", CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToString(fill.Visible, CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToString(fillColor.RGB, CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToString(fill.Transparency, CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToString(line.Visible, CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToString(lineColor.RGB, CultureInfo.InvariantCulture)).Append('|')
                    .Append(Convert.ToString(line.Weight, CultureInfo.InvariantCulture));

                characters = textFrame.Characters(Type.Missing, Type.Missing);
                font = characters.Font;
                signature.Append('|').Append(Convert.ToString(font.Name, CultureInfo.InvariantCulture))
                        .Append('|').Append(Convert.ToString(font.Size, CultureInfo.InvariantCulture))
                        .Append('|').Append(Convert.ToString(font.Bold, CultureInfo.InvariantCulture))
                        .Append('|').Append(Convert.ToString(font.Italic, CultureInfo.InvariantCulture))
                        .Append('|').Append(Convert.ToString(font.Underline, CultureInfo.InvariantCulture))
                        .Append('|').Append(Convert.ToString(font.Color, CultureInfo.InvariantCulture));
                return signature.ToString();
            }
            finally
            {
                Release(font);
                Release(characters);
                Release(lineColor);
                Release(line);
                Release(fillColor);
                Release(fill);
                Release(textFrame);
                Release(textFrame2);
            }
        }

        public static string GetAddress(Excel.Range range)
        {
            return NormalizeAddress(range.get_Address(false, false,
                Excel.XlReferenceStyle.xlA1, false, Type.Missing));
        }

        public static string GetCellStyleSignature(Excel.Range cell)
        {
            Excel.Worksheet worksheet = null;
            Excel.Font font = null;
            Excel.Range merge = null;
            try
            {
                worksheet = (Excel.Worksheet)cell.Worksheet;
                ActivateWorksheet(worksheet);
                font = cell.Font;
                merge = cell.MergeArea;
                return string.Join("|", new[]
                {
                    Convert.ToString(font.Name, CultureInfo.InvariantCulture),
                    Convert.ToString(font.Size, CultureInfo.InvariantCulture),
                    Convert.ToString(font.Bold, CultureInfo.InvariantCulture),
                    Convert.ToString(font.Italic, CultureInfo.InvariantCulture),
                    Convert.ToString(font.Underline, CultureInfo.InvariantCulture),
                    Convert.ToString(font.Color, CultureInfo.InvariantCulture),
                    Convert.ToString(cell.WrapText, CultureInfo.InvariantCulture),
                    Convert.ToString(cell.ShrinkToFit, CultureInfo.InvariantCulture),
                    Convert.ToString(cell.Orientation, CultureInfo.InvariantCulture),
                    Convert.ToString(cell.HorizontalAlignment, CultureInfo.InvariantCulture),
                    Convert.ToString(cell.VerticalAlignment, CultureInfo.InvariantCulture),
                    Convert.ToString(cell.IndentLevel, CultureInfo.InvariantCulture),
                    GetAddress(merge),
                    Convert.ToString(merge.Width, CultureInfo.InvariantCulture),
                    Convert.ToString(merge.Height, CultureInfo.InvariantCulture)
                });
            }
            finally { Release(merge); Release(font); Release(worksheet); }
        }

        public static string NormalizeAddress(string address)
        {
            return address == null ? string.Empty : address.Replace("$", string.Empty).Trim();
        }

        public static Excel.Shape FindShape(Excel.Worksheet worksheet, string shapeName)
        {
            Excel.Shapes shapes = null;
            try
            {
                shapes = worksheet.Shapes;
                for (int i = 1; i <= shapes.Count; i++)
                {
                    Excel.Shape shape = null;
                    try
                    {
                        shape = shapes.Item(i);
                        if (string.Equals(shape.Name, shapeName, StringComparison.Ordinal))
                            return shape;
                    }
                    finally
                    {
                        if (shape != null
                            && !string.Equals(shape.Name, shapeName, StringComparison.Ordinal))
                            Release(shape);
                    }
                }
                return null;
            }
            finally
            {
                Release(shapes);
            }
        }

        private static bool HasTextFrame(Excel.Shape shape)
        {
            dynamic textFrame = null;
            try
            {
                textFrame = shape.TextFrame;
                return textFrame != null;
            }
            catch (COMException exception)
            {
                if (exception.ErrorCode == unchecked((int)0x80020003))
                    return false;
                throw;
            }
            finally
            {
                Release(textFrame);
            }
        }

        private static bool IsLinked(Excel.Shape shape)
        {
            dynamic drawingObject = null;
            try
            {
                drawingObject = shape.DrawingObject;
                object formula = drawingObject.Formula;
                string formulaText = Convert.ToString(formula);
                return !string.IsNullOrWhiteSpace(formulaText)
                    && formulaText.TrimStart().StartsWith("=", StringComparison.Ordinal);
            }
            catch (COMException exception)
            {
                if (exception.ErrorCode == unchecked((int)0x80020003))
                    return false;
                throw;
            }
            finally
            {
                Release(drawingObject);
            }
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value))
                Marshal.ReleaseComObject(value);
        }
    }
}
