using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace ISMS_Sentinel.Engine
{
    [DataContract]
    internal sealed class DiagramGraph
    {
        [DataMember(Name = "nodes", IsRequired = true)] public List<DiagramNode> Nodes { get; set; }
        [DataMember(Name = "edges", IsRequired = true)] public List<DiagramEdge> Edges { get; set; }
    }

    [DataContract]
    internal sealed class DiagramNode
    {
        [DataMember(Name = "id", IsRequired = true)] public string Id { get; set; }
        [DataMember(Name = "kind", IsRequired = true)] public string Kind { get; set; }
        [DataMember(Name = "label", IsRequired = true)] public string Label { get; set; }
        [DataMember(Name = "row", IsRequired = true)] public int Row { get; set; }
        [DataMember(Name = "column", IsRequired = true)] public int Column { get; set; }
        [DataMember(Name = "evidenceIds", IsRequired = true)] public List<string> EvidenceIds { get; set; }
    }

    [DataContract]
    internal sealed class DiagramEdge
    {
        [DataMember(Name = "from", IsRequired = true)] public string From { get; set; }
        [DataMember(Name = "to", IsRequired = true)] public string To { get; set; }
        [DataMember(Name = "label", IsRequired = true)] public string Label { get; set; }
        [DataMember(Name = "evidenceIds", IsRequired = true)] public List<string> EvidenceIds { get; set; }
    }

    internal static class WorkbookDiagram
    {
        private const string PictureName = "ISMS Approved Process Diagram";
        private const int Width = 480;
        private const int Height = 374;
        private const int Scale = 3;
        private const float Tolerance = 0.1f;
        private static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        private static readonly XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace PackageRel = "http://schemas.openxmlformats.org/package/2006/relationships";

        public static bool IsTarget(TemplateMappingField field)
        {
            return string.Equals(ExcelTarget.GetTargetType(field), "diagram", StringComparison.OrdinalIgnoreCase);
        }

        public static bool IsValidMapping(TemplateMappingField field)
        {
            return field.RequiresApproval && field.Classification == "SYSTEM_PROCESS"
                && field.DataType == "text" && field.PopulationMethod == "DIAGRAM_INSERT"
                && field.ShapeName == null && field.AnchorAddress == null && !field.ShapeType.HasValue
                && !field.AutoShapeType.HasValue && field.Address != null
                && Regex.IsMatch(field.Address, @"\A[A-Z]{1,3}[1-9][0-9]{0,6}:[A-Z]{1,3}[1-9][0-9]{0,6}\z");
        }

        public static bool HasValidGraph(TemplateMappingField field, IsmsFieldValue value)
        {
            if (!IsValidMapping(field) || value.DataType != field.DataType || value.ProposedValue == null
                || value.ProposedValue.Length > 12000 || value.EvidenceIds == null)
                return false;
            DiagramGraph graph;
            try { graph = ReadGraph(value.ProposedValue); }
            catch (SerializationException) { return false; }
            if (graph == null || graph.Nodes == null || graph.Edges == null
                || graph.Nodes.Count < 2 || graph.Nodes.Count > 18 || graph.Edges.Count > 24)
                return false;
            var evidence = new HashSet<string>(value.EvidenceIds, StringComparer.Ordinal);
            var nodes = new Dictionary<string, DiagramNode>(StringComparer.Ordinal);
            var positions = new HashSet<int>();
            foreach (DiagramNode node in graph.Nodes)
            {
                if (node == null || string.IsNullOrWhiteSpace(node.Id) || nodes.ContainsKey(node.Id)
                    || !IsLabel(node.Label, 60) || node.Row < 0 || node.Row > 5
                    || node.Column < 0 || node.Column > 2 || !positions.Add(node.Row * 3 + node.Column)
                    || (node.Kind != "start" && node.Kind != "step" && node.Kind != "decision" && node.Kind != "end")
                    || !HasCitations(node.EvidenceIds, evidence))
                    return false;
                nodes.Add(node.Id, node);
            }
            if (graph.Nodes.Count(n => n.Kind == "start" && n.Row == 0) != 1
                || graph.Nodes.Count(n => n.Kind == "start") != 1)
                return false;
            var pairs = new HashSet<Tuple<string, string>>();
            foreach (DiagramEdge edge in graph.Edges)
            {
                if (edge == null || edge.From == null || edge.To == null || edge.Label == null
                    || !nodes.ContainsKey(edge.From) || !nodes.ContainsKey(edge.To)
                    || nodes[edge.To].Row != nodes[edge.From].Row + 1
                    || !pairs.Add(Tuple.Create(edge.From, edge.To)) || !HasCitations(edge.EvidenceIds, evidence))
                    return false;
            }
            foreach (DiagramNode node in graph.Nodes)
            {
                var outgoing = graph.Edges.Where(e => e.From == node.Id).ToList();
                if ((node.Kind != "start") != graph.Edges.Any(e => e.To == node.Id))
                    return false;
                if (node.Kind == "decision")
                {
                    if (outgoing.Count != 2 || outgoing.Any(e => !IsLabel(e.Label, 12))
                        || string.Equals(outgoing[0].Label, outgoing[1].Label, StringComparison.OrdinalIgnoreCase))
                        return false;
                }
                else if (outgoing.Count != (node.Kind == "end" ? 0 : 1) || outgoing.Any(e => e.Label.Length != 0))
                    return false;
            }
            // Adjacent ranks make intermediate box crossings impossible. Reject crossed arrows in a rank.
            foreach (DiagramEdge a in graph.Edges)
                foreach (DiagramEdge b in graph.Edges)
                    if (nodes[a.From].Row == nodes[b.From].Row
                        && (nodes[a.From].Column - nodes[b.From].Column) * (nodes[a.To].Column - nodes[b.To].Column) < 0)
                        return false;
            return true;
        }

        private static bool IsLabel(string label, int limit)
        {
            return !string.IsNullOrWhiteSpace(label) && label.Length <= limit && !label.Any(char.IsControl);
        }

        private static bool HasCitations(List<string> ids, HashSet<string> allowed)
        {
            return ids != null && ids.Count > 0 && ids.All(allowed.Contains);
        }

        private static DiagramGraph ReadGraph(string json)
        {
            using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(json)))
                return (DiagramGraph)new DataContractJsonSerializer(typeof(DiagramGraph)).ReadObject(stream);
        }

        private static Rectangle Bounds(DiagramNode node)
        {
            return new Rectangle(9 + node.Column * 160, 6 + node.Row * 61, 142, 55);
        }

        private static Bitmap Render(string json)
        {
            DiagramGraph graph = ReadGraph(json);
            var nodes = graph.Nodes.ToDictionary(n => n.Id, StringComparer.Ordinal);
            var bitmap = new Bitmap(Width * Scale, Height * Scale, PixelFormat.Format24bppRgb);
            try
            {
                using (Graphics graphics = Graphics.FromImage(bitmap))
                using (var font = new Font("Arial", 10, GraphicsUnit.Pixel))
                using (var border = new Pen(Color.FromArgb(25, 55, 85), 1.25f))
                using (var arrowHead = new AdjustableArrowCap(4, 5))
                using (var connector = new Pen(Color.FromArgb(25, 55, 85), 1.25f))
                using (var fill = new SolidBrush(Color.AliceBlue))
                using (var centered = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                {
                    graphics.ScaleTransform(Scale, Scale);
                    graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    graphics.Clear(Color.White);
                    connector.CustomEndCap = arrowHead;
                    foreach (DiagramEdge edge in graph.Edges)
                    {
                        Rectangle from = Bounds(nodes[edge.From]);
                        Rectangle to = Bounds(nodes[edge.To]);
                        // Attach at the bottom and top; arrows with a shared endpoint fan out from opposite sides.
                        int sourceOffset = edge.Label.Length == 0 ? 0
                            : (graph.Edges.First(e => e.From == edge.From) == edge ? -24 : 24);
                        int x1 = from.Left + from.Width / 2 + sourceOffset;
                        int x2 = to.Left + to.Width / 2;
                        int y1 = from.Bottom - 14;
                        int y2 = to.Top + 8;
                        graphics.DrawLine(connector, x1, y1, x2, y2);
                        if (edge.Label.Length != 0)
                        {
                            int side = sourceOffset < 0 ? -1 : 1;
                            float x = x1 + side * 33;
                            graphics.DrawString(edge.Label, font, Brushes.Black, x, from.Bottom - 5, centered);
                        }
                    }
                    foreach (DiagramNode node in graph.Nodes)
                    {
                        Rectangle box = Bounds(node);
                        var body = new Rectangle(box.Left, box.Top + 8, box.Width, box.Height - 22);
                        if (node.Kind == "decision")
                        {
                            // A chamfered decision box leaves room for a readable two-line question.
                            Point[] polygon = {
                                new Point(body.Left + 12, body.Top), new Point(body.Right - 12, body.Top),
                                new Point(body.Right, body.Top + body.Height / 2),
                                new Point(body.Right - 12, body.Bottom), new Point(body.Left + 12, body.Bottom),
                                new Point(body.Left, body.Top + body.Height / 2)
                            };
                            graphics.FillPolygon(Brushes.LemonChiffon, polygon);
                            graphics.DrawPolygon(border, polygon);
                        }
                        else if (node.Kind == "start" || node.Kind == "end")
                        {
                            graphics.FillEllipse(fill, body);
                            graphics.DrawEllipse(border, body);
                        }
                        else
                        {
                            graphics.FillRectangle(fill, body);
                            graphics.DrawRectangle(border, body);
                        }
                        var text = new RectangleF(body.Left + 16, body.Top + 3, body.Width - 32, body.Height - 6);
                        int chars, lines;
                        graphics.MeasureString(node.Label, font, text.Size, centered, out chars, out lines);
                        if (chars != node.Label.Length)
                            throw new InvalidOperationException("Diagram node text does not fit its box.");
                        graphics.DrawString(node.Label, font, Brushes.Black, text, centered);
                    }
                }
                return bitmap;
            }
            catch
            {
                bitmap.Dispose();
                throw;
            }
        }

        private static RectangleF GetPlacement(Excel.Worksheet sheet, TemplateMappingField field, bool allowDiagram)
        {
            ExcelTarget.ActivateWorksheet(sheet);
            Excel.Range region = null;
            Excel.Shapes shapes = null;
            try
            {
                region = sheet.get_Range(field.Address, Type.Missing);
                if (!IsValidMapping(field) || !string.Equals(ExcelTarget.GetAddress(region), field.Address, StringComparison.Ordinal)
                    || sheet.ProtectDrawingObjects || Convert.ToSingle(region.Width) < Width + 8
                    || Convert.ToSingle(region.Height) < Height + 8)
                    throw new InvalidOperationException("Diagram target is protected, invalid, or too small.");
                if (Convert.ToDouble(region.CountLarge) > 5000)
                    throw new InvalidOperationException("Diagram target exceeds the 5,000-cell inspection limit.");
                var bounds = new RectangleF(Convert.ToSingle(region.Left), Convert.ToSingle(region.Top),
                    Convert.ToSingle(region.Width), Convert.ToSingle(region.Height));
                foreach (object value in (object[,])region.Value2)
                    if (value != null && !string.IsNullOrWhiteSpace(Convert.ToString(value)))
                        throw new InvalidOperationException("Diagram target contains existing cell content.");
                object hasFormula = region.HasFormula;
                if (hasFormula == null || Convert.ToBoolean(hasFormula))
                    throw new InvalidOperationException("Diagram target contains a formula.");
                shapes = sheet.Shapes;
                for (int i = 1; i <= shapes.Count; i++)
                {
                    Excel.Shape shape = shapes.Item(i);
                    try
                    {
                        if (allowDiagram && shape.Name == PictureName)
                            continue;
                        if (shape.Name == PictureName
                            || (shape.Left <= bounds.Right && shape.Left + shape.Width >= bounds.Left
                                && shape.Top <= bounds.Bottom && shape.Top + shape.Height >= bounds.Top))
                            throw new InvalidOperationException("Diagram target overlaps an existing object; replacement is unsupported.");
                    }
                    finally { Release(shape); }
                }
                return new RectangleF(bounds.Left + (bounds.Width - Width) / 2,
                    bounds.Top + (bounds.Height - Height) / 2, Width, Height);
            }
            finally { Release(shapes); Release(region); }
        }

        public static void CheckTarget(Excel.Worksheet sheet, TemplateMappingField field)
        {
            GetPlacement(sheet, field, false);
        }

        public static void Insert(Excel.Worksheet sheet, TemplateMappingField field, IsmsFieldValue value, string scratch)
        {
            RectangleF bounds = GetPlacement(sheet, field, false);
            Excel.Shapes shapes = null;
            Excel.Shape picture = null;
            bool created = false;
            try
            {
                using (Bitmap bitmap = Render(value.ProposedValue))
                using (var image = new FileStream(scratch, FileMode.CreateNew, FileAccess.Write))
                {
                    created = true;
                    bitmap.Save(image, ImageFormat.Png);
                }
                shapes = sheet.Shapes;
                picture = shapes.AddPicture(scratch, Office.MsoTriState.msoFalse, Office.MsoTriState.msoTrue,
                    bounds.X, bounds.Y, bounds.Width, bounds.Height);
                picture.Name = PictureName;
                picture.Placement = Excel.XlPlacement.xlMoveAndSize;
                picture.AlternativeText = PictureIdentity(field, value);
            }
            finally { Release(picture); Release(shapes); if (created) File.Delete(scratch); }
        }

        public static bool Matches(Excel.Worksheet sheet, TemplateMappingField field, IsmsFieldValue value, string workbook)
        {
            RectangleF bounds = GetPlacement(sheet, field, true);
            Excel.Shape picture = ExcelTarget.FindShape(sheet, PictureName);
            try
            {
                return picture != null && picture.Type == Office.MsoShapeType.msoPicture
                    && picture.Visible == Office.MsoTriState.msoTrue && picture.Placement == Excel.XlPlacement.xlMoveAndSize
                    && picture.AlternativeText == PictureIdentity(field, value)
                    && Math.Abs(picture.Rotation) <= Tolerance && Math.Abs(picture.Left - bounds.Left) <= Tolerance
                    && Math.Abs(picture.Top - bounds.Top) <= Tolerance && Math.Abs(picture.Width - bounds.Width) <= Tolerance
                    && Math.Abs(picture.Height - bounds.Height) <= Tolerance && PictureMatches(workbook, value.ProposedValue);
            }
            finally { Release(picture); }
        }

        private static string PictureIdentity(TemplateMappingField field, IsmsFieldValue value)
        {
            using (SHA256 sha = SHA256.Create())
                return "Approved process flowchart; SHA-256: " + BitConverter.ToString(sha.ComputeHash(
                    Encoding.UTF8.GetBytes(field.Sheet + "\n" + field.Address + "\n" + value.ProposedValue)))
                    .Replace("-", string.Empty).ToLowerInvariant();
        }

        private static bool PictureMatches(string workbook, string graph)
        {
            using (var file = new FileStream(workbook, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var zip = new ZipArchive(file, ZipArchiveMode.Read))
            {
                var pictures = new List<Tuple<ZipArchiveEntry, XElement>>();
                foreach (ZipArchiveEntry entry in zip.Entries.Where(e => Regex.IsMatch(e.FullName, @"\Axl/drawings/drawing[0-9]+\.xml\z")))
                    using (Stream stream = entry.Open())
                        foreach (XElement picture in XDocument.Load(stream).Descendants(Xdr + "pic"))
                            if ((string)picture.Element(Xdr + "nvPicPr")?.Element(Xdr + "cNvPr")?.Attribute("name") == PictureName)
                                pictures.Add(Tuple.Create(entry, picture));
                if (pictures.Count != 1)
                    return false;
                XElement blip = pictures[0].Item2.Element(Xdr + "blipFill")?.Element(Drawing + "blip");
                string id = (string)blip?.Attribute(Rel + "embed");
                if (id == null || blip.Attribute(Rel + "link") != null)
                    return false;
                XElement crop = blip.Parent.Element(Drawing + "srcRect");
                if (crop != null && crop.Attributes().Any(a => a.Value != "0"))
                    return false;
                ZipArchiveEntry rels = zip.GetEntry("xl/drawings/_rels/" + pictures[0].Item1.Name + ".rels");
                if (rels == null)
                    return false;
                string target;
                using (Stream stream = rels.Open())
                {
                    XElement relationship = XDocument.Load(stream).Root.Elements(PackageRel + "Relationship")
                        .SingleOrDefault(e => (string)e.Attribute("Id") == id);
                    if (relationship == null || (string)relationship.Attribute("Type") != Rel.NamespaceName + "/image"
                        || relationship.Attribute("TargetMode") != null)
                        return false;
                    target = (string)relationship.Attribute("Target");
                }
                if (target == null || !Regex.IsMatch(target, @"\A\.\./media/image[0-9]+\.png\z"))
                    return false;
                ZipArchiveEntry media = zip.GetEntry("xl/" + target.Substring(3));
                if (media == null || media.Length > 4 * 1024 * 1024)
                    return false;
                using (Stream stream = media.Open())
                using (Bitmap actual = new Bitmap(stream))
                using (Bitmap expected = Render(graph))
                {
                    if (actual.Size != expected.Size)
                        return false;
                    for (int y = 0; y < actual.Height; y++)
                        for (int x = 0; x < actual.Width; x++)
                            if (actual.GetPixel(x, y) != expected.GetPixel(x, y))
                                return false;
                    return true;
                }
            }
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value))
                Marshal.ReleaseComObject(value);
        }
    }
}
