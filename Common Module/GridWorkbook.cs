using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Xml;

namespace SWOT_MFG
{
    internal static class GridWorkbook
    {
        private const string Sheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

        internal static void Save(string path, List<string> names, List<string[]> rows, int[] indices)
        {
            if (rows.Count > 1048575 || indices.Length > 16384)
                throw new InvalidOperationException("Filter the view to fit within one Excel worksheet.");
            var temporary = Path.Combine(Path.GetDirectoryName(path), Path.GetRandomFileName());
            try
            {
                using (var package = Package.Open(temporary, FileMode.CreateNew, FileAccess.ReadWrite))
                {
                    var book = package.CreatePart(new Uri("/xl/workbook.xml", UriKind.Relative),
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", CompressionOption.Normal);
                    var data = package.CreatePart(new Uri("/xl/worksheets/sheet1.xml", UriKind.Relative),
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml", CompressionOption.Normal);
                    package.CreateRelationship(book.Uri, TargetMode.Internal, Rel + "officeDocument");
                    var link = book.CreateRelationship(new Uri("worksheets/sheet1.xml", UriKind.Relative), TargetMode.Internal, Rel + "worksheet");
                    var settings = new XmlWriterSettings { CloseOutput = true, CheckCharacters = true };
                    using (var writer = XmlWriter.Create(book.GetStream(), settings))
                    {
                        writer.WriteStartElement("workbook", Sheet);
                        writer.WriteStartElement("sheets", Sheet);
                        writer.WriteStartElement("sheet", Sheet);
                        writer.WriteAttributeString("name", "ISmart");
                        writer.WriteAttributeString("sheetId", "1");
                        writer.WriteAttributeString("r", "id", Rel.TrimEnd('/'), link.Id);
                        writer.WriteEndElement();
                        writer.WriteEndElement();
                        writer.WriteEndElement();
                    }
                    using (var writer = XmlWriter.Create(data.GetStream(), settings))
                    {
                        writer.WriteStartElement("worksheet", Sheet);
                        writer.WriteStartElement("sheetViews", Sheet);
                        writer.WriteStartElement("sheetView", Sheet);
                        writer.WriteAttributeString("workbookViewId", "0");
                        writer.WriteStartElement("pane", Sheet);
                        writer.WriteAttributeString("ySplit", "1");
                        writer.WriteAttributeString("topLeftCell", "A2");
                        writer.WriteAttributeString("activePane", "bottomLeft");
                        writer.WriteAttributeString("state", "frozen");
                        writer.WriteEndElement();
                        writer.WriteEndElement();
                        writer.WriteEndElement();
                        writer.WriteStartElement("cols", Sheet);
                        for (int i = 0; i < indices.Length; i++)
                        {
                            var column = (i + 1).ToString(CultureInfo.InvariantCulture);
                            writer.WriteStartElement("col", Sheet);
                            writer.WriteAttributeString("min", column);
                            writer.WriteAttributeString("max", column);
                            writer.WriteAttributeString("width", Math.Max(18, Math.Min(48, names[indices[i]].Length + 6)).ToString(CultureInfo.InvariantCulture));
                            writer.WriteAttributeString("customWidth", "1");
                            writer.WriteEndElement();
                        }
                        writer.WriteEndElement();
                        writer.WriteStartElement("sheetData", Sheet);
                        WriteRow(writer, indices.Select(i => names[i]));
                        foreach (var row in rows) WriteRow(writer, indices.Select(i => row[i]));
                        writer.WriteEndElement();
                        string last = "";
                        for (int n = indices.Length; n > 0; n = (n - 1) / 26) last = (char)('A' + (n - 1) % 26) + last;
                        writer.WriteStartElement("autoFilter", Sheet);
                        writer.WriteAttributeString("ref", "A1:" + last + (rows.Count + 1).ToString(CultureInfo.InvariantCulture));
                        writer.WriteEndElement();
                        writer.WriteEndElement();
                    }
                }
                if (File.Exists(path)) File.Replace(temporary, path, null);
                else File.Move(temporary, path);
            }
            finally { if (File.Exists(temporary)) File.Delete(temporary); }
        }

        private static void WriteRow(XmlWriter writer, IEnumerable<string> values)
        {
            writer.WriteStartElement("row", Sheet);
            foreach (var value in values)
            {
                if (value.Length > 32767) throw new InvalidOperationException("A cell exceeds the Excel limit of 32,767 characters.");
                // Keep displayed IDs, leading zeros and formula-like text literal.
                writer.WriteStartElement("c", Sheet);
                writer.WriteAttributeString("t", "inlineStr");
                writer.WriteStartElement("is", Sheet);
                writer.WriteStartElement("t", Sheet);
                writer.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
                writer.WriteString(value);
                writer.WriteEndElement();
                writer.WriteEndElement();
                writer.WriteEndElement();
            }
            writer.WriteEndElement();
        }
    }
}
