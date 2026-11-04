#nullable disable

using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml;
using static ClosedXML.Excel.XLWorkbook;

namespace ClosedXML.Excel.IO
{
    internal class CalculationChainPartWriter
    {
        internal static void GenerateContent(WorkbookPart workbookPart, XLWorkbook workbook, SaveContext context)
        {
            if (workbookPart.CalculationChainPart == null)
                workbookPart.AddNewPart<CalculationChainPart>(context.RelIdGenerator.GetNext(RelType.Workbook));

            if (workbookPart.CalculationChainPart.CalculationChain == null)
                workbookPart.CalculationChainPart.CalculationChain = new CalculationChain();

            var calculationChain = workbookPart.CalculationChainPart.CalculationChain;
            calculationChain.RemoveAllChildren<CalculationCell>();

            // A cell per formula cell can be hundreds of thousands of elements, and the SDK keeps a part's
            // DOM until the package is closed, so write the cells straight into the part - unless a loaded
            // chain has other content (e.g. extLst), which then keeps its place as before.
            if (!calculationChain.HasChildren)
            {
                var written = WriteContent(workbookPart.CalculationChainPart, GetCalculationCells(workbook));
                if (written == 0)
                    workbookPart.DeletePart(workbookPart.CalculationChainPart);

                return;
            }

            foreach (var calculationCell in GetCalculationCells(workbook))
                calculationChain.AppendChild(calculationCell);

            if (!calculationChain.Any())
                workbookPart.DeletePart(workbookPart.CalculationChainPart);
        }

        /// <summary>
        /// Cells of the calculation chain, created one at a time.
        /// </summary>
        private static IEnumerable<CalculationCell> GetCalculationCells(XLWorkbook workbook)
        {
            foreach (var worksheet in workbook.WorksheetsInternal)
            {
                foreach (var c in worksheet.Internals.CellsCollection.GetCells().Where(c => c.HasFormula))
                {
                    if (c.Formula.Type == FormulaType.DataTable)
                    {
                        // Do nothing, Excel doesn't generate calc chain for data table
                    }
                    else if (c.HasArrayFormula)
                    {
                        if (c.FormulaReference == null)
                            c.FormulaReference = c.AsRange().RangeAddress;

                        if (c.FormulaReference.FirstAddress.Equals(c.Address))
                        {
                            var cc = new CalculationCell
                            {
                                CellReference = c.Address.ToString(),
                                SheetId = (Int32)worksheet.SheetId
                            };

                            cc.Array = true;
                            yield return cc;

                            foreach (var childCell in worksheet.Range(c.FormulaReference).Cells())
                            {
                                yield return new CalculationCell
                                {
                                    CellReference = childCell.Address.ToString(),
                                    SheetId = (Int32)worksheet.SheetId,
                                };
                            }
                        }
                    }
                    else
                    {
                        yield return new CalculationCell
                        {
                            CellReference = c.Address.ToString(),
                            SheetId = (Int32)worksheet.SheetId
                        };
                    }
                }
            }
        }

        /// <summary>
        /// Write the (empty) calculation chain DOM into its part with the cells added, and unload the DOM.
        /// Each cell is written through its SDK element, so the XML is the same as from the DOM.
        /// </summary>
        /// <returns>Number of cells written.</returns>
        private static int WriteContent(CalculationChainPart calculationChainPart, IEnumerable<CalculationCell> cells)
        {
            byte[] dom;
            using (var domStream = new MemoryStream())
            {
                calculationChainPart.CalculationChain.Save(domStream);
                dom = domStream.ToArray();
            }

            calculationChainPart.UnloadRootElement();

            var written = 0;
            var settings = new XmlWriterSettings { Encoding = XLHelper.NoBomUTF8 };
            using var reader = XmlReader.Create(new MemoryStream(dom));
            using var partStream = calculationChainPart.GetStream(FileMode.Create);
            using var xml = XmlWriter.Create(partStream, settings);
            while (reader.Read())
            {
                switch (reader.NodeType)
                {
                    case XmlNodeType.Element:
                        // The root is the only element, as the chain has no children.
                        var isEmpty = reader.IsEmptyElement;
                        xml.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                        xml.WriteAttributes(reader, true);
                        foreach (var cell in cells)
                        {
                            cell.WriteTo(xml);
                            written++;
                        }

                        if (isEmpty)
                            xml.WriteEndElement();
                        break;
                    case XmlNodeType.EndElement:
                        xml.WriteFullEndElement();
                        break;
                    case XmlNodeType.XmlDeclaration:
                        // The writer writes the same declaration as the SDK, apart from standalone, which
                        // the SDK keeps from a loaded part.
                        if (reader.GetAttribute("standalone") is { } standalone)
                            xml.WriteStartDocument(standalone == "yes");
                        break;
                    case XmlNodeType.Whitespace:
                    case XmlNodeType.SignificantWhitespace:
                        xml.WriteWhitespace(reader.Value);
                        break;
                    default:
                        throw new InvalidOperationException($"Unexpected {reader.NodeType} in a calculation chain.");
                }
            }

            return written;
        }
    }
}
