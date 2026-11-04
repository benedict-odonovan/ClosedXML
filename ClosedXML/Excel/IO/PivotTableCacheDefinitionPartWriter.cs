#nullable disable

using ClosedXML.Utils;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Xml;
using ClosedXML.Extensions;
using static ClosedXML.Excel.XLWorkbook;

namespace ClosedXML.Excel.IO
{
    internal class PivotTableCacheDefinitionPartWriter
    {
        /// <summary>
        /// Build the cache definition DOM, except for the shared items of fields. Those can be most of
        /// the definition (every distinct value of every field), so they are returned to be written
        /// straight into the part by <see cref="WriteContent"/>, instead of as a DOM.
        /// </summary>
        /// <returns>Shared items to write into each <c>sharedItems</c> element of the DOM.</returns>
        internal static Dictionary<SharedItems, XLCellValue[]> GenerateContent(
            PivotTableCacheDefinitionPart pivotTableCacheDefinitionPart,
            XLPivotCache pivotCache,
            SaveContext context)
        {
            var sharedItemsToWrite = new Dictionary<SharedItems, XLCellValue[]>();

            var pivotCacheDefinition = pivotTableCacheDefinitionPart.PivotCacheDefinition;

            if (pivotCacheDefinition == null)
            {
                pivotCacheDefinition = new PivotCacheDefinition { Id = "rId1" };

                pivotCacheDefinition.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                pivotTableCacheDefinitionPart.PivotCacheDefinition = pivotCacheDefinition;
            }

            #region CreatedVersion

            byte createdVersion = XLConstants.PivotTable.CreatedVersion;

            if (pivotCacheDefinition.CreatedVersion?.HasValue ?? false)
                pivotCacheDefinition.CreatedVersion = Math.Max(createdVersion, pivotCacheDefinition.CreatedVersion.Value);
            else
                pivotCacheDefinition.CreatedVersion = createdVersion;

            #endregion CreatedVersion

            #region RefreshedVersion

            byte refreshedVersion = XLConstants.PivotTable.RefreshedVersion;
            if (pivotCacheDefinition.RefreshedVersion?.HasValue ?? false)
                pivotCacheDefinition.RefreshedVersion = Math.Max(refreshedVersion, pivotCacheDefinition.RefreshedVersion.Value);
            else
                pivotCacheDefinition.RefreshedVersion = refreshedVersion;

            #endregion RefreshedVersion

            #region MinRefreshableVersion

            byte minRefreshableVersion = 3;
            if (pivotCacheDefinition.MinRefreshableVersion?.HasValue ?? false)
                pivotCacheDefinition.MinRefreshableVersion = Math.Max(minRefreshableVersion, pivotCacheDefinition.MinRefreshableVersion.Value);
            else
                pivotCacheDefinition.MinRefreshableVersion = minRefreshableVersion;

            #endregion MinRefreshableVersion

            pivotCacheDefinition.SaveData = pivotCache.SaveSourceData;

            // The id is the relationship to the records part, which isn't written when records were dropped.
            if (!pivotCache.HasRecords)
                pivotCacheDefinition.Id = null;
            pivotCacheDefinition.RefreshOnLoad = true; //pt.RefreshDataOnOpen

            if (pivotCache.ItemsToRetainPerField == XLItemsToRetain.None)
                pivotCacheDefinition.MissingItemsLimit = 0U;
            else if (pivotCache.ItemsToRetainPerField == XLItemsToRetain.Max)
                pivotCacheDefinition.MissingItemsLimit = XLHelper.MaxRowNumber;

            // Begin CacheSource
            var cacheSource = new CacheSource();

            if (pivotCache.Source is XLPivotSourceReference localSource)
            {
                // Do not quote worksheet name with whitespace here - issue #955
                var worksheetSource = localSource.UsesName
                    ? new WorksheetSource { Name = localSource.Name }
                    : new WorksheetSource { Reference = localSource.Area.Value.Area.ToString(), Sheet = localSource.Area.Value.Name };
                cacheSource.Type = SourceValues.Worksheet;
                cacheSource.AddChild(worksheetSource);
            }
            else if (pivotCache.Source is XLPivotSourceExternalWorkbook externalSource)
            {
                var worksheetSource = externalSource.UsesName
                    ? new WorksheetSource { Id = externalSource.RelId, Name = externalSource.TableOrName }
                    : new WorksheetSource { Id = externalSource.RelId, Sheet = externalSource.Area.Value.Name, Reference = externalSource.Area.Value.Area.ToString() };
                cacheSource.Type = SourceValues.Worksheet;
                cacheSource.AddChild(worksheetSource);
            }
            else if (pivotCache.Source is XLPivotSourceConnection connectionSource)
            {
                cacheSource.Type = SourceValues.External;
                cacheSource.ConnectionId = connectionSource.ConnectionId;
            }
            else if (pivotCache.Source is XLPivotSourceConsolidation consolidationSource)
            {
                cacheSource.Type = SourceValues.Consolidation;
                var consolidation = new Consolidation
                {
                    AutoPage = consolidationSource.AutoPage
                };

                // OpenXML SDK has few bugs here. Use AppendChild to add more children, AddChild keeps only one child. 
                if (consolidationSource.Pages.Count > 0)
                {
                    var pages = new Pages();
                    foreach (var xlPageFilter in consolidationSource.Pages)
                    {
                        var page = new Page();
                        foreach (var xlPageItem in xlPageFilter.PageItems)
                            page.AppendChild(new PageItem { Name = xlPageItem });

                        pages.AppendChild(page);
                    }

                    consolidation.AddChild(pages);
                }

                var rangeSets = new RangeSets();
                foreach (var xlRangeSet in consolidationSource.RangeSets)
                {
                    var indexes = xlRangeSet.Indexes;
                    var rangeSet = new RangeSet
                    {
                        FieldItemIndexPage1 = indexes.Count > 0 ? indexes[0] : null,
                        FieldItemIndexPage2 = indexes.Count > 1 ? indexes[1] : null,
                        FieldItemIndexPage3 = indexes.Count > 2 ? indexes[2] : null,
                        FieldItemIndexPage4 = indexes.Count > 3 ? indexes[3] : null,
                    };

                    // Properties can't be set to null and be skipped, OpenXML SDK would
                    // write out empty string. Don't touch them unless setting a value.
                    if (xlRangeSet.RelId is not null)
                        rangeSet.Id = xlRangeSet.RelId;

                    if (xlRangeSet.UsesName)
                    {
                        rangeSet.Name = xlRangeSet.TableOrName;
                    }
                    else
                    {
                        var rangeArea = xlRangeSet.Area.Value;
                        rangeSet.Sheet = rangeArea.Name;
                        rangeSet.Reference = rangeArea.Area.ToString();
                    }

                    rangeSets.AppendChild(rangeSet);
                }

                consolidation.AddChild(rangeSets);
                cacheSource.AddChild(consolidation);
            }
            else if (pivotCache.Source is XLPivotSourceScenario)
            {
                cacheSource.Type = SourceValues.Scenario;
            }
            else
            {
                throw new UnreachableException();
            }

            pivotCacheDefinition.CacheSource = cacheSource;

            // End CacheSource

            // Begin CacheFields
            var cacheFields = pivotCacheDefinition.CacheFields;
            if (cacheFields == null)
            {
                cacheFields = new CacheFields();
                pivotCacheDefinition.CacheFields = cacheFields;
            }

            for (var fieldIdx = 0; fieldIdx < pivotCache.FieldCount; ++fieldIdx)
            {
                var cacheFieldName = pivotCache.FieldNames[fieldIdx];
                var fieldValues = pivotCache.GetFieldValues(fieldIdx);
                var xlSharedItems = pivotCache.GetFieldSharedItems(fieldIdx)
                    .GetCellValues()
                    .ToArray();

                // .CacheFields is cleared when workbook is begin saved
                // So if there are any entries, it would be from previous pivot tables
                // with an identical source range.
                // When pivot sources get its refactoring, this will not be necessary
                var cacheField = pivotCacheDefinition
                    .CacheFields
                    .Elements<CacheField>()
                    .FirstOrDefault(f => f.Name == cacheFieldName);

                if (cacheField == null)
                {
                    cacheField = new CacheField
                    {
                        Name = cacheFieldName,
                        SharedItems = new SharedItems()
                    };
                    cacheFields.AppendChild(cacheField);
                }
                var sharedItems = cacheField.SharedItems;

                var stats = fieldValues.Stats;

                sharedItems.Count = fieldValues.SharedCount != 0 ? checked((uint)xlSharedItems.Length) : null;

                // https://docs.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.shareditems?view=openxml-2.8.1#remarks
                // The following attributes are not required or used if there are no items in sharedItems.
                // - containsBlank
                // - containsSemiMixedTypes
                // - containsMixedTypes
                // - longText

                // Specifies a boolean value that indicates whether this field contains a blank value.
                sharedItems.ContainsBlank = OpenXmlHelper.GetBooleanValue(stats.ContainsBlank, false);

                sharedItems.ContainsDate = OpenXmlHelper.GetBooleanValue(stats.ContainsDate, false);

                // Remember: Blank is not a type in OOXML, but is a value
                var typesCount = 0;
                if (stats.ContainsNumber)
                    typesCount++;

                if (stats.ContainsString)
                    typesCount++;

                if (stats.ContainsDate)
                    typesCount++;

                // ISO29500: Specifies a boolean value that indicates whether this field contains more than one data type.
                // MS-OI29500: In Office, the containsMixedTypes attribute assumes that boolean and error shall be considered part of the string type.
                sharedItems.ContainsMixedTypes = OpenXmlHelper.GetBooleanValue(typesCount > 1, false);

                // ISO29500: Specifies a boolean value that indicates that the field contains at least one value that is not a date.
                var containsNonDate = stats.ContainsString || stats.ContainsNumber;
                sharedItems.ContainsNonDate = OpenXmlHelper.GetBooleanValue(containsNonDate, true);

                // Excel will have to repair the cache definition, if both @containsNumber and @containsDate are specified. Likely because
                // ultimately they are both numbers, but date has preference.
                if (stats.ContainsDate)
                {
                    // If the field contains a date, the number values are considered serial date times.

                    // This is an exception to the "1900 is a leap year". Values are saved correctly, i.e starting at 1899-12-30.
                    long? minValueAsDateTime = stats.MinValue is not null ? DateTime.FromOADate(stats.MinValue.Value).Ticks : null;
                    long? maxValueAsDateTime = stats.MaxValue is not null ? DateTime.FromOADate(stats.MaxValue.Value).Ticks : null;

                    long? minDateTicks = Min(stats.MinDate?.Ticks, minValueAsDateTime);
                    long? maxDateTicks = Max(stats.MaxDate?.Ticks, maxValueAsDateTime);

                    // @minDate/@maxDate can be present, only if at least one child is a d element.
                    sharedItems.MinDate = minDateTicks is not null ? new DateTime(minDateTicks.Value) : null;
                    sharedItems.MaxDate = maxDateTicks is not null ? new DateTime(maxDateTicks.Value) : null;

                    static long? Min(long? val1, long? val2)
                    {
                        if (val1 is null || val2 is null)
                            return val1 ?? val2;

                        return Math.Min(val1.Value, val2.Value);
                    }

                    static long? Max(long? val1, long? val2)
                    {
                        if (val1 is null || val2 is null)
                            return val1 ?? val2;

                        return Math.Max(val1.Value, val2.Value);
                    }
                }
                else if (stats.ContainsNumber)
                {
                    // Don't indicate that date field with numbers contains numbers, Excel would refuse to load the file
                    sharedItems.ContainsNumber = OpenXmlHelper.GetBooleanValue(stats.ContainsNumber, false);

                    // @containsInteger has a prerequisite @containsNumber, MS-OI29500: In Office, @containsNumber shall be 1 or true when @containsInteger is specified.
                    // MS-OI29500: In Office, a value of 1 or true for the containsInteger attribute indicates this field contains only integer values and does not contain non - integer numeric values.
                    sharedItems.ContainsInteger = OpenXmlHelper.GetBooleanValue(stats.ContainsInteger, false);

                    sharedItems.MinValue = stats.MinValue;
                    sharedItems.MaxValue = stats.MaxValue;
                }

                // ISO29500: A value of 1 or true indicates at least one text value, and can also contain a mix of other data types and blank values.
                // MS-OI29500: Office expects that the containsSemiMixedTypes attribute is true when the field contains text, blank, boolean or error values.
                var containsSemiMixedTypes = stats.ContainsString || stats.ContainsBlank;
                sharedItems.ContainsSemiMixedTypes = OpenXmlHelper.GetBooleanValue(containsSemiMixedTypes, true);

                // MS-OI29500: In Office, boolean and error are considered strings in the context of the containsString attribute.
                sharedItems.ContainsString = OpenXmlHelper.GetBooleanValue(stats.ContainsString, true);

                sharedItems.LongText = OpenXmlHelper.GetBooleanValue(stats.LongText, false);

                sharedItems.RemoveAllChildren();
                sharedItemsToWrite[sharedItems] = xlSharedItems;
            }

            // End CacheFields

            return sharedItemsToWrite;
        }

        /// <summary>
        /// Write the DOM built by <see cref="GenerateContent"/> into its part, with the shared items
        /// added as it goes. The DOM is unloaded, so the SDK doesn't keep it (and save it again)
        /// until the package is closed.
        /// </summary>
        internal static void WriteContent(
            PivotTableCacheDefinitionPart pivotTableCacheDefinitionPart,
            Dictionary<SharedItems, XLCellValue[]> sharedItemsToWrite)
        {
            var pivotCacheDefinition = pivotTableCacheDefinitionPart.PivotCacheDefinition;

            // Without shared items, the DOM is small. Serialize it, then copy it node by node into the
            // part, writing each field's shared items into its (empty) sharedItems element.
            var sharedItemsInOrder = pivotCacheDefinition.Descendants<SharedItems>()
                .Select(sharedItems => sharedItemsToWrite.TryGetValue(sharedItems, out var items) ? items : Array.Empty<XLCellValue>())
                .ToList();

            byte[] dom;
            using (var domStream = new MemoryStream())
            {
                pivotCacheDefinition.Save(domStream);
                dom = domStream.ToArray();
            }

            pivotTableCacheDefinitionPart.UnloadRootElement();

            var settings = new XmlWriterSettings { Encoding = XLHelper.NoBomUTF8 };
            using var reader = XmlReader.Create(new MemoryStream(dom));
            using var partStream = pivotTableCacheDefinitionPart.GetStream(FileMode.Create);
            using var xml = XmlWriter.Create(partStream, settings);

            var sharedItemsIdx = 0;
            while (reader.Read())
            {
                switch (reader.NodeType)
                {
                    case XmlNodeType.Element:
                        var isEmpty = reader.IsEmptyElement;
                        var isSharedItems = reader.LocalName == "sharedItems" && reader.NamespaceURI == OpenXmlConst.Main2006SsNs;
                        xml.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                        xml.WriteAttributes(reader, true);
                        if (isSharedItems)
                        {
                            foreach (var value in sharedItemsInOrder[sharedItemsIdx++])
                                CreateSharedItem(value).WriteTo(xml);
                        }

                        if (isEmpty)
                            xml.WriteEndElement();
                        break;
                    case XmlNodeType.EndElement:
                        xml.WriteFullEndElement();
                        break;
                    case XmlNodeType.Text:
                        xml.WriteString(reader.Value);
                        break;
                    case XmlNodeType.Whitespace:
                    case XmlNodeType.SignificantWhitespace:
                        xml.WriteWhitespace(reader.Value);
                        break;
                    case XmlNodeType.XmlDeclaration:
                        // The writer writes the same declaration as the SDK, apart from standalone, which
                        // the SDK keeps from a loaded part.
                        if (reader.GetAttribute("standalone") is { } standalone)
                            xml.WriteStartDocument(standalone == "yes");
                        break;
                    default:
                        throw new InvalidOperationException($"Unexpected {reader.NodeType} in a pivot cache definition.");
                }
            }
        }

        /// <summary>
        /// A shared item element for a value. Each is written and dropped straight away, but going
        /// through the SDK element keeps the XML exactly as when the items were part of the DOM.
        /// </summary>
        private static OpenXmlElement CreateSharedItem(XLCellValue value)
        {
            return value.Type switch
            {
                XLDataType.Blank => new MissingItem(),
                XLDataType.Boolean => new BooleanItem { Val = value.GetBoolean() },
                XLDataType.Number => new NumberItem { Val = value.GetNumber() },
                XLDataType.Text => new StringItem { Val = value.GetText() },
                XLDataType.Error => new ErrorItem { Val = value.GetError().ToDisplayString() },
                XLDataType.DateTime => new DateTimeItem { Val = value.GetDateTime() },
                XLDataType.TimeSpan => new DateTimeItem { Val = DateTime.FromOADate(value.GetUnifiedNumber()) },
                _ => throw new InvalidOperationException()
            };
        }
    }
}
