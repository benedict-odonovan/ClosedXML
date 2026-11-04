using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.PivotTables
{
    [TestFixture]
    public class XLPivotCacheTests
    {
        [Test]
        public void FieldNames_KeepNamesEvenWhenSourceChange()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var range = ws.FirstCell().InsertData(new[] { "Name", "Pie" });

            var pivotCache = wb.PivotCaches.Add(range);
            ws.Cell("A1").Value = "Pastry";

            Assert.AreEqual(new[] { "Name" }, pivotCache.FieldNames);
        }

        [Test]
        public void Refresh_UpdatesFieldNames()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var range = ws.FirstCell().InsertData(new[] { "Name", "Pie" });

            var pivotCache = wb.PivotCaches.Add(range);
            ws.Cell("A1").Value = "Pastry";
            pivotCache.Refresh();

            Assert.AreEqual(new[] { "Pastry" }, pivotCache.FieldNames);
        }

        [Test]
        public void Refresh_RetainsSetOptions()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var range = ws.FirstCell().InsertData(new[] { "Name", "Pie" });

            var pivotCache = wb.PivotCaches.Add(range);

            pivotCache.ItemsToRetainPerField = XLItemsToRetain.None;
            pivotCache.SaveSourceData = false;
            pivotCache.RefreshDataOnOpen = true;

            pivotCache.Refresh();

            Assert.AreEqual(XLItemsToRetain.None, pivotCache.ItemsToRetainPerField);
            Assert.AreEqual(false, pivotCache.SaveSourceData);
            Assert.AreEqual(true, pivotCache.RefreshDataOnOpen);
        }

        [Test]
        public void Refresh_RenamedFieldIsRemovedFromPivotTable()
        {
            // Pivot table has only field for Pastry, the dough is no longer in the pivot table after refresh
            TestHelper.CreateAndCompare(wb =>
            {
                var ws = wb.AddWorksheet();
                var range = ws.FirstCell().InsertData(new object[]
                {
                    ("Pastry", "Dough"),
                    ("Waffles", "Puff")
                });

                var table = range.CreateTable();

                var pivotTable = ws.PivotTables.Add("pvt", ws.Cell("D1"), table);
                pivotTable.RowLabels.Add("Pastry");
                pivotTable.RowLabels.Add("Dough");
                pivotTable.Values.Add("Pastry").SetSummaryFormula(XLPivotSummary.Count);

                ws.Cell("B1").Value = "Mixture";
                pivotTable.PivotCache.Refresh();
            }, @"Other\PivotTableReferenceFiles\RenamedFieldIsRemovedFromPivotTable-output.xlsx");
        }

        [Test]
        public void Preserve_field_statistics_even_without_source_data()
        {
            // Even though pivot table cache has no records in the workbook, it does contain
            // statistics about each field (e.g. types and min/max values). These are preserved
            // through load/save.
            // The cache fields in the file don't have any shared values or records, only stats,
            // and load/save preserves all Contains* flags and Min/Max values.
            TestHelper.LoadSaveAndCompare(
                @"Other\PivotTableReferenceFiles\PivotCacheWithoutSourceData-input.xlsx",
                @"Other\PivotTableReferenceFiles\PivotCacheWithoutSourceData-output.xlsx");
        }

        [Test]
        public void SaveSourceData_false_writes_no_records()
        {
            using var ms = SavePivotWorkbook(cache => cache.SaveSourceData = false);

            using var document = SpreadsheetDocument.Open(ms, isEditable: false);
            var cacheDefinitionPart = document.WorkbookPart!.PivotTableCacheDefinitionParts.Single();
            Assert.IsFalse(cacheDefinitionPart.PivotCacheDefinition.SaveData!.Value);
            Assert.IsNull(cacheDefinitionPart.PivotCacheDefinition.Id);
            Assert.IsNull(cacheDefinitionPart.PivotTableCacheRecordsPart);
        }

        [Test]
        public void SaveSourceData_set_back_to_true_writes_records_again()
        {
            using var ms = SavePivotWorkbook(cache =>
            {
                cache.SaveSourceData = false;
                cache.SaveSourceData = true;
            });

            using var document = SpreadsheetDocument.Open(ms, isEditable: false);
            var cacheDefinitionPart = document.WorkbookPart!.PivotTableCacheDefinitionParts.Single();
            var records = cacheDefinitionPart.PivotTableCacheRecordsPart!.PivotCacheRecords;
            Assert.AreEqual(3, records.ChildElements.Count);
        }

        [Test]
        public void SaveSourceData_false_workbook_can_be_loaded_and_saved()
        {
            using var ms = SavePivotWorkbook(cache => cache.SaveSourceData = false);

            using var wb = new XLWorkbook(ms);
            var cache = wb.PivotCaches.Single();
            Assert.IsFalse(cache.SaveSourceData);
            Assert.AreEqual(new[] { "Name", "Amount" }, cache.FieldNames);
            Assert.DoesNotThrow(() => wb.SaveAs(new MemoryStream()));
        }

        private static MemoryStream SavePivotWorkbook(System.Action<IXLPivotCache> setCache)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var range = ws.FirstCell().InsertTable(new object[]
            {
                new { Name = "Pie", Amount = 1 },
                new { Name = "Cake", Amount = 2 },
                new { Name = "Pie", Amount = 3 },
            });
            var pivot = wb.AddWorksheet().PivotTables.Add("Pivot", wb.Worksheet(2).FirstCell(), range);
            pivot.RowLabels.Add("Name");
            pivot.Values.Add("Amount");
            setCache(pivot.PivotCache);

            var ms = new MemoryStream();
            wb.SaveAs(ms);
            ms.Position = 0;
            return ms;
        }
    }
}
