using Clippit.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace Clippit.Tests.Excel;

public class XlsxTablesRowsTests
{
    [Test]
    [Arguments(null, null, "4,5,6")]
    [Arguments(null, 1u, "4,5")]
    [Arguments(0u, null, "3,4,5,6")]
    [Arguments(0u, 1u, "3,4,5")]
    public async Task XT001_TableRows_ExcludesOnlyTableHeaderAndTotals(
        uint? headerRowCount,
        uint? totalsRowCount,
        string expectedRowIds
    )
    {
        using var sDoc = CreateTableWorkbook(headerRowCount, totalsRowCount);

        var rowIds = sDoc.Table("MyTable").TableRows().Select(r => r.Row.RowId);

        await Assert.That(string.Join(",", rowIds)).IsEqualTo(expectedRowIds);
    }

    // Table A3:A6 on a sheet that also has rows 1-2 above it and rows 7-8 below it.
    private static SpreadsheetDocument CreateTableWorkbook(uint? headerRowCount, uint? totalsRowCount)
    {
        var sDoc = SpreadsheetDocument.Create(new MemoryStream(), SpreadsheetDocumentType.Workbook);
        var workbookPart = sDoc.AddWorkbookPart();
        var worksheetPart = workbookPart.AddNewPart<WorksheetPart>("rId1");
        worksheetPart.Worksheet = new Spreadsheet.Worksheet(
            new Spreadsheet.SheetData(Enumerable.Range(1, 8).Select(i => new Spreadsheet.Row { RowIndex = (uint)i }))
        );
        var table = new Spreadsheet.Table(
            new Spreadsheet.TableColumns(new Spreadsheet.TableColumn { Id = 1, Name = "Value" })
        )
        {
            Id = 1,
            Name = "MyTable",
            DisplayName = "MyTable",
            Reference = "A3:A6",
        };
        if (headerRowCount is not null)
        {
            table.HeaderRowCount = headerRowCount.Value;
        }
        if (totalsRowCount is not null)
        {
            table.TotalsRowCount = totalsRowCount.Value;
        }
        worksheetPart.AddNewPart<TableDefinitionPart>().Table = table;
        workbookPart.Workbook = new Spreadsheet.Workbook(
            new Spreadsheet.Sheets(
                new Spreadsheet.Sheet
                {
                    Name = "Sheet1",
                    SheetId = 1,
                    Id = "rId1",
                }
            )
        );
        sDoc.Save();
        return sDoc;
    }
}
