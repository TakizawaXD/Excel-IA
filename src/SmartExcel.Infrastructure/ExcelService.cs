using ClosedXML.Excel;
using SmartExcel.Models;

namespace SmartExcel.Infrastructure;

public class ExcelService
{
    public void ExportToXlsx(Workbook workbook, string path)
    {
        using var xlWorkbook = new XLWorkbook();
        foreach (var sheet in workbook.Sheets)
        {
            var worksheet = xlWorkbook.Worksheets.Add(sheet.Name);
            foreach (var rowEntry in sheet.Cells)
            {
                foreach (var cellEntry in rowEntry.Value)
                {
                    var cell = cellEntry.Value;
                    var xlCell = worksheet.Cell(cell.Coordinate.Row + 1, cell.Coordinate.Column + 1);
                    
                    if (cell.Formula != null && cell.Formula.StartsWith("="))
                    {
                        xlCell.FormulaA1 = cell.Formula.Substring(1);
                    }
                    else
                    {
                        xlCell.Value = XLCellValue.FromObject(cell.ComputedValue ?? cell.RawValue ?? "");
                    }
                }
            }
        }
        xlWorkbook.SaveAs(path);
    }

    public Workbook ImportFromXlsx(string path)
    {
        var workbook = new Workbook();
        workbook.Sheets.Clear();
        workbook.FilePath = path;

        using var xlWorkbook = new XLWorkbook(path);
        foreach (var xlWorksheet in xlWorkbook.Worksheets)
        {
            var sheet = new Sheet { Name = xlWorksheet.Name };
            foreach (var xlCell in xlWorksheet.CellsUsed())
            {
                var row = xlCell.Address.RowNumber - 1;
                var col = xlCell.Address.ColumnNumber - 1;
                var cell = sheet.GetOrCreateCell(row, col);
                
                if (xlCell.HasFormula)
                {
                    cell.Formula = "=" + xlCell.FormulaA1;
                }
                else
                {
                    cell.RawValue = xlCell.Value.ToString();
                }
            }
            workbook.Sheets.Add(sheet);
        }
        return workbook;
    }
}
