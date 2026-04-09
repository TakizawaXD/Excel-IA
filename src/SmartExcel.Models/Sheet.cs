using System.Collections.Concurrent;

namespace SmartExcel.Models;

public class Sheet
{
    public string Name { get; set; } = "Sheet1";
    
    // Sparse storage: row index -> (column index -> cell)
    // Using ConcurrentDictionary for thread-safety during parallel recalculation
    public ConcurrentDictionary<int, ConcurrentDictionary<int, Cell>> Cells { get; } = new();

    public Cell GetOrCreateCell(int row, int col)
    {
        var rowDict = Cells.GetOrAdd(row, _ => new ConcurrentDictionary<int, Cell>());
        return rowDict.GetOrAdd(col, c => new Cell { Coordinate = new CellCoordinate(row, c) });
    }

    public Cell? GetCell(int row, int col)
    {
        if (Cells.TryGetValue(row, out var rowDict) && rowDict.TryGetValue(col, out var cell))
        {
            return cell;
        }
        return null;
    }
}

public class Workbook
{
    public List<Sheet> Sheets { get; } = new();
    public string? FilePath { get; set; }
    
    public Workbook()
    {
        Sheets.Add(new Sheet { Name = "Sheet1" });
    }
}
