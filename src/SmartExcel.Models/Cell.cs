namespace SmartExcel.Models;

public record struct CellCoordinate(int Row, int Column)
{
    public override string ToString() => $"{GetColumnName(Column)}{Row + 1}";

        private static string GetColumnName(int columnNumber)
        {
            string columnName = string.Empty;
            while (columnNumber >= 0)
            {
                int modulo = (columnNumber) % 26;
                columnName = (char)('A' + modulo) + columnName;
                columnNumber = (columnNumber / 26) - 1;
            }
            return columnName;
        }

        public static CellCoordinate Parse(string address)
        {
            var match = System.Text.RegularExpressions.Regex.Match(address.ToUpper(), @"^([A-Z]+)(\d+)$");
            if (!match.Success) return new CellCoordinate(-1, -1);

            string colStr = match.Groups[1].Value;
            int row = int.Parse(match.Groups[2].Value) - 1;

            int col = 0;
            foreach (char c in colStr)
            {
                col = col * 26 + (c - 'A' + 1);
            }
            return new CellCoordinate(row, col - 1);
        }
}

public enum CellValueType
{
    Empty,
    Number,
    String,
    Boolean,
    Error,
    DateTime
}

public class Cell
{
    public CellCoordinate Coordinate { get; set; }
    public string? RawValue { get; set; }
    public string? Formula { get; set; }
    public object? ComputedValue { get; set; }
    public CellValueType ValueType { get; set; }
    public string? ErrorMessage { get; set; }
    
    // Modern UI Properties
    public string BackgroundColor { get; set; } = "#FFFFFF";
    public string TextColor { get; set; } = "#000000";
    public bool IsBold { get; set; }
    public bool IsLocked { get; set; }
}
