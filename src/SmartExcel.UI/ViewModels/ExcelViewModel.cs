using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using SmartExcel.Core;
using SmartExcel.Models;
using SmartExcel.Infrastructure;
using System.Collections.ObjectModel;
using System.Linq;
using System.Threading.Tasks;

namespace SmartExcel.UI.ViewModels;

public partial class ExcelViewModel : ObservableObject
{
    private readonly Workbook _workbook;
    private readonly FormulaEngine _engine;
    private readonly DependencyGraph _graph;
    private readonly UpdateService _updateService;

    [ObservableProperty]
    private Sheet _currentSheet;

    [ObservableProperty]
    private string _formulaBarText = string.Empty;

    [ObservableProperty]
    private Cell? _selectedCell;

    [ObservableProperty]
    private int _selectedRow;

    [ObservableProperty]
    private int _selectedColumn;

    [ObservableProperty]
    private int _selectionEndRow;

    [ObservableProperty]
    private int _selectionEndColumn;
    
    [ObservableProperty]
    private bool _isSelecting;

    [ObservableProperty]
    private bool _isWelcomeVisible = true;

    [ObservableProperty]
    private ObservableCollection<Sheet> _sheets;

    [ObservableProperty]
    private bool _isUpdateAvailable;

    [ObservableProperty]
    private double _updateProgress;

    [ObservableProperty]
    private string _updateStatus = "Listo";

    [ObservableProperty]
    private bool _isEditing;

    [ObservableProperty]
    private string _editText = string.Empty;

    public ObservableCollection<string> ColumnHeaders { get; } = new();
    public ObservableCollection<int> RowHeaders { get; } = new();

    public string SelectedCellAddress => SelectedCell?.Coordinate.ToString() ?? "A1";

    public ExcelViewModel()
    {
        _workbook = new Workbook();
        _graph = new DependencyGraph();
        _engine = new FormulaEngine(_graph);
        _updateService = new UpdateService();
        
        _sheets = new ObservableCollection<Sheet>();
        foreach (var s in _workbook.Sheets) _sheets.Add(s);
        
        _currentSheet = _sheets[0];
        _selectedCell = _currentSheet.GetCell(0, 0);
        
        InitializeHeaders();
        InitializeDemoData();
    }
    
    partial void OnSelectedRowChanged(int value) => UpdateSelection();
    partial void OnSelectedColumnChanged(int value) => UpdateSelection();

    private void UpdateSelection()
    {
        SelectedCell = CurrentSheet.GetOrCreateCell(SelectedRow, SelectedColumn);
        FormulaBarText = SelectedCell.Formula ?? SelectedCell.RawValue ?? string.Empty;
        OnPropertyChanged(nameof(SelectedCellAddress));
    }

    private void InitializeHeaders()
    {
        for (int i = 0; i < 50; i++) ColumnHeaders.Add(GetColumnName(i));
        for (int i = 1; i <= 100; i++) RowHeaders.Add(i);
    }

    private string GetColumnName(int columnNumber)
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

    private void InitializeDemoData()
    {
        var c1 = CurrentSheet.GetOrCreateCell(0, 0);
        c1.RawValue = "10";
        _engine.EvaluateCell(c1, CurrentSheet);
    }

    [RelayCommand]
    private void UpdateCell()
    {
        if (SelectedCell != null)
        {
            SelectedCell.Formula = FormulaBarText.StartsWith("=") ? FormulaBarText : null;
            if (SelectedCell.Formula == null) SelectedCell.RawValue = FormulaBarText;
            _engine.EvaluateCell(SelectedCell, CurrentSheet);
            IsEditing = false;
        }
    }

    [RelayCommand]
    private void BeginEdit(object? parameter)
    {
        DismissWelcome();
        if (SelectedCell != null)
        {
            IsEditing = true;
            EditText = FormulaBarText;
        }
    }

    [RelayCommand]
    private void CommitEdit()
    {
        FormulaBarText = EditText;
        UpdateCell();
        IsEditing = false;
    }

    [RelayCommand]
    private void CancelEdit() => IsEditing = false;

    [RelayCommand]
    private void AddSheet()
    {
        var newSheet = new Sheet { Name = $"Hoja{Sheets.Count + 1}" };
        _workbook.Sheets.Add(newSheet);
        Sheets.Add(newSheet);
    }

    [RelayCommand]
    private async Task CheckForUpdates()
    {
        var (available, url, version) = await _updateService.CheckForUpdatesAsync();
        IsUpdateAvailable = available;
        UpdateStatus = available ? $"Versión {version} disponible." : "Actualizado";
    }

    [RelayCommand]
    private async Task DownloadAndInstallUpdate()
    {
        var (available, url, version) = await _updateService.CheckForUpdatesAsync();
        if (available && url != null)
        {
            var path = await _updateService.DownloadUpdateAsync(url, p => UpdateProgress = p);
            if (path != null) _updateService.InstallUpdate(path);
        }
    }

    [RelayCommand]
    private void DismissWelcome() => IsWelcomeVisible = false;

    [RelayCommand]
    private void AutoFill(object? parameter)
    {
        if (parameter is int[] range && range.Length == 4)
        {
            // Simple logic to copy value/formula
            var source = CurrentSheet.GetCell(range[0], range[1]);
            if (source != null)
            {
                for (int r = range[0]; r <= range[2]; r++)
                {
                    for (int c = range[1]; c <= range[3]; c++)
                    {
                        if (r == range[0] && c == range[1]) continue;
                        var target = CurrentSheet.GetOrCreateCell(r, c);
                        target.Formula = source.Formula;
                        target.RawValue = source.RawValue;
                        _engine.EvaluateCell(target, CurrentSheet);
                    }
                }
            }
        }
    }
}
