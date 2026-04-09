using System;
using System.Collections.Generic;
using System.Globalization;
using System.Windows;
using System.Windows.Media;
using SmartExcel.Models;

namespace SmartExcel.UI.Controls
{
    public class SmartExcelGrid : FrameworkElement
    {
        public static readonly DependencyProperty SheetProperty =
            DependencyProperty.Register("Sheet", typeof(Sheet), typeof(SmartExcelGrid), new PropertyMetadata(null, OnLayoutChanged));

        public Sheet Sheet
        {
            get => (Sheet)GetValue(SheetProperty);
            set => SetValue(SheetProperty, value);
        }
        public static readonly DependencyProperty RowsProperty =
            DependencyProperty.Register("Rows", typeof(int), typeof(SmartExcelGrid), new PropertyMetadata(100, OnLayoutChanged));

        public static readonly DependencyProperty ColumnsProperty =
            DependencyProperty.Register("Columns", typeof(int), typeof(SmartExcelGrid), new PropertyMetadata(26, OnLayoutChanged));

        public int Rows
        {
            get => (int)GetValue(RowsProperty);
            set => SetValue(RowsProperty, value);
        }

        public int Columns
        {
            get => (int)GetValue(ColumnsProperty);
            set => SetValue(ColumnsProperty, value);
        }

        public static readonly DependencyProperty SelectedRowProperty =
            DependencyProperty.Register("SelectedRow", typeof(int), typeof(SmartExcelGrid), new PropertyMetadata(0, OnLayoutChanged));

        public static readonly DependencyProperty SelectedColumnProperty =
            DependencyProperty.Register("SelectedColumn", typeof(int), typeof(SmartExcelGrid), new PropertyMetadata(0, OnLayoutChanged));

        public int SelectedRow
        {
            get => (int)GetValue(SelectedRowProperty);
            set => SetValue(SelectedRowProperty, value);
        }

        public int SelectedColumn
        {
            get => (int)GetValue(SelectedColumnProperty);
            set => SetValue(SelectedColumnProperty, value);
        }

        public static readonly DependencyProperty SelectionEndRowProperty =
            DependencyProperty.Register("SelectionEndRow", typeof(int), typeof(SmartExcelGrid), new PropertyMetadata(0, OnLayoutChanged));

        public static readonly DependencyProperty SelectionEndColumnProperty =
            DependencyProperty.Register("SelectionEndColumn", typeof(int), typeof(SmartExcelGrid), new PropertyMetadata(0, OnLayoutChanged));

        public int SelectionEndRow
        {
            get => (int)GetValue(SelectionEndRowProperty);
            set => SetValue(SelectionEndRowProperty, value);
        }

        public int SelectionEndColumn
        {
            get => (int)GetValue(SelectionEndColumnProperty);
            set => SetValue(SelectionEndColumnProperty, value);
        }

        private bool IsDraggingHandle = false;
        private int DragEndRow;
        private int DragEndColumn;
        private static readonly Pen DragPen = new Pen(new SolidColorBrush(Color.FromRgb(16, 124, 65)), 1) { DashStyle = DashStyles.Dash };

        public static readonly DependencyProperty IsEditingProperty =
            DependencyProperty.Register("IsEditing", typeof(bool), typeof(SmartExcelGrid), new PropertyMetadata(false, OnLayoutChanged));

        public bool IsEditing
        {
            get => (bool)GetValue(IsEditingProperty);
            set => SetValue(IsEditingProperty, value);
        }

        public static readonly DependencyProperty BeginEditCommandProperty =
            DependencyProperty.Register("BeginEditCommand", typeof(System.Windows.Input.ICommand), typeof(SmartExcelGrid));

        public System.Windows.Input.ICommand BeginEditCommand
        {
            get => (System.Windows.Input.ICommand)GetValue(BeginEditCommandProperty);
            set => SetValue(BeginEditCommandProperty, value);
        }

        public static readonly DependencyProperty CommitEditCommandProperty =
            DependencyProperty.Register("CommitEditCommand", typeof(System.Windows.Input.ICommand), typeof(SmartExcelGrid));

        public System.Windows.Input.ICommand CommitEditCommand
        {
            get => (System.Windows.Input.ICommand)GetValue(CommitEditCommandProperty);
            set => SetValue(CommitEditCommandProperty, value);
        }

        private const double CellWidth = 100;
        private const double CellHeight = 25;
        private static readonly Pen GridPen = new Pen(new SolidColorBrush(Color.FromRgb(224, 224, 224)), 1);
        private static readonly SolidColorBrush SelectionFillBrush = new SolidColorBrush(Color.FromArgb(40, 0, 0, 0)); // Grey shade
        private static readonly Pen RangeBorderPen = new Pen(new SolidColorBrush(Color.FromRgb(16, 124, 65)), 2); // Thick green border
        private static readonly SolidColorBrush ActiveCellBrush = Brushes.White;
        private static readonly SolidColorBrush HandleBrush = new SolidColorBrush(Color.FromRgb(16, 124, 65)); // Excel Green
        
        public static readonly DependencyProperty AutoFillCommandProperty =
            DependencyProperty.Register("AutoFillCommand", typeof(System.Windows.Input.ICommand), typeof(SmartExcelGrid));

        public System.Windows.Input.ICommand AutoFillCommand
        {
            get => (System.Windows.Input.ICommand)GetValue(AutoFillCommandProperty);
            set => SetValue(AutoFillCommandProperty, value);
        }

        public SmartExcelGrid()
        {
            GridPen.Freeze();
            SelectionFillBrush.Freeze();
            RangeBorderPen.Freeze();
            ActiveCellBrush.Freeze();
            HandleBrush.Freeze();
        }

        private static void OnLayoutChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            ((SmartExcelGrid)d).InvalidateVisual();
        }

        protected override void OnRender(DrawingContext drawingContext)
        {
            Rect viewport = new Rect(0, 0, ActualWidth, ActualHeight);
            
            // Render visible grid lines
            for (int r = 0; r <= Rows; r++)
            {
                double y = r * CellHeight;
                if (y > viewport.Bottom) break;
                drawingContext.DrawLine(GridPen, new Point(0, y), new Point(Columns * CellWidth, y));
            }

            for (int c = 0; c <= Columns; c++)
            {
                double x = c * CellWidth;
                if (x > viewport.Right) break;
                drawingContext.DrawLine(GridPen, new Point(x, 0), new Point(x, Rows * CellHeight));
            }

            // Render visible cell numbers (Placeholder for data)
            Typeface typeface = new Typeface("Segoe UI");
            for (int r = 0; r < Rows; r++)
            {
                double y = r * CellHeight;
                if (y > viewport.Bottom) break;

                for (int c = 0; c < Columns; c++)
                {
                    double x = c * CellWidth;
                    if (x > viewport.Right) break;

                    // Get real data from sheet
                    string text = string.Empty;
                    var cell = Sheet?.GetCell(r, c);
                    if (cell != null)
                    {
                        text = cell.ComputedValue?.ToString() ?? string.Empty;
                    }

                    if (string.IsNullOrEmpty(text)) continue;

                    FormattedText formattedText = new FormattedText(
                        text,
                        CultureInfo.CurrentCulture,
                        FlowDirection.LeftToRight,
                        typeface,
                        11,
                        Brushes.Black,
                        VisualTreeHelper.GetDpi(this).PixelsPerDip);

                    drawingContext.DrawText(formattedText, new Point(x + 5, y + 5));
                }
            }

            // Render Range Selection
            int minR = Math.Min(SelectedRow, SelectionEndRow);
            int maxR = Math.Max(SelectedRow, SelectionEndRow);
            int minC = Math.Min(SelectedColumn, SelectionEndColumn);
            int maxC = Math.Max(SelectedColumn, SelectionEndColumn);

            double selX = minC * CellWidth;
            double selY = minR * CellHeight;
            double selW = (maxC - minC + 1) * CellWidth;
            double selH = (maxR - minR + 1) * CellHeight;

            if (!IsEditing)
            {
                // 1. Draw Shaded Fill
                drawingContext.DrawRectangle(SelectionFillBrush, null, new Rect(selX, selY, selW, selH));

                // 2. Draw Active Cell (White)
                double activeX = SelectedColumn * CellWidth;
                double activeY = SelectedRow * CellHeight;
                drawingContext.DrawRectangle(ActiveCellBrush, null, new Rect(activeX, activeY, CellWidth, CellHeight));

                // 3. Draw Outer Border (Green)
                drawingContext.DrawRectangle(null, RangeBorderPen, new Rect(selX, selY, selW, selH));

                // 4. Render Auto-fill handle at the bottom-right of the RANGE
                drawingContext.DrawRectangle(HandleBrush, null, new Rect(selX + selW - 4, selY + selH - 4, 8, 8));
            }

            // Render Ghost Selection during Drag Handle
            if (IsDraggingHandle)
            {
                double gX = Math.Min(SelectedColumn, DragEndColumn) * CellWidth;
                double gY = Math.Min(SelectedRow, DragEndRow) * CellHeight;
                double gW = (Math.Abs(DragEndColumn - SelectedColumn) + 1) * CellWidth;
                double gH = (Math.Abs(DragEndRow - SelectedRow) + 1) * CellHeight;
                drawingContext.DrawRectangle(null, DragPen, new Rect(gX, gY, gW, gH));
            }
        }

        protected override void OnMouseDown(System.Windows.Input.MouseButtonEventArgs e)
        {
            Point p = e.GetPosition(this);
            int col = (int)(p.X / CellWidth);
            int row = (int)(p.Y / CellHeight);

            // Handle double click
            if (e.ClickCount == 2)
            {
                BeginEditCommand?.Execute(null);
                return;
            }

            // Check if clicking handle (At the range corner)
            int maxR = Math.Max(SelectedRow, SelectionEndRow);
            int maxC = Math.Max(SelectedColumn, SelectionEndColumn);
            double handleX = (maxC + 1) * CellWidth - 5;
            double handleY = (maxR + 1) * CellHeight - 5;

            if (p.X >= handleX && p.X <= handleX + 10 && p.Y >= handleY && p.Y <= handleY + 10)
            {
                IsDraggingHandle = true;
                DragEndColumn = SelectedColumn;
                DragEndRow = SelectedRow;
                CaptureMouse();
                return;
            }

            // Start Range Selection
            if (IsEditing) CommitEditCommand?.Execute(null);
            
            SelectedColumn = col;
            SelectedRow = row;
            SelectionEndColumn = col;
            SelectionEndRow = row;
            
            CaptureMouse();
            
            Focus();
            InvalidateVisual();
        }

        protected override void OnMouseMove(System.Windows.Input.MouseEventArgs e)
        {
            Point p = e.GetPosition(this);
            int col = (int)(p.X / CellWidth);
            int row = (int)(p.Y / CellHeight);

            if (IsDraggingHandle)
            {
                DragEndColumn = col;
                DragEndRow = row;
                InvalidateVisual();
            }
            else if (e.LeftButton == System.Windows.Input.MouseButtonState.Pressed && IsMouseCaptured)
            {
                SelectionEndColumn = col;
                SelectionEndRow = row;
                InvalidateVisual();
            }
        }

        protected override void OnMouseUp(System.Windows.Input.MouseButtonEventArgs e)
        {
            if (IsDraggingHandle)
            {
                IsDraggingHandle = false;
                ReleaseMouseCapture();
                var range = new int[] { SelectedRow, SelectedColumn, DragEndRow, DragEndColumn };
                AutoFillCommand?.Execute(range);
            }
            else if (IsMouseCaptured)
            {
                ReleaseMouseCapture();
                
                // If it was a single click (no drag), start editing
                if (SelectedRow == SelectionEndRow && SelectedColumn == SelectionEndColumn)
                {
                    if (!IsEditing) BeginEditCommand?.Execute(null);
                }
            }
            InvalidateVisual();
        }


        protected override void OnKeyDown(System.Windows.Input.KeyEventArgs e)
        {
            if (IsEditing) return;

            // Start editing with alphanumeric keys
            if ((e.Key >= System.Windows.Input.Key.A && e.Key <= System.Windows.Input.Key.Z) ||
                (e.Key >= System.Windows.Input.Key.D0 && e.Key <= System.Windows.Input.Key.D9) ||
                (e.Key >= System.Windows.Input.Key.NumPad0 && e.Key <= System.Windows.Input.Key.NumPad9) ||
                e.Key == System.Windows.Input.Key.OemPeriod || e.Key == System.Windows.Input.Key.OemComma ||
                e.Key == System.Windows.Input.Key.OemPlus || e.Key == System.Windows.Input.Key.OemMinus)
            {
                // Simple char mapping for now
                string input = string.Empty;
                if (e.Key >= System.Windows.Input.Key.A && e.Key <= System.Windows.Input.Key.Z)
                    input = ((char)('A' + (e.Key - System.Windows.Input.Key.A))).ToString();
                else if (e.Key >= System.Windows.Input.Key.D0 && e.Key <= System.Windows.Input.Key.D9)
                    input = (e.Key - System.Windows.Input.Key.D0).ToString();
                else if (e.Key == System.Windows.Input.Key.OemPlus) input = "="; // Most important for formulas!

                if (!string.IsNullOrEmpty(input))
                {
                    BeginEditCommand?.Execute(input);
                    return;
                }
            }

            switch (e.Key)
            {
                case System.Windows.Input.Key.F2:
                    BeginEditCommand?.Execute(null);
                    break;
                case System.Windows.Input.Key.Left:
                    if (SelectedColumn > 0) SelectedColumn--;
                    break;
                case System.Windows.Input.Key.Right:
                    if (SelectedColumn < Columns - 1) SelectedColumn++;
                    break;
                case System.Windows.Input.Key.Up:
                    if (SelectedRow > 0) SelectedRow--;
                    break;
                case System.Windows.Input.Key.Down:
                    if (SelectedRow < Rows - 1) SelectedRow++;
                    break;
                case System.Windows.Input.Key.Enter:
                    BeginEditCommand?.Execute(null);
                    break;
            }
            InvalidateVisual();
        }

        protected override Size MeasureOverride(Size constraint)
        {
            return new Size(Columns * CellWidth, Rows * CellHeight);
        }
    }
}
