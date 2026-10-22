using BlazorDatasheet;
using BlazorDatasheet.Core.Data;
using BlazorDatasheet.Core.Events;
using BlazorDatasheet.Core.Events.Edit;
using BlazorDatasheet.Core.Events.Visual;
using BlazorDatasheet.Core.Formats;
using BlazorDatasheet.DataStructures.Geometry;
using BlazorDatasheet.Render;

namespace BlazorAppResume.Services
{
    public class WorkbookService
    {
        private Sheet? _activeSheet;

        // Ссылка на компонент нужна для автоподбора высоты строк: измеряет содержимое
        // он сам (AutofitLayer), а не модель листа.
        public Datasheet? SheetComponent { get; set; }

        public event Action? OnActiveSheetChanged;
        public event Action? OnSelectionChanged;
        public event Action? OnFormatChanged;

        public Sheet? ActiveSheet
        {
            get => _activeSheet;
            set
            {
                if (_activeSheet != value)
                {
                    if (_activeSheet != null)
                    {
                        _activeSheet.Selection.SelectionChanged -= OnSelectionChangedInternal;
                        _activeSheet.Cells.FormatChanged -= OnFormatChangedInternal;
                        _activeSheet.Editor.EditAccepted -= OnEditAcceptedInternal;
                    }

                    _activeSheet = value;

                    if (_activeSheet != null)
                    {
                        _activeSheet.Selection.SelectionChanged += OnSelectionChangedInternal;
                        _activeSheet.Cells.FormatChanged += OnFormatChangedInternal;
                        _activeSheet.Editor.EditAccepted += OnEditAcceptedInternal;
                    }

                    OnActiveSheetChanged?.Invoke();
                }
            }
        }

        public CellFormat GetActiveFormat()
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return new CellFormat();

            var activeCell = _activeSheet.Selection.ActiveCellPosition;
            return _activeSheet.GetFormat(activeCell.row, activeCell.col);
        }

        public void ApplyFormat(CellFormat format, bool autoFitRows = true)
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            // Используем транзакционную группу команд, как в оригинальном Toolbar
            _activeSheet.Commands.BeginCommandGroup();
            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = format;
            }
            _activeSheet.Commands.EndCommandGroup();

            if (autoFitRows)
                AutoFitRows();
        }

        public void ApplyHorizontalAlign(TextAlign align)
        {
            ApplyFormat(new CellFormat { HorizontalTextAlign = align });
        }

        public void ApplyVerticalAlign(TextAlign align)
        {
            ApplyFormat(new CellFormat { VerticalTextAlign = align });
        }

        public void ApplyBackgroundColor(string color)
        {
            // Цвет не влияет на размер текста, поэтому высоту строк не пересчитываем.
            ApplyFormat(new CellFormat { BackgroundColor = color }, autoFitRows: false);
        }

        public void ApplyForegroundColor(string color)
        {
            ApplyFormat(new CellFormat { ForegroundColor = color }, autoFitRows: false);
        }

        public void MergeCells()
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            _activeSheet.Cells.Merge(_activeSheet.Selection.Regions);
        }

        public void UnmergeCells()
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            _activeSheet.Cells.UnMerge(_activeSheet.Selection.Regions);
        }

        public void ClearFormat()
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            // SetFormatCommand не умеет удалять формат (в 0.15.0 нет ClearFormatCommand),
            // поэтому явно перекрываем все свойства, которые выставляет приложение.
            var clearFormat = new CellFormat
            {
                CssVariables = null,
                FontWeight = null,
                FontStyle = null,
                TextDecoration = null,
                HorizontalTextAlign = null,
                VerticalTextAlign = null,
                BackgroundColor = null,
                ForegroundColor = null,
                TextWrap = TextWrapping.Clip
            };

            _activeSheet.Commands.BeginCommandGroup();
            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = clearFormat;
                
            }
            _activeSheet.Commands.EndCommandGroup();

            AutoFitRows();
        }

        public void ToggleBold()
        {
            var currentFormat = GetActiveFormat();
            var isBold = currentFormat.FontWeight == "bold";
            ApplyFormat(new CellFormat { FontWeight = isBold ? "normal" : "bold" });
        }

        public void ToggleItalic()
        {
            var currentFormat = GetActiveFormat();
            var isItalic = currentFormat.FontStyle == "italic";
            ApplyFormat(new CellFormat { FontStyle = isItalic ? "normal" : "italic" });
        }

        public void ToggleUnderline()
        {
            var currentFormat = GetActiveFormat();
            var isUnderline = currentFormat.TextDecoration == "underline";
            ApplyFormat(new CellFormat { TextDecoration = isUnderline ? "none" : "underline" });
        }

        public void ToggleWrap()
        {
            var currentFormat = GetActiveFormat();

            TextWrapping textWrapping = currentFormat.TextWrap != TextWrapping.Clip ? TextWrapping.Clip : TextWrapping.Wrap;

            ApplyFormat(new CellFormat { TextWrap = textWrapping });
        }

        // Excel-поведение: после смены шрифта/размера/переноса подгоняем высоту строк
        // под содержимое (и вверх, и вниз). Ширину берём по всему листу, иначе строка
        // сожмётся по выбранной ячейке и обрежет текст в соседней.
        private void AutoFitRows()
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            AutoFitRows(
                _activeSheet.Selection.Regions.Min(r => r.Top),
                _activeSheet.Selection.Regions.Max(r => r.Bottom));
        }

        private void AutoFitRows(int top, int bottom)
        {
            if (SheetComponent == null || _activeSheet == null)
                return;

            SheetComponent.AutoFitRegion(
                new Region(top, bottom, 0, _activeSheet.NumCols - 1),
                Axis.Row,
                AutofitMethod.ExpandOrContract);
        }

        // Исправленные обработчики с корректными типами аргументов
        private void OnSelectionChangedInternal(object? sender, SelectionChangedEventArgs e)
        {
            OnSelectionChanged?.Invoke();
        }

        private void OnFormatChangedInternal(object? sender, FormatChangedEventArgs e)
        {
            OnFormatChanged?.Invoke();
        }

        // Ввод текста в ячейку тоже подгоняет высоту её строки (в Excel так работает перенос).
        private void OnEditAcceptedInternal(object? sender, EditAcceptedEventArgs e)
        {
            AutoFitRows(e.Row, e.Row);
        }
    }
}