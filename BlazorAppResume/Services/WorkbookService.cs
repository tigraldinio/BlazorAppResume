using BlazorDatasheet.Core.Data;
using BlazorDatasheet.Core.Events;
using BlazorDatasheet.Core.Events.Visual;
using BlazorDatasheet.Core.Formats;

namespace BlazorAppResume.Services
{
    public class WorkbookService
    {
        private Sheet? _activeSheet;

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
                    }

                    _activeSheet = value;

                    if (_activeSheet != null)
                    {
                        _activeSheet.Selection.SelectionChanged += OnSelectionChangedInternal;
                        _activeSheet.Cells.FormatChanged += OnFormatChangedInternal;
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

        public void ApplyFormat(CellFormat format)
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
        }

        public void ApplyHorizontalAlign(TextAlign align)
        {
            ApplyFormat(new CellFormat { HorizontalTextAlign = align });
        }

        public void ApplyVerticalAlign(TextAlign align)
        {
            ApplyFormat(new CellFormat { VerticalTextAlign = align });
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
                TextWrap = TextWrapping.Clip
            };

            _activeSheet.Commands.BeginCommandGroup();
            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = clearFormat;
                
            }
            _activeSheet.Commands.EndCommandGroup();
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

        // Исправленные обработчики с корректными типами аргументов
        private void OnSelectionChangedInternal(object? sender, SelectionChangedEventArgs e)
        {
            OnSelectionChanged?.Invoke();
        }

        private void OnFormatChangedInternal(object? sender, FormatChangedEventArgs e)
        {
            OnFormatChanged?.Invoke();
        }
    }
}