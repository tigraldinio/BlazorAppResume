using BlazorDatasheet.Core.Data;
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

        public bool IsSelectionEmpty => _activeSheet?.Selection.IsEmpty() ?? true;

        public void ApplyFormat(CellFormat format)
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = format;
            }
        }

        public void ApplyHorizontalAlign(string align)
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = new CellFormat { HorizontalTextAlign = align };
            }
        }

        public void ApplyVerticalAlign(string align)
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = new CellFormat { VerticalTextAlign = align };
            }
        }

        public void ToggleBold()
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            var currentFormat = GetActiveFormat();
            var isBold = currentFormat.FontWeight == "bold";
            
            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = new CellFormat { FontWeight = isBold ? "normal" : "bold" };
            }
        }

        public void ToggleItalic()
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            var currentFormat = GetActiveFormat();
            var isItalic = currentFormat.FontStyle == "italic";
            
            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = new CellFormat { FontStyle = isItalic ? "normal" : "italic" };
            }
        }

        public void ToggleUnderline()
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            var currentFormat = GetActiveFormat();
            var isUnderline = currentFormat.TextDecoration == "underline";
            
            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = new CellFormat { TextDecoration = isUnderline ? "none" : "underline" };
            }
        }

        public void SetFontFamily(string fontFamily)
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = new CellFormat { FontFamily = fontFamily };
            }
        }

        public void SetFontSize(double fontSize)
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = new CellFormat { FontSize = fontSize };
            }
        }

        public void SetTextColor(string color)
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = new CellFormat { ForegroundColor = color };
            }
        }

        public void SetBackgroundColor(string? color)
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = new CellFormat { BackgroundColor = color };
            }
        }

        public void ToggleWrap()
        {
            if (_activeSheet == null || _activeSheet.Selection.IsEmpty())
                return;

            var currentFormat = GetActiveFormat();
            var isWrapped = currentFormat.TextWrap == TextWrapping.Wrap;
            
            foreach (var range in _activeSheet.Selection.Ranges)
            {
                range.Format = new CellFormat { TextWrap = isWrapped ? TextWrapping.Clip : TextWrapping.Wrap };
            }
        }

        private void OnSelectionChangedInternal(object? sender, BlazorDatasheet.Core.Events.Selection.SelectionChangedEventArgs e)
        {
            OnSelectionChanged?.Invoke();
        }

        private void OnFormatChangedInternal(object? sender, BlazorDatasheet.Core.Events.FormatChangedEventArgs e)
        {
            OnFormatChanged?.Invoke();
        }
    }
}