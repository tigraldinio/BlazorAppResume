using BlazorDatasheet.Core.Data;

namespace BlazorAppResume.Services
{
    public class WorkbookService
    {
        private Sheet? _activeSheet;

        public event Action? OnActiveSheetChanged;

        public Sheet? ActiveSheet
        {
            get => _activeSheet;
            set
            {
                if (_activeSheet != value)
                {
                    _activeSheet = value;
                    OnActiveSheetChanged?.Invoke();
                }
            }
        }
    }
}