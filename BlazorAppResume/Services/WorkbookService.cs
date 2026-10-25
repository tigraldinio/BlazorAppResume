using System.Reflection;
using System.Text.Json;
using System.Text.Json.Nodes;
using BlazorDatasheet;
using BlazorDatasheet.Core.Commands.RowCols;
using BlazorDatasheet.Core.Data;
using BlazorDatasheet.Core.Events;
using BlazorDatasheet.Core.Events.Edit;
using BlazorDatasheet.Core.Events.Layout;
using BlazorDatasheet.Core.Events.Visual;
using BlazorDatasheet.Core.Formats;
using BlazorDatasheet.Core.Serialization.Json;
using BlazorDatasheet.DataStructures.Geometry;
using BlazorDatasheet.DataStructures.Store;
using BlazorDatasheet.Render;

namespace BlazorAppResume.Services
{
    public class WorkbookService
    {
        // В BlazorDatasheet 0.15.0 нет публичного API для пропорционального
        // изменения всех размеров сразу: SetSize умеет задать только одинаковый
        // размер диапазону. Поэтому масштабируем хранилища размеров напрямую,
        // иначе на каждый клик уходит больше сотни команд и перерисовок.
        private static readonly FieldInfo? SizeStoreField =
            typeof(RowColInfoStore).GetField("SizeStore", BindingFlags.Instance | BindingFlags.NonPublic);

        private static readonly FieldInfo? CumulativeSizeStoreField =
            typeof(RowColInfoStore).GetField("CumulativeSizeStore", BindingFlags.Instance | BindingFlags.NonPublic);

        private static readonly MethodInfo? EmitSizeModifiedMethod =
            typeof(RowColInfoStore).GetMethod("EmitSizeModified",
                BindingFlags.Instance | BindingFlags.NonPublic,
                null,
                new[] { typeof(int), typeof(int) },
                null);

        private static readonly FieldInfo? RowHeadingWidthField =
            typeof(RowInfoStore).GetField("_headingWidth", BindingFlags.Instance | BindingFlags.NonPublic);

        private static readonly FieldInfo? ColumnHeadingHeightField =
            typeof(ColumnInfoStore).GetField("_headingHeight", BindingFlags.Instance | BindingFlags.NonPublic);

        private static readonly bool CanScaleStoresDirectly =
            SizeStoreField != null && CumulativeSizeStoreField != null && EmitSizeModifiedMethod != null;

        private Sheet? _activeSheet;
        private double _zoom = 1.0;
        private bool _isApplyingZoom;

        // Масштаб уже применён к размерам конкретного листа. Храним его, чтобы
        // при повторном рендере не увеличивать строки и столбцы ещё раз.
        private readonly Dictionary<Sheet, double> _sheetZooms = new();

        // Размеры листа при 100 %. Нужны для экспорта: масштаб меняет модель,
        // а в выгрузку должны попасть исходные высоты и ширины.
        private readonly Dictionary<Sheet, SheetBaseSizes> _sheetBaseSizes = new();

        // Ссылка на компонент нужна для автоподбора высоты строк: измеряет содержимое
        // он сам (AutofitLayer), а не модель листа.
        public Datasheet? SheetComponent { get; set; }

        public const double MinZoom = 0.5;
        public const double MaxZoom = 2.0;
        public const double ZoomStep = 0.1;

        public double Zoom => _zoom;

        public event Action? OnActiveSheetChanged;
        public event Action? OnSelectionChanged;
        public event Action? OnFormatChanged;
        public event Action? OnZoomChanged;

        public void ZoomIn()
        {
            SetZoom(_zoom + ZoomStep);
        }

        public void ZoomOut()
        {
            SetZoom(_zoom - ZoomStep);
        }

        private void SetZoom(double value)
        {
            value = Math.Clamp(Math.Round(value, 2, MidpointRounding.AwayFromZero), MinZoom, MaxZoom);

            if (Math.Abs(value - _zoom) < 0.0001)
                return;

            _zoom = value;
            OnZoomChanged?.Invoke();
        }

        /// <summary>
        /// Применяет текущий масштаб к размерам строк и столбцов листа. Меняем
        /// именно модель, а не CSS zoom: виртуализация BlazorDatasheet считает
        /// видимую область в координатах листа, и CSS-масштаб сдвигал бы её.
        /// </summary>
        public void ApplyZoom(Sheet? sheet)
        {
            if (sheet == null)
                return;

            var applied = _sheetZooms.TryGetValue(sheet, out var value) ? value : 1.0;
            var factor = _zoom / applied;

            if (Math.Abs(factor - 1.0) < 0.0001)
                return;

            EnsureBaseSizes(sheet);
            var baseSizes = _sheetBaseSizes[sheet];

            // Округляем до целых пикселей: BlazorDatasheet подставляет размеры
            // в style через текущую культуру, и дробное значение с запятой
            // делает CSS невалидным (в русской локали).
            var wasScreenUpdating = sheet.ScreenUpdating;

            try
            {
                _isApplyingZoom = true;

                // Не даём листу перерисовываться на каждой промежуточной команде.
                sheet.ScreenUpdating = false;

                if (CanScaleStoresDirectly)
                {
                    ScaleStoreSizes(sheet, Axis.Row, baseSizes.Rows, _zoom, applied);
                    ScaleStoreSizes(sheet, Axis.Col, baseSizes.Columns, _zoom, applied);
                }
                else
                {
                    ScaleSizesWithCommands(sheet, baseSizes, _zoom, applied);
                }

                SetHeadingSizes(
                    sheet,
                    Math.Max(1, Math.Round(baseSizes.RowHeadingWidth * _zoom, MidpointRounding.AwayFromZero)),
                    Math.Max(1, Math.Round(baseSizes.ColumnHeadingHeight * _zoom, MidpointRounding.AwayFromZero)));
            }
            finally
            {
                _isApplyingZoom = false;

                // Восстановление ScreenUpdating запускает одну общую перерисовку.
                sheet.ScreenUpdating = wasScreenUpdating;
            }

            _sheetZooms[sheet] = _zoom;
        }

        /// <summary>
        /// Масштабирует хранилища размеров за один проход: строки и столбцы
        /// одинакового размера собираются в общий диапазон, а событие
        /// SizeModified поднимается один раз на ось.
        /// </summary>
        private static void ScaleStoreSizes(Sheet sheet, Axis axis, double[] baseSizes, double zoom, double appliedZoom)
        {
            var info = axis == Axis.Row ? (RowColInfoStore)sheet.Rows : sheet.Columns;

            if (SizeStoreField?.GetValue(info) is not Range1DStore<double> sizes ||
                CumulativeSizeStoreField?.GetValue(info) is not CumulativeRange1DStore cumulative)
            {
                return;
            }

            var count = axis == Axis.Row ? sheet.NumRows : sheet.NumCols;
            var index = 0;

            while (index < count)
            {
                var current = GetPhysicalSize(sheet, axis, index);
                var target = GetTargetSize(current, baseSizes, index, zoom, appliedZoom);
                var visual = info.IsVisible(index) ? target : 0;
                var end = index;

                // Одинаковые соседние размеры меняем одним диапазоном: так
                // CumulativeSizeStore пересчитывается в разы меньше раз.
                while (end + 1 < count)
                {
                    var nextCurrent = GetPhysicalSize(sheet, axis, end + 1);
                    var nextTarget = GetTargetSize(nextCurrent, baseSizes, end + 1, zoom, appliedZoom);
                    var nextVisual = info.IsVisible(end + 1) ? nextTarget : 0;

                    if (Math.Abs(nextTarget - target) > 0.0001 || Math.Abs(nextVisual - visual) > 0.0001)
                        break;

                    end++;
                }

                if (Math.Abs(target - current) > 0.0001)
                    sizes.Set(index, end, target);

                cumulative.Set(index, end, visual);
                index = end + 1;
            }

            // Один обработчик вместо события на каждую изменённую строку/столбец.
            EmitSizeModifiedMethod?.Invoke(info, new object[] { 0, count - 1 });
        }

        private static void SetHeadingSizes(Sheet sheet, double rowHeadingWidth, double columnHeadingHeight)
        {
            if (RowHeadingWidthField != null && ColumnHeadingHeightField != null)
            {
                // Свойства HeadingWidth/HeadingHeight поднимают ещё два SizeModified.
                // Здесь достаточно одного события на ось из ScaleStoreSizes.
                RowHeadingWidthField.SetValue(sheet.Rows, rowHeadingWidth);
                ColumnHeadingHeightField.SetValue(sheet.Columns, columnHeadingHeight);
                return;
            }

            sheet.Rows.HeadingWidth = rowHeadingWidth;
            sheet.Columns.HeadingHeight = columnHeadingHeight;
        }

        private static double GetTargetSize(double current, double[] baseSizes, int index, double zoom, double appliedZoom)
        {
            // Если строку/столбец добавили уже после первого масштабирования,
            // в базе для неё ещё нет записи — переводим текущий размер в 100 %.
            var baseSize = index < baseSizes.Length
                ? baseSizes[index]
                : current / Math.Max(appliedZoom, 0.0001);

            return baseSize > 0
                ? Math.Max(1, Math.Round(baseSize * zoom, MidpointRounding.AwayFromZero))
                : baseSize;
        }

        private static void ScaleSizesWithCommands(Sheet sheet, SheetBaseSizes baseSizes, double zoom, double appliedZoom)
        {
            // Запасной путь для случая, если внутреннее устройство библиотеки
            // изменится. Группа команд и пауза истории сохраняют прежнее поведение.
            var commands = sheet.Commands;
            var wasHistoryPaused = commands.HistoryPaused;

            if (!wasHistoryPaused)
                commands.PauseHistory();

            try
            {
                commands.BeginCommandGroup();
                ScaleAxisSizes(sheet, Axis.Row, baseSizes.Rows, zoom, appliedZoom);
                ScaleAxisSizes(sheet, Axis.Col, baseSizes.Columns, zoom, appliedZoom);
                commands.EndCommandGroup();
            }
            finally
            {
                if (!wasHistoryPaused)
                    commands.ResumeHistory();
            }
        }

        private static void ScaleAxisSizes(Sheet sheet, Axis axis, double[] baseSizes, double zoom, double appliedZoom)
        {
            var count = axis == Axis.Row ? sheet.NumRows : sheet.NumCols;
            var index = 0;

            while (index < count)
            {
                var current = GetPhysicalSize(sheet, axis, index);
                var target = GetTargetSize(current, baseSizes, index, zoom, appliedZoom);
                var end = index;

                while (end + 1 < count)
                {
                    var nextCurrent = GetPhysicalSize(sheet, axis, end + 1);
                    var nextTarget = GetTargetSize(nextCurrent, baseSizes, end + 1, zoom, appliedZoom);
                    if (Math.Abs(nextTarget - target) > 0.0001)
                        break;
                    end++;
                }

                if (current > 0 && Math.Abs(target - current) > 0.0001)
                {
                    sheet.Commands.ExecuteCommand(
                        new SetSizeCommand(index, end, target, axis),
                        useUndo: false);
                }

                index = end + 1;
            }
        }

        private static double GetPhysicalSize(Sheet sheet, Axis axis, int index)
        {
            return axis == Axis.Row
                ? sheet.Rows.GetPhysicalHeight(index)
                : sheet.Columns.GetPhysicalWidth(index);
        }

        private void EnsureBaseSizes(Sheet sheet)
        {
            if (_sheetBaseSizes.ContainsKey(sheet))
                return;

            _sheetBaseSizes[sheet] = new SheetBaseSizes(sheet);
            sheet.Rows.SizeModified += OnRowsSizeModified;
            sheet.Columns.SizeModified += OnColumnsSizeModified;
        }

        // Пользователь может менять шрифт/перенос уже после масштабирования.
        // Автоподбор меняет высоту строки, поэтому обновляем и базу для экспорта,
        // иначе выгрузка вернула бы старую высоту.
        private void OnRowsSizeModified(object? sender, SizeModifiedEventArgs e)
        {
            if (_isApplyingZoom || sender is not RowInfoStore store)
                return;

            if (_sheetBaseSizes.TryGetValue(store.Sheet, out var baseSizes))
                UpdateBaseSizes(store.Sheet, baseSizes, Axis.Row, e.IndexStart, e.IndexEnd);
        }

        private void OnColumnsSizeModified(object? sender, SizeModifiedEventArgs e)
        {
            if (_isApplyingZoom || sender is not ColumnInfoStore store)
                return;

            if (_sheetBaseSizes.TryGetValue(store.Sheet, out var baseSizes))
                UpdateBaseSizes(store.Sheet, baseSizes, Axis.Col, e.IndexStart, e.IndexEnd);
        }

        private void UpdateBaseSizes(Sheet sheet, SheetBaseSizes baseSizes, Axis axis, int start, int end)
        {
            var zoom = _sheetZooms.TryGetValue(sheet, out var value) ? value : 1.0;

            if (axis == Axis.Row)
            {
                if (start < 0)
                {
                    baseSizes.RowHeadingWidth = sheet.Rows.HeadingWidth / zoom;
                    return;
                }

                EnsureCapacity(ref baseSizes.Rows, sheet.NumRows);
                end = Math.Min(end, baseSizes.Rows.Length - 1);
                for (var i = Math.Max(0, start); i <= end; i++)
                    baseSizes.Rows[i] = sheet.Rows.GetPhysicalHeight(i) / zoom;
            }
            else
            {
                if (start < 0)
                {
                    baseSizes.ColumnHeadingHeight = sheet.Columns.HeadingHeight / zoom;
                    return;
                }

                EnsureCapacity(ref baseSizes.Columns, sheet.NumCols);
                end = Math.Min(end, baseSizes.Columns.Length - 1);
                for (var i = Math.Max(0, start); i <= end; i++)
                    baseSizes.Columns[i] = sheet.Columns.GetPhysicalWidth(i) / zoom;
            }
        }

        private static void EnsureCapacity(ref double[] sizes, int count)
        {
            if (sizes.Length >= count)
                return;

            Array.Resize(ref sizes, count);
        }

        /// <summary>
        /// Сериализует книгу для экспорта без масштаба. Масштаб меняет размеры
        /// строк и столбцов в модели, поэтому в выгрузку подставляем размеры
        /// при 100 %. Иначе уменьшённый лист экспортировался бы сжатым.
        /// </summary>
        public string SerializeActiveWorkbook(bool writeIndented = false)
        {
            if (_activeSheet == null)
                throw new InvalidOperationException("Нет активного листа для экспорта.");

            var workbook = _activeSheet.Workbook;
            var workbookSheets = workbook.Sheets.ToList();
            var json = new SheetJsonSerializer().Serialize(workbook, writeIndented);
            var root = JsonNode.Parse(json) as JsonObject;
            var sheets = root?["Sheets"] as JsonArray;

            if (sheets == null)
                return json;

            for (var i = 0; i < sheets.Count && i < workbookSheets.Count; i++)
            {
                if (sheets[i] is not JsonObject sheetNode)
                    continue;

                var hasBaseSizes = _sheetBaseSizes.TryGetValue(workbookSheets[i], out var baseSizes);
                var hasZoom = _sheetZooms.TryGetValue(workbookSheets[i], out var zoom);

                if (!hasBaseSizes && (!hasZoom || Math.Abs(zoom - 1.0) < 0.0001))
                    continue;

                var inverseZoom = hasZoom ? 1.0 / zoom : 1.0;
                var defaultHeight = ReadDouble(sheetNode["DefaultHeight"]);
                var defaultWidth = ReadDouble(sheetNode["DefaultWidth"]);

                if (sheetNode["Rows"] is JsonArray rows)
                {
                    foreach (var row in rows.OfType<JsonObject>())
                    {
                        if (!TryReadDouble(row["Height"], out var height))
                            continue;

                        var restored = hasBaseSizes &&
                                       TryReadIndex(row, "Row", out var rowIndex) &&
                                       rowIndex >= 0 &&
                                       rowIndex < baseSizes!.Rows.Length
                            ? Math.Round(baseSizes.Rows[rowIndex], MidpointRounding.AwayFromZero)
                            : Math.Round(height * inverseZoom, MidpointRounding.AwayFromZero);
                        restored = Math.Max(1, restored);

                        if (Math.Abs(restored - defaultHeight) < 0.0001)
                            row.Remove("Height");
                        else
                            row["Height"] = restored;
                    }
                }

                if (sheetNode["Columns"] is JsonArray columns)
                {
                    foreach (var column in columns.OfType<JsonObject>())
                    {
                        if (!TryReadDouble(column["Width"], out var width))
                            continue;

                        var restored = hasBaseSizes &&
                                       TryReadIndex(column, "ColIndex", out var colIndex) &&
                                       colIndex >= 0 &&
                                       colIndex < baseSizes!.Columns.Length
                            ? Math.Round(baseSizes.Columns[colIndex], MidpointRounding.AwayFromZero)
                            : Math.Round(width * inverseZoom, MidpointRounding.AwayFromZero);
                        restored = Math.Max(1, restored);

                        if (Math.Abs(restored - defaultWidth) < 0.0001)
                            column.Remove("Width");
                        else
                            column["Width"] = restored;
                    }
                }
            }

            return root?.ToJsonString(new JsonSerializerOptions { WriteIndented = writeIndented }) ?? json;
        }

        private static bool TryReadIndex(JsonObject obj, string propertyName, out int index)
        {
            index = 0;
            if (obj[propertyName] is not JsonValue value || !value.TryGetValue<int>(out var parsed))
                return false;

            index = parsed;
            return true;
        }

        private static bool TryReadDouble(JsonNode? node, out double value)
        {
            value = 0;
            if (node is not JsonValue jsonValue || !jsonValue.TryGetValue<double>(out var parsed))
                return false;

            value = parsed;
            return true;
        }

        private static double ReadDouble(JsonNode? node)
        {
            return TryReadDouble(node, out var value) ? value : 0;
        }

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
                        _activeSheet.Rows.SizeModified -= OnRowsSizeModified;
                        _activeSheet.Columns.SizeModified -= OnColumnsSizeModified;
                        _sheetBaseSizes.Remove(_activeSheet);
                        _sheetZooms.Remove(_activeSheet);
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

        private sealed class SheetBaseSizes
        {
            public double[] Rows;
            public double[] Columns;
            public double RowHeadingWidth { get; set; }
            public double ColumnHeadingHeight { get; set; }

            public SheetBaseSizes(Sheet sheet)
            {
                Rows = new double[sheet.NumRows];
                for (var row = 0; row < sheet.NumRows; row++)
                    Rows[row] = sheet.Rows.GetPhysicalHeight(row);

                Columns = new double[sheet.NumCols];
                for (var col = 0; col < sheet.NumCols; col++)
                    Columns[col] = sheet.Columns.GetPhysicalWidth(col);

                RowHeadingWidth = sheet.Rows.HeadingWidth;
                ColumnHeadingHeight = sheet.Columns.HeadingHeight;
            }
        }
    }
}