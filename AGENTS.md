# AGENTS.md

Blazor WebAssembly (.NET 10) Excel-style resume editor built on the third-party `BlazorDatasheet` grid. One project, no tests, no CI, no lint/format config.

## Commands

- Build: `dotnet build` from the repo root (picks up `BlazorAppResume.slnx`). ~3 s. A full (`--no-incremental`) build reports 2 pre-existing nullable warnings (`CS8618` on `Resume.sheet`, `CS8622` on `FormulaBar.InputValueChanged`); incremental builds may report none. Don't add new ones.
- Run: `dotnet run --project BlazorAppResume` → http://localhost:5226 (the `http` profile is first in `Properties/launchSettings.json`; the `https` profile adds :7150).
- No test project exists. Verify changes by building and exercising the app in a browser.
- Verification tip: the automation browser's page must be **visible** (`document.visibilityState === "visible"` — the desktop window in the foreground). `BlazorDatasheet`'s virtualiser schedules its first render with `requestAnimationFrame`, so while the page is hidden the grid renders zero rows and the sheet looks empty.
- Targets `net10.0` and uses net10-only APIs (e.g. `Router.NotFoundPage` in `App.razor`). Do not down-target.

## Architecture

- `Program.cs` wires `AddBlazorDatasheet()`, scoped `WorkbookService`, and `HttpClient`.
- `Layout/MainLayout.razor` is the shell for **every** page: `TitleBar` + `MenuTabs` (which hosts the `MenuHome` ribbon) + `FormulaBar` on top, `@Body` in the middle, `PageList` (sheet tabs) at the bottom. The ribbon and formula bar are global chrome, not part of any page.
- `Layout/Components/TitleBar.razor`'s «Поделиться» copies `Navigation.BaseUri` to the clipboard via `JSRuntime.InvokeVoidAsync("eval", ...)` (there is no custom JS-interop file) and shows the confirmation in the button label for 3 s.
- `Services/WorkbookService.cs` is the hub between the current page and that chrome. It owns `ActiveSheet` and raises `OnActiveSheetChanged`, `OnSelectionChanged`, `OnFormatChanged`; swapping `ActiveSheet` detaches/attaches its `Selection.SelectionChanged` and `Cells.FormatChanged` handlers.
- A page becomes the "active sheet" by setting `WorkbookService.ActiveSheet = sheet` in `OnInitialized` and clearing it in `Dispose` (`Pages/Resume.razor` is the only example). Any new sheet page must follow this.
- Chrome components subscribe to `WorkbookService` in `OnInitialized` and **must** unsubscribe in `Dispose`. The service is scoped and survives navigation, so a missing unsubscribe fires handlers on disposed components.
- Formatting is write-through: `WorkbookService.ApplyFormat` assigns `range.Format` for each range in `Selection.Ranges` inside a `Commands.BeginCommandGroup`/`EndCommandGroup` pair (one undo step). Reads go through `GetActiveFormat()`, which reflects the **active cell only**, not the whole selection. After every `ApplyFormat`/`ClearFormat` and after `Editor.EditAccepted`, `AutoFitRows()` calls `Datasheet.AutoFitRegion(...)` for the affected rows with `AutofitMethod.ExpandOrContract`, so row height follows font size, font family and text wrap (Excel-style, both grow and shrink). It needs `WorkbookService.SheetComponent`, which `Resume.razor` sets in `OnAfterRender(firstRender)` and clears in `Dispose`; the region spans the whole sheet width so a long cell elsewhere in the row is not clipped.

## Traps

- `Pages/Home.razor`, `Pages/Counter.razor`, `Pages/Weather.razor` and `Layout/NavMenu.razor` are leftover template scaffolding. `NavMenu` is not rendered anywhere; `/` is still the "Hello, world!" page. The real UI is `/resume` plus the layout chrome.
- `Layout/PageList.razor` presents `/`, `/resume` and `/weather` as "sheets" (`Лист 1..3`), but only `/resume` hosts a `Datasheet`. Its tabs use `text-light`, not `link-light`: `.link-light:hover` is an `!important` rule with higher specificity than the active tab's `text-dark`, so hovering/clicking the active tab would turn its caption near-white on the white active background.
- In `MenuHome.razor` the alignment buttons call `WorkbookService.ApplyHorizontalAlign`/`ApplyVerticalAlign(TextAlign)`; `TextAlign` has only `Start`/`Center`/`End`, so Excel's «По ширине» (justify) button was dropped. «Очистить формат» calls `WorkbookService.ClearFormat()`: 0.15.0 has no `ClearFormatCommand`, so it merges a `CellFormat` whose properties are explicitly null (`CssVariables`, `FontWeight`, `FontStyle`, `TextDecoration`, both aligns) plus `TextWrap = Clip`. «Перенос текста» toggles `TextWrap` between `Clip` and `Wrap`.
- «Объединить ячейки»/«Разделить ячейки» call `Sheet.Cells.Merge`/`UnMerge` via `WorkbookService`; the library expands the selection over existing merges, and merging keeps only the top-left cell value (the command clears the rest).
- Cell text/background colours are set through `WorkbookService.ApplyForegroundColor`/`ApplyBackgroundColor`; `MenuHomeTab` renders both palettes as 3×3 grids of Bootstrap colours. `ClearFormat` resets `BackgroundColor` and `ForegroundColor` alongside the other properties.
- `BlazorDatasheet` 0.15.0 has **no** row/column resize UI: the header renderers have no drag handles and the header menu is empty. Only `Sheet.Rows.SetSize`/`Sheet.Columns.SetSize` exist programmatically (both go through `SetSizeCommand` and are undoable).
- The «Шрифт» and «Размер шрифта» dropdowns work through CSS variables, because `BlazorDatasheet`'s `CellFormat` (0.15.0) has **no** `FontFamily`/`FontSize` properties: `ApplyCssVariable` writes `CellFormat.CssVariables["--cell-font-family"]`/`["--cell-font-size"]` and `app.css` maps them with `.bds-sheet-cell { font-family: var(--cell-font-family, inherit); font-size: var(--cell-font-size, inherit); }`. Assigning a font name to `FontStyle` silently does nothing. `CssVariables` is replaced as a whole when formats merge, so the helper copies the existing dictionary before adding a key — otherwise changing the size would drop the font and vice versa. `UpdateCurrentFormat` reads both back via `GetFontFamily()`/`GetFontSize()` so the dropdowns follow the selected cell; the unformatted default is 12px (`--sheet-font-size: 0.75rem`).
- Sheet content is in-memory (`new Sheet(100, 30)` in `Resume.razor`); nothing is persisted, so a reload wipes everything.
- The grid needs `<link href="_content/BlazorDatasheet/sheet-styles.css">` in `wwwroot/index.html`; without it the sheet renders unstyled. Any additional package static asset must be referenced the same `_content/<package>/...` way.
- `MenuTabs.razor` pins the ribbon pane via `.ribbon-pane` in `app.css` at `80px`, growing to `88px` at `max-width: 900px` to reserve room for the horizontal scrollbar. Ribbon controls are compacted by `.ribbon-scroll .btn-sm`/`.form-select-sm`, and `MenuHome`'s 3×3 colour grids use 1rem swatches with a .125rem gap. `MenuHome`'s group columns pin their captions (the `text-center text-secondary small lh-1` divs) to that bottom edge because the ribbon is `align-items-stretch` + `justify-content-between` and `flex-nowrap`, with horizontal overflow via `overflow-x-auto`/`overflow-y-hidden` on the ribbon container. The scrollbar is intentionally visible (thin, Bootstrap-coloured) so users can discover that the ribbon scrolls; don't hide it. Don't put `flex-wrap` back: the `vr h-100` dividers then stretch each wrapped row to full height and the extra rows spill out of the fixed-height pane.
- `.razor`/`.css` files are UTF-8 (`.razor` carry a BOM) with CRLF, and all UI text is Cyrillic. Don't round-trip them through PowerShell `Get-Content`/`Set-Content` (defaults to ANSI and turns Cyrillic into `?`); use the edit/write tools.

## Conventions

- All user-facing text is Russian (`Главная`, `Справка`, `Лист 1`, `Шрифт`); keep new UI strings Russian. Code comments are Russian too.
- `Nullable` and `ImplicitUsings` are enabled — don't add redundant `using` directives for `System.*`.
- The formula bar drives edits through `Sheet.Editor` with `@bind-value:get/set` + `@oninput` rather than `@bind`, because the cell editor and the textarea share one value. Keep that pattern when touching `FormulaBar.razor`.
