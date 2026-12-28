# Changelog

All notable changes to this project are documented in this file.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.1.3] — 2026-12-28

### Fixed

- DeepSeek Harness 0.4 compatibility: `engines.dsh` now accepts `>=0.2.2-rc.1 <0.5.0-0`, so the bundle is no longer refused as incompatible on 0.4.0-rc.1.
- Workspace display names and aliases are read from workspace storage v3 as well as v2: the directories now live in the workspace's environment (`tables.environments[*].resources`) instead of `tables.workspaces[*].path`.

## [0.1.2] — 2026-12-17

### Added

- Selection-scoped charts in the session table context menu: **Query selected rows chart** plots session-level aggregates for the selected session rows, and **Query selected details chart** plots only the checked conversation turns, with each turn labeled by its prompt summary.
- Content-date filtering now requests session summaries from the host with the active content window; per-day turn aggregates recompute each row's turns, duration, call count, input/cache-read/cache-write/output/total tokens, and CNY/USD cost from the turns inside the window, keeping row, detail, and footer totals consistent.

### Changed

- Session-date filtering now uses interval intersection: a session matches when its active date span overlaps the selected range, including sessions that contain conversations on days strictly inside the range.
- Selection behavior is consistent across sessions and turns: a plain click on a session toggles the session with all of its turns; a plain click on a detail row toggles that turn alone and clears other detail selections; modified clicks retain additive and range semantics; the session checkbox reflects whether all of its visible turns are selected.
- The bottom summary now aggregates the checked detail turns rather than the unchecked session rows, and the 会话日期 label uses the default text color while only the date range is emphasized.

### Fixed

- Session row metrics no longer ignore the content-date filter; totals are recomputed from filtered turns so the table no longer disagrees with the expanded details.
- The selected-details chart no longer fails after its session data loads with `ReferenceError: row is not defined`, which caused the dialog to close immediately.

## [0.1.1] — 2026-12-14

### Fixed

- Declaration compatibility with DeepSeek Harness 0.3.x: `engines.dsh` now accepts `>=0.2.2-rc.1 <0.4.0-0`, so the bundle is no longer refused as incompatible on 0.3.0-rc.2.

## [0.1.0] — 2026-12-11

### Added

- Column settings: the freeze dropdown starts with a 取消冻结 (no frozen columns) option, so the frozen band can be switched off without hiding columns.

### Fixed

- Hovering an unselected row no longer lets the scrolling cells show through the frozen columns: the hover tint is painted over each cell instead of replacing its opaque background.
- The per-turn chart header is sticky over an opaque background, so rows scrolled under it stay hidden.
- Freezing no longer pins every visible column when the configured freeze point is empty or hidden.

## [0.0.3] — 2026-12-03

### Added

- Status column colours: the palette dialog now also sets a background and a text colour for the 活跃 (active) and 归档 (archived) badges, on top of the header and selected-row colours.

### Fixed

- The frozen status column no longer lets scrolling cells show through: its tint is now layered over an opaque row colour instead of replacing it.

## [0.0.2] — 2026-11-30

### Added

- JSON export: a structured document with the query windows, totals and every session turn, including full prompts, answers, per-call usage, tool names, arguments and tool results.

### Changed

- Rename the product surface from "session export" to "data export" (导出数据) across UI labels, locale metadata, README and docs, matching the `dsh-data-export` package name.

## [0.0.1] — 2026-11-29

### Added

- Export dialog with three entry points: sidebar header icon, `Ctrl+E`, and **Session menu → Export data**.
- Session and conversation date windows, title/ID and full-text search, workspace and path filters, and an option to show sessions without turns.
- Session table with expandable turns, column resizing/reordering/visibility, configurable header and selection colours, and totals recalculated for the active filter.
- Session and per-turn selection with context-menu copy, plus an in-app cost and usage chart.
- Per-sheet export configuration: enable or disable each worksheet, reorder fields by drag or arrows, rename headers, and hide individual columns.
- Excel workbook with Sessions, Turns, Daily and Calls worksheets, per-worksheet frozen columns and `SUM` totals.
- Markdown transcript and `.zip` session bundle exports.
- Save-destination picker with folder memory, streaming progress in the dialog header, and fallback to the browser download folder when a destination cannot be written.
- Workspace aliases resolved from host storage, and long-text cells kept complete up to 32,000 characters.
