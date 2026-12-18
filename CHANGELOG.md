# VibeStat — Changelog

All notable changes to VibeStat. The guiding principle throughout is **numerical
correctness**: every statistic is validated to ~4+ decimal places against
scipy / statsmodels / pingouin before a feature is considered done. Dates are ISO (YYYY-MM-DD).
The statistics engine is identical across the web (artifact) and desktop (Tauri) builds.

---

## 2026-12-17 — Native StatView (.sv) import  (release v0.2.0)

### Added
- **Native StatView (.sv) importer.** VibeStat now opens legacy Macintosh StatView data files directly from
  **File → Import Data**. The reader reproduces StatView's own column order and brings in numeric, text, and
  categorical (nominal) variables with their labels; StatView within-subject ("compact") variables are mapped to
  native repeated-measures compacts, so repeated-measures and mixed ANOVA work on them immediately. A **StatView
  Import** panel lists any column whose category coding could not be resolved unambiguously, under a "Verify these
  columns" heading. Files are detected by content, so a StatView file imports with or without the `.sv` extension.
- **Standalone StatView converter.** A single-file, browser-based `.sv` → CSV / Excel converter (for students who
  analyse in GraphPad Prism) that reproduces StatView's own column order, validated byte-exact against StatView's
  `.xls` exports.

### Changed
- **Import menu renamed `Import Data…`** (was `Import CSV / Excel / Prism…`), now covering CSV / TSV, Excel,
  GraphPad Prism (`.pzfx` / `.prism`), and StatView (`.sv`).
- **Compact column header collapsed to two rows** for single within-factor compacts — the compact name over the
  level labels — removing the redundant empty strip that a third header row previously left under each column.

### Validation
- StatView import checked against byte-exact StatView spreadsheet exports: column order and numeric / text /
  categorical values reproduced exactly; all imported compacts structurally valid; a small number of irregularly
  coded categorical columns flagged for manual review.

---

## 2026-06-27 — Automated installers & a friendlier packaging guide

### Added
- **GitHub Actions release workflow** in the desktop kit (`.github/workflows/release.yml`): pushes or a
  manual run build VibeStat on cloud macOS, Windows, and Linux machines and attach the `.dmg` / `.msi` /
  `.deb` to a draft GitHub Release.
- **Packaging guide: a "revision cycle" section** explaining how user feedback becomes a shipped
  update — the difference between pushing source and cutting a release, which files to update,
  version bumping (MAJOR.MINOR.PATCH), and that desktop apps do not self-update by default.
- **Packaging guide: plain-language Terminal / Git / GitHub primer** for first-time users, plus a fully
  worked, consolidated GitHub Actions section — where the workflow file must live
  (`.github/workflows/` on `main`), granting write permission, setting bundle targets, triggering a
  build, collecting the installers, and a troubleshooting checklist.
- **Project Overview: a "Distribution: cross-platform installers via GitHub Actions" subsection.**
- **User Guide and Project Overview brought up to date** with the interface changes: the
  "Power Analysis" naming, a brief "Interface conveniences" note (cell drag-select, draggable
  dialogs/legend, plot typography, Settings), and a new revision-history row and timeline phase.
- **Frozen `VibeStat_v1.2.jsx`** milestone snapshot.

### Changed
- **Desktop kit `tauri.conf.json` bundle targets set to `"all"`** so every runner emits its native
  installer (the macOS-only `["app","dmg"]` value left Windows/Linux with nothing to package).
- **Default window layout:** lowered the Analysis View and Variables row so it clears the Dataset
  window's title bar (no more slight overlap on launch).

---

## 2026-06-22 — Desktop polish, clipboard, and a blank-slate workflow

### Added
- **Draggable Plot Settings and ANOVA Setup dialogs** — grab either dialog’s title bar to move it
  aside (the workspace windows, including the Analysis Browser, were already drag-and-droppable).
- **Graph axis-label & legend typography** in Plot Settings — font size for axis titles, tick
  numbers, and the legend, each with bold / italic toggles for titles and the legend.
- **Draggable legend** — drag the legend anywhere on a graph to position it freely; the dialog’s
  position pointers still work and a “reset position” control returns it to the anchored layout.
- **Click-drag cell selection** in the dataset grid — drag across cells to select a rectangle
  (Shift-click still works); Copy/Cut/Paste operate on the selection.
- **Settings** in the VibeStat (apple) menu — configure the canvas color and pattern
  (solid colors, a custom color picker, and None / Pinstripe / Dots / Grid). The choice is saved
  with the project.
- **New Dataset** in the File menu — opens a fresh, empty sheet with one variable (after a confirm).
- **Cell-range copy / cut / paste in the dataset grid.** Click a cell and Shift-click another to select
  a rectangular block; Copy/Cut places it on the clipboard as tab-delimited text, and Paste drops a
  block in starting at the selected cell — works within the sheet and to/from other apps.
- **System clipboard in the dataset grid.** Paste tab/newline-delimited data (e.g. a range
  copied from Excel) into a cell and it fills outward from there, growing rows and columns to
  fit; a single value still drops into just the focused cell. Select column(s) and Copy/Cut to
  put their data — with headers — on the clipboard as tab-delimited text for pasting elsewhere.
- **Standard Edit menu on macOS.** The native menu's Edit submenu now carries Undo/Redo plus the
  OS-standard Cut, Copy, Paste, and Select All. On macOS these menu items are what bind the
  ⌘X/⌘C/⌘V/⌘A shortcuts; without them the shortcuts never reached the webview.
- **Open Sample Dataset.** A bundled mixed repeated-measures example is loadable from
  File → Open Sample Dataset (works in the web build too); the desktop kit ships it as
  `samples/mixed-RM-study.vibestat.json`.
- **Delete Variable** button at the bottom of the dataset window, and Delete/Backspace removes the
  selected variable from the Variables browser or grid (with a confirmation, and ignored while
  typing in a field).
- **Docked Analysis View navigator** — a resizable, collapsible outline pane that groups analyses
  (ANOVA follow-ups nested under their parent), offers an "All results" view, and scrolls the
  detail pane to the selected entry.
- **WindowShade** collapse — roll any window up to its title bar via the top-right box or a
  double-click on the title bar; the Variables window now floats above the others.

### Changed
- **Default window layout** — the Variables window now opens aligned with the top of the Analysis
  View, and the Analysis Browser opens tall enough to show the full list of analyses.
- **“Power Analysis”** is now labelled consistently in the Analysis Browser and the Analyze menu.
- **Variables browser auto-grows.** Selecting a compact variable no longer squeezes the variable
  list — the list keeps a minimum height and the window grows below it to fit the Expand panel.
- **Non-overlapping default window layout** with a shorter Analysis Browser (sized to its list), a
  taller Variables window, and a larger default canvas (desktop window 1180×880).
- **Removed the empty in-window menu strip on macOS.** With the native macOS menu bar in place, the
  old in-canvas menu strip was redundant; the top strip is now an invisible window-drag region that
  blends into the canvas instead of an empty toolbar.
- **Blank launch.** The app now opens to a single empty column instead of the sample data.
- **Dataset window title** reads "Dataset" until a file is involved, then tracks the file name on
  save, open, import, or loading the sample.
- **Native macOS window** is frameless/transparent with a draggable native title bar, and now
  fills the whole window in the desktop build.
- **`.pzfx` grouped repeated-measures import** transposes to match the `.prism` importer
  (replicate subcolumns treated as repeated subjects; assumption noted in the import panel).

### Fixed
- **Column drag-to-reorder** now works in the desktop app. It previously used HTML5 drag-and-drop,
  which the macOS WebView handles unreliably; it now uses pointer events (the same mechanism as
  column resizing), so dragging a variable's grip to a new position works on macOS.
- **Graph &amp; table exports on the desktop** (SVG / PNG / PDF / CSV) now save through the native
  save dialog + filesystem, and the graph **Copy** button writes the image via the clipboard
  plugin; previously all of these used the browser `<a download>` / Clipboard API, which the
  macOS webview ignores, so nothing happened. The browser build is unchanged. (Copy requires the
  `clipboard-manager` plugin and Tauri's `image-png` feature — see the kit SETUP.)
- **Desktop clipboard** was inert because the native Edit menu lacked the standard clipboard items
  (root cause above).
- **Artifact-breaking dependency removed:** the `.prism`/`.pzfx` import path no longer uses
  `fflate`; it uses the browser's native `DecompressionStream` plus a minimal ZIP reader, keeping
  the single-file source compatible with the artifact sandbox.
- **React StrictMode** could silently cancel native-menu setup; initialization now uses
  module-level singletons so the menu builds exactly once.

---

## 2026-06-18 — v1.1 — Post-v1.0 UI refinements

### Changed
- Analysis Browser opens with its categories collapsed.
- ANOVA follow-ups (means tables, interaction graphs, post-hoc) inherit the variable assignments
  of the ANOVA selected in the Analysis View instead of re-prompting.
- Dataset columns can be reordered by drag-and-drop — single columns individually, and a compact
  variable's columns together as one block; reordering is undoable.

---

## 2026-06-16 — v1.0 — First milestone

### Added
- Power & sample-size analysis across six test families with a live power-vs-N curve
  (validated to ~1e-12 vs statsmodels & pingouin).
- GraphPad Prism `.pzfx` import (Column/Grouped/XY/Contingency, replicate subcolumns, labels,
  Info-sheet notes) with a multi-table picker (33/33 validated).
- Publishing & citation metadata: MIT `LICENSE`, `CITATION.cff` (ORCID, repo, reserved DOI
  10.5281/zenodo.20720153), About dialog with how-to-cite, `.gitignore`.
- Expanded User Guide (15 sections, with figures) and a first-timer Desktop Packaging Guide
  (GitHub, Zenodo DOI, and an Electron appendix).
- `VibeStat.zip` consolidated, repo-ready bundle.

### Note
The save-file format is at **version 4**. The complete classical-analysis library
(descriptives, regression/GLM, factorial & repeated-measures/mixed ANOVA with sphericity and
effect sizes, t-tests and contrasts, nonparametrics, correlation & reliability, contingency
tables, power, and publication graphics) was built and validated across June 2026 over six
internal revisions before the v1.0 freeze.
