# Express7 CytoSummary

A Python, SQLite, and Tkinter/CustomTkinter desktop tool for flow cytometry data summaries, validation statistics, and Excel consistency checks.

**Latest update documented here: V3.5.5**  
Author: Guibin Huang

The software interface and exported worksheet names remain unchanged. Chinese labels below identify existing controls, worksheets, and files.

## Main features

- Organise data by project and panel, with subject information, sample results, and operation records. Search and paginate the workbench and subject library.
- Export summaries, calculation details, change records, and replicate CVs with configurable decimal places or significant figures.
- Set validation runs and a baseline manually, then calculate within-run CVs and CVs comparing run means with the baseline mean.
- Compare selected worksheets and columns in two Excel workbooks and export per-sample checks and detailed differences without modifying the originals.

## Installation and launch

Install Python with Tkinter on Windows. Download and extract the repository, open a terminal in its folder, and run:

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe express7_v2.py
```

Keep `express7_v2.py` and `consistency_check.py` in the same directory. The main script retains its original filename.

Create a database or select an existing one when prompted. Existing users can select their original database without reimporting data. Do not edit the same database with two software versions simultaneously.

## Version notes

### V3.5.5: Horizontal scrolling in validation exports

The validation summary (`验证Summary`) and formula summary (`验证Summary公式`) now freeze only the header row. Previously, freezing the first 14 columns could hide right-hand metrics on ordinary screens. Calculations and data are unchanged. For existing exports, unfreeze panes in Excel; exporting again with this version applies the fix.

### V3.5.4: Paired validation result and formula sheets

- `验证Summary` is the value sheet. It retains original tubes by material, run, analyst, and tube group, and adds Mean and CV% rows below each sample tube group. Control/FMO tubes remain visible but do not contribute to sample statistics.
- `验证Summary公式` has the same layout. Mean, CV, and baseline comparisons use actual Excel formulas referencing unrounded values in `验证计算明细`.
- A separate final section shows Baseline Mean, current Run Mean, and the CV of those two means. This retains the sample CV calculation for two run means; it is not an ANOVA estimate of between-run precision.
- Within-run results can be exported without assigning validation batches. A baseline is not selected automatically. Missing replicates, zero means, and ambiguous sources retain their existing flags; missing results are not filled with zero.
- Mean follows the configured precision of the corresponding raw reporting metric. Without a matching setting, raw Events default to integers and Mean to one decimal place. CV uses the current panel's independent CV precision.
- Validation CV, raw data, source information, history, and calculation notes are retained. The new calculation-detail sheet traces formula inputs.
- Existing databases and configurations remain compatible, with no added dependencies. Re-export validation results to use the new layout.

Synthetic data checks covered the paired sheets, material grouping, controls, missing replicates, zero means, and unassigned batches, with regression checks for routine ABS exports. This was not formal software validation.

### V3.5.3: Direct ABS formulas

For bead-based ABS in the current panel, the Summary formula sheet (`Summary公式`) now uses the four source cells directly:

`Events / Beads Events × Total Beads / Blood Volume`

It no longer only references a precomputed ABS value. The outer ROUND still applies configured precision. The Summary value sheet and calculation definitions are unchanged. Cross-panel references and derived calculations retain their existing formulas and traceability. Re-export after updating.

### V3.5.2: Single-panel reporting templates

Reporting configurations are saved, exported, and loaded for the current panel only. The multi-panel method-template entry point is removed, and loading does not automatically create a project.

Cross-panel ABS templates reconnect sources by panel name in the current project. Load and save the source panel's ABS configuration first. Templates do not carry specific source-record selections or change import mappings or validation-run settings.

Older full-method templates contribute only the configuration whose panel name matches the current panel; they do not create other panels. Databases, existing data, and calculation definitions are unchanged.

### V3.5.1: Configuration loading fix

The top-level Load Configuration control (`载入配置`) distinguishes single-panel configurations from full-method templates. For full templates, entering a new project name creates the panels and reconnects ABS sources without overwriting the current project. Cancelling makes no changes. Invalid reporting-item lists produce a clear message instead of a raw columns-field error.

### V3.5.0: Method setup and reporting-item operations

1. Method Template / Copy accepts a method name, version, and new project name. It can save all panel configurations as a template or copy them to a new project, with JSON import/export. Templates exclude samples, run-specific beads/blood volumes, validation-run groups, and specific parent-source record selections. Cross-panel relationships reconnect to the new panels. Existing projects do not change. A method name/version pair is not overwritten; use a new version. The template scope was subsequently narrowed in V3.5.2.
2. Reporting items support search. Double-click output names or precision to edit; Enter applies and Esc cancels. Ctrl selects multiple items, Shift selects a range, and Ctrl+A selects all visible items. Batch precision remains available.
3. Drag rows to reorder, including groups of selected metrics, with scrolling near list edges. Clear search before reordering so hidden-item positions are unambiguous. Up/down arrows are removed.
4. Report / Do Not Report (`汇报 / 暂不汇报`) toggles selected items without deleting their configuration. Hidden metrics can still supply calculations. They are omitted from Summary and its formula sheet but remain traceable in calculation details.
5. Reference ABS from Another Panel (`引用其他Panel ABS`) lists only bead-based ABS from other panels. Referenced columns and downstream subpopulations share source selections. Same-run records take priority; ambiguous sources are not chosen arbitrarily.
6. Batch Generate ABS (`批量生成ABS`) creates bead-based ABS items from selected Events metrics, or subpopulation items from percentage metrics and an already referenced ABS. Percentages default to 0–100, with a 0–1 option. Relationships are shown before generation.
7. When several sources exist, select the parent source tube on the ABS reference (`指定父群来源管`); subpopulations share that choice. Reference items can also use the mean of same-run replicates, subject to existing replicate-validity checks.
8. Check Configuration (`检查配置`) checks relationships and available source columns in imported data. Templates can be prepared before data import; missing run parameters do not prevent saving method configurations.
9. The individual metric form is collapsed by default. Existing raw metrics and cross-panel configurations remain compatible. Calculation definitions, the paired Summary sheets, and dependencies are unchanged.

Synthetic checks covered direct ABS, derived subpopulations, shared source selections, ambiguous sources, hidden columns, template reconnection, and rollback after failure. Checks also covered batch precision for 140 items, older exports, and UI operations. This was not formal software validation. Back up the database before upgrading.

### V3.4.7: Batch decimal precision

Use Ctrl, Shift, or Ctrl+A in the reporting-item list, click Batch Set Decimal Places (`批量设置小数位`), enter 0–10, apply, and save the configuration at the top. Only selected numeric metrics change; text items are skipped. Other metrics and independent CV precision remain unchanged.

### V3.4.6: Reporting layout

Reporting metrics and ABS/CV settings use separate tabs. An Edit Selected Item button, a larger metric list, and source controls shown as needed improve the layout. Calculations, configuration format, and dependencies are unchanged.

### V3.4.5: Summary value and formula sheets

Paired Summary value/formula sheets and independent Summary CV precision. Formulas and results use unrounded data; missing results are not replaced with zero.

### V3.4.4: Viewing and background processing

- Search the workbench and subject library and view 100/200/500 records per page. Filter the workbench by run; sorting applies to the entire filtered result set.
- Click the Data Issues count (`数据异常`) to show information conflicts or beads awaiting confirmation. Show All (`显示全部`) restores the view. An F flag alone does not contribute to the issue count.
- Import Issues (`导入异常`) lists problem files separately. Table search, issue filters, and pagination do not alter the Summary export scope.
- Result preview, replicate CVs, and validation calculations/exports run in the background. Previews support pagination, and batch import shows the current file and file progress.
- Summary status checks data, configuration, and Exclude F, and displays the last export time, criteria, and record count.
- The separate history page is removed. Version chains, sources, operation records, and exported change records remain available internally.

### V3.4.3: Summary statistics and consistency checks

- Summary Average and CV% rows follow the replicate-CV reporting setting (`rpt复管CV`).
- Summary timepoints use five columns: Cycle, Visit, collection phase, Pre/Post, and duration.
- Validation statistics use manually assigned batches and a baseline, with a validation summary worksheet (`验证Summary`).
- Consistency checking adds a first-sheet per-sample review (`逐样本核查`), highlighting differences according to comparison precision.

Detailed calculation definitions, missing-value handling, operating steps, and original check records are available in the [original user guide](使用说明.txt), which remains in Chinese.

## Files

| File | Purpose |
| --- | --- |
| `express7_v2.py` | Main application, database management, summary and validation exports |
| `consistency_check.py` | Excel consistency-checking module |
| `requirements.txt` | Pinned third-party dependencies |
| `使用说明.txt` | Original user guide and version history |

## Data and verification notes

The repository started from `Express7_V3_4_3_PairedCheck_no_bat.zip`; V3.4.4 improved viewing and background processing. Sample Excel files, operational databases, database backups, and local environment files are excluded through `.gitignore`.

The V3.4.4 update was checked with simulated data for pagination, issue filtering, export-condition status, background previews, and full-scope exports. Those checks did not revalidate every business calculation. Raw metrics in Excel are generally numeric, while ABS and some CVs retain formulas. Excel must calculate and save these workbooks before tools relying on cached formula values can read them.
