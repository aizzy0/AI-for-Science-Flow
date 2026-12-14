---
name: origin-batch-plot
description: Reproduce an existing Origin (OriginLab) project's figures for new data. Given an .opju whose graphs define the style, plus one or more new data files, import the data into per-sample project folders and regenerate matching figures without rebuilding the styling. Use for batch figure production from any template -- spectroscopy, XRD, kinetics, instrument exports -- when the user wants further samples, runs, or conditions plotted exactly like an existing figure. Drives Origin on Windows through COM + LabTalk. Do not use to design a new figure style, to plot outside Origin, or when no template project exists. Chinese triggers 中文触发：按模板批量出图、Origin 批量导入画图、照着已有图做新样品.
---

# Origin Batch Plot

Replicate an existing Origin project's figures for new data without rebuilding the style by hand. Style is preserved by **copying the original graph objects and swapping the data underneath**, never by re-drawing.

## What this covers

The template `.opju` is the style contract. Whatever its graphs look like -- line, scatter, multi-panel, waterfall, contour, stacked spectra, error bars, custom axes and scale bars -- the mechanism is the same, so this works for any plot type and any discipline. Only two things have to hold:

- the template project exists and its graphs are the ones to imitate;
- each new data file can be arranged to match the column organization the template's worksheets already have.

Grouping is whatever the user asks for, typically one project-explorer folder per sample.

## Core idea

Origin resolves a plot's data by dataset name (`Book_Col`). Two graphs pointing at the same dataset cannot be made to show different data by renaming books, and the COM `ChangeData` call is not reliably usable. The sequence that works:

1. Snapshot a **template project** once: the source worksheets plus the template graphs, all moved to the project root so later merges do not drag a folder tree along.
2. For each new dataset, copy the template and **replace the source worksheets' data in place** with the import command. Every graph that references those worksheets follows automatically -- axis ranges, scale bars, colors, line widths and fonts are untouched.
3. Rename the worksheets and graphs to per-sample names, then merge each work project into its own folder in the destination project with `pe_load`.

## Pre-flight checkpoint 1: does the new data fit the template?

Before importing anything, work out the template's **data contract** and check the new files against it.

Run `scripts/origin_probe.ps1 -Project <path.opju>`. For every template graph it prints the dataset behind each plot (`<Book>_<Col>`) plus the plot count. From that, and from the worksheet list, establish:

- which worksheet each graph draws from;
- how many columns that worksheet has, and which column roles the graphs depend on (X column, the Y columns, any error columns);
- how many data rows the template holds.

Then compare with the new files. Run `scripts/origin_data_prep.py inspect` and compare column counts and the header against the template.

- **Compatible** (same column organization, comparable header) -> proceed.
- **Incompatible** (different column count, different column order, missing error columns, a different sheet layout) -> **stop and ask the user.** Do not import and hope; a mismatched import silently produces wrong figures because the graphs keep pointing at the same column positions.

If the user wants to go ahead anyway, agree explicitly on how the columns map before importing, and say in the report that the mapping was asserted rather than verified.

## Pre-flight checkpoint 2: trimming after import

**Never decide for the user whether to delete rows after import.** Data exports routinely carry a non-data row immediately under the header -- instrument metadata, unit rows, or a line of axis tick values such as `0  10  20 ...`. Whether it must go depends on the export and on the user's intent.

At the start of every run:

1. Run `scripts/origin_data_prep.py inspect` on the supplied files.
2. Report per file: column count, header row, and the first few data rows, calling out any candidate non-data row explicitly.
3. Ask whether to import as-is or drop specific data rows, and **wait for the answer**.
4. Only then run `prepare` with the user's decision.

If the user already stated the rule for this run (for example "drop row 1 of every file"), apply exactly that rule and do not re-ask.

## Environment probe

Confirm before touching any project:

- Origin installed and the COM class registered: `HKLM:\SOFTWARE\Classes\Origin.Application`.
- Whether `Origin64.exe` is already running. If it is, do not kill it -- the user may have unsaved work.
- A Python 3 interpreter (workspace-bundled Python, `python` on PATH, or conda) for `scripts/origin_data_prep.py`.

Read `references/origin-com-labtalk.md` for the COM surface, the LabTalk commands that work, and the failure modes. Consult it before improvising new LabTalk.

## Workflow

### 1. Inspect and prepare sources

Complete both pre-flight checkpoints. Then stage importable copies:

```powershell
python scripts/origin_data_prep.py prepare --outdir <temp> --drop-rows 1 "SampleA_run1=<src>" "SampleA_run2=<src>"
```

**Non-ASCII file paths break `impasc`.** Always import from the staged copies, never from the original path.

### 2. Snapshot the template project

Copy the destination `.opju` to a scratch path and delete everything except the template worksheets and template graphs; move those to the root. Save. This snapshot is reused for every sample, so builds stay fast and merges stay clean.

Two cleanups are mandatory here, because **whatever folders the snapshot still contains get recreated inside every destination folder by the later merge**:

- Delete `sparkline*` helper pages. `win -c <name>` removes a page.
- Delete every folder left empty by the page moves:

```labtalk
run- xf pe_rmdir folpromt:=0 pgpromt:=0 folder:="/<project>/<old folder>";
```

The `folpromt:=0 pgpromt:=0` flags are what stop the modal confirmation from blocking a headless session; without them the call hangs forever. Skipping this step is exactly why merged samples end up carrying empty stub subfolders inside them.

### 3. Build one work project per dataset

For each sample, in a fresh Origin session on a copy of the template:

1. Activate the target worksheet (`win -a <sheet>;`).
2. Import into it -- `impasc fname:="<staged copy>";` for ASCII/CSV. This **replaces that worksheet's data in place** and renames the book after the file; graphs referencing it follow.
3. Repeat for the remaining worksheets.
4. Rename books and graphs to per-sample names with `win -r`.
5. Delete any newly created `sparkline*` pages.
6. `Execute('save;')`.

**`impasc` without a preceding `newbook` overwrites the active worksheet.** That is exactly what this step relies on -- but it also means a stray import can silently destroy data. When a fresh independent book is wanted instead, issue `newbook;` first.

**Non-ASCII formats.** The in-place replacement behaviour is verified for `impasc`. For Excel or another X-Function, do a single dry run first: import one file, then re-read the graph's dataset names and one or two values to confirm both that the worksheet was replaced and that the graphs followed. Only then batch the rest.

### 4. Merge into the destination project

In one session on the destination `.opju`, for each sample create the folder under the intended parent, enter it, and merge:

```labtalk
pe_cd "/<parent folder>";
string fp$ = "";
pe_mkdir f:="Sample A" p:=fp$;
pe_cd "/<parent folder>/Sample A";
pe_load fname:="<scratch>\W_SampleA.opju";
```

Then save. Because the work projects keep every page at the root and carry no folders of their own, `pe_load` deposits the pages directly into the current folder with no extra subfolder.

**Check the save actually landed.** Read the `.opju` file's size or modification time from outside Origin. `save;` returned True on one run and False on another for equivalent edits in this workflow, and a False return means nothing was written -- the next load then shows the change missing. If it reports False, retry with `doc -s;`.

### 5. Verify

Do not report success on the build alone. Re-load the saved project and check, with the numbers printed:

- every graph exists and sits in the expected folder;
- plot count and first/last dataset name per graph;
- X and Y axis ranges per graph against the template's values -- **re-apply them if they drifted**;
- worksheet column counts and row counts against the staged files;
- **no stray subfolders inside any sample folder**; probe each suspected path with `pe_cd`, which returns False for a path that does not exist:
  ```labtalk
  pe_cd "/<parent>/<sample>/<suspected stub>";
  ```
- export representative graphs to PNG and look at them.

Axis ranges drift in this workflow. Re-check them every run and reset with `layer.x.from = <v>; layer.x.to = <v>;` (same for `layer.y`), then save again and re-load to confirm the values persisted.

### 7. Clean up the Origin processes

`$o.Exit()` does not reliably terminate the hidden COM server. An orphaned `Origin64.exe -Embedding` process makes Origin look broken to the user: because Origin behaves as a single instance, double-clicking any `.opju` is routed to that headless instance and no window ever appears. The project file itself is untouched and not even locked, so the symptom is easy to misread as corruption.

After the last Origin call, release the COM reference, exit, then confirm nothing is left:

```powershell
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) | Out-Null
$o.Exit()
Get-CimInstance Win32_Process -Filter "Name='Origin64.exe'" | Select-Object ProcessId, CommandLine
```

Treat any `-Embedding` process with no window title as an orphan and clear it before reporting success. See `references/origin-com-labtalk.md` for the full diagnosis.

## Reporting

Report, per sample: folder created, worksheet names, graph names, plot counts, axis ranges, and any deviation from the template. Flag anything that needs a decision -- a scale bar whose label changed, a range that clips data, a long name that no longer matches the axis, a column mapping that was assumed rather than checked.

State plainly which of the two pre-flight checkpoints was confirmed by inspection and which was answered by the user from memory.

## Scope

- Import and plot only. Do not export images unless asked; keep deliverables to the `.opju` plus a backup of the pre-existing project.
- Leave `<project>_backup*` files in place. Some environments block file deletion, so offer cleanup rather than assuming it succeeded.
- This skill reproduces an existing style. If the user actually wants a new figure design, that is a different job.
