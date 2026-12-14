# Driving Origin from PowerShell COM + LabTalk

Origin exposes a COM automation server (`Origin.Application`). On the machines this workflow was built against, the Python route was unavailable -- `originpro` was not installed and `pywin32` was present but broken -- while the COM server worked. PowerShell drives it directly with no extra packages.

## Session skeleton

```powershell
$o = New-Object -ComObject Origin.Application
$o.Visible = 0                      # keep hidden; the COM API still works headless
$o.Load('D:\path\project.opju')     # handles spaces and unicode; LabTalk doc -o does not
Start-Sleep -Seconds 3              # Origin needs a moment after load
# ... work ...
$o.Execute('save;')                 # see below: not $o.Save()
Start-Sleep -Seconds 8
$o.Exit()
```

Always run each script in a **fresh** `powershell -File` process so the COM reference is released on exit. Reusing one long-lived process across projects leads to stale references and COM faults.

## The API surface that actually matters

| Member | Notes |
|---|---|
| `Execute(labtalk)` | Runs LabTalk. **Returns a boolean, not the output.** Almost never surfaces an error message -- a `False` return is all you get. |
| `Load(path)` | Opens a project. Prefer this over LabTalk `doc -o`. |
| `Save()` | **Returns `False` and does nothing.** Use `Execute('save;')`. There is no `SaveAs` method. |
| `LTStr(expr)` | Parameterized property. Read a LabTalk **string** expression back into PowerShell. This is the main way to get data out. |
| `LTVar(expr)` | Same, for numbers. |
| `PutLTStr` / `PutLTVar` | Push values in (rarely needed). |
| `FindGraphLayer(name)` | Returns a GraphLayer object. **Fails (`$null`) for many renamed windows**, including names containing underscores or digits after a rename. Do not rely on it for verification. |
| `NewDataRange(str)` | Returns a DataRange; `.Range` echoes the resolved reference. |
| `Exit()` | Quit. |

Useful on the returned objects: `GraphLayer.DataPlots` (a collection, `.Count`), `DataPlot.GetDatasetName()`, `DataPlot.Destroy()`, `GraphLayer.PEPath` (project-explorer path such as `/Parent/Sample A/`). `GraphLayer.Theme` and `DataPlot.Theme` read and assign without error but assignment failed unpredictably in practice -- do not build a workflow on them. `DataPlot.ChangeData` takes `(DataObj, Designation, KeepModifiers)` per the type library, but no argument combination was found that works; avoid it.

## Reading LabTalk output back

Because `Execute` only returns a boolean, accumulate into a LabTalk string variable and read it with `LTStr`:

```powershell
$o.Execute('string pl$ = "";') | Out-Null
$o.Execute('doc -e P { pl$ = pl$ + "%H" + "|"; }') | Out-Null
$names = ($o.LTStr('pl$')) -split '\|' | Where-Object { $_ }
```

`%H` is the window name inside `doc -e` loops. `doc -e P` iterates plot pages (graphs), `doc -e W` iterates worksheets. `doc -e *` fails.

Note `doc -e W` is not reliably folder-scoped -- it has been observed listing worksheets from more than one folder. Do not use it to prove placement; use `GraphLayer.PEPath` for graphs.

## LabTalk commands that work

| Purpose | Syntax |
|---|---|
| Change project-explorer folder | `pe_cd "/Batch1";` -- forward slashes, leading slash for the project root |
| Create folder | `pe_mkdir f:="Sample A" p:=fp$;` -- `fp$` receives the created path |
| Move a page to a folder | `pe_move <page> fp$;` -- the destination must be a path variable; a bare quoted path failed. Moving to root: `string root$ = "/";` then `pe_move <page> root$;` |
| Merge another project into the current folder | `pe_load fname:="<path>.opju";` -- the key to assembling a project from per-sample pieces |
| Activate a window | `win -a <name>;` |
| Duplicate the active window | `win -d;` -- preserves all formatting; the copy lands in the same folder as the source |
| Rename a window | `win -r <old> <new>;` |
| Delete a page | `win -c <name>;` |
| Import | `newbook; impasc fname:="<ascii path>";` -- `newbook` first, see hazards |
| Import replacing the active book | `impasc fname:="<ascii path>";` -- no `newbook` |
| Plot columns against one X | `plotxy iy:=[Book]Sheet!(1,2:37) plot:=200 ogl:=[Graph]1!;` -- `plot:=200` is a line plot; the `(1,2:37)` form means X = column 1, Y = columns 2 through 37. `(B:AK)` did **not** expand and produced only two plots. |
| Set an axis range | `layer.x.from = 2200;` / `layer.x.to = 800;` (also `layer.y`) |
| Export a graph | `expGraph type:=png path:="<dir>" filename:="<name>" overwrite:=1;` |

## Hazards and failure modes

**Non-ASCII paths break `impasc`.** A path containing non-ASCII characters made the import return `False` and quietly leave an empty book behind, while the same file copied to an ASCII path imported fine. Copy sources to an ASCII scratch directory first. ASCII *file names* also matter because Origin names the new book after them.

**`impasc` without `newbook` overwrites the active workbook.** The book is renamed to match the imported file and its old data is lost. This is dangerous by accident and useful by design: it is how this workflow swaps data underneath existing graphs, because every plot referencing that book follows the new name automatically. Always know which is intended.

**Empty folders survive `pe_move`, then multiply through `pe_load`.** Moving pages to the project root leaves the old folder behind, empty. `pe_load` recreates the source project's folder structure inside the destination folder, so every merged sample silently inherits stub subfolders (for example a `CHA NH3-O2/` and a `CHA O2-NH3/` sitting empty inside every new sample folder). Two consequences: delete the stub while building the work project, and check for stray subfolders after merging.

**Bare `pe_rmdir` hangs; the X-Function form with prompts off does not.** Called plainly it opens a modal confirmation dialog that never resolves in a headless session and the call blocks forever. Origin's own `Samples\LabTalk Script Examples\SampleOPJ.OGS` shows the flags that suppress the prompts:

```labtalk
run- xf pe_rmdir folpromt:=0 pgpromt:=0 folder:="/Parent/Sample A/Stub Folder";
```

`folpromt` and `pgpromt` set to 0 disable the folder and page prompts. With them the call returns immediately. Verify with `pe_cd` on the path afterwards: a successful delete makes `pe_cd` return False.

**Stale `-Embedding` COM servers block the user from opening Origin at all.** `$o.Exit()` does not always terminate the hidden server. The process survives as `Origin64.exe -Embedding` (parent `svchost.exe`, no window handle, a few hundred MB resident) and Origin behaves as a single-instance application, so when the user double-clicks an `.opju` the open request is handed to that headless instance and nothing appears. The file is fine and is not even locked -- the symptom is purely the orphaned process.

Find them with:

```powershell
Get-CimInstance Win32_Process -Filter "Name='Origin64.exe'" | Select-Object ProcessId, CommandLine
```

Any entry whose command line ends in `-Embedding` and that has no window title is an orphan. Clear them with `Get-Process Origin64 | Stop-Process -Force` after confirming the user has no visible Origin window open. Release the COM reference before exiting (`[System.Runtime.InteropServices.Marshal]::ReleaseComObject($o)`) and re-check the process list afterwards.

**`save;` is not reliably trustworthy.** In the same workflow it returned True on one run and False on another for equivalent edits, and False means nothing was written -- the next load then shows the change missing. Treat the return value as advisory: confirm the save by comparing the `.opju` file's size or modification time from outside Origin, and retry with `doc -s;` when it reports False.

**Underscores are stripped from window names.** Renaming a book to `SampleA_run1` produced a sheet called `SampleArun1`. Read names back rather than assuming the rename landed as typed.

**Axis ranges drift.** Graphs whose X axis had been set to `2000 -> 800` were later found at `2200 -> 800` after save/reload cycles, including graphs that had not been touched. Always re-read `layer.x.from` / `layer.y.from` after a save-and-reload and re-apply the intended values.

**Scale bars re-label themselves when an axis range changes.** The bar keeps its on-canvas length and Origin recomputes the number from the new axis span -- a bar labelled `0.042` on a `-0.175..0.2` axis became `0.091` after the axis was widened to `-0.40..0.42`. The bar stays correct, but the printed value changes; surface this to the user rather than letting it pass silently.

**`sparkline*` helper pages regenerate on import.** They appear as ordinary pages in `doc -e P` and will be duplicated by `pe_load` if left in place. Delete them in each work project after the imports and before saving.

**Long names are not updated automatically.** A graph kept a long name that described its old range (still reading `2000-800`) after the X axis had been changed to 2200-800. Check long names against axis ranges and flag mismatches.

## Recovering a COM method signature from the type library

When a COM method rejects every argument shape, read the method's parameter names out of Origin's type library (`Origin8.tlb` in the install directory) and grep the readable strings:

```python
import re
d = open(r'<install>\Origin8.tlb','rb').read()
texts = [r.decode('ascii','ignore') for r in re.findall(rb'[ -~]{3,}', d)]
for i, t in enumerate(texts):
    if 'ChangeData' in t:
        print([texts[j] for j in range(max(0,i-3), min(len(texts), i+6))])
```

This revealed `ChangeData(UpDataObj, lpcszDesignation, bKeepModifiers)` -- the parameter names told us the second argument was a string, not the DataRange object every failing call had supplied.

## Diagnostics that were worth the time

- `$o | Get-Member` to enumerate the real method list instead of guessing.
- Searching the install directory for X-Function help (`Localization\C\XFInfo.txt`) to find whether a purpose-built X-Function exists, and for sample scripts (`Samples\**\*.ogs`) that demonstrate a command's correct syntax. This is how the `pe_rmdir` prompt-suppression flags were found, after the plain call had hung twice.
- Comparing against a known-good backup copy of the project to distinguish changes the workflow caused from changes that were already there.
