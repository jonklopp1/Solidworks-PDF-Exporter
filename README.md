# Pack and Go Drawing PDF Exporter

This is a starter automation for exporting SolidWorks drawings to PDF from a Pack and Go folder.

The current first-draft workflow is intentionally simple:

- You can either create a Pack and Go folder yourself, or let the app create one from a top assembly.
- The app scans that folder recursively for `.SLDDRW` files.
- The app exports PDFs to your selected output folder.
- CSV logs for exported, missing, skipped, and failed drawings.
- A sorted `parts_without_drawings.txt` report lists Pack and Go parts that do not have a matching drawing file.
- A sorted `assemblies_without_drawings.txt` report lists Pack and Go assemblies that do not have a matching drawing file.

Because external SolidWorks COM automation has been unreliable on this workstation, this folder-based workflow also includes a SolidWorks macro module, `PackAndGoPdfExporter.bas`, as a fallback. Run that macro inside SolidWorks if the external PowerShell export still fails.

## Files

- `Export-PackAndGoDrawings.ps1` - Main Pack and Go folder exporter script.
- `Start-PdmPdfExporter.ps1` - Friendly Windows app for selecting the Pack and Go folder and PDF output folder.
- `Launch PDF Exporter.bat` - Double-click launcher for the app.
- `pack-and-go-config.json` - Config used by the app/exporter.
- `PackAndGoPdfExporter.bas` - SolidWorks VBA macro module fallback.
- `logs/` - Default location for CSV reports.

## Friendly App

Double-click:

```text
Launch PDF Exporter.bat
```

The app lets you browse for:

- A top assembly, if you want the app to create the Pack and Go first
- The Pack and Go folder
- The PDF output folder

Leave `Dry run only` checked the first time. That writes the CSV plan and missing-drawing report without exporting PDFs.

## Basic Use

1. Double-click `Launch PDF Exporter.bat`.
2. To use an existing Pack and Go, leave `Create Pack and Go from top assembly first` unchecked and select that folder.
3. To have the app run Pack and Go, check `Create Pack and Go from top assembly first`, select the top assembly, and select the folder where Pack and Go should be created.
4. Select the PDF output folder.
5. Run a dry run first.
6. Uncheck dry run and run the export.

## Resuming and rebuilding packages

Click **Cancel** to stop after the current operation. Wait for **Cancelled** before restarting. Closing the window during an export also offers to cancel and wait for cleanup. Completed PDFs remain available. A cancelled master merge preserves the previous master. A busy SOLIDWORKS call must return for cleanup to finish, so check for open prompts if cancellation takes a while.

- To resume after an interruption, reuse the Pack and Go folder, clear "Create Pack and Go from top assembly first" and select "Skip all existing PDFs" under "Existing PDFs". Clear "Dry run only" and click Run. The exporter checks filenames only, including any older or incomplete PDFs. Move damaged PDFs out of the folder before resuming.
- To rebuild the master, select "Make master list only", choose the PDF output folder, then click "Merge PDFs". The assembly field is optional. Its filename controls the master name and first drawing. Clear it to use the folder name. The merge uses drawing PDFs directly in that folder, skips prior masters, and includes existing summary reports. This mode skips SOLIDWORKS and Pack and Go.

## Speed Tips

- Select `Skip up-to-date PDFs` for normal reruns. The exporter skips a PDF when its timestamp is at least as recent as the drawing.
- Leave `Show SolidWorks while exporting` unchecked unless you are troubleshooting.
- Keep `Flatten Pack and Go folder` checked for the simplest and fastest scan/export pass.
- Leave `Include Toolbox components` unchecked unless you need Toolbox part files in the package.
- For very large assemblies, create the Pack and Go folder on a local drive first, then export PDFs to the network/job folder.
- For repeat PDF runs, uncheck `Create Pack and Go from top assembly first` and reuse the existing Pack and Go folder.
- Select `Overwrite all PDFs` for a full re-export.
- PDF export saves to a short local temp path first, then copies to the selected output folder. This avoids many SolidWorks failures on long or network output paths.
- `IdleTimeoutMinutes` in `pack-and-go-config.json` stops the helper if it produces no output for too long. Default is 10 minutes.

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\Export-PackAndGoDrawings.ps1 -ConfigPath .\pack-and-go-config.json
```

## Recommended Workflow

Start with one small assembly first.

```powershell
.\Export-PackAndGoDrawings.ps1 -ConfigPath .\pack-and-go-config.json -DryRun
```

Check `logs\pack_and_go_export_plan.csv`. Once the plan looks right, run without `-DryRun`.

## Troubleshooting

If Pack and Go fails while opening the top assembly with `swFileCriticalDataRepairError`, open that assembly manually in SolidWorks, allow any repair prompts to finish, rebuild/save the assembly, then rerun the exporter.

## Notes

- The Pack and Go folder must include `.SLDDRW` files.
- When the app creates Pack and Go, it asks SolidWorks to include drawings.
- `Flatten Pack and Go folder` copies the package into one folder, which makes PDF export simpler.
- Drawings are opened read-only and silently during export to reduce SolidWorks overhead.
- When `Show SolidWorks while exporting` is unchecked, the exporter hides the SolidWorks application window but leaves document visibility alone for reliable PDF export.
- Each opened drawing is closed after export by SolidWorks title and filename.
- PDF names are based on drawing filenames.

## Good Next Improvements

- Package this into a proper SolidWorks add-in or compiled utility.
- Add revision-aware PDF names.
- Combine PDFs into one package.
