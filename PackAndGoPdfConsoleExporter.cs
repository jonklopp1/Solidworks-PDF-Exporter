using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

internal static class PackAndGoPdfConsoleExporter
{
    private static readonly string CancelPath = System.Environment.GetEnvironmentVariable("SW_PDF_CANCEL_FILE");

    private static void CheckCancellation()
    {
        if (File.Exists(CancelPath))
        {
            throw new OperationCanceledException();
        }
    }

    private static int Main(string[] args)
    {
        if (args.Length < 2)
        {
            Console.Error.WriteLine("Usage: PackAndGoPdfConsoleExporter.exe <pack-and-go-folder> <output-folder> [overwrite:true|false] [visible:true|false] [max-drawings] [create-pack-and-go:true|false] [top-assembly-path] [flatten-pack-and-go:true|false] [skip-up-to-date:true|false] [include-toolbox:true|false]");
            return 2;
        }

        string packFolder = args[0];
        string outputFolder = args[1];
        bool overwrite = GetBoolArg(args, 2, true);
        bool visible = GetBoolArg(args, 3, false);
        int maxDrawings = GetIntArg(args, 4, 0);
        bool createPackAndGo = GetBoolArg(args, 5, false);
        string topAssemblyPath = args.Length >= 7 ? args[6] : "";
        bool flattenPackAndGo = GetBoolArg(args, 7, true);
        bool skipUpToDate = GetBoolArg(args, 8, true);
        bool includeToolbox = GetBoolArg(args, 9, false);

        if (!createPackAndGo && !Directory.Exists(packFolder))
        {
            Console.Error.WriteLine("Pack and Go folder does not exist: " + packFolder);
            return 2;
        }

        ISldWorks swApp = null;
        int exported = 0;
        int skipped = 0;
        int failed = 0;
        bool restoreRecentLock = false;
        bool previousRecentLock = false;
        bool restoreCommandInProgress = false;
        bool previousCommandInProgress = false;
        bool restoreDrawingVisibility = false;
        bool previousDrawingVisibility = true;
        bool restorePartVisibility = false;
        bool previousPartVisibility = true;
        bool restoreAssemblyVisibility = false;
        bool previousAssemblyVisibility = true;
        string recentLockRestorePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "recent-docs-restore.txt");
        string documentVisibilityRestorePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "document-visibility-restore.txt");

        try
        {
            CheckCancellation();
            int total = 0;
            List<string> drawings = null;
            if (!createPackAndGo && !overwrite)
            {
                drawings = PrepareDrawings(packFolder, outputFolder, maxDrawings, overwrite, out total);
                if (drawings.Count == 0)
                {
                    return 0;
                }
            }

            CheckCancellation();
            Console.WriteLine("Starting SolidWorks...");
            Type swType = Type.GetTypeFromProgID("SldWorks.Application");
            if (swType == null)
            {
                throw new InvalidOperationException("Could not find SldWorks.Application ProgID.");
            }

            swApp = (ISldWorks)Activator.CreateInstance(swType);
            swApp.Visible = visible;
            Console.WriteLine("SolidWorks revision: " + swApp.RevisionNumber());

            RestoreRecentLockFromMarker(swApp, recentLockRestorePath);
            RestoreDocumentVisibilityFromMarker(swApp, documentVisibilityRestorePath);
            CheckCancellation();

            try
            {
                previousCommandInProgress = swApp.CommandInProgress;
                swApp.CommandInProgress = true;
                restoreCommandInProgress = true;
                Console.WriteLine("Set SolidWorks command-in-progress mode during export.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Warning: Could not set command-in-progress mode: " + ex.Message);
            }

            Console.WriteLine("Leaving SolidWorks document visibility unchanged for reliable PDF export.");

            try
            {
                previousRecentLock = swApp.GetUserPreferenceToggle((int)swUserPreferenceToggle_e.swLockRecentDocumentsList);
                File.WriteAllText(recentLockRestorePath, previousRecentLock ? "true" : "false");
                swApp.SetUserPreferenceToggle((int)swUserPreferenceToggle_e.swLockRecentDocumentsList, true);
                restoreRecentLock = true;
                Console.WriteLine("Locked SolidWorks recent documents list during export.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Warning: Could not lock recent documents list: " + ex.Message);
            }

            CheckCancellation();
            if (createPackAndGo)
            {
                CreatePackAndGo(swApp, topAssemblyPath, packFolder, flattenPackAndGo, includeToolbox);
                CheckCancellation();
            }

            if (drawings == null)
            {
                drawings = PrepareDrawings(packFolder, outputFolder, maxDrawings, overwrite, out total);
            }
            skipped = total - drawings.Count;
            string exportedLogPath = Path.Combine(outputFolder, "pack_and_go_exported_pdfs.csv");
            string failedLogPath = Path.Combine(outputFolder, "pack_and_go_failed_exports.csv");
            int current = skipped;
            foreach (string drawingPath in drawings)
            {
                CheckCancellation();
                current++;
                string pdfPath = Path.Combine(outputFolder, Path.GetFileNameWithoutExtension(drawingPath) + ".pdf");
                Console.WriteLine("Exporting " + drawingPath);

                if (overwrite && skipUpToDate && File.Exists(pdfPath) && File.GetLastWriteTimeUtc(pdfPath) >= File.GetLastWriteTimeUtc(drawingPath))
                {
                    Console.WriteLine("Skipped up-to-date PDF: " + pdfPath);
                    skipped++;
                    AppendCsvRow(exportedLogPath, drawingPath, pdfPath, "Up to date", "PDF is newer than drawing");
                    WriteProgress(current, total, "Up to date", drawingPath);
                    continue;
                }

                if (!overwrite && File.Exists(pdfPath))
                {
                    Console.WriteLine("Skipped existing PDF: " + pdfPath);
                    skipped++;
                    AppendCsvRow(exportedLogPath, drawingPath, pdfPath, "Skipped", "PDF already exists");
                    WriteProgress(current, total, "Skipped", drawingPath);
                    continue;
                }

                string message;
                CheckCancellation();
                if (ExportDrawing(swApp, drawingPath, pdfPath, overwrite, out message))
                {
                    Console.WriteLine("Exported " + pdfPath);
                    exported++;
                    AppendCsvRow(exportedLogPath, drawingPath, pdfPath, "Exported", message);
                    WriteProgress(current, total, "Exported", drawingPath);
                }
                else
                {
                    Console.Error.WriteLine("Failed: " + drawingPath + " - " + message);
                    failed++;
                    AppendCsvRow(failedLogPath, drawingPath, pdfPath, "Failed", message);
                    WriteProgress(current, total, "Failed", drawingPath);
                }
            }
            CheckCancellation();
        }
        catch (OperationCanceledException)
        {
            Console.WriteLine("Cancellation requested. Cleaning up SolidWorks.");
            return 130;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Fatal error: " + ex);
            return 1;
        }
        finally
        {
            if (swApp != null && restoreRecentLock)
            {
                try
                {
                    swApp.SetUserPreferenceToggle((int)swUserPreferenceToggle_e.swLockRecentDocumentsList, previousRecentLock);
                    DeleteRestoreMarker(recentLockRestorePath);
                    Console.WriteLine("Restored SolidWorks recent documents list setting.");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Warning: Could not restore recent documents list setting: " + ex.Message);
                }
            }

            if (swApp != null && restoreCommandInProgress)
            {
                try
                {
                    swApp.CommandInProgress = previousCommandInProgress;
                    Console.WriteLine("Restored SolidWorks command-in-progress mode.");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Warning: Could not restore command-in-progress mode: " + ex.Message);
                }
            }

            if (swApp != null)
            {
                RestoreDocumentVisibility(swApp, (int)swDocumentTypes_e.swDocDRAWING, previousDrawingVisibility, restoreDrawingVisibility, "drawing");
                RestoreDocumentVisibility(swApp, (int)swDocumentTypes_e.swDocPART, previousPartVisibility, restorePartVisibility, "part");
                RestoreDocumentVisibility(swApp, (int)swDocumentTypes_e.swDocASSEMBLY, previousAssemblyVisibility, restoreAssemblyVisibility, "assembly");
                DeleteRestoreMarker(documentVisibilityRestorePath);
            }
        }

        Console.WriteLine("Done. Exported=" + exported + " Skipped=" + skipped + " Failed=" + failed);
        return failed == 0 ? 0 : 1;
    }

    private static void RestoreRecentLockFromMarker(ISldWorks swApp, string markerPath)
    {
        if (!File.Exists(markerPath))
        {
            return;
        }

        try
        {
            string text = File.ReadAllText(markerPath).Trim();
            bool previousValue;
            if (bool.TryParse(text, out previousValue))
            {
                swApp.SetUserPreferenceToggle((int)swUserPreferenceToggle_e.swLockRecentDocumentsList, previousValue);
                Console.WriteLine("Restored SolidWorks recent documents list setting from previous interrupted run.");
            }

            DeleteRestoreMarker(markerPath);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Warning: Could not restore previous recent documents setting: " + ex.Message);
        }
    }

    private static void DeleteRestoreMarker(string markerPath)
    {
        try
        {
            if (File.Exists(markerPath))
            {
                File.Delete(markerPath);
            }
        }
        catch
        {
        }
    }

    private static void WriteDocumentVisibilityMarker(ISldWorks swApp, string markerPath, params int[] documentTypes)
    {
        try
        {
            var lines = new List<string>();
            foreach (int documentType in documentTypes)
            {
                bool visible = swApp.GetDocumentVisible(documentType);
                lines.Add(documentType + "=" + (visible ? "true" : "false"));
            }

            File.WriteAllLines(markerPath, lines);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Warning: Could not write document visibility restore marker: " + ex.Message);
        }
    }

    private static void RestoreDocumentVisibilityFromMarker(ISldWorks swApp, string markerPath)
    {
        if (!File.Exists(markerPath))
        {
            return;
        }

        try
        {
            foreach (string line in File.ReadAllLines(markerPath))
            {
                string[] parts = line.Split('=');
                int documentType;
                bool visible;
                if (parts.Length == 2 && int.TryParse(parts[0], out documentType) && bool.TryParse(parts[1], out visible))
                {
                    swApp.DocumentVisible(visible, documentType);
                }
            }

            DeleteRestoreMarker(markerPath);
            Console.WriteLine("Restored SolidWorks document visibility from previous interrupted run.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Warning: Could not restore previous document visibility settings: " + ex.Message);
        }
    }

    private static void TrySetDocumentVisibility(ISldWorks swApp, int documentType, bool visible, out bool previousVisible, out bool shouldRestore, string label)
    {
        previousVisible = true;
        shouldRestore = false;

        try
        {
            previousVisible = swApp.GetDocumentVisible(documentType);
            swApp.DocumentVisible(visible, documentType);
            shouldRestore = true;
            Console.WriteLine("Set SolidWorks " + label + " document visibility to " + visible + " during export.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Warning: Could not set " + label + " document visibility: " + ex.Message);
        }
    }

    private static void RestoreDocumentVisibility(ISldWorks swApp, int documentType, bool previousVisible, bool shouldRestore, string label)
    {
        if (!shouldRestore)
        {
            return;
        }

        try
        {
            swApp.DocumentVisible(previousVisible, documentType);
            Console.WriteLine("Restored SolidWorks " + label + " document visibility.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Warning: Could not restore " + label + " document visibility: " + ex.Message);
        }
    }

    private static bool GetBoolArg(string[] args, int index, bool defaultValue)
    {
        if (args.Length <= index || string.IsNullOrWhiteSpace(args[index]))
        {
            return defaultValue;
        }

        return bool.Parse(args[index]);
    }

    private static int GetIntArg(string[] args, int index, int defaultValue)
    {
        if (args.Length <= index || string.IsNullOrWhiteSpace(args[index]))
        {
            return defaultValue;
        }

        return int.Parse(args[index]);
    }

    private static List<string> PrepareDrawings(string packFolder, string outputFolder, int limit, bool overwrite, out int total)
    {
        Directory.CreateDirectory(outputFolder);
        IEnumerable<string> paths = Directory.EnumerateFiles(packFolder, "*.SLDDRW", SearchOption.AllDirectories)
            .OrderBy(path => path, StringComparer.OrdinalIgnoreCase);
        var drawings = (limit > 0 ? paths.Take(limit) : paths).ToList();
        total = drawings.Count;
        CheckCancellation();
        Console.WriteLine("Found " + total + " drawing(s).");
        WritePartsWithoutDrawingsReport(packFolder, outputFolder, drawings);
        CheckCancellation();
        WriteAssembliesWithoutDrawingsReport(packFolder, outputFolder, drawings);
        CheckCancellation();

        string exportedLog = Path.Combine(outputFolder, "pack_and_go_exported_pdfs.csv");
        WriteCsvHeader(exportedLog);
        WriteCsvHeader(Path.Combine(outputFolder, "pack_and_go_failed_exports.csv"));
        if (overwrite || total == 0)
        {
            return drawings;
        }

        // Index the network folder once and batch the skipped rows into one CSV write.
        var existing = new HashSet<string>(
            Directory.EnumerateFiles(outputFolder, "*.pdf").Select(Path.GetFileName),
            StringComparer.OrdinalIgnoreCase);
        var skippedRows = new List<string>();
        var pending = new List<string>();
        foreach (string drawing in drawings)
        {
            CheckCancellation();
            string name = Path.GetFileNameWithoutExtension(drawing) + ".pdf";
            if (existing.Contains(name))
            {
                skippedRows.Add(CsvRow(drawing, Path.Combine(outputFolder, name), "Skipped", "PDF already exists"));
            }
            else
            {
                pending.Add(drawing);
            }
        }
        if (skippedRows.Count > 0)
        {
            File.AppendAllLines(exportedLog, skippedRows);
            WriteProgress(skippedRows.Count, total, "Skipped", skippedRows.Count + " existing PDFs");
        }
        return pending;
    }

    private static void WriteProgress(int current, int total, string status, string drawingPath)
    {
        int remaining = Math.Max(0, total - current);
        Console.WriteLine("PROGRESS|" + current + "|" + total + "|" + remaining + "|" + status + "|" + Path.GetFileName(drawingPath));
    }

    private static void WriteCsvHeader(string path)
    {
        File.WriteAllText(path, "DrawingPath,PdfPath,Status,Message" + System.Environment.NewLine);
    }

    private static void AppendCsvRow(string path, string drawingPath, string pdfPath, string status, string message)
    {
        File.AppendAllText(path, CsvRow(drawingPath, pdfPath, status, message) + System.Environment.NewLine);
    }

    private static string CsvRow(string drawingPath, string pdfPath, string status, string message)
    {
        return Csv(drawingPath) + "," + Csv(pdfPath) + "," + Csv(status) + "," + Csv(message);
    }

    private static string Csv(string value)
    {
        if (value == null)
        {
            value = "";
        }

        return "\"" + value.Replace("\"", "\"\"") + "\"";
    }

    private static void WritePartsWithoutDrawingsReport(string packFolder, string outputFolder, IEnumerable<string> drawings)
    {
        var drawingNames = new HashSet<string>(
            drawings.Select(path => Path.GetFileNameWithoutExtension(path)),
            StringComparer.OrdinalIgnoreCase);

        var missingParts = Directory
            .EnumerateFiles(packFolder, "*.SLDPRT", SearchOption.AllDirectories)
            .Where(path => !drawingNames.Contains(Path.GetFileNameWithoutExtension(path)))
            .Select(path => GetRelativePath(packFolder, path))
            .OrderBy(path => Path.GetFileName(path), StringComparer.OrdinalIgnoreCase)
            .ThenBy(path => path, StringComparer.OrdinalIgnoreCase)
            .ToList();

        string reportPath = Path.Combine(outputFolder, "parts_without_drawings.txt");
        var lines = new List<string>
        {
            "Parts without drawings",
            "Pack and Go folder: " + packFolder,
            "Count: " + missingParts.Count,
            ""
        };
        lines.AddRange(missingParts);

        Directory.CreateDirectory(outputFolder);
        File.WriteAllLines(reportPath, lines);
        Console.WriteLine("Parts without drawings: " + missingParts.Count);
        Console.WriteLine("Parts without drawings list: " + reportPath);
    }

    private static void WriteAssembliesWithoutDrawingsReport(string packFolder, string outputFolder, IEnumerable<string> drawings)
    {
        var drawingNames = new HashSet<string>(
            drawings.Select(path => Path.GetFileNameWithoutExtension(path)),
            StringComparer.OrdinalIgnoreCase);

        var missingAssemblies = Directory
            .EnumerateFiles(packFolder, "*.SLDASM", SearchOption.AllDirectories)
            .Where(path => !drawingNames.Contains(Path.GetFileNameWithoutExtension(path)))
            .Select(path => GetRelativePath(packFolder, path))
            .OrderBy(path => Path.GetFileName(path), StringComparer.OrdinalIgnoreCase)
            .ThenBy(path => path, StringComparer.OrdinalIgnoreCase)
            .ToList();

        string reportPath = Path.Combine(outputFolder, "assemblies_without_drawings.txt");
        var lines = new List<string>
        {
            "Assemblies without drawings",
            "Pack and Go folder: " + packFolder,
            "Count: " + missingAssemblies.Count,
            ""
        };
        lines.AddRange(missingAssemblies);

        Directory.CreateDirectory(outputFolder);
        File.WriteAllLines(reportPath, lines);
        Console.WriteLine("Assemblies without drawings: " + missingAssemblies.Count);
        Console.WriteLine("Assemblies without drawings list: " + reportPath);
    }

    private static string GetRelativePath(string basePath, string fullPath)
    {
        Uri baseUri = new Uri(AppendDirectorySeparatorChar(Path.GetFullPath(basePath)));
        Uri fullUri = new Uri(Path.GetFullPath(fullPath));
        string relative = Uri.UnescapeDataString(baseUri.MakeRelativeUri(fullUri).ToString());
        return relative.Replace('/', Path.DirectorySeparatorChar);
    }

    private static string AppendDirectorySeparatorChar(string path)
    {
        if (!path.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal))
        {
            return path + Path.DirectorySeparatorChar;
        }

        return path;
    }

    private static void CreatePackAndGo(ISldWorks swApp, string topAssemblyPath, string packFolder, bool flattenPackAndGo, bool includeToolbox)
    {
        if (string.IsNullOrWhiteSpace(topAssemblyPath))
        {
            throw new ArgumentException("Top assembly path is required when Create Pack and Go first is enabled.");
        }

        if (!File.Exists(topAssemblyPath))
        {
            throw new FileNotFoundException("Top assembly file does not exist.", topAssemblyPath);
        }

        string extension = Path.GetExtension(topAssemblyPath);
        int documentType;
        if (extension.Equals(".SLDASM", StringComparison.OrdinalIgnoreCase))
        {
            documentType = (int)swDocumentTypes_e.swDocASSEMBLY;
        }
        else if (extension.Equals(".SLDPRT", StringComparison.OrdinalIgnoreCase))
        {
            documentType = (int)swDocumentTypes_e.swDocPART;
        }
        else
        {
            throw new ArgumentException("Pack and Go source must be a .SLDASM or .SLDPRT file: " + topAssemblyPath);
        }

        Directory.CreateDirectory(packFolder);

        Console.WriteLine("Creating Pack and Go from: " + topAssemblyPath);
        Console.WriteLine("Pack and Go output folder: " + packFolder);

        ModelDoc2 model = null;
        try
        {
            int openErrors = 0;
            int openWarnings = 0;
            model = swApp.OpenDoc6(
                topAssemblyPath,
                documentType,
                (int)swOpenDocOptions_e.swOpenDocOptions_Silent,
                "",
                ref openErrors,
                ref openWarnings);

            if (model == null)
            {
                throw new InvalidOperationException(
                    "OpenDoc6 failed while opening Pack and Go source. " +
                    FormatOpenResult(openErrors, openWarnings) +
                    " " + GetOpenFailureHelp(openErrors));
            }

            CheckCancellation();
            PackAndGo packAndGo = model.Extension.GetPackAndGo();
            packAndGo.IncludeDrawings = true;
            packAndGo.IncludeSimulationResults = false;
            packAndGo.IncludeSuppressed = false;
            packAndGo.IncludeToolboxComponents = includeToolbox;
            packAndGo.FlattenToSingleFolder = flattenPackAndGo;

            bool saveNameSet = packAndGo.SetSaveToName(true, packFolder);
            if (!saveNameSet)
            {
                throw new InvalidOperationException("SolidWorks rejected the Pack and Go output folder: " + packFolder);
            }

            CheckCancellation();
            object result = model.Extension.SavePackAndGo(packAndGo);
            int statusCount = 0;
            Array statuses = result as Array;
            if (statuses != null)
            {
                statusCount = statuses.Length;
            }

            Console.WriteLine("Pack and Go complete. Saved item count: " + statusCount);
        }
        finally
        {
            CloseSolidWorksDocument(swApp, model, topAssemblyPath);
        }
    }

    private static bool ExportDrawing(ISldWorks swApp, string drawingPath, string pdfPath, bool overwrite, out string message)
    {
        if (ExportDrawingAttempt(swApp, drawingPath, pdfPath, overwrite, true, true, out message))
        {
            return true;
        }

        CheckCancellation();
        string firstMessage = message;
        Console.Error.WriteLine("Warning: First PDF export attempt failed for " + drawingPath + " - " + firstMessage);
        Console.Error.WriteLine("Warning: Retrying with standard silent open and basic PDF save.");

        string retryMessage;
        if (ExportDrawingAttempt(swApp, drawingPath, pdfPath, overwrite, false, false, out retryMessage))
        {
            message = "OK after retry. First attempt: " + firstMessage;
            return true;
        }

        message = firstMessage + " | Retry failed: " + retryMessage;
        return false;
    }

    private static bool ExportDrawingAttempt(ISldWorks swApp, string drawingPath, string pdfPath, bool overwrite, bool openReadOnly, bool usePdfData, out string message)
    {
        message = "OK";
        ModelDoc2 model = null;

        try
        {
            int openErrors = 0;
            int openWarnings = 0;
            int openOptions = (int)swOpenDocOptions_e.swOpenDocOptions_Silent;
            if (openReadOnly)
            {
                openOptions |= (int)swOpenDocOptions_e.swOpenDocOptions_ReadOnly;
            }

            model = swApp.OpenDoc6(
                drawingPath,
                (int)swDocumentTypes_e.swDocDRAWING,
                openOptions,
                "",
                ref openErrors,
                ref openWarnings);

            if (model == null)
            {
                message = "OpenDoc6 failed. " + FormatOpenResult(openErrors, openWarnings) + " " + GetOpenFailureHelp(openErrors);
                return false;
            }

            try
            {
                int activateErrors = 0;
                swApp.ActivateDoc3(Path.GetFileName(drawingPath), false, 0, ref activateErrors);
                if (activateErrors != 0)
                {
                    Console.Error.WriteLine("Warning: ActivateDoc3 returned errors=" + activateErrors + " for " + drawingPath);
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Warning: Could not activate drawing before PDF save: " + ex.Message);
            }

            IExportPdfData pdfData = null;
            if (usePdfData)
            {
                object exportDataObject = swApp.GetExportFileData((int)swExportDataFileType_e.swExportPdfData);
                pdfData = exportDataObject as IExportPdfData;
                if (pdfData != null)
                {
                    pdfData.ViewPdfAfterSaving = false;
                }
            }

            Directory.CreateDirectory(Path.GetDirectoryName(pdfPath));
            string tempPdfPath = GetTempPdfPath(pdfPath);

            int saveErrors = 0;
            int saveWarnings = 0;
            bool ok = model.Extension.SaveAs(
                tempPdfPath,
                (int)swSaveAsVersion_e.swSaveAsCurrentVersion,
                (int)swSaveAsOptions_e.swSaveAsOptions_Silent,
                pdfData,
                ref saveErrors,
                ref saveWarnings);

            if (!ok)
            {
                message = "SaveAs failed to temp PDF. Errors=" + saveErrors + " (" + DecodeSaveErrors(saveErrors) + ") Warnings=" + saveWarnings + " (" + DecodeSaveWarnings(saveWarnings) + ") TempPath=" + tempPdfPath;
                return false;
            }

            try
            {
                File.Copy(tempPdfPath, pdfPath, overwrite);
                File.Delete(tempPdfPath);
            }
            catch (Exception ex)
            {
                message = "Saved temp PDF but could not copy to output. TempPath=" + tempPdfPath + " PdfPath=" + pdfPath + " Error=" + ex.Message;
                return false;
            }

            return true;
        }
        catch (Exception ex)
        {
            message = ex.Message;
            return false;
        }
        finally
        {
            CloseSolidWorksDocument(swApp, model, drawingPath);
        }
    }

    private static string GetTempPdfPath(string finalPdfPath)
    {
        string tempRoot = Path.Combine(Path.GetTempPath(), "SolidWorksPdmPdfExporter");
        Directory.CreateDirectory(tempRoot);

        string safeName = Path.GetFileName(finalPdfPath);
        string tempName = Guid.NewGuid().ToString("N") + "_" + safeName;
        return Path.Combine(tempRoot, tempName);
    }

    private static void CloseSolidWorksDocument(ISldWorks swApp, ModelDoc2 model, string documentPath)
    {
        if (swApp == null)
        {
            return;
        }

        var closeNames = new List<string>();
        if (model != null)
        {
            try
            {
                string title = model.GetTitle();
                if (!string.IsNullOrWhiteSpace(title))
                {
                    closeNames.Add(title);
                }
            }
            catch
            {
            }
        }

        closeNames.Add(Path.GetFileName(documentPath));
        closeNames.Add(Path.GetFileNameWithoutExtension(documentPath));

        foreach (string closeName in closeNames.Where(name => !string.IsNullOrWhiteSpace(name)).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            try
            {
                swApp.CloseDoc(closeName);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Warning: Could not close SolidWorks document '" + closeName + "': " + ex.Message);
            }
        }

        try
        {
            ModelDoc2 stillOpen = swApp.IGetOpenDocumentByName2(documentPath);
            if (stillOpen != null)
            {
                Console.Error.WriteLine("Warning: SolidWorks document may still be open after close attempt: " + documentPath);
            }
        }
        catch
        {
        }
    }

    private static string DecodeSaveErrors(int errors)
    {
        if (errors == 0)
        {
            return "None";
        }

        var names = new List<string>();
        foreach (swFileSaveError_e value in Enum.GetValues(typeof(swFileSaveError_e)))
        {
            int flag = (int)value;
            if (flag != 0 && (errors & flag) == flag)
            {
                names.Add(value.ToString());
            }
        }

        if (names.Count == 0)
        {
            return "Unknown";
        }

        return string.Join(", ", names.ToArray());
    }

    private static string DecodeSaveWarnings(int warnings)
    {
        if (warnings == 0)
        {
            return "None";
        }

        var names = new List<string>();
        foreach (swFileSaveWarning_e value in Enum.GetValues(typeof(swFileSaveWarning_e)))
        {
            int flag = (int)value;
            if (flag != 0 && (warnings & flag) == flag)
            {
                names.Add(value.ToString());
            }
        }

        if (names.Count == 0)
        {
            return "Unknown";
        }

        return string.Join(", ", names.ToArray());
    }

    private static string FormatOpenResult(int errors, int warnings)
    {
        return "Errors=" + errors + " (" + DecodeLoadErrors(errors) + ") Warnings=" + warnings + " (" + DecodeLoadWarnings(warnings) + ")";
    }

    private static string DecodeLoadErrors(int errors)
    {
        if (errors == 0)
        {
            return "None";
        }

        var names = new List<string>();
        foreach (swFileLoadError_e value in Enum.GetValues(typeof(swFileLoadError_e)))
        {
            int flag = (int)value;
            if (flag != 0 && (errors & flag) == flag)
            {
                names.Add(value.ToString());
            }
        }

        if (names.Count == 0)
        {
            return "Unknown";
        }

        return string.Join(", ", names.ToArray());
    }

    private static string DecodeLoadWarnings(int warnings)
    {
        if (warnings == 0)
        {
            return "None";
        }

        var names = new List<string>();
        foreach (swFileLoadWarning_e value in Enum.GetValues(typeof(swFileLoadWarning_e)))
        {
            int flag = (int)value;
            if (flag != 0 && (warnings & flag) == flag)
            {
                names.Add(value.ToString());
            }
        }

        if (names.Count == 0)
        {
            return "Unknown";
        }

        return string.Join(", ", names.ToArray());
    }

    private static string GetOpenFailureHelp(int errors)
    {
        if ((errors & (int)swFileLoadError_e.swFileCriticalDataRepairError) != 0)
        {
            return "SolidWorks says this file needs critical data repair. Open it manually in SolidWorks, allow repair prompts to finish, rebuild/save it, then rerun the exporter.";
        }

        if ((errors & (int)swFileLoadError_e.swFileRequiresRepairError) != 0)
        {
            return "SolidWorks says this file requires repair. Open it manually in SolidWorks, repair/rebuild/save it, then rerun the exporter.";
        }

        if ((errors & (int)swFileLoadError_e.swFutureVersion) != 0)
        {
            return "This file was saved in a newer SolidWorks version than the installed exporter machine can open.";
        }

        if ((errors & (int)swFileLoadError_e.swFileNotFoundError) != 0)
        {
            return "Check that the selected file path exists and is accessible from this computer.";
        }

        if ((errors & (int)swFileLoadError_e.swApplicationBusy) != 0)
        {
            return "SolidWorks reported that it is busy. Close dialogs, let SolidWorks finish processing, then rerun.";
        }

        return "";
    }
}
