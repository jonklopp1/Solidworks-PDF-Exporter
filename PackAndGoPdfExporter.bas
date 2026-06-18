Attribute VB_Name = "PackAndGoPdfExporter"
Option Explicit

Private Const swDocDRAWING As Long = 3
Private Const swOpenDocOptions_Silent As Long = 1
Private Const swSaveAsCurrentVersion As Long = 0
Private Const swSaveAsOptions_Silent As Long = 1

Sub main()
    Dim swApp As Object
    Set swApp = Application.SldWorks

    Dim configPath As String
    configPath = ThisMacroFolder() & "\pack-and-go-macro-config.txt"

    Dim packFolder As String
    Dim outputFolder As String
    Dim overwriteText As String

    packFolder = ReadConfigValue(configPath, "PackAndGoFolder")
    outputFolder = ReadConfigValue(configPath, "OutputFolder")
    overwriteText = ReadConfigValue(configPath, "OverwriteExistingPdfs")

    If Len(packFolder) = 0 Or Len(outputFolder) = 0 Then
        MsgBox "Missing PackAndGoFolder or OutputFolder in " & configPath, vbCritical
        Exit Sub
    End If

    EnsureFolder outputFolder

    Dim drawings As Collection
    Set drawings = New Collection
    CollectDrawings packFolder, drawings

    Dim exported As Long
    Dim failed As Long
    Dim i As Long
    Dim drawingPath As String
    Dim pdfPath As String

    For i = 1 To drawings.Count
        drawingPath = CStr(drawings.Item(i))
        pdfPath = outputFolder & "\" & FileBaseName(drawingPath) & ".pdf"

        If LCase$(overwriteText) <> "true" And FileExists(pdfPath) Then
            exported = exported + 1
        ElseIf ExportOneDrawing(swApp, drawingPath, pdfPath) Then
            exported = exported + 1
        Else
            failed = failed + 1
        End If
    Next i

    MsgBox "Pack and Go PDF export complete." & vbCrLf & _
           "Drawings found: " & drawings.Count & vbCrLf & _
           "Exported/skipped: " & exported & vbCrLf & _
           "Failed: " & failed, vbInformation
End Sub

Private Function ExportOneDrawing(swApp As Object, drawingPath As String, pdfPath As String) As Boolean
    On Error GoTo Failed

    Dim errors As Long
    Dim warnings As Long
    Dim model As Object
    Set model = swApp.OpenDoc6(drawingPath, swDocDRAWING, swOpenDocOptions_Silent, "", errors, warnings)

    If model Is Nothing Then
        ExportOneDrawing = False
        Exit Function
    End If

    Dim saveErrors As Long
    Dim saveWarnings As Long
    ExportOneDrawing = model.Extension.SaveAs(pdfPath, swSaveAsCurrentVersion, swSaveAsOptions_Silent, Nothing, saveErrors, saveWarnings)
    swApp.CloseDoc GetFileName(drawingPath)
    Exit Function

Failed:
    ExportOneDrawing = False
End Function

Private Sub CollectDrawings(folderPath As String, drawings As Collection)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    Dim folder As Object
    Set folder = fso.GetFolder(folderPath)

    Dim file As Object
    For Each file In folder.Files
        If LCase$(fso.GetExtensionName(file.Path)) = "slddrw" Then
            drawings.Add file.Path
        End If
    Next file

    Dim subFolder As Object
    For Each subFolder In folder.SubFolders
        CollectDrawings subFolder.Path, drawings
    Next subFolder
End Sub

Private Function ReadConfigValue(configPath As String, key As String) As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FileExists(configPath) Then
        ReadConfigValue = ""
        Exit Function
    End If

    Dim stream As Object
    Set stream = fso.OpenTextFile(configPath, 1, False)

    Do Until stream.AtEndOfStream
        Dim line As String
        line = stream.ReadLine

        If Left$(line, Len(key) + 1) = key & "=" Then
            ReadConfigValue = Mid$(line, Len(key) + 2)
            stream.Close
            Exit Function
        End If
    Loop

    stream.Close
    ReadConfigValue = ""
End Function

Private Sub EnsureFolder(path As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FolderExists(path) Then
        fso.CreateFolder path
    End If
End Sub

Private Function FileExists(path As String) As Boolean
    FileExists = CreateObject("Scripting.FileSystemObject").FileExists(path)
End Function

Private Function GetFileName(path As String) As String
    GetFileName = CreateObject("Scripting.FileSystemObject").GetFileName(path)
End Function

Private Function FileBaseName(path As String) As String
    FileBaseName = CreateObject("Scripting.FileSystemObject").GetBaseName(path)
End Function

Private Function ThisMacroFolder() As String
    ThisMacroFolder = "C:\Users\jklopp\.vscode\Projects\SolidWorksPdmPdfExporter"
End Function
