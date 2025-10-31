WScript.Echo "============================================"
WScript.Echo " Test Document File Converter - DOCX to PDF "
WScript.Echo "============================================"
WScript.Echo ""
WScript.Echo ""
WScript.Echo ""

Set fso = CreateObject("Scripting.FileSystemObject")
Set folder = fso.GetFolder(".")
Set logFile = fso.OpenTextFile("conversion_log.txt", 8, True)
Set skippedFile = fso.OpenTextFile("skipped_log.txt", 8, True)

Set wordApp = CreateObject("Word.Application")
wordApp.Visible = False

docxCount = 0
For Each file In folder.Files
    If LCase(fso.GetExtensionName(file.Name)) = "docx" Then
        docxCount = docxCount + 1
    End If
Next

convertedCount = 0
skippedCount = 0
currentIndex = 0
Dim skippedList()
ReDim skippedList(docxCount)

For Each file In folder.Files
    If LCase(fso.GetExtensionName(file.Name)) = "docx" Then
        currentIndex = currentIndex + 1
        WScript.Echo "Processing " & currentIndex & " of " & docxCount & ": " & file.Name

        pdfPath = fso.GetParentFolderName(file.Path) & "\" & fso.GetBaseName(file.Name) & ".pdf"
        If fso.FileExists(pdfPath) Then
            skippedFile.WriteLine "[" & Now & "] Skipped (already converted): " & file.Name
            skippedList(skippedCount) = file.Name & " (already converted)"
            skippedCount = skippedCount + 1
        Else
            On Error Resume Next
            Set doc = wordApp.Documents.Open(file.Path)
            If Err.Number = 0 Then
                doc.SaveAs pdfPath, 17
                doc.Close False
                logFile.WriteLine "[" & Now & "] Converted: " & file.Name & " -> " & fso.GetBaseName(file.Name) & ".pdf"
                convertedCount = convertedCount + 1
            Else
                skippedFile.WriteLine "[" & Now & "] ERROR converting: " & file.Name & " - " & Err.Description
                skippedList(skippedCount) = file.Name & " (error: " & Err.Description & ")"
                skippedCount = skippedCount + 1
                Err.Clear
            End If
            On Error GoTo 0
        End If
    End If
Next

WScript.Echo ""
WScript.Echo "Conversion complete."
WScript.Echo "Total DOCX files: " & docxCount
WScript.Echo "Converted: " & convertedCount
WScript.Echo "Skipped: " & skippedCount

If skippedCount > 0 Then
    WScript.Echo ""
    WScript.Echo "Skipped files:"
    For i = 0 To skippedCount - 1
        WScript.Echo " - " & skippedList(i)
    Next
End If

logFile.WriteLine "[" & Now & "] Summary: Total DOCX files: " & docxCount & ", Converted: " & convertedCount & ", Skipped: " & skippedCount
skippedFile.WriteLine "[" & Now & "] Summary: Total DOCX files: " & docxCount & ", Converted: " & convertedCount & ", Skipped: " & skippedCount

wordApp.Quit
logFile.Close
skippedFile.Close

WScript.Echo ""
WScript.Echo ""

WScript.Echo "Conversion_log.txt created"
WScript.Echo "Skipped_log.txt created"

WScript.Echo "Delete if required"

WScript.Echo ""
WScript.Echo ""

WScript.Echo "Press any key to exit..."
WScript.StdIn.ReadLine