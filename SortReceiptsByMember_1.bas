Attribute VB_Name = "SortReceiptsByMember"
Option Explicit

'===========================================================================
' Sort Tally receipt PDFs into member-wise folders
'
' - Works in the folder set in RECEIPTS_FOLDER
'   Change RECEIPTS_FOLDER below if the receipts are elsewhere
' - Picks up every PDF in that folder (member sub-folders are skipped)
' - Opens each PDF in Microsoft Word (in the background) to read its text
' - Takes the member name written after "Account :"
' - Creates one sub-folder per member inside the same folder
' - Removes "All receipts-" from the file name and moves the file
'   into that member's folder
' - Shows a preview list in a new sheet and asks before moving anything
' - Receipts where no name is found go to a folder called "Unmatched"
'
' Needs: Microsoft Word 2013 or later installed (used only to read PDF text)
'===========================================================================

'Folder that holds the receipt PDFs. Member folders are created inside it.
Private Const RECEIPTS_FOLDER As String = "C:\Receipts\"
Private Const FILE_PREFIX As String = "All receipts-"
Private Const UNMATCHED_FOLDER As String = "Unmatched"

Public Sub SortReceiptsByMember()

    Dim folderPath As String
    Dim fd As Object
    Dim fileList As Collection
    Dim f As String
    Dim wd As Object, doc As Object
    Dim i As Long, total As Long
    Dim ws As Worksheet
    Dim memberName As String, newName As String
    Dim results() As Variant

    '--- 1. Folder where the receipts are (member folders are made here) ---
    folderPath = RECEIPTS_FOLDER
    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    If Len(Dir$(folderPath, vbDirectory)) = 0 Then
        'Folder not found - let the user pick it instead
        Set fd = Application.FileDialog(4) 'msoFileDialogFolderPicker
        fd.Title = "Select the folder that contains the receipt PDFs"
        If fd.Show <> -1 Then Exit Sub
        folderPath = fd.SelectedItems(1)
        If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    End If

    '--- 2. Collect all PDFs in the receipts folder -----------------------
    Set fileList = New Collection
    f = Dir$(folderPath & "*.pdf")
    Do While Len(f) > 0
        fileList.Add f
        f = Dir$()
    Loop
    total = fileList.Count
    If total = 0 Then
        MsgBox "No PDF files found in:" & vbCrLf & folderPath, vbExclamation
        Exit Sub
    End If

    '--- 3. Read each PDF with Word and find the member name ---------------
    ReDim results(1 To total, 1 To 4) 'original, member, new name, status

    If MsgBox("Found " & total & " PDF file(s) in:" & vbCrLf & folderPath & vbCrLf & vbCrLf & _
              "Reading them now. Progress is shown in Excel's status bar (bottom left)." & vbCrLf & _
              "Continue?", vbOKCancel + vbInformation, "Sort receipts") <> vbOK Then Exit Sub

    'Stop Word from showing the hidden "Word will now convert your PDF" message
    TurnOffPdfConvertWarning "16.0"

    On Error GoTo WordFailed
    Set wd = CreateObject("Word.Application")
    On Error GoTo 0
    TurnOffPdfConvertWarning wd.Version
    wd.Visible = False
    wd.DisplayAlerts = 0 'wdAlertsNone

    For i = 1 To total
        f = fileList(i)
        Application.StatusBar = "Reading " & i & " of " & total & ": " & f
        DoEvents

        memberName = ""
        On Error Resume Next
        Set doc = Nothing
        Set doc = wd.Documents.Open(Filename:=folderPath & f, _
                                    ConfirmConversions:=False, _
                                    ReadOnly:=True, _
                                    AddToRecentFiles:=False, _
                                    Visible:=False)
        If Not doc Is Nothing Then
            memberName = ExtractMemberName(doc.Content.Text)
            doc.Close SaveChanges:=False
        End If
        On Error GoTo 0

        memberName = CleanForFileSystem(memberName)
        If Len(memberName) = 0 Then memberName = UNMATCHED_FOLDER

        newName = RemovePrefix(f)
        If LCase$(newName) = ".pdf" Or Len(newName) = 0 Then newName = f

        results(i, 1) = f
        results(i, 2) = memberName
        results(i, 3) = newName
        results(i, 4) = "Pending"
    Next i

    wd.Quit SaveChanges:=False
    Set wd = Nothing
    Application.StatusBar = False

    '--- 4. Show the preview ---------------------------------------------
    Set ws = ThisWorkbook.Worksheets.Add
    On Error Resume Next
    ws.Name = "Receipt sorting " & Format(Now, "hhmmss")
    On Error GoTo 0
    ws.Range("A1:D1").Value = Array("Original file", "Member (folder)", "New file name", "Status")
    ws.Range("A1:D1").Font.Bold = True
    ws.Range("A2").Resize(total, 4).Value = results
    ws.Columns("A:D").AutoFit

    If MsgBox("Found " & total & " PDF file(s)." & vbCrLf & vbCrLf & _
              "Check the member names in the sheet '" & ws.Name & "'." & vbCrLf & _
              "Move the files into member folders now?", _
              vbYesNo + vbQuestion, "Sort receipts") <> vbYes Then
        MsgBox "Nothing was moved. You can review the list and run the macro again.", vbInformation
        Exit Sub
    End If

    '--- 5. Create folders and move files ---------------------------------
    Dim targetFolder As String, targetPath As String
    For i = 1 To total
        targetFolder = folderPath & results(i, 2) & "\"
        If Len(Dir$(targetFolder, vbDirectory)) = 0 Then MkDir targetFolder

        targetPath = UniquePath(targetFolder, CStr(results(i, 3)))

        On Error Resume Next
        Name folderPath & results(i, 1) As targetPath
        If Err.Number = 0 Then
            ws.Cells(i + 1, 3).Value = Mid$(targetPath, Len(targetFolder) + 1)
            ws.Cells(i + 1, 4).Value = "Moved"
        Else
            ws.Cells(i + 1, 4).Value = "Error: " & Err.Description
        End If
        Err.Clear
        On Error GoTo 0
    Next i

    ws.Columns("A:D").AutoFit
    MsgBox "Done. See the sheet '" & ws.Name & "' for the result of each file.", vbInformation
    Exit Sub

WordFailed:
    Application.StatusBar = False
    MsgBox "Could not start Microsoft Word, which is needed to read the PDFs.", vbCritical
End Sub

'Finds the text after "Account :" (same line, or the next non-empty line)
Private Function ExtractMemberName(ByVal txt As String) As String
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Global = False
    're.Pattern: "Account", optional spaces, ":", any spaces/line breaks,
    'then capture up to the end of that line / table cell / tab
    re.Pattern = "Account\s*:\s*([^\r\n\t\x07\x0B\x0C]+)"
    If re.Test(txt) Then
        Set m = re.Execute(txt)(0)
        ExtractMemberName = Trim$(m.SubMatches(0))
    Else
        ExtractMemberName = ""
    End If
End Function

'Word setting that skips the "Word will now convert your PDF..." prompt
Private Sub TurnOffPdfConvertWarning(ByVal ver As String)
    On Error Resume Next
    CreateObject("WScript.Shell").RegWrite _
        "HKCU\Software\Microsoft\Office\" & ver & "\Word\Options\DisableConvertPdfWarning", _
        1, "REG_DWORD"
End Sub

'Removes "All receipts-" (also "All receipts - ", "All receipts_" etc.) from the start
Private Function RemovePrefix(ByVal fileName As String) As String
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Pattern = "^\s*All\s*receipts\s*[-_]?\s*"
    RemovePrefix = re.Replace(fileName, "")
End Function

'Removes characters Windows does not allow in folder names
Private Function CleanForFileSystem(ByVal s As String) As String
    Dim bad As Variant, ch As Variant
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|", Chr(160))
    For Each ch In bad
        s = Replace(s, ch, " ")
    Next ch
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    s = Trim$(s)
    Do While Len(s) > 0 And (Right$(s, 1) = "." Or Right$(s, 1) = " ")
        s = Left$(s, Len(s) - 1)
    Loop
    If Len(s) > 100 Then s = Trim$(Left$(s, 100))
    CleanForFileSystem = s
End Function

'Adds (2), (3)... if a file with the same name already exists
Private Function UniquePath(ByVal folder As String, ByVal fileName As String) As String
    Dim baseName As String, ext As String, n As Long, p As String
    n = InStrRev(fileName, ".")
    If n > 0 Then
        baseName = Left$(fileName, n - 1)
        ext = Mid$(fileName, n)
    Else
        baseName = fileName
    End If
    p = folder & fileName
    n = 2
    Do While Len(Dir$(p)) > 0
        p = folder & baseName & " (" & n & ")" & ext
        n = n + 1
    Loop
    UniquePath = p
End Function
