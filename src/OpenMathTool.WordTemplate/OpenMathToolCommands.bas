Attribute VB_Name = "OpenMathToolCommands"
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByRef lpMultiByteStr As Any, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
Private Declare PtrSafe Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByRef lpMultiByteStr As Any, ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare PtrSafe Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As LongPtr
Private Declare PtrSafe Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As LongPtr, ByVal dwMilliseconds As Long) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare PtrSafe Sub SleepMs Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function RegOpenKeyExA Lib "advapi32.dll" (ByVal hKey As LongPtr, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As LongPtr) As Long
Private Declare PtrSafe Function RegQueryValueExA Lib "advapi32.dll" (ByVal hKey As LongPtr, ByVal lpValueName As String, ByVal lpReserved As LongPtr, ByRef lpType As Long, ByVal lpData As String, ByRef lpcbData As Long) As Long
Private Declare PtrSafe Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As LongPtr) As Long
#Else
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByRef lpMultiByteStr As Any, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, ByRef lpMultiByteStr As Any, ByVal cbMultiByte As Long, ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long
Private Declare Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Sub SleepMs Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
Private Declare Function RegOpenKeyExA Lib "advapi32.dll" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As Long) As Long
Private Declare Function RegQueryValueExA Lib "advapi32.dll" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, ByRef lpType As Long, ByVal lpData As String, ByRef lpcbData As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As Long
#End If

Private Const CP_UTF8 As Long = 65001
Private Const SYNCHRONIZE As Long = &H100000
Private Const WAIT_OBJECT_0 As Long = 0
Private Const HKEY_CLASSES_ROOT As Long = &H80000000
Private Const HKEY_CURRENT_USER As Long = &H80000001
Private Const KEY_READ As Long = &H20019

Private mChapterPrefix As String
Private mAppEvents As AppEvents

Public Sub AutoExec()
    On Error Resume Next
    If mAppEvents Is Nothing Then
        Set mAppEvents = New AppEvents
        Set mAppEvents.App = Application
    End If
    On Error GoTo 0
End Sub

Public Function IsMathTypeOleProgId(ByVal progId As String) As Boolean
    Dim p As String
    p = LCase$(Trim$(progId))
    IsMathTypeOleProgId = (p = "equation.dsmt4" Or p = "equation.3" Or p = "equation.2" Or p = "equation")
End Function

Public Function IsMathTypeInstalled() As Boolean
    IsMathTypeInstalled = CheckLocalServerRegistry("CLSID\{0002CE03-0000-0000-C000-000000000046}\LocalServer32") _
                       Or CheckLocalServerRegistry("WOW6432Node\CLSID\{0002CE03-0000-0000-C000-000000000046}\LocalServer32")
End Function

Public Function IsPreferOpenMathToolOnDoubleClick() As Boolean
    Dim valStr As String
    valStr = GetSetting("OpenMathTool", "Settings", "PreferOpenMathToolOnDoubleClick", "0")
    IsPreferOpenMathToolOnDoubleClick = (Val(valStr) <> 0)
End Function

Public Sub GetPreferOpenMathTool(control As IRibbonControl, ByRef returnedVal As Variant)
    AutoExec
    returnedVal = IsPreferOpenMathToolOnDoubleClick()
End Sub

Public Sub OnTogglePreferOpenMathTool(control As IRibbonControl, pressed As Boolean)
    AutoExec
    SaveSetting "OpenMathTool", "Settings", "PreferOpenMathToolOnDoubleClick", IIf(pressed, "1", "0")
End Sub

Private Function ReadRegistryString(ByVal rootKey As Long, ByVal subKey As String, ByVal valueName As String) As String
    On Error GoTo Done
#If VBA7 Then
    Dim hKey As LongPtr
#Else
    Dim hKey As Long
#End If
    If RegOpenKeyExA(rootKey, subKey, 0, KEY_READ, hKey) <> 0 Then GoTo Done

    Dim bufLen As Long
    bufLen = 1024
    Dim buf As String
    buf = String$(bufLen, vbNullChar)
    Dim regType As Long

    If RegQueryValueExA(hKey, valueName, 0, regType, buf, bufLen) = 0 And bufLen > 0 Then
        Dim nulPos As Long
        nulPos = InStr(1, buf, vbNullChar)
        If nulPos > 1 Then
            ReadRegistryString = Left$(buf, nulPos - 1)
        ElseIf bufLen <= Len(buf) Then
            ReadRegistryString = Left$(buf, bufLen)
        End If
    End If
    RegCloseKey hKey
Done:
End Function

Private Function FileExistsFast(ByVal path As String) As Boolean
    On Error GoTo NotFound
    If Len(Trim$(path)) = 0 Then Exit Function
    FileExistsFast = (Len(Dir$(path, vbNormal Or vbReadOnly Or vbHidden Or vbSystem)) > 0)
    Exit Function
NotFound:
    FileExistsFast = False
End Function

Private Function CheckLocalServerRegistry(ByVal subKey As String) As Boolean
    Dim rawVal As String
    rawVal = Trim$(ReadRegistryString(HKEY_CLASSES_ROOT, subKey, vbNullString))
    If Len(rawVal) = 0 Then Exit Function

    Dim exePath As String
    If Left$(rawVal, 1) = """" Then
        Dim closeQuote As Long
        closeQuote = InStr(2, rawVal, """")
        If closeQuote > 2 Then
            exePath = Mid$(rawVal, 2, closeQuote - 2)
        Else
            exePath = Replace(rawVal, """", "")
        End If
    Else
        Dim exePos As Long
        exePos = InStr(1, rawVal, ".exe", vbTextCompare)
        If exePos > 0 Then
            exePath = Left$(rawVal, exePos + 3)
        Else
            exePath = rawVal
        End If
    End If

    exePath = Trim$(exePath)
    CheckLocalServerRegistry = FileExistsFast(exePath)
End Function

Public Function GetOpenMathToolExe() As String
    Dim p As String
    p = Environ$("LOCALAPPDATA") & "\Programs\OpenMathTool\App\OpenMathTool.App.exe"
    If FileExistsFast(p) Then
        GetOpenMathToolExe = p
        Exit Function
    End If

    Dim instDir As String
    instDir = Trim$(ReadRegistryString(HKEY_CURRENT_USER, "Software\Microsoft\Windows\CurrentVersion\Uninstall\OpenMathTool", "InstallLocation"))
    If Len(instDir) > 0 Then
        If Right$(instDir, 1) = "\" Then instDir = Left$(instDir, Len(instDir) - 1)
        p = instDir & "\App\OpenMathTool.App.exe"
        If FileExistsFast(p) Then
            GetOpenMathToolExe = p
            Exit Function
        End If
    End If

    GetOpenMathToolExe = ""
End Function

Private Function EnsureExeFound() As String
    Dim exe As String
    exe = GetOpenMathToolExe()
    If Len(exe) = 0 Then
        MsgBox "OpenMathTool.App.exe was not found. Please run OpenMathTool-Setup.exe to install.", vbExclamation, "Open Math Tool"
    End If
    EnsureExeFound = exe
End Function

Private Function GetTempFile(ByVal ext As String) As String
    Dim tmpDir As String
    tmpDir = Environ$("TEMP")
    If Len(tmpDir) = 0 Then tmpDir = Environ$("TMP")
    If Right$(tmpDir, 1) = "\" Then tmpDir = Left$(tmpDir, Len(tmpDir) - 1)
    GetTempFile = tmpDir & "\omt_" & Replace(Format$(Now, "yyyymmdd_hhnnss"), ":", "") & "_" & Int(Rnd() * 100000) & ext
End Function

Private Sub DeleteIfExists(ByVal path As String)
    On Error Resume Next
    If FileExistsFast(path) Then Kill path
    On Error GoTo 0
End Sub

Public Sub WriteUtf8Text(ByVal path As String, ByVal content As String)
    DeleteIfExists path

    Dim fNum As Integer
    Dim attempt As Long
    Dim opened As Boolean
    opened = False

    For attempt = 1 To 20
        fNum = FreeFile
        On Error Resume Next
        Open path For Binary Access Write As #fNum
        If Err.Number = 0 Then
            opened = True
            On Error GoTo 0
            Exit For
        End If
        Dim errNum As Long
        errNum = Err.Number
        Err.Clear
        On Error GoTo 0
        If errNum <> 70 And errNum <> 75 And errNum <> 53 Then Exit Sub
        SleepMs 30
        DoEvents
    Next attempt

    If Not opened Then Exit Sub

    If Len(content) > 0 Then
        Dim byteCount As Long
        byteCount = WideCharToMultiByte(CP_UTF8, 0, StrPtr(content), Len(content), ByVal 0&, 0, 0, 0)
        If byteCount > 0 Then
            Dim buf() As Byte
            ReDim buf(0 To byteCount - 1)
            WideCharToMultiByte CP_UTF8, 0, StrPtr(content), Len(content), buf(0), byteCount, 0, 0
            Put #fNum, , buf
        End If
    End If

    Close #fNum
End Sub

Public Function ReadUtf8Text(ByVal path As String) As String
    Dim fNum As Integer
    Dim attempt As Long
    Dim opened As Boolean
    opened = False

    For attempt = 1 To 20
        If FileExistsFast(path) Then
            fNum = FreeFile
            On Error Resume Next
            Open path For Binary Access Read As #fNum
            If Err.Number = 0 Then
                opened = True
                On Error GoTo 0
                Exit For
            End If
            Dim errNum As Long
            errNum = Err.Number
            Err.Clear
            On Error GoTo 0
            If errNum <> 70 And errNum <> 75 And errNum <> 53 Then Exit Function
        End If
        SleepMs 30
        DoEvents
    Next attempt

    If Not opened Then Exit Function

    Dim fileLenBytes As Long
    fileLenBytes = LOF(fNum)
    If fileLenBytes <= 0 Then
        Close #fNum
        Exit Function
    End If

    Dim buf() As Byte
    ReDim buf(0 To fileLenBytes - 1)
    Get #fNum, , buf
    Close #fNum

    Dim startIdx As Long
    startIdx = 0
    If fileLenBytes >= 3 Then
        If buf(0) = &HEF And buf(1) = &HBB And buf(2) = &HBF Then
            startIdx = 3
        End If
    End If

    Dim payloadLen As Long
    payloadLen = fileLenBytes - startIdx
    If payloadLen <= 0 Then Exit Function

    Dim charCount As Long
    charCount = MultiByteToWideChar(CP_UTF8, 0, buf(startIdx), payloadLen, 0, 0)
    If charCount > 0 Then
        Dim res As String
        res = String$(charCount, vbNullChar)
        MultiByteToWideChar CP_UTF8, 0, buf(startIdx), payloadLen, StrPtr(res), charCount
        ReadUtf8Text = res
    End If
End Function

Private Sub RunAppAndPoll(ByVal cmd As String, ByVal outFile As String, Optional ByVal windowStyle As VbAppWinStyle = vbMinimizedNoFocus, Optional ByVal timeoutSeconds As Double = 15#)
    DeleteIfExists outFile

    Dim pid As Double
    pid = Shell(cmd, windowStyle)

#If VBA7 Then
    Dim hProc As LongPtr
#Else
    Dim hProc As Long
#End If
    hProc = 0
    If pid > 0 Then
        hProc = OpenProcess(SYNCHRONIZE, 0, CLng(pid))
    End If

    Dim tStart As Double
    tStart = Timer

    If hProc <> 0 Then
        Do While WaitForSingleObject(hProc, 30) <> WAIT_OBJECT_0
            DoEvents
            Dim elapsed As Double
            elapsed = Timer - tStart
            If elapsed < 0 Then elapsed = elapsed + 86400#
            If elapsed > timeoutSeconds Then Exit Do
        Loop
        CloseHandle hProc
    Else
        Do While Not FileExistsFast(outFile)
            SleepMs 20
            DoEvents
            Dim elapsedFallback As Double
            elapsedFallback = Timer - tStart
            If elapsedFallback < 0 Then elapsedFallback = elapsedFallback + 86400#
            If elapsedFallback > timeoutSeconds Then Exit Do
        Loop
    End If

    ' Allow brief settle if AV is scanning the newly written output file
    Dim settle As Long
    For settle = 1 To 10
        If FileExistsFast(outFile) Then Exit For
        SleepMs 20
        DoEvents
    Next settle
End Sub

Private Sub InsertEquationCommon(ByVal formatName As String, ByVal isDisplay As Boolean, ByVal rightNumbered As Boolean)
    Dim exe As String
    exe = EnsureExeFound()
    If Len(exe) = 0 Then Exit Sub

    If Documents.Count = 0 Then
        MsgBox "Please open a Word document first.", vbInformation, "Open Math Tool"
        Exit Sub
    End If

    Dim outFile As String
    outFile = GetTempFile(".xml")

    Dim cmd As String
    cmd = """" & exe & """ --new --out-file """ & outFile & """ --format " & formatName
    RunAppAndPoll cmd, outFile, vbNormalFocus, 300#

    If Not FileExistsFast(outFile) Then Exit Sub

    Dim xmlContent As String
    xmlContent = ReadUtf8Text(outFile)
    DeleteIfExists outFile

    If Len(Trim$(xmlContent)) = 0 Then Exit Sub

    Dim startPos As Long
    startPos = 0
    On Error Resume Next
    startPos = Selection.Start
    On Error GoTo 0

    If rightNumbered Then
        Dim tbl As Table
        Set tbl = ActiveDocument.Tables.Add(Selection.Range, 1, 3)
        tbl.Borders.Enable = False
        tbl.PreferredWidthType = wdPreferredWidthPercent
        tbl.PreferredWidth = 100
        tbl.Columns(1).PreferredWidth = 15
        tbl.Columns(2).PreferredWidth = 70
        tbl.Columns(3).PreferredWidth = 15

        tbl.Cell(1, 2).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
        startPos = tbl.Cell(1, 2).Range.Start
        tbl.Cell(1, 2).Range.InsertXML xmlContent
        ApplyInsertedPosition tbl.Cell(1, 2).Range, startPos, xmlContent

        tbl.Cell(1, 3).Range.ParagraphFormat.Alignment = wdAlignParagraphRight
        tbl.Cell(1, 3).Range.Select
        InsertEquationNumberAtSelection
    Else
        If isDisplay Then
            Selection.TypeParagraph
            Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
        End If
        startPos = Selection.Start
        Selection.InsertXML xmlContent
        ApplyInsertedPosition Selection.Range, startPos, xmlContent
    End If
End Sub

Public Sub OnInsertInline(control As IRibbonControl)
    InsertEquationCommon "mathtype-ole", False, False
End Sub

Public Sub OnInsertDisplay(control As IRibbonControl)
    InsertEquationCommon "mathtype-ole-display", True, False
End Sub

Public Sub OnInsertRightNumbered(control As IRibbonControl)
    InsertEquationCommon "mathtype-ole", False, True
End Sub

Public Sub OnEditSelected(Optional control As IRibbonControl = Nothing)
    AutoExec
    Dim exe As String
    exe = EnsureExeFound()
    If Len(exe) = 0 Then Exit Sub
    If Documents.Count = 0 Then Exit Sub

    Dim inFile As String, outFile As String
    inFile = GetTempFile(".xml")
    outFile = GetTempFile(".xml")

    Dim targetRange As Range
    Dim outFormat As String
    If Selection.InlineShapes.Count > 0 Then
        Set targetRange = Selection.InlineShapes(1).Range
        WriteUtf8Text inFile, targetRange.WordOpenXML
        outFormat = "mathtype-ole"
    ElseIf Selection.OMaths.Count > 0 Then
        Set targetRange = Selection.OMaths(1).Range
        WriteUtf8Text inFile, targetRange.WordOpenXML
        outFormat = "wordxml"
    ElseIf Len(Selection.WordOpenXML) > 0 Then
        Set targetRange = Selection.Range
        WriteUtf8Text inFile, targetRange.WordOpenXML
        outFormat = "mathtype-ole"
    Else
        MsgBox "Please select an equation (MathType OLE, OMML, or SVG) first.", vbInformation, "Open Math Tool"
        Exit Sub
    End If

    Dim cmd As String
    cmd = """" & exe & """ --edit-file """ & inFile & """ --out-file """ & outFile & """ --format " & outFormat
    RunAppAndPoll cmd, outFile, vbNormalFocus, 300#

    If FileExistsFast(outFile) Then
        Dim xmlOut As String
        xmlOut = ReadUtf8Text(outFile)
        If Len(Trim$(xmlOut)) > 0 Then
            Dim editStart As Long
            editStart = targetRange.Start
            targetRange.Delete
            targetRange.InsertXML xmlOut
            ApplyInsertedPosition targetRange, editStart, xmlOut
        End If
    End If

    DeleteIfExists inFile
    DeleteIfExists outFile
End Sub

Public Sub OnInsertSymbol(control As IRibbonControl)
    OnInsertInline control
End Sub

Private Sub InsertEquationNumberAtSelection()
    Selection.TypeText "("
    If Len(mChapterPrefix) > 0 Then
        Selection.TypeText mChapterPrefix & "."
    End If
    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:="SEQ Equation \* ARABIC", PreserveFormatting:=True
    Selection.TypeText ")"
End Sub

Public Sub OnInsertNumber(control As IRibbonControl)
    If Documents.Count = 0 Then Exit Sub
    InsertEquationNumberAtSelection
End Sub

Public Sub OnInsertReference(control As IRibbonControl)
    If Documents.Count = 0 Then Exit Sub
    Dim num As String
    num = InputBox("Enter equation number or bookmark name to reference (e.g. 1.1):", "Open Math Tool - Insert Reference", "1")
    If Len(num) > 0 Then
        Selection.TypeText "(" & num & ")"
    End If
End Sub

Public Sub OnChaptersSections(control As IRibbonControl)
    Dim ch As String
    ch = InputBox("Enter chapter prefix for equation numbers (leave blank for none):", "Open Math Tool - Chapters & Sections", mChapterPrefix)
    mChapterPrefix = Trim$(ch)
End Sub

Public Sub OnPrevEquation(control As IRibbonControl)
    If Documents.Count = 0 Then Exit Sub
    Dim i As Long
    Dim curStart As Long
    curStart = Selection.Start
    For i = ActiveDocument.OMaths.Count To 1 Step -1
        If ActiveDocument.OMaths(i).Range.Start < curStart Then
            ActiveDocument.OMaths(i).Range.Select
            Exit Sub
        End If
    Next i
    MsgBox "No previous Word equation found.", vbInformation, "Open Math Tool"
End Sub

Public Sub OnNextEquation(control As IRibbonControl)
    If Documents.Count = 0 Then Exit Sub
    Dim i As Long
    Dim curEnd As Long
    curEnd = Selection.End
    For i = 1 To ActiveDocument.OMaths.Count
        If ActiveDocument.OMaths(i).Range.Start >= curEnd Then
            ActiveDocument.OMaths(i).Range.Select
            Exit Sub
        End If
    Next i
    MsgBox "No next Word equation found.", vbInformation, "Open Math Tool"
End Sub

Public Sub OnEquationPreferences(control As IRibbonControl)
    OnOpenEditor control
End Sub

Public Sub OnFormatEquations(control As IRibbonControl)
    OnOpenEditor control
End Sub

Private Function IsMathTypeOleShape(ByVal shp As InlineShape) As Boolean
    On Error GoTo NotMt
    If shp Is Nothing Then Exit Function
    If shp.Type <> wdInlineShapeEmbeddedOLEObject Then Exit Function
    Dim progId As String
    progId = shp.OLEFormat.ProgID
    IsMathTypeOleShape = (Left$(LCase$(Trim$(progId)), 8) = "equation")
    Exit Function
NotMt:
    IsMathTypeOleShape = False
End Function

Private Function ExtractPositionPoints(ByVal xmlText As String) As Single
    ExtractPositionPoints = 0!
    Dim marker As String
    marker = "w:position w:val="""
    Dim pos As Long
    pos = InStr(1, xmlText, marker, vbTextCompare)
    If pos = 0 Then
        marker = "w:position"
        pos = InStr(1, xmlText, marker, vbTextCompare)
        If pos = 0 Then Exit Function
        Dim valPos As Long
        valPos = InStr(pos, xmlText, "val=""", vbTextCompare)
        If valPos = 0 Then Exit Function
        pos = valPos + 5
    Else
        pos = pos + Len(marker)
    End If

    Dim endPos As Long
    endPos = InStr(pos, xmlText, """")
    If endPos <= pos Then Exit Function

    Dim numStr As String
    numStr = Trim$(Mid$(xmlText, pos, endPos - pos))
    If IsNumeric(numStr) Then
        ExtractPositionPoints = CSng(Val(numStr)) / 2!
    End If
End Function

Private Sub ApplyInsertedPosition(ByVal targetRange As Range, ByVal startPos As Long, ByVal xmlText As String)
    Dim posPt As Single
    posPt = ExtractPositionPoints(xmlText)
    If posPt = 0! Then Exit Sub

    On Error Resume Next
    Dim posRange As Range
    Set posRange = Nothing

    If targetRange.InlineShapes.Count > 0 Then
        Set posRange = targetRange.InlineShapes(1).Range
    End If

    If posRange Is Nothing Then
        Dim paraShapes As InlineShapes
        Set paraShapes = targetRange.Paragraphs(1).Range.InlineShapes
        Dim i As Long
        For i = 1 To paraShapes.Count
            If Abs(paraShapes(i).Range.Start - startPos) <= 8 Then
                Set posRange = paraShapes(i).Range
                Exit For
            End If
        Next i
    End If

    If posRange Is Nothing Then
        Dim endPos As Long
        endPos = targetRange.End
        If endPos <= startPos Then endPos = startPos + 40
        Dim spanRange As Range
        Set spanRange = targetRange.Parent.Range(startPos, endPos)
        If Not spanRange Is Nothing Then
            If spanRange.InlineShapes.Count > 0 Then
                Set posRange = spanRange.InlineShapes(1).Range
            Else
                Set posRange = spanRange
            End If
        End If
    End If

    If posRange Is Nothing Then Set posRange = targetRange.Duplicate
    posRange.Font.Position = posPt
    On Error GoTo 0
End Sub

Private Function ConvertSingleRangeXml(ByVal exe As String, ByVal eqRange As Range, ByVal mode As String) As Boolean
    Dim inFile As String, outFile As String
    inFile = GetTempFile(".xml")
    outFile = GetTempFile(".xml")

    Dim startPos As Long
    startPos = eqRange.Start

    Dim origAlign As Long
    Dim origLeftIndent As Single
    Dim origFirstLine As Single
    Dim hasOrigFormat As Boolean
    hasOrigFormat = False
    On Error Resume Next
    origAlign = eqRange.ParagraphFormat.Alignment
    origLeftIndent = eqRange.ParagraphFormat.LeftIndent
    origFirstLine = eqRange.ParagraphFormat.FirstLineIndent
    If Err.Number = 0 Then hasOrigFormat = True
    Err.Clear
    On Error GoTo Cleanup

    WriteUtf8Text inFile, eqRange.WordOpenXML
    Dim cmd As String
    cmd = """" & exe & """ --cli convert-xml " & mode & " """ & inFile & """ """ & outFile & """"
    RunAppAndPoll cmd, outFile, vbMinimizedNoFocus, 15#

    If FileExistsFast(outFile) Then
        Dim xmlOut As String
        xmlOut = ReadUtf8Text(outFile)
        If Len(Trim$(xmlOut)) > 0 Then
            eqRange.InsertXML xmlOut
            ApplyInsertedPosition eqRange, startPos, xmlOut
            If hasOrigFormat Then
                On Error Resume Next
                eqRange.ParagraphFormat.Alignment = origAlign
                eqRange.ParagraphFormat.LeftIndent = origLeftIndent
                eqRange.ParagraphFormat.FirstLineIndent = origFirstLine
                Err.Clear
                On Error GoTo Cleanup
            End If
            ConvertSingleRangeXml = True
        End If
    End If

Cleanup:
    DeleteIfExists inFile
    DeleteIfExists outFile
End Function

Private Function CountRangeEquations(ByVal scope As Range, ByVal mode As String) As Long
    Dim i As Long
    If mode = "omml2mtef" Then
        On Error Resume Next
        CountRangeEquations = scope.OMaths.Count
        On Error GoTo 0
    ElseIf mode = "mtef2omml" Then
        Dim shpCount As Long
        Dim mtCount As Long
        mtCount = 0
        On Error Resume Next
        shpCount = scope.InlineShapes.Count
        On Error GoTo 0
        For i = 1 To shpCount
            If IsMathTypeOleShape(scope.InlineShapes(i)) Then
                mtCount = mtCount + 1
            End If
        Next i
        CountRangeEquations = mtCount
    End If
End Function

Private Function ConvertRangeEquations(ByVal exe As String, ByVal scope As Range, ByVal mode As String, ByVal prog As Object, ByRef doneCount As Long, ByVal totalCount As Long) As Long
    Dim count As Long
    Dim i As Long
    Dim eqRange As Range

    If mode = "omml2mtef" Then
        Dim omCount As Long
        On Error Resume Next
        omCount = scope.OMaths.Count
        On Error GoTo 0
        For i = omCount To 1 Step -1
            If Not prog Is Nothing Then
                If prog.CancelRequested Then Exit For
            End If
            Set eqRange = scope.OMaths(i).Range
            If ConvertSingleRangeXml(exe, eqRange, mode) Then
                count = count + 1
            End If
            doneCount = doneCount + 1
            If Not prog Is Nothing Then
                prog.UpdateProgress doneCount, totalCount
                On Error Resume Next
                prog.Repaint
                On Error GoTo 0
                DoEvents
            End If
        Next i
    ElseIf mode = "mtef2omml" Then
        Dim shpCount As Long
        On Error Resume Next
        shpCount = scope.InlineShapes.Count
        On Error GoTo 0
        For i = shpCount To 1 Step -1
            If Not prog Is Nothing Then
                If prog.CancelRequested Then Exit For
            End If
            Dim shp As InlineShape
            Set shp = scope.InlineShapes(i)
            If IsMathTypeOleShape(shp) Then
                Set eqRange = shp.Range
                If ConvertSingleRangeXml(exe, eqRange, mode) Then
                    count = count + 1
                End If
                doneCount = doneCount + 1
                If Not prog Is Nothing Then
                    prog.UpdateProgress doneCount, totalCount
                    On Error Resume Next
                    prog.Repaint
                    On Error GoTo 0
                    DoEvents
                End If
            End If
        Next i
    End If

    ConvertRangeEquations = count
End Function

Private Sub ConvertEquationsWithMode(ByVal mode As String, ByVal wholeDocument As Boolean)
    Dim exe As String
    exe = EnsureExeFound()
    If Len(exe) = 0 Then Exit Sub
    If Documents.Count = 0 Then
        MsgBox "Please open a Word document first.", vbInformation, "Open Math Tool"
        Exit Sub
    End If

    Dim totalCount As Long
    totalCount = 0
    Dim st As Range
    Dim curStory As Range

    If wholeDocument Then
        For Each st In ActiveDocument.StoryRanges
            Set curStory = st
            Do While Not curStory Is Nothing
                totalCount = totalCount + CountRangeEquations(curStory, mode)
                On Error Resume Next
                Set curStory = curStory.NextStoryRange
                If Err.Number <> 0 Then
                    Set curStory = Nothing
                    Err.Clear
                End If
                On Error GoTo 0
            Loop
        Next st
    Else
        totalCount = CountRangeEquations(Selection.Range, mode)
    End If

    If totalCount = 0 Then
        MsgBox "No matching equations found.", vbInformation, "Open Math Tool"
        Exit Sub
    End If

    Dim prog As frmProgress
    Set prog = New frmProgress
    prog.InitProgress totalCount
    prog.Show vbModeless
    DoEvents

    Dim total As Long
    Dim doneCount As Long
    total = 0
    doneCount = 0

    If wholeDocument Then
        For Each st In ActiveDocument.StoryRanges
            If prog.CancelRequested Then Exit For
            Set curStory = st
            Do While Not curStory Is Nothing
                If prog.CancelRequested Then Exit Do
                total = total + ConvertRangeEquations(exe, curStory, mode, prog, doneCount, totalCount)
                On Error Resume Next
                Set curStory = curStory.NextStoryRange
                If Err.Number <> 0 Then
                    Set curStory = Nothing
                    Err.Clear
                End If
                On Error GoTo 0
            Loop
        Next st
    Else
        total = ConvertRangeEquations(exe, Selection.Range, mode, prog, doneCount, totalCount)
    End If

    Dim wasCancelled As Boolean
    wasCancelled = prog.CancelRequested
    On Error Resume Next
    Unload prog
    On Error GoTo 0

    If wasCancelled Then
        MsgBox "Cancelled after converting " & total & " of " & totalCount & " equation(s).", vbInformation, "Open Math Tool"
    Else
        MsgBox "Converted " & total & " equation(s).", vbInformation, "Open Math Tool"
    End If
End Sub

Public Sub OnConvertOmmlToMathTypeSelection(Optional control As IRibbonControl = Nothing)
    ConvertEquationsWithMode "omml2mtef", False
End Sub

Public Sub OnConvertOmmlToMathTypeDocument(Optional control As IRibbonControl = Nothing)
    ConvertEquationsWithMode "omml2mtef", True
End Sub

Public Sub OnConvertMathTypeToOmmlSelection(Optional control As IRibbonControl = Nothing)
    ConvertEquationsWithMode "mtef2omml", False
End Sub

Public Sub OnConvertMathTypeToOmmlDocument(Optional control As IRibbonControl = Nothing)
    ConvertEquationsWithMode "mtef2omml", True
End Sub

Public Sub OnConvertEquations(control As IRibbonControl)
    If Documents.Count = 0 Then Exit Sub

    Dim dirChoice As VbMsgBoxResult
    dirChoice = MsgBox("Yes = MathType OLE -> Word OMML" & vbCrLf & _
                       "No = Word OMML -> MathType OLE", vbYesNoCancel + vbQuestion, "Open Math Tool - Convert Equations")
    If dirChoice = vbCancel Then Exit Sub

    Dim mode As String
    mode = IIf(dirChoice = vbYes, "mtef2omml", "omml2mtef")

    Dim wholeDoc As Boolean
    If Selection.Type <> wdSelectionIP Then
        Dim scopeChoice As VbMsgBoxResult
        scopeChoice = MsgBox("Convert equations in the SELECTED SECTION only?" & vbCrLf & _
                             "Yes = Selection" & vbCrLf & _
                             "No = Whole Document", vbYesNoCancel + vbQuestion, "Open Math Tool - Convert Equations")
        If scopeChoice = vbCancel Then Exit Sub
        wholeDoc = (scopeChoice = vbNo)
    Else
        wholeDoc = True
    End If

    ConvertEquationsWithMode mode, wholeDoc
End Sub

Public Sub OnExportEquations(control As IRibbonControl)
    OnEditSelected control
End Sub

Public Sub OnToggleTex(control As IRibbonControl)
    Dim exe As String
    exe = EnsureExeFound()
    If Len(exe) = 0 Then Exit Sub
    If Documents.Count = 0 Then Exit Sub

    Dim inFile As String, outFile As String
    inFile = GetTempFile(".txt")
    outFile = GetTempFile(".xml")

    If Selection.OMaths.Count > 0 Then
        Dim omRange As Range
        Set omRange = Selection.OMaths(1).Range
        WriteUtf8Text inFile, omRange.WordOpenXML
        RunAppAndPoll """" & exe & """ --cli omml2latex --in """ & inFile & """ --out """ & outFile & """", outFile, vbMinimizedNoFocus, 15#
        If FileExistsFast(outFile) Then
            Dim texOut As String
            texOut = ReadUtf8Text(outFile)
            omRange.Delete
            omRange.Text = texOut
        End If
    Else
        Dim selText As String
        selText = Trim$(Selection.Text)
        If Len(selText) = 0 Then
            MsgBox "Select a $...$ LaTeX expression or a Word equation first.", vbInformation, "Open Math Tool"
            Exit Sub
        End If
        WriteUtf8Text inFile, selText
        RunAppAndPoll """" & exe & """ --cli latex2omml --in """ & inFile & """ --out """ & outFile & """", outFile, vbMinimizedNoFocus, 15#
        If FileExistsFast(outFile) Then
            Dim xmlOut As String
            xmlOut = ReadUtf8Text(outFile)
            Selection.Delete
            Selection.InsertXML xmlOut
        End If
    End If

    DeleteIfExists inFile
    DeleteIfExists outFile
End Sub

Public Sub OnOpenEditor(control As IRibbonControl)
    Dim exe As String
    exe = EnsureExeFound()
    If Len(exe) = 0 Then Exit Sub
    Shell """" & exe & """", vbNormalFocus
End Sub

Public Sub OnAbout(control As IRibbonControl)
    MsgBox "Open Math Tool v1.0.0" & vbCrLf & _
           "Fast Avalonia MathType-Compatible Suite & Word 2007-365 Template Add-in.", _
           vbInformation, "About Open Math Tool"
End Sub
