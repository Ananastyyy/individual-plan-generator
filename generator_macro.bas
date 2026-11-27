Attribute VB_Name = "IndividualPlan"
Option Explicit

Private Const TW_PER_CM As Double = 566.929
Private Const BODY_SZ As Long = 24
Private Const TABLE_SZ As Long = 22

Private acc As String
Private savedPath As String
Private pending() As Byte
Private hasPending As Boolean
Private crcTable(0 To 255) As Long
Private crcReady As Boolean
Private zeWarnings As String

Public Sub CreateIndividualPlan()
    Dim problem As String
    problem = ValidateWorkbook()
    If problem <> "" Then
        MsgBox problem, vbExclamation, U("0418043D0434043804320438043404430430043B044C043D044B04390020043F043B0430043D")
        Exit Sub
    End If

    Dim check As String
    check = ElectiveCheckText()
    If check <> "" Then
        If MsgBox(check, vbYesNo + vbQuestion, U("0418043D0434043804320438043404430430043B044C043D044B04390020043F043B0430043D")) = vbNo Then
            Exit Sub
        End If
    End If

    Dim target As Variant
    target = AskSavePath(DefaultFileName())
    If VarType(target) = vbBoolean Then Exit Sub

    Dim path As String
    path = CStr(target)
    If LCase(Right(path, 5)) <> ".docx" Then path = path & ".docx"

    Dim result As String
    result = BuildPlanToFile(path)
#If Mac Then
    If result <> "" And hasPending Then
        If RequestMacAccess(path) Then result = WriteBytes(path, pending)
    End If
#End If
    If result <> "" And hasPending Then
        If SaveToFallbackAndOpen(path) Then
            MsgBox U("0045007800630065006C0020043D043500200441043C043E043300200441043E044504400430043D04380442044C0020044404300439043B0020043200200432044B043104400430043D043D0443044E0020043F0430043F043A0443002E") & vbLf & vbLf & U("0414043E043A0443043C0435043D04420020043E0442043A0440044B04420020043200200057006F00720064003A00200441043E044504400430043D043804420435002004350433043E0020044704350440043504370020042404300439043B0020219200200421043E044504400430043D04380442044C0020043A0430043A002004320020043D04430436043D0443044E0020043F0430043F043A0443002E") & WarningsText(), MessageIcon(), U("0418043D0434043804320438043404430430043B044C043D044B04390020043F043B0430043D")
            Exit Sub
        End If
    End If
    If result = "" Then
        If savedPath <> path Then
            MsgBox U("0413043E0442043E0432043E002E00200414043E043A0443043C0435043D044200200441043E044504400430043D0451043D003A") & vbLf & savedPath & vbLf & vbLf & U("0418043C044F0020044404300439043B0430002004370430043F043804410430043D043E0020043B043004420438043D0438044604350439003A00200045007800630065006C0020043D04300020004D006100630020043D043500200443043C04350435044200200441043E044504400430043D044F0442044C0020044404300439043B044B0020044100200440044304410441043A0438043C0438002004310443043A04320430043C04380020043200200438043C0435043D0438002E") & WarningsText(), MessageIcon(), U("0418043D0434043804320438043404430430043B044C043D044B04390020043F043B0430043D")
        Else
            MsgBox U("0413043E0442043E0432043E002E00200414043E043A0443043C0435043D044200200441043E044504400430043D0451043D003A") & vbLf & savedPath & WarningsText(), MessageIcon(), U("0418043D0434043804320438043404430430043B044C043D044B04390020043F043B0430043D")
        End If
    Else
        MsgBox result, vbExclamation, U("0418043D0434043804320438043404430430043B044C043D044B04390020043F043B0430043D")
    End If
End Sub

Private Function SaveToFallbackAndOpen(ByVal path As String) As Boolean
    Dim fallback As String
    fallback = Application.DefaultFilePath
    If Right(fallback, 1) <> Application.PathSeparator Then fallback = fallback & Application.PathSeparator
    fallback = fallback & AsciiText(FileNamePart(path))
    If WriteRaw(fallback, pending) <> "" Then Exit Function
    savedPath = fallback
    On Error Resume Next
#If Mac Then
    ThisWorkbook.FollowHyperlink "file://" & fallback
#Else
    ThisWorkbook.FollowHyperlink fallback
#End If
    SaveToFallbackAndOpen = (Err.Number = 0)
End Function

Public Function LastSavedPath() As String
    LastSavedPath = savedPath
End Function

Public Function BuildPlanToFile(ByVal path As String) As String
    On Error GoTo Failed
    Dim problem As String
    savedPath = ""
    hasPending = False
    zeWarnings = ""
    problem = ValidateWorkbook()
    If problem <> "" Then
        BuildPlanToFile = problem
        Exit Function
    End If

    Dim wsStudent As Worksheet, sems As Collection, firstYear As Long
    Set wsStudent = FindStudentSheet()
    Set sems = ReadSemesters()
    zeWarnings = SemesterWarnings(sems)
    firstYear = StartYear(sems)

    Dim documentXml As String
    documentXml = BuildDocumentXml(wsStudent, sems, firstYear)

    Dim names(0 To 4) As String, contents(0 To 4) As String
    names(0) = "[Content_Types].xml": contents(0) = ContentTypesXml()
    names(1) = "_rels/.rels": contents(1) = RootRelsXml()
    names(2) = "word/_rels/document.xml.rels": contents(2) = DocumentRelsXml()
    names(3) = "word/styles.xml": contents(3) = StylesXml()
    names(4) = "word/document.xml": contents(4) = documentXml

    BuildPlanToFile = WriteZip(path, names, contents)
    Exit Function
Failed:
    BuildPlanToFile = U("041D04350020044304340430043B043E0441044C002004410444043E0440043C04380440043E043204300442044C00200434043E043A0443043C0435043D0442003A0020") & Err.Description & U("00200028043A043E04340020") & Err.Number & ")"
End Function

Private Function ValidateWorkbook() As String
    Dim ws As Worksheet
    Set ws = FindStudentSheet()
    If ws Is Nothing Then
        ValidateWorkbook = U("041D04350020043D0430043904340435043D0020043B043804410442002000AB04210442044304340435043D044200BB002E0020041E043D00200434043E043B04360435043D0020043D04300437044B043204300442044C0441044F002000AB04210442044304340435043D044200BB002E")
        Exit Function
    End If
    If FieldValue(ws, U("04440430043C0438043B0438044F")) = "" Then
        ValidateWorkbook = U("041D04300020043B0438044104420435002000AB04210442044304340435043D044200BB0020043D0435002004370430043F043E043B043D0435043D0430002004440430043C0438043B0438044F002E")
        Exit Function
    End If
    If CountSemesterSheets() = 0 Then
        ValidateWorkbook = U("041D04350020043D0430043904340435043D043E0020043D04380020043E0434043D043E0433043E0020043B0438044104420430002004410435043C04350441044204400430002E0020041B043804410442044B00200434043E043B0436043D044B0020043D04300437044B043204300442044C0441044F002000AB0031002004410435043C043504410442044000BB002C002000AB0032002004410435043C043504410442044000BB0020043800200442002E0434002E")
    End If
End Function

Private Function AskSavePath(ByVal fileName As String) As Variant
    Dim folder As String
    folder = ThisWorkbook.Path
#If Mac Then
    If folder <> "" Then
        AskSavePath = Application.GetSaveAsFilename(InitialFileName:=folder & "/" & fileName)
    Else
        AskSavePath = Application.GetSaveAsFilename(InitialFileName:=fileName)
    End If
#Else
    If folder <> "" Then fileName = folder & "\" & fileName
    AskSavePath = Application.GetSaveAsFilename(InitialFileName:=fileName, FileFilter:=U("0414043E043A0443043C0435043D044200200057006F0072006400200028002A002E0064006F006300780029002C002A002E0064006F00630078"), Title:=U("0421043E044504400430043D04380442044C00200438043D0434043804320438043404430430043B044C043D044B04390020043F043B0430043D"))
#End If
End Function

Private Function DefaultFileName() As String
    Dim ws As Worksheet
    Set ws = FindStudentSheet()
    DefaultFileName = SafeFileName(FieldValue(ws, U("04440430043C0438043B0438044F")) & "_" & Left(FieldValue(ws, U("0438043C044F")), 1) & "_" & Left(FieldValue(ws, U("043E044204470435044104420432043E")), 1) & U("005F0418043D0434043804320438043404430430043B044C043D044B0439005F043F043B0430043D002E0064006F00630078"))
#If Mac Then
    DefaultFileName = AsciiText(DefaultFileName)
#End If
End Function

Private Function IsAscii(ByVal s As String) As Boolean
    Dim i As Long
    For i = 1 To Len(s)
        If (AscW(Mid(s, i, 1)) And 65535) > 127 Then Exit Function
    Next i
    IsAscii = True
End Function

Private Function FileNamePart(ByVal path As String) As String
    Dim cut As Long
    cut = InStrRev(path, "/")
    If InStrRev(path, "\") > cut Then cut = InStrRev(path, "\")
    FileNamePart = Mid(path, cut + 1)
End Function

Private Function AsciiText(ByVal s As String) As String
    Dim lower As String, latin As Variant, i As Long, ch As String, idx As Long, t As String, res As String
    lower = U("04300431043204330434043504510436043704380439043A043B043C043D043E043F0440044104420443044404450446044704480449044A044B044C044D044E044F")
    latin = Array("a", "b", "v", "g", "d", "e", "e", "zh", "z", "i", "y", "k", "l", "m", "n", "o", "p", "r", "s", "t", "u", "f", "kh", "ts", "ch", "sh", "shch", "", "y", "", "e", "yu", "ya")
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        idx = InStr(1, lower, LCase(ch))
        If (AscW(ch) And 65535) < 128 Then
            res = res & ch
        ElseIf idx > 0 Then
            t = latin(idx - 1)
            If ch <> LCase(ch) And Len(t) > 0 Then t = UCase(Left(t, 1)) & Mid(t, 2)
            res = res & t
        Else
            res = res & "_"
        End If
    Next i
    AsciiText = res
End Function

Public Function TestTranslit(ByVal s As String) As String
    TestTranslit = AsciiText(s)
End Function

Public Function PlanFileName() As String
    If ValidateWorkbook() = "" Then PlanFileName = DefaultFileName()
End Function

Private Function SafeFileName(ByVal s As String) As String
    Dim bad As Variant, i As Long
    bad = Array("/", "\", ":", "*", "?", """", "<", ">", "|", " ")
    For i = LBound(bad) To UBound(bad)
        s = Replace(s, bad(i), "_")
    Next i
    Do While InStr(1, s, "__") > 0
        s = Replace(s, "__", "_")
    Loop
    SafeFileName = s
End Function

Private Function FindStudentSheet() As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If InStr(1, LCase(ws.Name), U("04410442044304340435043D0442")) > 0 Then
            Set FindStudentSheet = ws
            Exit Function
        End If
    Next ws
End Function

Private Function SemesterNumber(ws As Worksheet) As Long
    If InStr(1, LCase(ws.Name), U("04410435043C0435044104420440")) > 0 Then SemesterNumber = CLng(Val(Trim(ws.Name)))
End Function

Private Function CountSemesterSheets() As Long
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If SemesterNumber(ws) > 0 Then CountSemesterSheets = CountSemesterSheets + 1
    Next ws
End Function

Private Function FieldValue(ws As Worksheet, ByVal labelPrefix As String) As String
    Dim lastRow As Long, r As Long, label As String
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 1 To lastRow
        label = LCase(Trim(CStr(ws.Cells(r, 1).Value)))
        If Left(label, Len(labelPrefix)) = labelPrefix Then
            FieldValue = CellText(ws, r, 2)
            Exit Function
        End If
    Next r
End Function

Private Function CellText(ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    Dim v As Variant
    v = ws.Cells(r, c).Value
    If IsError(v) Then
        CellText = ""
    ElseIf VarType(v) = vbDate Then
        CellText = Format(v, "dd.mm.yyyy")
    ElseIf IsNumericValue(v) Then
        CellText = NumText(CDbl(v))
    Else
        CellText = Trim(CStr(v))
    End If
End Function

Private Function IsNumericValue(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case vbDouble, vbInteger, vbLong, vbSingle, vbCurrency, 14
            IsNumericValue = True
    End Select
End Function

Private Function ToNumber(ByVal v As Variant) As Double
    If IsError(v) Or IsEmpty(v) Then
        ToNumber = 0
    ElseIf IsNumericValue(v) Then
        ToNumber = CDbl(v)
    Else
        ToNumber = Val(Replace(Trim(CStr(v)), ",", "."))
    End If
End Function

Private Function NumText(ByVal d As Double) As String
    If d = Int(d) Then
        NumText = CStr(CLng(d))
    Else
        NumText = Replace(Trim(Str(d)), ".", ",")
        If Left(NumText, 1) = "," Then NumText = "0" & NumText
    End If
End Function

Private Function ZeText(ByVal raw As String, ByVal value As Double) As String
    If value > 0 Then
        ZeText = NumText(value)
    Else
        ZeText = raw
    End If
End Function

Private Function ReadSemesters() As Collection
    Dim result As New Collection
    Dim ws As Worksheet, n As Long, sem As Variant, i As Long, inserted As Boolean
    For Each ws In ThisWorkbook.Worksheets
        n = SemesterNumber(ws)
        If n > 0 Then
            sem = ReadSemester(ws, n)
            inserted = False
            For i = 1 To result.Count
                If result(i)(0) > n Then
                    result.Add sem, Before:=i
                    inserted = True
                    Exit For
                End If
            Next i
            If Not inserted Then result.Add sem
        End If
    Next ws
    Set ReadSemesters = result
End Function

Private Function ReadSemester(ws As Worksheet, ByVal n As Long) As Variant
    Dim mandatory As New Collection, elective As New Collection, practice As New Collection
    Dim lastRow As Long, r As Long, practiceMode As Boolean
    Dim code As String, title As String, upperCode As String, lowerTitle As String
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    For r = 2 To lastRow
        code = CellText(ws, r, 1)
        title = CellText(ws, r, 2)
        lowerTitle = LCase(title)
        If title = "" Then
        ElseIf LCase(Left(code, 3)) = U("043A043E0434") And Left(lowerTitle, 12) = U("043D04300438043C0435043D043E04320430043D04380435") Then
            practiceMode = False
        ElseIf LCase(Left(code, 3)) = U("043A043E0434") And Left(lowerTitle, 3) = U("043204380434") Then
            practiceMode = True
        ElseIf practiceMode Then
            practice.Add Array(code, title, CellText(ws, r, 3), CellText(ws, r, 4), ToNumber(ws.Cells(r, 5).Value), LCase(CellText(ws, r, 6)), CellText(ws, r, 7), CellText(ws, r, 5))
        Else
            upperCode = UCase(Replace(code, " ", ""))
            If Left(upperCode, 2) = U("04110032") Or Left(upperCode, 2) = U("04110033") Then
                practice.Add Array(code, title, "", "", ToNumber(ws.Cells(r, 4).Value), LCase(CellText(ws, r, 5)), "", CellText(ws, r, 4))
            ElseIf Left(upperCode, 6) = U("04110031002E0411002E041C") Or Left(upperCode, 9) = U("04110031002E0411002E04120412002E041C") Then
                mandatory.Add Array(code, title, CellText(ws, r, 3), ToNumber(ws.Cells(r, 4).Value), LCase(CellText(ws, r, 5)), "", CellText(ws, r, 4))
            ElseIf Left(upperCode, 4) = U("04110031002E0411") Then
                mandatory.Add Array(code, title, CellText(ws, r, 3), ToNumber(ws.Cells(r, 4).Value), LCase(CellText(ws, r, 5)), "", CellText(ws, r, 4))
            ElseIf IsChosen(CellText(ws, r, 6)) Then
                elective.Add Array(code, title, CellText(ws, r, 3), ToNumber(ws.Cells(r, 4).Value), LCase(CellText(ws, r, 5)), "", CellText(ws, r, 4))
            End If
        End If
    Next r
    ReadSidePractices ws, practice

    Dim yearValue As Variant
    yearValue = SideValue(ws, 1)
    If IsEmpty(yearValue) Then yearValue = ws.Cells(1, 2).Value
    ReadSemester = Array(n, AcademicStart(yearValue), mandatory, elective, practice, SemesterTarget(ws))
End Function

' Side block label kind (columns H and up): 1 = Year, 2 = ZE per semester
Private Function SideLabelKind(ByVal label As String) As Long
    label = LCase(Trim(label))
    If label = U("0433043E0434") Then
        SideLabelKind = 1
    ElseIf Left(label, 2) = U("04370435") Or InStr(1, label, U("04370430044704350442043D")) > 0 Or InStr(1, label, U("04370430044704510442043D")) > 0 Then
        SideLabelKind = 2
    End If
End Function

' Value to the right of a side block label; Empty if label is missing or value is blank
Private Function SideValue(ws As Worksheet, ByVal kind As Long) As Variant
    Dim c As Long, r As Long, lastRow As Long
    SideValue = Empty
    For c = 8 To 20
        lastRow = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
        For r = 1 To lastRow
            If Not IsError(ws.Cells(r, c).Value) Then
                If SideLabelKind(CStr(ws.Cells(r, c).Value)) = kind Then
                    SideValue = ws.Cells(r, c + 1).Value
                    Exit Function
                End If
            End If
        Next r
    Next c
End Function

' Practices as a vertical block: header PRACTICE, labels in column H, values to the right
Private Sub ReadSidePractices(ws As Worksheet, practice As Collection)
    Dim c As Long, r As Long, lastRow As Long, label As String, started As Boolean
    Dim code As String, kind As String, term As String, result As String
    Dim report As String, attest As String, zeRaw As String, zeNum As Double, isHeader As Boolean
    For c = 8 To 20
        lastRow = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
        started = False
        For r = 1 To lastRow + 1
            label = ""
            If r <= lastRow Then label = LCase(CellText(ws, r, c))
            isHeader = False
            If label <> "" Then
                If Left(label, 7) = U("043F04400430043A04420438043A") Then isHeader = (CellText(ws, r, c + 1) = "")
            End If
            If label = "" Or isHeader Then
                If started And (kind <> "" Or code <> "") Then
                    practice.Add Array(code, kind, term, result, zeNum, LCase(report), attest, zeRaw)
                End If
                started = (label <> "")
                code = "": kind = "": term = "": result = "": report = "": attest = "": zeRaw = "": zeNum = 0
            ElseIf started Then
                If Left(label, 3) = U("043A043E0434") Then
                    code = CellText(ws, r, c + 1)
                ElseIf Left(label, 3) = U("043204380434") Then
                    kind = CellText(ws, r, c + 1)
                ElseIf Left(label, 5) = U("0444043E0440043C0430") Then
                    report = CellText(ws, r, c + 1)
                ElseIf InStr(1, label, U("043E0431044A0435043C")) > 0 Or InStr(1, label, U("043704350442")) > 0 Then
                    zeRaw = CellText(ws, r, c + 1)
                    zeNum = ToNumber(ws.Cells(r, c + 1).Value)
                ElseIf InStr(1, label, U("0440043504370443043B044C044204300442")) > 0 Then
                    result = CellText(ws, r, c + 1)
                ElseIf InStr(1, label, U("0432044B043F043E043B043D")) > 0 Then
                    term = CellText(ws, r, c + 1)
                ElseIf InStr(1, label, U("043004420442043504410442")) > 0 Then
                    attest = CellText(ws, r, c + 1)
                End If
            End If
        Next r
    Next c
End Sub

' Column F (Choice): a non-mandatory discipline is included only when marked with plus
Private Function IsChosen(ByVal s As String) As Boolean
    s = Trim(s)
    IsChosen = (s = "+" Or s = ChrW(&HFF0B))
End Function

' Sum of ZE (column D) for chosen subjects (column F = "+") whose code starts with a prefix
Private Function ElectiveSum(ws As Worksheet, ByVal prefix As String) As Double
    Dim lastRow As Long, r As Long
    Dim total As Double
    total = 0
    If Len(prefix) = 0 Then
        ElectiveSum = 0
        Exit Function
    End If
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    For r = 2 To lastRow
        If IsChosen(CellText(ws, r, 6)) Then
            If Left(Trim(CellText(ws, r, 1)), Len(prefix)) = prefix Then
                total = total + ToNumber(ws.Cells(r, 4).Value)
            End If
        End If
    Next r
    ElectiveSum = total
End Function

' One status line for a single elective type (prefix from H, target from J)
Private Function ElectiveLine(ByVal prefix As String, ByVal req As Double, ByVal sum As Double) As String
    ElectiveLine = U("0020002020220020") & prefix & U("003A00200432044B043104400430043D043E0020") & NumText(sum) & U("0020043804370020") & NumText(req)
    If sum >= req Then
        ElectiveLine = ElectiveLine & U("00200437002E0435002E002020140020043D043E0440043C04300020043D0430043104400430043D0430")
    Else
        ElectiveLine = ElectiveLine & U("00200437002E0435002E002020140020041D04150414041E0411041E0420")
    End If
End Function

' Warning text for one semester sheet (elective types H3/J3 and H4/J4)
Private Function SemesterCheckLines(ws As Worksheet) As String
    Dim out As String
    Dim p1 As String, p2 As String
    Dim r1 As Double, r2 As Double
    out = U("04210435043C04350441044204400020") & CStr(SemesterNumber(ws)) & U("003A000A")
    p1 = Trim(CellText(ws, 3, 8))
    r1 = ToNumber(ws.Cells(3, 10).Value)
    If p1 <> "" And r1 > 0 Then
        out = out & ElectiveLine(p1, r1, ElectiveSum(ws, p1)) & vbLf
    End If
    p2 = Trim(CellText(ws, 4, 8))
    r2 = ToNumber(ws.Cells(4, 10).Value)
    If p2 <> "" And r2 > 0 Then
        out = out & ElectiveLine(p2, r2, ElectiveSum(ws, p2))
    End If
    SemesterCheckLines = out
End Function

' Full warning text across all semester sheets, ending with a confirmation question
Private Function ElectiveCheckText() As String
    Dim ws As Worksheet
    Dim sems As New Collection
    For Each ws In ThisWorkbook.Worksheets
        If SemesterNumber(ws) > 0 Then sems.Add ws
    Next ws
    If sems.Count = 0 Then
        ElectiveCheckText = U("04120020043B04380441044204300445002004410435043C0435044104420440043E04320020043D0435002004370430043F043E043B043D0435043D044B0020043A043E0434044B00200432044B0431043E0440043D044B04450020043F044004350434043C04350442043E04320020002800480033002F004800340029002E")
        Exit Function
    End If
    Dim res As String, i As Long
    res = U("041F0440043E043204350440043A04300020043D04300431043E04400430002004370430044704350442043D044B04450020043504340438043D043804460020043F043E00200432044B0431043E0440043D044B043C0020043F044004350434043C043504420430043C") & vbLf & vbLf
    For i = 1 To sems.Count
        Set ws = sems(i)
        res = res & SemesterCheckLines(ws) & vbLf
    Next i
    res = res & U("04210444043E0440043C04380440043E043204300442044C00200434043E043A0443043C0435043D0442003F")
    ElectiveCheckText = res
End Function

Private Function SemesterTotal(sem As Variant) As Double
    SemesterTotal = SumZe(sem(3), 3)
End Function

Private Function SemesterWarnings(sems As Collection) As String
    Dim i As Long, sem As Variant, total As Double, target As Double, msgLine As String
    For i = 1 To sems.Count
        sem = sems(i)
        target = sem(5)
        If target > 0 Then
            total = SemesterTotal(sem)
            If Abs(total - target) > 0.0001 Then
                msgLine = sem(0) & U("002004410435043C0435044104420440003A0020") & NumText(total) & U("002004170415002C00200443043A043004370430043D043E0020") & NumText(target) & " (" & IIf(total > target, U("0431043E043B044C04480435"), U("043C0435043D044C04480435")) & U("0020043D04300020") & NumText(Abs(total - target)) & ")"
                If SemesterWarnings <> "" Then SemesterWarnings = SemesterWarnings & vbLf
                SemesterWarnings = SemesterWarnings & msgLine
            End If
        End If
    Next i
End Function

Public Function LastWarnings() As String
    LastWarnings = zeWarnings
End Function

Private Function WarningsText() As String
    If zeWarnings <> "" Then WarningsText = vbLf & vbLf & U("0412043D0438043C0430043D04380435003A002004370430044704510442043D044B04350020043504340438043D04380446044B0020043D043500200441043E0432043F043004340430044E04420020044100200443043A043004370430043D043D044B043C04380020043D04300020043B04380441044204300445002004410435043C0435044104420440043E0432003A") & vbLf & zeWarnings & vbLf & vbLf & U("041F043B0430043D002004410444043E0440043C04380440043E04320430043D002C0020043F0440043E043204350440044C04420435002004340438044104460438043F043B0438043D044B0020044D044204380445002004410435043C0435044104420440043E0432002E")
End Function

Private Function MessageIcon() As Long
    If zeWarnings <> "" Then
        MessageIcon = vbExclamation
    Else
        MessageIcon = vbInformation
    End If
End Function

Private Function SemesterTarget(ws As Worksheet) As Double
    Dim c As Long, label As String, v As Variant
    SemesterTarget = -1
    v = SideValue(ws, 2)
    If Not IsEmpty(v) And Not IsError(v) Then
        If Trim(CStr(v)) <> "" Then
            If ToNumber(v) > 0 Then
                SemesterTarget = ToNumber(v)
                Exit Function
            End If
        End If
    End If
    For c = 1 To 20
        If Not IsError(ws.Cells(1, c).Value) Then
            label = LCase(Trim(CStr(ws.Cells(1, c).Value)))
            If Left(label, 2) = U("04370435") Or InStr(1, label, U("04370430044704350442043D")) > 0 Or InStr(1, label, U("04370430044704510442043D")) > 0 Then
                v = ws.Cells(1, c + 1).Value
                If Not IsError(v) Then
                    If Trim(CStr(v)) <> "" Then
                        If ToNumber(v) > 0 Then SemesterTarget = ToNumber(v)
                    End If
                End If
                Exit Function
            End If
        End If
    Next c
End Function

Private Function AcademicStart(ByVal v As Variant) As Long
    Dim s As String
    If IsError(v) Then Exit Function
    If VarType(v) = vbDate Then
        AcademicStart = Year(v) - 1
        Exit Function
    End If
    s = Trim(CStr(v))
    If s = "" Then
        AcademicStart = 0
    ElseIf InStr(1, s, "/") > 0 Then
        AcademicStart = CLng(Val(Trim(Split(s, "/")(0))))
    ElseIf InStr(1, s, "-") > 0 Then
        AcademicStart = CLng(Val(Trim(Split(s, "-")(0))))
    ElseIf Val(s) > 0 Then
        AcademicStart = CLng(Val(s)) - 1
    End If
End Function

Private Function StartYear(sems As Collection) As Long
    Dim i As Long, sem As Variant
    For i = 1 To sems.Count
        sem = sems(i)
        If sem(1) > 0 Then
            StartYear = sem(1) - (sem(0) - 1) \ 2
            Exit Function
        End If
    Next i
    StartYear = Year(Date) - IIf(Month(Date) < 9, 1, 0)
End Function

Private Function SemesterStart(sem As Variant, ByVal firstYear As Long) As Long
    If sem(1) > 0 Then
        SemesterStart = sem(1)
    Else
        SemesterStart = firstYear + (sem(0) - 1) \ 2
    End If
End Function

Private Sub BufReset()
    acc = ""
End Sub

Private Sub Emit(ByVal s As String)
    acc = acc & s
End Sub

Private Function BufText() As String
    BufText = acc
End Function

Private Function Esc(ByVal s As String) As String
    Dim i As Long, ch As Long
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    s = Replace(s, vbTab, " ")
    For i = 1 To Len(s)
        ch = AscW(Mid(s, i, 1))
        If ch >= 0 And ch < 32 And ch <> 10 Then Mid(s, i, 1) = " "
    Next i
    Esc = s
End Function

Private Function RunXml(ByVal txt As String, Optional ByVal isBold As Boolean = False, Optional ByVal isUnderline As Boolean = False, Optional ByVal size As Long = BODY_SZ) As String
    Dim props As String, body As String
    If isBold Then props = props & "<w:b/><w:bCs/>"
    If isUnderline Then props = props & "<w:u w:val=""single""/>"
    If size <> BODY_SZ Then props = props & "<w:sz w:val=""" & size & """/><w:szCs w:val=""" & size & """/>"
    body = Replace(Esc(txt), vbLf, "</w:t><w:br/><w:t xml:space=""preserve"">")
    If props <> "" Then props = "<w:rPr>" & props & "</w:rPr>"
    RunXml = "<w:r>" & props & "<w:t xml:space=""preserve"">" & body & "</w:t></w:r>"
End Function

Private Function ParaXml(ByVal runs As String, ByVal align As String, Optional ByVal beforePt As Long = 0, Optional ByVal afterPt As Long = 0, Optional ByVal pageBreak As Boolean = False, Optional ByVal keepNext As Boolean = False) As String
    Dim p As String
    p = "<w:p><w:pPr>"
    If keepNext Then p = p & "<w:keepNext/>"
    If pageBreak Then p = p & "<w:pageBreakBefore/>"
    p = p & "<w:spacing w:before=""" & beforePt * 20 & """ w:after=""" & afterPt * 20 & """/>"
    p = p & "<w:jc w:val=""" & align & """/></w:pPr>" & runs & "</w:p>"
    ParaXml = p
End Function

Private Sub Para(ByVal txt As String, ByVal align As String, Optional ByVal isBold As Boolean = False, Optional ByVal beforePt As Long = 0, Optional ByVal afterPt As Long = 0, Optional ByVal pageBreak As Boolean = False, Optional ByVal keepNext As Boolean = False)
    Dim runs As String
    If txt <> "" Then runs = RunXml(txt, isBold)
    Emit ParaXml(runs, align, beforePt, afterPt, pageBreak, keepNext)
End Sub

Private Function Tw(ByVal cm As Double) As Long
    Tw = CLng(cm * TW_PER_CM)
End Function

Private Function BorderXml(ByVal side As String) As String
    BorderXml = "<w:" & side & " w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""000000""/>"
End Function

Private Sub TableStart(widths As Variant)
    Dim j As Long, total As Long
    For j = LBound(widths) To UBound(widths)
        total = total + Tw(widths(j))
    Next j
    Emit "<w:tbl><w:tblPr><w:tblW w:w=""" & total & """ w:type=""dxa""/><w:jc w:val=""center""/><w:tblBorders>"
    Emit BorderXml("top") & BorderXml("left") & BorderXml("bottom") & BorderXml("right") & BorderXml("insideH") & BorderXml("insideV")
    Emit "</w:tblBorders><w:tblLayout w:type=""fixed""/><w:tblCellMar><w:top w:w=""28"" w:type=""dxa""/><w:left w:w=""85"" w:type=""dxa""/><w:bottom w:w=""28"" w:type=""dxa""/><w:right w:w=""85"" w:type=""dxa""/></w:tblCellMar>"
    Emit "<w:tblLook w:val=""0000""/></w:tblPr><w:tblGrid>"
    For j = LBound(widths) To UBound(widths)
        Emit "<w:gridCol w:w=""" & Tw(widths(j)) & """/>"
    Next j
    Emit "</w:tblGrid>"
End Sub

Private Sub TableRow(widths As Variant, values As Variant, aligns As Variant, Optional ByVal isHeader As Boolean = False, Optional ByVal minHeightCm As Double = 0, Optional ByVal size As Long = TABLE_SZ)
    Dim j As Long, idx As Long, w As Long, runs As String
    Emit "<w:tr><w:trPr><w:cantSplit/>"
    If isHeader Then Emit "<w:tblHeader/>"
    If minHeightCm > 0 Then Emit "<w:trHeight w:val=""" & Tw(minHeightCm) & """ w:hRule=""atLeast""/>"
    Emit "</w:trPr>"
    For j = LBound(values) To UBound(values)
        idx = j - LBound(values)
        w = Tw(widths(LBound(widths) + idx))
        runs = ""
        If CStr(values(j)) <> "" Then runs = RunXml(CStr(values(j)), False, False, size)
        Emit "<w:tc><w:tcPr><w:tcW w:w=""" & w & """ w:type=""dxa""/><w:vAlign w:val=""center""/></w:tcPr>"
        Emit ParaXml(runs, CStr(aligns(LBound(aligns) + idx)), 0, 0, False, isHeader)
        Emit "</w:tc>"
    Next j
    Emit "</w:tr>"
End Sub

Private Sub TableEnd()
    Emit "</w:tbl>"
End Sub

Private Function Repeat(ByVal value As String, ByVal count As Long) As Variant
    Dim a() As Variant, i As Long
    ReDim a(0 To count - 1)
    For i = 0 To count - 1
        a(i) = value
    Next i
    Repeat = a
End Function

Private Function BuildDocumentXml(wsStudent As Worksheet, sems As Collection, ByVal firstYear As Long) As String
    BufReset
    Emit "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>"
    Emit "<w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main""><w:body>"
    WriteTitlePage wsStudent, firstYear
    Dim i As Long
    For i = 1 To sems.Count
        WriteSemester sems(i), i = 1, firstYear
    Next i
    WriteTotals sems
    Para "", "left"
    Emit "<w:sectPr><w:pgSz w:w=""11906"" w:h=""16838""/><w:pgMar w:top=""1134"" w:right=""851"" w:bottom=""1134"" w:left=""1134"" w:header=""709"" w:footer=""709"" w:gutter=""0""/></w:sectPr>"
    Emit "</w:body></w:document>"
    BuildDocumentXml = BufText()
End Function

Private Sub WriteTitlePage(ws As Worksheet, ByVal firstYear As Long)
    Dim fio As String
    fio = FieldValue(ws, U("04440438043E0020043200200440043E0434043804420435043B044C043D043E043C"))
    If fio = "" Then fio = GenitiveFio(FieldValue(ws, U("04440430043C0438043B0438044F")), FieldValue(ws, U("0438043C044F")), FieldValue(ws, U("043E044204470435044104420432043E")))

    Para U("041C0418041D04180421042204150420042104220412041E0020041D04100423041A04180020041800200412042B0421042804150413041E0020041E0411042004100417041E04120410041D0418042F00200420041E04210421041804190421041A041E04190020042404150414041504200410042604180418"), "center"
    Para U("042404350434043504400430043B044C043D043E043500200433043E044104430434043004400441044204320435043D043D043E04350020043004320442043E043D043E043C043D043E04350020043E0431044004300437043E0432043004420435043B044C043D043E043500200443044704400435043604340435043D04380435"), "center"
    Para U("0432044B0441044804350433043E0020043E0431044004300437043E04320430043D0438044F"), "center"
    Para U("00AB042304400430043B044C0441043A043804390020044404350434043504400430043B044C043D044B043900200443043D04380432043504400441043804420435044200200438043C0435043D04380020043F043504400432043E0433043E0020041F044004350437043804340435043D0442043000200420043E044104410438043800200411002E041D002E0415043B044C04460438043D043000BB"), "center"

    Para U("04230422041204150420041604140410042E"), "right", False, 36
    Para U("04200443043A043E0432043E0434043804420435043B044C0020043E0431044004300437043E0432043004420435043B044C043D043E04390020043F0440043E043304400430043C043C044B"), "right"
    Para "______________ " & FieldValue(ws, U("04400443043A043E0432043E0434043804420435043B044C0020043E0431044004300437043E0432043004420435043B044C043D043E0439")), "right"
    Para U("00AB005F005F005F00BB0020005F005F005F005F005F005F005F005F005F005F005F005F005F005F005F005F002000320030005F005F00200433002E"), "right"

    Para U("0418041D0414041804120418041404230410041B042C041D042B041900200423042704150411041D042B04190020041F041B0410041D0020041C0410041304180421042204200410041D04220410"), "center", False, 36
    Emit ParaXml(RunXml("______________ ") & RunXml(fio, False, True) & RunXml(" ______________"), "center")

    Para U("041E0431044904380435002004410432043504340435043D0438044F"), "center", True, 30, 12, False, True

    Dim labels As Variant, prefixes As Variant, widths As Variant, i As Long
    labels = Array(U("0418043D044104420438044204430442"), _
        U("041A043004440435043404400430002F04140435043F0430044004420430043C0435043D0442"), _
        U("041D0430043F044004300432043B0435043D043804350020043F043E04340433043E0442043E0432043A0438"), _
        U("041E0431044004300437043E0432043004420435043B044C043D0430044F0020043F0440043E043304400430043C043C0430"), _
        U("041D043004430447043D044B0439002004400443043A043E0432043E0434043804420435043B044C"), _
        U("041D0430043F044004300432043B0435043D043804350020043D043004430447043D043E002D043804410441043B04350434043E0432043004420435043B044C0441043A043E0439002004340435044F04420435043B044C043D043E04410442043800200028044004300431043E0442044B00290020043C0430043304380441044204400430043D04420430"), _
        U("04220435043C043000200432044B043F04430441043A043D043E04390020043A04320430043B043804440438043A043004460438043E043D043D043E04390020044004300431043E0442044B00200028043C04300433043804410442043504400441043A043E04390020043404380441044104350440044204300446043804380029"), _
        U("04210440043E043A0020043F0440043504340441044204300432043B0435043D0438044F00200412041A04200020043A0020043704300449043804420435"))
    prefixes = Array(U("0438043D044104420438044204430442"), U("043A043004440435043404400430"), U("043D0430043F044004300432043B0435043D043804350020043F043E04340433043E0442043E0432043A0438"), U("043E0431044004300437043E0432043004420435043B044C043D0430044F0020043F0440043E043304400430043C043C0430"), U("043D043004430447043D044B0439002004400443043A043E0432043E0434043804420435043B044C"), U("043D0430043F044004300432043B0435043D043804350020043D043004430447043D043E"), U("04420435043C043000200432044B043F04430441043A043D043E0439"), U("04410440043E043A0020043F0440043504340441044204300432043B0435043D0438044F"))
    widths = Array(6, 11.5)
    TableStart widths
    For i = LBound(labels) To UBound(labels)
        TableRow widths, Array(labels(i), FieldValue(ws, prefixes(i))), Repeat("left", 2), False, 0.8, BODY_SZ
    Next i
    TableEnd

    Para CStr(firstYear), "center", True, 60
End Sub

Private Sub WriteSemester(sem As Variant, ByVal isFirst As Boolean, ByVal firstYear As Long)
    Dim n As Long, acadStart As Long, mandatory As Collection, elective As Collection, practice As Collection
    Dim beforePt As Long
    n = sem(0)
    Set mandatory = sem(2)
    Set elective = sem(3)
    Set practice = sem(4)
    acadStart = SemesterStart(sem, firstYear)
    If Not isFirst Then beforePt = 24

    Emit ParaXml(RunXml(n & U("002004410435043C0435044104420440"), True) & RunXml(U("0020043E0431044304470435043D0438044F002C0020") & acadStart & " / " & (acadStart + 1) & U("002004330433002E")), "center", beforePt, 12, isFirst, True)

    Dim section As Long, subsection As Long
    If mandatory.Count + elective.Count > 0 Then
        section = section + 1
        Para section & U("002E0020041E0431044004300437043E0432043004420435043B044C043D0430044F00200447043004410442044C0020043F0440043E043304400430043C043C044B0020043F043E04340433043E0442043E0432043A0438"), "left", False, 0, 0, False, True
        If mandatory.Count > 0 Then
            subsection = subsection + 1
            Para section & "." & subsection & U("002E0020041E0431044F0437043004420435043B044C043D0430044F00200447043004410442044C0020043200200441043E043E0442043204350442044104420432043804380020044100200443044704350431043D044B043C0020043F043B0430043D043E043C"), "left", False, 0, 0, False, True
            WriteSubjects mandatory
        End If
        If elective.Count > 0 Then
            subsection = subsection + 1
            Para section & "." & subsection & U("002E002004140438044104460438043F043B0438043D044B002004380020043A044304400441044B0020043F043E00200432044B0431043E0440044300200438002004440430043A0443043B044C04420430044204380432044B"), "left", False, 10, 0, False, True
            WriteSubjects elective
        End If
    End If

    If practice.Count > 0 Then
        section = section + 1
        Para section & U("002E0020041D043004430447043D043E002D043804410441043B04350434043E0432043004420435043B044C0441043A0430044F002004340435044F04420435043B044C043D043E04410442044C00200028044004300431043E0442043000290020043C0430043304380441044204400430043D044204300020043800200440043504370443043B044C044204300442044B0020043E0431044304470435043D0438044F"), "left", False, 10, 0, False, True
        WritePractice practice
    End If
End Sub

Private Sub WriteSubjects(items As Collection)
    Dim widths As Variant, i As Long, it As Variant
    widths = Array(1.1, 5.6, 2.4, 2.2, 3.1, 3.1)
    TableStart widths
    TableRow widths, Array(U("21160020043F002F043F"), U("041D04300438043C0435043D043E04320430043D04380435002004340438044104460438043F043B0438043D002C0020043F04400430043A04420438043A"), U("041E0431044A0435043C002004300443043404380442002E0020044004300431043E0442044B002C0020044704300441"), U("041E0431044A0435043C002000280437043504420029"), U("0424043E0440043C043000200430044204420435044104420430044604380438"), U("041E04460435043D043A043000200432044B043F043E043B043D0435043D0438044F")), Repeat("center", 6), True, 1.6
    For i = 1 To items.Count
        it = items(i)
        TableRow widths, Array(i, it(1), it(2), ZeText(it(6), it(3)), it(4), it(5)), Array("center", "left", "center", "center", "center", "center"), False, 1
    Next i
    TableEnd
End Sub

Private Sub WritePractice(items As Collection)
    Dim widths As Variant, i As Long, it As Variant
    widths = Array(0.9, 3.4, 2.4, 2.3, 1.5, 2.3, 2.3, 2.4)
    TableStart widths
    TableRow widths, Array(U("21160020043F002F043F"), U("0412043804340020043D043004430447043D043E002D043804410441043B04350434043E0432043004420435043B044C0441043A043E0439002004340435044F04420435043B044C043D043E04410442043800200028044004300431043E0442044B0029"), U("04210440043E043A043800200432044B043F043E043B043D0435043D0438044F"), U("0420043504370443043B044C044204300442044B0020043E0431044304470435043D0438044F"), U("041E0431044A0435043C002000280437043504420029"), U("0424043E0440043C04300020043E0442044704350442043D043E044104420438"), U("04210440043E043A043800200430044204420435044104420430044604380438"), U("041E0442043C04350442043A04300020043E00200432044B043F043E043B043D0435043D04380438002F0020043A043E044004400435043A044204380440043E0432043A04350020044004300431043E0442044B")), Repeat("center", 8), True, 1.6
    For i = 1 To items.Count
        it = items(i)
        TableRow widths, Array(i, it(1), it(2), it(3), ZeText(it(7), it(4)), it(5), it(6), ""), Array("center", "left", "center", "center", "center", "center", "center", "center"), False, 1.4
    Next i
    TableEnd
End Sub

Private Function SumZe(ByVal items As Collection, ByVal zeIndex As Long) As Double
    Dim i As Long
    For i = 1 To items.Count
        SumZe = SumZe + items(i)(zeIndex)
    Next i
End Function

Private Sub WriteTotals(sems As Collection)
    Dim widths As Variant, i As Long, sem As Variant, b As Double, v As Double, p As Double, total As Double
    Para U("04180442043E0433043E0432044B04390020044004300441044704510442002004370430044704510442043D044B04450020043504340438043D04380446"), "left", False, 18, 0, False, True
    widths = Array(2.6, 3.7, 3.7, 4.9, 2.6)
    TableStart widths
    TableRow widths, Array(U("21160020043F002F043F"), U("04110031002E04110020041E0431044F0437043004420435043B044C043D0430044F00200447043004410442044C"), U("04110031002E0412002E041204120020041F043E00200432044B0431043E04400443002004410442044304340435043D04420430"), U("041100320020041F04400430043A04420438043A04300020002600200411003300200413043E044104430434043004400441044204320435043D043D0430044F002004380442043E0433043E04320430044F0020043004420442043504410442043004460438044F"), U("0412044104350433043E")), Repeat("left", 5), True, 1.2
    For i = 1 To sems.Count
        sem = sems(i)
        b = SumZe(sem(2), 3)
        v = SumZe(sem(3), 3)
        p = SumZe(sem(4), 4)
        total = total + b + v + p
        TableRow widths, Array(sem(0) & U("002004410435043C0435044104420440"), NumText(b), NumText(v), NumText(p), NumText(b + v + p)), Repeat("left", 5), False, 0.8
    Next i
    Emit "<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val=""" & Tw(0.8) & """ w:hRule=""atLeast""/></w:trPr>"
    Emit "<w:tc><w:tcPr><w:tcW w:w=""" & (Tw(2.6) + Tw(3.7) + Tw(3.7) + Tw(4.9)) & """ w:type=""dxa""/><w:gridSpan w:val=""4""/><w:vAlign w:val=""center""/></w:tcPr>"
    Emit ParaXml(RunXml(U("04180442043E0433043E003A"), True, False, TABLE_SZ), "right") & "</w:tc>"
    Emit "<w:tc><w:tcPr><w:tcW w:w=""" & Tw(2.6) & """ w:type=""dxa""/><w:vAlign w:val=""center""/></w:tcPr>"
    Emit ParaXml(RunXml(NumText(total), False, False, TABLE_SZ), "left") & "</w:tc></w:tr>"
    TableEnd
End Sub

Private Function ContentTypesXml() As String
    ContentTypesXml = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" & _
        "<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">" & _
        "<Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>" & _
        "<Default Extension=""xml"" ContentType=""application/xml""/>" & _
        "<Override PartName=""/word/document.xml"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml""/>" & _
        "<Override PartName=""/word/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml""/>" & _
        "</Types>"
End Function

Private Function RootRelsXml() As String
    RootRelsXml = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" & _
        "<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">" & _
        "<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""word/document.xml""/>" & _
        "</Relationships>"
End Function

Private Function DocumentRelsXml() As String
    DocumentRelsXml = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" & _
        "<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">" & _
        "<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/>" & _
        "</Relationships>"
End Function

Private Function StylesXml() As String
    StylesXml = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" & _
        "<w:styles xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">" & _
        "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=""Times New Roman"" w:hAnsi=""Times New Roman"" w:eastAsia=""Times New Roman"" w:cs=""Times New Roman""/>" & _
        "<w:sz w:val=""24""/><w:szCs w:val=""24""/><w:lang w:val=""ru-RU"" w:eastAsia=""en-US"" w:bidi=""ar-SA""/></w:rPr></w:rPrDefault>" & _
        "<w:pPrDefault><w:pPr><w:spacing w:after=""0"" w:line=""240"" w:lineRule=""auto""/></w:pPr></w:pPrDefault></w:docDefaults>" & _
        "<w:style w:type=""paragraph"" w:default=""1"" w:styleId=""Normal""><w:name w:val=""Normal""/><w:qFormat/></w:style>" & _
        "<w:style w:type=""table"" w:default=""1"" w:styleId=""TableNormal""><w:name w:val=""Normal Table""/><w:uiPriority w:val=""99""/><w:semiHidden/>" & _
        "<w:tblPr><w:tblInd w:w=""0"" w:type=""dxa""/><w:tblCellMar><w:top w:w=""0"" w:type=""dxa""/><w:left w:w=""108"" w:type=""dxa""/>" & _
        "<w:bottom w:w=""0"" w:type=""dxa""/><w:right w:w=""108"" w:type=""dxa""/></w:tblCellMar></w:tblPr></w:style>" & _
        "</w:styles>"
End Function

Private Function Utf8(ByVal s As String) As Variant
    Dim bytesOut() As Byte, n As Long, i As Long, c As Long, c2 As Long
    If Len(s) = 0 Then
        ReDim bytesOut(0 To 0)
        Utf8 = bytesOut
        Exit Function
    End If
    ReDim bytesOut(0 To Len(s) * 4)
    i = 1
    Do While i <= Len(s)
        c = AscW(Mid(s, i, 1)) And 65535
        If c >= 55296 And c <= 56319 And i < Len(s) Then
            c2 = AscW(Mid(s, i + 1, 1)) And 65535
            If c2 >= 56320 And c2 <= 57343 Then
                c = 65536 + (c - 55296) * 1024 + (c2 - 56320)
                i = i + 1
            End If
        End If
        If c < 128 Then
            bytesOut(n) = c
            n = n + 1
        ElseIf c < 2048 Then
            bytesOut(n) = 192 Or (c \ 64)
            bytesOut(n + 1) = 128 Or (c And 63)
            n = n + 2
        ElseIf c < 65536 Then
            bytesOut(n) = 224 Or (c \ 4096)
            bytesOut(n + 1) = 128 Or ((c \ 64) And 63)
            bytesOut(n + 2) = 128 Or (c And 63)
            n = n + 3
        Else
            bytesOut(n) = 240 Or (c \ 262144)
            bytesOut(n + 1) = 128 Or ((c \ 4096) And 63)
            bytesOut(n + 2) = 128 Or ((c \ 64) And 63)
            bytesOut(n + 3) = 128 Or (c And 63)
            n = n + 4
        End If
        i = i + 1
    Loop
    ReDim Preserve bytesOut(0 To n - 1)
    Utf8 = bytesOut
End Function

Private Function Shr(ByVal v As Long, ByVal bits As Long) As Long
    If v >= 0 Then
        Shr = v \ CLng(2 ^ bits)
    Else
        Shr = ((v And 2147483647) \ CLng(2 ^ bits)) Or CLng(2 ^ (31 - bits))
    End If
End Function

Private Sub InitCrc()
    Dim n As Long, k As Long, c As Long
    For n = 0 To 255
        c = n
        For k = 1 To 8
            If c And 1 Then
                c = Shr(c, 1) Xor -306674912
            Else
                c = Shr(c, 1)
            End If
        Next k
        crcTable(n) = c
    Next n
    crcReady = True
End Sub

Private Function Crc32(data() As Byte) As Long
    Dim i As Long, c As Long
    If Not crcReady Then InitCrc
    c = -1
    For i = LBound(data) To UBound(data)
        c = Shr(c, 8) Xor crcTable((c Xor data(i)) And 255)
    Next i
    Crc32 = c Xor -1
End Function

Private Sub PutU16(bytesOut() As Byte, pos As Long, ByVal v As Long)
    bytesOut(pos) = v And 255
    bytesOut(pos + 1) = (v \ 256) And 255
    pos = pos + 2
End Sub

Private Sub PutU32(bytesOut() As Byte, pos As Long, ByVal v As Long)
    bytesOut(pos) = v And 255
    bytesOut(pos + 1) = Shr(v, 8) And 255
    bytesOut(pos + 2) = Shr(v, 16) And 255
    bytesOut(pos + 3) = Shr(v, 24) And 255
    pos = pos + 4
End Sub

Private Sub PutBytes(bytesOut() As Byte, pos As Long, data() As Byte)
    Dim i As Long
    For i = LBound(data) To UBound(data)
        bytesOut(pos) = data(i)
        pos = pos + 1
    Next i
End Sub

Private Function WriteZip(ByVal path As String, names() As String, contents() As String) As String
    Dim count As Long, i As Long, total As Long
    count = UBound(names) - LBound(names) + 1
    Dim nameBytes() As Variant, dataBytes() As Variant, crcs() As Long, offsets() As Long
    ReDim nameBytes(0 To count - 1)
    ReDim dataBytes(0 To count - 1)
    ReDim crcs(0 To count - 1)
    ReDim offsets(0 To count - 1)
    Dim nb() As Byte, db() As Byte
    For i = 0 To count - 1
        nb = Utf8(names(LBound(names) + i))
        db = Utf8(contents(LBound(contents) + i))
        nameBytes(i) = nb
        dataBytes(i) = db
        crcs(i) = Crc32(db)
        total = total + 30 + 2 * (UBound(nb) + 1) + (UBound(db) + 1) + 46
    Next i
    total = total + 22

    Dim bytesOut() As Byte, pos As Long, dosTime As Long, dosDate As Long, cdStart As Long, cdSize As Long, size As Long, nameLen As Long
    ReDim bytesOut(0 To total - 1)
    dosTime = CLng(Hour(Now)) * 2048 + CLng(Minute(Now)) * 32 + CLng(Second(Now)) \ 2
    dosDate = (CLng(Year(Now)) - 1980) * 512 + CLng(Month(Now)) * 32 + CLng(Day(Now))

    For i = 0 To count - 1
        nb = nameBytes(i)
        db = dataBytes(i)
        nameLen = UBound(nb) + 1
        size = UBound(db) + 1
        offsets(i) = pos
        PutU32 bytesOut, pos, 67324752
        PutU16 bytesOut, pos, 20
        PutU16 bytesOut, pos, 0
        PutU16 bytesOut, pos, 0
        PutU16 bytesOut, pos, dosTime
        PutU16 bytesOut, pos, dosDate
        PutU32 bytesOut, pos, crcs(i)
        PutU32 bytesOut, pos, size
        PutU32 bytesOut, pos, size
        PutU16 bytesOut, pos, nameLen
        PutU16 bytesOut, pos, 0
        PutBytes bytesOut, pos, nb
        PutBytes bytesOut, pos, db
    Next i

    cdStart = pos
    For i = 0 To count - 1
        nb = nameBytes(i)
        db = dataBytes(i)
        nameLen = UBound(nb) + 1
        size = UBound(db) + 1
        PutU32 bytesOut, pos, 33639248
        PutU16 bytesOut, pos, 20
        PutU16 bytesOut, pos, 20
        PutU16 bytesOut, pos, 0
        PutU16 bytesOut, pos, 0
        PutU16 bytesOut, pos, dosTime
        PutU16 bytesOut, pos, dosDate
        PutU32 bytesOut, pos, crcs(i)
        PutU32 bytesOut, pos, size
        PutU32 bytesOut, pos, size
        PutU16 bytesOut, pos, nameLen
        PutU16 bytesOut, pos, 0
        PutU16 bytesOut, pos, 0
        PutU16 bytesOut, pos, 0
        PutU16 bytesOut, pos, 0
        PutU32 bytesOut, pos, 0
        PutU32 bytesOut, pos, offsets(i)
        PutBytes bytesOut, pos, nb
    Next i
    cdSize = pos - cdStart

    PutU32 bytesOut, pos, 101010256
    PutU16 bytesOut, pos, 0
    PutU16 bytesOut, pos, 0
    PutU16 bytesOut, pos, count
    PutU16 bytesOut, pos, count
    PutU32 bytesOut, pos, cdSize
    PutU32 bytesOut, pos, cdStart
    PutU16 bytesOut, pos, 0

    WriteZip = WriteBytes(path, bytesOut)
End Function

Private Function FileExists(ByVal path As String) As Boolean
    On Error Resume Next
    FileExists = Len(Dir(path)) > 0
End Function

Private Function FolderExists(ByVal path As String) As Boolean
#If Mac Then
    FolderExists = True
    Exit Function
#End If
    Dim cut As Long, folder As String
    cut = InStrRev(path, "/")
    If InStrRev(path, "\") > cut Then cut = InStrRev(path, "\")
    FolderExists = True
    If cut <= 1 Then Exit Function
    folder = Left(path, cut - 1)
    On Error Resume Next
    FolderExists = Len(Dir(folder, vbDirectory)) > 0
    If Err.Number <> 0 Then FolderExists = True
End Function

Private Function WriteBytes(ByVal path As String, data() As Byte) As String
    Dim alt As String
    pending = data
    hasPending = True
    WriteBytes = WriteRaw(path, data)
    If WriteBytes = "" Then
        savedPath = path
        Exit Function
    End If
    alt = Left(path, Len(path) - Len(FileNamePart(path))) & AsciiText(FileNamePart(path))
    If alt <> path Then
        If WriteRaw(alt, data) = "" Then
            savedPath = alt
            WriteBytes = ""
        End If
    End If
End Function

#If Mac Then
Private Function RequestMacAccess(ByVal path As String) As Boolean
    Dim folder As String
    folder = Left(path, InStrRev(path, "/") - 1)
    On Error Resume Next
    RequestMacAccess = GrantAccessToMultipleFiles(Array(folder, path))
    If Err.Number <> 0 Then RequestMacAccess = False
End Function
#End If

Private Function WriteRaw(ByVal path As String, data() As Byte) As String
    Dim f As Integer
    If Not FolderExists(path) Then
        WriteRaw = U("041D04350020044304340430043B043E0441044C002004370430043F0438044104300442044C0020044404300439043B0020") & path & U("002E0020041F0430043F043A04300020043D043500200441044304490435044104420432044304350442002E")
        Exit Function
    End If
    If FileExists(path) Then
        On Error Resume Next
        Kill path
        If Err.Number <> 0 Then
            WriteRaw = U("041D04350020044304340430043B043E0441044C002004370430043C0435043D04380442044C0020044404300439043B0020") & path & U("002E00200412043E0437043C043E0436043D043E002C0020043E043D0020043E0442043A0440044B04420020043200200057006F00720064003A002004370430043A0440043E043904420435002004350433043E002004380020043F043E04320442043E0440043804420435002E")
            Exit Function
        End If
        On Error GoTo 0
    End If
    On Error GoTo CannotWrite
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, 1, data
    Close #f
    Exit Function
CannotWrite:
    WriteRaw = U("041D04350020044304340430043B043E0441044C002004370430043F0438044104300442044C0020044404300439043B0020") & path & U("002E0020041F0440043E043204350440044C04420435002C002004470442043E0020043F0430043F043A04300020044104430449043504410442043204430435044200200438002004320020043D043504510020043C043E0436043D043E00200441043E044504400430043D044F0442044C0020044404300439043B044B002E")
    On Error Resume Next
    Close #f
End Function

Private Function GenitiveFio(ByVal surname As String, ByVal firstName As String, ByVal patronymic As String) As String
    Dim female As Boolean, lp As String
    lp = LCase(patronymic)
    female = Right(lp, 2) = U("043D0430") Or Right(lp, 4) = U("043A044B0437044B")
    GenitiveFio = Trim(GenitiveSurname(surname, female) & " " & GenitiveName(firstName, female) & " " & GenitivePatronymic(patronymic))
End Function

Public Function TestGenitive(ByVal surname As String, ByVal firstName As String, ByVal patronymic As String) As String
    TestGenitive = GenitiveFio(surname, firstName, patronymic)
End Function

Private Function GenitiveSurname(ByVal s As String, ByVal female As Boolean) As String
    Dim l As String
    l = LCase(s)
    GenitiveSurname = s
    If s = "" Then Exit Function
    If female Then
        If Right(l, 2) = U("0430044F") Then
            GenitiveSurname = Left(s, Len(s) - 2) & U("043E0439")
        ElseIf Right(l, 3) = U("043E04320430") Or Right(l, 3) = U("043504320430") Or Right(l, 3) = U("045104320430") Or Right(l, 3) = U("0438043D0430") Or Right(l, 3) = U("044B043D0430") Then
            GenitiveSurname = Left(s, Len(s) - 1) & U("043E0439")
        End If
    Else
        If Right(l, 2) = U("04380439") Or Right(l, 2) = U("044B0439") Or Right(l, 2) = U("043E0439") Then
            GenitiveSurname = Left(s, Len(s) - 2) & U("043E0433043E")
        ElseIf Right(l, 2) = U("044B0445") Or Right(l, 2) = U("04380445") Or Right(l, 2) = U("043A043E") Then
        ElseIf Right(l, 1) = U("044C") Or Right(l, 1) = U("0439") Then
            GenitiveSurname = Left(s, Len(s) - 1) & U("044F")
        ElseIf InStr(1, U("0430043504510438043E0443044B044D044E044F"), Right(l, 1)) = 0 Then
            GenitiveSurname = s & U("0430")
        End If
    End If
End Function

Private Function GenitiveName(ByVal s As String, ByVal female As Boolean) As String
    Dim l As String, prev As String
    l = LCase(s)
    GenitiveName = s
    If Len(s) < 2 Then Exit Function
    Select Case l
        Case U("043F045104420440"), U("043F043504420440")
            GenitiveName = Left(s, 1) & U("0435044204400430")
            Exit Function
        Case U("043F043004320435043B")
            GenitiveName = Left(s, 1) & U("04300432043B0430")
            Exit Function
        Case U("043B04350432")
            GenitiveName = Left(s, 1) & U("044C04320430")
            Exit Function
        Case U("043B044E0431043E0432044C")
            GenitiveName = Left(s, 1) & U("044E0431043E04320438")
            Exit Function
    End Select
    If Right(l, 1) = U("044F") Then
        GenitiveName = Left(s, Len(s) - 1) & U("0438")
    ElseIf Right(l, 1) = U("0430") Then
        prev = Mid(l, Len(l) - 1, 1)
        If InStr(1, U("0433043A04450436044704480449"), prev) > 0 Then
            GenitiveName = Left(s, Len(s) - 1) & U("0438")
        Else
            GenitiveName = Left(s, Len(s) - 1) & U("044B")
        End If
    ElseIf female Then
    ElseIf Right(l, 1) = U("0439") Or Right(l, 1) = U("044C") Then
        GenitiveName = Left(s, Len(s) - 1) & U("044F")
    ElseIf InStr(1, U("043504510438043E0443044B044D044E"), Right(l, 1)) = 0 Then
        GenitiveName = s & U("0430")
    End If
End Function

Private Function GenitivePatronymic(ByVal s As String) As String
    Dim l As String
    l = LCase(s)
    GenitivePatronymic = s
    If Right(l, 2) = U("043D0430") Then
        GenitivePatronymic = Left(s, Len(s) - 1) & U("044B")
    ElseIf Right(l, 2) = U("04380447") Then
        GenitivePatronymic = s & U("0430")
    End If
End Function

Private Function U(ByVal h As String) As String
    Dim i As Long, s As String
    For i = 1 To Len(h) Step 4
        s = s & ChrW(Val("&H" & Mid(h, i, 4)))
    Next i
    U = s
End Function
