Attribute VB_Name = "IntegrationTool"
Option Explicit

' One fixed macro for every project. Nothing here is specific to a client or a framework:
' which cells to read, and where each value goes, comes from the very hidden Config sheet
' that integration.py writes. After editing this file run macro/build_vba.py.

Private Const SH_DASH As String = "Dashboard"
Private Const SH_PEOPLE As String = "Participant Details"
Private Const SH_OUT As String = "Integration"
Private Const SH_LOG As String = "File Check"
Private Const SH_SUM As String = "Summary"
Private Const SH_CFG As String = "Config"
Private Const SH_DI As String = "Detailed Integration"

Private Const CELL_FOLDER As String = "C5"
Private Const CELL_MSG As String = "B14"
Private Const ROW_COUNTS As Long = 12
Private Const OUT_FIRST As Long = 3
Private Const CFG_FIRST As Long = 3

' Summary page: the group table and the competency table start on these rows
Private Const SUM_GROUPS As Long = 11
Private Const SUM_COMPS As Long = 18
Private Const COMP_BLOCK As String = "Competency rating"
' how many standard deviations from the group's average mark the top and bottom groups,
' when Config asks for that; otherwise Config gives two fixed cut-offs
Private Const SD_CUT As Double = 1
Private Const G_TOP As Long = 1
Private Const G_MID As Long = 2
Private Const G_LOW As Long = 3
Private Const G_NONE As Long = 4

Private Const ST_READY As Long = 0
Private Const ST_FIX As Long = 1
Private Const ST_UNUSED As Long = 2
Private Const ST_IGNORED As Long = 3
Private Const ST_UNREAD As Long = -1
Private Const READ_TRIES As Long = 3

' --- configuration ---
Private cfgBuild As String
Private cfgNameCell As String
Private cfgEmailCell As String
Private cfgAssessorCell As String
Private cfgEmailHeading As String
Private cfgHasClient As Boolean
Private nId As Long
Private idKind() As String
Private idHeading() As String
Private nFld As Long
Private fldCol() As Long
Private fldSheet() As String
Private fldAddr() As String
Private fldMode() As String
Private fldKind() As String
Private fldReq() As Boolean
Private fldBlock() As String
Private fldLabel() As String
Private nAnc As Long
Private ancSheet() As String
Private ancAddr() As String
Private ancText() As String

' --- scoresheets read ---
Private nRec As Long
Private recPath() As String
Private recName() As String
Private recEmail() As String
Private recAssessor() As String
Private recStatus() As Long
Private recNote() As String
Private recClient() As Long
Private recVals() As Variant
Private recScore() As Double
Private recGroup() As Long

' --- the group's own spread ---
Private nScored As Long
Private sumMean As Double
Private sumSd As Double
Private sumMin As Double
Private sumMax As Double
Private cutFixed As Boolean
Private cutHigh As Double
Private cutLow As Double

' --- client list ---
Private nPpl As Long
Private pplRow() As Long
Private pplEmail() As String
Private pplSeen() As Boolean
Private pplNoEmail As Long
Private idSrcCol() As Long
Private emailSrcCol As Long
Private clientProblem As String

Private lastMessage As String

' ------------------------------------------------------------------ buttons

Public Sub SelectFolder()
    Dim dlg As Object, p As String
    Set dlg = Application.FileDialog(4)
    dlg.Title = "Select the folder that holds the completed scoresheets"
    dlg.AllowMultiSelect = False
    If dlg.Show <> -1 Then Exit Sub
    p = CStr(dlg.SelectedItems(1))
    If LCase(Left(p, 4)) = "http" Then
        MsgBox "That is an online SharePoint or OneDrive address. Sync the folder to this " & _
               "computer first, then select the synced copy.", vbExclamation, "Select folder"
        Exit Sub
    End If
    SetDash CELL_FOLDER, p
    ResetCounts
    SetDash CELL_MSG, "Folder selected. Check files next."
End Sub

Public Sub CheckFiles()
    If ChosenFolder() = "" Then Exit Sub
    If RunIntegration(ChosenFolder(), False) Then
        ThisWorkbook.Worksheets(SH_LOG).Activate
        MsgBox lastMessage, vbInformation, "Check files"
    Else
        MsgBox lastMessage, vbExclamation, "Check files"
    End If
End Sub

Public Sub BuildIntegration()
    If ChosenFolder() = "" Then Exit Sub
    If RunIntegration(ChosenFolder(), True) Then
        ThisWorkbook.Worksheets(SH_OUT).Activate
        MsgBox lastMessage, vbInformation, "Build integration"
    Else
        MsgBox lastMessage, vbExclamation, "Build integration"
    End If
End Sub

Public Sub ExportForClient()
    Dim target As Variant, withText As Boolean, gaps As Long
    LoadConfig
    If LastOutRow() < OUT_FIRST Then
        MsgBox "Build the integration sheet first.", vbExclamation, "Export for client"
        Exit Sub
    End If
    ' the amber marks are taken off the client copy, so say so before a gap goes out unseen
    gaps = CLng(Val(CStr(ThisWorkbook.Worksheets(SH_DASH).Range("D" & ROW_COUNTS).Value)))
    If gaps > 0 Then
        If MsgBox(Plural(gaps, "participant") & " to fix (see File Check). In the " & _
                  "client copy, missing values are blank cells. Export anyway?", _
                  vbYesNo + vbExclamation + vbDefaultButton2, "Export for client") <> vbYes Then Exit Sub
    End If
    withText = (CfgValue("client_text") = "yes")
    target = Application.GetSaveAsFilename(CfgValue("export_name") & ".xlsx", _
                                           "Excel workbook (*.xlsx), *.xlsx", , "Save the client copy")
    If VarType(target) = vbBoolean Then Exit Sub
    If ExportTo(CStr(target), withText) Then
        MsgBox "Client copy saved:" & vbCrLf & CStr(target), vbInformation, "Export for client"
    Else
        MsgBox lastMessage, vbExclamation, "Export for client"
    End If
End Sub

Private Function ChosenFolder() As String
    ChosenFolder = Trim(CStr(ThisWorkbook.Worksheets(SH_DASH).Range(CELL_FOLDER).Value))
    If ChosenFolder = "" Then
        MsgBox "Select the scoresheets folder first.", vbExclamation, "Integration"
    End If
End Function

' ------------------------------------------------------------------ main run

Public Function RunIntegration(folderPath As String, doBuild As Boolean) As Boolean
    Dim files() As String, nFiles As Long, i As Long, t As Long, oldCalc As Variant
    Dim oldSec As Variant
    RunIntegration = False
    lastMessage = ""
    oldCalc = Application.Calculation
    On Error Resume Next
    oldSec = Application.AutomationSecurity
    Application.AutomationSecurity = 3
    On Error GoTo Failed

    LoadConfig
    LoadClientList
    If clientProblem <> "" Then
        lastMessage = clientProblem
        GoTo Finish
    End If

    ListFiles folderPath, files, nFiles
    If nFiles = 0 Then
        lastMessage = "No Excel files were found in that folder, or the folder can't be opened."
        GoTo Finish
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    nRec = nFiles
    ReDim recPath(1 To nRec)
    ReDim recName(1 To nRec)
    ReDim recEmail(1 To nRec)
    ReDim recAssessor(1 To nRec)
    ReDim recStatus(1 To nRec)
    ReDim recNote(1 To nRec)
    ReDim recClient(1 To nRec)
    ReDim recVals(1 To nRec)
    ReDim recScore(1 To nRec)
    ReDim recGroup(1 To nRec)
    For i = 1 To nFiles
        Application.StatusBar = "Reading scoresheet " & i & " of " & nFiles
        ' A file counts as unread until ReadOne has finished with it, so one that is cut
        ' short is tried again, and never passes for a complete scoresheet.
        For t = 1 To READ_TRIES
            recStatus(i) = ST_UNREAD
            recNote(i) = ""
            ReadOne i, files(i)
            If recStatus(i) <> ST_UNREAD Then Exit For
            CloseIfOpen files(i)
        Next t
        If recStatus(i) = ST_UNREAD Then
            recPath(i) = files(i)
            recStatus(i) = ST_UNUSED
            recNote(i) = "Could not be read to the end. Check files again, or open it to see what is wrong."
        End If
    Next i

    FindDuplicates
    MatchClients
    GroupParticipants
    WriteLog folderPath
    If doBuild Then
        WriteOutput
        WriteSummary
    End If
    WriteCounts doBuild
    RunIntegration = True
    GoTo Finish

Failed:
    lastMessage = "Stopped: " & Err.Description
    Resume Finish

Finish:
    On Error Resume Next
    Application.StatusBar = False
    Application.Calculation = oldCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If Not IsEmpty(oldSec) Then Application.AutomationSecurity = oldSec
    On Error GoTo 0
End Function

Private Sub ReadOne(i As Long, p As String)
    Dim wb As Object, di As Object, bid As String, k As Long, v As Variant
    Dim vals() As Variant, note As String, sheetName As String

    recPath(i) = p
    If IsOpenAlready(p) Then
        recStatus(i) = ST_UNUSED
        recNote(i) = "A file with this name is open in Excel. Close it and run again."
        Exit Sub
    End If

    Set wb = OpenQuietly(p)
    If wb Is Nothing Then
        recStatus(i) = ST_UNUSED
        recNote(i) = "Could not be opened (password protected, damaged or in use)."
        Exit Sub
    End If

    bid = BuildIdOf(wb)
    Set di = SheetOf(wb, SH_DI)
    If di Is Nothing Then
        If bid = "" Then
            recStatus(i) = ST_IGNORED
            recNote(i) = "Not a scoresheet - ignored."
        Else
            recStatus(i) = ST_UNUSED
            recNote(i) = "The Detailed Integration tab is missing or renamed."
        End If
        wb.Close False
        Exit Sub
    End If

    recName(i) = CleanText(di.Range(cfgNameCell).Value)
    recEmail(i) = CleanText(di.Range(cfgEmailCell).Value)
    recAssessor(i) = CleanText(di.Range(cfgAssessorCell).Value)

    If bid <> cfgBuild Then
        recStatus(i) = ST_UNUSED
        recNote(i) = "This scoresheet was built with a different configuration."
        wb.Close False
        Exit Sub
    End If

    note = MovedCells(wb)
    If note <> "" Then
        recStatus(i) = ST_UNUSED
        recNote(i) = note
        wb.Close False
        Exit Sub
    End If

    If recName(i) = "" And recEmail(i) = "" Then
        recStatus(i) = ST_UNUSED
        recNote(i) = "No participant name or email - the scoresheet looks blank."
        wb.Close False
        Exit Sub
    End If

    ReDim vals(1 To nFld)
    note = ReadValues(wb, vals)
    recVals(i) = vals
    If recEmail(i) = "" Then note = JoinNote("Participant email is blank", note)
    wb.Close False
    recNote(i) = note
    If note <> "" Then
        recStatus(i) = ST_FIX
    Else
        recStatus(i) = ST_READY
    End If
End Sub

' Reads every configured value and describes what is missing, grouped by block.
Private Function ReadValues(wb As Object, vals() As Variant) As String
    Dim k As Long, v As Variant, ws As Object, curSheet As String
    Dim block As String, miss As String, nMiss As Long, bad As String, out As String
    Dim blanks As Long, state As Long

    For k = 1 To nFld
        If fldBlock(k) <> block Then
            out = JoinNote(out, MissingText(block, miss, nMiss))
            block = fldBlock(k)
            miss = ""
            nMiss = 0
        End If
        If fldSheet(k) <> curSheet Then
            Set ws = SheetOf(wb, fldSheet(k))
            curSheet = fldSheet(k)
        End If

        blanks = 0
        If fldMode(k) = "avg" Then
            v = AverageOf(ws.Range(fldAddr(k)), blanks)
        Else
            v = ws.Range(fldAddr(k)).Value
        End If

        state = 0
        If IsError(v) Then
            state = 2
            v = Empty
        ElseIf IsEmpty(v) Then
            state = 1
        ElseIf Trim(CStr(v)) = "" Then
            state = 1
            v = Empty
        ElseIf fldKind(k) = "rating" Then
            If Not IsNumeric(v) Then
                state = 2
                v = Empty
            ElseIf CDbl(v) < 1 Or CDbl(v) > 5 Then
                state = 2
                v = Empty
            Else
                v = CDbl(v)
            End If
        End If
        If state = 0 And blanks > 0 Then state = 1

        If state = 1 And fldReq(k) Then
            nMiss = nMiss + 1
            If nMiss <= 4 Then
                If miss <> "" Then miss = miss & ", "
                miss = miss & fldLabel(k)
            End If
        ElseIf state = 2 Then
            If bad <> "" Then bad = bad & ", "
            If Len(bad) < 200 Then bad = bad & fldBlock(k) & " - " & fldLabel(k)
        End If
        vals(k) = v
    Next k
    out = JoinNote(out, MissingText(block, miss, nMiss))
    If bad <> "" Then out = JoinNote(out, "Not a valid 1-5 value: " & bad)
    ReadValues = out
End Function

Private Function MissingText(block As String, miss As String, nMiss As Long) As String
    MissingText = ""
    If nMiss = 0 Then Exit Function
    MissingText = block & " missing: " & miss
    If nMiss > 4 Then MissingText = MissingText & " and " & (nMiss - 4) & " more"
End Function

' Whole-number average, rounded half up like the scoresheet's own averages.
' Behaviours that are not rated are counted in blanks and left out of the average.
Private Function AverageOf(rng As Object, blanks As Long) As Variant
    Dim c As Object, v As Variant, total As Double, n As Long
    For Each c In rng.Cells
        v = c.Value
        If IsError(v) Then
            blanks = blanks + 1
        ElseIf IsEmpty(v) Then
            blanks = blanks + 1
        ElseIf Trim(CStr(v)) = "" Then
            blanks = blanks + 1
        ElseIf Not IsNumeric(v) Then
            blanks = blanks + 1
        Else
            total = total + CDbl(v)
            n = n + 1
        End If
    Next c
    If n = 0 Then
        AverageOf = Empty
    Else
        AverageOf = Int(total / n + 0.5)
    End If
End Function

' Every score is read from a fixed cell, so first confirm the labels are still where the
' app put them. If a row or column was inserted, the file is refused, not misread.
Private Function MovedCells(wb As Object) As String
    Dim k As Long, ws As Object, curSheet As String, v As Variant, ok As Boolean
    MovedCells = ""
    For k = 1 To nAnc
        If ancSheet(k) <> curSheet Then
            Set ws = SheetOf(wb, ancSheet(k))
            curSheet = ancSheet(k)
            If ws Is Nothing Then
                MovedCells = "The " & ancSheet(k) & " tab is missing or renamed."
                Exit Function
            End If
        End If
        v = ws.Range(ancAddr(k)).Value
        ok = False
        If Not IsError(v) Then ok = (CleanText(v) = CleanText(ancText(k)))
        If Not ok Then
            MovedCells = "The layout was changed: " & ancSheet(k) & " " & ancAddr(k) & _
                         " should read '" & Left(CleanText(ancText(k)), 60) & "'."
            Exit Function
        End If
    Next k
End Function

Private Sub FindDuplicates()
    Dim i As Long, j As Long, others As String, dup() As String
    ReDim dup(1 To nRec)
    For i = 1 To nRec
        If recStatus(i) <= ST_FIX And recEmail(i) <> "" Then
            others = ""
            For j = 1 To nRec
                If j <> i And recStatus(j) <= ST_FIX Then
                    If NormEmail(recEmail(j)) = NormEmail(recEmail(i)) Then
                        If others <> "" Then others = others & ", "
                        others = others & FileOf(recPath(j))
                    End If
                End If
            Next j
            dup(i) = others
        End If
    Next i
    For i = 1 To nRec
        If dup(i) <> "" Then
            recStatus(i) = ST_UNUSED
            recNote(i) = "Same participant email as " & dup(i) & ". Keep only one, then run again."
        End If
    Next i
End Sub

Private Sub MatchClients()
    Dim i As Long, j As Long, hits As Long, hitAt As Long
    For i = 1 To nRec
        recClient(i) = 0
    Next i
    If Not cfgHasClient Or nPpl = 0 Then Exit Sub
    For i = 1 To nRec
        If recEmail(i) <> "" Then
            hits = 0
            For j = 1 To nPpl
                If pplEmail(j) = NormEmail(recEmail(i)) Then
                    hits = hits + 1
                    hitAt = j
                    pplSeen(j) = True
                End If
            Next j
            If recStatus(i) <= ST_FIX Then
                If hits = 1 Then
                    recClient(i) = hitAt
                ElseIf hits = 0 Then
                    recStatus(i) = ST_FIX
                    recNote(i) = JoinNote("Email is not in Participant Details", recNote(i))
                Else
                    recStatus(i) = ST_FIX
                    recNote(i) = JoinNote("Email appears more than once in Participant Details", recNote(i))
                End If
            End If
        End If
    Next i
End Sub

' ------------------------------------------------------------------ writing

Private Sub WriteOutput()
    Dim ws As Object, r As Long, j As Long, i As Long, last As Long, nCols As Long
    Set ws = ThisWorkbook.Worksheets(SH_OUT)
    last = LastOutRow()
    If last >= OUT_FIRST Then ws.Rows(OUT_FIRST & ":" & last).Delete
    nCols = OutCols()
    r = OUT_FIRST
    ' client list order first, then anyone who is not on it
    For j = 1 To nPpl
        For i = 1 To nRec
            If recStatus(i) <= ST_FIX And recClient(i) = j Then
                WriteRow ws, r, i
                r = r + 1
            End If
        Next i
    Next j
    For i = 1 To nRec
        If recStatus(i) <= ST_FIX And recClient(i) = 0 Then
            WriteRow ws, r, i
            r = r + 1
        End If
    Next i
    If r > OUT_FIRST Then
        DrawGrid ws.Range(ws.Cells(OUT_FIRST, 1), ws.Cells(r - 1, nCols))
        With ws.Range(ws.Cells(OUT_FIRST, 1), ws.Cells(r - 1, nCols))
            .Font.Name = "Montserrat"
            .Font.Size = 9
            .VerticalAlignment = xlTop
        End With
    End If
End Sub

Private Sub WriteRow(ws As Object, r As Long, i As Long)
    Dim k As Long, src As Object, vals As Variant, c As Object
    For k = 1 To nId
        Set c = ws.Cells(r, k)
        If idKind(k) = "name" Then
            PutValue c, recName(i)
        ElseIf idKind(k) = "email" Then
            PutValue c, recEmail(i)
        ElseIf recClient(i) > 0 Then
            Set src = ThisWorkbook.Worksheets(SH_PEOPLE).Cells(pplRow(recClient(i)), idSrcCol(k))
            If Not IsError(src.Value) Then
                If VarType(src.Value) = vbString Then
                    PutValue c, src.Value
                ElseIf Not IsEmpty(src.Value) Then
                    c.NumberFormat = src.NumberFormat
                    c.Value = src.Value
                End If
            End If
        ElseIf Norm(idHeading(k)) = Norm(cfgEmailHeading) Then
            PutValue c, recEmail(i)
            If nPpl > 0 Then c.Interior.Color = RGB(255, 235, 156)
        End If
    Next k
    vals = recVals(i)
    For k = 1 To nFld
        If fldCol(k) > 0 Then
            Set c = ws.Cells(r, fldCol(k))
            If IsEmpty(vals(k)) Then
                If fldReq(k) Then c.Interior.Color = RGB(255, 235, 156)
            Else
                PutValue c, vals(k)
            End If
            If fldKind(k) = "rating" Then
                c.HorizontalAlignment = xlCenter
            Else
                c.WrapText = True
            End If
        End If
    Next k
End Sub

' Text goes in as text: employee ID 00123 keeps its zeros, and a comment that starts with
' "-" or "=" is not taken for a formula.
Private Sub PutValue(c As Object, v As Variant)
    If VarType(v) = vbString Then
        If Len(v) <= 255 Then
            c.NumberFormat = "@"
            c.Value = v
        ElseIf InStr("=+-@", Left(v, 1)) > 0 Then
            c.Value = "'" & v
        Else
            c.Value = v
        End If
    Else
        c.Value = v
    End If
End Sub

' Overall score = the plain average of a participant's competency ratings. It is split in
' three, either by the group's own average and standard deviation (at or beyond the cut on
' both sides) or by fixed cut-offs (top: at or above the higher; bottom: below the lower). Anyone with a rating missing is
' left out of that sum, because their average would not be comparable.
Private Sub GroupParticipants()
    Dim i As Long, k As Long, n As Long, gap As Boolean, total As Double, vals As Variant
    Dim sq As Double
    nScored = 0
    sumMean = 0
    sumSd = 0
    For i = 1 To nRec
        recGroup(i) = 0
        If recStatus(i) <= ST_FIX Then
            vals = recVals(i)
            n = 0
            total = 0
            gap = False
            For k = 1 To nFld
                If fldBlock(k) = COMP_BLOCK Then
                    If IsEmpty(vals(k)) Then
                        gap = True
                    Else
                        total = total + vals(k)
                        n = n + 1
                    End If
                End If
            Next k
            If gap Or n = 0 Then
                recGroup(i) = G_NONE
            Else
                recGroup(i) = G_MID
                recScore(i) = total / n
                If nScored = 0 Or recScore(i) < sumMin Then sumMin = recScore(i)
                If nScored = 0 Or recScore(i) > sumMax Then sumMax = recScore(i)
                nScored = nScored + 1
                sumMean = sumMean + recScore(i)
            End If
        End If
    Next i
    If nScored = 0 Then Exit Sub
    sumMean = sumMean / nScored
    For i = 1 To nRec
        If recGroup(i) = G_MID Then sq = sq + (recScore(i) - sumMean) ^ 2
    Next i
    sumSd = Sqr(sq / nScored)
    cutFixed = (CfgValue("cut_mode") <> "sd")
    If cutFixed Then
        ' Val reads a full stop as the decimal point whatever the computer's region
        cutHigh = Val(CfgValue("cut_high"))
        cutLow = Val(CfgValue("cut_low"))
    Else
        cutHigh = sumMean + SD_CUT * sumSd
        cutLow = sumMean - SD_CUT * sumSd
    End If
    If Not CanSplit() Then Exit Sub
    For i = 1 To nRec
        If recGroup(i) = G_MID Then
            If recScore(i) >= cutHigh - 0.000001 Then
                recGroup(i) = G_TOP
            ElseIf cutFixed Then
                If recScore(i) < cutLow - 0.000001 Then recGroup(i) = G_LOW
            ElseIf recScore(i) <= cutLow + 0.000001 Then
                recGroup(i) = G_LOW
            End If
        End If
    Next i
End Sub

' Fixed cut-offs suit any group. For a standard deviation, fewer than three people or
' identical scores leave no spread to split on.
Private Function CanSplit() As Boolean
    CanSplit = cutFixed Or (nScored >= 3 And sumSd > 0.0001)
End Function

Private Function GroupName(g As Long) As String
    If g >= G_TOP And g <= G_NONE Then
        GroupName = CStr(ThisWorkbook.Worksheets(SH_SUM).Range("B" & (SUM_GROUPS + g - 1)).Value)
    End If
End Function

Private Sub WriteSummary()
    Dim ws As Object, i As Long, k As Long, g As Long, r As Long, n(1 To 4) As Long
    Dim total As Double, cnt As Long, everyone As Long, vals As Variant
    Set ws = ThisWorkbook.Worksheets(SH_SUM)
    For i = 1 To nRec
        If recGroup(i) > 0 Then
            n(recGroup(i)) = n(recGroup(i)) + 1
            everyone = everyone + 1
        End If
    Next i
    ws.Range("B7").Value = everyone
    If nScored > 0 Then
        ws.Range("F7").Value = Format(sumMean, "0.0") & "   (" & Format(sumMin, "0.0") & _
                               " to " & Format(sumMax, "0.0") & ")"
    Else
        ws.Range("F7").Value = ""
    End If
    For g = G_TOP To G_NONE
        r = SUM_GROUPS + g - 1
        ws.Range("D" & r).Value = n(g)
        If everyone > 0 Then ws.Range("E" & r).Value = n(g) / everyone
        ws.Range("F" & r).Value = ws.Range("E" & r).Value
    Next g
    If CanSplit() Then
        ws.Range("C" & (SUM_GROUPS)).Value = Format(cutHigh, "0.00") & " and above"
        ws.Range("C" & (SUM_GROUPS + 1)).Value = "Between the two"
        ws.Range("C" & (SUM_GROUPS + 2)).Value = IIf(cutFixed, "Below " & Format(cutLow, "0.00"), _
                                                     Format(cutLow, "0.00") & " and below")
    Else
        ws.Range("C" & (SUM_GROUPS)).Value = "-"
        ws.Range("C" & (SUM_GROUPS + 1)).Value = "All scores"
        ws.Range("C" & (SUM_GROUPS + 2)).Value = "-"
    End If
    ws.Rows(SUM_GROUPS + 3).Hidden = (n(G_NONE) = 0)

    r = SUM_COMPS
    For k = 1 To nFld
        If fldBlock(k) = COMP_BLOCK Then
            total = 0
            cnt = 0
            For i = 1 To nRec
                If recGroup(i) > 0 Then
                    vals = recVals(i)
                    If Not IsEmpty(vals(k)) Then
                        total = total + vals(k)
                        cnt = cnt + 1
                    End If
                End If
            Next i
            If cnt > 0 Then
                ws.Range("C" & r).Value = Int(total / cnt * 10 + 0.5) / 10
            Else
                ws.Range("C" & r).Value = ""
            End If
            ws.Range("F" & r).Value = ws.Range("C" & r).Value
            r = r + 1
        End If
    Next k
End Sub

Private Sub WriteLog(folderPath As String)
    Dim ws As Object, r As Long, pass As Long, i As Long, j As Long, last As Long
    Dim label As String, colour As Long, order As Variant
    Set ws = ThisWorkbook.Worksheets(SH_LOG)
    last = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If last >= 2 Then ws.Rows("2:" & last).Delete
    r = 2
    order = Array(ST_UNUSED, ST_FIX, ST_READY, ST_IGNORED)
    For pass = 0 To 3
        For i = 1 To nRec
            If recStatus(i) = order(pass) Then
                label = StatusText(recStatus(i))
                colour = StatusColour(recStatus(i))
                LogRow ws, r, ShortPath(recPath(i), folderPath), recName(i), recEmail(i), _
                       recAssessor(i), label, recNote(i), colour, i
                r = r + 1
            End If
        Next i
        If pass = 1 Then
            For j = 1 To nPpl
                If Not pplSeen(j) Then
                    LogRow ws, r, "", PersonName(j), pplEmail(j), "", "No scoresheet yet", _
                           "In Participant Details, but no scoresheet has this email.", RGB(217, 225, 242), 0
                    r = r + 1
                End If
            Next j
        End If
    Next pass
    If r > 2 Then ws.Rows("2:" & (r - 1)).AutoFit
End Sub

Private Sub LogRow(ws As Object, r As Long, f As String, nm As String, em As String, _
                   asr As String, st As String, note As String, colour As Long, i As Long)
    PutValue ws.Cells(r, 1), f
    PutValue ws.Cells(r, 2), nm
    PutValue ws.Cells(r, 3), em
    PutValue ws.Cells(r, 4), asr
    PutValue ws.Cells(r, 5), st
    PutValue ws.Cells(r, 6), note
    ws.Cells(r, 5).Interior.Color = colour
    If i > 0 Then
        If recGroup(i) > 0 Then PutValue ws.Cells(r, 8), GroupName(recGroup(i))
        If recGroup(i) > 0 And recGroup(i) < G_NONE Then
            ws.Cells(r, 7).NumberFormat = "0.00"
            ws.Cells(r, 7).Value = recScore(i)
            ws.Cells(r, 7).HorizontalAlignment = xlCenter
        End If
    End If
    With ws.Range(ws.Cells(r, 1), ws.Cells(r, 8))
        .Font.Name = "Montserrat"
        .Font.Size = 9
        .WrapText = True
        .VerticalAlignment = xlTop
    End With
    DrawGrid ws.Range(ws.Cells(r, 1), ws.Cells(r, 8))
End Sub

' Light grey lines round every cell. A single row or column has no inside lines to set.
Private Sub DrawGrid(rng As Object)
    Dim edge As Variant
    On Error Resume Next
    For Each edge In Array(7, 8, 9, 10, 11, 12)
        rng.Borders(edge).LineStyle = xlContinuous
        rng.Borders(edge).Weight = xlThin
        rng.Borders(edge).Color = RGB(191, 191, 191)
    Next edge
    On Error GoTo 0
End Sub

Private Function StatusText(s As Long) As String
    Select Case s
        Case ST_READY: StatusText = "Ready"
        Case ST_FIX: StatusText = "Needs attention"
        Case ST_UNUSED: StatusText = "Not used"
        Case Else: StatusText = "Ignored"
    End Select
End Function

Private Function StatusColour(s As Long) As Long
    Select Case s
        Case ST_READY: StatusColour = RGB(198, 239, 206)
        Case ST_FIX: StatusColour = RGB(255, 235, 156)
        Case ST_UNUSED: StatusColour = RGB(255, 199, 206)
        Case Else: StatusColour = RGB(242, 242, 242)
    End Select
End Function

Private Sub WriteCounts(doBuild As Boolean)
    Dim n(0 To 3) As Long, i As Long, j As Long, waiting As Long, msg As String
    For i = 1 To nRec
        n(recStatus(i)) = n(recStatus(i)) + 1
    Next i
    For j = 1 To nPpl
        If Not pplSeen(j) Then waiting = waiting + 1
    Next j
    SetDash "B" & ROW_COUNTS, n(0) + n(1) + n(2)
    SetDash "C" & ROW_COUNTS, n(0)
    SetDash "D" & ROW_COUNTS, n(1)
    SetDash "E" & ROW_COUNTS, n(2)
    If cfgHasClient Then SetDash "F" & ROW_COUNTS, waiting

    If doBuild Then
        msg = "Integration sheet built: " & Plural(n(0) + n(1), "participant") & "."
        If n(1) > 0 Then msg = msg & " " & n(1) & " with gaps, marked in amber."
    Else
        msg = "Checked " & Plural(n(0) + n(1) + n(2), "scoresheet") & ": " & n(0) & " ready."
        If n(1) > 0 Then msg = msg & " " & n(1) & " to fix."
    End If
    If n(2) > 0 Then msg = msg & " " & n(2) & " not used."
    If n(3) > 0 Then msg = msg & " " & Plural(n(3), "other file") & " ignored."
    If waiting > 0 Then msg = msg & " " & Plural(waiting, "participant") & " without a scoresheet."
    If cfgHasClient And nPpl = 0 Then msg = msg & " Participant Details is empty, so client columns are blank."
    If pplNoEmail > 0 Then msg = msg & " " & Plural(pplNoEmail, "row") & " in Participant Details without an email."
    If doBuild And Not cutFixed And nScored < 10 Then
        msg = msg & " Only " & Plural(nScored, "complete score") & ", so treat the Summary groups as rough."
    End If
    If n(1) + n(2) + waiting > 0 Then msg = msg & " See the File Check tab."
    lastMessage = msg
    SetDash CELL_MSG, Format(Now, "dd mmm yyyy hh:nn") & "  -  " & msg
End Sub

Private Function Plural(n As Long, word As String) As String
    Plural = n & " " & word
    If n <> 1 Then Plural = Plural & "s"
End Function

Private Sub ResetCounts()
    Dim c As Variant
    For Each c In Array("B", "C", "D", "E", "F")
        SetDash c & ROW_COUNTS, ""
    Next c
End Sub

Private Sub SetDash(addr As String, v As Variant)
    Dim ws As Object
    Set ws = ThisWorkbook.Worksheets(SH_DASH)
    ws.Unprotect
    ws.Range(addr).Value = v
    ws.Protect
End Sub

' ------------------------------------------------------------------ client copy

Public Function ExportTo(target As String, withText As Boolean) As Boolean
    Dim wb As Object, ws As Object, k As Long, last As Long
    ExportTo = False
    lastMessage = ""
    LoadConfig
    On Error GoTo Failed
    Application.ScreenUpdating = False
    last = LastOutRow()
    ThisWorkbook.Worksheets(Array(SH_SUM, SH_OUT)).Copy
    Set wb = ActiveWorkbook
    Set ws = wb.Worksheets(SH_OUT)
    If last >= OUT_FIRST Then
        ws.Range(ws.Cells(OUT_FIRST, 1), ws.Cells(last, OutCols())).Interior.Pattern = xlNone
    End If
    If Not withText Then
        For k = nFld To 1 Step -1
            If fldCol(k) > 0 And fldKind(k) = "text" Then ws.Columns(fldCol(k)).Delete
        Next k
    End If
    On Error Resume Next
    ws.Select
    ActiveWindow.DisplayGridlines = False
    wb.Worksheets(SH_SUM).Select
    ActiveWindow.DisplayGridlines = False
    On Error GoTo Failed
    Application.DisplayAlerts = False
    wb.SaveAs target, 51
    wb.Close False
    ExportTo = True
    GoTo Finish
Failed:
    lastMessage = "The client copy could not be saved: " & Err.Description
    Resume CloseCopy
CloseCopy:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
Finish:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Function

Private Function OutCols() As Long
    Dim k As Long
    OutCols = nId
    For k = 1 To nFld
        If fldCol(k) > OutCols Then OutCols = fldCol(k)
    Next k
End Function

Private Function LastOutRow() As Long
    With ThisWorkbook.Worksheets(SH_OUT).UsedRange
        LastOutRow = .Row + .Rows.Count - 1
    End With
End Function

' ------------------------------------------------------------------ configuration

Private Function CfgValue(key As String) As String
    Dim ws As Object, r As Long
    Set ws = ThisWorkbook.Worksheets(SH_CFG)
    CfgValue = ""
    r = CFG_FIRST
    Do While CStr(ws.Cells(r, 1).Value) <> ""
        If CStr(ws.Cells(r, 1).Value) = key Then
            CfgValue = CStr(ws.Cells(r, 2).Value)
            Exit Function
        End If
        r = r + 1
    Loop
End Function

Private Sub LoadConfig()
    Dim ws As Object, k As Long, r As Long
    Set ws = ThisWorkbook.Worksheets(SH_CFG)
    cfgBuild = CfgValue("build_id")
    cfgNameCell = CfgValue("name_cell")
    cfgEmailCell = CfgValue("email_cell")
    cfgAssessorCell = CfgValue("assessor_cell")
    cfgEmailHeading = CfgValue("email_heading")
    cfgHasClient = (CfgValue("has_client") = "yes")
    nId = CLng(CfgValue("n_id"))
    nFld = CLng(CfgValue("n_fields"))
    nAnc = CLng(CfgValue("n_anchors"))

    ReDim idKind(1 To nId)
    ReDim idHeading(1 To nId)
    For k = 1 To nId
        r = CFG_FIRST + k - 1
        idKind(k) = CStr(ws.Cells(r, 4).Value)
        idHeading(k) = CStr(ws.Cells(r, 5).Value)
    Next k

    ReDim fldCol(1 To nFld)
    ReDim fldSheet(1 To nFld)
    ReDim fldAddr(1 To nFld)
    ReDim fldMode(1 To nFld)
    ReDim fldKind(1 To nFld)
    ReDim fldReq(1 To nFld)
    ReDim fldBlock(1 To nFld)
    ReDim fldLabel(1 To nFld)
    For k = 1 To nFld
        r = CFG_FIRST + k - 1
        fldCol(k) = CLng(ws.Cells(r, 7).Value)
        fldSheet(k) = CStr(ws.Cells(r, 8).Value)
        fldAddr(k) = CStr(ws.Cells(r, 9).Value)
        fldMode(k) = CStr(ws.Cells(r, 10).Value)
        fldKind(k) = CStr(ws.Cells(r, 11).Value)
        fldReq(k) = (CStr(ws.Cells(r, 12).Value) = "yes")
        fldBlock(k) = CStr(ws.Cells(r, 13).Value)
        fldLabel(k) = CStr(ws.Cells(r, 14).Value)
    Next k

    ReDim ancSheet(1 To nAnc)
    ReDim ancAddr(1 To nAnc)
    ReDim ancText(1 To nAnc)
    For k = 1 To nAnc
        r = CFG_FIRST + k - 1
        ancSheet(k) = CStr(ws.Cells(r, 16).Value)
        ancAddr(k) = CStr(ws.Cells(r, 17).Value)
        ancText(k) = CStr(ws.Cells(r, 18).Value)
    Next k
End Sub

' Columns are found by heading, so the client's list can be pasted in any column order.
Private Sub LoadClientList()
    Dim ws As Object, k As Long, c As Long, lastC As Long, lastR As Long, r As Long
    Dim v As Variant, anyData As Boolean, missing As String
    nPpl = 0
    pplNoEmail = 0
    emailSrcCol = 0
    clientProblem = ""
    ReDim idSrcCol(1 To nId)
    ReDim pplRow(1 To 1)
    ReDim pplEmail(1 To 1)
    ReDim pplSeen(1 To 1)
    If Not cfgHasClient Then Exit Sub

    Set ws = ThisWorkbook.Worksheets(SH_PEOPLE)
    lastC = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    lastR = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    For k = 1 To nId
        If idKind(k) = "client" Then
            For c = 1 To lastC
                If Not IsError(ws.Cells(1, c).Value) Then
                    If Norm(ws.Cells(1, c).Value) = Norm(idHeading(k)) Then
                        idSrcCol(k) = c
                        Exit For
                    End If
                End If
            Next c
            If idSrcCol(k) = 0 Then
                If missing <> "" Then missing = missing & ", "
                missing = missing & idHeading(k)
            ElseIf Norm(idHeading(k)) = Norm(cfgEmailHeading) Then
                emailSrcCol = idSrcCol(k)
            End If
        End If
    Next k
    If missing <> "" Then
        clientProblem = "These headings are missing from row 1 of Participant Details: " & missing & "."
        Exit Sub
    End If

    If lastR < 2 Then Exit Sub
    ReDim pplRow(1 To lastR)
    ReDim pplEmail(1 To lastR)
    ReDim pplSeen(1 To lastR)
    For r = 2 To lastR
        v = ws.Cells(r, emailSrcCol).Value
        If IsError(v) Then v = ""
        If NormEmail(v) <> "" Then
            nPpl = nPpl + 1
            pplRow(nPpl) = r
            pplEmail(nPpl) = NormEmail(v)
        Else
            anyData = False
            For c = 1 To lastC
                If Not IsError(ws.Cells(r, c).Value) Then
                    If CleanText(ws.Cells(r, c).Value) <> "" Then anyData = True
                End If
            Next c
            If anyData Then pplNoEmail = pplNoEmail + 1
        End If
    Next r
End Sub

Private Function PersonName(j As Long) As String
    Dim k As Long, h As String, v As Variant, out As String
    For k = 1 To nId
        h = Norm(idHeading(k))
        If idKind(k) = "client" And InStr(h, "name") > 0 And InStr(h, "manager") = 0 Then
            v = ThisWorkbook.Worksheets(SH_PEOPLE).Cells(pplRow(j), idSrcCol(k)).Value
            If Not IsError(v) Then out = Trim(out & " " & CleanText(v))
            If InStr(h, "first") = 0 And InStr(h, "last") = 0 And out <> "" Then Exit For
        End If
    Next k
    PersonName = out
End Function

' ------------------------------------------------------------------ files

Private Sub ListFiles(folderPath As String, files() As String, nFiles As Long)
    Dim fso As Object
    nFiles = 0
    ReDim files(1 To 1)
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error GoTo 0
    If fso Is Nothing Then
        ListWithDir folderPath, files, nFiles
    ElseIf fso.FolderExists(folderPath) Then
        ListWithFso fso.GetFolder(folderPath), files, nFiles
    End If
    SortFiles files, nFiles
End Sub

Private Sub SortFiles(files() As String, nFiles As Long)
    Dim i As Long, j As Long, held As String
    For i = 2 To nFiles
        held = files(i)
        j = i - 1
        Do While j >= 1
            If LCase(files(j)) <= LCase(held) Then Exit Do
            files(j + 1) = files(j)
            j = j - 1
        Loop
        files(j + 1) = held
    Next i
End Sub

Private Sub ListWithFso(fld As Object, files() As String, nFiles As Long)
    Dim f As Object, s As Object
    For Each f In fld.Files
        AddFile CStr(f.Path), CStr(f.Name), files, nFiles
    Next f
    For Each s In fld.SubFolders
        ListWithFso s, files, nFiles
    Next s
End Sub

Private Sub ListWithDir(folderPath As String, files() As String, nFiles As Long)
    Dim queue() As String, nQ As Long, at As Long, root As String, n As String
    ReDim queue(1 To 1)
    queue(1) = folderPath
    nQ = 1
    at = 1
    Do While at <= nQ
        root = queue(at)
        If Right(root, 1) <> Application.PathSeparator Then root = root & Application.PathSeparator
        n = Dir(root, vbDirectory)
        Do While n <> ""
            If n <> "." And n <> ".." Then
                If (GetAttr(root & n) And vbDirectory) = vbDirectory Then
                    nQ = nQ + 1
                    ReDim Preserve queue(1 To nQ)
                    queue(nQ) = root & n
                Else
                    AddFile root & n, n, files, nFiles
                End If
            End If
            n = Dir()
        Loop
        at = at + 1
    Loop
End Sub

Private Sub AddFile(p As String, n As String, files() As String, nFiles As Long)
    Dim ext As String
    ext = LCase(Mid(n, InStrRev(n, ".") + 1))
    If Left(n, 1) = "~" Or Left(n, 1) = "." Then Exit Sub
    If ext <> "xlsx" And ext <> "xlsm" Then Exit Sub
    If LCase(p) = LCase(ThisWorkbook.FullName) Then Exit Sub
    nFiles = nFiles + 1
    ReDim Preserve files(1 To nFiles)
    files(nFiles) = p
End Sub

Private Function IsOpenAlready(p As String) As Boolean
    Dim w As Object
    IsOpenAlready = False
    For Each w In Application.Workbooks
        If LCase(w.Name) = LCase(FileOf(p)) Then IsOpenAlready = True
    Next w
End Function

' Only for a file this run opened itself: ReadOne refuses any that were open beforehand.
Private Sub CloseIfOpen(p As String)
    Dim w As Object
    On Error Resume Next
    For Each w In Application.Workbooks
        If LCase(w.FullName) = LCase(p) Then w.Close False
    Next w
    On Error GoTo 0
End Sub

' A dummy password makes a protected file fail straight away. Without one Excel would stop
' the whole run to ask for it. Files that have no password ignore it.
Private Function OpenQuietly(p As String) As Object
    Dim wb As Object
    On Error Resume Next
    Set wb = Workbooks.Open(Filename:=p, UpdateLinks:=0, ReadOnly:=True, Password:="-", _
                            AddToMru:=False)
    On Error GoTo 0
    Set OpenQuietly = wb
End Function

Private Function BuildIdOf(wb As Object) As String
    Dim s As String
    On Error Resume Next
    s = CStr(wb.Names("SB_BUILD").RefersTo)
    On Error GoTo 0
    s = Replace(s, "=", "")
    BuildIdOf = Replace(s, Chr(34), "")
End Function

Private Function SheetOf(wb As Object, sheetName As String) As Object
    Dim ws As Object
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    Set SheetOf = ws
End Function

' ------------------------------------------------------------------ text helpers

Private Function FileOf(p As String) As String
    FileOf = Mid(p, InStrRev(p, Application.PathSeparator) + 1)
End Function

Private Function ShortPath(p As String, folderPath As String) As String
    ShortPath = p
    If LCase(Left(p, Len(folderPath))) = LCase(folderPath) Then ShortPath = Mid(p, Len(folderPath) + 1)
    If Left(ShortPath, 1) = Application.PathSeparator Then ShortPath = Mid(ShortPath, 2)
End Function

Private Function JoinNote(a As String, b As String) As String
    If a = "" Then
        JoinNote = b
    ElseIf b = "" Then
        JoinNote = a
    Else
        JoinNote = a & "; " & b
    End If
End Function

Private Function CleanText(v As Variant) As String
    Dim s As String
    If IsError(v) Then Exit Function
    s = CStr(v)
    s = Replace(s, Chr(13), " ")
    s = Replace(s, Chr(10), " ")
    s = Replace(s, Chr(9), " ")
    s = Replace(s, ChrW(160), " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    CleanText = Trim(s)
End Function

Private Function Norm(v As Variant) As String
    Norm = LCase(CleanText(v))
End Function

Private Function NormEmail(v As Variant) As String
    NormEmail = Replace(Norm(v), " ", "")
End Function
