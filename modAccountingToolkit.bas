Attribute VB_Name = "modAccountingToolkit"
'==============================================================================
' ACCOUNTING TOOLKIT
' A library of macros for bookkeeping, AP/AR, and audit workflows:
'   - Highlight & remove duplicates
'   - Paste values into visible cells only (filter-safe)
'   - Strip formatting
'   - Clean/standardize data (trim, case, text-to-number)
'   - Flag missing/blank required fields
'   - Reconcile two lists (AP subledger vs GL, AR invoices vs deposits, etc.)
'   - Convert formulas to values
'   - Audit log of every action run (who / when / what / where)
'
' INSTALL:
'   1. Open the workbook, press Alt+F11 (VBA Editor)
'   2. Right-click "VBAProject (YourWorkbook.xlsm)" > Import File...
'   3. Select this .bas file
'   4. Save the workbook as Macro-Enabled Workbook (.xlsm)
'   5. Assign macros to buttons, the Quick Access Toolbar, or run them
'      from Developer > Macros (Alt+F8)
'==============================================================================
Option Explicit

'------------------------------------------------------------------------
' 1. HIGHLIGHT DUPLICATES
' Highlights duplicate values within the selected range (compares within
' the selection only). Blanks are ignored.
'------------------------------------------------------------------------
Sub HighlightDuplicates()
    Dim rng As Range, c As Range
    Dim dict As Object
    Dim k As Variant
    Dim n As Long

    On Error GoTo ErrHandler
    Set rng = Selection
    If rng Is Nothing Then Exit Sub

    Set dict = CreateObject("Scripting.Dictionary")
    Application.ScreenUpdating = False

    ' First pass: count occurrences
    For Each c In rng
        If Len(Trim(c.Value)) > 0 Then
            k = LCase(Trim(CStr(c.Value)))
            If dict.Exists(k) Then
                dict(k) = dict(k) + 1
            Else
                dict.Add k, 1
            End If
        End If
    Next c

    ' Second pass: highlight cells whose value occurs more than once
    n = 0
    For Each c In rng
        If Len(Trim(c.Value)) > 0 Then
            k = LCase(Trim(CStr(c.Value)))
            If dict(k) > 1 Then
                c.Interior.Color = RGB(255, 199, 206)   ' light red fill
                c.Font.Color = RGB(156, 0, 6)            ' dark red font
                n = n + 1
            End If
        End If
    Next c

    Application.ScreenUpdating = True
    Call LogAction("HighlightDuplicates", n & " duplicate cell(s) flagged in " & rng.Address)
    MsgBox n & " duplicate value(s) highlighted in " & rng.Address, vbInformation, "Highlight Duplicates"
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description, vbExclamation, "Highlight Duplicates"
End Sub

'------------------------------------------------------------------------
' 2. CLEAR DUPLICATE HIGHLIGHTING
' Removes the fill/font formatting applied by HighlightDuplicates,
' without touching other formatting choices you may have made.
'------------------------------------------------------------------------
Sub ClearDuplicateHighlight()
    Dim rng As Range, c As Range
    On Error GoTo ErrHandler
    Set rng = Selection
    Application.ScreenUpdating = False

    For Each c In rng
        If c.Interior.Color = RGB(255, 199, 206) Then
            c.Interior.ColorIndex = xlNone
            c.Font.Color = RGB(0, 0, 0)
        End If
    Next c

    Application.ScreenUpdating = True
    Call LogAction("ClearDuplicateHighlight", "Cleared duplicate flags in " & rng.Address)
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description, vbExclamation
End Sub

'------------------------------------------------------------------------
' 3. REMOVE FULLY DUPLICATE ROWS
' Deletes entire rows that are exact duplicates across the selected
' range of columns (keeps the first occurrence). Assumes selection
' includes header row.
'------------------------------------------------------------------------
Sub RemoveDuplicateRows()
    Dim rng As Range
    Dim cols() As Long
    Dim i As Long, colCount As Long
    Dim beforeRows As Long, afterRows As Long

    On Error GoTo ErrHandler
    Set rng = Selection
    If rng.Rows.Count < 2 Then
        MsgBox "Select the data range including the header row.", vbExclamation
        Exit Sub
    End If

    If MsgBox("This will permanently delete duplicate rows in " & rng.Address & _
              " (keeping the first occurrence). Continue?", vbYesNo + vbQuestion, _
              "Remove Duplicate Rows") <> vbYes Then Exit Sub

    colCount = rng.Columns.Count
    ReDim cols(1 To colCount)
    For i = 1 To colCount
        cols(i) = i
    Next i

    beforeRows = rng.Rows.Count
    Application.ScreenUpdating = False
    rng.RemoveDuplicates Columns:=cols, Header:=xlYes
    afterRows = Selection.Rows.Count
    Application.ScreenUpdating = True

    Call LogAction("RemoveDuplicateRows", (beforeRows - afterRows) & " duplicate row(s) removed from " & rng.Address)
    MsgBox (beforeRows - afterRows) & " duplicate row(s) removed.", vbInformation, "Remove Duplicate Rows"
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description, vbExclamation
End Sub

'------------------------------------------------------------------------
' 4. PASTE VALUES INTO VISIBLE CELLS ONLY
' Filter-safe paste: after copying a range, select the destination
' (which may be a filtered/autofiltered range) and run this. Pastes
' VALUES ONLY into visible rows, skipping hidden/filtered-out rows,
' aligning source rows to destination rows in order.
'------------------------------------------------------------------------
Sub PasteValuesVisibleOnly()
    Dim srcRng As Range, destRng As Range
    Dim srcCell As Range, destArea As Range, destCell As Range
    Dim srcCells As Range
    Dim i As Long

    On Error GoTo ErrHandler

    If Application.CutCopyMode = False Then
        MsgBox "Copy a source range first (Ctrl+C), then select the destination and run this macro.", vbExclamation
        Exit Sub
    End If

    ' Excel does not expose the copied range as an object reliably before
    ' paste, so confirm the exact source range copied.
    Set srcRng = Application.InputBox("Confirm the SOURCE range you copied (e.g. A2:A20):", _
                 "Paste Values - Visible Cells Only", Type:=8)
    If srcRng Is Nothing Then Exit Sub

    Set destRng = Selection

    Application.ScreenUpdating = False

    ' Build a flat list of source cells (row-major, all cells incl. hidden)
    Dim srcVals() As Variant
    ReDim srcVals(1 To srcRng.Cells.Count)
    i = 1
    For Each srcCell In srcRng.Cells
        srcVals(i) = srcCell.Value
        i = i + 1
    Next srcCell

    ' Walk only the VISIBLE cells of the destination and assign values in order
    i = 1
    Dim visCell As Range
    For Each destArea In destRng.SpecialCells(xlCellTypeVisible).Areas
        For Each visCell In destArea.Cells
            If i <= UBound(srcVals) Then
                visCell.Value = srcVals(i)
                i = i + 1
            End If
        Next visCell
    Next destArea

    Application.CutCopyMode = False
    Application.ScreenUpdating = True

    Call LogAction("PasteValuesVisibleOnly", (i - 1) & " value(s) pasted into visible cells of " & destRng.Address)
    MsgBox (i - 1) & " value(s) pasted into visible cells only.", vbInformation, "Paste Values - Visible Cells Only"
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description & vbCrLf & _
           "Tip: select a destination range with hidden/filtered rows, and confirm the exact source range when prompted.", vbExclamation
End Sub

'------------------------------------------------------------------------
' 5. REMOVE ALL FORMATTING
' Strips fill, font color/style, borders and number format from the
' selection, resetting to workbook defaults (values/formulas untouched).
'------------------------------------------------------------------------
Sub RemoveAllFormatting()
    Dim rng As Range
    On Error GoTo ErrHandler
    Set rng = Selection

    If MsgBox("Clear all formatting in " & rng.Address & "? Values and formulas are kept.", _
              vbYesNo + vbQuestion, "Remove Formatting") <> vbYes Then Exit Sub

    Application.ScreenUpdating = False
    rng.ClearFormats
    Application.ScreenUpdating = True

    Call LogAction("RemoveAllFormatting", "Formatting cleared in " & rng.Address)
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description, vbExclamation
End Sub

'------------------------------------------------------------------------
' 6. CLEAN SELECTED DATA
' - Trims leading/trailing/extra internal spaces
' - Strips non-printable characters
' - Converts numbers stored as text into real numbers
' - Optionally standardizes text case (Proper/Upper/Lower/skip)
'------------------------------------------------------------------------
Sub CleanSelectedData()
    Dim rng As Range, c As Range
    Dim s As String
    Dim choice As VbMsgBoxResult
    Dim caseMode As Integer   ' 0=skip, 1=Proper, 2=UPPER, 3=lower
    Dim numConverted As Long, textCleaned As Long

    On Error GoTo ErrHandler
    Set rng = Selection

    Dim resp As String
    resp = InputBox("Standardize text case?" & vbCrLf & _
                     "Type: P = Proper Case, U = UPPER CASE, L = lower case, N = No change", _
                     "Clean Selected Data", "N")
    If resp = "" Then Exit Sub
    Select Case UCase(Left(resp, 1))
        Case "P": caseMode = 1
        Case "U": caseMode = 2
        Case "L": caseMode = 3
        Case Else: caseMode = 0
    End Select

    Application.ScreenUpdating = False
    For Each c In rng
        If Not c.HasFormula Then
            If VarType(c.Value) = vbString Then
                s = c.Value
                s = CleanNonPrintable(s)
                s = Application.WorksheetFunction.Trim(s)  ' collapses internal multi-spaces + trims

                Select Case caseMode
                    Case 1: s = Application.WorksheetFunction.Proper(s)
                    Case 2: s = UCase(s)
                    Case 3: s = LCase(s)
                End Select

                If s <> c.Value Then
                    textCleaned = textCleaned + 1
                End If
                c.Value = s

                ' Convert numeric-looking text to a real number
                If IsNumeric(s) And Len(s) > 0 Then
                    c.Value = CDbl(s)
                    numConverted = numConverted + 1
                End If
            End If
        End If
    Next c
    Application.ScreenUpdating = True

    Call LogAction("CleanSelectedData", textCleaned & " cell(s) trimmed/cased, " & numConverted & " text-number(s) converted in " & rng.Address)
    MsgBox textCleaned & " cell(s) cleaned, " & numConverted & " text value(s) converted to numbers.", vbInformation, "Clean Selected Data"
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description, vbExclamation
End Sub

' Helper: strip non-printable / control characters from a string
Private Function CleanNonPrintable(ByVal s As String) As String
    Dim i As Long, ch As String, outp As String
    outp = ""
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If Asc(ch) >= 32 And Asc(ch) <> 127 Then
            outp = outp & ch
        ElseIf Asc(ch) = 9 Then ' tab -> space
            outp = outp & " "
        End If
    Next i
    CleanNonPrintable = outp
End Function

'------------------------------------------------------------------------
' 7. HIGHLIGHT MISSING / BLANK REQUIRED FIELDS
' For the selected range, flags empty cells with an orange fill and
' adds a "Missing data" comment, so gaps are easy to spot before
' month-end close or an audit sample pull.
'------------------------------------------------------------------------
Sub HighlightMissingData()
    Dim rng As Range, c As Range
    Dim n As Long

    On Error GoTo ErrHandler
    Set rng = Selection
    Application.ScreenUpdating = False

    For Each c In rng
        ' Remove any old flag first
        If c.Interior.Color = RGB(255, 235, 156) Then
            c.Interior.ColorIndex = xlNone
        End If
        On Error Resume Next
        c.Comment.Delete
        On Error GoTo ErrHandler

        If Len(Trim(c.Value)) = 0 Then
            c.Interior.Color = RGB(255, 235, 156)  ' amber fill
            c.AddComment "Missing data"
            c.Comment.Shape.TextFrame.AutoSize = True
            n = n + 1
        End If
    Next c

    Application.ScreenUpdating = True
    Call LogAction("HighlightMissingData", n & " blank cell(s) flagged in " & rng.Address)
    MsgBox n & " blank cell(s) flagged in " & rng.Address, vbInformation, "Highlight Missing Data"
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description, vbExclamation
End Sub

'------------------------------------------------------------------------
' 8. RECONCILE TWO LISTS (AP / AR / GL matching)
' Compares two single-column ranges (e.g. AP subledger vs GL detail,
' or AR open invoices vs cash receipts). Highlights:
'   - items in List A with no match in List B  -> red
'   - items in List B with no match in List A  -> blue
' Matching is case-insensitive, trimmed, exact text/number match.
'------------------------------------------------------------------------
Sub ReconcileTwoLists()
    Dim listA As Range, listB As Range
    Dim c As Range
    Dim dictA As Object, dictB As Object
    Dim k As Variant
    Dim onlyA As Long, onlyB As Long

    On Error GoTo ErrHandler
    Set listA = Application.InputBox("Select List A (e.g. AP Subledger amounts/refs):", "Reconcile Two Lists", Type:=8)
    If listA Is Nothing Then Exit Sub
    Set listB = Application.InputBox("Select List B (e.g. GL amounts/refs):", "Reconcile Two Lists", Type:=8)
    If listB Is Nothing Then Exit Sub

    Set dictA = CreateObject("Scripting.Dictionary")
    Set dictB = CreateObject("Scripting.Dictionary")

    Application.ScreenUpdating = False

    For Each c In listA
        If Len(Trim(c.Value)) > 0 Then
            k = LCase(Trim(CStr(c.Value)))
            If Not dictA.Exists(k) Then dictA.Add k, True
        End If
    Next c
    For Each c In listB
        If Len(Trim(c.Value)) > 0 Then
            k = LCase(Trim(CStr(c.Value)))
            If Not dictB.Exists(k) Then dictB.Add k, True
        End If
    Next c

    For Each c In listA
        If Len(Trim(c.Value)) > 0 Then
            k = LCase(Trim(CStr(c.Value)))
            If Not dictB.Exists(k) Then
                c.Interior.Color = RGB(255, 199, 206)  ' red = unmatched in A
                onlyA = onlyA + 1
            Else
                c.Interior.ColorIndex = xlNone
            End If
        End If
    Next c
    For Each c In listB
        If Len(Trim(c.Value)) > 0 Then
            k = LCase(Trim(CStr(c.Value)))
            If Not dictA.Exists(k) Then
                c.Interior.Color = RGB(198, 224, 255)  ' blue = unmatched in B
                onlyB = onlyB + 1
            Else
                c.Interior.ColorIndex = xlNone
            End If
        End If
    Next c

    Application.ScreenUpdating = True
    Call LogAction("ReconcileTwoLists", onlyA & " item(s) only in " & listA.Address & _
                    ", " & onlyB & " item(s) only in " & listB.Address)
    MsgBox "Reconciliation complete:" & vbCrLf & _
           onlyA & " item(s) in List A with no match (red)" & vbCrLf & _
           onlyB & " item(s) in List B with no match (blue)", vbInformation, "Reconcile Two Lists"
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description, vbExclamation
End Sub

'------------------------------------------------------------------------
' 9. CONVERT FORMULAS TO VALUES
' Freezes the selection (or whole sheet) as static values - useful
' before archiving a period or sending a file externally.
'------------------------------------------------------------------------
Sub ConvertFormulasToValues()
    Dim rng As Range
    On Error GoTo ErrHandler
    Set rng = Selection

    If MsgBox("Convert formulas to static values in " & rng.Address & "? This cannot be undone after saving.", _
              vbYesNo + vbQuestion, "Convert Formulas to Values") <> vbYes Then Exit Sub

    Application.ScreenUpdating = False
    rng.Copy
    rng.PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False
    Application.ScreenUpdating = True

    Call LogAction("ConvertFormulasToValues", "Converted formulas to values in " & rng.Address)
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description, vbExclamation
End Sub

'------------------------------------------------------------------------
' 10. AUDIT LOG HELPER
' Writes a timestamped row to the "Audit Log" sheet for every macro
' run (who, when, what, where). Creates the sheet if missing.
'------------------------------------------------------------------------
Sub LogAction(actionName As String, details As String)
    Dim ws As Worksheet
    Dim nextRow As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Audit Log")
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = "Audit Log"
        ws.Range("A1").Value = "Timestamp"
        ws.Range("B1").Value = "User"
        ws.Range("C1").Value = "Action"
        ws.Range("D1").Value = "Details"
        ws.Range("A1:D1").Font.Bold = True
        ws.Columns("A:D").AutoFit
    End If

    nextRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
    ws.Cells(nextRow, "A").Value = Now
    ws.Cells(nextRow, "B").Value = Application.UserName
    ws.Cells(nextRow, "C").Value = actionName
    ws.Cells(nextRow, "D").Value = details
End Sub

'------------------------------------------------------------------------
' 11. RUN ALL: QUICK CLEANUP PASS
' Convenience wrapper that runs a standard cleanup sequence on the
' current selection: clean data, highlight missing, highlight dupes.
' Handy as a single button for a first pass on a new data dump.
'------------------------------------------------------------------------
Sub QuickCleanupPass()
    If Selection.Cells.Count = 1 Then
        MsgBox "Select the range you want to clean up first.", vbExclamation
        Exit Sub
    End If
    Dim rng As Range
    Set rng = Selection

    rng.Select
    Call CleanSelectedData
    rng.Select
    Call HighlightMissingData
    rng.Select
    Call HighlightDuplicates

    Call LogAction("QuickCleanupPass", "Full cleanup pass run on " & rng.Address)
    MsgBox "Quick cleanup pass complete on " & rng.Address & "." & vbCrLf & _
           "Review amber (missing) and red (duplicate) flags.", vbInformation, "Quick Cleanup Pass"
End Sub
