Attribute VB_Name = "RebuildAll_Module"
Option Explicit
Option Compare Text

' =====================================================================
' Accounting Automation Toolkit - RebuildAll macro
' Regenerates General Ledger, Trial Balance, Income Statement,
' Balance Sheet, and Cash Flow Statement from the General Journal
' and Chart of Accounts.
'
' Setup: Alt+F11 -> File > Import File -> select this file.
' Run:   Alt+F8 -> RebuildAll -> Run  (or assign to a button)
' =====================================================================

Const SH_COA As String = "Chart of Accounts"
Const SH_JOURNAL As String = "General Journal"
Const SH_LEDGER As String = "General Ledger"
Const SH_TB As String = "Trial Balance"
Const SH_IS As String = "Income Statement"
Const SH_BS As String = "Balance Sheet"
Const SH_CF As String = "Cash Flow Statement"
Const SH_LOG As String = "Validation Log"

Dim dCode As Object, dType As Object, dSection As Object, dNormal As Object, dCF As Object
Dim dDebit As Object, dCredit As Object, acctOrder As Collection

Public Sub RebuildAll()
    Dim errs As Collection
    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    LoadCOA
    Set errs = New Collection
    ValidateJournal errs
    ComputeBalances

    BuildLedger

    BuildTrialBalance

    Dim netIncome As Double
    netIncome = BuildIncomeStatement()

    BuildBalanceSheet netIncome
    BuildCashFlow netIncome
    WriteLog errs

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

    If errs.Count > 0 Then
        MsgBox "Rebuild complete with " & errs.Count & " issue(s) found. See the 'Validation Log' tab.", vbExclamation, "Rebuild All"
    Else
        MsgBox "Rebuild complete. General Ledger, Trial Balance, Income Statement, Balance Sheet, and Cash Flow Statement have all been regenerated.", vbInformation, "Rebuild All"
    End If
    Exit Sub

Fail:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Macro error: " & Err.Description, vbCritical, "Rebuild All"
End Sub

' ---------------------------------------------------------------------
' Load Chart of Accounts into dictionaries keyed by account name
' ---------------------------------------------------------------------
Private Sub LoadCOA()
    Set dCode = CreateObject("Scripting.Dictionary")
    Set dType = CreateObject("Scripting.Dictionary")
    Set dSection = CreateObject("Scripting.Dictionary")
    Set dNormal = CreateObject("Scripting.Dictionary")
    Set dCF = CreateObject("Scripting.Dictionary")
    Set dDebit = CreateObject("Scripting.Dictionary")
    Set dCredit = CreateObject("Scripting.Dictionary")
    Set acctOrder = New Collection

    Dim ws As Worksheet, r As Long, nm As String, lastRow As Long
    Set ws = ThisWorkbook.Sheets(SH_COA)
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row

    For r = 5 To lastRow
        nm = Trim(ws.Cells(r, 2).Value)
        If nm <> "" Then
            If Not dCode.Exists(nm) Then
                dCode.Add nm, Trim(ws.Cells(r, 1).Value)
                dType.Add nm, Trim(ws.Cells(r, 3).Value)
                dSection.Add nm, Trim(ws.Cells(r, 4).Value)
                dNormal.Add nm, Trim(ws.Cells(r, 5).Value)
                dCF.Add nm, Trim(ws.Cells(r, 6).Value)
                dDebit.Add nm, 0#
                dCredit.Add nm, 0#
                acctOrder.Add nm
            End If
        End If
    Next r
End Sub

Private Function LastJournalRow() As Long
    Dim jr As Worksheet
    Set jr = ThisWorkbook.Sheets(SH_JOURNAL)
    LastJournalRow = jr.Cells(jr.Rows.Count, 2).End(xlUp).Row
    If LastJournalRow < 4 Then LastJournalRow = 4
End Function

' ---------------------------------------------------------------------
' Check for missing accounts, blank fields, self-referencing rows
' ---------------------------------------------------------------------
Private Sub ValidateJournal(errs As Collection)
    Dim ws As Worksheet, r As Long, lastRow As Long
    Dim dAcc As String, cAcc As String, amt As Variant, dt As Variant, je As String
    Set ws = ThisWorkbook.Sheets(SH_JOURNAL)
    lastRow = LastJournalRow()

    For r = 5 To lastRow
        je = Trim(ws.Cells(r, 1).Value)
        dt = ws.Cells(r, 2).Value
        dAcc = Trim(ws.Cells(r, 3).Value)
        cAcc = Trim(ws.Cells(r, 4).Value)
        amt = ws.Cells(r, 5).Value

        If je = "" And dAcc = "" And cAcc = "" And Trim(amt & "") = "" Then
            ' fully blank row, skip silently
        Else
            If Not IsDate(dt) Then errs.Add "Journal row " & r & ": missing or invalid Date"
            If dAcc = "" Then
                errs.Add "Journal row " & r & ": missing Debit Account"
            ElseIf Not dCode.Exists(dAcc) Then
                errs.Add "Journal row " & r & ": Debit Account '" & dAcc & "' is not on the Chart of Accounts"
            End If
            If cAcc = "" Then
                errs.Add "Journal row " & r & ": missing Credit Account"
            ElseIf Not dCode.Exists(cAcc) Then
                errs.Add "Journal row " & r & ": Credit Account '" & cAcc & "' is not on the Chart of Accounts"
            End If
            If dAcc <> "" And dAcc = cAcc Then errs.Add "Journal row " & r & ": Debit and Credit account are the same ('" & dAcc & "')"
            If Not IsNumeric(amt) Or amt = 0 Or Trim(amt & "") = "" Then errs.Add "Journal row " & r & ": missing or invalid Amount"
        End If
    Next r
End Sub

' ---------------------------------------------------------------------
' Sum debits and credits per account across the whole journal
' ---------------------------------------------------------------------
Private Sub ComputeBalances()
    Dim ws As Worksheet, r As Long, lastRow As Long
    Dim dAcc As String, cAcc As String, amt As Double
    Set ws = ThisWorkbook.Sheets(SH_JOURNAL)
    lastRow = LastJournalRow()

    For r = 5 To lastRow
        dAcc = Trim(ws.Cells(r, 3).Value)
        cAcc = Trim(ws.Cells(r, 4).Value)
        If IsNumeric(ws.Cells(r, 5).Value) Then amt = ws.Cells(r, 5).Value Else amt = 0
        If amt <> 0 Then
            If dCode.Exists(dAcc) Then dDebit(dAcc) = dDebit(dAcc) + amt
            If dCode.Exists(cAcc) Then dCredit(cAcc) = dCredit(cAcc) + amt
        End If
    Next r
End Sub

Private Function NetDebit(nm As Variant) As Double
    NetDebit = dDebit(nm) - dCredit(nm)
End Function

Private Function NetCredit(nm As Variant) As Double
    NetCredit = dCredit(nm) - dDebit(nm)
End Function

Private Sub ClearBelow(ws As Worksheet, startRow As Long)
    ws.Rows(startRow & ":" & ws.Rows.Count).Clear
End Sub

Private Sub SectionHeader(ws As Worksheet, r As Long, txt As String)
    With ws.Cells(r, 1)
        .Value = txt
        .Font.Bold = True
        .Font.Name = "Arial"
        .Font.Size = 11
    End With
End Sub

' ---------------------------------------------------------------------
' General Ledger: one block per account, transactions sorted by date,
' running balance, totals.
' ---------------------------------------------------------------------
Private Sub BuildLedger()
    Dim ws As Worksheet, jr As Worksheet
    Set ws = ThisWorkbook.Sheets(SH_LEDGER)
    Set jr = ThisWorkbook.Sheets(SH_JOURNAL)
    ClearBelow ws, 4
    ws.Cells(1, 1).Value = "General Ledger": ws.Cells(1, 1).Font.Bold = True: ws.Cells(1, 1).Font.Size = 16
    ws.Cells(2, 1).Value = "Rebuilt " & Format(Now, "mmm d, yyyy h:mm AM/PM")
    ws.Cells(2, 1).Font.Italic = True

    Dim lastRow As Long: lastRow = LastJournalRow()
    Dim outRow As Long: outRow = 4
    Dim nm As Variant, r As Long, dAcc As String, cAcc As String

    For Each nm In acctOrder
        Dim n As Long: n = 0
        Dim txDate() As Date, txJE() As String, txDesc() As String, txDr() As Double, txCr() As Double

        For r = 5 To lastRow
            dAcc = Trim(jr.Cells(r, 3).Value)
            cAcc = Trim(jr.Cells(r, 4).Value)
            If (dAcc = nm Or cAcc = nm) And IsDate(jr.Cells(r, 2).Value) Then
                ReDim Preserve txDate(n): ReDim Preserve txJE(n): ReDim Preserve txDesc(n)
                ReDim Preserve txDr(n): ReDim Preserve txCr(n)
                txDate(n) = jr.Cells(r, 2).Value
                txJE(n) = jr.Cells(r, 1).Value
                txDesc(n) = jr.Cells(r, 6).Value
                If dAcc = nm Then txDr(n) = jr.Cells(r, 5).Value Else txDr(n) = 0
                If cAcc = nm Then txCr(n) = jr.Cells(r, 5).Value Else txCr(n) = 0
                n = n + 1
            End If
        Next r

        ' insertion sort by date (stable, fine for small per-account counts)
        Dim i As Long, j As Long, kd As Date, kj As String, kdesc As String, kdr As Double, kcr As Double
        For i = 1 To n - 1
            kd = txDate(i): kj = txJE(i): kdesc = txDesc(i): kdr = txDr(i): kcr = txCr(i)
            j = i - 1
            Do While j >= 0 And txDate(j) > kd
                txDate(j + 1) = txDate(j): txJE(j + 1) = txJE(j): txDesc(j + 1) = txDesc(j)
                txDr(j + 1) = txDr(j): txCr(j + 1) = txCr(j)
                j = j - 1
            Loop
            txDate(j + 1) = kd: txJE(j + 1) = kj: txDesc(j + 1) = kdesc: txDr(j + 1) = kdr: txCr(j + 1) = kcr
        Next i

        SectionHeader ws, outRow, dCode(nm) & "  -  " & nm & "  (" & dType(nm) & ")"
        outRow = outRow + 1

        ws.Cells(outRow, 1).Value = "Date": ws.Cells(outRow, 2).Value = "JE#": ws.Cells(outRow, 3).Value = "Description"
        ws.Cells(outRow, 4).Value = "Debit": ws.Cells(outRow, 5).Value = "Credit": ws.Cells(outRow, 6).Value = "Balance"
        With ws.Range(ws.Cells(outRow, 1), ws.Cells(outRow, 6))
            .Font.Bold = True
            .Interior.Color = RGB(220, 230, 241)
        End With
        outRow = outRow + 1

        Dim runBal As Double: runBal = 0
        Dim isDebitNormal As Boolean: isDebitNormal = (dNormal(nm) = "Debit")

        If n = 0 Then
            ws.Cells(outRow, 1).Value = "(no transactions this period)"
            ws.Cells(outRow, 1).Font.Italic = True
            outRow = outRow + 1
        Else
            For i = 0 To n - 1
                If isDebitNormal Then
                    runBal = runBal + txDr(i) - txCr(i)
                Else
                    runBal = runBal - txDr(i) + txCr(i)
                End If
                ws.Cells(outRow, 1).Value = txDate(i)
                ws.Cells(outRow, 1).NumberFormat = "yyyy-mm-dd"
                ws.Cells(outRow, 2).Value = txJE(i)
                ws.Cells(outRow, 3).Value = txDesc(i)
                If txDr(i) <> 0 Then ws.Cells(outRow, 4).Value = txDr(i)
                If txCr(i) <> 0 Then ws.Cells(outRow, 5).Value = txCr(i)
                ws.Cells(outRow, 6).Value = runBal
                ws.Range(ws.Cells(outRow, 4), ws.Cells(outRow, 6)).NumberFormat = "#,##0.00;(#,##0.00)"
                outRow = outRow + 1
            Next i
        End If

        ws.Cells(outRow, 3).Value = "Totals": ws.Cells(outRow, 3).Font.Bold = True
        ws.Cells(outRow, 4).Value = dDebit(nm)
        ws.Cells(outRow, 5).Value = dCredit(nm)
        ws.Cells(outRow, 6).Value = runBal
        With ws.Range(ws.Cells(outRow, 4), ws.Cells(outRow, 6))
            .Font.Bold = True
            .NumberFormat = "#,##0.00;(#,##0.00)"
        End With
        ws.Range(ws.Cells(outRow, 1), ws.Cells(outRow, 6)).Borders(xlEdgeTop).LineStyle = xlContinuous
        outRow = outRow + 2
    Next nm

    ws.Columns("A:F").AutoFit
    ws.Columns("C").ColumnWidth = 34
End Sub

' ---------------------------------------------------------------------
' Trial Balance
' ---------------------------------------------------------------------
Private Sub BuildTrialBalance()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(SH_TB)
    ClearBelow ws, 4
    ws.Cells(1, 1).Value = "Trial Balance": ws.Cells(1, 1).Font.Bold = True: ws.Cells(1, 1).Font.Size = 16
    ws.Cells(2, 1).Value = "As of " & Format(Now, "mmm d, yyyy"): ws.Cells(2, 1).Font.Italic = True

    ws.Cells(4, 1).Value = "Account Code": ws.Cells(4, 2).Value = "Account Name"
    ws.Cells(4, 3).Value = "Debit": ws.Cells(4, 4).Value = "Credit"
    With ws.Range("A4:D4")
        .Font.Bold = True
        .Interior.Color = RGB(220, 230, 241)
    End With

    Dim r As Long: r = 5
    Dim nm As Variant, nd As Double, totD As Double, totC As Double
    For Each nm In acctOrder
        If dDebit(nm) <> 0 Or dCredit(nm) <> 0 Then
            nd = NetDebit(nm)
            ws.Cells(r, 1).Value = dCode(nm)
            ws.Cells(r, 2).Value = nm
            If nd >= 0 Then
                ws.Cells(r, 3).Value = nd
                totD = totD + nd
            Else
                ws.Cells(r, 4).Value = -nd
                totC = totC + (-nd)
            End If
            r = r + 1
        End If
    Next nm

    ws.Cells(r, 2).Value = "Total": ws.Cells(r, 2).Font.Bold = True
    ws.Cells(r, 3).Value = totD: ws.Cells(r, 4).Value = totC
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 4)).Font.Bold = True
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 4)).Borders(xlEdgeTop).LineStyle = xlContinuous
    ws.Range("C5:D" & r).NumberFormat = "#,##0.00;(#,##0.00)"

    r = r + 2
    If Round(totD - totC, 2) = 0 Then
        ws.Cells(r, 1).Value = "Debits = Credits. Trial balance is in balance."
        ws.Cells(r, 1).Font.Color = RGB(0, 128, 0)
    Else
        ws.Cells(r, 1).Value = "OUT OF BALANCE by " & Format(totD - totC, "#,##0.00") & " -- check the Validation Log tab."
        ws.Cells(r, 1).Font.Color = RGB(200, 0, 0)
    End If
    ws.Cells(r, 1).Font.Bold = True
    ws.Columns("A:D").AutoFit
End Sub

' ---------------------------------------------------------------------
' Income Statement -- returns Net Income
' ---------------------------------------------------------------------
Private Function BuildIncomeStatement() As Double
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(SH_IS)
    ClearBelow ws, 4
    ws.Cells(1, 1).Value = "Income Statement": ws.Cells(1, 1).Font.Bold = True: ws.Cells(1, 1).Font.Size = 16
    ws.Cells(2, 1).Value = "For the Period Covered by the General Journal": ws.Cells(2, 1).Font.Italic = True

    Dim r As Long: r = 4
    SectionHeader ws, r, "Revenue": r = r + 1
    Dim totRev As Double, totExp As Double, nm As Variant, amt As Double

    For Each nm In acctOrder
        If dType(nm) = "Revenue" Then
            amt = NetCredit(nm)
            If amt <> 0 Then
                ws.Cells(r, 1).Value = "   " & nm
                ws.Cells(r, 3).Value = amt
                totRev = totRev + amt
                r = r + 1
            End If
        End If
    Next nm
    ws.Cells(r, 1).Value = "Total Revenue": ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 3).Value = totRev: ws.Cells(r, 3).Font.Bold = True
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Borders(xlEdgeTop).LineStyle = xlContinuous
    r = r + 2

    SectionHeader ws, r, "Expenses": r = r + 1
    For Each nm In acctOrder
        If dType(nm) = "Expense" Then
            amt = NetDebit(nm)
            If amt <> 0 Then
                ws.Cells(r, 1).Value = "   " & nm
                ws.Cells(r, 3).Value = amt
                totExp = totExp + amt
                r = r + 1
            End If
        End If
    Next nm
    ws.Cells(r, 1).Value = "Total Expenses": ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 3).Value = totExp: ws.Cells(r, 3).Font.Bold = True
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Borders(xlEdgeTop).LineStyle = xlContinuous
    r = r + 2

    ws.Cells(r, 1).Value = "Net Income": ws.Cells(r, 1).Font.Bold = True: ws.Cells(r, 1).Font.Size = 12
    ws.Cells(r, 3).Value = totRev - totExp
    ws.Cells(r, 3).Font.Bold = True: ws.Cells(r, 3).Font.Size = 12
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Borders(xlEdgeTop).LineStyle = xlDouble

    ws.Range("C4:C" & r).NumberFormat = "#,##0.00;(#,##0.00)"
    ws.Columns("A:C").AutoFit
    BuildIncomeStatement = totRev - totExp
End Function

' ---------------------------------------------------------------------
' Balance Sheet
' ---------------------------------------------------------------------
Private Sub BuildBalanceSheet(netIncome As Double)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(SH_BS)
    ClearBelow ws, 4
    ws.Cells(1, 1).Value = "Balance Sheet": ws.Cells(1, 1).Font.Bold = True: ws.Cells(1, 1).Font.Size = 16
    ws.Cells(2, 1).Value = "As of " & Format(Now, "mmm d, yyyy"): ws.Cells(2, 1).Font.Italic = True

    Dim r As Long: r = 4
    Dim nm As Variant, amt As Double
    SectionHeader ws, r, "ASSETS": r = r + 1

    Dim totCA As Double, totFA As Double
    ws.Cells(r, 1).Value = "Current Assets": ws.Cells(r, 1).Font.Italic = True: r = r + 1
    For Each nm In acctOrder
        If dType(nm) = "Asset" And dSection(nm) = "Current Asset" Then
            amt = NetDebit(nm)
            If amt <> 0 Then
                ws.Cells(r, 1).Value = "   " & nm: ws.Cells(r, 3).Value = amt
                totCA = totCA + amt: r = r + 1
            End If
        End If
    Next nm
    ws.Cells(r, 1).Value = "Total Current Assets": ws.Cells(r, 3).Value = totCA
    ws.Cells(r, 1).Font.Bold = True: ws.Cells(r, 3).Font.Bold = True: r = r + 2

    ws.Cells(r, 1).Value = "Fixed Assets": ws.Cells(r, 1).Font.Italic = True: r = r + 1
    For Each nm In acctOrder
        If dType(nm) = "Asset" And dSection(nm) = "Fixed Asset" Then
            amt = NetDebit(nm)
            If amt <> 0 Then
                ws.Cells(r, 1).Value = "   " & nm: ws.Cells(r, 3).Value = amt
                totFA = totFA + amt: r = r + 1
            End If
        End If
    Next nm
    ws.Cells(r, 1).Value = "Total Fixed Assets": ws.Cells(r, 3).Value = totFA
    ws.Cells(r, 1).Font.Bold = True: ws.Cells(r, 3).Font.Bold = True: r = r + 2

    Dim totAssets As Double: totAssets = totCA + totFA
    ws.Cells(r, 1).Value = "TOTAL ASSETS": ws.Cells(r, 1).Font.Bold = True: ws.Cells(r, 1).Font.Size = 12
    ws.Cells(r, 3).Value = totAssets: ws.Cells(r, 3).Font.Bold = True: ws.Cells(r, 3).Font.Size = 12
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Borders(xlEdgeTop).LineStyle = xlDouble
    r = r + 2

    SectionHeader ws, r, "LIABILITIES": r = r + 1
    Dim totCL As Double, totLTL As Double
    ws.Cells(r, 1).Value = "Current Liabilities": ws.Cells(r, 1).Font.Italic = True: r = r + 1
    For Each nm In acctOrder
        If dType(nm) = "Liability" And dSection(nm) = "Current Liability" Then
            amt = NetCredit(nm)
            If amt <> 0 Then
                ws.Cells(r, 1).Value = "   " & nm: ws.Cells(r, 3).Value = amt
                totCL = totCL + amt: r = r + 1
            End If
        End If
    Next nm
    ws.Cells(r, 1).Value = "Total Current Liabilities": ws.Cells(r, 3).Value = totCL
    ws.Cells(r, 1).Font.Bold = True: ws.Cells(r, 3).Font.Bold = True: r = r + 2

    ws.Cells(r, 1).Value = "Long-Term Liabilities": ws.Cells(r, 1).Font.Italic = True: r = r + 1
    For Each nm In acctOrder
        If dType(nm) = "Liability" And dSection(nm) = "Long-Term Liability" Then
            amt = NetCredit(nm)
            If amt <> 0 Then
                ws.Cells(r, 1).Value = "   " & nm: ws.Cells(r, 3).Value = amt
                totLTL = totLTL + amt: r = r + 1
            End If
        End If
    Next nm
    ws.Cells(r, 1).Value = "Total Long-Term Liabilities": ws.Cells(r, 3).Value = totLTL
    ws.Cells(r, 1).Font.Bold = True: ws.Cells(r, 3).Font.Bold = True: r = r + 2

    Dim totLiab As Double: totLiab = totCL + totLTL
    ws.Cells(r, 1).Value = "Total Liabilities": ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 3).Value = totLiab: ws.Cells(r, 3).Font.Bold = True: r = r + 2

    SectionHeader ws, r, "EQUITY": r = r + 1
    Dim totEq As Double
    For Each nm In acctOrder
        If dType(nm) = "Equity" Then
            amt = NetCredit(nm)
            If amt <> 0 Then
                ws.Cells(r, 1).Value = "   " & nm: ws.Cells(r, 3).Value = amt
                totEq = totEq + amt: r = r + 1
            End If
        End If
    Next nm
    ws.Cells(r, 1).Value = "   Net Income for Period"
    ws.Cells(r, 3).Value = netIncome
    totEq = totEq + netIncome: r = r + 1
    ws.Cells(r, 1).Value = "Total Equity": ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 3).Value = totEq: ws.Cells(r, 3).Font.Bold = True: r = r + 2

    Dim totLE As Double: totLE = totLiab + totEq
    ws.Cells(r, 1).Value = "TOTAL LIABILITIES AND EQUITY": ws.Cells(r, 1).Font.Bold = True: ws.Cells(r, 1).Font.Size = 12
    ws.Cells(r, 3).Value = totLE: ws.Cells(r, 3).Font.Bold = True: ws.Cells(r, 3).Font.Size = 12
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Borders(xlEdgeTop).LineStyle = xlDouble
    r = r + 2

    If Round(totAssets - totLE, 2) = 0 Then
        ws.Cells(r, 1).Value = "Balance sheet balances (Assets = Liabilities + Equity)."
        ws.Cells(r, 1).Font.Color = RGB(0, 128, 0)
    Else
        ws.Cells(r, 1).Value = "OUT OF BALANCE by " & Format(totAssets - totLE, "#,##0.00") & " -- check account tagging on Chart of Accounts."
        ws.Cells(r, 1).Font.Color = RGB(200, 0, 0)
    End If
    ws.Cells(r, 1).Font.Bold = True

    ws.Range("C4:C" & r).NumberFormat = "#,##0.00;(#,##0.00)"
    ws.Columns("A:C").AutoFit
End Sub

' ---------------------------------------------------------------------
' Cash Flow Statement (Indirect Method)
' ---------------------------------------------------------------------
Private Sub BuildCashFlow(netIncome As Double)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(SH_CF)
    ClearBelow ws, 4
    ws.Cells(1, 1).Value = "Cash Flow Statement (Indirect Method)": ws.Cells(1, 1).Font.Bold = True: ws.Cells(1, 1).Font.Size = 16
    ws.Cells(2, 1).Value = "For the Period Covered by the General Journal": ws.Cells(2, 1).Font.Italic = True

    Dim r As Long: r = 4
    Dim nm As Variant, amt As Double

    SectionHeader ws, r, "Operating Activities": r = r + 1
    ws.Cells(r, 1).Value = "   Net Income": ws.Cells(r, 3).Value = netIncome: r = r + 1

    Dim totOp As Double: totOp = netIncome
    For Each nm In acctOrder
        If dCF(nm) = "Addback" Then
            amt = NetDebit(nm)
            If amt <> 0 Then
                ws.Cells(r, 1).Value = "   Add back: " & nm & " (non-cash)"
                ws.Cells(r, 3).Value = amt
                totOp = totOp + amt: r = r + 1
            End If
        End If
    Next nm
    For Each nm In acctOrder
        If dCF(nm) = "Operating" Then
            amt = -NetDebit(nm)
            If amt <> 0 Then
                ws.Cells(r, 1).Value = "   " & IIf(amt >= 0, "Increase", "Decrease") & " -- " & nm
                ws.Cells(r, 3).Value = amt
                totOp = totOp + amt: r = r + 1
            End If
        End If
    Next nm
    ws.Cells(r, 1).Value = "Net Cash from Operating Activities": ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 3).Value = totOp: ws.Cells(r, 3).Font.Bold = True
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Borders(xlEdgeTop).LineStyle = xlContinuous
    r = r + 2

    SectionHeader ws, r, "Investing Activities": r = r + 1
    Dim totInv As Double
    For Each nm In acctOrder
        If dCF(nm) = "Investing" Then
            amt = -NetDebit(nm)
            If amt <> 0 Then
                ws.Cells(r, 1).Value = "   " & IIf(amt < 0, "Purchase of ", "Proceeds from ") & nm
                ws.Cells(r, 3).Value = amt
                totInv = totInv + amt: r = r + 1
            End If
        End If
    Next nm
    ws.Cells(r, 1).Value = "Net Cash from Investing Activities": ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 3).Value = totInv: ws.Cells(r, 3).Font.Bold = True
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Borders(xlEdgeTop).LineStyle = xlContinuous
    r = r + 2

    SectionHeader ws, r, "Financing Activities": r = r + 1
    Dim totFin As Double
    For Each nm In acctOrder
        If dCF(nm) = "Financing" Then
            amt = NetCredit(nm)
            If amt <> 0 Then
                ws.Cells(r, 1).Value = "   " & nm
                ws.Cells(r, 3).Value = amt
                totFin = totFin + amt: r = r + 1
            End If
        End If
    Next nm
    ws.Cells(r, 1).Value = "Net Cash from Financing Activities": ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 3).Value = totFin: ws.Cells(r, 3).Font.Bold = True
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Borders(xlEdgeTop).LineStyle = xlContinuous
    r = r + 2

    Dim netChange As Double: netChange = totOp + totInv + totFin
    ws.Cells(r, 1).Value = "Net Increase (Decrease) in Cash": ws.Cells(r, 1).Font.Bold = True: ws.Cells(r, 1).Font.Size = 12
    ws.Cells(r, 3).Value = netChange: ws.Cells(r, 3).Font.Bold = True: ws.Cells(r, 3).Font.Size = 12
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Borders(xlEdgeTop).LineStyle = xlDouble
    r = r + 2

    Dim cashBal As Double
    For Each nm In acctOrder
        If dCF(nm) = "Cash" Then cashBal = NetDebit(nm)
    Next nm
    ws.Cells(r, 1).Value = "Ending Cash Balance per Ledger"
    ws.Cells(r, 3).Value = cashBal
    r = r + 1

    If Round(cashBal - netChange, 2) = 0 Then
        ws.Cells(r, 1).Value = "Reconciles to the Net Increase in Cash above (assumes a $0 opening cash balance)."
        ws.Cells(r, 1).Font.Color = RGB(0, 128, 0)
    Else
        ws.Cells(r, 1).Value = "Does NOT reconcile -- difference of " & Format(cashBal - netChange, "#,##0.00") & ". Check the CF Category tags on the Chart of Accounts."
        ws.Cells(r, 1).Font.Color = RGB(200, 0, 0)
    End If
    ws.Cells(r, 1).Font.Bold = True

    ws.Range("C4:C" & r).NumberFormat = "#,##0.00;(#,##0.00)"
    ws.Columns("A:C").AutoFit
End Sub

' ---------------------------------------------------------------------
' Validation Log
' ---------------------------------------------------------------------
Private Sub WriteLog(errs As Collection)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(SH_LOG)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = SH_LOG
    End If
    ws.Cells.Clear
    ws.Cells(1, 1).Value = "Validation Log": ws.Cells(1, 1).Font.Bold = True: ws.Cells(1, 1).Font.Size = 16
    ws.Cells(2, 1).Value = "Last checked: " & Format(Now, "mmm d, yyyy h:mm AM/PM")
    ws.Cells(2, 1).Font.Italic = True

    Dim r As Long: r = 4
    If errs.Count = 0 Then
        ws.Cells(r, 1).Value = "No issues found. Every journal row has a valid Date, Debit Account, Credit Account, and Amount."
        ws.Cells(r, 1).Font.Color = RGB(0, 128, 0)
    Else
        Dim e As Variant
        For Each e In errs
            ws.Cells(r, 1).Value = e
            ws.Cells(r, 1).Font.Color = RGB(200, 0, 0)
            r = r + 1
        Next e
    End If
    ws.Columns("A").AutoFit
    ws.Columns("A").ColumnWidth = 100
End Sub
