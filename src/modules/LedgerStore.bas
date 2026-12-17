Attribute VB_Name = "LedgerStore"
Option Explicit

Public Function LedgerCutoff() As Date
    Dim v As Variant
    v = ThisWorkbook.Worksheets("Inputs").Range("B4").Value
    If Not IsDate(v) Then Err.Raise 5, "LedgerStore", "Set a valid closed-month date in Inputs!B4"
    LedgerCutoff = MonthFloor(CDate(v))
End Function

Public Function LedgerClients() As Variant
    Dim lo As ListObject, a As Variant, r As Long, seen As Object, key As String
    Set lo = ThisWorkbook.Worksheets("Clients").ListObjects("tblClients")
    If lo.DataBodyRange Is Nothing Then Err.Raise 5, "LedgerStore", "No clients in tblClients"
    a = lo.DataBodyRange.Value2
    Set seen = CreateObject("Scripting.Dictionary"): seen.CompareMode = vbTextCompare
    For r = 1 To UBound(a, 1)
        key = Trim$(CStr(a(r, 1)))
        If Len(key) = 0 Or Len(Trim$(CStr(a(r, 2)))) = 0 Then Err.Raise 5, "LedgerStore", "Blank client ID or name"
        If seen.Exists(key) Then Err.Raise 5, "LedgerStore", "Duplicate client ID: " & key
        seen.Add key, True: a(r, 1) = key
    Next r
    LedgerClients = a
End Function

Public Sub LoadHistory(ByVal clientKey As String, ByVal cutoff As Date, ByRef data() As Double)
    Dim lo As ListObject, rows As Variant, clients As Variant, seen As Object, known As Object
    Dim r As Long, slot As Long, d As Date, first As Date, last As Date, key As String
    Dim ccy As String, kind As String, amount As Double, fx As Double, col As Long, bookedCol As Long, id As String
    clients = LedgerClients()
    Set known = CreateObject("Scripting.Dictionary"): known.CompareMode = vbTextCompare
    For r = 1 To UBound(clients, 1): known.Add CStr(clients(r, 1)), True: Next r
    If Len(clientKey) > 0 And Not known.Exists(clientKey) Then Err.Raise 5, "LedgerStore", "Unknown client ID"
    cutoff = MonthFloor(cutoff): first = DateAdd("m", 1 - HistoryMonths, cutoff): last = DateAdd("m", 1, cutoff)
    ReDim data(1 To HistoryMonths, 1 To 7)
    Set lo = ThisWorkbook.Worksheets("Ledger").ListObjects("tblLedger")
    If lo.DataBodyRange Is Nothing Then Err.Raise 5, "LedgerStore", "Ledger is empty"
    rows = lo.DataBodyRange.Value2
    Set seen = CreateObject("Scripting.Dictionary"): seen.CompareMode = vbTextCompare
    On Error GoTo BadRow
    For r = 1 To UBound(rows, 1)
        id = Trim$(CStr(rows(r, 1))): key = Trim$(CStr(rows(r, 2)))
        If Len(id) = 0 Or seen.Exists(id) Then Err.Raise 5, , "Blank or duplicate posting ID"
        seen.Add id, True
        If Not known.Exists(key) Then Err.Raise 5, , "Unknown client ID"
        If Not IsNumeric(rows(r, 3)) Then Err.Raise 5, , "Posting date must be an Excel date"
        If CDbl(rows(r, 3)) < 367 Or CDbl(rows(r, 3)) > 2958465# Then Err.Raise 5, , "Invalid posting date"
        d = CDate(rows(r, 3))
        kind = UCase$(Trim$(CStr(rows(r, 4)))): ccy = UCase$(Trim$(CStr(rows(r, 5))))
        If Not IsNumeric(rows(r, 6)) Or Not IsNumeric(rows(r, 7)) Then Err.Raise 5, , "Amount and booked FX must be numeric"
        amount = CDbl(rows(r, 6)): fx = CDbl(rows(r, 7))
        If amount <= 0 Or amount > 1000000000000# Then Err.Raise 5, , "Invalid positive amount"
        Select Case kind
        Case "RECEIPT"
            col = 1: bookedCol = 5
        Case "SPEND"
            col = 3: bookedCol = 6
        Case Else
            Err.Raise 5, , "Use RECEIPT or SPEND"
        End Select
        Select Case ccy
        Case "ILS"
            If fx <> 1 Then Err.Raise 5, , "ILS booked FX must be 1"
        Case "USD"
            If fx < 0.1 Or fx > 30 Then Err.Raise 5, , "USD booked FX is outside range"
            col = col + 1
        Case Else
            Err.Raise 5, , "Use ILS or USD"
        End Select
        If d >= first And d < last Then
            If Len(clientKey) = 0 Or StrComp(clientKey, key, vbTextCompare) = 0 Then
                slot = DateDiff("m", first, MonthFloor(d)) + 1
                data(slot, col) = data(slot, col) + amount
                data(slot, bookedCol) = data(slot, bookedCol) + amount * fx
                data(slot, 7) = data(slot, 7) + 1
            End If
        End If
    Next r
    Exit Sub
BadRow:
    Err.Raise 5, "LedgerStore", "Ledger table row " & r & ": " & Err.Description
End Sub
