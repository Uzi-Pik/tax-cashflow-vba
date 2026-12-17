Attribute VB_Name = "Verification"
Option Explicit
Private n As Long

' Run on a fresh copy via Developer > Macros. No network request or disk write.
Public Sub VerifyOffline()
    On Error GoTo Failed
    MsgBox RunPortfolioChecks(), vbInformation, "Tax cash flow checks"
    Exit Sub
Failed:
    MsgBox "Check failed: " & Err.Description, vbExclamation, "Tax cash flow checks"
End Sub

Public Function RunPortfolioChecks(Optional ByVal verifyChart As Boolean = False, Optional ByVal verifyLive As Boolean = False) As String
    Dim csv As String, d As Date, rate As Double, h() As Double, p As Projection, a As Assumptions
    Dim msg As String, picture As Object, cutoff As Date, f As Object, snapshot As Variant
    Dim market As Range, failureCode As Long, failureText As String
    n = 0
    csv = "OBS_VALUE,COMMENTS,SERIES_CODE,TIME_PERIOD" & vbCrLf & _
        "3.50,""two, words"",RER_USD_ILS,2026-11-30" & vbCrLf & _
        "3.40,older,RER_USD_ILS,2026-11-29"
    LatestUsdIls csv, DateSerial(2026, 12, 1), d, rate
    Require d = DateSerial(2026, 11, 30), "Latest date despite unsorted input"
    Approx rate, 3.5, "Decimal and quoted field parsing"
    Require RejectFeed("SERIES_CODE,TIME_PERIOD,OBS_VALUE" & vbLf & "OTHER,2026-11-30,3.5"), "Reject wrong series"
    Require RejectFeed("SERIES_CODE,TIME_PERIOD,OBS_VALUE" & vbLf & "RER_USD_ILS,2026-12-02,3.5"), "Reject future date"
    Require RejectFeed(csv & vbLf & "3.51,duplicate,RER_USD_ILS,2026-11-30"), "Reject duplicate date"
    Require RejectFeed("SERIES_CODE,TIME_PERIOD,OBS_VALUE" & vbLf & "RER_USD_ILS,2026-02-31,3.5"), "Reject invalid calendar day"
    Require RejectFeed("<html>not a feed</html>"), "Reject HTML"
    a.RevenueGrowth = 0.08: a.CostGrowth = 0.06: a.ReserveRate = 0.25: a.Shock = 0.12: a.Fx = 3.45
    cutoff = LedgerCutoff()
    LoadHistory "", cutoff, h
    BuildProjection h, cutoff, a, p
    Approx p.BaseTotal, 697223.10564, "All-client base total matches independent calculation"
    Approx p.LowTotal, 259443.9092052, "All-client downside"
    Approx p.HighTotal, 1135002.3020748, "All-client upside"
    Approx p.ReserveTotal, 174305.77641, "All-client planning reserve"
    Approx p.GrossUsd, 37829.8072, "Forecast net USD exposure"
    Approx p.BacktestWape, 0.078308966494, "Receipts WAPE"
    Approx p.BaseTotal, p.Sensitivity(2, 2), "Sensitivity center equals base"
    Require p.MonthLabels(7) = "2026-12" And p.MonthLabels(12) = "2027-05", "Forecast crosses year correctly"
    Require p.LowTotal < p.BaseTotal And p.BaseTotal < p.HighTotal, "Scenarios ordered"
    LoadHistory "C101", cutoff, h
    BuildProjection h, cutoff, a, p
    Require p.BaseTotal > 0 And p.BaseTotal < 697223.10564, "Single-client roll-up"
    Require RejectAssumption(a), "Reject unsupported growth"
    If verifyChart Then
        Set picture = RenderForecast(p, msg)
        Require Not picture Is Nothing, "Excel chart GIF: " & msg
        Set f = VBA.UserForms.Add("frmWorkbench")
        Require Len(f.Controls("lblBase").Caption) > 1, "UserForm initializes and calculates"
        Unload f
    End If
    If verifyLive Then
        Set market = ThisWorkbook.Worksheets("Market").Range("B4:E4")
        snapshot = market.Value2
        On Error GoTo RestoreCache
        RefreshUsdIls
        Require market.Cells(1, 3).Value2 = "BOI", "Live market refresh"
        market.Value2 = snapshot
        On Error GoTo 0
    End If
    RunPortfolioChecks = CStr(n) & " workbook checks passed"
    Exit Function
RestoreCache:
    failureCode = Err.Number: failureText = Err.Description
    market.Value2 = snapshot
    Err.Raise failureCode, "Verification", failureText
End Function

Private Sub Approx(ByVal observed As Double, ByVal target As Double, ByVal label As String)
    Require Abs(observed - target) < 0.005, label & " (found " & observed & ", expected " & target & ")"
End Sub

Private Sub Require(ByVal ok As Boolean, ByVal label As String)
    If Not ok Then Err.Raise 513, "Verification", label
    n = n + 1
End Sub

Private Function RejectFeed(ByVal csv As String) As Boolean
    Dim d As Date, x As Double
    On Error GoTo Rejected
    LatestUsdIls csv, DateSerial(2026, 12, 1), d, x
    Exit Function
Rejected:
    RejectFeed = True
End Function

Private Function RejectAssumption(ByRef a As Assumptions) As Boolean
    On Error GoTo Rejected
    a.RevenueGrowth = -1
    CheckAssumptions a
    Exit Function
Rejected:
    a.RevenueGrowth = 0.08
    RejectAssumption = True
End Function
