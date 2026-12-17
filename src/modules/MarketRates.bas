Attribute VB_Name = "MarketRates"
Option Explicit

Public Const OfficialEndpoint As String = "https://edge.boi.gov.il/FusionEdgeServer/sdmx/v2/data/dataflow/BOI.STATISTICS/EXR/1.0/RER_USD_ILS?format=csv&lastNObservations=10"
Private lastAttempt As Date

Public Sub RefreshUsdIls()
    Dim req As Object, observed As Date, fx As Double, old As Variant, values(1 To 1, 1 To 4) As Variant
    If lastAttempt <> 0 Then
        If DateDiff("s", lastAttempt, Now) >= 0 And DateDiff("s", lastAttempt, Now) < 30 Then
            Err.Raise 5, "MarketRates", "Wait 30 seconds before another refresh."
        End If
    End If
    lastAttempt = Now
    Set req = CreateObject("WinHttp.WinHttpRequest.5.1")
    req.Open "GET", OfficialEndpoint, False
    req.Option(6) = False ' No cross-origin or same-origin redirects.
    req.SetTimeouts 3000, 4000, 5000, 7000
    req.SetRequestHeader "Accept", "text/csv"
    req.Send
    If req.Status <> 200 Then Err.Raise 5, "MarketRates", "Bank of Israel HTTP " & req.Status
    If InStr(1, req.GetResponseHeader("Content-Type"), "text/csv", vbTextCompare) = 0 Then
        Err.Raise 5, "MarketRates", "Expected a CSV response"
    End If
    LatestUsdIls CStr(req.ResponseText), Date, observed, fx
    If DateDiff("d", observed, Date) > 7 Then Err.Raise 5, "MarketRates", "Latest observation is over 7 days old. Existing cache kept."
    old = ThisWorkbook.Worksheets("Market").Range("B4:E4").Value2
    If CStr(old(1, 3)) = "BOI" Then
        If CDbl(observed) < CDbl(old(1, 1)) Then Err.Raise 5, "MarketRates", "Feed returned an older observation. Existing cache kept."
    End If
    values(1, 1) = CDbl(observed): values(1, 2) = fx: values(1, 3) = "BOI": values(1, 4) = CDbl(Now)
    ThisWorkbook.Worksheets("Market").Range("B4:E4").Value2 = values
End Sub

Public Function ReadMarket(ByRef fx As Double, ByRef label As String) As Boolean
    Dim a As Variant, d As Date
    a = ThisWorkbook.Worksheets("Market").Range("B4:E4").Value2
    If Not IsNumeric(a(1, 1)) Or Not IsNumeric(a(1, 2)) Then Exit Function
    d = CDate(a(1, 1)): fx = CDbl(a(1, 2))
    If fx < 0.1 Or fx > 30 Then Exit Function
    Select Case CStr(a(1, 3))
    Case "DEMO"
        label = "Fictional snapshot | " & Format$(d, "yyyy-mm-dd")
    Case "BOI"
        label = "Bank of Israel | " & Format$(d, "yyyy-mm-dd")
        If d > Date Then Exit Function
        If DateDiff("d", d, Date) > 7 Then
            label = label & " | STALE: switch to manual or refresh"
            Exit Function
        End If
    Case Else
        Exit Function
    End Select
    label = label & " | " & Format$(fx, "0.0000") & " ILS per USD"
    ReadMarket = True
End Function
