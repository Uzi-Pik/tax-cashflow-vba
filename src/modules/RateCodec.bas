Attribute VB_Name = "RateCodec"
Option Explicit

Public Sub LatestUsdIls(ByVal csv As String, ByVal today As Date, ByRef observed As Date, ByRef fx As Double)
    Dim rows As Collection, headers As Collection, row As Collection, dates As New Collection
    Dim i As Long, r As Long, dateCol As Long, valueCol As Long, codeCol As Long
    Dim d As Date, v As Double, bestD As Date, bestV As Double, prior As Variant
    If Len(csv) > 200000 Then Err.Raise 5, "RateCodec", "Market feed exceeds size limit"
    Set rows = CsvRecords(csv)
    If rows.Count > 12 Then Err.Raise 5, "RateCodec", "Unexpected observation count"
    If rows.Count < 2 Then Err.Raise 5, "RateCodec", "Market feed has no observations"
    Set headers = rows(1)
    For i = 1 To headers.Count
        Select Case UCase$(Trim$(CStr(headers(i))))
        Case "SERIES_CODE"
            If codeCol <> 0 Then Err.Raise 5, "RateCodec", "Duplicate series header"
            codeCol = i
        Case "TIME_PERIOD"
            If dateCol <> 0 Then Err.Raise 5, "RateCodec", "Duplicate date header"
            dateCol = i
        Case "OBS_VALUE"
            If valueCol <> 0 Then Err.Raise 5, "RateCodec", "Duplicate value header"
            valueCol = i
        End Select
    Next i
    If dateCol = 0 Or valueCol = 0 Or codeCol = 0 Then Err.Raise 5, "RateCodec", "Unexpected market feed headers"
    For r = 2 To rows.Count
        Set row = rows(r)
        If row.Count <> headers.Count Then Err.Raise 5, "RateCodec", "Market feed row length does not match header"
        If CStr(row(codeCol)) <> "RER_USD_ILS" Then Err.Raise 5, "RateCodec", "Wrong FX series"
        d = IsoDate(CStr(row(dateCol)))
        For Each prior In dates
            If CDate(prior) = d Then Err.Raise 5, "RateCodec", "Duplicate observation date"
        Next prior
        dates.Add d
        If d > DateSerial(Year(today), Month(today), Day(today)) Then Err.Raise 5, "RateCodec", "Future-dated observation"
        v = InvariantNumber(CStr(row(valueCol)))
        If v < 0.1 Or v > 30 Then Err.Raise 5, "RateCodec", "FX observation outside permitted range"
        If d > bestD Then bestD = d: bestV = v
    Next r
    observed = bestD: fx = bestV
End Sub
