Attribute VB_Name = "UiBridge"
Option Explicit

Public Sub OpenTaxWorkbench()
    On Error GoTo Failed
    frmWorkbench.Show
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "Tax cash flow"
End Sub

Public Function RenderForecast(ByRef p As Projection, ByRef msg As String) As Object
    Dim canvas As Worksheet, prior As Object, co As ChartObject, ch As Chart, fs As Object, path As String
    Dim actual(1 To 12) As Variant, base(1 To 12) As Variant, low(1 To 12) As Variant, high(1 To 12) As Variant
    Dim moneyMonth(1 To 12) As String, i As Long
    On Error GoTo Failed
    For i = 1 To 12
        actual(i) = CVErr(xlErrNA): base(i) = CVErr(xlErrNA): low(i) = CVErr(xlErrNA): high(i) = CVErr(xlErrNA)
        moneyMonth(i) = Right$(p.MonthLabels(i), 2) & "/" & Mid$(p.MonthLabels(i), 3, 2)
        If i <= 6 Then
            actual(i) = p.Actual(i) / 1000#
        Else
            base(i) = p.Base(i - 6) / 1000#: low(i) = p.Low(i - 6) / 1000#: high(i) = p.High(i - 6) / 1000#
        End If
    Next i
    Set fs = CreateObject("Scripting.FileSystemObject")
    path = fs.BuildPath(fs.GetSpecialFolder(2).Path, fs.GetTempName & ".gif")
    Set prior = Application.ActiveSheet
    Set canvas = ThisWorkbook.Worksheets("ChartCanvas")
    canvas.Activate
    Set co = canvas.ChartObjects.Add(8, 32, 625, 270)
    Set ch = co.Chart: ch.ChartType = xlLineMarkers
    Do While ch.SeriesCollection.Count > 0: ch.SeriesCollection(1).Delete: Loop
    AddLine ch, "Booked", moneyMonth, actual, RGB(60, 70, 84), False
    AddLine ch, "Base", moneyMonth, base, RGB(26, 109, 95), False
    AddLine ch, "Downside", moneyMonth, low, RGB(155, 72, 55), True
    AddLine ch, "Upside", moneyMonth, high, RGB(53, 94, 146), True
    ch.HasTitle = True: ch.ChartTitle.Text = "Operating cash before reserve | ILS thousands"
    ch.HasLegend = True: ch.Legend.Position = xlLegendPositionBottom
    ch.Axes(xlCategory).TickLabels.Font.Size = 9
    ch.Axes(xlValue).TickLabels.NumberFormat = "0.0"
    ch.Axes(xlCategory).TickLabelPosition = xlTickLabelPositionLow
    ch.Refresh
    If Not ch.Export(path, "GIF") Then Err.Raise 5, "UiBridge", "Chart export did not return an image"
    If fs.GetFile(path).Size < 300 Then Err.Raise 5, "UiBridge", "Chart export image is unexpectedly small"
    Set RenderForecast = LoadPicture(path)
    GoTo Clean
Failed:
    msg = "Chart unavailable: " & Err.Description & ". Forecast values remain usable."
Clean:
    On Error Resume Next
    If Not co Is Nothing Then co.Delete
    If Len(path) > 0 Then fs.DeleteFile path, True
    If Not prior Is Nothing Then prior.Activate
    On Error GoTo 0
End Function

Private Sub AddLine(ByVal ch As Chart, ByVal title As String, ByRef xs() As String, ByRef ys() As Variant, ByVal rgbColor As Long, ByVal dashed As Boolean)
    Dim series As Series
    Set series = ch.SeriesCollection.NewSeries
    series.Name = title: series.XValues = xs: series.Values = ys
    series.Format.Line.ForeColor.RGB = rgbColor: series.Format.Line.Weight = 2
    series.MarkerStyle = xlMarkerStyleCircle: series.MarkerSize = 5
    series.MarkerBackgroundColor = rgbColor: series.MarkerForegroundColor = rgbColor
    If dashed Then series.Format.Line.DashStyle = 4
End Sub
