Option Explicit
Private mClients As Variant
Private mReady As Boolean
Private mBusy As Boolean

Private Sub UserForm_Initialize()
    Dim settings As Range, factor As Double, initialWidth As Single, initialHeight As Single
    On Error GoTo Failed
    initialWidth = Me.Width: initialHeight = Me.Height
    factor = Application.Min(1#, (Application.UsableWidth - 24) / initialWidth, (Application.UsableHeight - 36) / initialHeight)
    If factor >= 0.65 And factor < 1 Then
        Me.Zoom = Int(factor * 100)
        Me.Width = initialWidth * factor: Me.Height = initialHeight * factor
    End If
    lstClients.ColumnCount = 3: lstClients.ColumnWidths = "41 pt;115 pt;60 pt"
    lstMonths.ColumnCount = 5: lstMonths.ColumnWidths = "52 pt;62 pt;61 pt;62 pt;65 pt"
    lstMatrix.ColumnCount = 4: lstMatrix.ColumnWidths = "53 pt;71 pt;71 pt;74 pt"
    lstMonths.Locked = True: lstMatrix.Locked = True
    cmdRun.Default = True: cmdClose.Cancel = True
    txtSearch.ControlTipText = "Search client ID, name or line of work"
    Set settings = ThisWorkbook.Worksheets("Inputs").Range("B5:B9")
    txtRevenue.Text = Format$(settings.Cells(1, 1).Value2 * 100, "0.00")
    txtCost.Text = Format$(settings.Cells(2, 1).Value2 * 100, "0.00")
    txtReserve.Text = Format$(settings.Cells(3, 1).Value2 * 100, "0.00")
    txtShock.Text = Format$(settings.Cells(4, 1).Value2 * 100, "0.00")
    txtFx.Text = Format$(settings.Cells(5, 1).Value2, "0.0000")
    chkManual.Value = False: txtFx.Enabled = False
    mClients = LedgerClients()
    mReady = True
    FilterClients
    RunModel
    Exit Sub
Failed:
    lblStatus.Caption = "Setup: " & Err.Description
End Sub

Private Sub txtSearch_Change()
    If mReady And Not mBusy Then FilterClients
End Sub

Private Sub lstClients_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If mReady And Not mBusy Then RunModel
End Sub

Private Sub FilterClients()
    Dim q As String, r As Long, key As String, kept As String, n As Long, selectRow As Long
    q = Trim$(txtSearch.Text)
    If lstClients.ListIndex >= 0 Then kept = CStr(lstClients.List(lstClients.ListIndex, 0))
    lstClients.Clear: selectRow = -1
    If Len(q) = 0 Then
        lstClients.AddItem "": lstClients.List(0, 1) = "All demo clients"
    End If
    For r = 1 To UBound(mClients, 1)
        key = CStr(mClients(r, 1))
        If InStr(1, key & " " & mClients(r, 2) & " " & mClients(r, 3), q, vbTextCompare) > 0 Or Len(q) = 0 Then
            lstClients.AddItem key: n = lstClients.ListCount - 1
            lstClients.List(n, 1) = CStr(mClients(r, 2)): lstClients.List(n, 2) = CStr(mClients(r, 3))
            If StrComp(kept, key, vbTextCompare) = 0 Then selectRow = n
        End If
    Next r
    If lstClients.ListCount > 0 Then
        If selectRow < 0 Then selectRow = 0
        lstClients.ListIndex = selectRow
    Else
        ClearOutput
        lblStatus.Caption = "No matching clients. Clear or change the search."
    End If
    lblMatches.Caption = lstClients.ListCount & " listed | Double-click to calculate"
End Sub

Private Sub chkManual_Click()
    txtFx.Enabled = chkManual.Value
End Sub

Private Sub cmdRun_Click()
    If Not mBusy Then RunModel
End Sub

Private Sub cmdRefresh_Click()
    Dim why As String
    If mBusy Then Exit Sub
    mBusy = True: ToggleActions False
    On Error GoTo Failed
    lblStatus.Caption = "Requesting the representative USD/ILS rate..."
    Me.Repaint
    RefreshUsdIls
    chkManual.Value = False
    ToggleActions True: mBusy = False
    RunModel
    Exit Sub
Failed:
    why = Err.Description
    lblStatus.Caption = "Refresh failed; previous FX input kept. " & why
    ToggleActions True: mBusy = False
End Sub

Private Sub ToggleActions(ByVal enabled As Boolean)
    cmdRun.Enabled = enabled: cmdRefresh.Enabled = enabled
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub RunModel()
    Dim a As Assumptions, p As Projection, h() As Double, cutoff As Date
    Dim key As String, fxLabel As String, chartNote As String, picture As Object, label As String
    Dim i As Long, r As Long, f As Long, pctError As String
    If Not mReady Then Exit Sub
    ClearOutput
    If lstClients.ListIndex < 0 Then
        lblStatus.Caption = "Choose a client before calculating."
        Exit Sub
    End If
    On Error GoTo Failed
    key = CStr(lstClients.List(lstClients.ListIndex, 0)): label = CStr(lstClients.List(lstClients.ListIndex, 1))
    a.RevenueGrowth = InvariantNumber(NormalizeDecimal(txtRevenue.Text)) / 100#
    a.CostGrowth = InvariantNumber(NormalizeDecimal(txtCost.Text)) / 100#
    a.ReserveRate = InvariantNumber(NormalizeDecimal(txtReserve.Text)) / 100#
    a.Shock = InvariantNumber(NormalizeDecimal(txtShock.Text)) / 100#
    If chkManual.Value Then
        a.Fx = InvariantNumber(NormalizeDecimal(txtFx.Text)): fxLabel = "Manual rate | " & Format$(a.Fx, "0.0000") & " ILS per USD"
    Else
        If Not ReadMarket(a.Fx, fxLabel) Then
            If Len(fxLabel) = 0 Then fxLabel = "No usable FX snapshot. Refresh or enter a manual rate."
            Err.Raise 5, "frmWorkbench", fxLabel
        End If
        txtFx.Text = Format$(a.Fx, "0.0000")
    End If
    cutoff = LedgerCutoff()
    LoadHistory key, cutoff, h
    BuildProjection h, cutoff, a, p
    lblSelection.Caption = label & " | Closed through " & Format$(cutoff, "yyyy-mm")
    lblFx.Caption = fxLabel & " | Applies only to forecast"
    lblBase.Caption = Cash(p.BaseTotal): lblLow.Caption = Cash(p.LowTotal)
    lblReserveValue.Caption = Cash(p.ReserveTotal): lblAfterReserve.Caption = Cash(p.BaseTotal - p.ReserveTotal)
    pctError = "n/a": If p.BacktestReady Then pctError = Format$(p.BacktestWape, "0.0%")
    lblStats.Caption = "Receipts WAPE " & pctError & "  |  Net USD exposure " & Cash(p.GrossUsd) & " USD  |  Worst downside month " & Cash(p.WorstMonth) & " ILS"
    For i = 1 To 6
        lstMonths.AddItem p.MonthLabels(i + 6)
        lstMonths.List(i - 1, 1) = Cash(p.Low(i)): lstMonths.List(i - 1, 2) = Cash(p.Base(i))
        lstMonths.List(i - 1, 3) = Cash(p.High(i)): lstMonths.List(i - 1, 4) = Cash(p.Reserve(i))
    Next i
    For r = 1 To 3
        lstMatrix.AddItem Format$((r - 2) * a.Shock, "0%")
        For f = 1 To 3
            lstMatrix.List(r - 1, f) = Cash(p.Sensitivity(r, f))
        Next f
    Next r
    Set picture = RenderForecast(p, chartNote)
    If Not picture Is Nothing Then Set imgForecast.Picture = picture
    lblStatus.Caption = "Forecast calculated. Reserve is a planning input, not tax due. " & chartNote
    Exit Sub
Failed:
    ClearOutput
    lblStatus.Caption = "Forecast not calculated: " & Err.Description
End Sub

Private Sub ClearOutput()
    lblSelection.Caption = "No calculated result"
    lblBase.Caption = "-": lblLow.Caption = "-": lblReserveValue.Caption = "-": lblAfterReserve.Caption = "-"
    lblStats.Caption = "": lblFx.Caption = ""
    lstMonths.Clear: lstMatrix.Clear
    Set imgForecast.Picture = Nothing
End Sub

Private Function NormalizeDecimal(ByVal s As String) As String
    Dim sep As String
    sep = Application.International(xlDecimalSeparator)
    NormalizeDecimal = Trim$(s)
    If sep <> "." Then NormalizeDecimal = Replace(NormalizeDecimal, sep, ".")
End Function

Private Function Cash(ByVal value As Double) As String
    Cash = Format$(value, "#,##0;(#,##0);0")
End Function
