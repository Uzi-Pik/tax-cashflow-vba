Attribute VB_Name = "CashModel"
Option Explicit

Public Const VisibleMonths As Long = 6
Public Const HistoryMonths As Long = 18

Public Type Assumptions
    RevenueGrowth As Double
    CostGrowth As Double
    ReserveRate As Double
    Shock As Double
    Fx As Double
End Type

Public Type Projection
    MonthLabels(1 To 12) As String
    Actual(1 To 6) As Double
    Low(1 To 6) As Double
    Base(1 To 6) As Double
    High(1 To 6) As Double
    Reserve(1 To 6) As Double
    NetRevenue As Double
    BaseTotal As Double
    LowTotal As Double
    HighTotal As Double
    ReserveTotal As Double
    GrossUsd As Double
    WorstMonth As Double
    BacktestWape As Double
    BacktestReady As Boolean
    Sensitivity(1 To 3, 1 To 3) As Double
End Type

Public Function MonthFloor(ByVal d As Date) As Date
    MonthFloor = DateSerial(Year(d), Month(d), 1)
End Function

Public Sub CheckAssumptions(ByRef a As Assumptions)
    If a.RevenueGrowth < -0.75 Or a.RevenueGrowth > 2 Then Err.Raise 5, "CashModel", "Revenue growth: use -75 to 200 percent"
    If a.CostGrowth < -0.75 Or a.CostGrowth > 2 Then Err.Raise 5, "CashModel", "Cost growth: use -75 to 200 percent"
    If a.ReserveRate < 0 Or a.ReserveRate > 1 Then Err.Raise 5, "CashModel", "Reserve: use 0 to 100 percent"
    If a.Shock < 0 Or a.Shock > 0.5 Then Err.Raise 5, "CashModel", "Stress: use 0 to 50 percent"
    If a.Fx < 0.1 Or a.Fx > 30 Then Err.Raise 5, "CashModel", "USD/ILS is outside the supported range"
End Sub

' h: history slots oldest first; columns ILS receipts, USD receipts, ILS spending,
' USD spending, booked ILS receipts, booked ILS spending, valid posting count.
Public Sub BuildProjection(ByRef h() As Double, ByVal cutoff As Date, ByRef a As Assumptions, ByRef p As Projection)
    Dim m As Long, j As Long, k As Long, row As Long, r As Long, f As Long
    Dim rev As Double, cost As Double, revIls As Double, revUsd As Double
    Dim costIls As Double, costUsd As Double, actualGross As Double, expectedGross As Double
    Dim sumActual As Double, sumError As Double, shockRate As Double, scenarioFx As Double
    CheckAssumptions a
    p.NetRevenue = 0: p.BaseTotal = 0: p.LowTotal = 0: p.HighTotal = 0
    p.ReserveTotal = 0: p.GrossUsd = 0: p.WorstMonth = 0: p.BacktestWape = 0
    p.BacktestReady = True
    For r = 1 To 3
        For f = 1 To 3
            p.Sensitivity(r, f) = 0
        Next f
    Next r
    cutoff = MonthFloor(cutoff)
    For m = 1 To VisibleMonths
        j = HistoryMonths - VisibleMonths + m
        k = j - 12
        row = HistoryMonths - 12 + m
        If h(row, 7) = 0 Or h(j, 7) = 0 Then
            Err.Raise 5, "CashModel", "A required history month has no postings. Confirm the ledger is complete."
        End If
        p.MonthLabels(m) = Format$(DateAdd("m", m - VisibleMonths, cutoff), "yyyy-mm")
        p.MonthLabels(m + VisibleMonths) = Format$(DateAdd("m", m, cutoff), "yyyy-mm")
        p.Actual(m) = h(j, 5) - h(j, 6)
        If h(k, 7) = 0 Then p.BacktestReady = False
        actualGross = h(j, 5): expectedGross = h(k, 5)
        sumError = sumError + Abs(actualGross - expectedGross)
        sumActual = sumActual + actualGross
        revIls = h(row, 1) * (1 + a.RevenueGrowth): revUsd = h(row, 2) * (1 + a.RevenueGrowth)
        costIls = h(row, 3) * (1 + a.CostGrowth): costUsd = h(row, 4) * (1 + a.CostGrowth)
        rev = revIls + a.Fx * revUsd: cost = costIls + a.Fx * costUsd
        p.NetRevenue = p.NetRevenue + rev
        p.GrossUsd = p.GrossUsd + revUsd - costUsd
        p.Base(m) = rev - cost
        p.Low(m) = rev * (1 - a.Shock) - cost * (1 + a.Shock / 2)
        p.High(m) = rev * (1 + a.Shock) - cost * (1 - a.Shock / 2)
        p.Reserve(m) = 0
        If p.Base(m) > 0 Then p.Reserve(m) = p.Base(m) * a.ReserveRate
        If m = 1 Or p.Low(m) < p.WorstMonth Then p.WorstMonth = p.Low(m)
        p.BaseTotal = p.BaseTotal + p.Base(m): p.LowTotal = p.LowTotal + p.Low(m)
        p.HighTotal = p.HighTotal + p.High(m): p.ReserveTotal = p.ReserveTotal + p.Reserve(m)
        For r = 1 To 3
            shockRate = (r - 2) * a.Shock
            For f = 1 To 3
                scenarioFx = a.Fx * (1 + (f - 2) * 0.05)
                p.Sensitivity(r, f) = p.Sensitivity(r, f) + (revIls + scenarioFx * revUsd) * (1 + shockRate) - (costIls + scenarioFx * costUsd) * (1 - shockRate / 2)
            Next f
        Next r
    Next m
    If sumActual <= 0 Then p.BacktestReady = False
    If p.BacktestReady Then p.BacktestWape = sumError / sumActual
End Sub
