Attribute VB_Name = "modLog"
'===============================================================================
' Módulo   : modLog
' Propósito: Log cronológico de micro-operaciones, historial por instrucción
'            para los gráficos estadísticos y actualización de los gráficos.
'===============================================================================
Option Explicit

Private Const HIST_HEADER_ROW As Long = 30

Private Function LogSheet() As Worksheet
    Set LogSheet = ThisWorkbook.Worksheets(SH_LOG)
End Function

Private Function StatsSheet() As Worksheet
    Set StatsSheet = ThisWorkbook.Worksheets(SH_STATS)
End Function

' Registra el micro-paso recién ejecutado
Public Sub LogMicro()
    Dim i As Long, act As String, v As Double
    For i = 0 To NUM_SIGNALS - 1
        If gCW(i) = 1 Then act = act & SignalName(i) & " ": v = v + 2 ^ (NUM_SIGNALS - 1 - i)
    Next i
    WriteLogRow gPhase, gMicroDesc, Right$("000000" & Hex$(CLng(v)), 6), Trim$(act), _
                IIf(gBusInt < 0, "Z", Hex3(gBusInt)), IIf(gBusAddr < 0, "Z", Hex3(gBusAddr)), _
                IIf(gBusData < 0, "Z", Hex2(gBusData)), gEvent & CacheEventText()
End Sub

Private Function CacheEventText() As String
    Dim s As String
    If gIndL1I <> "-" Then s = s & " L1I:" & gIndL1I
    If gIndL1D <> "-" Then s = s & " L1D:" & gIndL1D
    If gIndL2 <> "-" Then s = s & " L2:" & gIndL2
    CacheEventText = Trim$(s)
End Function

' Fila libre de evento (errores, ediciones en vivo, cargas de programa)
Public Sub AppendLogRow(ByVal phase As String, ByVal desc As String, ByVal evt As String)
    WriteLogRow phase, desc, "000000", "", "Z", "Z", "Z", evt
End Sub

Private Sub WriteLogRow(ByVal phase As String, ByVal desc As String, ByVal cwHex As String, ByVal sigs As String, _
                        ByVal bi As String, ByVal ba As String, ByVal bd As String, ByVal evt As String)
    Dim ws As Worksheet, r As Long, v(1 To 1, 1 To 10) As Variant
    Set ws = LogSheet()
    r = ws.Cells(ws.rows.Count, 1).End(xlUp).Row + 1
    If r > MAX_LOG_ROWS + 1 Then Exit Sub
    v(1, 1) = r - 1
    v(1, 2) = gStat(ST_CYCLES)
    v(1, 3) = phase
    v(1, 4) = desc
    v(1, 5) = cwHex
    v(1, 6) = sigs
    v(1, 7) = bi
    v(1, 8) = ba
    v(1, 9) = bd
    v(1, 10) = evt
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 10)).value = v
End Sub

Public Sub ClearLog()
    Dim ws As Worksheet
    Set ws = LogSheet()
    ws.Range("A2:J" & ws.rows.Count).ClearContents
End Sub

'-------------------------------------------------------------------------------
' Historial por instrucción (alimenta los gráficos de evolución)
'-------------------------------------------------------------------------------
Public Sub AppendHistory()
    Dim ws As Worksheet, n As Long, v(1 To 1, 1 To 9) As Variant
    Set ws = StatsSheet()
    n = gStat(ST_INSTR)
    If n < 1 Or n > MAX_HIST_ROWS Then Exit Sub
    v(1, 1) = n
    v(1, 2) = Hex3(gInstrPC) & "h"
    v(1, 3) = Disasm(gIR, gOp1, gOp2)
    v(1, 4) = Split(v(1, 3) & " ", " ")(0)
    v(1, 5) = HitRate(gStat(ST_L1I_H), gStat(ST_L1I_M))
    v(1, 6) = HitRate(gStat(ST_L1D_H), gStat(ST_L1D_M))
    v(1, 7) = HitRate(gStat(ST_L2_H), gStat(ST_L2_M))
    v(1, 8) = gStat(ST_PF)
    v(1, 9) = gStat(ST_CYCLES)
    ws.Range(ws.Cells(HIST_HEADER_ROW + n, 1), ws.Cells(HIST_HEADER_ROW + n, 9)).value = v
End Sub

Public Sub ClearHistory()
    Dim ws As Worksheet
    Set ws = StatsSheet()
    ws.Range(ws.Cells(HIST_HEADER_ROW + 1, 1), ws.Cells(HIST_HEADER_ROW + MAX_HIST_ROWS + 5, 9)).ClearContents
End Sub

' Ajusta el rango de las series de los gráficos de evolución al número de
' instrucciones ejecutadas (los gráficos de resumen se actualizan solos).
Public Sub RefreshCharts()
    Dim ws As Worksheet, n As Long, co As ChartObject, x As Range
    On Error GoTo done
    Set ws = StatsSheet()
    n = gStat(ST_INSTR)
    If n > MAX_HIST_ROWS Then n = MAX_HIST_ROWS
    If n < 1 Then n = 1
    Set x = ws.Range(ws.Cells(HIST_HEADER_ROW + 1, 1), ws.Cells(HIST_HEADER_ROW + n, 1))
    Set co = ws.ChartObjects("chHR")
    With co.Chart
        .SeriesCollection(1).Values = x.Offset(0, 4)
        .SeriesCollection(1).XValues = x
        .SeriesCollection(2).Values = x.Offset(0, 5)
        .SeriesCollection(2).XValues = x
        .SeriesCollection(3).Values = x.Offset(0, 6)
        .SeriesCollection(3).XValues = x
    End With
    Set co = ws.ChartObjects("chPF")
    With co.Chart
        .SeriesCollection(1).Values = x.Offset(0, 7)
        .SeriesCollection(1).XValues = x
    End With
done:
End Sub
