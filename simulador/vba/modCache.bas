Attribute VB_Name = "modCache"
'===============================================================================
' Módulo   : modCache
' Propósito: Jerarquía de caché multinivel (direcciones FÍSICAS).
'
'   L1I : 1 línea x 8 B  (solo instrucciones: flujo del PC)
'   L1D : 1 línea x 8 B  (solo datos: operandos y variables)
'   L2  : 4 líneas x 8 B = 32 B, unificada, totalmente asociativa, reemplazo LRU
'
'   tag    = PA \ 8      (número de línea física, 0..31)
'   offset = PA mod 8
'
'   Política de escritura: write-through + write-allocate (la RAM siempre queda
'   actualizada; la coherencia con la memoria virtual se mantiene con el Dirty
'   bit de la página).
'===============================================================================
Option Explicit

Public Function CacheRead(ByVal pa As Long, ByVal isInstr As Boolean) As Long
    Dim tag As Long, off As Long
    tag = pa \ LINE_SIZE
    off = pa Mod LINE_SIZE
    If isInstr Then
        If gL1I_V = 1 And gL1I_Tag = tag Then
            gStat(ST_L1I_H) = gStat(ST_L1I_H) + 1
            gIndL1I = "HIT"
        Else
            gStat(ST_L1I_M) = gStat(ST_L1I_M) + 1
            gIndL1I = "MISS"
            FillL1 True, tag
        End If
        CacheRead = gL1I(off)
    Else
        If gL1D_V = 1 And gL1D_Tag = tag Then
            gStat(ST_L1D_H) = gStat(ST_L1D_H) + 1
            gIndL1D = "HIT"
        Else
            gStat(ST_L1D_M) = gStat(ST_L1D_M) + 1
            gIndL1D = "MISS"
            FillL1 False, tag
        End If
        CacheRead = gL1D(off)
    End If
End Function

Public Sub CacheWrite(ByVal pa As Long, ByVal value As Long)
    Dim tag As Long, off As Long, i As Long
    tag = pa \ LINE_SIZE
    off = pa Mod LINE_SIZE
    If gL1D_V = 1 And gL1D_Tag = tag Then
        gStat(ST_L1D_H) = gStat(ST_L1D_H) + 1
        gIndL1D = "HIT"
    Else
        gStat(ST_L1D_M) = gStat(ST_L1D_M) + 1
        gIndL1D = "MISS"
        FillL1 False, tag                      ' write-allocate
    End If
    gL1D(off) = value
    ' write-through: L2 y RAM quedan siempre consistentes
    For i = 0 To L2_LINES - 1
        If gL2_V(i) = 1 And gL2_Tag(i) = tag Then gL2(i, off) = value: gL2_Age(i) = gTime
    Next i
    ' código auto-modificable: mantener L1I coherente
    If gL1I_V = 1 And gL1I_Tag = tag Then gL1I(off) = value
    gRam(pa) = value
End Sub

' Rellena L1I o L1D con la línea "tag" obtenida desde L2 (que a su vez puede
' fallar y traerla desde la RAM).
Private Sub FillL1(ByVal isInstr As Boolean, ByVal tag As Long)
    Dim ln As Long, k As Long
    gStat(ST_PENALTY) = gStat(ST_PENALTY) + T_L2
    ln = L2Lookup(tag)
    For k = 0 To LINE_SIZE - 1
        If isInstr Then gL1I(k) = gL2(ln, k) Else gL1D(k) = gL2(ln, k)
    Next k
    If isInstr Then
        gL1I_V = 1: gL1I_Tag = tag
    Else
        gL1D_V = 1: gL1D_Tag = tag
    End If
End Sub

' Busca la línea en L2. En caso de fallo la carga desde RAM sobre la línea
' inválida o, si no hay, sobre la menos recientemente usada (LRU).
Private Function L2Lookup(ByVal tag As Long) As Long
    Dim i As Long, victim As Long, k As Long
    For i = 0 To L2_LINES - 1
        If gL2_V(i) = 1 And gL2_Tag(i) = tag Then
            gStat(ST_L2_H) = gStat(ST_L2_H) + 1
            gIndL2 = "HIT"
            gL2_Age(i) = gTime
            L2Lookup = i
            Exit Function
        End If
    Next i
    gStat(ST_L2_M) = gStat(ST_L2_M) + 1
    gStat(ST_PENALTY) = gStat(ST_PENALTY) + T_RAM
    gIndL2 = "MISS"
    victim = -1
    For i = 0 To L2_LINES - 1
        If gL2_V(i) = 0 Then victim = i: Exit For
    Next i
    If victim < 0 Then
        victim = 0
        For i = 1 To L2_LINES - 1
            If gL2_Age(i) < gL2_Age(victim) Then victim = i
        Next i
    End If
    For k = 0 To LINE_SIZE - 1
        gL2(victim, k) = gRam(tag * LINE_SIZE + k)
    Next k
    gL2_V(victim) = 1
    gL2_Tag(victim) = tag
    gL2_Age(victim) = gTime
    L2Lookup = victim
End Function

' Invalida una línea física en todos los niveles
Public Sub InvalidateLine(ByVal tag As Long)
    Dim i As Long
    If gL1I_V = 1 And gL1I_Tag = tag Then gL1I_V = 0
    If gL1D_V = 1 And gL1D_Tag = tag Then gL1D_V = 0
    For i = 0 To L2_LINES - 1
        If gL2_V(i) = 1 And gL2_Tag(i) = tag Then gL2_V(i) = 0
    Next i
End Sub

' Al desalojar un marco se invalidan sus 4 líneas (32 B / 8 B)
Public Sub InvalidateFrame(ByVal frame As Long)
    Dim t As Long
    For t = frame * (PAGE_SIZE \ LINE_SIZE) To frame * (PAGE_SIZE \ LINE_SIZE) + (PAGE_SIZE \ LINE_SIZE) - 1
        InvalidateLine t
    Next t
End Sub

Public Sub ResetCaches()
    Dim i As Long, k As Long
    gL1I_V = 0: gL1I_Tag = 0: gL1D_V = 0: gL1D_Tag = 0
    For k = 0 To LINE_SIZE - 1: gL1I(k) = 0: gL1D(k) = 0: Next k
    For i = 0 To L2_LINES - 1
        gL2_V(i) = 0: gL2_Tag(i) = 0: gL2_Age(i) = 0
        For k = 0 To LINE_SIZE - 1: gL2(i, k) = 0: Next k
    Next i
End Sub

Public Function HitRate(ByVal hits As Long, ByVal misses As Long) As Double
    If hits + misses = 0 Then HitRate = 0 Else HitRate = hits / (hits + misses)
End Function
