Attribute VB_Name = "modTests"
'===============================================================================
' Módulo   : modTests
' Propósito: Pruebas automatizadas de regresión (calidad / cero deuda técnica).
'   - Ejecuta los 4 programas del catálogo hasta HLT y verifica registros,
'     memoria virtual, LCD, banderas y contadores de Page Fault.
'   - Verifica la REGLA DE ORO en cada ciclo: como máximo 1 emisor por bus.
'   - Verifica las alertas: opcode desconocido, acceso fuera de rango,
'     errores de sintaxis del ensamblador.
'   Uso: ejecutar la macro RunAllTests (Alt+F8). Devuelve un informe.
'===============================================================================
Option Explicit

Private mPass As Long, mFail As Long, mRep As String

Private Sub Check(ByVal cond As Boolean, ByVal desc As String)
    If cond Then
        mPass = mPass + 1
        mRep = mRep & "  [OK]   " & desc & vbLf
    Else
        mFail = mFail + 1
        mRep = mRep & "  [FAIL] " & desc & vbLf
    End If
End Sub

' Lee un byte del espacio virtual sin efectos laterales (RAM si está presente)
Public Function PeekVirtual(ByVal va As Long) As Long
    Dim vpn As Long
    vpn = va \ PAGE_SIZE
    If gPT(vpn, PT_P) = 1 Then
        PeekVirtual = gRam(gPT(vpn, PT_PFN) * PAGE_SIZE + (va Mod PAGE_SIZE))
    Else
        PeekVirtual = gDisk(va)
    End If
End Function

Private Function BusEmitters(ByRef nInt As Long, ByRef nData As Long) As Boolean
    Dim r As Long
    nInt = gCW(S_EN_PC) + gCW(S_EN_IR) + gCW(S_EN_MDR) + gCW(S_EN_ALU) + gCW(S_EN_IOA)
    For r = 0 To 3: nInt = nInt + gCW(S_EN_AX + 2 * r): Next r
    nData = gCW(S_MEM_W) + gCW(S_EN_KBD) + IIf(gCW(S_EN_KBD) = 1, 0, gCW(S_MEM_R))
    BusEmitters = (nInt <= 1 And nData <= 1)
End Function

' Ejecuta hasta HLT/ERROR. Devuelve True si terminó con HLT y sin colisiones.
Private Function RunToHalt(ByVal maxCycles As Long, ByRef collisions As Long) As Boolean
    Dim n As Long, a As Long, b As Long
    LoadState
    gStatus = "RUN"
    Do While n < maxCycles
        StepMicro
        If Not BusEmitters(a, b) Then collisions = collisions + 1
        n = n + 1
        If gStatus = "HALT" Or gStatus = "ERROR" Then Exit Do
    Loop
    RunToHalt = (gStatus = "HALT")
    RenderAll
    SaveState
End Function

Private Function LoadByName(ByVal progName As String, ByVal policy As String) As Boolean
    Nm("selPolicy").value = policy
    LoadByName = LoadProgramFromSource(CatalogGetCode(progName), progName)
End Function

Public Function RunAllTests() As String
    Dim col As Long, ok As Boolean, pol As Variant, i As Long, fib As Variant, pf As Long
    Dim img() As Long, lst As Variant, e As String, el As Long, nb As Long
    mPass = 0: mFail = 0: mRep = ""
    Application.ScreenUpdating = False

    ' ---------- P1 ----------
    mRep = mRep & "P1 ARITMETICO_BUCLE" & vbLf
    Check LoadByName("ARITMETICO_BUCLE", "FIFO"), "ensambla y carga"
    ok = RunToHalt(5000, col)
    Check ok, "termina con HLT"
    Check col = 0, "Regla de Oro: 0 colisiones de bus"
    Check gR(0) = 42, "AX = 42 (2Ah)  [obtenido " & gR(0) & "]"
    Check PeekVirtual(&H100) = 42, "M[100h] = 2Ah"
    Check LcdText() = "7x6=42  ", "LCD = '7x6=42'  [obtenido '" & LcdText() & "']"
    Check gStat(ST_PF) >= 2, "Page Faults por demand paging (" & gStat(ST_PF) & ")"
    Check gStat(ST_L1I_H) > gStat(ST_L1I_M), "L1I con más hits que misses (localidad)"

    ' ---------- P2 ----------
    mRep = mRep & "P2 IO_TECLADO_LCD" & vbLf
    Check LoadByName("IO_TECLADO_LCD", "FIFO"), "ensambla y carga"
    LoadState
    For i = 1 To Len("hola.")
        KbdEnqueue Asc(Mid$("hola.", i, 1))
    Next i
    Check KbdCount() = 5, "cola de teclado con 5 bytes"
    Check KbdEnqueue(66) And KbdEnqueue(66) And KbdEnqueue(66) And Not KbdEnqueue(66), "desbordamiento de la cola (8 B) detectado"
    IOReset                                   ' cola de prueba exacta
    For i = 1 To Len("hola.")
        KbdEnqueue Asc(Mid$("hola.", i, 1))
    Next i
    RenderAll
    SaveState
    ok = RunToHalt(5000, col)
    Check ok, "termina con HLT al leer '.'"
    Check LcdText() = "HOLA    ", "LCD = 'HOLA' en mayúsculas  [obtenido '" & LcdText() & "']"
    Check PeekVirtual(&HA0) = Asc("H") And PeekVirtual(&HA3) = Asc("A"), "eco copiado a M[0A0h..0A3h] vía [BX]"
    Check KbdCount() = 0, "cola de teclado vacía al final"
    Check col = 0, "Regla de Oro: 0 colisiones de bus"

    ' ---------- P3 con las tres políticas ----------
    For Each pol In Array("FIFO", "LRU", "RELOJ")
        mRep = mRep & "P3 ESTRES_MEMORIA (" & pol & ")" & vbLf
        Check LoadByName("ESTRES_MEMORIA", CStr(pol)), "ensambla y carga"
        ok = RunToHalt(20000, col)
        Check ok, "termina con HLT"
        Check gStat(ST_PF) > 9, "Page Faults > 9  [" & gStat(ST_PF) & "]"
        Check gStat(ST_EVICT) > 0, "desalojos de víctimas  [" & gStat(ST_EVICT) & "]"
        Check gStat(ST_WB) > 0, "swap-out de páginas sucias  [" & gStat(ST_WB) & "]"
        Check PeekVirtual(&HA0) = 30, "M[0A0h] = 1Eh (10+20)"
        Check PeekVirtual(&HE0) = 35, "M[0E0h] = 23h (5+30)"
        Check PeekVirtual(&H120) = &H77 And PeekVirtual(&H160) = &H99, "copias M[120h]=77h y M[160h]=99h"
        Check PeekVirtual(&H180) = 2, "M[180h] = 2 (dos pasadas)"
        Check gStat(ST_L1D_H) > 0 And gStat(ST_L1D_M) > 0, "L1D registra HIT y MISS"
        Check Left$(LcdText(), 2) = "OK", "LCD = 'OK'"
        Check col = 0, "Regla de Oro: 0 colisiones de bus"
        If pol = "FIFO" Then pf = gStat(ST_PF)
    Next pol

    ' ---------- P4 ----------
    mRep = mRep & "P4 FIBONACCI_IND" & vbLf
    Check LoadByName("FIBONACCI_IND", "LRU"), "ensambla y carga"
    ok = RunToHalt(10000, col)
    Check ok, "termina con HLT"
    fib = Array(0, 1, 1, 2, 3, 5, 8, 13, 21, 34, 55, 89, 144, 233)
    ok = True
    For i = 0 To 13
        If PeekVirtual(&HA0 + i) <> fib(i) Then ok = False
    Next i
    Check ok, "tabla Fibonacci 0..233 en M[0A0h..0ADh]"
    Check gCF = 1, "CF = 1 por desbordamiento (144+233 > 255)"
    Check col = 0, "Regla de Oro: 0 colisiones de bus"

    ' ---------- Alertas y robustez ----------
    mRep = mRep & "ROBUSTEZ" & vbLf
    Check Not Assemble("FOO AX, 1", img, lst, e, el, nb) And InStr(e, "desconocido") > 0, "mnemónico desconocido detectado"
    Check Not Assemble("JMP nada", img, lst, e, el, nb) And InStr(e, "no definida") > 0, "etiqueta no definida detectada"
    Check Not Assemble("MOV AX, [200h]", img, lst, e, el, nb), "dirección > 1FFh rechazada"
    Check Not Assemble("MOV AX, 300", img, lst, e, el, nb), "inmediato > 8 bits rechazado"
    Check Not Assemble("ORG 1E0h" & vbLf & "NOP", img, lst, e, el, nb), "código en página de E/S rechazado"
    Check Not Assemble("MOV AX, [CX]", img, lst, e, el, nb), "indirecto solo por BX"
    Check Assemble("x: DB 'A', ""BC"", 0FFh, -1" & vbLf & "JMP x+1", img, lst, e, el, nb) And img(1) = 66 And img(3) = 255, _
          "DB con caracteres, cadenas y negativos"
    Check TestUnknownOpcode(), "opcode desconocido -> estado ERROR con alerta"

    ' Dejar el libro listo con P1 cargado
    Nm("selPolicy").value = "FIFO"
    LoadByName "ARITMETICO_BUCLE", "FIFO"
    Application.ScreenUpdating = True
    RunAllTests = "RESULTADO: " & mPass & " OK, " & mFail & " FALLAS" & vbLf & mRep
End Function

Private Function TestUnknownOpcode() As Boolean
    Dim i As Long
    LoadState
    For i = 0 To 511: gPristine(i) = 0: Next i
    gPristine(0) = &HFF
    ResetMachine
    RenderAll
    SaveState
    LoadState
    i = 0
    On Error Resume Next
    Do
        StepMicro
        If Err.Number <> 0 Then Exit Do
        i = i + 1
    Loop While i < 20
    TestUnknownOpcode = (Err.Number = ERR_SIM And InStr(Err.Description, "DESCONOCIDA") > 0)
    On Error GoTo 0
End Function

' Macro para el usuario: muestra el informe
Public Sub BtnRunTests()
    Dim r As String
    r = RunAllTests()
    ThisWorkbook.Worksheets(SH_LOG).Range("L1").value = r
    MsgBox Left$(r, 1000), vbInformation, APP_NAME & " - Pruebas automatizadas"
End Sub
