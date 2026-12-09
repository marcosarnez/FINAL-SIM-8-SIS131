Attribute VB_Name = "modState"
'===============================================================================
' Módulo   : modState
' Propósito: Estado completo de la máquina virtual y su persistencia.
'
' Principio de diseño: "LA HOJA ES LA FUENTE DE VERDAD".
'   - Al inicio de cada acción (Step/Run/Reset...) se llama LoadState(): todos
'     los registros, la RAM, el disco (memoria virtual) y la tabla de páginas
'     se leen desde las hojas. Así el usuario (o el docente en la defensa)
'     puede MODIFICAR EN VIVO cualquier registro o byte de memoria y el
'     simulador lo respeta.
'   - Al final de cada acción se llama SaveState() + RenderAll().
'   - El estado interno no visible (secuenciador, cachés, contadores) vive en
'     la hoja oculta "_Estado".
'   - Si se detecta que el usuario editó la RAM a mano, se invalidan las líneas
'     de caché afectadas (coherencia) y la página se marca Dirty.
'===============================================================================
Option Explicit

Public Const ERR_SIM As Long = vbObjectError + 513

' ---- Registros de propósito general y de control ---------------------------
Public gR(0 To 3) As Long             ' AX, BX, CX, DX (8 bits)
Public gPC As Long                    ' Program Counter (9 bits: 000h..1FFh)
Public gIR As Long                    ' IR: opcode
Public gOp1 As Long                   ' IR: operando 1 (byte 2)
Public gOp2 As Long                   ' IR: operando 2 (byte 3)
Public gMAR As Long                   ' Memory Address Register (9 bits)
Public gMDR As Long                   ' Memory Data Register (8 bits)
Public gZF As Long, gCF As Long, gSF As Long
Public gAluA As Long, gAluB As Long, gAluR As Long, gAluOp As String

' ---- Memoria ------------------------------------------------------------------
Public gDisk(0 To 511) As Long        ' almacenamiento secundario (swap) = imagen virtual
Public gPristine(0 To 511) As Long    ' imagen original del programa ensamblado
Public gRam(0 To 255) As Long         ' RAM física: 8 marcos x 32 B
Public gPT(0 To 15, 0 To 7) As Long   ' tabla de páginas (ver PT_* en modConfig)
Public gClockHand As Long             ' manecilla del algoritmo del Reloj
Public gTime As Long                  ' reloj lógico de accesos (FIFO / LRU)
Public gPolicy As String              ' FIFO | LRU | RELOJ

' ---- Cachés ---------------------------------------------------------------------
Public gL1I_V As Long, gL1I_Tag As Long, gL1I(0 To 7) As Long
Public gL1D_V As Long, gL1D_Tag As Long, gL1D(0 To 7) As Long
Public gL2_V(0 To 3) As Long, gL2_Tag(0 To 3) As Long, gL2_Age(0 To 3) As Long
Public gL2(0 To 3, 0 To 7) As Long
Public gStat(0 To 11) As Long

' ---- Secuenciador (Unidad de Control micro-programada) ----------------------
Public gMicroQ As String              ' cola de micro-pasos "FASE|OP|A1|A2;..."
Public gMicroIdx As Long              ' índice del próximo micro-paso
Public gPhase As String               ' FETCH | DECODE | EXECUTE | STORE | PAGE FAULT
Public gMicroDesc As String           ' descripción RTL del micro-paso
Public gStatus As String              ' LISTO | RUN | PAUSA | HALT | ERROR
Public gMsg As String                 ' mensaje de alerta / evento
Public gInstrPC As Long               ' dirección de la instrucción en curso
Public gLastPF As Long                ' última página que falló (-1 = ninguna)

' ---- Señales transitorias del ciclo actual (no persistentes) ----------------
Public gCW(0 To 23) As Long           ' micro-palabra de control
Public gBusInt As Long, gBusIntSrc As String     ' -1 = alta impedancia
Public gBusAddr As Long, gBusAddrSrc As String
Public gPhys As Long
Public gBusData As Long, gBusDataSrc As String
Public gCtl(0 To 4) As Long           ' READ, WRITE, CLOCK, RESET, IO
Public gIndL1I As String, gIndL1D As String, gIndL2 As String
Public gEvent As String
Public gPFActive As Boolean

' ---- Control de ejecución ------------------------------------------------------
Public gRunning As Boolean
Public gPauseReq As Boolean
Public gStateOK As Boolean

'===============================================================================
' Utilidades generales
'===============================================================================
Public Function Nm(ByVal rangeName As String) As Range
    Set Nm = ThisWorkbook.names(rangeName).RefersToRange
End Function

Public Function Hex2(ByVal v As Long) As String
    Hex2 = Right$("0" & Hex$(v And 255), 2)
End Function

Public Function Hex3(ByVal v As Long) As String
    Hex3 = Right$("00" & Hex$(v And 4095), 3)
End Function

Public Function Bin(ByVal v As Long, ByVal nBits As Long) As String
    Dim i As Long, s As String
    For i = nBits - 1 To 0 Step -1
        If (v And (2 ^ i)) <> 0 Then s = s & "1" Else s = s & "0"
    Next i
    Bin = s
End Function

Public Sub RaiseSim(ByVal msg As String)
    Err.Raise ERR_SIM, APP_NAME, msg
End Sub

' Convierte texto hexadecimal a número validando el rango. Lanza ERR_SIM si es inválido.
Public Function ParseHexVal(ByVal txt As Variant, ByVal maxVal As Long, ByVal ctx As String) As Long
    Dim s As String, i As Long, c As String
    s = UCase$(Trim$(CStr(txt)))
    If Right$(s, 1) = "H" Then s = Left$(s, Len(s) - 1)
    If Len(s) = 0 Then ParseHexVal = 0: Exit Function
    If Len(s) > 4 Then RaiseSim "Valor hexadecimal demasiado largo '" & txt & "' en " & ctx
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If InStr("0123456789ABCDEF", c) = 0 Then
            RaiseSim "Valor hexadecimal inválido '" & txt & "' en " & ctx & ". Use dígitos 0-9 y A-F."
        End If
    Next i
    ParseHexVal = CLng("&H" & s)
    If ParseHexVal > maxVal Then
        RaiseSim "Valor fuera de rango '" & txt & "' en " & ctx & " (máximo " & Hex$(maxVal) & "h)."
    End If
End Function

Private Function ReadBit(ByVal rangeName As String) As Long
    Dim v As Variant
    v = Nm(rangeName).value
    If CStr(v) = "1" Then ReadBit = 1 Else ReadBit = 0
End Function

Private Function StateSheet() As Worksheet
    Set StateSheet = ThisWorkbook.Worksheets(SH_STATE)
End Function

'===============================================================================
' LoadState: hojas -> variables
'===============================================================================
Public Sub LoadState()
    Dim v As Variant, i As Long, j As Long, ws As Worksheet, pfnTxt As String
    gStateOK = False

    ' --- Registros (editables en vivo) ---
    For i = 0 To 3
        gR(i) = ParseHexVal(Nm("reg" & RegName(i)).value, 255, "registro " & RegName(i))
    Next i
    gPC = ParseHexVal(Nm("regPC").value, 511, "PC")
    gIR = ParseHexVal(Nm("regIR").value, 255, "IR")
    gOp1 = ParseHexVal(Nm("regOP1").value, 255, "IR.op1")
    gOp2 = ParseHexVal(Nm("regOP2").value, 255, "IR.op2")
    gMAR = ParseHexVal(Nm("regMAR").value, 511, "MAR")
    gMDR = ParseHexVal(Nm("regMDR").value, 255, "MDR")
    gZF = ReadBit("flgZF"): gCF = ReadBit("flgCF"): gSF = ReadBit("flgSF")
    gPolicy = UCase$(Trim$(CStr(Nm("selPolicy").value)))
    If gPolicy <> "FIFO" And gPolicy <> "LRU" And gPolicy <> "RELOJ" Then gPolicy = "FIFO"

    ' --- RAM física 16x16 ---
    v = Nm("memRAM").value
    For i = 1 To 16
        For j = 1 To 16
            gRam((i - 1) * 16 + (j - 1)) = ParseHexVal(v(i, j), 255, "RAM[" & Hex2((i - 1) * 16 + j - 1) & "h]")
        Next j
    Next i

    ' --- Disco / memoria virtual 32x16 ---
    v = Nm("memDisk").value
    For i = 1 To 32
        For j = 1 To 16
            gDisk((i - 1) * 16 + (j - 1)) = ParseHexVal(v(i, j), 255, "Disco[" & Hex3((i - 1) * 16 + j - 1) & "h]")
        Next j
    Next i

    ' --- Tabla de páginas 16 x 8 ---
    v = Nm("ptTable").value
    For i = 0 To 15
        gPT(i, PT_P) = IIf(CStr(v(i + 1, 1)) = "1", 1, 0)
        pfnTxt = Trim$(CStr(v(i + 1, 2)))
        If pfnTxt = "-" Or pfnTxt = "" Then gPT(i, PT_PFN) = -1 Else gPT(i, PT_PFN) = CLng(Val(pfnTxt))
        For j = 3 To 8
            gPT(i, j - 1) = CLng(Val(CStr(v(i + 1, j))))
        Next j
        If gPT(i, PT_P) = 1 And (gPT(i, PT_PFN) < 0 Or gPT(i, PT_PFN) > 7) Then
            RaiseSim "Tabla de páginas inconsistente: página " & i & " con P=1 y PFN inválido."
        End If
    Next i

    ' --- Estado interno (hoja oculta) ---
    Set ws = StateSheet()
    gMicroQ = CStr(ws.Range("B1").value)
    gMicroIdx = CLng(Val(ws.Range("B2").value))
    gPhase = CStr(ws.Range("B3").value)
    gMicroDesc = CStr(ws.Range("B4").value)
    gStatus = CStr(ws.Range("B5").value)
    gMsg = CStr(ws.Range("B6").value)
    gInstrPC = CLng(Val(ws.Range("B7").value))
    gClockHand = CLng(Val(ws.Range("B8").value))
    gTime = CLng(Val(ws.Range("B9").value))
    gAluA = CLng(Val(ws.Range("B10").value))
    gAluB = CLng(Val(ws.Range("B11").value))
    gAluR = CLng(Val(ws.Range("B12").value))
    gAluOp = CStr(ws.Range("B13").value)
    gLastPF = CLng(Val(ws.Range("B14").value))
    If gStatus = "" Then gStatus = "LISTO"

    v = ws.Range("B30:K30").value
    gL1I_V = v(1, 1): gL1I_Tag = v(1, 2)
    For j = 0 To 7: gL1I(j) = v(1, 3 + j): Next j
    v = ws.Range("B31:K31").value
    gL1D_V = v(1, 1): gL1D_Tag = v(1, 2)
    For j = 0 To 7: gL1D(j) = v(1, 3 + j): Next j
    v = ws.Range("B32:L35").value
    For i = 0 To 3
        gL2_V(i) = v(i + 1, 1): gL2_Tag(i) = v(i + 1, 2): gL2_Age(i) = v(i + 1, 3)
        For j = 0 To 7: gL2(i, j) = v(i + 1, 4 + j): Next j
    Next i
    v = ws.Range("B40:M40").value
    For j = 0 To NUM_STATS - 1: gStat(j) = CLng(Val(v(1, j + 1))): Next j
    v = ws.Range("B70:Q101").value
    For i = 1 To 32
        For j = 1 To 16
            gPristine((i - 1) * 16 + j - 1) = CLng(Val(v(i, j)))
        Next j
    Next i

    DetectLiveRamEdits ws
    ClearTransient
    gStateOK = True
End Sub

' Compara la RAM visible con la última instantánea guardada. Si el usuario editó
' un byte a mano, se mantiene la coherencia: se invalidan las líneas de caché
' que contienen esa dirección y la página propietaria se marca como Dirty.
Private Sub DetectLiveRamEdits(ByVal ws As Worksheet)
    Dim snap As Variant, pa As Long, i As Long, j As Long, vpn As Long, edits As String
    snap = ws.Range("B50:Q65").value
    For i = 1 To 16
        For j = 1 To 16
            pa = (i - 1) * 16 + (j - 1)
            If CLng(Val(snap(i, j))) <> gRam(pa) Then
                InvalidateLine pa \ LINE_SIZE
                For vpn = 0 To 15
                    If gPT(vpn, PT_P) = 1 And gPT(vpn, PT_PFN) = pa \ PAGE_SIZE Then gPT(vpn, PT_D) = 1
                Next vpn
                edits = edits & Hex2(pa) & "h "
            End If
        Next j
    Next i
    If Len(edits) > 0 Then
        gMsg = "Edición en vivo detectada en RAM: " & edits & "- caché invalidada y página marcada Dirty."
        AppendLogRow "EDICIÓN", "Edición manual de RAM: " & edits, gMsg
    End If
End Sub

'===============================================================================
' SaveState: variables -> hoja oculta (las hojas visibles las escribe modUI)
'===============================================================================
Public Sub SaveState()
    Dim ws As Worksheet, v() As Variant, i As Long, j As Long
    Set ws = StateSheet()
    ws.Range("B1").value = gMicroQ
    ws.Range("B2").value = gMicroIdx
    ws.Range("B3").value = gPhase
    ws.Range("B4").value = gMicroDesc
    ws.Range("B5").value = gStatus
    ws.Range("B6").value = gMsg
    ws.Range("B7").value = gInstrPC
    ws.Range("B8").value = gClockHand
    ws.Range("B9").value = gTime
    ws.Range("B10").value = gAluA
    ws.Range("B11").value = gAluB
    ws.Range("B12").value = gAluR
    ws.Range("B13").value = gAluOp
    ws.Range("B14").value = gLastPF

    ReDim v(1 To 1, 1 To 10)
    v(1, 1) = gL1I_V: v(1, 2) = gL1I_Tag
    For j = 0 To 7: v(1, 3 + j) = gL1I(j): Next j
    ws.Range("B30:K30").value = v
    v(1, 1) = gL1D_V: v(1, 2) = gL1D_Tag
    For j = 0 To 7: v(1, 3 + j) = gL1D(j): Next j
    ws.Range("B31:K31").value = v

    ReDim v(1 To 4, 1 To 11)
    For i = 0 To 3
        v(i + 1, 1) = gL2_V(i): v(i + 1, 2) = gL2_Tag(i): v(i + 1, 3) = gL2_Age(i)
        For j = 0 To 7: v(i + 1, 4 + j) = gL2(i, j): Next j
    Next i
    ws.Range("B32:L35").value = v

    ReDim v(1 To 1, 1 To NUM_STATS)
    For j = 0 To NUM_STATS - 1: v(1, j + 1) = gStat(j): Next j
    ws.Range("B40:M40").value = v

    ReDim v(1 To 16, 1 To 16)
    For i = 0 To 255: v(i \ 16 + 1, i Mod 16 + 1) = gRam(i): Next i
    ws.Range("B50:Q65").value = v

    ReDim v(1 To 32, 1 To 16)
    For i = 0 To 511: v(i \ 16 + 1, i Mod 16 + 1) = gPristine(i): Next i
    ws.Range("B70:Q101").value = v
End Sub

'===============================================================================
' Señales transitorias: al inicio de cada ciclo todos los buffers en High-Z
'===============================================================================
Public Sub ClearTransient()
    Dim i As Long
    For i = 0 To NUM_SIGNALS - 1: gCW(i) = 0: Next i
    For i = 0 To 4: gCtl(i) = 0: Next i
    gBusInt = -1: gBusIntSrc = ""
    gBusAddr = -1: gBusAddrSrc = ""
    gBusData = -1: gBusDataSrc = ""
    gPhys = -1
    gIndL1I = "-": gIndL1D = "-": gIndL2 = "-"
    gEvent = ""
    gPFActive = False
End Sub
