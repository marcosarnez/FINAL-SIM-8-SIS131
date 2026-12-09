Attribute VB_Name = "modCPU"
'===============================================================================
' Módulo   : modCPU
' Propósito: CPU mononúcleo de 8 bits, arquitectura Von Neumann pura.
'            Unidad de Control MICRO-PROGRAMADA: cada instrucción se descompone
'            en micro-pasos (1 micro-paso = 1 ciclo de reloj) agrupados en las
'            4 fases canónicas FETCH -> DECODE -> EXECUTE -> STORE.
'
'   Cada micro-paso:
'     1) Pone todos los buffers tri-estado en High-Z (ClearTransient).
'     2) Activa SOLO las señales de su micro-palabra (Sig ...).
'     3) Exactamente un emisor conduce cada bus (Regla de Oro).
'     4) Realiza la transferencia RTL (p.ej. MAR <- PC).
'
'   Formato de la cola de micro-pasos (gMicroQ):  "FASE|OP|A1|A2;FASE|OP..."
'===============================================================================
Option Explicit

'===============================================================================
' DECODIFICADOR DE INSTRUCCIONES (tabla ISA)
'===============================================================================
Public Function DecodeOpcode(ByVal opc As Long, ByRef mnem As String, ByRef cls As String, _
                             ByRef nBytes As Long, ByRef reg As Long, ByRef mode As String) As Boolean
    reg = opc And 3
    DecodeOpcode = True
    Select Case opc
        Case &H0:            mnem = "NOP": cls = "NOP": nBytes = 1: mode = "Implícito"
        Case &H1:            mnem = "HLT": cls = "HLT": nBytes = 1: mode = "Implícito"
        Case &H10 To &H13:   mnem = "MOV": cls = "MOVRI": nBytes = 2: mode = "Inmediato"
        Case &H14:           mnem = "MOV": cls = "MOVRR": nBytes = 2: mode = "Registro"
        Case &H18 To &H1B:   mnem = "MOV": cls = "LOAD": nBytes = 3: mode = "Directo (memoria a registro)"
        Case &H1C To &H1F:   mnem = "MOV": cls = "STORE": nBytes = 3: mode = "Directo (registro a memoria)"
        Case &H20 To &H23:   mnem = "MOV": cls = "LDBX": nBytes = 1: mode = "Indirecto por registro [BX]"
        Case &H24 To &H27:   mnem = "MOV": cls = "STBX": nBytes = 1: mode = "Indirecto por registro [BX]"
        Case &H30 To &H33, &H38 To &H3B, &H40 To &H43, &H48 To &H4B, &H50 To &H53, &H58 To &H5B
                             mnem = AluMnem(opc): cls = "ALUI": nBytes = 2: mode = "Inmediato"
        Case &H34, &H3C, &H44, &H4C, &H54, &H5C
                             mnem = AluMnem(opc): cls = "ALUR": nBytes = 2: mode = "Registro"
        Case &H60 To &H63:   mnem = "INC": cls = "UNARY": nBytes = 1: mode = "Registro"
        Case &H64 To &H67:   mnem = "DEC": cls = "UNARY": nBytes = 1: mode = "Registro"
        Case &H68 To &H6B:   mnem = "NOT": cls = "UNARY": nBytes = 1: mode = "Registro"
        Case &H70:           mnem = "JMP": cls = "JMP": nBytes = 3: mode = "Directo (absoluto)"
        Case &H71:           mnem = "JZ": cls = "JCC": nBytes = 3: mode = "Directo condicional (ZF=1)"
        Case &H72:           mnem = "JNZ": cls = "JCC": nBytes = 3: mode = "Directo condicional (ZF=0)"
        Case &H73:           mnem = "JC": cls = "JCC": nBytes = 3: mode = "Directo condicional (CF=1)"
        Case &H74:           mnem = "JNC": cls = "JCC": nBytes = 3: mode = "Directo condicional (CF=0)"
        Case &H80 To &H83:   mnem = "IN": cls = "IN": nBytes = 1: mode = "E/S mapeada [KBD]"
        Case &H84 To &H87:   mnem = "OUT": cls = "OUT": nBytes = 1: mode = "E/S mapeada [LCD]"
        Case Else:           DecodeOpcode = False
    End Select
End Function

Private Function AluMnem(ByVal opc As Long) As String
    Select Case (opc And &HF8)
        Case &H30: AluMnem = "ADD"
        Case &H38: AluMnem = "SUB"
        Case &H40: AluMnem = "CMP"
        Case &H48: AluMnem = "AND"
        Case &H50: AluMnem = "OR"
        Case &H58: AluMnem = "XOR"
    End Select
End Function

' Desensamblador (para la interfaz, el inspector y el log)
Public Function Disasm(ByVal opc As Long, ByVal op1 As Long, ByVal op2 As Long) As String
    Dim mnem As String, cls As String, n As Long, r As Long, mode As String, addr As String
    If Not DecodeOpcode(opc, mnem, cls, n, r, mode) Then
        Disasm = "DB " & Hex2(opc) & "h  ; opcode desconocido"
        Exit Function
    End If
    addr = Hex3((op1 And 1) * 256 + op2) & "h"
    Select Case cls
        Case "NOP", "HLT": Disasm = mnem
        Case "MOVRI": Disasm = "MOV " & RegName(r) & ", " & Hex2(op1) & "h"
        Case "MOVRR": Disasm = "MOV " & RegName(op1 \ 16) & ", " & RegName(op1 And 15)
        Case "LOAD": Disasm = "MOV " & RegName(r) & ", [" & addr & "]"
        Case "STORE": Disasm = "MOV [" & addr & "], " & RegName(r)
        Case "LDBX": Disasm = "MOV " & RegName(r) & ", [BX]"
        Case "STBX": Disasm = "MOV [BX], " & RegName(r)
        Case "ALUI": Disasm = mnem & " " & RegName(r) & ", " & Hex2(op1) & "h"
        Case "ALUR": Disasm = mnem & " " & RegName(op1 \ 16) & ", " & RegName(op1 And 15)
        Case "UNARY": Disasm = mnem & " " & RegName(r)
        Case "JMP", "JCC": Disasm = mnem & " " & addr
        Case "IN": Disasm = "IN " & RegName(r) & ", [KBD]"
        Case "OUT": Disasm = "OUT [LCD], " & RegName(r)
    End Select
End Function

Public Function InstrLength(ByVal opc As Long) As Long
    Dim mnem As String, cls As String, n As Long, r As Long, mode As String
    If DecodeOpcode(opc, mnem, cls, n, r, mode) Then InstrLength = n Else InstrLength = 1
End Function

' Secuencia de micro-pasos EXECUTE/STORE de cada clase de instrucción.
' (Los micro-pasos de FETCH son comunes a todas y se generan en StepMicro.)
Private Function ExecSequence(ByVal cls As String, ByVal mnem As String, ByVal r As Long) As String
    Dim wb As String
    If mnem = "CMP" Then wb = "STORE|NOWB" Else wb = "STORE|REG_ALU|" & r
    Select Case cls
        Case "NOP":   ExecSequence = "EXECUTE|NOP_E;STORE|NOWB"
        Case "HLT":   ExecSequence = "EXECUTE|HLT"
        Case "MOVRI": ExecSequence = "EXECUTE|MOVA_IMM;STORE|REG_ALU|" & r
        Case "MOVRR": ExecSequence = "EXECUTE|MOVA_REG|S;STORE|REG_ALU|D"
        Case "LOAD":  ExecSequence = "EXECUTE|MAR_ADDR;EXECUTE|MDR_MEM;STORE|REG_MDR|" & r
        Case "STORE": ExecSequence = "EXECUTE|MAR_ADDR;EXECUTE|MDR_REG|" & r & ";STORE|MEM_MDR"
        Case "LDBX":  ExecSequence = "EXECUTE|MAR_BX;EXECUTE|MDR_MEM;STORE|REG_MDR|" & r
        Case "STBX":  ExecSequence = "EXECUTE|MAR_BX;EXECUTE|MDR_REG|" & r & ";STORE|MEM_MDR"
        Case "ALUI":  ExecSequence = "EXECUTE|ALUA|" & r & ";EXECUTE|ALUB_IMM|" & mnem & ";" & wb
        Case "ALUR"
            If mnem = "CMP" Then wb = "STORE|NOWB" Else wb = "STORE|REG_ALU|D"
            ExecSequence = "EXECUTE|ALUA|D;EXECUTE|ALUB_REG|S|" & mnem & ";" & wb
        Case "UNARY": ExecSequence = "EXECUTE|ALU1|" & r & "|" & mnem & ";STORE|REG_ALU|" & r
        Case "JMP":   ExecSequence = "EXECUTE|JMP;STORE|NOWB"
        Case "JCC":   ExecSequence = "EXECUTE|JCC|" & mnem & ";STORE|NOWB"
        Case "IN":    ExecSequence = "EXECUTE|MAR_KBD;EXECUTE|KBD_MDR;STORE|IN_WB|" & r
        Case "OUT":   ExecSequence = "EXECUTE|MDR_REG|" & r & ";EXECUTE|MAR_LCD;STORE|LCD_W"
    End Select
End Function

'===============================================================================
' SECUENCIADOR: un micro-paso por ciclo de reloj
'   Devuelve True cuando la instrucción en curso terminó.
'===============================================================================
Public Function StepMicro() As Boolean
    Dim items() As String, parts() As String, ok As Boolean, a1 As String, a2 As String
    If gStatus = "HALT" Or gStatus = "ERROR" Then Exit Function
    ClearTransient

    If Len(gMicroQ) = 0 Then
        gMicroQ = "FETCH|F1;FETCH|F2;FETCH|F3;DECODE|DEC"
        gMicroIdx = 0
        gInstrPC = gPC
    End If
    items = Split(gMicroQ, ";")
    If gMicroIdx > UBound(items) Then gMicroIdx = 0
    parts = Split(items(gMicroIdx), "|")
    gPhase = parts(0)
    If UBound(parts) >= 2 Then a1 = parts(2)
    If UBound(parts) >= 3 Then a2 = parts(3)

    gCtl(2) = 1                                         ' flanco de reloj (CLOCK)
    ok = ExecMicroOp(parts(1), a1, a2)
    gStat(ST_CYCLES) = gStat(ST_CYCLES) + 1

    If ok Then
        gMicroIdx = gMicroIdx + 1
        items = Split(gMicroQ, ";")                     ' DECODE pudo ampliar la cola
        If gMicroIdx > UBound(items) Or gStatus = "HALT" Then
            gStat(ST_INSTR) = gStat(ST_INSTR) + 1
            StepMicro = True
            AppendHistory
            gMicroQ = ""
            gMicroIdx = 0
        End If
    Else
        ' Page Fault: la CPU queda detenida; el micro-paso se reintenta al reanudar.
        Dim i As Long
        For i = 0 To NUM_SIGNALS - 1: gCW(i) = 0: Next i
        gPhase = "PAGE FAULT"
        gMicroDesc = "INTERRUPCIÓN por PAGE FAULT: reloj de CPU detenido, el SO atiende el fallo. " & _
                     "Al reanudar se repite el micro-paso pendiente."
    End If
    LogMicro
End Function

Private Sub sig(ByVal s As Long)
    gCW(s) = 1
End Sub

Private Function SigLd(ByVal r As Long) As Long
    SigLd = S_LD_AX + 2 * r
End Function

Private Function SigEn(ByVal r As Long) As Long
    SigEn = S_EN_AX + 2 * r
End Function

Private Sub DriveInt(ByVal v As Long, ByVal src As String)
    gBusInt = v: gBusIntSrc = src
End Sub

Private Sub DriveData(ByVal v As Long, ByVal src As String)
    gBusData = v And 255: gBusDataSrc = src
End Sub

' Resuelve el registro de un argumento: número, "D" (destino) o "S" (fuente)
Private Function RegIdx(ByVal a As String) As Long
    Select Case a
        Case "D": RegIdx = gOp1 \ 16
        Case "S": RegIdx = gOp1 And 15
        Case Else: RegIdx = CLng(Val(a))
    End Select
    If RegIdx < 0 Or RegIdx > 3 Then
        RaiseSim "Operando de registro inválido (" & Hex2(gOp1) & "h) en la instrucción de " & Hex3(gInstrPC) & "h."
    End If
End Function

Private Function OperandAddr() As Long
    OperandAddr = gOp1 * 256 + gOp2
    If gOp1 > 1 Then
        RaiseSim "ACCESO FUERA DE RANGO: la dirección " & Hex$(OperandAddr) & "h excede el espacio virtual 000h-1FFh " & _
                 "(instrucción en " & Hex3(gInstrPC) & "h)."
    End If
End Function

Private Sub IncPC()
    gPC = gPC + 1
End Sub

'===============================================================================
' MICRO-OPERACIONES (nivel RTL). Devuelve False si hubo Page Fault.
'===============================================================================
Private Function ExecMicroOp(ByVal op As String, ByVal a1 As String, ByVal a2 As String) As Boolean
    Dim v As Long, r As Long, addr As Long, taken As Boolean
    ExecMicroOp = True
    Select Case op

        ' ----------------------------- FETCH ---------------------------------
        Case "F1", "OF1"
            If gPC >= VMEM_SIZE Then
                RaiseSim "PC FUERA DE RANGO (" & Hex$(gPC) & "h): el programa salió del espacio virtual. ¿Falta HLT?"
            End If
            sig S_EN_PC: sig S_LD_MAR
            DriveInt gPC, "PC"
            gMAR = gPC
            If op = "F1" Then
                gMicroDesc = "T1 FETCH: MAR" & AR & "PC  (" & Hex3(gPC) & "h)"
            Else
                gMicroDesc = "DECODE (operando " & a1 & "): MAR" & AR & "PC  (" & Hex3(gPC) & "h)"
            End If

        Case "F2", "OF2"
            sig S_EN_MAR: sig S_MEM_R: sig S_LD_MDR
            gCtl(0) = 1
            If Not VirtualRead(gMAR, True, v) Then ExecMicroOp = False: Exit Function
            gMDR = v
            DriveData v, "Memoria (L1I/L2/RAM)"
            gMicroDesc = IIf(op = "F2", "T2 FETCH: ", "DECODE (operando " & a1 & "): ") & _
                         "MDR" & AR & "M[MAR] = M[" & Hex3(gMAR) & "h] = " & Hex2(v) & "h  (L1I " & gIndL1I & ")"

        Case "F3"
            sig S_EN_MDR: sig S_LD_IR: sig S_INC_PC
            DriveInt gMDR, "MDR"
            gIR = gMDR: gOp1 = 0: gOp2 = 0
            IncPC
            gMicroDesc = "T3 FETCH: IR" & AR & "MDR (" & Hex2(gIR) & "h) ; PC" & AR & "PC + 1 = " & Hex3(gPC) & "h"

        Case "OF3"
            sig S_EN_MDR: sig S_LD_IR: sig S_INC_PC
            DriveInt gMDR, "MDR"
            If a1 = "1" Then gOp1 = gMDR Else gOp2 = gMDR
            IncPC
            gMicroDesc = "DECODE: IR.op" & a1 & AR & "MDR (" & Hex2(gMDR) & "h) ; PC" & AR & "PC + 1 = " & Hex3(gPC) & "h"

        ' ----------------------------- DECODE --------------------------------
        Case "DEC"
            DecodeAndSchedule

        ' ----------------------------- EXECUTE / STORE -----------------------
        Case "MAR_ADDR"
            addr = OperandAddr()
            sig S_EN_IR: sig S_LD_MAR
            DriveInt addr, "IR (campo dirección)"
            gMAR = addr
            gMicroDesc = "EXECUTE: MAR" & AR & "IR.dir (" & Hex3(addr) & "h)  [direccionamiento directo]"

        Case "MAR_BX"
            sig SigEn(1): sig S_LD_MAR
            DriveInt gR(1), "BX"
            gMAR = gR(1)
            gMicroDesc = "EXECUTE: MAR" & AR & "BX (" & Hex3(gR(1)) & "h)  [direccionamiento indirecto]"

        Case "MDR_MEM"
            sig S_EN_MAR: sig S_MEM_R: sig S_LD_MDR
            gCtl(0) = 1
            If Not VirtualRead(gMAR, False, v) Then ExecMicroOp = False: Exit Function
            gMDR = v
            DriveData v, "Memoria (L1D/L2/RAM)"
            gMicroDesc = "EXECUTE: MDR" & AR & "M[" & Hex3(gMAR) & "h] = " & Hex2(v) & "h  (L1D " & gIndL1D & ")"

        Case "REG_MDR", "IN_WB"
            r = RegIdx(a1)
            sig S_EN_MDR: sig SigLd(r)
            DriveInt gMDR, "MDR"
            gR(r) = gMDR
            gMicroDesc = "STORE: " & RegName(r) & AR & "MDR (" & Hex2(gMDR) & "h)"
            If op = "IN_WB" Then
                sig S_LD_FLG
                gZF = IIf(gMDR = 0, 1, 0)
                gSF = IIf(gMDR >= 128, 1, 0)
                gMicroDesc = gMicroDesc & " ; ZF=" & gZF & IIf(gZF = 1, " (cola vacía)", "")
            End If

        Case "MDR_REG"
            r = RegIdx(a1)
            sig SigEn(r): sig S_LD_MDR
            DriveInt gR(r), RegName(r)
            gMDR = gR(r)
            gMicroDesc = "EXECUTE: MDR" & AR & RegName(r) & " (" & Hex2(gMDR) & "h)"

        Case "MEM_MDR"
            sig S_EN_MAR: sig S_MEM_W
            gCtl(1) = 1
            DriveData gMDR, "MDR (buffer externo)"
            If Not VirtualWrite(gMAR, gMDR) Then ExecMicroOp = False: Exit Function
            gMicroDesc = "STORE: M[" & Hex3(gMAR) & "h]" & AR & "MDR (" & Hex2(gMDR) & "h)  write-through (L1D " & gIndL1D & ")"

        Case "ALUA"
            r = RegIdx(a1)
            sig SigEn(r)
            DriveInt gR(r), RegName(r)
            gAluA = gR(r): gAluB = 0: gAluOp = ""
            gMicroDesc = "EXECUTE: ALU.A" & AR & RegName(r) & " (" & Hex2(gAluA) & "h)"

        Case "ALUB_IMM"
            sig S_EN_IR: sig S_LD_FLG
            DriveInt gOp1, "IR (inmediato)"
            gAluB = gOp1
            AluCompute a1
            gMicroDesc = "EXECUTE: ALU.B" & AR & "IR.imm (" & Hex2(gAluB) & "h) ; " & AluText()

        Case "ALUB_REG"
            r = RegIdx(a1)
            sig SigEn(r): sig S_LD_FLG
            DriveInt gR(r), RegName(r)
            gAluB = gR(r)
            AluCompute a2
            gMicroDesc = "EXECUTE: ALU.B" & AR & RegName(r) & " (" & Hex2(gAluB) & "h) ; " & AluText()

        Case "ALU1"
            r = RegIdx(a1)
            sig SigEn(r): sig S_LD_FLG
            DriveInt gR(r), RegName(r)
            gAluA = gR(r): gAluB = 0
            AluCompute a2
            gMicroDesc = "EXECUTE: ALU.A" & AR & RegName(r) & " ; " & AluText()

        Case "MOVA_IMM"
            sig S_EN_IR
            DriveInt gOp1, "IR (inmediato)"
            gAluA = gOp1: gAluB = 0
            AluCompute "PASS"
            gMicroDesc = "EXECUTE: ALU (paso directo)" & AR & "IR.imm (" & Hex2(gOp1) & "h)"

        Case "MOVA_REG"
            r = RegIdx(a1)
            sig SigEn(r)
            DriveInt gR(r), RegName(r)
            gAluA = gR(r): gAluB = 0
            AluCompute "PASS"
            gMicroDesc = "EXECUTE: ALU (paso directo)" & AR & RegName(r) & " (" & Hex2(gAluA) & "h)"

        Case "REG_ALU"
            r = RegIdx(a1)
            sig S_EN_ALU: sig SigLd(r)
            DriveInt gAluR, "ALU"
            gR(r) = gAluR
            gMicroDesc = "STORE / WRITE-BACK: " & RegName(r) & AR & "ALU (" & Hex2(gAluR) & "h)"

        Case "NOWB"
            gMicroDesc = "STORE: sin write-back (todos los buffers en High-Z)"

        Case "NOP_E"
            gMicroDesc = "EXECUTE: NOP (sin operación; buses en reposo)"

        Case "HLT"
            gStatus = "HALT"
            gMicroDesc = "EXECUTE: HLT" & ARR & "reloj detenido. Programa finalizado."
            gMsg = "HLT ejecutado en " & Hex3(gInstrPC) & "h. Programa terminado correctamente."

        Case "JMP"
            addr = OperandAddr()
            sig S_EN_IR: sig S_LD_PC
            DriveInt addr, "IR (campo dirección)"
            gPC = addr
            gMicroDesc = "EXECUTE: PC" & AR & "IR.dir (" & Hex3(addr) & "h)  salto incondicional"

        Case "JCC"
            addr = OperandAddr()
            Select Case a1
                Case "JZ": taken = (gZF = 1)
                Case "JNZ": taken = (gZF = 0)
                Case "JC": taken = (gCF = 1)
                Case "JNC": taken = (gCF = 0)
            End Select
            If taken Then
                sig S_EN_IR: sig S_LD_PC
                DriveInt addr, "IR (campo dirección)"
                gPC = addr
                gMicroDesc = "EXECUTE: " & a1 & " TOMADO (ZF=" & gZF & ", CF=" & gCF & ")" & ARR & "PC" & AR & Hex3(addr) & "h"
            Else
                gMicroDesc = "EXECUTE: " & a1 & " NO tomado (ZF=" & gZF & ", CF=" & gCF & ")" & ARR & "PC sigue en " & Hex3(gPC) & "h"
            End If

        Case "MAR_KBD"
            sig S_EN_IOA: sig S_LD_MAR
            addr = KbdHeadAddr()
            DriveInt addr, "UC (generador de dirección E/S)"
            gMAR = addr
            gMicroDesc = "EXECUTE: MAR" & AR & "dirección de la cabeza de la cola KBD (" & Hex3(addr) & "h)"

        Case "KBD_MDR"
            sig S_EN_MAR: sig S_EN_KBD: sig S_LD_MDR
            gCtl(0) = 1: gCtl(4) = 1
            gBusAddr = gMAR: gBusAddrSrc = "MAR": gPhys = PaIO(gMAR)
            If KbdDequeue(v) Then
                gMicroDesc = "EXECUTE: MDR" & AR & "KBD (buffer En_KBD) = " & Hex2(v) & "h '" & Chr$(IIf(v >= 32 And v <= 126, v, 46)) & "'"
            Else
                gMicroDesc = "EXECUTE: MDR" & AR & "KBD = 00h (cola vacía)"
            End If
            gMDR = v
            DriveData v, "Teclado (buffer En_KBD)"

        Case "MAR_LCD"
            sig S_EN_IOA: sig S_LD_MAR
            addr = LcdCursorAddr()
            DriveInt addr, "UC (generador de dirección E/S)"
            gMAR = addr
            gMicroDesc = "EXECUTE: MAR" & AR & "VRAM LCD en el cursor (" & Hex3(addr) & "h)"

        Case "LCD_W"
            sig S_EN_MAR: sig S_MEM_W: sig S_LD_LCD
            gCtl(1) = 1: gCtl(4) = 1
            gBusAddr = gMAR: gBusAddrSrc = "MAR": gPhys = PaIO(gMAR)
            DriveData gMDR, "MDR (buffer externo)"
            LcdWrite gMDR
            If gMDR = LCD_CLEAR_CODE Then
                gMicroDesc = "STORE: LCD" & AR & "0Ch (limpiar pantalla, cursor = 0)"
            Else
                gMicroDesc = "STORE: VRAM[" & Hex3(gMAR) & "h]" & AR & "MDR (" & Hex2(gMDR) & "h '" & _
                             Chr$(IIf(gMDR >= 32 And gMDR <= 126, gMDR, 46)) & "') ; Ld_LCD captura el carácter"
            End If

        Case Else
            RaiseSim "Micro-operación desconocida: " & op
    End Select
End Function

Private Sub DecodeAndSchedule()
    Dim mnem As String, cls As String, n As Long, reg As Long, mode As String, seq As String, k As Long
    If Not DecodeOpcode(gIR, mnem, cls, n, reg, mode) Then
        RaiseSim "INSTRUCCIÓN DESCONOCIDA: opcode " & Hex2(gIR) & "h en la dirección " & Hex3(gInstrPC) & "h."
    End If
    For k = 1 To n - 1
        seq = seq & ";DECODE|OF1|" & k & ";DECODE|OF2|" & k & ";DECODE|OF3|" & k
    Next k
    seq = seq & ";" & ExecSequence(cls, mnem, reg)
    gMicroQ = gMicroQ & seq
    gMicroDesc = "DECODE: la UC interpreta IR = " & Hex2(gIR) & "h" & ARR & mnem & " (clase " & cls & _
                 ", modo " & mode & ", " & n & " byte" & IIf(n > 1, "s", "") & ")"
End Sub

'===============================================================================
' ALU de 8 bits y registro de estado
'   ADD : R = A + B        CF = (A + B > 255)
'   SUB : R = A - B        CF = (A < B)  (préstamo)
'   CMP : igual que SUB sin write-back
'   AND/OR/XOR: CF = 0
'   INC/DEC/NOT: CF se conserva
'   ZF = (R = 0)           SF = bit 7 de R
'===============================================================================
Private Sub AluCompute(ByVal op As String)
    Dim a As Long, b As Long, r As Long
    a = gAluA: b = gAluB: gAluOp = op
    Select Case op
        Case "ADD": r = a + b: gCF = IIf(r > 255, 1, 0): r = r And 255
        Case "SUB", "CMP": r = a - b: gCF = IIf(r < 0, 1, 0): r = (r + 256) And 255
        Case "AND": r = a And b: gCF = 0
        Case "OR": r = a Or b: gCF = 0
        Case "XOR": r = a Xor b: gCF = 0
        Case "INC": r = (a + 1) And 255
        Case "DEC": r = (a + 255) And 255
        Case "NOT": r = (Not a) And 255
        Case "PASS": gAluR = a And 255: Exit Sub
        Case Else: RaiseSim "Operación de ALU desconocida: " & op
    End Select
    gAluR = r
    gZF = IIf(r = 0, 1, 0)
    gSF = IIf(r >= 128, 1, 0)
End Sub

Private Function AluText() As String
    AluText = "ALU " & gAluOp & ": " & Hex2(gAluA) & "h, " & Hex2(gAluB) & "h" & ARR & Hex2(gAluR) & _
              "h  [ZF=" & gZF & " CF=" & gCF & " SF=" & gSF & "]"
End Function

'===============================================================================
' Reinicio limpio del CPU (registros, banderas, secuenciador)
'===============================================================================
Public Sub ResetCPU()
    Dim i As Long
    For i = 0 To 3: gR(i) = 0: Next i
    gPC = 0: gIR = 0: gOp1 = 0: gOp2 = 0: gMAR = 0: gMDR = 0
    gZF = 0: gCF = 0: gSF = 0
    gAluA = 0: gAluB = 0: gAluR = 0: gAluOp = ""
    gMicroQ = "": gMicroIdx = 0: gPhase = "-"
    gInstrPC = 0
    For i = 0 To NUM_STATS - 1: gStat(i) = 0: Next i
    ClearTransient
    gCtl(3) = 1                                   ' línea RESET activa
End Sub

Public Function CurrentInstrText() As String
    If gStatus = "LISTO" And gStat(ST_CYCLES) = 0 Then
        CurrentInstrText = "Sin instrucción en curso. Presione Paso o Run."
    Else
        CurrentInstrText = "Instrucción en " & Hex3(gInstrPC) & "h:  IR = " & Hex2(gIR) & " " & Hex2(gOp1) & " " & _
                           Hex2(gOp2) & ARR & Disasm(gIR, gOp1, gOp2)
    End If
End Function
