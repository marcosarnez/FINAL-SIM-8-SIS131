Attribute VB_Name = "modUI"
'===============================================================================
' Módulo   : modUI
' Propósito: Renderizado de la interfaz (vista). Lee el estado de modState y
'            lo dibuja en las hojas: registros, fases, buses, buffers
'            tri-estado, micro-palabra, cachés, MMU, RAM, disco, teclado, LCD.
'            No modifica el estado de la máquina (separación modelo / vista).
'===============================================================================
Option Explicit

Public Sub RenderAll()
    Dim su As Boolean
    su = Application.ScreenUpdating
    Application.ScreenUpdating = False
    RenderCPU
    RenderBuses
    RenderControlWord
    RenderCaches
    RenderMMU
    RenderMemory
    RenderDisk
    RenderIO
    RenderStatus
    If Application.Calculation = xlCalculationManual Then ThisWorkbook.Worksheets(SH_CPU).Calculate
    Application.ScreenUpdating = True
End Sub

'-------------------------------------------------------------------------------
Private Sub Lamp(ByVal c As Range, ByVal isOn As Boolean, Optional ByVal onColor As Long = -1)
    If onColor = -1 Then onColor = C_ON()
    If isOn Then
        c.Interior.Color = onColor
        c.Font.Color = C_WHITE()
        c.Font.bold = True
    Else
        c.Interior.Color = C_OFF()
        c.Font.Color = RGB(120, 120, 120)
        c.Font.bold = False
    End If
End Sub

Private Sub RegLamp(ByVal nameCell As String, ByVal loads As Boolean, ByVal drives As Boolean)
    Dim c As Range
    Set c = Nm(nameCell)
    If drives Then
        c.Interior.Color = C_ON(): c.Font.Color = C_WHITE()
    ElseIf loads Then
        c.Interior.Color = C_GOLD(): c.Font.Color = C_NAVY()
    Else
        c.Interior.Color = C_NAVY(): c.Font.Color = C_WHITE()
    End If
End Sub

'-------------------------------------------------------------------------------
Private Sub RenderCPU()
    Dim i As Long
    For i = 0 To 3
        Nm("reg" & RegName(i)).value = Hex2(gR(i))
        RegLamp "lbl" & RegName(i), gCW(S_LD_AX + 2 * i) = 1, gCW(S_EN_AX + 2 * i) = 1
    Next i
    Nm("regPC").value = Hex3(gPC)
    Nm("regIR").value = Hex2(gIR)
    Nm("regOP1").value = Hex2(gOp1)
    Nm("regOP2").value = Hex2(gOp2)
    Nm("regMAR").value = Hex3(gMAR)
    Nm("regMDR").value = Hex2(gMDR)
    RegLamp "lblPC", (gCW(S_LD_PC) = 1 Or gCW(S_INC_PC) = 1), gCW(S_EN_PC) = 1
    RegLamp "lblIR", gCW(S_LD_IR) = 1, gCW(S_EN_IR) = 1
    RegLamp "lblOP1", gCW(S_LD_IR) = 1, gCW(S_EN_IR) = 1
    RegLamp "lblOP2", gCW(S_LD_IR) = 1, gCW(S_EN_IR) = 1
    RegLamp "lblMAR", gCW(S_LD_MAR) = 1, gCW(S_EN_MAR) = 1
    RegLamp "lblMDR", gCW(S_LD_MDR) = 1, (gCW(S_EN_MDR) = 1 Or gCW(S_MEM_W) = 1)

    Nm("flgZF").value = gZF: Lamp Nm("flgZF"), gZF = 1
    Nm("flgCF").value = gCF: Lamp Nm("flgCF"), gCF = 1, C_WARN()
    Nm("flgSF").value = gSF: Lamp Nm("flgSF"), gSF = 1, C_BLUE()

    Nm("aluA").value = Hex2(gAluA)
    Nm("aluB").value = Hex2(gAluB)
    Nm("aluOp").value = IIf(gAluOp = "", "-", gAluOp)
    Nm("aluR").value = Hex2(gAluR)
    Lamp Nm("aluOp"), gCW(S_LD_FLG) = 1 Or gCW(S_EN_ALU) = 1, C_BLUE()

    Lamp Nm("phFETCH"), gPhase = "FETCH", C_BLUE()
    Lamp Nm("phDECODE"), gPhase = "DECODE", RGB(112, 48, 160)
    Lamp Nm("phEXECUTE"), gPhase = "EXECUTE", C_ON()
    Lamp Nm("phSTORE"), gPhase = "STORE", C_WARN()
    Nm("stMicro").value = gMicroDesc
    Nm("stDisasm").value = CurrentInstrText()
End Sub

'-------------------------------------------------------------------------------
Private Sub PaintBits(ByVal rng As Range, ByVal v As Long, ByVal nBits As Long)
    Dim i As Long, c As Range, b As Long
    For i = 1 To nBits
        Set c = rng.Cells(1, i)
        If v < 0 Then
            c.value = "Z"
            c.Interior.Color = C_HIGHZ(): c.Font.Color = RGB(110, 110, 110)
        Else
            b = IIf((v And (2 ^ (nBits - i))) <> 0, 1, 0)
            c.value = b
            If b = 1 Then
                c.Interior.Color = C_ON(): c.Font.Color = C_WHITE()
            Else
                c.Interior.Color = C_WHITE(): c.Font.Color = C_NAVY()
            End If
        End If
    Next i
End Sub

Private Sub RenderBuses()
    Dim emit As Variant, busOf As Variant, sigOf As Variant, valOf As Variant
    Dim i As Long, en As Boolean, c As Range, nInt As Long, nAddr As Long, nData As Long
    Dim who As String, rule As String

    Nm("busIntHex").value = IIf(gBusInt < 0, "ZZ", Hex3(gBusInt))
    Nm("busIntSrc").value = IIf(gBusInt < 0, "Todos en High-Z", "Emisor: " & gBusIntSrc)
    PaintBits Nm("busIntBits"), gBusInt, 9
    Nm("busAddrHex").value = IIf(gBusAddr < 0, "ZZZ", Hex3(gBusAddr))
    Nm("busAddrSrc").value = IIf(gBusAddr < 0, "High-Z", "Emisor: " & gBusAddrSrc & " (CPU" & ARR & "MMU)")
    PaintBits Nm("busAddrBits"), gBusAddr, 9
    Nm("busPhysHex").value = IIf(gPhys < 0, "ZZ", Hex2(gPhys))
    PaintBits Nm("busPhysBits"), gPhys, 8
    Nm("busDataHex").value = IIf(gBusData < 0, "ZZ", Hex2(gBusData))
    Nm("busDataSrc").value = IIf(gBusData < 0, "Todos en High-Z", "Emisor: " & gBusDataSrc)
    PaintBits Nm("busDataBits"), gBusData, 8
    For i = 0 To 4
        Nm("ctlBits").Cells(1, i + 1).value = gCtl(i)
        Lamp Nm("ctlBits").Cells(1, i + 1), gCtl(i) = 1, IIf(i = 1, C_MISS(), IIf(i = 4, C_WARN(), C_ON()))
    Next i

    ' --- Buffers tri-estado: 13 emisores ---
    sigOf = Array(S_EN_PC, S_EN_IR, S_EN_MDR, S_EN_ALU, S_EN_AX, S_EN_AX + 2, S_EN_AX + 4, S_EN_AX + 6, S_EN_IOA, _
                  S_EN_MAR, S_MEM_R, S_MEM_W, S_EN_KBD)
    busOf = Array("I", "I", "I", "I", "I", "I", "I", "I", "I", "A", "D", "D", "D")
    emit = Array("PC", "IR", "MDR", "ALU", "AX", "BX", "CX", "DX", "UC-E/S", "MAR", "RAM/Caché", "MDR ext", "Teclado")
    Set c = Nm("tsFirst")
    For i = 0 To 12
        en = (gCW(sigOf(i)) = 1)
        ' Mem_R solo conduce el bus de datos si no es una lectura de teclado
        If i = 10 And gCW(S_EN_KBD) = 1 Then en = False
        c.Offset(i, 0).value = IIf(en, 1, 0)
        Lamp c.Offset(i, 0), en
        If en Then
            Select Case busOf(i)
                Case "I": c.Offset(i, 1).value = Hex3(gBusInt)
                Case "A": c.Offset(i, 1).value = Hex3(gBusAddr)
                Case "D": c.Offset(i, 1).value = Hex2(gBusData)
            End Select
            c.Offset(i, 4).value = "CONDUCE"
            c.Offset(i, 4).Interior.Color = C_ON(): c.Offset(i, 4).Font.Color = C_WHITE()
            c.Offset(i, 1).Interior.Color = RGB(198, 239, 206)
            Select Case busOf(i)
                Case "I": nInt = nInt + 1
                Case "A": nAddr = nAddr + 1
                Case "D": nData = nData + 1
            End Select
            who = who & emit(i) & " "
        Else
            c.Offset(i, 1).value = "Z"
            c.Offset(i, 4).value = "High-Z"
            c.Offset(i, 4).Interior.Color = C_HIGHZ(): c.Offset(i, 4).Font.Color = RGB(90, 90, 90)
            c.Offset(i, 1).Interior.Color = C_OFF()
        End If
    Next i
    If nInt > 1 Or nAddr > 1 Or nData > 1 Then
        rule = CROSS() & " COLISIÓN DE BUS: más de un emisor habilitado (" & who & ")"
        Nm("tsRule").Interior.Color = C_MISS()
    ElseIf nInt + nAddr + nData = 0 Then
        rule = CHK() & " Regla de Oro: buses en reposo, todos los buffers en High-Z"
        Nm("tsRule").Interior.Color = C_BLUE()
    Else
        rule = CHK() & " Regla de Oro OK: Interno=" & nInt & "  Direcc.=" & nAddr & "  Datos=" & nData & _
               " emisor(es) " & ARR & Trim$(who)
        Nm("tsRule").Interior.Color = C_ON()
    End If
    Nm("tsRule").value = rule
    Nm("tsRule").Font.Color = C_WHITE()
End Sub

'-------------------------------------------------------------------------------
Private Sub RenderControlWord()
    Dim i As Long, s As String, v As Double, act As String, bits As Range, nm_ As Range
    Set bits = Nm("cwBits")
    Set nm_ = Nm("cwNames")
    For i = 0 To NUM_SIGNALS - 1
        bits.Cells(1, i + 1).value = gCW(i)
        Lamp bits.Cells(1, i + 1), gCW(i) = 1
        Lamp nm_.Cells(1, i + 1), gCW(i) = 1, C_NAVY()
        s = s & gCW(i)
        If gCW(i) = 1 Then
            v = v + 2 ^ (NUM_SIGNALS - 1 - i)
            act = act & SignalName(i) & "  "
        End If
    Next i
    Nm("cwBin").value = Left$(s, 8) & " " & Mid$(s, 9, 8) & " " & Right$(s, 8)
    Nm("cwHex").value = Right$("000000" & Hex$(CLng(v)), 6) & "h"
    Nm("cwActive").value = IIf(act = "", "Ninguna señal activa (todos los buffers en High-Z)", "Activas: " & Trim$(act))
End Sub

'-------------------------------------------------------------------------------
Private Sub PaintIndicator(ByVal c As Range, ByVal ind As String)
    c.value = ind
    Select Case ind
        Case "HIT": c.Interior.Color = C_ON(): c.Font.Color = C_WHITE()
        Case "MISS": c.Interior.Color = C_MISS(): c.Font.Color = C_WHITE()
        Case "N/C": c.Interior.Color = C_WARN(): c.Font.Color = C_WHITE()
        Case Else: c.Interior.Color = C_OFF(): c.Font.Color = RGB(120, 120, 120)
    End Select
End Sub

Private Sub PaintCacheLine(ByVal first As Range, ByVal v As Long, ByVal tag As Long, ByRef data() As Long, _
                           ByVal age As Variant, ByVal isL2 As Boolean, ByVal lineIdx As Long)
    Dim k As Long
    first.value = v
    Lamp first, v = 1
    If v = 1 Then
        first.Offset(0, 1).value = Hex2(tag)
        first.Offset(0, 3).value = Hex2(tag * LINE_SIZE) & "-" & Hex2(tag * LINE_SIZE + 7)
    Else
        first.Offset(0, 1).value = "-"
        first.Offset(0, 3).value = "-"
    End If
    For k = 0 To LINE_SIZE - 1
        If isL2 Then
            first.Offset(0, 5 + k).value = IIf(v = 1, Hex2(gL2(lineIdx, k)), "--")
        Else
            first.Offset(0, 5 + k).value = IIf(v = 1, Hex2(data(k)), "--")
        End If
    Next k
    first.Offset(0, 13).value = age
End Sub

Private Sub RenderCaches()
    Dim i As Long, dummy(0 To 7) As Long
    PaintCacheLine Nm("cacheL1I"), gL1I_V, gL1I_Tag, gL1I, "-", False, 0
    PaintCacheLine Nm("cacheL1D"), gL1D_V, gL1D_Tag, gL1D, "-", False, 0
    For i = 0 To L2_LINES - 1
        PaintCacheLine Nm("cacheL2").Offset(i, 0), gL2_V(i), gL2_Tag(i), dummy, gL2_Age(i), True, i
    Next i
    PaintIndicator Nm("indL1I"), gIndL1I
    PaintIndicator Nm("indL1D"), gIndL1D
    PaintIndicator Nm("indL2"), gIndL2
    Nm("sL1IH").value = gStat(ST_L1I_H): Nm("sL1IM").value = gStat(ST_L1I_M)
    Nm("sL1DH").value = gStat(ST_L1D_H): Nm("sL1DM").value = gStat(ST_L1D_M)
    Nm("sL2H").value = gStat(ST_L2_H): Nm("sL2M").value = gStat(ST_L2_M)
End Sub

'-------------------------------------------------------------------------------
Private Sub RenderMMU()
    Dim vpn As Long
    If gBusAddr >= 0 Then
        vpn = gBusAddr \ PAGE_SIZE
        Nm("mmuVA").value = Hex3(gBusAddr) & "h  (" & Bin(gBusAddr, 9) & ")"
        Nm("mmuVPN").value = vpn & "  (" & Bin(vpn, 4) & ")"
        Nm("mmuOFF").value = (gBusAddr Mod PAGE_SIZE) & "  (" & Bin(gBusAddr Mod PAGE_SIZE, 5) & ")"
        Nm("mmuP").value = gPT(vpn, PT_P)
        Nm("mmuPFN").value = IIf(gPT(vpn, PT_P) = 1, CStr(gPT(vpn, PT_PFN)), "-")
        Nm("mmuPA").value = IIf(gPhys >= 0, Hex2(gPhys) & "h  (" & Bin(IIf(gPhys < 0, 0, gPhys), 8) & ")", "-")
    Else
        Nm("mmuVA").value = "-": Nm("mmuVPN").value = "-": Nm("mmuOFF").value = "-"
        Nm("mmuP").value = "-": Nm("mmuPFN").value = "-": Nm("mmuPA").value = "-"
    End If
    Nm("mmuPF").value = gStat(ST_PF)
    Nm("mmuEV").value = gStat(ST_EVICT)
    Nm("mmuWB").value = gStat(ST_WB)
    Nm("mmuPolicy").value = gPolicy
    If gPFActive Then
        Nm("mmuAlert").value = "!!  PAGE FAULT  !!  página " & gLastPF
        Nm("mmuAlert").Interior.Color = C_MISS()
    Else
        Nm("mmuAlert").value = "Traducción normal (sin fallo)"
        Nm("mmuAlert").Interior.Color = C_ON()
    End If
    Nm("mmuAlert").Font.Color = C_WHITE()
End Sub

'-------------------------------------------------------------------------------
Private Sub RenderMemory()
    Dim v() As Variant, i As Long, f As Long, owner As Long, ram As Range, Lbl As Range
    Dim pt() As Variant, k As Long, fm As Range, vpnNow As Long
    Set ram = Nm("memRAM")
    ReDim v(1 To 16, 1 To 16)
    For i = 0 To 255: v(i \ 16 + 1, i Mod 16 + 1) = Hex2(gRam(i)): Next i
    ram.value = v

    Set Lbl = Nm("frmLabels")
    Set fm = Nm("frameMap")
    For f = 0 To NUM_FRAMES - 1
        owner = PageInFrame(f)
        With ram.rows(f * 2 + 1).Resize(2)
            If owner < 0 Then .Interior.Color = C_FREE() Else .Interior.Color = SegmentColor(owner)
            .Font.bold = False
            .Font.Color = RGB(40, 40, 40)
        End With
        If owner < 0 Then
            Lbl.Cells(f * 2 + 1, 1).value = "Marco " & f & ": libre"
            fm.Cells(f + 1, 3).value = "-"
            fm.Cells(f + 1, 4).value = "Libre"
        Else
            Lbl.Cells(f * 2 + 1, 1).value = "Marco " & f & AR & "Pág " & owner & IIf(gPT(owner, PT_D) = 1, " (D)", "") & _
                                            IIf(gPT(owner, PT_L) = 1, " [E/S]", "")
            fm.Cells(f + 1, 3).value = owner
            fm.Cells(f + 1, 4).value = SegmentName(owner) & IIf(gPT(owner, PT_D) = 1, " · sucia", "") & _
                                       IIf(gPT(owner, PT_L) = 1, " · anclada", "")
        End If
    Next f
    If gPhys >= 0 Then
        With ram.Cells(gPhys \ 16 + 1, gPhys Mod 16 + 1)
            .Interior.Color = IIf(gCtl(1) = 1, C_WARN(), C_ACTIVE())
            .Font.bold = True
            .Font.Color = C_NAVY()
        End With
    End If

    ReDim pt(1 To 16, 1 To 8)
    For i = 0 To 15
        pt(i + 1, 1) = gPT(i, PT_P)
        pt(i + 1, 2) = IIf(gPT(i, PT_P) = 1, CStr(gPT(i, PT_PFN)), "-")
        For k = 2 To 7: pt(i + 1, k + 1) = gPT(i, k): Next k
    Next i
    With Nm("ptTable")
        .value = pt
        .Interior.Color = C_WHITE()
        .Font.Color = C_NAVY()
        For i = 0 To 15
            If gPT(i, PT_P) = 1 Then .Cells(i + 1, 1).Interior.Color = RGB(198, 239, 206) _
                                Else .Cells(i + 1, 1).Interior.Color = RGB(255, 199, 206)
            If gPT(i, PT_D) = 1 Then .Cells(i + 1, 3).Interior.Color = RGB(255, 235, 156)
        Next i
        If gBusAddr >= 0 Then .rows(gBusAddr \ PAGE_SIZE + 1).Interior.Color = C_ACTIVE()
        If gPFActive And gLastPF >= 0 Then
            .rows(gLastPF + 1).Interior.Color = C_MISS()
            .rows(gLastPF + 1).Font.Color = C_WHITE()
        End If
    End With
    vpnNow = gLastPF
    Nm("memPF").value = IIf(gPFActive, "PAGE FAULT en página " & vpnNow & " - servicio en curso", _
                            "Page Faults: " & gStat(ST_PF) & "  ·  Desalojos: " & gStat(ST_EVICT) & _
                            "  ·  Swap-out: " & gStat(ST_WB) & "  ·  Política: " & gPolicy)
    Nm("memPF").Interior.Color = IIf(gPFActive, C_MISS(), C_NAVY())
End Sub

'-------------------------------------------------------------------------------
Private Sub RenderDisk()
    Dim v() As Variant, i As Long, st As Range, p As Long
    ReDim v(1 To 32, 1 To 16)
    For i = 0 To 511: v(i \ 16 + 1, i Mod 16 + 1) = Hex2(gDisk(i)): Next i
    Nm("memDisk").value = v
    Set st = Nm("diskStatus")
    For p = 0 To 15
        With st.Cells(p * 2 + 1, 1)
            If gPT(p, PT_P) = 1 Then
                If gPT(p, PT_L) = 1 Then
                    .value = "Anclada en marco " & gPT(p, PT_PFN) & " (E/S)"
                    .Interior.Color = C_IO()
                ElseIf gPT(p, PT_D) = 1 Then
                    .value = "En RAM marco " & gPT(p, PT_PFN) & " · SUCIA (disco desactualizado)"
                    .Interior.Color = RGB(255, 235, 156)
                Else
                    .value = "En RAM marco " & gPT(p, PT_PFN) & " · limpia"
                    .Interior.Color = RGB(198, 239, 206)
                End If
            Else
                .value = "Solo en disco (swap) · P=0"
                .Interior.Color = C_FREE()
            End If
            If gPFActive And p = gLastPF Then .Interior.Color = C_MISS()
        End With
    Next p
End Sub

'-------------------------------------------------------------------------------
Private Sub RenderIO()
    Dim i As Long, v As Long, h As Long, t As Long, mk As String, c As Range
    h = KbdHead(): t = KbdTail()
    For i = 0 To KBD_SIZE - 1
        v = KbdSlot(i)
        Set c = Nm("kbdSlots").Cells(1, i + 1)
        c.value = IIf(v >= 32 And v <= 126, Chr$(v), IIf(v = 0, "·", "?"))
        Nm("kbdHex").Cells(1, i + 1).value = Hex2(v)
        mk = ""
        If i = h Then mk = "H"
        If i = t Then mk = mk & IIf(mk = "", "T", "/T")
        Nm("kbdMarks").Cells(1, i + 1).value = mk
        If gCW(S_EN_KBD) = 1 And PaIO(gMAR) = PaIO(KBD_BASE + i) Then
            c.Interior.Color = C_ON(): c.Font.Color = C_WHITE()
        Else
            c.Interior.Color = C_WHITE(): c.Font.Color = C_NAVY()
        End If
    Next i
    Nm("kbdInfo").value = "HEAD=" & h & "  TAIL=" & t & "  COUNT=" & KbdCount() & "/8" & _
                          IIf(KbdCount() = 0, "  (cola vacía)", IIf(KbdCount() = 8, "  (cola LLENA)", ""))
    For i = 0 To LCD_SIZE - 1
        v = LcdChar(i)
        Set c = Nm("lcdCh" & i)
        c.value = IIf(v >= 32 And v <= 126, Chr$(v), " ")
        If gCW(S_LD_LCD) = 1 And PaIO(gMAR) = PaIO(LCD_BASE + i) Then
            c.Interior.Color = RGB(70, 120, 40)
        Else
            c.Interior.Color = C_LCD_BG()
        End If
    Next i
    Nm("lcdInfo").value = "VRAM 1F0h-1F7h · cursor=" & LcdCursor() & IIf(gCW(S_LD_LCD) = 1, "  · Ld_LCD ACTIVO", "")
End Sub

'-------------------------------------------------------------------------------
Public Sub RenderStatus()
    Dim c As Range
    Set c = Nm("stStatus")
    c.value = gStatus
    Select Case gStatus
        Case "RUN": c.Interior.Color = C_ON()
        Case "PAUSA": c.Interior.Color = C_WARN()
        Case "HALT": c.Interior.Color = C_NAVY()
        Case "ERROR": c.Interior.Color = C_MISS()
        Case Else: c.Interior.Color = C_BLUE()
    End Select
    c.Font.Color = C_WHITE()
    Nm("stCycle").value = gStat(ST_CYCLES)
    Nm("stInstr").value = gStat(ST_INSTR)
    Set c = Nm("stAlert")
    If gStatus = "ERROR" Then
        c.value = CROSS() & " ERROR: " & gMsg
        c.Interior.Color = C_MISS()
    ElseIf gPFActive Then
        c.value = gMsg
        c.Interior.Color = C_MISS()
    ElseIf gMsg <> "" Then
        c.value = gMsg
        c.Interior.Color = IIf(gStatus = "HALT", C_NAVY(), C_BLUE())
    Else
        c.value = "Sin alertas."
        c.Interior.Color = C_BLUE()
    End If
    c.Font.Color = C_WHITE()
End Sub
