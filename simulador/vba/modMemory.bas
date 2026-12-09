Attribute VB_Name = "modMemory"
'===============================================================================
' Módulo   : modMemory
' Propósito: MMU (traducción virtual -> física), memoria virtual paginada,
'            servicio de Page Fault y políticas de reemplazo FIFO / LRU / Reloj.
'
'   Dirección virtual (9 bits):  VA = VPN(4 bits) · offset(5 bits)
'       VPN    = VA \ 32         (0..15)
'       offset = VA mod 32       (0..31)
'   Dirección física  (8 bits):  PA = PFN(3 bits) · offset(5 bits)
'       PA     = PFN * 32 + offset
'
'   La página 15 (E/S mapeada: teclado + LCD) está ANCLADA al marco 7 y es
'   NO CACHEABLE, por lo que solo los marcos 0..6 participan del reemplazo.
'===============================================================================
Option Explicit

' Lectura virtual de un byte. isInstr = True usa L1I; False usa L1D.
' Devuelve False si ocurrió un Page Fault (el micro-paso debe reintentarse).
Public Function VirtualRead(ByVal va As Long, ByVal isInstr As Boolean, ByRef value As Long) As Boolean
    Dim pa As Long
    If Not Translate(va, False, pa) Then Exit Function
    If (va \ PAGE_SIZE) = IO_PAGE Then
        value = gRam(pa)                       ' región E/S: acceso directo (no cacheable)
        If isInstr Then gIndL1I = "N/C" Else gIndL1D = "N/C"
        gIndL2 = "N/C"
    Else
        value = CacheRead(pa, isInstr)
    End If
    VirtualRead = True
End Function

' Escritura virtual de un byte (write-through + write-allocate en L1D).
Public Function VirtualWrite(ByVal va As Long, ByVal value As Long) As Boolean
    Dim pa As Long
    If Not Translate(va, True, pa) Then Exit Function
    If (va \ PAGE_SIZE) = IO_PAGE Then
        gRam(pa) = value And 255
        gIndL1D = "N/C": gIndL2 = "N/C"
    Else
        CacheWrite pa, value And 255
    End If
    VirtualWrite = True
End Function

' Traduce VA -> PA consultando la tabla de páginas. Actualiza bits R, D y el
' instante de uso (LRU). Si P = 0 dispara el servicio de Page Fault.
Public Function Translate(ByVal va As Long, ByVal isWrite As Boolean, ByRef pa As Long) As Boolean
    Dim vpn As Long, off As Long
    If va < 0 Or va >= VMEM_SIZE Then
        RaiseSim "ACCESO FUERA DE RANGO: dirección virtual " & Hex$(va) & "h fuera de 000h-1FFh."
    End If
    vpn = va \ PAGE_SIZE
    off = va Mod PAGE_SIZE
    gTime = gTime + 1
    gBusAddr = va: gBusAddrSrc = "MAR"
    If gPT(vpn, PT_P) = 0 Then
        ServicePageFault vpn
        Exit Function
    End If
    gPT(vpn, PT_R) = 1
    gPT(vpn, PT_TUSE) = gTime
    If isWrite Then gPT(vpn, PT_D) = 1
    pa = gPT(vpn, PT_PFN) * PAGE_SIZE + off
    gPhys = pa
    Translate = True
End Function

' Dirección física de un registro de E/S (página 15 anclada al marco 7)
Public Function PaIO(ByVal va As Long) As Long
    PaIO = IO_FRAME * PAGE_SIZE + (va - IO_PAGE * PAGE_SIZE)
End Function

' Página virtual alojada en el marco f (-1 si el marco está libre)
Public Function PageInFrame(ByVal f As Long) As Long
    Dim vpn As Long
    PageInFrame = -1
    For vpn = 0 To NUM_PAGES - 1
        If gPT(vpn, PT_P) = 1 And gPT(vpn, PT_PFN) = f Then PageInFrame = vpn: Exit Function
    Next vpn
End Function

Private Function FindFreeFrame() As Long
    Dim f As Long
    FindFreeFrame = -1
    For f = 0 To NUM_FRAMES - 1
        If f <> IO_FRAME Then
            If PageInFrame(f) < 0 Then FindFreeFrame = f: Exit Function
        End If
    Next f
End Function

'-------------------------------------------------------------------------------
' Servicio de Page Fault (rutina del "sistema operativo" simulado)
'   1) Se detiene el reloj de la CPU (el micro-paso NO avanza).
'   2) Se busca un marco libre; si no hay, se elige víctima según la política.
'   3) Si la víctima tiene Dirty = 1 se escribe a disco (swap-out).
'   4) Se copia el bloque de 32 B desde disco al marco (swap-in).
'   5) Se actualiza la tabla (P=1, PFN, D=0, R=1) y se reanuda la instrucción.
'-------------------------------------------------------------------------------
Public Sub ServicePageFault(ByVal vpn As Long)
    Dim frame As Long, victim As Long, k As Long, msg As String
    gPFActive = True
    gStat(ST_PF) = gStat(ST_PF) + 1
    gStat(ST_PENALTY) = gStat(ST_PENALTY) + T_PAGEFAULT
    gPT(vpn, PT_FAULTS) = gPT(vpn, PT_FAULTS) + 1
    gLastPF = vpn

    msg = "PAGE FAULT #" & gStat(ST_PF) & ": página " & vpn & " (VA " & Hex3(vpn * PAGE_SIZE) & "h-" & _
          Hex3(vpn * PAGE_SIZE + 31) & "h) con P=0. "
    frame = FindFreeFrame()
    If frame < 0 Then
        victim = ChooseVictim()
        frame = gPT(victim, PT_PFN)
        msg = msg & "RAM llena" & ARR & "víctima " & gPolicy & ": página " & victim & " (marco " & frame & "). "
        If gPT(victim, PT_D) = 1 Then
            For k = 0 To PAGE_SIZE - 1
                gDisk(victim * PAGE_SIZE + k) = gRam(frame * PAGE_SIZE + k)
            Next k
            gStat(ST_WB) = gStat(ST_WB) + 1
            msg = msg & "Dirty=1" & ARR & "swap-out a disco. "
        Else
            msg = msg & "Dirty=0" & ARR & "se descarta sin escribir. "
        End If
        gPT(victim, PT_P) = 0
        gPT(victim, PT_PFN) = -1
        gPT(victim, PT_D) = 0
        gPT(victim, PT_R) = 0
        gStat(ST_EVICT) = gStat(ST_EVICT) + 1
        InvalidateFrame frame
    Else
        msg = msg & "Marco libre: " & frame & ". "
    End If

    For k = 0 To PAGE_SIZE - 1
        gRam(frame * PAGE_SIZE + k) = gDisk(vpn * PAGE_SIZE + k)
    Next k
    gPT(vpn, PT_P) = 1
    gPT(vpn, PT_PFN) = frame
    gPT(vpn, PT_D) = 0
    gPT(vpn, PT_R) = 1
    gPT(vpn, PT_TLOAD) = gTime
    gPT(vpn, PT_TUSE) = gTime
    msg = msg & "Swap-in 32 B disco" & ARR & "marco " & frame & "; tabla actualizada (P=1). Se reanuda la instrucción."
    gEvent = msg
    gMsg = msg
End Sub

' Selección de la página víctima entre las páginas presentes y no ancladas.
Private Function ChooseVictim() As Long
    Dim vpn As Long, best As Long, bestT As Long, guard As Long, owner As Long
    best = -1
    Select Case gPolicy
        Case "LRU"                          ' menor instante de último uso
            For vpn = 0 To NUM_PAGES - 1
                If gPT(vpn, PT_P) = 1 And gPT(vpn, PT_L) = 0 Then
                    If best < 0 Or gPT(vpn, PT_TUSE) < bestT Then best = vpn: bestT = gPT(vpn, PT_TUSE)
                End If
            Next vpn
        Case "RELOJ"                        ' segunda oportunidad con bit R
            Do While guard < 3 * NUM_FRAMES
                owner = PageInFrame(gClockHand)
                gClockHand = (gClockHand + 1) Mod NUM_FRAMES
                If owner >= 0 Then
                    If gPT(owner, PT_L) = 0 Then
                        If gPT(owner, PT_R) = 1 Then
                            gPT(owner, PT_R) = 0          ' segunda oportunidad
                        Else
                            best = owner
                            Exit Do
                        End If
                    End If
                End If
                guard = guard + 1
            Loop
        Case Else                           ' FIFO: menor instante de carga
            For vpn = 0 To NUM_PAGES - 1
                If gPT(vpn, PT_P) = 1 And gPT(vpn, PT_L) = 0 Then
                    If best < 0 Or gPT(vpn, PT_TLOAD) < bestT Then best = vpn: bestT = gPT(vpn, PT_TLOAD)
                End If
            Next vpn
    End Select
    If best < 0 Then RaiseSim "No existe página reemplazable (todas ancladas)."
    ChooseVictim = best
End Function

'-------------------------------------------------------------------------------
' Reinicio de la jerarquía de memoria (Reset limpio)
'-------------------------------------------------------------------------------
Public Sub ResetMemory()
    Dim i As Long, k As Long
    For i = 0 To VMEM_SIZE - 1: gDisk(i) = gPristine(i): Next i
    For i = 0 To RAM_SIZE - 1: gRam(i) = 0: Next i
    For i = 0 To NUM_PAGES - 1
        For k = 0 To PT_COLS - 1: gPT(i, k) = 0: Next k
        gPT(i, PT_PFN) = -1
    Next i
    ' Página de E/S anclada (locked) al marco 7
    For k = 0 To PAGE_SIZE - 1
        gRam(IO_FRAME * PAGE_SIZE + k) = gDisk(IO_PAGE * PAGE_SIZE + k)
    Next k
    gPT(IO_PAGE, PT_P) = 1
    gPT(IO_PAGE, PT_PFN) = IO_FRAME
    gPT(IO_PAGE, PT_L) = 1
    gClockHand = 0
    gTime = 0
    gLastPF = -1
    IOReset
    ResetCaches
End Sub

' UDF para la hoja (inspector de memoria): mnemónico de un opcode en hex
Public Function SIM_MNEMONICO(ByVal opHex As Variant, Optional ByVal op1Hex As Variant = "00", _
                              Optional ByVal op2Hex As Variant = "00") As String
    On Error GoTo Fail
    SIM_MNEMONICO = Disasm(CLng("&H" & CStr(opHex)), CLng("&H" & CStr(op1Hex)), CLng("&H" & CStr(op2Hex)))
    Exit Function
Fail:
    SIM_MNEMONICO = "?"
End Function
