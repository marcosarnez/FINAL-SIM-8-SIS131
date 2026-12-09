Attribute VB_Name = "modConfig"
'===============================================================================
' SIM-8 · Simulador de CPU de 8 bits — SIS-131 Arquitectura de Computadoras (UCB)
'-------------------------------------------------------------------------------
' Módulo   : modConfig
' Propósito: Constantes de la arquitectura (mapa de memoria, caché, E/S),
'            catálogo de señales de la micro-palabra de control y paleta de
'            colores de la interfaz. NO contiene lógica: solo parámetros.
'===============================================================================
Option Explicit

Public Const APP_NAME As String = "SIM-8"
Public Const APP_VERSION As String = "3.0-final"

' ---- Hojas del libro ---------------------------------------------------------
Public Const SH_PORTADA As String = "Portada"
Public Const SH_CPU As String = "CPU"
Public Const SH_MEM As String = "Memoria"
Public Const SH_DISK As String = "MemVirtual"
Public Const SH_EDITOR As String = "Editor"
Public Const SH_PROG As String = "Programas"
Public Const SH_ISA As String = "ISA"
Public Const SH_STATS As String = "Estadisticas"
Public Const SH_LOG As String = "Log"
Public Const SH_STATE As String = "_Estado"

' ---- Geometría de memoria (Von Neumann: código y datos comparten memoria) ----
Public Const PAGE_SIZE As Long = 32        ' bytes por página / marco
Public Const NUM_PAGES As Long = 16        ' páginas virtuales 0..15  -> 512 B
Public Const NUM_FRAMES As Long = 8        ' marcos físicos 0..7      -> 256 B
Public Const VMEM_SIZE As Long = 512       ' 000h..1FFh  (9 bits de dirección)
Public Const RAM_SIZE As Long = 256        ' 00h..FFh    (8 bits de dirección)

' ---- E/S mapeada en memoria: página 15 anclada (locked) al marco 7 -----------
Public Const IO_PAGE As Long = 15
Public Const IO_FRAME As Long = 7
Public Const KBD_BASE As Long = &H1E0      ' cola circular del teclado (8 B)
Public Const KBD_HEAD As Long = &H1E8      ' puntero de lectura (cabeza)
Public Const KBD_TAIL As Long = &H1E9      ' puntero de escritura (cola)
Public Const KBD_COUNT As Long = &H1EA     ' bytes pendientes en la cola
Public Const LCD_BASE As Long = &H1F0      ' buffer de video del LCD 8x1 (8 B)
Public Const LCD_CURSOR As Long = &H1F8    ' posición del cursor del LCD
Public Const KBD_SIZE As Long = 8
Public Const LCD_SIZE As Long = 8
Public Const LCD_CLEAR_CODE As Long = &HC  ' OUT de 0Ch = limpiar pantalla

' ---- Caché --------------------------------------------------------------------
Public Const LINE_SIZE As Long = 8          ' bytes por línea
Public Const L2_LINES As Long = 4           ' 4 líneas x 8 B = 32 B

' ---- Latencias del modelo de tiempo (ciclos) usadas para AMAT ---------------
Public Const T_L1 As Long = 1
Public Const T_L2 As Long = 4
Public Const T_RAM As Long = 20
Public Const T_PAGEFAULT As Long = 200

' ---- Límites de seguridad (estabilidad: cero cuelgues) -----------------------
Public Const MAX_RUN_CYCLES As Long = 50000 ' tope de ciclos por corrida continua
Public Const MAX_LOG_ROWS As Long = 20000   ' filas máximas del log
Public Const MAX_HIST_ROWS As Long = 2000   ' filas máximas del historial
Public Const MAX_SRC_LINES As Long = 120    ' líneas del editor de código

' ---- Índices de señales de la micro-palabra de control (24 bits) -------------
'      bit de la palabra = 23 - índice  (En_PC es el MSB, En_IOA el LSB)
Public Const S_EN_PC As Long = 0
Public Const S_LD_PC As Long = 1
Public Const S_INC_PC As Long = 2
Public Const S_LD_MAR As Long = 3
Public Const S_EN_MAR As Long = 4
Public Const S_MEM_R As Long = 5
Public Const S_MEM_W As Long = 6
Public Const S_LD_MDR As Long = 7
Public Const S_EN_MDR As Long = 8
Public Const S_LD_IR As Long = 9
Public Const S_EN_IR As Long = 10
Public Const S_EN_ALU As Long = 11
Public Const S_LD_FLG As Long = 12
Public Const S_LD_AX As Long = 13          ' Ld_reg(r) = S_LD_AX + 2*r
Public Const S_EN_AX As Long = 14          ' En_reg(r) = S_EN_AX + 2*r
Public Const S_EN_KBD As Long = 21
Public Const S_LD_LCD As Long = 22
Public Const S_EN_IOA As Long = 23
Public Const NUM_SIGNALS As Long = 24

' ---- Índices del arreglo de estadísticas -------------------------------------
Public Const ST_L1I_H As Long = 0
Public Const ST_L1I_M As Long = 1
Public Const ST_L1D_H As Long = 2
Public Const ST_L1D_M As Long = 3
Public Const ST_L2_H As Long = 4
Public Const ST_L2_M As Long = 5
Public Const ST_PF As Long = 6
Public Const ST_EVICT As Long = 7
Public Const ST_WB As Long = 8
Public Const ST_CYCLES As Long = 9
Public Const ST_INSTR As Long = 10
Public Const ST_PENALTY As Long = 11
Public Const NUM_STATS As Long = 12

' ---- Columnas de la tabla de páginas (gPT) -----------------------------------
Public Const PT_P As Long = 0       ' bit Presente
Public Const PT_PFN As Long = 1     ' marco físico (-1 = ninguno)
Public Const PT_D As Long = 2       ' Dirty bit
Public Const PT_R As Long = 3       ' bit de Referencia
Public Const PT_L As Long = 4       ' Lock (anclada, no reemplazable)
Public Const PT_TLOAD As Long = 5   ' instante de carga  (FIFO)
Public Const PT_TUSE As Long = 6    ' último uso          (LRU)
Public Const PT_FAULTS As Long = 7  ' fallos acumulados de la página
Public Const PT_COLS As Long = 8

'-------------------------------------------------------------------------------
' Catálogos
'-------------------------------------------------------------------------------
Public Function SignalName(ByVal i As Long) As String
    Static names As Variant
    If IsEmpty(names) Then
        names = Split("En_PC,Ld_PC,Inc_PC,Ld_MAR,En_MAR,Mem_R,Mem_W,Ld_MDR,En_MDR,Ld_IR,En_IR,En_ALU,Ld_FLG," & _
                      "Ld_AX,En_AX,Ld_BX,En_BX,Ld_CX,En_CX,Ld_DX,En_DX,En_KBD,Ld_LCD,En_IOA", ",")
    End If
    SignalName = names(i)
End Function

Public Function RegName(ByVal r As Long) As String
    Select Case r
        Case 0: RegName = "AX"
        Case 1: RegName = "BX"
        Case 2: RegName = "CX"
        Case 3: RegName = "DX"
        Case Else: RegName = "??"
    End Select
End Function

' Flechas y símbolos Unicode (el código fuente se guarda en ANSI 1252)
Public Function AR() As String
    AR = " " & ChrW(&H2190) & " "      ' <-
End Function

Public Function ARR() As String
    ARR = " " & ChrW(&H2192) & " "     ' ->
End Function

Public Function CHK() As String
    CHK = ChrW(&H2714)                 ' OK
End Function

Public Function CROSS() As String
    CROSS = ChrW(&H2716)               ' X
End Function

'-------------------------------------------------------------------------------
' Paleta de colores (identidad visual del equipo)
'-------------------------------------------------------------------------------
Public Function C_NAVY() As Long
    C_NAVY = RGB(12, 45, 87)
End Function

Public Function C_BLUE() As Long
    C_BLUE = RGB(31, 97, 160)
End Function

Public Function C_SKY() As Long
    C_SKY = RGB(221, 235, 247)
End Function

Public Function C_GOLD() As Long
    C_GOLD = RGB(255, 192, 0)
End Function

Public Function C_ON() As Long          ' señal activa / HIT
    C_ON = RGB(0, 176, 80)
End Function

Public Function C_OFF() As Long         ' señal en reposo
    C_OFF = RGB(230, 230, 230)
End Function

Public Function C_HIGHZ() As Long       ' alta impedancia
    C_HIGHZ = RGB(200, 200, 200)
End Function

Public Function C_MISS() As Long        ' fallo / alerta
    C_MISS = RGB(230, 30, 30)
End Function

Public Function C_WARN() As Long
    C_WARN = RGB(255, 153, 0)
End Function

Public Function C_WHITE() As Long
    C_WHITE = RGB(255, 255, 255)
End Function

Public Function C_CODE() As Long        ' segmento de código
    C_CODE = RGB(226, 239, 218)
End Function

Public Function C_DATA() As Long        ' segmento de datos
    C_DATA = RGB(255, 242, 204)
End Function

Public Function C_IO() As Long          ' región de E/S
    C_IO = RGB(252, 228, 214)
End Function

Public Function C_FREE() As Long        ' marco libre
    C_FREE = RGB(242, 242, 242)
End Function

Public Function C_ACTIVE() As Long      ' celda accedida
    C_ACTIVE = RGB(255, 255, 0)
End Function

Public Function C_LCD_BG() As Long
    C_LCD_BG = RGB(30, 60, 20)
End Function

Public Function C_LCD_FG() As Long
    C_LCD_FG = RGB(150, 255, 90)
End Function

' Color de fondo según el segmento lógico de una página virtual
Public Function SegmentColor(ByVal vpn As Long) As Long
    If vpn = IO_PAGE Then
        SegmentColor = C_IO()
    ElseIf vpn <= 3 Then
        SegmentColor = C_CODE()
    Else
        SegmentColor = C_DATA()
    End If
End Function

Public Function SegmentName(ByVal vpn As Long) As String
    If vpn = IO_PAGE Then
        SegmentName = "E/S"
    ElseIf vpn <= 3 Then
        SegmentName = "Código"
    Else
        SegmentName = "Datos"
    End If
End Function
