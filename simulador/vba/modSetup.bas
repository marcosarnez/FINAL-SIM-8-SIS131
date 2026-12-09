Attribute VB_Name = "modSetup"
'===============================================================================
' Módulo   : modSetup
' Propósito: Construye TODA la interfaz del libro desde código (infraestructura
'            como código): hojas, formatos, rangos con nombre, botones,
'            control deslizante de velocidad, listas desplegables y gráficos.
'            Ejecutar BuildAll reconstruye el simulador desde cero.
'===============================================================================
Option Explicit

Private Const COLW As Double = 4.3

'===============================================================================
' Helpers de maquetación
'===============================================================================
Private Sub Box(ByVal ws As Worksheet, ByVal addr As String, Optional ByVal txt As Variant, _
                Optional ByVal fill As Long = -1, Optional ByVal fc As Long = -1, Optional ByVal bold As Boolean = False, _
                Optional ByVal sz As Single = 0, Optional ByVal ha As Long = xlCenter, Optional ByVal border As Boolean = False)
    With ws.Range(addr)
        If .Cells.Count > 1 Then .Merge
        If Not IsMissing(txt) Then .Cells(1, 1).value = txt
        If fill <> -1 Then .Interior.Color = fill
        If fc <> -1 Then .Font.Color = fc
        .Font.bold = bold
        If sz > 0 Then .Font.Size = sz
        .HorizontalAlignment = ha
        .VerticalAlignment = xlCenter
        If border Then
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(170, 180, 195)
        End If
    End With
End Sub

Private Sub Hdr(ByVal ws As Worksheet, ByVal addr As String, ByVal txt As String)
    Box ws, addr, txt, C_NAVY(), C_WHITE(), True, 11, xlLeft
    ws.Range(addr).IndentLevel = 1
End Sub

Private Sub Lbl(ByVal ws As Worksheet, ByVal addr As String, ByVal txt As String, Optional ByVal ha As Long = xlLeft)
    Box ws, addr, txt, C_SKY(), C_NAVY(), True, 9, ha, True
End Sub

Private Sub Fld(ByVal ws As Worksheet, ByVal addr As String, ByVal rangeName As String, Optional ByVal txt As Variant = "", _
                Optional ByVal sz As Single = 10)
    ws.Range(addr).NumberFormat = "@"
    Box ws, addr, txt, C_WHITE(), C_NAVY(), True, sz, xlCenter, True
    NameIt ws, ws.Range(addr).Cells(1, 1).Address, rangeName
End Sub

Private Sub NameIt(ByVal ws As Worksheet, ByVal addr As String, ByVal rangeName As String)
    ThisWorkbook.names.Add Name:=rangeName, RefersTo:="='" & ws.Name & "'!" & ws.Range(addr).Address
End Sub

Private Function Btn(ByVal ws As Worksheet, ByVal addr As String, ByVal caption As String, ByVal macro As String, _
                     ByVal fill As Long, Optional ByVal sz As Single = 10) As Shape
    Dim r As Range, s As Shape
    Set r = ws.Range(addr)
    Set s = ws.Shapes.AddShape(5, r.Left + 2, r.Top + 2, r.Width - 4, r.Height - 4)   ' 5 = rectángulo redondeado
    s.Name = "btn" & macro & ws.Index & ws.Shapes.Count
    s.fill.ForeColor.RGB = fill
    s.Line.ForeColor.RGB = RGB(255, 255, 255)
    s.Line.Weight = 1
    s.Shadow.Visible = msoTrue
    s.Shadow.OffsetX = 1.5: s.Shadow.OffsetY = 1.5: s.Shadow.Transparency = 0.6
    With s.TextFrame2
        .VerticalAnchor = msoAnchorMiddle
        .MarginLeft = 2: .MarginRight = 2
        With .TextRange
            .Text = caption
            .Font.Size = sz
            .Font.bold = msoTrue
            .Font.fill.ForeColor.RGB = RGB(255, 255, 255)
            .ParagraphFormat.Alignment = msoAlignCenter
        End With
    End With
    s.OnAction = macro
    s.Placement = xlMove
    Set Btn = s
End Function

Private Sub SetGrid(ByVal ws As Worksheet, ByVal lastCol As Long, ByVal w As Double)
    ActiveWindow.DisplayGridlines = False
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 9
    ws.Columns(1).ColumnWidth = 1.5
    ws.Range(ws.Columns(2), ws.Columns(lastCol)).ColumnWidth = w
End Sub

Private Function NewSheet(ByVal sheetName As String, ByVal tabColor As Long) As Worksheet
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = sheetName
    ws.Tab.Color = tabColor
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    Set NewSheet = ws
End Function

Private Sub Banner(ByVal ws As Worksheet, ByVal lastCol As String, ByVal subtitle As String)
    Box ws, "B1:D3", "", C_NAVY()
    Box ws, "E1:" & lastCol & "2", "", C_NAVY(), C_WHITE(), True, 16, xlLeft
    ws.Range("E1").Formula = "=""SIM-8 · Simulador de CPU de 8 bits   |   Equipo: ""&cfgTeam"
    Box ws, "E3:" & lastCol & "3", subtitle, C_BLUE(), C_WHITE(), False, 9, xlLeft
    ws.rows(1).RowHeight = 18: ws.rows(2).RowHeight = 18: ws.rows(3).RowHeight = 16
End Sub

Private Sub PlaceLogo(ByVal ws As Worksheet, ByVal logoPath As String, ByVal addr As String)
    Dim r As Range, s As Shape
    If Len(logoPath) = 0 Then Exit Sub
    If Dir(logoPath) = "" Then Exit Sub
    Set r = ws.Range(addr)
    Set s = ws.Shapes.AddPicture(logoPath, msoFalse, msoTrue, r.Left + 2, r.Top + 2, -1, -1)
    s.LockAspectRatio = msoTrue
    s.Height = r.Height - 4
    If s.Width > r.Width - 4 Then s.Width = r.Width - 4
    s.Left = r.Left + (r.Width - s.Width) / 2
    s.Name = "logo" & ws.Index
End Sub

'===============================================================================
' PUNTO DE ENTRADA
'===============================================================================
Public Sub BuildAll(Optional ByVal logoPath As String = "")
    Dim ws As Worksheet, keep As Worksheet, i As Long
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    ' Limpieza completa (permite reconstruir)
    For i = ThisWorkbook.names.Count To 1 Step -1
        ThisWorkbook.names(i).Delete
    Next i
    Set keep = ThisWorkbook.Worksheets(1)
    keep.Name = "tmp_build"
    Do While ThisWorkbook.Worksheets.Count > 1
        ThisWorkbook.Worksheets(2).Delete
    Loop

    ' Orden de creación: primero las hojas referenciadas por fórmulas/nombres
    BuildPortada logoPath
    BuildProgramas
    BuildLog
    BuildCPU logoPath
    BuildMemoria
    BuildDisco
    BuildEditor
    BuildISA
    BuildEstadisticas
    BuildEstado
    keep.Delete
    ' Orden final de pestañas
    ThisWorkbook.Worksheets(SH_PROG).Move After:=ThisWorkbook.Worksheets(SH_EDITOR)
    ThisWorkbook.Worksheets(SH_LOG).Move After:=ThisWorkbook.Worksheets(SH_STATS)

    ' Catálogo inicial y carga del programa P1
    SeedCatalog
    Application.Calculation = xlCalculationAutomatic
    Nm("selEditor").value = "ARITMETICO_BUCLE"
    BtnAbrir
    InitMachineBlank
    LoadProgramFromSource P1(), "ARITMETICO_BUCLE"
    BuildCharts

    ThisWorkbook.Worksheets(SH_PORTADA).Activate
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Sub

' Deja las hojas con valores válidos antes del primer LoadState
Private Sub InitMachineBlank()
    Dim i As Long
    For i = 0 To 511: gPristine(i) = 0: Next i
    gStatus = "LISTO"
    gPolicy = "FIFO"
    ResetCPU
    ResetMemory
    ClearTransient
    RenderAll
    SaveState
End Sub

'===============================================================================
' PORTADA
'===============================================================================
Private Sub BuildPortada(ByVal logoPath As String)
    Dim ws As Worksheet, r As Long, items As Variant, i As Long
    Set ws = NewSheet(SH_PORTADA, C_NAVY())
    SetGrid ws, 30, 4.3
    ws.Columns("B:AD").ColumnWidth = 4.3

    Box ws, "B2:AD3", "UNIVERSIDAD CATÓLICA BOLIVIANA ""SAN PABLO""", C_NAVY(), C_WHITE(), True, 18
    Box ws, "B4:AD4", "SEDE SANTA CRUZ — DEPARTAMENTO DE INGENIERÍAS Y CIENCIAS EXACTAS — INGENIERÍA DE SOFTWARE", C_BLUE(), C_WHITE(), True, 10
    Box ws, "B5:AD5", "SIS-131 ARQUITECTURA DE COMPUTADORAS · Docente: Ing. Paulo César Loayza Carrasco · Examen Final II-2026", C_SKY(), C_NAVY(), True, 10
    Box ws, "B7:J15", "", C_WHITE()
    PlaceLogo ws, logoPath, "B7:J15"
    Box ws, "L7:AD9", "SIM-8", C_WHITE(), C_NAVY(), True, 36, xlLeft
    Box ws, "L10:AD11", "Simulador de CPU de 8 bits · Von Neumann · Buses tri-estado · Caché L1I/L1D/L2 · Memoria virtual paginada · E/S mapeada · Editor CRUD", _
        C_WHITE(), C_BLUE(), True, 11, xlLeft
    ws.Range("L10").WrapText = True
    Box ws, "L12:AD12", "Versión " & APP_VERSION & " · Excel + VBA (.xlsm) · Proyecto integrador — Regalo a la comunidad académica", C_WHITE(), RGB(90, 90, 90), False, 9, xlLeft

    Hdr ws, "B17:O17", "IDENTIDAD DEL EQUIPO (edite estas celdas)"
    Lbl ws, "B18:E18", "Equipo"
    Fld ws, "F18:O18", "cfgTeam", "NOMBRE DEL EQUIPO", 12
    For i = 1 To 3
        Lbl ws, "B" & (18 + i) & ":E" & (18 + i), "Integrante " & i
        Fld ws, "F" & (18 + i) & ":K" & (18 + i), "cfgMember" & i, "Nombre Apellido"
        Fld ws, "L" & (18 + i) & ":O" & (18 + i), "cfgRole" & i, Choose(i, "CPU / Buses", "Memoria / Caché", "E/S / Editor")
    Next i
    Lbl ws, "B22:E22", "Repositorio"
    Fld ws, "F22:O22", "cfgRepo", "https://github.com/<equipo>/<repositorio>"
    Lbl ws, "B23:E23", "Portal web"
    Fld ws, "F23:O23", "cfgWeb", "https://<equipo>.github.io/<repositorio>/"

    Hdr ws, "Q17:AD17", "NAVEGACIÓN"
    Btn ws, "Q18:V19", "CPU · Panel principal", "GoCPU", C_BLUE()
    Btn ws, "W18:AD19", "Memoria RAM / Tabla", "GoMemoria", C_BLUE()
    Btn ws, "Q20:V21", "Editor CRUD", "GoEditor", RGB(112, 48, 160)
    Btn ws, "W20:AD21", "Estadísticas y gráficos", "GoStats", C_ON()
    Btn ws, "Q22:AD23", "Ejecutar pruebas automatizadas (regresión)", "BtnRunTests", C_GOLD()

    Hdr ws, "B25:AD25", "INICIO RÁPIDO"
    items = Array( _
        "1. Habilite macros (Archivo > Opciones > Centro de confianza, o 'Habilitar contenido').", _
        "2. En la hoja CPU elija un programa del catálogo y presione CARGAR (ensambla y lo coloca en la memoria virtual/disco).", _
        "3. Use PASO µ (un ciclo de reloj), PASO INSTR. (instrucción completa) o RUN (continuo). Ajuste el retardo con el deslizador.", _
        "4. Observe la fase activa (FETCH/DECODE/EXECUTE/STORE), la micro-palabra, los buffers tri-estado y los buses.", _
        "5. Los Page Faults se resaltan en rojo; cambie la política FIFO / LRU / RELOJ y compare en Estadísticas.", _
        "6. Programa de E/S: escriba texto en TECLADO, presione TECLEAR y luego RUN: el LCD 8x1 hace eco.", _
        "7. En Editor puede CREAR, EDITAR, GUARDAR, BORRAR y ENSAMBLAR Y EJECUTAR sus propios programas.", _
        "8. Puede modificar en vivo registros (hex) o bytes de RAM: el simulador respeta los cambios y mantiene la coherencia de caché.")
    For i = 0 To UBound(items)
        Box ws, "B" & (26 + i) & ":AD" & (26 + i), items(i), C_WHITE(), C_NAVY(), False, 10, xlLeft
    Next i

    Hdr ws, "B35:AD35", "LEYENDA DE COLORES"
    Box ws, "B36:D36", "", C_ON(): Box ws, "E36:M36", "Señal activa · buffer conduce · HIT", , C_NAVY(), , 9, xlLeft
    Box ws, "O36:Q36", "", C_GOLD(): Box ws, "R36:AD36", "Registro que CARGA (Ld) en este ciclo", , C_NAVY(), , 9, xlLeft
    Box ws, "B37:D37", "", C_HIGHZ(): Box ws, "E37:M37", "Reposo · Alta impedancia (High-Z)", , C_NAVY(), , 9, xlLeft
    Box ws, "O37:Q37", "", C_MISS(): Box ws, "R37:AD37", "MISS · PAGE FAULT · error / colisión", , C_NAVY(), , 9, xlLeft
    Box ws, "B38:D38", "", C_WARN(): Box ws, "E38:M38", "E/S no cacheable (N/C) · escritura", , C_NAVY(), , 9, xlLeft
    Box ws, "O38:Q38", "", C_CODE(): Box ws, "R38:AD38", "Segmento de código (pág. 0-3)", , C_NAVY(), , 9, xlLeft
    Box ws, "B39:D39", "", C_DATA(): Box ws, "E39:M39", "Segmento de datos (pág. 4-14)", , C_NAVY(), , 9, xlLeft
    Box ws, "O39:Q39", "", C_IO(): Box ws, "R39:AD39", "E/S mapeada (pág. 15 anclada al marco 7)", , C_NAVY(), , 9, xlLeft
End Sub

'===============================================================================
' CPU · PANEL PRINCIPAL
'===============================================================================
Private Sub BuildCPU(ByVal logoPath As String)
    Dim ws As Worksheet, i As Long, r As Long, regs As Variant, roles As Variant, c As Long, sh As Shape
    Set ws = NewSheet(SH_CPU, C_BLUE())
    SetGrid ws, 40, COLW
    ActiveWindow.Zoom = 85
    Banner ws, "AN", "UCB San Pablo · SIS-131 Arquitectura de Computadoras · CPU 8 bits Von Neumann · 1 núcleo, 1 proceso, 1 hilo"
    PlaceLogo ws, logoPath, "B1:D3"

    ' ---------------- Panel de control ----------------
    ws.rows(5).RowHeight = 17: ws.rows(6).RowHeight = 17
    Btn ws, "B5:E6", "CARGAR", "BtnLoadSelected", C_BLUE()
    Btn ws, "F5:I6", "PASO µ", "BtnStepMicro", RGB(112, 48, 160)
    Btn ws, "J5:M6", "PASO INSTR.", "BtnStepInstr", RGB(112, 48, 160)
    Btn ws, "N5:Q6", "RUN  >", "BtnRun", C_ON()
    Btn ws, "R5:U6", "PAUSA  ||", "BtnPause", C_WARN()
    Btn ws, "V5:Y6", "RESET", "BtnReset", C_MISS()
    Lbl ws, "Z5:AB5", "Programa"
    Fld ws, "AC5:AN5", "selProg", "ARITMETICO_BUCLE"
    Lbl ws, "Z6:AB6", "Reemplazo"
    Fld ws, "AC6:AE6", "selPolicy", "FIFO"
    Lbl ws, "AF6:AH6", "Retardo ms"
    ws.Range("AI6:AJ6").NumberFormat = "0"
    Box ws, "AI6:AJ6", 300, C_WHITE(), C_NAVY(), True, 10, xlCenter, True
    NameIt ws, "AI6", "cfgDelay"
    Set sh = ws.Shapes.AddFormControl(xlScrollBar, ws.Range("AK6").Left + 2, ws.Range("AK6").Top + 2, _
                                      ws.Range("AK6:AN6").Width - 4, ws.Range("AK6").Height - 4)
    sh.Name = "sldVelocidad"
    With sh.ControlFormat
        .Min = 0: .Max = 2000: .SmallChange = 50: .LargeChange = 250
        .LinkedCell = "'" & ws.Name & "'!$AI$6"
        .value = 300
    End With
    ws.Range("AC6").Validation.Delete
    ws.Range("AC6").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="FIFO,LRU,RELOJ"
    ThisWorkbook.names.Add Name:="lstProgramas", _
        RefersTo:="=OFFSET('" & SH_PROG & "'!$B$2,0,0,MAX(1,COUNTA('" & SH_PROG & "'!$B:$B)-1),1)"
    ws.Range("AC5").Validation.Delete
    ws.Range("AC5").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=lstProgramas"

    ' ---------------- Estado ----------------
    Lbl ws, "B8:D8", "ESTADO", xlCenter
    Fld ws, "E8:H8", "stStatus", "LISTO", 11
    Lbl ws, "I8:J8", "Ciclo", xlCenter
    Fld ws, "K8:L8", "stCycle", 0
    Lbl ws, "M8:N8", "Instr.", xlCenter
    Fld ws, "O8:P8", "stInstr", 0
    Fld ws, "Q8:AN8", "stAlert", "Sin alertas.", 9
    ws.Range("Q8").HorizontalAlignment = xlLeft: ws.Range("Q8").WrapText = True
    ws.rows(8).RowHeight = 30

    ' ---------------- Fases del ciclo canónico ----------------
    Box ws, "B10:J11", "FETCH", C_OFF(), , True, 14, xlCenter, True: NameIt ws, "B10", "phFETCH"
    Box ws, "K10:S11", "DECODE", C_OFF(), , True, 14, xlCenter, True: NameIt ws, "K10", "phDECODE"
    Box ws, "T10:AB11", "EXECUTE", C_OFF(), , True, 14, xlCenter, True: NameIt ws, "T10", "phEXECUTE"
    Box ws, "AC10:AN11", "STORE / WRITE-BACK", C_OFF(), , True, 14, xlCenter, True: NameIt ws, "AC10", "phSTORE"
    Box ws, "B12:AN12", "", C_WHITE(), C_NAVY(), True, 11, xlLeft, True: NameIt ws, "B12", "stMicro"
    Box ws, "B13:AN13", "", C_SKY(), C_NAVY(), False, 10, xlLeft, True: NameIt ws, "B13", "stDisasm"
    ws.Range("B12").IndentLevel = 1: ws.Range("B13").IndentLevel = 1
    ws.rows(12).RowHeight = 20

    ' ---------------- Registros ----------------
    Hdr ws, "B15:M15", "CPU · REGISTROS"
    Lbl ws, "B16:C16", "Reg", xlCenter: Lbl ws, "D16:E16", "Hex", xlCenter
    Lbl ws, "F16:J16", "Binario", xlCenter: Lbl ws, "K16:M16", "Dec", xlCenter
    regs = Array("AX", "BX", "CX", "DX", "PC", "IR", "OP1", "OP2", "MAR", "MDR")
    roles = Array("AX", "BX", "CX", "DX", "PC", "IR", "IR.op1", "IR.op2", "MAR", "MDR")
    For i = 0 To UBound(regs)
        r = 17 + i
        Box ws, "B" & r & ":C" & r, roles(i), C_NAVY(), C_WHITE(), True, 10, xlCenter, True
        NameIt ws, "B" & r, "lbl" & regs(i)
        Fld ws, "D" & r & ":E" & r, "reg" & regs(i), IIf(regs(i) = "PC" Or regs(i) = "MAR", "000", "00"), 11
        ws.Range("D" & r).Font.Name = "Consolas"
        Box ws, "F" & r & ":J" & r, , C_WHITE(), C_NAVY(), False, 10, xlCenter, True
        Box ws, "K" & r & ":M" & r, , C_WHITE(), C_NAVY(), False, 10, xlCenter, True
        ws.Range("F" & r).Font.Name = "Consolas"
        If regs(i) = "PC" Or regs(i) = "MAR" Then
            ws.Range("F" & r).Formula = "=IFERROR(HEX2BIN(D" & r & ",9),""?"")"
        Else
            ws.Range("F" & r).Formula = "=IFERROR(HEX2BIN(D" & r & ",8),""?"")"
        End If
        ws.Range("K" & r).Formula = "=IFERROR(HEX2DEC(D" & r & "),""?"")"
    Next i
    Lbl ws, "B28:C29", "FLAGS", xlCenter
    Box ws, "D28:E28", "ZF", C_SKY(), C_NAVY(), True, 9, xlCenter, True
    Box ws, "G28:H28", "CF", C_SKY(), C_NAVY(), True, 9, xlCenter, True
    Box ws, "J28:K28", "SF", C_SKY(), C_NAVY(), True, 9, xlCenter, True
    Box ws, "D29:E29", 0, C_OFF(), , True, 12, xlCenter, True: NameIt ws, "D29", "flgZF"
    Box ws, "G29:H29", 0, C_OFF(), , True, 12, xlCenter, True: NameIt ws, "G29", "flgCF"
    Box ws, "J29:K29", 0, C_OFF(), , True, 12, xlCenter, True: NameIt ws, "J29", "flgSF"

    Hdr ws, "B31:M31", "ALU (8 bits)"
    Lbl ws, "B32:D32", "Entrada A": Fld ws, "E32:F32", "aluA", "00"
    Lbl ws, "G32:I32", "Entrada B": Fld ws, "J32:K32", "aluB", "00"
    Lbl ws, "B33:D33", "Operación": Fld ws, "E33:F33", "aluOp", "-"
    Lbl ws, "G33:I33", "Resultado": Fld ws, "J33:K33", "aluR", "00"
    Box ws, "B34:M35", "ZF = 1 si R = 0 · CF = acarreo (ADD) o préstamo (SUB/CMP) · SF = bit 7 de R (negativo en C2)", _
        C_WHITE(), RGB(90, 90, 90), False, 8, xlLeft
    ws.Range("B34").WrapText = True

    ' ---------------- Buses ----------------
    Hdr ws, "O15:AA15", "BUSES DEL SISTEMA (interno CPU / externo sistema)"
    Lbl ws, "O16:S16", "INTERNO CPU (9 líneas)"
    Fld ws, "T16:U16", "busIntHex", "ZZ"
    Box ws, "V16:AA16", "", C_WHITE(), C_NAVY(), False, 8, xlLeft, True: NameIt ws, "V16", "busIntSrc"
    Box ws, "O17:Q17", "b8 ... b0", , RGB(110, 110, 110), False, 8, xlRight
    For c = 0 To 8: Box ws, ws.Cells(17, 18 + c).Address, "Z", C_HIGHZ(), , True, 9, xlCenter, True: Next c
    NameIt ws, "R17:Z17", "busIntBits"
    Lbl ws, "O19:S19", "DIRECCIONES virtual (9 b)"
    Fld ws, "T19:U19", "busAddrHex", "ZZZ"
    Box ws, "V19:AA19", "", C_WHITE(), C_NAVY(), False, 8, xlLeft, True: NameIt ws, "V19", "busAddrSrc"
    For c = 0 To 8: Box ws, ws.Cells(20, 18 + c).Address, "Z", C_HIGHZ(), , True, 9, xlCenter, True: Next c
    NameIt ws, "R20:Z20", "busAddrBits"
    Box ws, "O20:Q20", "A8 ... A0", , RGB(110, 110, 110), False, 8, xlRight
    Lbl ws, "O21:S21", "DIRECCIÓN física (8 b)"
    Fld ws, "T21:U21", "busPhysHex", "ZZ"
    Box ws, "V21:AA21", "MMU" & ARR & "Caché / RAM", C_WHITE(), C_NAVY(), False, 8, xlLeft, True
    For c = 0 To 7: Box ws, ws.Cells(22, 19 + c).Address, "Z", C_HIGHZ(), , True, 9, xlCenter, True: Next c
    NameIt ws, "S22:Z22", "busPhysBits"
    Box ws, "O22:R22", "PA7 ... PA0", , RGB(110, 110, 110), False, 8, xlRight
    Lbl ws, "O24:S24", "DATOS externo (8 b, bidir.)"
    Fld ws, "T24:U24", "busDataHex", "ZZ"
    Box ws, "V24:AA24", "", C_WHITE(), C_NAVY(), False, 8, xlLeft, True: NameIt ws, "V24", "busDataSrc"
    For c = 0 To 7: Box ws, ws.Cells(25, 19 + c).Address, "Z", C_HIGHZ(), , True, 9, xlCenter, True: Next c
    NameIt ws, "S25:Z25", "busDataBits"
    Box ws, "O25:R25", "D7 ... D0", , RGB(110, 110, 110), False, 8, xlRight
    Lbl ws, "O27:S28", "CONTROL"
    regs = Array("RD", "WR", "CLK", "RST", "IO")
    For c = 0 To 4
        Box ws, ws.Cells(27, 20 + c).Address, regs(c), C_SKY(), C_NAVY(), True, 8, xlCenter, True
        Box ws, ws.Cells(28, 20 + c).Address, 0, C_OFF(), , True, 9, xlCenter, True
    Next c
    NameIt ws, "T28:X28", "ctlBits"
    Box ws, "Y27:AA28", "Read · Write · Clock · Reset · E/S", , RGB(110, 110, 110), False, 7, xlLeft
    ws.Range("Y27").WrapText = True

    ' ---------------- Buffers tri-estado ----------------
    Hdr ws, "AC15:AN15", "BUFFERS TRI-ESTADO (1 / 0 / High-Z)"
    Lbl ws, "AC16:AE16", "Emisor", xlCenter: Lbl ws, "AF16:AG16", "Bus", xlCenter: Lbl ws, "AH16", "En", xlCenter
    Lbl ws, "AI16:AK16", "Salida", xlCenter: Lbl ws, "AL16:AN16", "Estado", xlCenter
    regs = Array("PC", "IR", "MDR", "ALU", "AX", "BX", "CX", "DX", "UC-E/S", "MAR", "RAM/Caché", "MDR ext", "Teclado")
    roles = Array("Interno", "Interno", "Interno", "Interno", "Interno", "Interno", "Interno", "Interno", "Interno", _
                  "Direcc.", "Datos", "Datos", "Datos")
    For i = 0 To 12
        r = 17 + i
        Box ws, "AC" & r & ":AE" & r, regs(i), C_WHITE(), C_NAVY(), True, 9, xlLeft, True
        Box ws, "AF" & r & ":AG" & r, roles(i), C_WHITE(), RGB(90, 90, 90), False, 8, xlCenter, True
        Box ws, "AH" & r, 0, C_OFF(), , True, 9, xlCenter, True
        Box ws, "AI" & r & ":AK" & r, "Z", C_OFF(), C_NAVY(), True, 9, xlCenter, True
        Box ws, "AL" & r & ":AN" & r, "High-Z", C_HIGHZ(), , True, 9, xlCenter, True
    Next i
    NameIt ws, "AH17", "tsFirst"
    Box ws, "AC30:AN30", "", C_BLUE(), C_WHITE(), True, 9, xlLeft, True: NameIt ws, "AC30", "tsRule"
    ws.Range("AC30").WrapText = True
    ws.rows(30).RowHeight = 26

    ' ---------------- Micro-palabra de control ----------------
    Hdr ws, "O31:AN31", "MICRO-PALABRA DE CONTROL (24 bits) — ""La Llave Maestra""  ·  bit 23 (MSB) ... bit 0 (LSB)"
    For i = 0 To NUM_SIGNALS - 1
        With ws.Cells(32, 15 + i)
            .value = SignalName(i)
            .Orientation = 90
            .Font.Size = 8
            .Font.bold = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlBottom
            .Interior.Color = C_OFF()
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(170, 180, 195)
        End With
        Box ws, ws.Cells(33, 15 + i).Address, 0, C_OFF(), , True, 10, xlCenter, True
    Next i
    ws.rows(32).RowHeight = 48
    ws.rows(33).RowHeight = 18
    NameIt ws, ws.Range(ws.Cells(32, 15), ws.Cells(32, 15 + NUM_SIGNALS - 1)).Address, "cwNames"
    NameIt ws, ws.Range(ws.Cells(33, 15), ws.Cells(33, 15 + NUM_SIGNALS - 1)).Address, "cwBits"
    Box ws, "AM32:AN33", "CW", C_NAVY(), C_WHITE(), True, 12
    Lbl ws, "O34:Q34", "Binario"
    Fld ws, "R34:AB34", "cwBin", "00000000 00000000 00000000"
    ws.Range("R34").Font.Name = "Consolas"
    Lbl ws, "AC34:AE34", "Hex"
    Fld ws, "AF34:AH34", "cwHex", "000000h"
    ws.Range("AF34").Font.Name = "Consolas"
    Box ws, "AI34:AN34", "CW = suma b(i)·2^(23-i)", C_WHITE(), RGB(90, 90, 90), False, 8
    Box ws, "O35:AN35", "", C_WHITE(), C_NAVY(), True, 9, xlLeft, True: NameIt ws, "O35", "cwActive"

    ' ---------------- Cachés ----------------
    Hdr ws, "B38:U38", "JERARQUÍA DE CACHÉ  ·  L1I 8 B  ·  L1D 8 B  ·  L2 32 B unificada (4 x 8 B, LRU)"
    Lbl ws, "B39:D39", "Nivel", xlCenter: Lbl ws, "E39", "V", xlCenter: Lbl ws, "F39:G39", "Tag", xlCenter
    Lbl ws, "H39:I39", "Rango PA", xlCenter
    For c = 0 To 7: Lbl ws, ws.Cells(39, 10 + c).Address, "+" & c, xlCenter: Next c
    Lbl ws, "R39", "Edad", xlCenter: Lbl ws, "S39:U39", "Hit / Miss", xlCenter
    regs = Array("L1I (instr.)", "L1D (datos)", "L2 · línea 0", "L2 · línea 1", "L2 · línea 2", "L2 · línea 3")
    For i = 0 To 5
        r = 40 + i
        Box ws, "B" & r & ":D" & r, regs(i), IIf(i < 2, C_NAVY(), C_BLUE()), C_WHITE(), True, 9, xlLeft, True
        Box ws, "E" & r, 0, C_OFF(), , True, 9, xlCenter, True
        Box ws, "F" & r & ":G" & r, "-", C_WHITE(), C_NAVY(), True, 9, xlCenter, True
        Box ws, "H" & r & ":I" & r, "-", C_WHITE(), C_NAVY(), False, 8, xlCenter, True
        For c = 0 To 7
            Box ws, ws.Cells(r, 10 + c).Address, "--", C_WHITE(), C_NAVY(), False, 9, xlCenter, True
            ws.Cells(r, 10 + c).Font.Name = "Consolas"
        Next c
        Box ws, "R" & r, "-", C_WHITE(), RGB(90, 90, 90), False, 8, xlCenter, True
        ws.Range("F" & r & ":Q" & r).NumberFormat = "@"
    Next i
    NameIt ws, "E40", "cacheL1I": NameIt ws, "E41", "cacheL1D": NameIt ws, "E42", "cacheL2"
    Box ws, "S40:U40", "-", C_OFF(), , True, 11, xlCenter, True: NameIt ws, "S40", "indL1I"
    Box ws, "S41:U41", "-", C_OFF(), , True, 11, xlCenter, True: NameIt ws, "S41", "indL1D"
    Box ws, "S42:U45", "-", C_OFF(), , True, 14, xlCenter, True: NameIt ws, "S42", "indL2"
    Box ws, "B46:U46", "Direcciones FÍSICAS · tag = PA \ 8 · offset = PA mod 8 · write-through + write-allocate · E/S (pág. 15) no cacheable", _
        C_WHITE(), RGB(90, 90, 90), False, 8, xlLeft
    Lbl ws, "B47:D47", "Nivel", xlCenter: Lbl ws, "E47:F47", "Hits", xlCenter: Lbl ws, "G47:H47", "Misses", xlCenter
    Lbl ws, "I47:K47", "Hit Rate", xlCenter: Lbl ws, "L47:M47", "Accesos", xlCenter
    regs = Array("L1I", "L1D", "L2")
    For i = 0 To 2
        r = 48 + i
        Box ws, "B" & r & ":D" & r, regs(i), C_NAVY(), C_WHITE(), True, 9, xlCenter, True
        Box ws, "E" & r & ":F" & r, 0, C_WHITE(), C_ON(), True, 10, xlCenter, True
        Box ws, "G" & r & ":H" & r, 0, C_WHITE(), C_MISS(), True, 10, xlCenter, True
        Box ws, "I" & r & ":K" & r, , C_WHITE(), C_NAVY(), True, 10, xlCenter, True
        ws.Range("I" & r).Formula = "=IFERROR(E" & r & "/(E" & r & "+G" & r & "),0)"
        ws.Range("I" & r).NumberFormat = "0.0%"
        Box ws, "L" & r & ":M" & r, , C_WHITE(), C_NAVY(), False, 10, xlCenter, True
        ws.Range("L" & r).Formula = "=E" & r & "+G" & r
        NameIt ws, "E" & r, "s" & regs(i) & "H"
        NameIt ws, "G" & r, "s" & regs(i) & "M"
    Next i
    ws.Range("I48:I50").FormatConditions.AddDatabar
    Box ws, "N47:U50", "Hit Rate = Hits / (Hits + Misses). Primer acceso a una línea: MISS obligatorio (compulsory); " & _
        "accesos sucesivos a la misma línea: HIT (localidad espacial); repetición en bucles: HIT (localidad temporal).", _
        C_SKY(), C_NAVY(), False, 8, xlLeft, True
    ws.Range("N47").WrapText = True

    ' Leyenda compacta
    Hdr ws, "W38:AA38", "LEYENDA"
    Box ws, "W39", "", C_ON(): Box ws, "X39:AA39", "Activo / HIT", , C_NAVY(), , 8, xlLeft
    Box ws, "W40", "", C_GOLD(): Box ws, "X40:AA40", "Registro carga", , C_NAVY(), , 8, xlLeft
    Box ws, "W41", "", C_HIGHZ(): Box ws, "X41:AA41", "High-Z / reposo", , C_NAVY(), , 8, xlLeft
    Box ws, "W42", "", C_MISS(): Box ws, "X42:AA42", "MISS / P. Fault", , C_NAVY(), , 8, xlLeft
    Box ws, "W43", "", C_WARN(): Box ws, "X43:AA43", "E/S N/C / escritura", , C_NAVY(), , 8, xlLeft
    Box ws, "W44", "", C_ACTIVE(): Box ws, "X44:AA44", "Celda accedida", , C_NAVY(), , 8, xlLeft

    ' ---------------- MMU ----------------
    Hdr ws, "AC38:AN38", "MMU · TRADUCCIÓN VA" & ARR & "PA"
    regs = Array("Dir. virtual VA", "VPN = VA \ 32", "Offset = VA mod 32", "Bit Presente P", "PFN (marco)", _
                 "Dir. física PA", "Política", "Page Faults", "Desalojos", "Swap-out (disco)")
    roles = Array("mmuVA", "mmuVPN", "mmuOFF", "mmuP", "mmuPFN", "mmuPA", "mmuPolicy", "mmuPF", "mmuEV", "mmuWB")
    For i = 0 To 9
        r = 39 + i
        Lbl ws, "AC" & r & ":AG" & r, regs(i)
        Fld ws, "AH" & r & ":AN" & r, roles(i), "-"
    Next i
    Box ws, "AC49:AN50", "Traducción normal (sin fallo)", C_ON(), C_WHITE(), True, 12, xlCenter, True
    NameIt ws, "AC49", "mmuAlert"

    ' ---------------- Teclado ----------------
    Hdr ws, "B52:Q52", "TECLADO · cola circular de 8 B (1E0h-1E7h) · buffer tri-estado En_KBD"
    Lbl ws, "B53:D53", "Entrada"
    ws.Range("E53:L53").NumberFormat = "@"
    Box ws, "E53:L53", "", RGB(255, 255, 204), C_NAVY(), True, 11, xlLeft, True
    NameIt ws, "E53", "kbdInput"
    Btn ws, "M53:Q53", "TECLEAR", "BtnTeclear", C_BLUE(), 9
    Lbl ws, "B54:D54", "Slot"
    Lbl ws, "B55:D55", "Carácter"
    Lbl ws, "B56:D56", "Hex"
    Lbl ws, "B57:D57", "H / T"
    For c = 0 To 7
        Box ws, ws.Cells(54, 5 + c).Address, c, C_SKY(), C_NAVY(), True, 8, xlCenter, True
        Box ws, ws.Cells(55, 5 + c).Address, "·", C_WHITE(), C_NAVY(), True, 12, xlCenter, True
        Box ws, ws.Cells(56, 5 + c).Address, "00", C_WHITE(), RGB(90, 90, 90), False, 8, xlCenter, True
        Box ws, ws.Cells(57, 5 + c).Address, "", C_WHITE(), C_MISS(), True, 8, xlCenter, True
        ws.Cells(55, 5 + c).NumberFormat = "@"
        ws.Cells(56, 5 + c).NumberFormat = "@"
    Next c
    NameIt ws, "E55:L55", "kbdSlots"
    NameIt ws, "E56:L56", "kbdHex"
    NameIt ws, "E57:L57", "kbdMarks"
    Box ws, "M54:Q57", "H = cabeza (próximo a leer por IN)" & vbLf & "T = cola (próximo a escribir)", C_WHITE(), RGB(90, 90, 90), False, 8, xlLeft
    ws.Range("M54").WrapText = True
    Box ws, "B58:Q58", "", C_WHITE(), C_NAVY(), True, 9, xlLeft, True: NameIt ws, "B58", "kbdInfo"

    ' ---------------- LCD 8x1 ----------------
    Hdr ws, "S52:AN52", "PANTALLA LCD 8x1 · VRAM 1F0h-1F7h · registro receptor Ld_LCD"
    ws.Range("S53:AJ56").Interior.Color = RGB(20, 40, 15)
    ws.Range("S53:AJ56").Borders.LineStyle = xlContinuous
    ws.Range("S53:AJ56").Borders.Weight = xlThick
    For c = 0 To 7
        With ws.Range(ws.Cells(53, 20 + c * 2), ws.Cells(56, 21 + c * 2))
            .Merge
            .Interior.Color = C_LCD_BG()
            .Font.Color = C_LCD_FG()
            .Font.Name = "Consolas"
            .Font.Size = 26
            .Font.bold = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .NumberFormat = "@"
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(20, 40, 15)
        End With
        NameIt ws, ws.Cells(53, 20 + c * 2).Address, "lcdCh" & c
    Next c
    Box ws, "AK53:AN56", "Pos. 0..7" & vbLf & "OUT 0Ch" & vbLf & "= limpiar", C_WHITE(), RGB(90, 90, 90), False, 8, xlLeft
    ws.Range("AK53").WrapText = True
    Box ws, "S57:AN58", "", C_WHITE(), C_NAVY(), True, 9, xlLeft, True: NameIt ws, "S57", "lcdInfo"

    ' ---------------- Mini log ----------------
    Hdr ws, "B60:AA60", "LOG DE MICRO-OPERACIONES (últimos 10 ciclos · completo en la hoja Log)"
    Lbl ws, "B61:C61", "#", xlCenter: Lbl ws, "D61:E61", "Ciclo", xlCenter: Lbl ws, "F61:H61", "Fase", xlCenter
    Lbl ws, "I61:AA61", "Micro-operación (RTL)"
    For i = 1 To 10
        r = 61 + i
        Box ws, "B" & r & ":C" & r, , C_WHITE(), C_NAVY(), False, 8, xlCenter, True
        Box ws, "D" & r & ":E" & r, , C_WHITE(), C_NAVY(), False, 8, xlCenter, True
        Box ws, "F" & r & ":H" & r, , C_WHITE(), C_NAVY(), True, 8, xlCenter, True
        Box ws, "I" & r & ":AA" & r, , C_WHITE(), C_NAVY(), False, 8, xlLeft, True
        ws.Range("B" & r).Formula = LogRef("A", i)
        ws.Range("D" & r).Formula = LogRef("B", i)
        ws.Range("F" & r).Formula = LogRef("C", i)
        ws.Range("I" & r).Formula = LogRef("D", i)
    Next i
    Hdr ws, "AC60:AN60", "HIT RATE POR NIVEL"

    ' navegación
    Btn ws, "AC1:AF2", "Memoria", "GoMemoria", C_BLUE(), 8
    Btn ws, "AG1:AJ2", "Editor", "GoEditor", RGB(112, 48, 160), 8
    Btn ws, "AK1:AN2", "Gráficos", "GoStats", C_ON(), 8
End Sub

Private Function LogRef(ByVal col As String, ByVal k As Long) As String
    LogRef = "=IF(COUNTA(Log!$A:$A)-10+" & k & "<2,"""",INDEX(Log!$" & col & ":$" & col & ",COUNTA(Log!$A:$A)-10+" & k & "))"
End Function

'===============================================================================
' MEMORIA FÍSICA + TABLA DE PÁGINAS
'===============================================================================
Private Sub BuildMemoria()
    Dim ws As Worksheet, i As Long, j As Long, r As Long, hdrs As Variant
    Set ws = NewSheet(SH_MEM, RGB(0, 150, 100))
    SetGrid ws, 40, 4
    ActiveWindow.Zoom = 90
    ws.Columns("S").ColumnWidth = 22
    ws.Columns("T").ColumnWidth = 1.5
    ws.Columns("U:V").ColumnWidth = 9
    ws.Columns("W:AD").ColumnWidth = 6.5
    ws.Columns("AE").ColumnWidth = 1.5
    ws.Columns("AF:AH").ColumnWidth = 9
    ws.Columns("AI").ColumnWidth = 20
    Banner ws, "AI", "Memoria principal física: 256 B = 8 marcos x 32 B (00h-FFh) · Tabla de páginas de 16 entradas · Mapa de marcos"
    Btn ws, "AF1:AI2", "Volver a CPU", "GoCPU", C_BLUE(), 9

    Hdr ws, "B4:S4", "RAM FÍSICA 256 B (hex) · 2 filas = 1 marco de 32 B"
    Lbl ws, "B5", "Dir", xlCenter
    For j = 0 To 15: Lbl ws, ws.Cells(5, 3 + j).Address, "x" & Hex$(j), xlCenter: Next j
    Lbl ws, "S5", "Marco" & AR & "Página", xlCenter
    For i = 0 To 15
        r = 6 + i
        Box ws, "B" & r, Hex2(i * 16) & "h", C_NAVY(), C_WHITE(), True, 8, xlCenter, True
        With ws.Range(ws.Cells(r, 3), ws.Cells(r, 18))
            .NumberFormat = "@"
            .value = "00"
            .Font.Name = "Consolas"
            .HorizontalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(200, 200, 200)
        End With
        If i Mod 2 = 0 Then
            Box ws, "S" & r & ":S" & (r + 1), "Marco " & (i \ 2), C_SKY(), C_NAVY(), True, 8, xlLeft, True
            ws.Range(ws.Cells(r, 2), ws.Cells(r + 1, 19)).BorderAround xlContinuous, xlMedium, , C_NAVY()
        End If
    Next i
    NameIt ws, "C6:R21", "memRAM"
    NameIt ws, "S6:S21", "frmLabels"
    Box ws, "B23:S23", "", C_NAVY(), C_WHITE(), True, 10, xlLeft, True: NameIt ws, "B23", "memPF"

    ' Inspector de memoria (hex / binario / decimal / ASCII / mnemónico)
    Hdr ws, "B25:S25", "INSPECTOR DE MEMORIA FÍSICA (Hex · Binario · Decimal · ASCII · Mnemónico)"
    Lbl ws, "B26:E26", "Dirección física (hex)"
    ws.Range("F26:G26").NumberFormat = "@"
    Box ws, "F26:G26", "00", RGB(255, 255, 204), C_NAVY(), True, 11, xlCenter, True
    NameIt ws, "F26", "inspAddr"
    hdrs = Array("Hex", "Binario", "Decimal", "ASCII", "Mnemónico (si es opcode)")
    Lbl ws, "B27:C27", hdrs(0), xlCenter: Lbl ws, "D27:G27", hdrs(1), xlCenter: Lbl ws, "H27:I27", hdrs(2), xlCenter
    Lbl ws, "J27:K27", hdrs(3), xlCenter: Lbl ws, "L27:S27", hdrs(4), xlCenter
    Box ws, "B28:C28", , C_WHITE(), C_NAVY(), True, 11, xlCenter, True
    Box ws, "D28:G28", , C_WHITE(), C_NAVY(), True, 11, xlCenter, True
    Box ws, "H28:I28", , C_WHITE(), C_NAVY(), True, 11, xlCenter, True
    Box ws, "J28:K28", , C_WHITE(), C_NAVY(), True, 11, xlCenter, True
    Box ws, "L28:S28", , C_WHITE(), C_NAVY(), True, 11, xlLeft, True
    ws.Range("B28").Formula = "=IFERROR(INDEX(memRAM,INT(HEX2DEC(inspAddr)/16)+1,MOD(HEX2DEC(inspAddr),16)+1),""?"")"
    ws.Range("D28").Formula = "=IFERROR(HEX2BIN(B28,8),""?"")"
    ws.Range("H28").Formula = "=IFERROR(HEX2DEC(B28),""?"")"
    ws.Range("J28").Formula = "=IFERROR(IF(AND(H28>=32,H28<=126),CHAR(H28),""·""),""?"")"
    ws.Range("L28").Formula = "=IFERROR(SIM_MNEMONICO(B28," & _
        "INDEX(memRAM,INT(MOD(HEX2DEC(inspAddr)+1,256)/16)+1,MOD(HEX2DEC(inspAddr)+1,16)+1)," & _
        "INDEX(memRAM,INT(MOD(HEX2DEC(inspAddr)+2,256)/16)+1,MOD(HEX2DEC(inspAddr)+2,16)+1)),""?"")"
    ws.Range("D28").Font.Name = "Consolas"

    ' Mapa físico
    Hdr ws, "B30:S30", "MAPA DE MEMORIA FÍSICA"
    hdrs = Array("Marcos 0-6 (00h-DFh): páginas virtuales cargadas bajo demanda (código o datos). Reemplazables.", _
                 "Marco 7 (E0h-FFh): página 15 ANCLADA (Lock=1) — E/S mapeada, no cacheable:", _
                 "   E0h-E7h cola circular del teclado · E8h HEAD · E9h TAIL · EAh COUNT", _
                 "   F0h-F7h buffer de video del LCD 8x1 (ASCII) · F8h CURSOR", _
                 "Traducción: PA = PFN x 32 + (VA mod 32).  Celda amarilla = último acceso de lectura; naranja = escritura.")
    For i = 0 To UBound(hdrs)
        Box ws, "B" & (31 + i) & ":S" & (31 + i), hdrs(i), C_WHITE(), C_NAVY(), False, 9, xlLeft
    Next i

    ' Tabla de páginas
    Hdr ws, "U4:AD4", "TABLA DE PÁGINAS (16 entradas)"
    hdrs = Array("VPN", "Rango VA", "P", "PFN", "D", "R", "Lock", "T.carga", "T.uso", "Fallos")
    For j = 0 To 9: Lbl ws, ws.Cells(5, 21 + j).Address, hdrs(j), xlCenter: Next j
    For i = 0 To 15
        r = 6 + i
        Box ws, "U" & r, i & " (" & SegmentName(i) & ")", SegmentColor(i), C_NAVY(), True, 8, xlCenter, True
        Box ws, "V" & r, Hex3(i * 32) & "-" & Hex3(i * 32 + 31), C_WHITE(), RGB(90, 90, 90), False, 8, xlCenter, True
        With ws.Range(ws.Cells(r, 23), ws.Cells(r, 30))
            .HorizontalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(200, 200, 200)
            .Font.bold = True
        End With
    Next i
    NameIt ws, "W6:AD21", "ptTable"
    Box ws, "U22:AD24", "P = presente en RAM · PFN = marco físico · D = Dirty (modificada: requiere swap-out al desalojar) · " & _
        "R = referenciada (usada por Reloj) · Lock = anclada · T.carga = FIFO · T.uso = LRU. " & _
        "Fila amarilla = página accedida; roja = PAGE FAULT.", C_SKY(), C_NAVY(), False, 8, xlLeft, True
    ws.Range("U22").WrapText = True

    ' Mapa de marcos
    Hdr ws, "AF4:AI4", "MAPA DE MARCOS FÍSICOS"
    hdrs = Array("Marco", "Rango PA", "Página", "Estado")
    For j = 0 To 3: Lbl ws, ws.Cells(5, 32 + j).Address, hdrs(j), xlCenter: Next j
    For i = 0 To 7
        r = 6 + i
        Box ws, "AF" & r, i, C_NAVY(), C_WHITE(), True, 9, xlCenter, True
        Box ws, "AG" & r, Hex2(i * 32) & "h-" & Hex2(i * 32 + 31) & "h", C_WHITE(), C_NAVY(), False, 8, xlCenter, True
        Box ws, "AH" & r, "-", C_WHITE(), C_NAVY(), True, 9, xlCenter, True
        Box ws, "AI" & r, "Libre", C_WHITE(), C_NAVY(), False, 8, xlLeft, True
    Next i
    NameIt ws, "AF6:AI13", "frameMap"
End Sub

'===============================================================================
' MEMORIA VIRTUAL / DISCO (SWAP)
'===============================================================================
Private Sub BuildDisco()
    Dim ws As Worksheet, i As Long, j As Long, r As Long
    Set ws = NewSheet(SH_DISK, RGB(191, 143, 0))
    SetGrid ws, 22, 4
    ActiveWindow.Zoom = 90
    ws.Columns("B").ColumnWidth = 9
    ws.Columns("C").ColumnWidth = 6
    ws.Columns("T").ColumnWidth = 40
    Banner ws, "T", "Memoria virtual: 512 B = 16 páginas x 32 B (000h-1FFh) · almacenamiento secundario (swap) del que se cargan las páginas"
    Btn ws, "Q1:S2", "CPU", "GoCPU", C_BLUE(), 9
    Hdr ws, "B4:T4", "ESPACIO VIRTUAL / DISCO (hex) · Verde: en RAM limpia · Amarillo: en RAM sucia (disco desactualizado) · Gris: solo en disco"
    Lbl ws, "B5", "Página", xlCenter: Lbl ws, "C5", "VA", xlCenter
    For j = 0 To 15: Lbl ws, ws.Cells(5, 4 + j).Address, "x" & Hex$(j), xlCenter: Next j
    Lbl ws, "T5", "Estado de la página", xlCenter
    For i = 0 To 31
        r = 6 + i
        Box ws, "C" & r, Hex3(i * 16) & "h", C_NAVY(), C_WHITE(), True, 8, xlCenter, True
        With ws.Range(ws.Cells(r, 4), ws.Cells(r, 19))
            .NumberFormat = "@"
            .value = "00"
            .Font.Name = "Consolas"
            .HorizontalAlignment = xlCenter
            .Interior.Color = SegmentColor(i \ 2)
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(200, 200, 200)
        End With
        If i Mod 2 = 0 Then
            Box ws, "B" & r & ":B" & (r + 1), "Pág " & (i \ 2) & vbLf & SegmentName(i \ 2), SegmentColor(i \ 2), C_NAVY(), True, 8, xlCenter, True
            ws.Range("B" & r).WrapText = True
            Box ws, "T" & r & ":T" & (r + 1), "", C_FREE(), C_NAVY(), True, 8, xlLeft, True
            ws.Range(ws.Cells(r, 2), ws.Cells(r + 1, 20)).BorderAround xlContinuous, xlMedium, , C_NAVY()
        End If
    Next i
    NameIt ws, "D6:S37", "memDisk"
    NameIt ws, "T6:T37", "diskStatus"
    Box ws, "B39:T41", "Mapa virtual: páginas 0-3 (000h-07Fh) segmento de CÓDIGO · páginas 4-14 (080h-1DFh) segmento de DATOS · " & _
        "página 15 (1E0h-1FFh) E/S mapeada. Al ensamblar, el programa se escribe aquí (disco). La CPU trae las páginas a RAM " & _
        "bajo demanda (demand paging); las páginas sucias se escriben de vuelta al ser desalojadas (swap-out).", _
        C_SKY(), C_NAVY(), False, 9, xlLeft, True
    ws.Range("B39").WrapText = True
End Sub

'===============================================================================
' EDITOR CRUD
'===============================================================================
Private Sub BuildEditor()
    Dim ws As Worksheet, i As Long, help As Variant
    Set ws = NewSheet(SH_EDITOR, RGB(112, 48, 160))
    SetGrid ws, 20, 10
    ActiveWindow.Zoom = 90
    ws.Columns("B").ColumnWidth = 5
    ws.Columns("C").ColumnWidth = 58
    ws.Columns("D").ColumnWidth = 1.5
    ws.Columns("E").ColumnWidth = 7
    ws.Columns("F").ColumnWidth = 12
    ws.Columns("G").ColumnWidth = 44
    ws.Columns("H").ColumnWidth = 1.5
    ws.Columns("I").ColumnWidth = 48
    Banner ws, "I", "Directorio de programas emulado · Editor CRUD · Ensamblador de dos pasadas · Cargador a memoria virtual"

    Lbl ws, "B5:B5", "Catálogo"
    ws.Range("C5").NumberFormat = "@"
    Box ws, "C5", "", RGB(255, 255, 204), C_NAVY(), True, 11, xlLeft, True
    NameIt ws, "C5", "selEditor"
    ws.Range("C5").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=lstProgramas"
    Btn ws, "E5:F5", "ABRIR", "BtnAbrir", C_BLUE(), 9
    Lbl ws, "B6", "Nombre"
    ws.Range("C6").NumberFormat = "@"
    Box ws, "C6", "", C_WHITE(), C_NAVY(), True, 11, xlLeft, True
    NameIt ws, "C6", "edName"
    Lbl ws, "B7", "Descr."
    Box ws, "C7:G7", "", C_WHITE(), C_NAVY(), False, 9, xlLeft, True
    NameIt ws, "C7", "edDesc"
    ws.rows(5).RowHeight = 20: ws.rows(6).RowHeight = 20
    ws.rows(8).RowHeight = 24: ws.rows(9).RowHeight = 24

    ' Botones CRUD
    Btn ws, "B8:C8", "NUEVO (Crear)", "BtnNuevo", C_BLUE(), 9
    Btn ws, "E8:F8", "GUARDAR", "BtnGuardar", C_ON(), 9
    Btn ws, "G8", "GUARDAR COMO...", "BtnGuardarComo", C_ON(), 9
    Btn ws, "I8", "BORRAR (con confirmación)", "BtnBorrar", C_MISS(), 9
    Btn ws, "B9:C9", "VALIDAR SINTAXIS", "BtnValidar", RGB(112, 48, 160), 9
    Btn ws, "E9:F9", "ENSAMBLAR + CARGAR", "BtnEnsamblarCargar", C_NAVY(), 8
    Btn ws, "G9", "ENSAMBLAR + EJECUTAR (Run)", "BtnEnsamblarEjecutar", C_NAVY(), 9
    Btn ws, "I9", "EXPORTAR .asm  |  IMPORTAR .asm", "BtnExportar", C_GOLD(), 9
    ' botón importar separado (mitad derecha de I9)
    With ws.Shapes(ws.Shapes.Count)
        .Width = .Width / 2 - 2
        .TextFrame2.TextRange.Text = "EXPORTAR .asm"
    End With
    With Btn(ws, "I9", "IMPORTAR .asm", "BtnImportar", C_GOLD(), 9)
        .Width = .Width / 2 - 2
        .Left = ws.Range("I9").Left + ws.Range("I9").Width / 2 + 1
    End With

    Box ws, "B10:I10", "Listo.", C_ON(), C_WHITE(), True, 10, xlLeft, True
    NameIt ws, "B10", "edStatus"

    Lbl ws, "B11", "Lín.", xlCenter
    Lbl ws, "C11", "CÓDIGO ENSAMBLADOR (una instrucción por fila)"
    Lbl ws, "E11", "Dir", xlCenter: Lbl ws, "F11", "Bytes", xlCenter: Lbl ws, "G11", "Listado (fuente ensamblada)"
    For i = 1 To MAX_SRC_LINES
        ws.Cells(11 + i, 2).value = i
    Next i
    With ws.Range(ws.Cells(12, 2), ws.Cells(11 + MAX_SRC_LINES, 2))
        .Font.Color = RGB(150, 150, 150): .HorizontalAlignment = xlCenter: .Font.Size = 8
    End With
    With ws.Range(ws.Cells(12, 3), ws.Cells(11 + MAX_SRC_LINES, 3))
        .NumberFormat = "@"
        .Font.Name = "Consolas": .Font.Size = 10
        .Interior.Color = RGB(250, 250, 250)
        .Borders(xlInsideHorizontal).LineStyle = xlContinuous
        .Borders(xlInsideHorizontal).Color = RGB(235, 235, 235)
        .BorderAround xlContinuous, xlThin, , C_NAVY()
    End With
    NameIt ws, ws.Range(ws.Cells(12, 3), ws.Cells(11 + MAX_SRC_LINES, 3)).Address, "edCode"
    With ws.Range(ws.Cells(12, 5), ws.Cells(11 + MAX_SRC_LINES, 7))
        .NumberFormat = "@"
        .Font.Name = "Consolas": .Font.Size = 9
        .Font.Color = RGB(60, 60, 60)
    End With
    NameIt ws, ws.Range(ws.Cells(12, 5), ws.Cells(11 + MAX_SRC_LINES, 7)).Address, "edListing"

    Hdr ws, "I11", "REFERENCIA RÁPIDA DE LA ISA"
    help = Array("MOV r, imm      10+r  ii", "MOV rd, rs      14    ds", "MOV r, [dir]    18+r  hh ll", _
        "MOV [dir], r    1C+r  hh ll", "MOV r, [BX]     20+r", "MOV [BX], r     24+r", _
        "ADD r, imm|rs   30+r | 34", "SUB r, imm|rs   38+r | 3C", "CMP r, imm|rs   40+r | 44", _
        "AND r, imm|rs   48+r | 4C", "OR  r, imm|rs   50+r | 54", "XOR r, imm|rs   58+r | 5C", _
        "INC r / DEC r / NOT r   60+r / 64+r / 68+r", "JMP dir  70 · JZ 71 · JNZ 72 · JC 73 · JNC 74", _
        "IN r, [KBD]     80+r   (ZF=1 si cola vacía)", "OUT [LCD], r    84+r   (0Ch limpia)", "NOP 00 · HLT 01", _
        "r: AX=0 BX=1 CX=2 DX=3 · ds = d*16+s", "Directivas: ORG dir · DB v1, 'c', ""txt""", _
        "Números: 25 · 19h · 0x19 · 0b11001 · 'A'", "Etiquetas: nombre:   Comentarios: ; texto", _
        "Espacio: 000h-1DFh (1E0h-1FFh = E/S)")
    For i = 0 To UBound(help)
        With ws.Range("I" & (12 + i))
            .value = help(i)
            .Font.Name = "Consolas": .Font.Size = 9
            .Interior.Color = IIf(i Mod 2 = 0, C_SKY(), C_WHITE())
            .Font.Color = C_NAVY()
        End With
    Next i
    ws.Activate
    ActiveWindow.SplitRow = 0
    ws.Range("C12").Select
End Sub

'===============================================================================
' CATÁLOGO DE PROGRAMAS (persistencia)
'===============================================================================
Private Sub BuildProgramas()
    Dim ws As Worksheet, hdrs As Variant, j As Long
    Set ws = NewSheet(SH_PROG, RGB(112, 48, 160))
    hdrs = Array("ID", "Nombre", "Descripción", "Código", "Creado", "Modificado", "Bytes")
    For j = 0 To 6
        With ws.Cells(1, j + 1)
            .value = hdrs(j)
            .Font.bold = True: .Font.Color = C_WHITE(): .Interior.Color = C_NAVY()
        End With
    Next j
    ws.Columns("A").ColumnWidth = 5
    ws.Columns("B").ColumnWidth = 22
    ws.Columns("C").ColumnWidth = 70
    ws.Columns("D").ColumnWidth = 60
    ws.Columns("E:F").ColumnWidth = 16
    ws.Columns("G").ColumnWidth = 7
    ws.Columns("A:G").WrapText = False
    ws.rows(1).RowHeight = 20
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
End Sub

'===============================================================================
' ISA · tabla de referencia, micro-palabra y mapa de memoria
'===============================================================================
Private Sub BuildISA()
    Dim ws As Worksheet, rows As Variant, i As Long, j As Long, r As Long, parts As Variant, sig As Variant
    Set ws = NewSheet(SH_ISA, RGB(128, 128, 128))
    SetGrid ws, 9, 12
    ws.Columns("B").ColumnWidth = 9
    ws.Columns("C").ColumnWidth = 20
    ws.Columns("D").ColumnWidth = 6
    ws.Columns("E").ColumnWidth = 22
    ws.Columns("F").ColumnWidth = 40
    ws.Columns("G").ColumnWidth = 10
    ws.Columns("H").ColumnWidth = 9
    ws.Columns("I").ColumnWidth = 30
    Banner ws, "I", "Conjunto de instrucciones (ISA), codificación hexadecimal, micro-palabra de control y mapa de memoria"

    Hdr ws, "B5:I5", "TABLA ISA · r = registro (AX=0, BX=1, CX=2, DX=3) · hh ll = dirección de 9 bits (hh = 00/01)"
    rows = Array( _
        "00|NOP|1|Implícito|—|—|4|00000000", _
        "01|HLT|1|Implícito|Detiene el reloj|—|5|00000001", _
        "10+r|MOV r, imm|2|Inmediato|r <- imm|—|6|000100rr iiiiiiii", _
        "14|MOV rd, rs|2|Registro|rd <- rs|—|6|00010100 00dd00ss", _
        "18+r|MOV r, [dir]|3|Directo|r <- M[dir]|—|13|000110rr hh ll", _
        "1C+r|MOV [dir], r|3|Directo|M[dir] <- r|—|13|000111rr hh ll", _
        "20+r|MOV r, [BX]|1|Indirecto|r <- M[BX]|—|7|001000rr", _
        "24+r|MOV [BX], r|1|Indirecto|M[BX] <- r|—|7|001001rr", _
        "30+r / 34|ADD r, imm / rd, rs|2|Inm. / Reg.|r <- r + op|ZF CF SF|7|00110xrr", _
        "38+r / 3C|SUB r, imm / rd, rs|2|Inm. / Reg.|r <- r - op|ZF CF SF|7|00111xrr", _
        "40+r / 44|CMP r, imm / rd, rs|2|Inm. / Reg.|r - op (sin guardar)|ZF CF SF|7|01000xrr", _
        "48+r / 4C|AND r, imm / rd, rs|2|Inm. / Reg.|r <- r AND op|ZF SF (CF=0)|7|01001xrr", _
        "50+r / 54|OR r, imm / rd, rs|2|Inm. / Reg.|r <- r OR op|ZF SF (CF=0)|7|01010xrr", _
        "58+r / 5C|XOR r, imm / rd, rs|2|Inm. / Reg.|r <- r XOR op|ZF SF (CF=0)|7|01011xrr", _
        "60+r|INC r|1|Registro|r <- r + 1|ZF SF|6|011000rr", _
        "64+r|DEC r|1|Registro|r <- r - 1|ZF SF|6|011001rr", _
        "68+r|NOT r|1|Registro|r <- NOT r|ZF SF|6|011010rr", _
        "70|JMP dir|3|Directo|PC <- dir|—|11|01110000 hh ll", _
        "71|JZ dir|3|Directo cond.|si ZF=1: PC <- dir|—|11|01110001 hh ll", _
        "72|JNZ dir|3|Directo cond.|si ZF=0: PC <- dir|—|11|01110010 hh ll", _
        "73|JC dir|3|Directo cond.|si CF=1: PC <- dir|—|11|01110011 hh ll", _
        "74|JNC dir|3|Directo cond.|si CF=0: PC <- dir|—|11|01110100 hh ll", _
        "80+r|IN r, [KBD]|1|E/S mapeada|r <- cola KBD|ZF SF|7|100000rr", _
        "84+r|OUT [LCD], r|1|E/S mapeada|VRAM[cursor] <- r|—|7|100001rr")
    parts = Array("Opcode", "Sintaxis", "Bytes", "Modo", "Operación (RTL)", "Flags", "Ciclos", "Formato binario")
    For j = 0 To 7: Lbl ws, ws.Cells(6, 2 + j).Address, CStr(parts(j)), xlCenter: Next j
    For i = 0 To UBound(rows)
        parts = Split(rows(i), "|")
        r = 7 + i
        For j = 0 To 7
            With ws.Cells(r, 2 + j)
                .NumberFormat = "@"
                .value = Replace(parts(j), "<-", ChrW(&H2190))
                .Interior.Color = IIf(i Mod 2 = 0, C_WHITE(), C_SKY())
                .Font.Color = C_NAVY()
                .Borders.LineStyle = xlContinuous
                .Borders.Color = RGB(200, 200, 200)
                If j = 0 Or j = 7 Then .Font.Name = "Consolas"
                If j = 1 Then .Font.bold = True
            End With
        Next j
    Next i
    r = 8 + UBound(rows)
    Box ws, "B" & (r + 1) & ":I" & (r + 2), "Ciclos = micro-pasos sin fallos: FETCH 3 + DECODE 1 + 3 por cada byte de operando + EXECUTE/STORE. " & _
        "Un Page Fault añade 1 ciclo de interrupción y reintenta el micro-paso.", C_SKY(), C_NAVY(), False, 9, xlLeft, True
    ws.Range("B" & (r + 1)).WrapText = True

    r = r + 4
    Hdr ws, "B" & r & ":I" & r, "MICRO-PALABRA DE CONTROL · 24 señales (bit 23 = MSB)"
    sig = Array("En_PC|PC conduce el bus interno|Interno", "Ld_PC|PC carga desde el bus (saltos)|—", _
        "Inc_PC|PC <- PC + 1 (incrementador dedicado)|—", "Ld_MAR|MAR carga desde el bus interno|—", _
        "En_MAR|MAR conduce el bus de direcciones|Direcciones", "Mem_R|Lectura: memoria/caché conduce el bus de datos|Datos", _
        "Mem_W|Escritura: MDR conduce el bus de datos externo|Datos", "Ld_MDR|MDR carga (desde bus de datos o interno)|—", _
        "En_MDR|MDR conduce el bus interno|Interno", "Ld_IR|IR (opcode u operando) carga|—", _
        "En_IR|IR conduce el bus interno (inmediato/dirección)|Interno", "En_ALU|ALU conduce el bus interno (resultado)|Interno", _
        "Ld_FLG|Registro de estado captura ZF, CF, SF|—", "Ld_AX|AX carga desde el bus|—", "En_AX|AX conduce el bus interno|Interno", _
        "Ld_BX|BX carga desde el bus|—", "En_BX|BX conduce el bus interno|Interno", "Ld_CX|CX carga desde el bus|—", _
        "En_CX|CX conduce el bus interno|Interno", "Ld_DX|DX carga desde el bus|—", "En_DX|DX conduce el bus interno|Interno", _
        "En_KBD|Teclado conduce el bus de datos (cola)|Datos", "Ld_LCD|LCD captura el dato del bus|—", _
        "En_IOA|UC conduce una dirección de E/S al bus interno|Interno")
    Lbl ws, "B" & (r + 1), "Bit", xlCenter: Lbl ws, "C" & (r + 1), "Señal", xlCenter
    Lbl ws, "D" & (r + 1) & ":F" & (r + 1), "Función", xlCenter: Lbl ws, "G" & (r + 1) & ":H" & (r + 1), "Bus que conduce", xlCenter
    Lbl ws, "I" & (r + 1), "Tipo", xlCenter
    For i = 0 To UBound(sig)
        parts = Split(sig(i), "|")
        Box ws, "B" & (r + 2 + i), 23 - i, C_NAVY(), C_WHITE(), True, 9, xlCenter, True
        Box ws, "C" & (r + 2 + i), parts(0), C_WHITE(), C_NAVY(), True, 9, xlCenter, True
        Box ws, "D" & (r + 2 + i) & ":F" & (r + 2 + i), Replace(parts(1), "<-", ChrW(&H2190)), C_WHITE(), C_NAVY(), False, 9, xlLeft, True
        Box ws, "G" & (r + 2 + i) & ":H" & (r + 2 + i), parts(2), C_WHITE(), C_NAVY(), False, 9, xlCenter, True
        Box ws, "I" & (r + 2 + i), IIf(Left$(parts(0), 2) = "En" Or parts(0) = "Mem_R" Or parts(0) = "Mem_W", _
            "Buffer tri-estado (emisor)", "Carga / control"), C_WHITE(), RGB(90, 90, 90), False, 8, xlLeft, True
    Next i
End Sub

'===============================================================================
' ESTADÍSTICAS Y GRÁFICOS
'===============================================================================
Private Sub BuildEstadisticas()
    Dim ws As Worksheet, i As Long, r As Long, lv As Variant, mn As Variant, hdrs As Variant
    Set ws = NewSheet(SH_STATS, C_ON())
    SetGrid ws, 12, 11
    ws.Columns("A").ColumnWidth = 7
    ws.Columns("B").ColumnWidth = 12
    ws.Columns("C").ColumnWidth = 26
    ws.Columns("J").ColumnWidth = 2
    ws.Columns("K").ColumnWidth = 9
    ws.Columns("L").ColumnWidth = 8
    ws.Columns("M").ColumnWidth = 2
    Banner ws, "AE", "Métricas de rendimiento: Hit Rate, AMAT, Page Faults y mezcla de instrucciones (se actualizan en cada ejecución)"
    Btn ws, "AF1:AH2", "CPU", "GoCPU", C_BLUE(), 9

    Hdr ws, "B4:H4", "RESUMEN DE CACHÉ"
    hdrs = Array("Nivel", "Hits", "Misses", "Accesos", "Hit Rate", "Miss Rate")
    For i = 0 To 5: Lbl ws, ws.Cells(5, 2 + i).Address, hdrs(i), xlCenter: Next i
    lv = Array("L1I", "L1D", "L2")
    For i = 0 To 2
        r = 6 + i
        ws.Cells(r, 2).value = lv(i)
        ws.Cells(r, 3).Formula = "=s" & lv(i) & "H"
        ws.Cells(r, 4).Formula = "=s" & lv(i) & "M"
        ws.Cells(r, 5).Formula = "=C" & r & "+D" & r
        ws.Cells(r, 6).Formula = "=IFERROR(C" & r & "/E" & r & ",0)"
        ws.Cells(r, 7).Formula = "=IF(E" & r & "=0,0,1-F" & r & ")"
        ws.Range(ws.Cells(r, 6), ws.Cells(r, 7)).NumberFormat = "0.0%"
    Next i
    With ws.Range("B6:G8")
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(200, 200, 200)
        .HorizontalAlignment = xlCenter
    End With
    ws.Range("B6:B8").Font.bold = True

    Hdr ws, "B10:H10", "MODELO DE TIEMPO · AMAT (Average Memory Access Time)"
    Lbl ws, "B11:C11", "t L1 (ciclos)": ws.Range("D11").value = T_L1
    Lbl ws, "B12:C12", "t L2 (ciclos)": ws.Range("D12").value = T_L2
    Lbl ws, "B13:C13", "t RAM (ciclos)": ws.Range("D13").value = T_RAM
    Lbl ws, "B14:C14", "Miss rate L1 (I+D)"
    ws.Range("D14").Formula = "=IFERROR((D6+D7)/(E6+E7),0)": ws.Range("D14").NumberFormat = "0.0%"
    Lbl ws, "B15:C15", "Miss rate L2"
    ws.Range("D15").Formula = "=G8": ws.Range("D15").NumberFormat = "0.0%"
    Lbl ws, "B16:C16", "AMAT (ciclos)"
    ws.Range("D16").Formula = "=D11+D14*(D12+D15*D13)": ws.Range("D16").NumberFormat = "0.00"
    ws.Range("D16").Font.bold = True: ws.Range("D16").Font.Size = 12
    Box ws, "E11:H16", "AMAT = t_L1 + m_L1 · ( t_L2 + m_L2 · t_RAM )" & vbLf & vbLf & _
        "Las latencias son editables. Compare el AMAT de los programas P1 (alta localidad) y P3 (accesos dispersos).", _
        C_SKY(), C_NAVY(), False, 9, xlLeft, True
    ws.Range("E11").WrapText = True
    ws.Range("D11:D16").HorizontalAlignment = xlCenter

    Hdr ws, "B18:H18", "MEMORIA VIRTUAL"
    Lbl ws, "B19:C19", "Page Faults": ws.Range("D19").Formula = "=mmuPF"
    Lbl ws, "B20:C20", "Desalojos": ws.Range("D20").Formula = "=mmuEV"
    Lbl ws, "B21:C21", "Swap-out (escrituras a disco)": ws.Range("D21").Formula = "=mmuWB"
    Lbl ws, "B22:C22", "Instrucciones": ws.Range("D22").Formula = "=stInstr"
    Lbl ws, "B23:C23", "Ciclos de reloj": ws.Range("D23").Formula = "=stCycle"
    Lbl ws, "B24:C24", "CPI (ciclos / instr.)": ws.Range("D24").Formula = "=IFERROR(D23/D22,0)"
    Lbl ws, "B25:C25", "Política activa": ws.Range("D25").Formula = "=selPolicy"
    ws.Range("D24").NumberFormat = "0.00"
    ws.Range("D19:D25").HorizontalAlignment = xlCenter
    ws.Range("D19:D25").Font.bold = True

    Hdr ws, "K4:L4", "MEZCLA ISA"
    Lbl ws, "K5", "Instr.", xlCenter: Lbl ws, "L5", "Veces", xlCenter
    mn = Array("MOV", "ADD", "SUB", "CMP", "AND", "OR", "XOR", "INC", "DEC", "NOT", "JMP", "JZ", "JNZ", "JC", "JNC", "IN", "OUT", "NOP", "HLT")
    For i = 0 To UBound(mn)
        ws.Cells(6 + i, 11).value = mn(i)
        ws.Cells(6 + i, 12).Formula = "=COUNTIF($D$31:$D$" & (30 + MAX_HIST_ROWS) & ",K" & (6 + i) & ")"
    Next i
    With ws.Range("K6:L" & (6 + UBound(mn)))
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(200, 200, 200)
        .HorizontalAlignment = xlCenter
    End With

    Hdr ws, "A29:I29", "HISTORIAL POR INSTRUCCIÓN (alimenta los gráficos de evolución)"
    hdrs = Array("N°", "PC", "Instrucción", "Mnem.", "HR L1I", "HR L1D", "HR L2", "PF acum.", "Ciclos")
    For i = 0 To 8: Lbl ws, ws.Cells(30, 1 + i).Address, hdrs(i), xlCenter: Next i
    ws.Range("E31:G" & (30 + MAX_HIST_ROWS)).NumberFormat = "0%"
    ws.Range("C31:C" & (30 + MAX_HIST_ROWS)).Font.Name = "Consolas"
End Sub

Public Sub BuildCharts()
    Dim ws As Worksheet, co As ChartObject, s As Series, cpu As Worksheet, i As Long
    Set ws = ThisWorkbook.Worksheets(SH_STATS)
    For Each co In ws.ChartObjects: co.Delete: Next co
    Set cpu = ThisWorkbook.Worksheets(SH_CPU)
    For Each co In cpu.ChartObjects: co.Delete: Next co

    ' 1) Hits vs Misses por nivel
    Set co = ws.ChartObjects.Add(ws.Range("N4").Left, ws.Range("N4").Top, 430, 330)
    co.Name = "chHits"
    With co.Chart
        .ChartType = xlColumnClustered
        Set s = .SeriesCollection.NewSeries
        s.Name = "Hits": s.Values = ws.Range("C6:C8"): s.XValues = ws.Range("B6:B8")
        s.Format.fill.ForeColor.RGB = C_ON()
        Set s = .SeriesCollection.NewSeries
        s.Name = "Misses": s.Values = ws.Range("D6:D8"): s.XValues = ws.Range("B6:B8")
        s.Format.fill.ForeColor.RGB = C_MISS()
        .HasTitle = True: .ChartTitle.Text = "Aciertos vs fallos por nivel de caché"
        .HasLegend = True: .Legend.Position = xlLegendPositionBottom
        .SeriesCollection(1).HasDataLabels = True
        .SeriesCollection(2).HasDataLabels = True
    End With

    ' 2) Mezcla de instrucciones
    Set co = ws.ChartObjects.Add(ws.Range("N4").Left + 440, ws.Range("N4").Top, 430, 330)
    co.Name = "chMix"
    With co.Chart
        .ChartType = xlBarClustered
        Set s = .SeriesCollection.NewSeries
        s.Name = "Ejecuciones": s.Values = ws.Range("L6:L24"): s.XValues = ws.Range("K6:K24")
        s.Format.fill.ForeColor.RGB = C_BLUE()
        .HasTitle = True: .ChartTitle.Text = "Mezcla de instrucciones ejecutadas"
        .HasLegend = False
        .Axes(xlCategory).ReversePlotOrder = True
    End With

    ' 3) Evolución del Hit Rate
    Set co = ws.ChartObjects.Add(ws.Range("N4").Left, ws.Range("N4").Top + 340, 430, 300)
    co.Name = "chHR"
    With co.Chart
        .ChartType = xlLine
        For i = 0 To 2
            Set s = .SeriesCollection.NewSeries
            s.Name = Choose(i + 1, "L1I", "L1D", "L2")
            s.Values = ws.Range("E31:E32").Offset(0, i)
            s.XValues = ws.Range("A31:A32")
            s.Format.Line.ForeColor.RGB = Choose(i + 1, C_NAVY(), C_ON(), C_WARN())
            s.Format.Line.Weight = 2.25
        Next i
        .HasTitle = True: .ChartTitle.Text = "Evolución del Hit Rate (por instrucción)"
        .HasLegend = True: .Legend.Position = xlLegendPositionBottom
        .Axes(xlValue).MinimumScale = 0
        .Axes(xlValue).MaximumScale = 1
        .Axes(xlValue).TickLabels.NumberFormat = "0%"
    End With

    ' 4) Page Faults acumulados
    Set co = ws.ChartObjects.Add(ws.Range("N4").Left + 440, ws.Range("N4").Top + 340, 430, 300)
    co.Name = "chPF"
    With co.Chart
        .ChartType = xlArea
        Set s = .SeriesCollection.NewSeries
        s.Name = "Page Faults acumulados"
        s.Values = ws.Range("H31:H32")
        s.XValues = ws.Range("A31:A32")
        s.Format.fill.ForeColor.RGB = C_MISS()
        s.Format.fill.Transparency = 0.3
        .HasTitle = True: .ChartTitle.Text = "Page Faults acumulados (por instrucción)"
        .HasLegend = False
    End With

    ' 5) Mini gráfico en el panel CPU
    Set co = cpu.ChartObjects.Add(cpu.Range("AC61").Left, cpu.Range("AC61").Top, cpu.Range("AC61:AN61").Width, 170)
    co.Name = "chHitCPU"
    With co.Chart
        .ChartType = xlColumnClustered
        Set s = .SeriesCollection.NewSeries
        s.Name = "Hit Rate": s.Values = ws.Range("F6:F8"): s.XValues = ws.Range("B6:B8")
        s.Format.fill.ForeColor.RGB = C_ON()
        s.HasDataLabels = True
        s.DataLabels.NumberFormat = "0%"
        .HasTitle = False
        .HasLegend = False
        .Axes(xlValue).MinimumScale = 0
        .Axes(xlValue).MaximumScale = 1
        .Axes(xlValue).TickLabels.NumberFormat = "0%"
    End With
    RefreshCharts
End Sub

'===============================================================================
' LOG y ESTADO INTERNO
'===============================================================================
Private Sub BuildLog()
    Dim ws As Worksheet, hdrs As Variant, j As Long
    Set ws = NewSheet(SH_LOG, RGB(89, 89, 89))
    hdrs = Array("#", "Ciclo", "Fase", "Micro-operación (RTL)", "CW (hex)", "Señales activas", "Bus int.", "Bus dir.", "Bus datos", "Evento / caché / MMU")
    For j = 0 To 9
        With ws.Cells(1, j + 1)
            .value = hdrs(j)
            .Font.bold = True: .Font.Color = C_WHITE(): .Interior.Color = C_NAVY()
        End With
    Next j
    ws.Columns("A").ColumnWidth = 6
    ws.Columns("B").ColumnWidth = 7
    ws.Columns("C").ColumnWidth = 11
    ws.Columns("D").ColumnWidth = 80
    ws.Columns("E").ColumnWidth = 9
    ws.Columns("F").ColumnWidth = 40
    ws.Columns("G:I").ColumnWidth = 8
    ws.Columns("J").ColumnWidth = 90
    ws.Columns("E:I").NumberFormat = "@"
    ws.Range("A1").Select
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
End Sub

Private Sub BuildEstado()
    Dim ws As Worksheet, keys As Variant, i As Long
    Set ws = NewSheet(SH_STATE, RGB(64, 64, 64))
    keys = Array("MicroQ", "MicroIdx", "Phase", "MicroDesc", "Status", "Msg", "InstrPC", "ClockHand", "Time", _
                 "AluA", "AluB", "AluR", "AluOp", "LastPF")
    For i = 0 To UBound(keys): ws.Cells(i + 1, 1).value = keys(i): Next i
    ws.Range("B1:B14").NumberFormat = "@"
    ws.Range("B2,B7:B12,B14").NumberFormat = "General"
    ws.Range("A30").value = "L1I": ws.Range("A31").value = "L1D": ws.Range("A32").value = "L2"
    ws.Range("A40").value = "Stats"
    ws.Range("A50").value = "RAM snapshot"
    ws.Range("A70").value = "Imagen prístina"
    ws.Range("B30:M101").value = 0
    ws.Visible = xlSheetHidden
End Sub
