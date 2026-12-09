Attribute VB_Name = "modControl"
'===============================================================================
' Módulo   : modControl
' Propósito: Controlador (patrón MVC). Macros asociadas a los botones:
'            Cargar, Paso micro, Paso instrucción, Run, Pausa, Reset, Teclear.
'            Todas las macros públicas tienen manejo de errores: el simulador
'            nunca se cuelga; los errores se muestran como alerta visual.
'===============================================================================
Option Explicit

'-------------------------------------------------------------------------------
' Ciclo de vida de una acción
'-------------------------------------------------------------------------------
Private Sub BeginAction()
    LoadState
End Sub

Private Sub EndAction()
    RenderAll
    SaveState
    RefreshCharts
End Sub

Private Sub HandleError(ByVal where As String)
    Dim msg As String
    msg = Err.Description
    gRunning = False
    gPauseReq = False
    Application.ScreenUpdating = True
    Application.EnableCancelKey = xlInterrupt
    Application.Calculation = xlCalculationAutomatic
    If Err.Number = 18 Then msg = "Ejecución interrumpida por el usuario (Esc)."
    On Error Resume Next
    gStatus = "ERROR"
    gMsg = msg
    If gStateOK Then
        AppendLogRow "ERROR", where, msg
        RenderAll
        SaveState
        RefreshCharts
    Else
        Nm("stAlert").value = CROSS() & " " & msg
        Nm("stAlert").Interior.Color = C_MISS()
        Nm("stStatus").value = "ERROR"
        Nm("stStatus").Interior.Color = C_MISS()
    End If
    Beep
    MsgBox msg, vbExclamation, APP_NAME & " - " & where
End Sub

Private Function ReadDelay() As Long
    Dim v As Variant
    v = Nm("cfgDelay").value
    If IsNumeric(v) Then ReadDelay = CLng(v) Else ReadDelay = 300
    If ReadDelay < 0 Then ReadDelay = 0
    If ReadDelay > 3000 Then ReadDelay = 3000
End Function

' Espera activa cooperativa: permite pulsar Pausa mientras corre
Private Sub WaitMs(ByVal ms As Long)
    Dim t0 As Double
    If ms <= 0 Then DoEvents: Exit Sub
    t0 = Timer
    Do
        DoEvents
        If gPauseReq Then Exit Do
        If Timer < t0 Then Exit Do                   ' cruce de medianoche
    Loop While (Timer - t0) * 1000 < ms
End Sub

Private Function IsFinished() As Boolean
    If gStatus = "HALT" Then
        MsgBox "El programa ya terminó (HLT). Presione RESET para volver a ejecutarlo.", vbInformation, APP_NAME
        IsFinished = True
    ElseIf gStatus = "ERROR" Then
        MsgBox "La máquina está en estado de ERROR:" & vbLf & gMsg & vbLf & vbLf & _
               "Corrija la causa y presione RESET.", vbExclamation, APP_NAME
        IsFinished = True
    End If
End Function

'===============================================================================
' BOTONES DEL PANEL DE CONTROL
'===============================================================================
Public Sub BtnStepMicro()
    On Error GoTo EH
    If gRunning Then Exit Sub
    BeginAction
    If IsFinished() Then Exit Sub
    If gStatus <> "PAUSA" Then gStatus = "PAUSA"
    gMsg = ""
    StepMicro
    EndAction
    Exit Sub
EH:
    HandleError "Paso micro"
End Sub

Public Sub BtnStepInstr()
    Dim guard As Long
    On Error GoTo EH
    If gRunning Then Exit Sub
    BeginAction
    If IsFinished() Then Exit Sub
    gStatus = "PAUSA"
    gMsg = ""
    Do
        guard = guard + 1
        If StepMicro() Then Exit Do
        If gStatus = "HALT" Or gStatus = "ERROR" Then Exit Do
        If gPFActive Then Exit Do                     ' el Page Fault se muestra aparte
    Loop While guard < 100
    EndAction
    Exit Sub
EH:
    HandleError "Paso instrucción"
End Sub

Public Sub BtnRun()
    Dim delay As Long, n As Long, done As Boolean
    On Error GoTo EH
    If gRunning Then Exit Sub
    BeginAction
    If IsFinished() Then Exit Sub
    gRunning = True
    gPauseReq = False
    gStatus = "RUN"
    gMsg = ""
    Application.EnableCancelKey = xlErrorHandler
    Application.Calculation = xlCalculationManual      ' rendimiento: se recalcula al renderizar
    RenderStatus
    Do While gRunning
        delay = ReadDelay()
        done = StepMicro()
        n = n + 1
        If delay > 0 Or done Or gPFActive Or gStatus <> "RUN" Then RenderAll
        If gStatus = "HALT" Or gStatus = "ERROR" Then Exit Do
        If gPFActive Then
            WaitMs IIf(delay * 3 > 600, delay * 3, 600)   ' el reloj se "congela" durante el fallo
        Else
            WaitMs delay
        End If
        If gPauseReq Then Exit Do
        If n >= MAX_RUN_CYCLES Then
            gMsg = "Límite de seguridad de " & MAX_RUN_CYCLES & " ciclos alcanzado (¿bucle infinito o espera de teclado?). " & _
                   "Ejecución pausada automáticamente."
            Exit Do
        End If
    Loop
    If gStatus = "RUN" Then gStatus = "PAUSA"
    gRunning = False
    gPauseReq = False
    Application.EnableCancelKey = xlInterrupt
    Application.Calculation = xlCalculationAutomatic
    EndAction
    Exit Sub
EH:
    HandleError "Run"
End Sub

Public Sub BtnPause()
    If gRunning Then
        gPauseReq = True
    Else
        On Error Resume Next
        Nm("stStatus").value = "PAUSA"
    End If
End Sub

Public Sub BtnReset()
    On Error GoTo EH
    If gRunning Then gPauseReq = True: DoEvents
    gRunning = False
    BeginAction
    ResetMachine
    gMsg = "Reset limpio: registros, banderas, cachés, RAM, tabla de páginas, E/S y estadísticas reiniciados."
    EndAction
    Exit Sub
EH:
    HandleError "Reset"
End Sub

' Reinicio de la máquina conservando el programa cargado (imagen prístina)
Public Sub ResetMachine()
    ResetCPU
    ResetMemory
    gStatus = "LISTO"
    gPhase = "-"
    gMicroDesc = "Sistema reiniciado. PC = 000h. Presione PASO o RUN."
    ClearLog
    ClearHistory
    AppendLogRow "RESET", "Reinicio limpio del sistema", ""
End Sub

'-------------------------------------------------------------------------------
' Ensambla un programa del catálogo y lo carga en la memoria virtual (disco)
'-------------------------------------------------------------------------------
Public Sub BtnLoadSelected()
    Dim nm_ As String, src As String
    On Error GoTo EH
    If gRunning Then Exit Sub
    nm_ = Trim$(CStr(Nm("selProg").value))
    If nm_ = "" Then MsgBox "Seleccione un programa del catálogo.", vbInformation, APP_NAME: Exit Sub
    src = CatalogGetCode(nm_)
    If src = "" Then MsgBox "El programa '" & nm_ & "' no existe o está vacío.", vbExclamation, APP_NAME: Exit Sub
    If LoadProgramFromSource(src, nm_) Then
        ThisWorkbook.Worksheets(SH_CPU).Activate
    End If
    Exit Sub
EH:
    HandleError "Cargar programa"
End Sub

' Devuelve True si el ensamblado fue correcto y el programa quedó cargado
Public Function LoadProgramFromSource(ByVal src As String, ByVal progName As String) As Boolean
    Dim img() As Long, listing As Variant, errMsg As String, errLine As Long, nBytes As Long, i As Long
    If Not Assemble(src, img, listing, errMsg, errLine, nBytes) Then
        MsgBox "Error de ensamblado en '" & progName & "':" & vbLf & errMsg, vbExclamation, APP_NAME & " - Ensamblador"
        Exit Function
    End If
    BeginAction
    For i = 0 To VMEM_SIZE - 1: gPristine(i) = img(i): Next i
    ResetMachine
    Nm("selProg").value = progName
    gMsg = "Programa '" & progName & "' ensamblado (" & nBytes & " bytes) y cargado en memoria virtual (disco). " & _
           "Las páginas se traerán a RAM bajo demanda (demand paging)."
    AppendLogRow "CARGA", "Programa " & progName & " cargado", gMsg
    EndAction
    LoadProgramFromSource = True
End Function

'-------------------------------------------------------------------------------
' Teclado: encola los caracteres escritos en la celda de entrada
'-------------------------------------------------------------------------------
Public Sub BtnTeclear()
    Dim txt As String, i As Long, accepted As Long
    On Error GoTo EH
    If gRunning Then
        MsgBox "Pause la ejecución para teclear (la CPU consume la cola con IN).", vbInformation, APP_NAME
        Exit Sub
    End If
    BeginAction
    txt = CStr(Nm("kbdInput").value)
    If txt = "" Then MsgBox "Escriba uno o más caracteres en la celda de entrada del teclado.", vbInformation, APP_NAME: Exit Sub
    For i = 1 To Len(txt)
        If Not KbdEnqueue(Asc(Mid$(txt, i, 1)) And 255) Then
            gMsg = "DESBORDAMIENTO DE LA COLA DE TECLADO: se aceptaron " & accepted & " carácter(es); la cola circular es de 8 B."
            Beep
            Exit For
        End If
        accepted = accepted + 1
    Next i
    If accepted = Len(txt) Then gMsg = "Teclado: " & accepted & " carácter(es) depositados en la cola circular (1E0h-1E7h)."
    AppendLogRow "E/S", "Teclado: '" & Left$(txt, accepted) & "' encolado", gMsg
    Nm("kbdInput").value = ""
    EndAction
    Exit Sub
EH:
    HandleError "Teclado"
End Sub

'-------------------------------------------------------------------------------
' Navegación
'-------------------------------------------------------------------------------
Public Sub GoCPU()
    ThisWorkbook.Worksheets(SH_CPU).Activate
    ThisWorkbook.Worksheets(SH_CPU).Range("A1").Select
End Sub

Public Sub GoMemoria()
    ThisWorkbook.Worksheets(SH_MEM).Activate
End Sub

Public Sub GoEditor()
    ThisWorkbook.Worksheets(SH_EDITOR).Activate
End Sub

Public Sub GoStats()
    RefreshCharts
    ThisWorkbook.Worksheets(SH_STATS).Activate
End Sub
