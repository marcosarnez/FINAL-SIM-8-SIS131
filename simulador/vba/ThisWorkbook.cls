Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
'===============================================================================
' ThisWorkbook - eventos del libro
'===============================================================================
Option Explicit

Private Sub Workbook_Open()
    On Error Resume Next
    gRunning = False
    gPauseReq = False
    Application.EnableCancelKey = xlInterrupt
    Me.Worksheets("Portada").Activate
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ' Si se está ejecutando, se detiene el bucle Run antes de cerrar
    gPauseReq = True
    gRunning = False
End Sub

