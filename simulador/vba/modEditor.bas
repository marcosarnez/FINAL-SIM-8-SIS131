Attribute VB_Name = "modEditor"
'===============================================================================
' Módulo   : modEditor
' Propósito: Directorio de programas emulado + Editor CRUD completo.
'   C - Crear   : BtnNuevo / BtnGuardarComo / BtnImportar
'   R - Leer    : BtnAbrir (carga del catálogo al editor)
'   U - Editar  : BtnGuardar (persistente: se guarda el libro)
'   D - Borrar  : BtnBorrar (con confirmación)
'   + Ensamblar y Cargar / Ensamblar y Ejecutar (Assemble & Run)
'   + Exportar / Importar archivos .asm (gestión de programas en disco)
'
'   Catálogo (hoja "Programas"):
'     A=ID  B=Nombre  C=Descripción  D=Código  E=Creado  F=Modificado  G=Bytes
'===============================================================================
Option Explicit

Private Function Cat() As Worksheet
    Set Cat = ThisWorkbook.Worksheets(SH_PROG)
End Function

Private Function CatLastRow() As Long
    CatLastRow = Cat().Cells(Cat().rows.Count, 2).End(xlUp).Row
End Function

Public Function CatalogFind(ByVal progName As String) As Long
    Dim r As Long
    For r = 2 To CatLastRow()
        If StrComp(Trim$(CStr(Cat().Cells(r, 2).value)), Trim$(progName), vbTextCompare) = 0 Then
            CatalogFind = r: Exit Function
        End If
    Next r
End Function

Public Function CatalogGetCode(ByVal progName As String) As String
    Dim r As Long
    r = CatalogFind(progName)
    If r > 0 Then CatalogGetCode = CStr(Cat().Cells(r, 4).value)
End Function

' Crea o actualiza un programa del catálogo (persistencia en la hoja)
Public Sub CatalogUpsert(ByVal progName As String, ByVal desc As String, ByVal code As String, ByVal nBytes As Long)
    Dim r As Long, newId As Long
    r = CatalogFind(progName)
    If r = 0 Then
        r = CatLastRow() + 1
        newId = Application.WorksheetFunction.Max(Cat().Range("A:A")) + 1
        Cat().Cells(r, 1).value = newId
        Cat().Cells(r, 2).value = progName
        Cat().Cells(r, 5).value = Now
    End If
    Cat().Cells(r, 3).value = desc
    Cat().Cells(r, 4).value = code
    Cat().Cells(r, 6).value = Now
    Cat().Cells(r, 7).value = nBytes
    Cat().Range("E:F").NumberFormat = "dd/mm/yyyy hh:mm"
End Sub

'-------------------------------------------------------------------------------
' Utilidades del área de edición
'-------------------------------------------------------------------------------
Private Function EditorCode() As String
    Dim v As Variant, i As Long, s As String, last As Long
    v = Nm("edCode").value
    For i = UBound(v, 1) To 1 Step -1
        If Trim$(CStr(v(i, 1))) <> "" Then last = i: Exit For
    Next i
    For i = 1 To last
        s = s & CStr(v(i, 1))
        If i < last Then s = s & vbLf
    Next i
    EditorCode = s
End Function

Private Sub SetEditorCode(ByVal code As String)
    Dim lines() As String, v() As Variant, i As Long, n As Long
    n = Nm("edCode").rows.Count
    ReDim v(1 To n, 1 To 1)
    code = Replace(Replace(code, vbCrLf, vbLf), vbCr, vbLf)
    lines = Split(code, vbLf)
    For i = 0 To UBound(lines)
        If i + 1 > n Then Exit For
        v(i + 1, 1) = lines(i)
    Next i
    Nm("edCode").value = v
    If UBound(lines) + 1 > n Then
        MsgBox "El programa tiene " & UBound(lines) + 1 & " líneas; el editor muestra las primeras " & n & ".", vbExclamation, APP_NAME
    End If
End Sub

Private Sub SetEdStatus(ByVal msg As String, Optional ByVal isError As Boolean = False)
    With Nm("edStatus")
        .value = msg
        .Interior.Color = IIf(isError, C_MISS(), C_ON())
        .Font.Color = C_WHITE()
    End With
End Sub

Private Sub ClearListing()
    Nm("edListing").ClearContents
    Nm("edCode").Interior.Color = RGB(250, 250, 250)
End Sub

Private Sub ShowListing(ByVal listing As Variant)
    Dim i As Long, n As Long, v() As Variant
    n = Nm("edListing").rows.Count
    ReDim v(1 To n, 1 To 3)
    For i = 1 To UBound(listing, 1)
        If i > n Then Exit For
        v(i, 1) = listing(i, 2)
        v(i, 2) = listing(i, 3)
        v(i, 3) = listing(i, 4)
    Next i
    Nm("edListing").value = v
End Sub

' Ensambla el contenido del editor y muestra listado o error
Private Function AssembleEditor(ByRef img() As Long, ByRef nBytes As Long) As Boolean
    Dim listing As Variant, errMsg As String, errLine As Long, src As String
    src = EditorCode()
    ClearListing
    If Trim$(src) = "" Then SetEdStatus "El editor está vacío.", True: Exit Function
    If Assemble(src, img, listing, errMsg, errLine, nBytes) Then
        ShowListing listing
        SetEdStatus CHK() & " Sintaxis correcta: " & nBytes & " bytes de código máquina generados."
        AssembleEditor = True
    Else
        ShowListing listing
        SetEdStatus CROSS() & " " & errMsg, True
        If errLine > 0 And errLine <= Nm("edCode").rows.Count Then
            Nm("edCode").Cells(errLine, 1).Interior.Color = RGB(255, 199, 206)
            Application.GoTo Nm("edCode").Cells(errLine, 1)
        End If
    End If
End Function

Private Sub SaveWorkbookQuietly()
    On Error Resume Next
    If Len(ThisWorkbook.path) > 0 Then ThisWorkbook.Save
End Sub

'===============================================================================
' BOTONES CRUD
'===============================================================================
Public Sub BtnNuevo()
    On Error GoTo EH
    Nm("edName").value = "NUEVO_PROGRAMA"
    Nm("edDesc").value = "Describa aquí el objetivo del programa"
    SetEditorCode "; Nuevo programa SIM-8" & vbLf & "        ORG 000h" & vbLf & "inicio: MOV AX, 0" & vbLf & "        HLT"
    ClearListing
    SetEdStatus "Nuevo programa creado en el editor. Cambie el nombre, escriba el código y presione GUARDAR."
    Nm("edName").Select
    Exit Sub
EH:
    SetEdStatus "Error: " & Err.Description, True
End Sub

Public Sub BtnAbrir()
    Dim nm_ As String, r As Long
    On Error GoTo EH
    nm_ = Trim$(CStr(Nm("selEditor").value))
    If nm_ = "" Then SetEdStatus "Seleccione un programa en la lista desplegable.", True: Exit Sub
    r = CatalogFind(nm_)
    If r = 0 Then SetEdStatus "No existe el programa '" & nm_ & "'.", True: Exit Sub
    Nm("edName").value = Cat().Cells(r, 2).value
    Nm("edDesc").value = Cat().Cells(r, 3).value
    SetEditorCode CStr(Cat().Cells(r, 4).value)
    ClearListing
    SetEdStatus "Programa '" & nm_ & "' abierto para edición (ID " & Cat().Cells(r, 1).value & ")."
    Exit Sub
EH:
    SetEdStatus "Error: " & Err.Description, True
End Sub

Public Sub BtnGuardar()
    Dim nm_ As String, img() As Long, nBytes As Long, existed As Boolean
    On Error GoTo EH
    nm_ = UCase$(Trim$(CStr(Nm("edName").value)))
    If nm_ = "" Then SetEdStatus "El nombre del programa es obligatorio.", True: Exit Sub
    If Not AssembleEditor(img, nBytes) Then
        If MsgBox("El programa tiene errores de sintaxis." & vbLf & "¿Guardarlo de todos modos?", vbYesNo + vbQuestion, APP_NAME) = vbNo Then Exit Sub
    End If
    existed = (CatalogFind(nm_) > 0)
    If existed And StrComp(nm_, Trim$(CStr(Nm("selEditor").value)), vbTextCompare) <> 0 Then
        If MsgBox("Ya existe un programa llamado '" & nm_ & "'. ¿Sobrescribirlo?", vbYesNo + vbExclamation, APP_NAME) = vbNo Then Exit Sub
    End If
    Nm("edName").value = nm_
    CatalogUpsert nm_, CStr(Nm("edDesc").value), EditorCode(), nBytes
    Nm("selEditor").value = nm_
    SaveWorkbookQuietly
    SetEdStatus CHK() & " Programa '" & nm_ & "' " & IIf(existed, "actualizado", "creado") & " en el catálogo y guardado en el libro."
    Exit Sub
EH:
    SetEdStatus "Error al guardar: " & Err.Description, True
End Sub

Public Sub BtnGuardarComo()
    Dim nm_ As String
    On Error GoTo EH
    nm_ = UCase$(Trim$(InputBox("Nombre del nuevo programa (copia):", APP_NAME, CStr(Nm("edName").value) & "_COPIA")))
    If nm_ = "" Then Exit Sub
    If CatalogFind(nm_) > 0 Then SetEdStatus "Ya existe un programa llamado '" & nm_ & "'.", True: Exit Sub
    Nm("edName").value = nm_
    Nm("selEditor").value = ""
    BtnGuardar
    Exit Sub
EH:
    SetEdStatus "Error: " & Err.Description, True
End Sub

Public Sub BtnBorrar()
    Dim nm_ As String, r As Long
    On Error GoTo EH
    nm_ = Trim$(CStr(Nm("edName").value))
    r = CatalogFind(nm_)
    If r = 0 Then SetEdStatus "El programa '" & nm_ & "' no está en el catálogo.", True: Exit Sub
    If MsgBox("¿Borrar definitivamente el programa '" & nm_ & "' del catálogo?" & vbLf & _
              "Esta acción no se puede deshacer.", vbYesNo + vbCritical + vbDefaultButton2, APP_NAME & " - Confirmar borrado") = vbNo Then
        SetEdStatus "Borrado cancelado."
        Exit Sub
    End If
    Cat().rows(r).Delete
    Nm("edName").value = ""
    Nm("edDesc").value = ""
    Nm("selEditor").value = ""
    SetEditorCode ""
    ClearListing
    SaveWorkbookQuietly
    SetEdStatus CHK() & " Programa '" & nm_ & "' borrado del catálogo."
    Exit Sub
EH:
    SetEdStatus "Error al borrar: " & Err.Description, True
End Sub

Public Sub BtnValidar()
    Dim img() As Long, nBytes As Long
    On Error GoTo EH
    AssembleEditor img, nBytes
    Exit Sub
EH:
    SetEdStatus "Error: " & Err.Description, True
End Sub

Public Sub BtnEnsamblarCargar()
    Dim img() As Long, nBytes As Long, nm_ As String
    On Error GoTo EH
    If gRunning Then Exit Sub
    If Not AssembleEditor(img, nBytes) Then Exit Sub
    nm_ = UCase$(Trim$(CStr(Nm("edName").value)))
    If nm_ = "" Then nm_ = "SIN_NOMBRE"
    If LoadProgramFromSource(EditorCode(), nm_) Then
        SetEdStatus CHK() & " '" & nm_ & "' ensamblado y cargado en la memoria virtual. Vaya a la hoja CPU."
        ThisWorkbook.Worksheets(SH_CPU).Activate
    End If
    Exit Sub
EH:
    SetEdStatus "Error: " & Err.Description, True
End Sub

Public Sub BtnEnsamblarEjecutar()
    On Error GoTo EH
    If gRunning Then Exit Sub
    BtnEnsamblarCargar
    If ActiveSheet.Name = SH_CPU Then BtnRun
    Exit Sub
EH:
    SetEdStatus "Error: " & Err.Description, True
End Sub

'-------------------------------------------------------------------------------
' Archivos .asm en disco
'-------------------------------------------------------------------------------
Public Sub BtnExportar()
    Dim folder As String, path As String, f As Integer, nm_ As String
    On Error GoTo EH
    nm_ = Trim$(CStr(Nm("edName").value))
    If nm_ = "" Then SetEdStatus "Asigne un nombre antes de exportar.", True: Exit Sub
    If Len(ThisWorkbook.path) = 0 Then SetEdStatus "Guarde primero el libro en una carpeta.", True: Exit Sub
    folder = ThisWorkbook.path & Application.PathSeparator & "programas"
    If Dir(folder, vbDirectory) = "" Then MkDir folder
    path = folder & Application.PathSeparator & nm_ & ".asm"
    f = FreeFile
    Open path For Output As #f
    Print #f, "; " & nm_ & " - " & CStr(Nm("edDesc").value)
    Print #f, Replace(EditorCode(), vbLf, vbCrLf)
    Close #f
    SetEdStatus CHK() & " Exportado a " & path
    Exit Sub
EH:
    On Error Resume Next
    Close #f
    SetEdStatus "Error al exportar: " & Err.Description, True
End Sub

Public Sub BtnImportar()
    Dim path As Variant, f As Integer, ln As String, code As String, base As String
    On Error GoTo EH
    path = Application.GetOpenFilename("Programas ensamblador (*.asm),*.asm,Texto (*.txt),*.txt", , "Importar programa .asm")
    If VarType(path) = vbBoolean Then Exit Sub
    f = FreeFile
    Open CStr(path) For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        code = code & ln & vbLf
    Loop
    Close #f
    base = Mid$(CStr(path), InStrRev(CStr(path), Application.PathSeparator) + 1)
    base = UCase$(Left$(base, InStrRev(base, ".") - 1))
    Nm("edName").value = base
    Nm("edDesc").value = "Importado desde " & CStr(path)
    Nm("selEditor").value = ""
    SetEditorCode code
    ClearListing
    SetEdStatus "Archivo importado. Revise el código y presione GUARDAR para agregarlo al catálogo."
    Exit Sub
EH:
    On Error Resume Next
    Close #f
    SetEdStatus "Error al importar: " & Err.Description, True
End Sub
