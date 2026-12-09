Attribute VB_Name = "modIO"
'===============================================================================
' Módulo   : modIO
' Propósito: Periféricos de E/S mapeados en memoria (página 15 -> marco 7).
'
'   1E0h-1E7h  Cola circular (ring buffer) del TECLADO, 8 B
'   1E8h       HEAD  (índice de lectura, 0..7)
'   1E9h       TAIL  (índice de escritura, 0..7)
'   1EAh       COUNT (bytes pendientes, 0..8)
'   1F0h-1F7h  Buffer de video del LCD 8x1 (8 caracteres ASCII)
'   1F8h       CURSOR del LCD (0..7)
'
'   El controlador de teclado deposita bytes en la cola (productor) y la
'   instrucción IN los consume (consumidor) a través de su buffer tri-estado
'   En_KBD. La instrucción OUT escribe en la VRAM y el LCD los captura con
'   Ld_LCD. OUT con el valor 0Ch limpia la pantalla.
'===============================================================================
Option Explicit

Private Function IOByte(ByVal va As Long) As Long
    IOByte = gRam(PaIO(va))
End Function

Private Sub SetIOByte(ByVal va As Long, ByVal v As Long)
    gRam(PaIO(va)) = v And 255
End Sub

' Productor: el usuario teclea un carácter. Devuelve False si la cola está llena.
Public Function KbdEnqueue(ByVal value As Long) As Boolean
    Dim cnt As Long, tail As Long
    cnt = IOByte(KBD_COUNT)
    If cnt >= KBD_SIZE Then Exit Function
    tail = IOByte(KBD_TAIL) Mod KBD_SIZE
    SetIOByte KBD_BASE + tail, value
    SetIOByte KBD_TAIL, (tail + 1) Mod KBD_SIZE
    SetIOByte KBD_COUNT, cnt + 1
    gPT(IO_PAGE, PT_D) = 1
    KbdEnqueue = True
End Function

' Consumidor (instrucción IN). Devuelve False y value = 0 si la cola está vacía.
Public Function KbdDequeue(ByRef value As Long) As Boolean
    Dim cnt As Long, head As Long
    cnt = IOByte(KBD_COUNT)
    If cnt = 0 Then value = 0: Exit Function
    head = IOByte(KBD_HEAD) Mod KBD_SIZE
    value = IOByte(KBD_BASE + head)
    SetIOByte KBD_HEAD, (head + 1) Mod KBD_SIZE
    SetIOByte KBD_COUNT, cnt - 1
    gPT(IO_PAGE, PT_D) = 1
    gPT(IO_PAGE, PT_R) = 1
    KbdDequeue = True
End Function

Public Function KbdHeadAddr() As Long
    KbdHeadAddr = KBD_BASE + (IOByte(KBD_HEAD) Mod KBD_SIZE)
End Function

Public Function LcdCursorAddr() As Long
    LcdCursorAddr = LCD_BASE + (IOByte(LCD_CURSOR) Mod LCD_SIZE)
End Function

' Escribe un carácter en la VRAM del LCD en la posición del cursor.
Public Sub LcdWrite(ByVal value As Long)
    Dim cur As Long, i As Long
    If value = LCD_CLEAR_CODE Then
        For i = 0 To LCD_SIZE - 1: SetIOByte LCD_BASE + i, 32: Next i
        SetIOByte LCD_CURSOR, 0
    Else
        cur = IOByte(LCD_CURSOR) Mod LCD_SIZE
        SetIOByte LCD_BASE + cur, value
        SetIOByte LCD_CURSOR, (cur + 1) Mod LCD_SIZE
    End If
    gPT(IO_PAGE, PT_D) = 1
    gPT(IO_PAGE, PT_R) = 1
End Sub

Public Sub IOReset()
    Dim i As Long
    For i = 0 To KBD_SIZE - 1: SetIOByte KBD_BASE + i, 0: Next i
    SetIOByte KBD_HEAD, 0: SetIOByte KBD_TAIL, 0: SetIOByte KBD_COUNT, 0
    For i = 0 To LCD_SIZE - 1: SetIOByte LCD_BASE + i, 32: Next i
    SetIOByte LCD_CURSOR, 0
End Sub

Public Function LcdText() As String
    Dim i As Long, c As Long, s As String
    For i = 0 To LCD_SIZE - 1
        c = IOByte(LCD_BASE + i)
        If c >= 32 And c <= 126 Then s = s & Chr$(c) Else s = s & " "
    Next i
    LcdText = s
End Function

Public Function KbdCount() As Long
    KbdCount = IOByte(KBD_COUNT)
End Function

Public Function KbdHead() As Long
    KbdHead = IOByte(KBD_HEAD) Mod KBD_SIZE
End Function

Public Function KbdTail() As Long
    KbdTail = IOByte(KBD_TAIL) Mod KBD_SIZE
End Function

Public Function KbdSlot(ByVal i As Long) As Long
    KbdSlot = IOByte(KBD_BASE + i)
End Function

Public Function LcdChar(ByVal i As Long) As Long
    LcdChar = IOByte(LCD_BASE + i)
End Function

Public Function LcdCursor() As Long
    LcdCursor = IOByte(LCD_CURSOR) Mod LCD_SIZE
End Function
