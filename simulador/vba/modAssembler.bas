Attribute VB_Name = "modAssembler"
'===============================================================================
' Módulo   : modAssembler
' Propósito: Ensamblador de DOS PASADAS para la ISA del SIM-8.
'
'   Pasada 1: calcula la dirección de cada línea y registra las etiquetas.
'   Pasada 2: traduce mnemónicos y operandos a código máquina.
'
'   Sintaxis:
'     etiqueta:  MNEMONICO  op1, op2   ; comentario
'     ORG  100h             ; fija el contador de ubicación
'     DB   10, 0FFh, 'A', "HOLA"      ; define bytes
'   Números: 25 | 19h | 0x19 | 0b11001 | 'A' | -1
'   Operandos: AX BX CX DX | inmediato | [dir] | [etiqueta] | [BX] | [KBD] | [LCD]
'   Alias: LOAD r,[dir] = MOV r,[dir] ; STORE [dir],r = MOV [dir],r ;
'          JE = JZ ; JNE = JNZ
'===============================================================================
Option Explicit

Private mLabels As Object             ' Scripting.Dictionary  etiqueta -> dirección
Private mErr As String

'-------------------------------------------------------------------------------
' Punto de entrada.
'   src      : código fuente (líneas separadas por vbLf)
'   img()    : imagen de 512 bytes resultante
'   listing  : arreglo 2D (n x 4): línea, dirección, bytes, fuente
'   errMsg / errLine : primer error encontrado (errLine = 0 si no hay)
'-------------------------------------------------------------------------------
Public Function Assemble(ByVal src As String, ByRef img() As Long, ByRef listing As Variant, _
                         ByRef errMsg As String, ByRef errLine As Long, ByRef nBytes As Long) As Boolean
    Dim lines() As String, n As Long, i As Long, pass As Long, lc As Long
    Dim Lbl As String, mnem As String, ops() As String, nOps As Long, bytes() As Long, nb As Long, k As Long
    Dim hexs As String, used(0 To 511) As Boolean

    ReDim img(0 To VMEM_SIZE - 1)
    src = Replace(src, vbCrLf, vbLf)
    src = Replace(src, vbCr, vbLf)
    lines = Split(src, vbLf)
    n = UBound(lines) + 1
    ReDim listing(1 To IIf(n < 1, 1, n), 1 To 4)
    Set mLabels = CreateObject("Scripting.Dictionary")
    mLabels.CompareMode = vbTextCompare
    errMsg = "": errLine = 0: nBytes = 0

    For pass = 1 To 2
        lc = 0
        For i = 0 To n - 1
            mErr = ""
            ParseLine lines(i), Lbl, mnem, ops, nOps
            If mErr = "" And Lbl <> "" And pass = 1 Then
                If Not IsValidLabel(Lbl) Then
                    mErr = "Etiqueta inválida '" & Lbl & "'"
                ElseIf mLabels.Exists(Lbl) Then
                    mErr = "Etiqueta duplicada '" & Lbl & "'"
                Else
                    mLabels(Lbl) = lc
                End If
            End If
            nb = 0
            If mErr = "" And mnem <> "" Then
                If mnem = "ORG" Then
                    If nOps <> 1 Then
                        mErr = "ORG requiere un operando"
                    Else
                        lc = EvalExpr(ops(0), pass)
                        If mErr = "" And (lc < 0 Or lc >= VMEM_SIZE) Then mErr = "ORG fuera del espacio virtual (000h-1FFh)"
                        If mErr = "" And Lbl <> "" And pass = 1 Then mLabels(Lbl) = lc
                    End If
                ElseIf mnem = "END" Then
                    ' fin opcional del programa
                Else
                    EncodeLine mnem, ops, nOps, pass, bytes, nb
                End If
            End If
            If mErr = "" And nb > 0 Then
                If lc + nb > IO_PAGE * PAGE_SIZE Then
                    mErr = "El programa invade la página 15 (1E0h-1FFh) reservada para E/S mapeada"
                End If
            End If
            If mErr <> "" Then
                errMsg = "Línea " & (i + 1) & ": " & mErr
                errLine = i + 1
                listing(i + 1, 1) = i + 1
                listing(i + 1, 4) = lines(i)
                Exit For
            End If
            If pass = 2 Then
                hexs = ""
                For k = 0 To nb - 1
                    If used(lc + k) Then
                        errMsg = "Línea " & (i + 1) & ": solapamiento de código/datos en " & Hex3(lc + k) & "h"
                        errLine = i + 1
                        Exit For
                    End If
                    used(lc + k) = True
                    img(lc + k) = bytes(k)
                    hexs = hexs & Hex2(bytes(k)) & " "
                Next k
                If errLine > 0 Then Exit For
                listing(i + 1, 1) = i + 1
                If nb > 0 Or Lbl <> "" Then listing(i + 1, 2) = Hex3(lc) & "h"
                listing(i + 1, 3) = Trim$(hexs)
                listing(i + 1, 4) = lines(i)
                nBytes = nBytes + nb
            End If
            lc = lc + nb
        Next i
        If errLine > 0 Then Exit For
    Next pass
    Assemble = (errLine = 0)
End Function

'-------------------------------------------------------------------------------
' Análisis léxico de una línea
'-------------------------------------------------------------------------------
Private Sub ParseLine(ByVal ln As String, ByRef Lbl As String, ByRef mnem As String, _
                      ByRef ops() As String, ByRef nOps As Long)
    Dim p As Long, rest As String, sp As Long
    Lbl = "": mnem = "": nOps = 0
    ReDim ops(0 To 0)
    ln = Replace(ln, vbTab, " ")
    ln = Trim$(StripComment(ln))
    If ln = "" Then Exit Sub
    p = InStr(ln, ":")
    If p > 0 Then
        If InStr(Left$(ln, p), "'") = 0 And InStr(Left$(ln, p), """") = 0 And InStr(Left$(ln, p - 1), " ") = 0 Then
            Lbl = Trim$(Left$(ln, p - 1))
            ln = Trim$(Mid$(ln, p + 1))
        End If
    End If
    If ln = "" Then Exit Sub
    sp = InStr(ln, " ")
    If sp = 0 Then
        mnem = UCase$(ln): rest = ""
    Else
        mnem = UCase$(Left$(ln, sp - 1)): rest = Trim$(Mid$(ln, sp + 1))
    End If
    If rest <> "" Then SplitOperands rest, ops, nOps
End Sub

Private Function StripComment(ByVal s As String) As String
    Dim i As Long, c As String, q As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If q = "" Then
            If c = ";" Then StripComment = Left$(s, i - 1): Exit Function
            If c = "'" Or c = """" Then q = c
        ElseIf c = q Then
            q = ""
        End If
    Next i
    StripComment = s
End Function

Private Sub SplitOperands(ByVal s As String, ByRef ops() As String, ByRef nOps As Long)
    Dim i As Long, c As String, q As String, cur As String
    nOps = 0
    ReDim ops(0 To 15)
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If q = "" And c = "," Then
            ops(nOps) = Trim$(cur): nOps = nOps + 1: cur = ""
            If nOps > 15 Then mErr = "Demasiados operandos": Exit Sub
        Else
            If q = "" And (c = "'" Or c = """") Then
                q = c
            ElseIf c = q Then
                q = ""
            End If
            cur = cur & c
        End If
    Next i
    ops(nOps) = Trim$(cur): nOps = nOps + 1
    If q <> "" Then mErr = "Comilla sin cerrar"
End Sub

Private Function IsValidLabel(ByVal s As String) As Boolean
    Dim i As Long, c As String
    If Len(s) = 0 Then Exit Function
    If InStr("ABCDEFGHIJKLMNOPQRSTUVWXYZ_", UCase$(Left$(s, 1))) = 0 Then Exit Function
    For i = 1 To Len(s)
        c = UCase$(Mid$(s, i, 1))
        If InStr("ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_", c) = 0 Then Exit Function
    Next i
    If RegIndex(s) >= 0 Then Exit Function
    IsValidLabel = True
End Function

'-------------------------------------------------------------------------------
' Clasificación de operandos
'-------------------------------------------------------------------------------
Private Function RegIndex(ByVal s As String) As Long
    Select Case UCase$(Trim$(s))
        Case "AX": RegIndex = 0
        Case "BX": RegIndex = 1
        Case "CX": RegIndex = 2
        Case "DX": RegIndex = 3
        Case Else: RegIndex = -1
    End Select
End Function

' Tipos: REG, IMM, MEM, MEMBX, KBD, LCD
Private Function OpType(ByVal s As String) As String
    Dim inner As String
    s = Trim$(s)
    If RegIndex(s) >= 0 Then OpType = "REG": Exit Function
    If Left$(s, 1) = "[" And Right$(s, 1) = "]" Then
        inner = UCase$(Trim$(Mid$(s, 2, Len(s) - 2)))
        Select Case inner
            Case "BX": OpType = "MEMBX"
            Case "KBD": OpType = "KBD"
            Case "LCD": OpType = "LCD"
            Case "AX", "CX", "DX": OpType = "BADIND"
            Case Else: OpType = "MEM"
        End Select
        Exit Function
    End If
    OpType = "IMM"
End Function

Private Function MemInner(ByVal s As String) As String
    s = Trim$(s)
    MemInner = Trim$(Mid$(s, 2, Len(s) - 2))
End Function

'-------------------------------------------------------------------------------
' Evaluación de expresiones: número | 'c' | etiqueta | etiqueta+n | etiqueta-n
'-------------------------------------------------------------------------------
Private Function EvalExpr(ByVal s As String, ByVal pass As Long) As Long
    Dim p As Long, base As String, off As String, v As Long, sign As Long
    s = Trim$(s)
    If s = "" Then mErr = "Operando vacío": Exit Function
    If ParseNumber(s, v) Then EvalExpr = v: Exit Function
    p = InStrRev(s, "+")
    If p = 0 Then p = InStrRev(s, "-")
    If p > 1 Then
        base = Trim$(Left$(s, p - 1)): off = Trim$(Mid$(s, p + 1))
        sign = IIf(Mid$(s, p, 1) = "+", 1, -1)
        EvalExpr = EvalExpr(base, pass) + sign * EvalExpr(off, pass)
        Exit Function
    End If
    If IsValidLabel(s) Then
        If mLabels.Exists(s) Then
            EvalExpr = mLabels(s)
        ElseIf pass = 2 Then
            mErr = "Etiqueta no definida '" & s & "'"
        End If
        Exit Function
    End If
    mErr = "Expresión inválida '" & s & "'"
End Function

Public Function ParseNumber(ByVal s As String, ByRef v As Long) As Boolean
    Dim u As String, body As String, i As Long, neg As Boolean
    s = Trim$(s)
    If Len(s) = 3 And Left$(s, 1) = "'" And Right$(s, 1) = "'" Then v = Asc(Mid$(s, 2, 1)): ParseNumber = True: Exit Function
    If Len(s) = 3 And Left$(s, 1) = """" And Right$(s, 1) = """" Then v = Asc(Mid$(s, 2, 1)): ParseNumber = True: Exit Function
    u = UCase$(s)
    If Left$(u, 1) = "-" Then neg = True: u = Mid$(u, 2)
    If u = "" Then Exit Function
    If Left$(u, 2) = "0X" Then
        body = Mid$(u, 3)
        If Not AllIn(body, "0123456789ABCDEF") Then Exit Function
        v = CLng("&H" & body)
    ElseIf Right$(u, 1) = "H" And Len(u) > 1 Then
        body = Left$(u, Len(u) - 1)
        If Not AllIn(body, "0123456789ABCDEF") Then Exit Function
        If InStr("0123456789", Left$(body, 1)) = 0 And Len(body) > 2 Then Exit Function
        v = CLng("&H" & body)
    ElseIf Left$(u, 2) = "0B" And Len(u) > 2 Then
        body = Mid$(u, 3)
        If Not AllIn(body, "01") Then Exit Function
        v = 0
        For i = 1 To Len(body): v = v * 2 + CLng(Mid$(body, i, 1)): Next i
    Else
        If Not AllIn(u, "0123456789") Then Exit Function
        If Len(u) > 6 Then Exit Function
        v = CLng(u)
    End If
    If neg Then v = -v
    ParseNumber = True
End Function

Private Function AllIn(ByVal s As String, ByVal chars As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If InStr(chars, Mid$(s, i, 1)) = 0 Then Exit Function
    Next i
    AllIn = True
End Function

Private Function Imm8(ByVal s As String, ByVal pass As Long) As Long
    Dim v As Long
    v = EvalExpr(s, pass)
    If mErr <> "" Then Exit Function
    If v < -128 Or v > 255 Then mErr = "Inmediato fuera de rango de 8 bits (" & v & ")": Exit Function
    Imm8 = v And 255
End Function

Private Function Addr9(ByVal s As String, ByVal pass As Long) As Long
    Dim v As Long
    v = EvalExpr(s, pass)
    If mErr <> "" Then Exit Function
    If v < 0 Or v >= VMEM_SIZE Then mErr = "Dirección fuera de rango 000h-1FFh (" & Hex$(v) & "h)": Exit Function
    Addr9 = v
End Function

'-------------------------------------------------------------------------------
' Codificación de una instrucción (o directiva DB)
'-------------------------------------------------------------------------------
Private Sub EncodeLine(ByVal mnem As String, ByRef ops() As String, ByVal nOps As Long, ByVal pass As Long, _
                       ByRef b() As Long, ByRef nb As Long)
    Dim t1 As String, t2 As String, r1 As Long, r2 As Long, a As Long, base As Long, i As Long, k As Long, s As String
    ReDim b(0 To 255)
    nb = 0
    If nOps >= 1 Then t1 = OpType(ops(0)): r1 = RegIndex(ops(0))
    If nOps >= 2 Then t2 = OpType(ops(1)): r2 = RegIndex(ops(1))
    If t1 = "BADIND" Or t2 = "BADIND" Then mErr = "Solo BX puede usarse como registro de direccionamiento indirecto": Exit Sub

    Select Case mnem
        Case "DB"
            If nOps = 0 Then mErr = "DB requiere al menos un valor": Exit Sub
            For i = 0 To nOps - 1
                s = Trim$(ops(i))
                If Len(s) >= 2 And (Left$(s, 1) = """" Or Left$(s, 1) = "'") And Right$(s, 1) = Left$(s, 1) And Len(s) <> 3 Then
                    For k = 2 To Len(s) - 1
                        b(nb) = Asc(Mid$(s, k, 1)) And 255: nb = nb + 1
                    Next k
                Else
                    b(nb) = Imm8(s, pass): nb = nb + 1
                    If mErr <> "" Then Exit Sub
                End If
            Next i

        Case "NOP": Need nOps, 0: b(0) = &H0: nb = 1
        Case "HLT": Need nOps, 0: b(0) = &H1: nb = 1

        Case "MOV", "LOAD", "STORE"
            Need nOps, 2
            If mErr <> "" Then Exit Sub
            If t1 = "REG" And t2 = "IMM" And mnem = "MOV" Then
                b(0) = &H10 + r1: b(1) = Imm8(ops(1), pass): nb = 2
            ElseIf t1 = "REG" And t2 = "REG" And mnem = "MOV" Then
                b(0) = &H14: b(1) = r1 * 16 + r2: nb = 2
            ElseIf t1 = "REG" And t2 = "MEM" And mnem <> "STORE" Then
                a = Addr9(MemInner(ops(1)), pass)
                b(0) = &H18 + r1: b(1) = a \ 256: b(2) = a And 255: nb = 3
            ElseIf t1 = "MEM" And t2 = "REG" And mnem <> "LOAD" Then
                a = Addr9(MemInner(ops(0)), pass)
                b(0) = &H1C + r2: b(1) = a \ 256: b(2) = a And 255: nb = 3
            ElseIf t1 = "REG" And t2 = "MEMBX" And mnem <> "STORE" Then
                b(0) = &H20 + r1: nb = 1
            ElseIf t1 = "MEMBX" And t2 = "REG" And mnem <> "LOAD" Then
                b(0) = &H24 + r2: nb = 1
            Else
                mErr = "Combinación de operandos no válida para " & mnem & " (" & t1 & ", " & t2 & ")"
            End If

        Case "ADD", "SUB", "CMP", "AND", "OR", "XOR"
            Need nOps, 2
            If mErr <> "" Then Exit Sub
            base = Choose(Application.Match(mnem, Array("ADD", "SUB", "CMP", "AND", "OR", "XOR"), 0), &H30, &H38, &H40, &H48, &H50, &H58)
            If t1 = "REG" And t2 = "IMM" Then
                b(0) = base + r1: b(1) = Imm8(ops(1), pass): nb = 2
            ElseIf t1 = "REG" And t2 = "REG" Then
                b(0) = base + 4: b(1) = r1 * 16 + r2: nb = 2
            Else
                mErr = mnem & " admite: reg, inmediato | reg, reg"
            End If

        Case "INC", "DEC", "NOT"
            Need nOps, 1
            If mErr <> "" Then Exit Sub
            If t1 <> "REG" Then mErr = mnem & " requiere un registro (AX, BX, CX, DX)": Exit Sub
            b(0) = Choose(Application.Match(mnem, Array("INC", "DEC", "NOT"), 0), &H60, &H64, &H68) + r1: nb = 1

        Case "JMP", "JZ", "JE", "JNZ", "JNE", "JC", "JNC"
            Need nOps, 1
            If mErr <> "" Then Exit Sub
            If t1 = "MEM" Then s = MemInner(ops(0)) Else s = ops(0)
            If t1 = "REG" Then mErr = "El salto requiere una dirección o etiqueta": Exit Sub
            a = Addr9(s, pass)
            Select Case mnem
                Case "JMP": b(0) = &H70
                Case "JZ", "JE": b(0) = &H71
                Case "JNZ", "JNE": b(0) = &H72
                Case "JC": b(0) = &H73
                Case "JNC": b(0) = &H74
            End Select
            b(1) = a \ 256: b(2) = a And 255: nb = 3

        Case "IN"
            Need nOps, 2
            If mErr <> "" Then Exit Sub
            If t1 = "REG" And t2 = "KBD" Then b(0) = &H80 + r1: nb = 1 Else mErr = "Sintaxis: IN reg, [KBD]"

        Case "OUT"
            Need nOps, 2
            If mErr <> "" Then Exit Sub
            If t1 = "LCD" And t2 = "REG" Then b(0) = &H84 + r2: nb = 1 Else mErr = "Sintaxis: OUT [LCD], reg"

        Case Else
            mErr = "Mnemónico desconocido '" & mnem & "'"
    End Select
    If mErr <> "" Then nb = 0
End Sub

Private Sub Need(ByVal nOps As Long, ByVal expected As Long)
    If nOps <> expected Then mErr = "Se esperaban " & expected & " operando(s) y se encontraron " & nOps
End Sub
