Attribute VB_Name = "modPrograms"
'===============================================================================
' Módulo   : modPrograms
' Propósito: Programas de demostración que se siembran en el catálogo:
'   P1 ARITMETICO_BUCLE   - multiplicación por sumas, bucle CX + DEC + JNZ
'   P2 IO_TECLADO_LCD     - eco de teclado (cola circular) a LCD 8x1
'   P3 ESTRES_MEMORIA     - Page Faults, desalojos, swap y fallos de caché
'   P4 FIBONACCI_IND      - serie de Fibonacci con [BX] y desborde (CF)
'===============================================================================
Option Explicit

Public Sub SeedCatalog()
    Dim img() As Long, listing As Variant, e As String, el As Long, nb As Long
    Dim names As Variant, descs As Variant, codes As Variant, i As Long
    names = Array("ARITMETICO_BUCLE", "IO_TECLADO_LCD", "ESTRES_MEMORIA", "FIBONACCI_IND")
    descs = Array("P1 · Multiplicación 7x6 por sumas sucesivas con bucle decreciente (CX, DEC, JNZ); resultado en [100h] y en el LCD.", _
                  "P2 · Lee hasta 8 caracteres del teclado (cola circular 8 B) y los proyecta en el LCD 8x1 en mayúsculas. Termina con '.'", _
                  "P3 · Estrés de memoria virtual: 9 páginas de datos sobre 7 marcos libres -> Page Faults, desalojos, swap-out y fallos L1D/L2.", _
                  "P4 · Serie de Fibonacci hasta el desbordamiento de 8 bits (CF=1), guardada con direccionamiento indirecto [BX].")
    codes = Array(P1(), P2(), P3(), P4())
    For i = 0 To UBound(names)
        If Not Assemble(codes(i), img, listing, e, el, nb) Then
            Err.Raise ERR_SIM, "SeedCatalog", "Programa semilla " & names(i) & " inválido: " & e
        End If
        CatalogUpsert names(i), descs(i), codes(i), nb
    Next i
End Sub

Private Sub a(ByRef s As String, ByVal ln As String)
    If Len(s) > 0 Then s = s & vbLf
    s = s & ln
End Sub

Public Function P1() As String
    Dim s As String
    a s, "; =========================================================="
    a s, "; P1 - ARITMETICO: 7 x 6 por sumas sucesivas"
    a s, "; AX = acumulador, BX = multiplicando, CX = contador del"
    a s, "; bucle decreciente (DEC + JNZ), DX = dato auxiliar / E/S."
    a s, "; Resultado: AX = 42 (2Ah) en [100h] y '7x6=42' en el LCD."
    a s, "; =========================================================="
    a s, "        ORG 000h"
    a s, "inicio: MOV AX, 0          ; acumulador = 0"
    a s, "        MOV BX, 7          ; multiplicando"
    a s, "        MOV CX, 6          ; contador de iteraciones"
    a s, "bucle:  ADD AX, BX         ; AX = AX + BX"
    a s, "        DEC CX             ; CX = CX - 1 (actualiza ZF)"
    a s, "        JNZ bucle          ; repetir mientras CX <> 0"
    a s, "        MOV [100h], AX     ; guarda el producto (pagina 8)"
    a s, "        MOV DX, 0Ch"
    a s, "        OUT [LCD], DX      ; limpia el LCD"
    a s, "        MOV DX, '7'"
    a s, "        OUT [LCD], DX"
    a s, "        MOV DX, 'x'"
    a s, "        OUT [LCD], DX"
    a s, "        MOV DX, '6'"
    a s, "        OUT [LCD], DX"
    a s, "        MOV DX, '='"
    a s, "        OUT [LCD], DX"
    a s, "; --- conversion binario -> 2 digitos decimales ---"
    a s, "        MOV DX, AX         ; DX = resto"
    a s, "        MOV CX, 0          ; CX = decenas"
    a s, "decena: CMP DX, 10"
    a s, "        JC  unidad         ; DX < 10 -> CF = 1"
    a s, "        SUB DX, 10"
    a s, "        INC CX"
    a s, "        JMP decena"
    a s, "unidad: ADD CX, '0'        ; a ASCII"
    a s, "        OUT [LCD], CX"
    a s, "        ADD DX, '0'"
    a s, "        OUT [LCD], DX"
    a s, "        MOV [101h], CX     ; guarda los digitos ASCII"
    a s, "        MOV [102h], DX"
    a s, "        HLT"
    P1 = s
End Function

Public Function P2() As String
    Dim s As String
    a s, "; =========================================================="
    a s, "; P2 - E/S: eco TECLADO -> LCD 8x1 (en mayusculas)"
    a s, "; 1) Escriba texto en la celda TECLADO y presione TECLEAR"
    a s, ";    (la cola circular admite 8 bytes; termine con '.')."
    a s, "; 2) Presione RUN. IN deja ZF=1 si la cola esta vacia y el"
    a s, ";    programa espera (polling). Puede pausar y teclear mas."
    a s, "; =========================================================="
    a s, "        ORG 000h"
    a s, "        MOV AX, 0Ch"
    a s, "        OUT [LCD], AX      ; limpiar pantalla"
    a s, "        MOV CX, 8          ; maximo 8 caracteres"
    a s, "        MOV BX, 0A0h       ; puntero a buffer de datos (pag. 5)"
    a s, "leer:   IN  AX, [KBD]      ; AX <- cola de teclado (En_KBD)"
    a s, "        JZ  leer           ; cola vacia -> esperar"
    a s, "        CMP AX, '.'"
    a s, "        JZ  fin            ; '.' finaliza"
    a s, "        CMP AX, 'a'"
    a s, "        JC  mostrar        ; < 'a' : no es minuscula"
    a s, "        CMP AX, 'z'+1"
    a s, "        JNC mostrar        ; > 'z' : no es minuscula"
    a s, "        SUB AX, 32         ; a..z -> A..Z"
    a s, "mostrar: OUT [LCD], AX     ; VRAM + Ld_LCD"
    a s, "        MOV [BX], AX       ; copia en memoria (indirecto)"
    a s, "        INC BX"
    a s, "        DEC CX"
    a s, "        JNZ leer"
    a s, "fin:    HLT"
    P2 = s
End Function

Public Function P3() As String
    Dim s As String
    a s, "; =========================================================="
    a s, "; P3 - ESTRES DE MEMORIA VIRTUAL Y CACHE"
    a s, "; Recorre 9 paginas de datos (4..12) con lecturas/escrituras"
    a s, "; dispersas. Solo hay 7 marcos reemplazables (el 7 es E/S):"
    a s, "; Page Faults, victimas FIFO/LRU/Reloj, swap-out de paginas"
    a s, "; sucias y MISS/HIT en L1D y L2. Cambie la politica y compare."
    a s, "; =========================================================="
    a s, "        ORG 000h"
    a s, "        MOV CX, 2          ; dos pasadas"
    a s, "pasada: MOV AX, [080h]     ; pag 4  -> Page Fault + MISS"
    a s, "        MOV BX, [081h]     ; pag 4, misma linea -> L1D HIT"
    a s, "        ADD AX, BX"
    a s, "        MOV [0A0h], AX     ; pag 5  escritura -> Dirty"
    a s, "        MOV DX, [0C0h]     ; pag 6"
    a s, "        ADD DX, AX"
    a s, "        MOV [0E0h], DX     ; pag 7  -> Dirty"
    a s, "        MOV AX, [100h]     ; pag 8"
    a s, "        MOV [120h], AX     ; pag 9  -> Dirty"
    a s, "        MOV AX, [140h]     ; pag 10"
    a s, "        MOV [160h], AX     ; pag 11 -> Dirty (RAM llena)"
    a s, "        MOV AX, [180h]     ; pag 12 -> reemplazo"
    a s, "        INC AX"
    a s, "        MOV [180h], AX     ; pag 12 -> Dirty"
    a s, "        MOV AX, [080h]     ; pag 4 otra vez: sigue en RAM?"
    a s, "        DEC CX"
    a s, "        JNZ pasada"
    a s, "        MOV DX, 0Ch"
    a s, "        OUT [LCD], DX"
    a s, "        MOV DX, 'O'"
    a s, "        OUT [LCD], DX"
    a s, "        MOV DX, 'K'"
    a s, "        OUT [LCD], DX"
    a s, "        HLT"
    a s, "; ---------- datos iniciales ----------"
    a s, "        ORG 080h"
    a s, "        DB 10, 20          ; pag 4"
    a s, "        ORG 0C0h"
    a s, "        DB 5               ; pag 6"
    a s, "        ORG 100h"
    a s, "        DB 77h             ; pag 8"
    a s, "        ORG 140h"
    a s, "        DB 99h             ; pag 10"
    a s, "        ORG 180h"
    a s, "        DB 0               ; pag 12"
    P3 = s
End Function

Public Function P4() As String
    Dim s As String
    a s, "; =========================================================="
    a s, "; P4 - FIBONACCI hasta desbordamiento de 8 bits"
    a s, "; Tabla en 0A0h.. escrita con direccionamiento indirecto [BX]."
    a s, "; Termina cuando F(n-2)+F(n-1) > 255 (CF = 1)."
    a s, "; Serie: 0 1 1 2 3 5 8 13 21 34 55 89 144 233"
    a s, "; =========================================================="
    a s, "        ORG 000h"
    a s, "        MOV AX, 0          ; F(n-2)"
    a s, "        MOV DX, 1          ; F(n-1)"
    a s, "        MOV BX, 0A0h       ; puntero a la tabla"
    a s, "sig:    MOV [BX], AX       ; tabla[BX] = F(n-2)"
    a s, "        INC BX"
    a s, "        MOV CX, AX"
    a s, "        ADD CX, DX         ; CX = F(n-2)+F(n-1) ; CF si > 255"
    a s, "        JC  fin"
    a s, "        MOV AX, DX"
    a s, "        MOV DX, CX"
    a s, "        JMP sig"
    a s, "fin:    MOV [BX], DX       ; ultimo termino (233)"
    a s, "        HLT"
    P4 = s
End Function
