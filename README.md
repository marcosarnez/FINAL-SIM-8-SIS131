<p align="center"><img src="assets/logo_cochi_al_horno.jpg" alt="Cochi al Horno" width="420"></p>

# SIM-8 · Simulador de CPU de 8 bits

**Proyecto final de SIS-131 Arquitectura de Computadoras.**
Universidad Católica Boliviana «San Pablo», Sede Santa Cruz · Docente: Ing. Paulo César Loayza Carrasco · Semestre II-2026.

🌐 **Portal:** <https://marcosarnez.github.io/FINAL-SIM-8-SIS131/>
📥 **Simulador:** [`simulador/SIM-8_Simulador_CPU.xlsm`](simulador/SIM-8_Simulador_CPU.xlsm)
🇬🇧 **English version:** [README_EN.md](README_EN.md)

SIM-8 es un simulador educativo hecho en Excel/VBA. Muestra, micro-paso a micro-paso, cómo una CPU de 8 bits busca, decodifica y ejecuta instrucciones. Incluye:
- buses tri-estado con detección de colisión;
- una micro-palabra de control de 24 señales;
- caché L1I/L1D/L2;
- memoria virtual paginada con Page Fault y swap;
- E/S mapeada en memoria (teclado y LCD 8×1);
- un editor CRUD de programas en ensamblador.

## Equipo Cochi al Horno

| Integrante | GitHub | Responsabilidades |
|---|---|---|
| Marcos Arnez | `@marcosarnez` | Buses tri-estado, núcleo de la CPU (AX–DX y micro-palabra), interfaz y ensamblador |
| Fernando Quiroz Arias | `@fernandoqarias` | Jerarquía de caché (L1I/L1D/L2), memoria virtual y swap, periféricos de E/S, vídeos |

---

## Índice
1. [Arquitectura general](#1-arquitectura-general)
2. [Buses y buffers tri-estado](#2-buses-y-buffers-tri-estado)
3. [Micro-palabra de control (24 bits)](#3-micro-palabra-de-control-24-bits)
4. [Ciclo de instrucción](#4-ciclo-de-instrucción)
5. [Conjunto de instrucciones (ISA)](#5-conjunto-de-instrucciones-isa)
6. [Mapas de memoria física y virtual](#6-mapas-de-memoria-física-y-virtual)
7. [Paginación, Page Fault y reemplazo](#7-paginación-page-fault-y-reemplazo)
8. [Jerarquía de caché](#8-jerarquía-de-caché)
9. [E/S mapeada: teclado y LCD](#9-es-mapeada-teclado-y-lcd)
10. [Catálogo de programas](#10-catálogo-de-programas)
11. [Manual de instalación y uso](#11-manual-de-instalación-y-uso)
12. [Estructura del repositorio y flujo de trabajo](#12-estructura-del-repositorio-y-flujo-de-trabajo)
13. [Biblioteca de vídeos](#13-biblioteca-de-vídeos)

---

## 1. Arquitectura general

SIM-8 sigue el modelo **Von Neumann**: código y datos comparten la misma memoria. La CPU tiene:
- **4 registros de propósito general** de 8 bits: AX, BX, CX y DX;
- **registros internos**: PC, IR, MAR y MDR;
- **una ALU** con banderas ZF (cero), CF (acarreo) y SF (signo).

```mermaid
flowchart LR
    subgraph CPU
        UC[Unidad de Control<br/>micro-palabra 24 bits]
        PC[PC] --- BI((Bus interno))
        IR[IR] --- BI
        ALU[ALU + FLAGS<br/>ZF CF SF] --- BI
        REG[AX BX CX DX] --- BI
        MAR[MAR] --- BI
        MDR[MDR] --- BI
    end
    MAR -- "Bus de direcciones<br/>9 bits virtuales" --> MMU[MMU<br/>tabla de 16 páginas]
    MMU -- "8 bits físicos" --> L1I[L1I 8 B]
    MMU --> L1D[L1D 8 B]
    L1I --> L2[L2 unificada 32 B<br/>LRU · write-through]
    L1D --> L2
    L2 --> RAM[RAM física 256 B<br/>8 marcos × 32 B]
    RAM <-.swap.-> DISCO[(Disco<br/>MemVirtual)]
    MDR <-- "Bus de datos 8 bits" --> L1D
    RAM --- IO[Página 15 → marco 7<br/>Teclado 1E0h · LCD 1F0h]
    UC -. "Bus de control<br/>READ WRITE CLOCK RESET IO" .-> RAM
```

| Parámetro | Valor | Constante VBA (`modConfig`) |
|---|---|---|
| Ancho de palabra | 8 bits | — |
| Espacio virtual | 512 B (000h–1FFh, 9 bits) | `VMEM_SIZE` |
| RAM física | 256 B (00h–FFh, 8 bits) | `RAM_SIZE` |
| Tamaño de página / marco | 32 B | `PAGE_SIZE` |
| Páginas virtuales / marcos | 16 / 8 | `NUM_PAGES` / `NUM_FRAMES` |
| Línea de caché | 8 B | `LINE_SIZE` |
| Líneas de L2 | 4 (32 B) | `L2_LINES` |
| Señales de control | 24 | `NUM_SIGNALS` |

## 2. Buses y buffers tri-estado

| Bus | Ancho | Quién lo conduce |
|---|---|---|
| Interno | 8 bits | PC, MDR, IR, ALU, AX–DX o la UC (`En_IOA`), uno a la vez |
| Direcciones | 9 bits virtuales → 8 físicos tras la MMU | MAR (`En_MAR`) |
| Datos | 8 bits | Memoria/caché (`Mem_R`), MDR (`Mem_W`) o teclado (`En_KBD`) |
| Control | READ, WRITE, CLOCK, RESET, IO | Unidad de control |

Cada emisor se conecta al bus a través de un **buffer tri-estado**. Hay 13 en total, y cada uno tiene tres estados posibles:

| Enable | Salida |
|---|---|
| 1 | 0 o 1: conduce el dato al bus |
| 0 | **High-Z**: desconectado eléctricamente |

**Regla de exclusión mutua.** En cada micro-paso, como mucho un emisor puede conducir cada bus. Para todo bus *B*:

$$\sum_{e \in \text{emisores}(B)} En_e \le 1$$

Si dos buffers conducen el mismo bus a la vez, el simulador (`RenderBuses`) marca **COLISIÓN DE BUS**.

## 3. Micro-palabra de control (24 bits)

La micro-palabra es un vector de 24 señales. La señal de índice *i* ocupa el bit $23 - i$: `En_PC` es el bit más significativo y `En_IOA` el menos significativo.

$$CW = \sum_{i=0}^{23} s_i \cdot 2^{\,23-i}, \qquad s_i \in \{0,1\}$$

Para los registros de propósito general, `Ld_reg(r) = 13 + 2r` y `En_reg(r) = 14 + 2r`, con AX = 0, BX = 1, CX = 2 y DX = 3.

| Bit | Índice | Señal | Función | Bus | Tipo |
|---|---|---|---|---|---|
| 23 | 0 | `En_PC` | PC conduce el bus interno | Interno | Tri-estado |
| 22 | 1 | `Ld_PC` | PC carga desde el bus (saltos) | — | Carga |
| 21 | 2 | `Inc_PC` | PC ← PC + 1 (incrementador dedicado) | — | Control |
| 20 | 3 | `Ld_MAR` | MAR carga desde el bus interno | — | Carga |
| 19 | 4 | `En_MAR` | MAR conduce el bus de direcciones | Direcciones | Tri-estado |
| 18 | 5 | `Mem_R` | Lectura: memoria/caché conduce el bus de datos | Datos | Tri-estado |
| 17 | 6 | `Mem_W` | Escritura: MDR conduce el bus de datos | Datos | Tri-estado |
| 16 | 7 | `Ld_MDR` | MDR carga (bus de datos o interno) | — | Carga |
| 15 | 8 | `En_MDR` | MDR conduce el bus interno | Interno | Tri-estado |
| 14 | 9 | `Ld_IR` | IR carga (opcode u operando) | — | Carga |
| 13 | 10 | `En_IR` | IR conduce el bus interno (inmediato/dirección) | Interno | Tri-estado |
| 12 | 11 | `En_ALU` | ALU conduce el bus interno (resultado) | Interno | Tri-estado |
| 11 | 12 | `Ld_FLG` | Registro de estado captura ZF, CF, SF | — | Carga |
| 10 | 13 | `Ld_AX` | AX carga desde el bus | — | Carga |
| 9 | 14 | `En_AX` | AX conduce el bus interno | Interno | Tri-estado |
| 8 | 15 | `Ld_BX` | BX carga desde el bus | — | Carga |
| 7 | 16 | `En_BX` | BX conduce el bus interno | Interno | Tri-estado |
| 6 | 17 | `Ld_CX` | CX carga desde el bus | — | Carga |
| 5 | 18 | `En_CX` | CX conduce el bus interno | Interno | Tri-estado |
| 4 | 19 | `Ld_DX` | DX carga desde el bus | — | Carga |
| 3 | 20 | `En_DX` | DX conduce el bus interno | Interno | Tri-estado |
| 2 | 21 | `En_KBD` | Teclado conduce el bus de datos (cola) | Datos | Tri-estado |
| 1 | 22 | `Ld_LCD` | LCD captura el dato del bus | — | Carga |
| 0 | 23 | `En_IOA` | UC conduce una dirección de E/S al bus interno | Interno | Tri-estado |

**Ejemplo: T1 del fetch** (`En_PC` + `Ld_MAR`) → bits 23 y 20 → `1001 0000 0000 0000 0000 0000` = **900000h**.

## 4. Ciclo de instrucción

```mermaid
stateDiagram-v2
    [*] --> FETCH
    FETCH --> DECODE: IR ← opcode
    DECODE --> OPERANDOS: 3 micro-pasos por byte
    DECODE --> EXECUTE: sin operandos
    OPERANDOS --> EXECUTE
    EXECUTE --> STORE: escribe en registro o memoria
    STORE --> FETCH
    EXECUTE --> [*]: HLT
    FETCH --> PAGE_FAULT: P = 0
    PAGE_FAULT --> FETCH: reintenta el micro-paso
```

**Fetch en 3 micro-pasos:**

| Micro-paso | Señales | Transferencia |
|---|---|---|
| T1 | `En_PC`, `Ld_MAR` | MAR ← PC |
| T2 | `En_MAR`, `Mem_R`, `Ld_MDR` | MDR ← M[MAR] |
| T3 | `En_MDR`, `Ld_IR`, `Inc_PC` | IR ← MDR; PC ← PC + 1 |

**Duración** sin fallos: FETCH 3 + DECODE 1 + 3 por cada byte de operando + EXECUTE/STORE. Un Page Fault añade 1 ciclo de interrupción y luego repite el micro-paso.

## 5. Conjunto de instrucciones (ISA)

Notación: `r` = registro (AX = 0, BX = 1, CX = 2, DX = 3), `imm` = inmediato de 8 bits, `hh ll` = dirección de 9 bits (`hh` = 00 o 01).

| Opcode | Sintaxis | Bytes | Modo | Operación (RTL) | Flags | Ciclos |
|---|---|---|---|---|---|---|
| `00` | `NOP` | 1 | Implícito | — | — | 4 |
| `01` | `HLT` | 1 | Implícito | Detiene el reloj | — | 5 |
| `10+r` | `MOV r, imm` | 2 | Inmediato | r ← imm | — | 6 |
| `14` | `MOV rd, rs` | 2 | Registro | rd ← rs | — | 6 |
| `18+r` | `MOV r, [dir]` | 3 | Directo | r ← M[dir] | — | 13 |
| `1C+r` | `MOV [dir], r` | 3 | Directo | M[dir] ← r | — | 13 |
| `20+r` | `MOV r, [BX]` | 1 | Indirecto | r ← M[BX] | — | 7 |
| `24+r` | `MOV [BX], r` | 1 | Indirecto | M[BX] ← r | — | 7 |
| `30+r` / `34` | `ADD r, imm` / `ADD rd, rs` | 2 | Inm. / Reg. | r ← r + op | ZF CF SF | 7 |
| `38+r` / `3C` | `SUB` | 2 | Inm. / Reg. | r ← r − op | ZF CF SF | 7 |
| `40+r` / `44` | `CMP` | 2 | Inm. / Reg. | r − op (no guarda) | ZF CF SF | 7 |
| `48+r` / `4C` | `AND` | 2 | Inm. / Reg. | r ← r AND op | ZF SF (CF = 0) | 7 |
| `50+r` / `54` | `OR` | 2 | Inm. / Reg. | r ← r OR op | ZF SF (CF = 0) | 7 |
| `58+r` / `5C` | `XOR` | 2 | Inm. / Reg. | r ← r XOR op | ZF SF (CF = 0) | 7 |
| `60+r` | `INC r` | 1 | Registro | r ← r + 1 | ZF SF | 6 |
| `64+r` | `DEC r` | 1 | Registro | r ← r − 1 | ZF SF | 6 |
| `68+r` | `NOT r` | 1 | Registro | r ← NOT r | ZF SF | 6 |
| `70` | `JMP dir` | 3 | Directo | PC ← dir | — | 11 |
| `71` | `JZ dir` | 3 | Directo cond. | si ZF = 1: PC ← dir | — | 11 |
| `72` | `JNZ dir` | 3 | Directo cond. | si ZF = 0: PC ← dir | — | 11 |
| `73` | `JC dir` | 3 | Directo cond. | si CF = 1: PC ← dir | — | 11 |
| `74` | `JNC dir` | 3 | Directo cond. | si CF = 0: PC ← dir | — | 11 |
| `80+r` | `IN r, [KBD]` | 1 | E/S mapeada | r ← cola del teclado | ZF SF | 7 |
| `84+r` | `OUT [LCD], r` | 1 | E/S mapeada | VRAM[cursor] ← r | — | 7 |

**Formato:** el opcode es la base de la familia más 2 bits de registro: `000100rr` para `MOV r, imm`. En las instrucciones reg-reg, el segundo byte es `00dd00ss`.
**Modos de direccionamiento:** implícito, inmediato, registro, directo (9 bits), indirecto por `[BX]` y E/S mapeada.

**Ejemplo de ensamblado:**

```asm
        MOV CX, 4      ; 12 04
        ADD AX, 5      ; 30 05
bucle:  DEC CX         ; 66
        JNZ bucle      ; 72 00 04
        HLT            ; 01
```

## 6. Mapas de memoria física y virtual

**Espacio virtual (512 B, 16 páginas de 32 B):**

| Rango | Páginas | Segmento |
|---|---|---|
| `000h–07Fh` | 0–3 | Código |
| `080h–1DFh` | 4–14 | Datos |
| `1E0h–1E7h` | 15 | Cola circular del teclado (8 B) |
| `1E8h` / `1E9h` / `1EAh` | 15 | HEAD / TAIL / COUNT del teclado |
| `1F0h–1F7h` | 15 | Buffer de vídeo del LCD 8×1 |
| `1F8h` | 15 | Cursor del LCD |

**RAM física (256 B, 8 marcos de 32 B):** los marcos 0–6 son reemplazables. El **marco 7** está anclado a la página 15 (E/S): tiene el bit Lock = 1 y no se puede cachear.

**Traducción de dirección** (dirección virtual de 9 bits → física de 8):

$$VPN = \left\lfloor \frac{VA}{32} \right\rfloor,\quad off = VA \bmod 32,\quad PA = PFN \cdot 32 + off$$

## 7. Paginación, Page Fault y reemplazo

La tabla de páginas tiene 16 entradas, y cada una guarda:

| Campo | Significado |
|---|---|
| `P` | Presente en RAM |
| `PFN` | Marco físico |
| `D` | Dirty: la página se modificó y hay que escribirla al disco al desalojarla |
| `R` | Referencia (para el algoritmo del Reloj) |
| `L` | Lock: no reemplazable (página 15) |
| `TLOAD` / `TUSE` | Instante de carga (FIFO) y de último uso (LRU) |

```mermaid
flowchart TD
    A[Acceso a VA] --> B{P = 1?}
    B -- Sí --> C[PA = PFN·32 + off]
    B -- No --> D[PAGE FAULT: se detiene el reloj]
    D --> E{¿Hay marco libre?}
    E -- Sí --> H
    E -- No --> F[Elegir víctima: FIFO / LRU / Reloj]
    F --> G{D = 1?}
    G -- Sí --> G2[Swap-out al disco]
    G -- No --> H
    G2 --> H[Swap-in de la página al marco]
    H --> I[Actualizar tabla: P=1, PFN, D=0]
    I --> J[Reintentar el micro-paso]
```

**Políticas** (`modMemory`):
- **FIFO**: desaloja la página con menor `TLOAD`.
- **LRU**: desaloja la página con menor `TUSE`.
- **Reloj**: segunda oportunidad. Una manecilla recorre los marcos y limpia el bit `R` de cada página que lo tenga en 1; desaloja la primera que encuentre con `R` = 0.

## 8. Jerarquía de caché

| Nivel | Tamaño | Organización | Escritura |
|---|---|---|---|
| L1I | 1 línea × 8 B | Instrucciones | Solo lectura |
| L1D | 1 línea × 8 B | Datos | Write-through |
| L2 | 4 líneas × 8 B = 32 B | Unificada, totalmente asociativa, LRU | Write-through |

El modelo de tiempo usa L1 = 1, L2 = 4, RAM = 20 y Page Fault = 200 ciclos:

$$AMAT = T_{L1} + m_{L1}\,(T_{L2} + m_{L2}\,T_{RAM})$$

La hoja **Estadísticas** calcula en cada ejecución el Hit Rate de cada nivel, el AMAT, los Page Faults y la mezcla de instrucciones.

## 9. E/S mapeada: teclado y LCD

- **Teclado:** cola circular de 8 B en `1E0h–1E7h`.
  - `TAIL` es el puntero de escritura (lo mueve el teclado al recibir una tecla).
  - `HEAD` es el puntero de lectura (lo mueve la CPU con `IN`).
  - `COUNT` decide si la cola está vacía (0) o llena (8). Con la cola llena, la tecla se rechaza.
- **LCD 8×1:** buffer de vídeo de 8 B en `1F0h–1F7h`, con el cursor en `1F8h`. `OUT` escribe en `VRAM[cursor]` y avanza el cursor. Enviar `0Ch` limpia la pantalla.
- `IN` y `OUT` se ejecutan en 3 micro-pasos usando `En_IOA`, `En_KBD` y `Ld_LCD`.

## 10. Catálogo de programas

| Programa | Qué demuestra |
|---|---|
| `ARITMETICO_BUCLE` | 7 × 6 por sumas sucesivas con bucle `DEC CX` + `JNZ`. Resultado 42 (2Ah) en `[100h]` y en el LCD. |
| `IO_TECLADO_LCD` | Lee hasta 8 caracteres del teclado y los muestra en el LCD en mayúsculas. Termina con `.` |
| `ESTRES_MEMORIA` | 9 páginas de datos sobre 7 marcos libres: Page Faults, desalojos, swap-out y fallos L1D/L2. |
| `FIBONACCI_IND` | Serie de Fibonacci hasta el desbordamiento de 8 bits (CF = 1), con direccionamiento `[BX]`. |

**Editor CRUD** (hoja *Editor*): Nuevo, Abrir, Guardar, Guardar como, Borrar, Validar, Ensamblar y cargar, Ensamblar y ejecutar, Exportar e Importar archivos `.asm`.

## 11. Manual de instalación y uso

1. Descarga [`SIM-8_Simulador_CPU.xlsm`](simulador/SIM-8_Simulador_CPU.xlsm).
2. Ábrelo en **Excel para Windows** (2016 o posterior).
3. Si aparece «Vista protegida», pulsa *Habilitar edición* y luego *Habilitar contenido* para activar las macros.
4. En la hoja **Portada**, pulsa **CPU · Panel principal**.
5. Elige un programa del catálogo y pulsa **CARGAR**.
6. Ejecuta con **PASO µ** (un micro-paso), **PASO INSTR.** (una instrucción) o **RUN >** (continuo). Usa **PAUSA ||** y **RESET** cuando los necesites.
7. Con un programa de E/S, usa **TECLEAR** para escribir en el teclado virtual.
8. Para escribir tu propio programa, ve al **Editor CRUD**: escríbelo, pulsa **VALIDAR SINTAXIS** y luego **ENSAMBLAR + EJECUTAR (Run)**.
9. Revisa **Memoria RAM / Tabla**, **MemVirtual** y **Estadísticas y gráficos** para ver la RAM, la tabla de páginas, el disco y las métricas.
10. En la Portada, **Ejecutar pruebas automatizadas (regresión)** comprueba que el simulador funciona correctamente.

> 📸 *Las capturas de cada pantalla se añadirán en `docs/assets/capturas/`.*

## 12. Estructura del repositorio y flujo de trabajo

```
simulador/SIM-8_Simulador_CPU.xlsm   simulador final (v3.0-final)
simulador/vba/                       módulos VBA exportados (solo lectura)
docs/                                portal web (GitHub Pages)
cuantica/                            módulo cuántico: Qiskit + AerSimulator
parcial2/                            versión del segundo parcial (histórico)
assets/                              logo del equipo
```

**Gitflow:**
- `main`: versión estable.
- `developer`: integración.
- `feature/<integrante>/<tema>`: una rama por tarea.

Los commits siguen el formato semántico (`feat:`, `fix:`, `docs:`, `chore:`). Cada rama entra a `main` mediante un pull request revisado.

## 13. Biblioteca de vídeos

Son 16 cápsulas de menos de 5 minutos, organizadas en 8 pares (teoría + práctica), con subtítulos CC en español e inglés. Se ven en la galería del [portal](https://marcosarnez.github.io/FINAL-SIM-8-SIS131/#videos).

| Par | Tema |
|---|---|
| 1 | Von Neumann, registros y ciclo canónico |
| 2 | Buses, buffers tri-estado y micro-palabra |
| 3 | Jerarquía de caché L1I/L1D/L2 |
| 4 | Memoria virtual y Page Fault |
| 5 | E/S mapeada: teclado y LCD |
| 6 | ISA y editor CRUD |
| 7 | Kanban y Gitflow |
| 8 | Computación cuántica y Qiskit |

## Módulo cuántico

El script [`cuantica/circuitos_cuanticos.py`](cuantica/README.md) simula en AerSimulator tres circuitos de Qiskit (superposición, compuertas de Pauli y estado de Bell), dibuja cada circuito y guarda su histograma.
