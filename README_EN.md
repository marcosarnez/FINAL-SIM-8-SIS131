<p align="center"><img src="assets/logo_cochi_al_horno.jpg" alt="Cochi al Horno" width="420"></p>

# SIM-8 · 8-bit CPU Simulator

**Final project for SIS-131 Computer Architecture.**
Universidad Católica Boliviana «San Pablo», Santa Cruz campus · Professor: Eng. Paulo César Loayza Carrasco · Term II-2026.

🌐 **Portal:** <https://marcosarnez.github.io/FINAL-SIM-8-SIS131/>
📥 **Simulator:** [`simulador/SIM-8_Simulador_CPU.xlsm`](simulador/SIM-8_Simulador_CPU.xlsm)
🇪🇸 **Versión en español:** [README.md](README.md)

SIM-8 is an educational simulator built in Excel/VBA. It shows, micro-step by micro-step, how an 8-bit CPU fetches, decodes and executes instructions. It includes:
- tri-state buses with collision detection;
- a 24-signal control word;
- L1I/L1D/L2 cache;
- paged virtual memory with Page Fault and swap;
- memory-mapped I/O (keyboard and 8×1 LCD);
- a CRUD editor for assembly programs.

## Team Cochi al Horno

| Member | GitHub | Responsibilities |
|---|---|---|
| Marcos Arnez | `@marcosarnez` | Tri-state buses, CPU core (AX–DX and control word), user interface and assembler |
| Fernando Quiroz Arias | `@fernandoqarias` | Cache hierarchy (L1I/L1D/L2), virtual memory and swap, I/O peripherals, videos |

---

## Contents
1. [Overall architecture](#1-overall-architecture)
2. [Buses and tri-state buffers](#2-buses-and-tri-state-buffers)
3. [Control word (24 bits)](#3-control-word-24-bits)
4. [Instruction cycle](#4-instruction-cycle)
5. [Instruction set (ISA)](#5-instruction-set-isa)
6. [Physical and virtual memory maps](#6-physical-and-virtual-memory-maps)
7. [Paging, Page Fault and replacement](#7-paging-page-fault-and-replacement)
8. [Cache hierarchy](#8-cache-hierarchy)
9. [Memory-mapped I/O: keyboard and LCD](#9-memory-mapped-io-keyboard-and-lcd)
10. [Program catalog](#10-program-catalog)
11. [Installation and user manual](#11-installation-and-user-manual)
12. [Repository layout and workflow](#12-repository-layout-and-workflow)
13. [Video library](#13-video-library)

---

## 1. Overall architecture

SIM-8 follows the **Von Neumann** model: code and data share the same memory. The CPU has:
- **4 general-purpose 8-bit registers**: AX, BX, CX and DX;
- **internal registers**: PC, IR, MAR and MDR;
- **an ALU** with the ZF (zero), CF (carry) and SF (sign) flags.

```mermaid
flowchart LR
    subgraph CPU
        CU[Control Unit<br/>24-bit control word]
        PC[PC] --- IB((Internal bus))
        IR[IR] --- IB
        ALU[ALU + FLAGS<br/>ZF CF SF] --- IB
        REG[AX BX CX DX] --- IB
        MAR[MAR] --- IB
        MDR[MDR] --- IB
    end
    MAR -- "Address bus<br/>9 virtual bits" --> MMU[MMU<br/>16-entry page table]
    MMU -- "8 physical bits" --> L1I[L1I 8 B]
    MMU --> L1D[L1D 8 B]
    L1I --> L2[Unified L2 32 B<br/>LRU · write-through]
    L1D --> L2
    L2 --> RAM[Physical RAM 256 B<br/>8 frames × 32 B]
    RAM <-.swap.-> DISK[(Disk<br/>MemVirtual)]
    MDR <-- "8-bit data bus" --> L1D
    RAM --- IO[Page 15 → frame 7<br/>Keyboard 1E0h · LCD 1F0h]
    CU -. "Control bus<br/>READ WRITE CLOCK RESET IO" .-> RAM
```

| Parameter | Value | VBA constant (`modConfig`) |
|---|---|---|
| Word size | 8 bits | — |
| Virtual space | 512 B (000h–1FFh, 9 bits) | `VMEM_SIZE` |
| Physical RAM | 256 B (00h–FFh, 8 bits) | `RAM_SIZE` |
| Page / frame size | 32 B | `PAGE_SIZE` |
| Virtual pages / frames | 16 / 8 | `NUM_PAGES` / `NUM_FRAMES` |
| Cache line | 8 B | `LINE_SIZE` |
| L2 lines | 4 (32 B) | `L2_LINES` |
| Control signals | 24 | `NUM_SIGNALS` |

## 2. Buses and tri-state buffers

| Bus | Width | Driven by |
|---|---|---|
| Internal | 8 bits | PC, MDR, IR, ALU, AX–DX or the CU (`En_IOA`), one at a time |
| Address | 9 virtual bits → 8 physical bits after the MMU | MAR (`En_MAR`) |
| Data | 8 bits | Memory/cache (`Mem_R`), MDR (`Mem_W`) or keyboard (`En_KBD`) |
| Control | READ, WRITE, CLOCK, RESET, IO | Control unit |

Each emitter connects to its bus through a **tri-state buffer**. There are 13 in total, and each has three possible output states:

| Enable | Output |
|---|---|
| 1 | 0 or 1: drives the value onto the bus |
| 0 | **High-Z**: electrically disconnected |

**Mutual-exclusion rule.** In each micro-step, at most one emitter may drive each bus. For every bus *B*:

$$\sum_{e \in \text{emitters}(B)} En_e \le 1$$

If two buffers drive the same bus at once, the simulator (`RenderBuses`) flags a **BUS COLLISION**.

## 3. Control word (24 bits)

The control word is a vector of 24 signals. The signal with index *i* sits at bit $23 - i$: `En_PC` is the most significant bit and `En_IOA` the least significant.

$$CW = \sum_{i=0}^{23} s_i \cdot 2^{\,23-i}, \qquad s_i \in \{0,1\}$$

For the general-purpose registers, `Ld_reg(r) = 13 + 2r` and `En_reg(r) = 14 + 2r`, with AX = 0, BX = 1, CX = 2 and DX = 3.

| Bit | Index | Signal | Function | Bus | Type |
|---|---|---|---|---|---|
| 23 | 0 | `En_PC` | PC drives the internal bus | Internal | Tri-state |
| 22 | 1 | `Ld_PC` | PC loads from the bus (jumps) | — | Load |
| 21 | 2 | `Inc_PC` | PC ← PC + 1 (dedicated incrementer) | — | Control |
| 20 | 3 | `Ld_MAR` | MAR loads from the internal bus | — | Load |
| 19 | 4 | `En_MAR` | MAR drives the address bus | Address | Tri-state |
| 18 | 5 | `Mem_R` | Read: memory/cache drives the data bus | Data | Tri-state |
| 17 | 6 | `Mem_W` | Write: MDR drives the data bus | Data | Tri-state |
| 16 | 7 | `Ld_MDR` | MDR loads (from data or internal bus) | — | Load |
| 15 | 8 | `En_MDR` | MDR drives the internal bus | Internal | Tri-state |
| 14 | 9 | `Ld_IR` | IR loads (opcode or operand) | — | Load |
| 13 | 10 | `En_IR` | IR drives the internal bus (immediate/address) | Internal | Tri-state |
| 12 | 11 | `En_ALU` | ALU drives the internal bus (result) | Internal | Tri-state |
| 11 | 12 | `Ld_FLG` | Status register captures ZF, CF, SF | — | Load |
| 10 | 13 | `Ld_AX` | AX loads from the bus | — | Load |
| 9 | 14 | `En_AX` | AX drives the internal bus | Internal | Tri-state |
| 8 | 15 | `Ld_BX` | BX loads from the bus | — | Load |
| 7 | 16 | `En_BX` | BX drives the internal bus | Internal | Tri-state |
| 6 | 17 | `Ld_CX` | CX loads from the bus | — | Load |
| 5 | 18 | `En_CX` | CX drives the internal bus | Internal | Tri-state |
| 4 | 19 | `Ld_DX` | DX loads from the bus | — | Load |
| 3 | 20 | `En_DX` | DX drives the internal bus | Internal | Tri-state |
| 2 | 21 | `En_KBD` | Keyboard drives the data bus (queue) | Data | Tri-state |
| 1 | 22 | `Ld_LCD` | LCD latches the value on the bus | — | Load |
| 0 | 23 | `En_IOA` | CU drives an I/O address onto the internal bus | Internal | Tri-state |

**Example: fetch T1** (`En_PC` + `Ld_MAR`) → bits 23 and 20 → `1001 0000 0000 0000 0000 0000` = **900000h**.

## 4. Instruction cycle

```mermaid
stateDiagram-v2
    [*] --> FETCH
    FETCH --> DECODE: IR ← opcode
    DECODE --> OPERANDS: 3 micro-steps per byte
    DECODE --> EXECUTE: no operands
    OPERANDS --> EXECUTE
    EXECUTE --> STORE: writes register or memory
    STORE --> FETCH
    EXECUTE --> [*]: HLT
    FETCH --> PAGE_FAULT: P = 0
    PAGE_FAULT --> FETCH: retries the micro-step
```

**Fetch in 3 micro-steps:**

| Micro-step | Signals | Transfer |
|---|---|---|
| T1 | `En_PC`, `Ld_MAR` | MAR ← PC |
| T2 | `En_MAR`, `Mem_R`, `Ld_MDR` | MDR ← M[MAR] |
| T3 | `En_MDR`, `Ld_IR`, `Inc_PC` | IR ← MDR; PC ← PC + 1 |

**Duration** with no faults: FETCH 3 + DECODE 1 + 3 per operand byte + EXECUTE/STORE. A Page Fault adds 1 interrupt cycle and then repeats the micro-step.

## 5. Instruction set (ISA)

Notation: `r` = register (AX = 0, BX = 1, CX = 2, DX = 3), `imm` = 8-bit immediate, `hh ll` = 9-bit address (`hh` = 00 or 01).

| Opcode | Syntax | Bytes | Mode | Operation (RTL) | Flags | Cycles |
|---|---|---|---|---|---|---|
| `00` | `NOP` | 1 | Implied | — | — | 4 |
| `01` | `HLT` | 1 | Implied | Stops the clock | — | 5 |
| `10+r` | `MOV r, imm` | 2 | Immediate | r ← imm | — | 6 |
| `14` | `MOV rd, rs` | 2 | Register | rd ← rs | — | 6 |
| `18+r` | `MOV r, [addr]` | 3 | Direct | r ← M[addr] | — | 13 |
| `1C+r` | `MOV [addr], r` | 3 | Direct | M[addr] ← r | — | 13 |
| `20+r` | `MOV r, [BX]` | 1 | Indirect | r ← M[BX] | — | 7 |
| `24+r` | `MOV [BX], r` | 1 | Indirect | M[BX] ← r | — | 7 |
| `30+r` / `34` | `ADD r, imm` / `ADD rd, rs` | 2 | Imm. / Reg. | r ← r + op | ZF CF SF | 7 |
| `38+r` / `3C` | `SUB` | 2 | Imm. / Reg. | r ← r − op | ZF CF SF | 7 |
| `40+r` / `44` | `CMP` | 2 | Imm. / Reg. | r − op (not stored) | ZF CF SF | 7 |
| `48+r` / `4C` | `AND` | 2 | Imm. / Reg. | r ← r AND op | ZF SF (CF = 0) | 7 |
| `50+r` / `54` | `OR` | 2 | Imm. / Reg. | r ← r OR op | ZF SF (CF = 0) | 7 |
| `58+r` / `5C` | `XOR` | 2 | Imm. / Reg. | r ← r XOR op | ZF SF (CF = 0) | 7 |
| `60+r` | `INC r` | 1 | Register | r ← r + 1 | ZF SF | 6 |
| `64+r` | `DEC r` | 1 | Register | r ← r − 1 | ZF SF | 6 |
| `68+r` | `NOT r` | 1 | Register | r ← NOT r | ZF SF | 6 |
| `70` | `JMP addr` | 3 | Direct | PC ← addr | — | 11 |
| `71` | `JZ addr` | 3 | Direct cond. | if ZF = 1: PC ← addr | — | 11 |
| `72` | `JNZ addr` | 3 | Direct cond. | if ZF = 0: PC ← addr | — | 11 |
| `73` | `JC addr` | 3 | Direct cond. | if CF = 1: PC ← addr | — | 11 |
| `74` | `JNC addr` | 3 | Direct cond. | if CF = 0: PC ← addr | — | 11 |
| `80+r` | `IN r, [KBD]` | 1 | Memory-mapped I/O | r ← keyboard queue | ZF SF | 7 |
| `84+r` | `OUT [LCD], r` | 1 | Memory-mapped I/O | VRAM[cursor] ← r | — | 7 |

**Encoding:** the opcode is the family base plus 2 register bits: `000100rr` for `MOV r, imm`. In register-register instructions, the second byte is `00dd00ss`.
**Addressing modes:** implied, immediate, register, direct (9 bits), `[BX]` indirect and memory-mapped I/O.

**Assembly example:**

```asm
        MOV CX, 4      ; 12 04
        ADD AX, 5      ; 30 05
loop:   DEC CX         ; 66
        JNZ loop       ; 72 00 04
        HLT            ; 01
```

## 6. Physical and virtual memory maps

**Virtual space (512 B, 16 pages of 32 B):**

| Range | Pages | Segment |
|---|---|---|
| `000h–07Fh` | 0–3 | Code |
| `080h–1DFh` | 4–14 | Data |
| `1E0h–1E7h` | 15 | Keyboard circular queue (8 B) |
| `1E8h` / `1E9h` / `1EAh` | 15 | Keyboard HEAD / TAIL / COUNT |
| `1F0h–1F7h` | 15 | 8×1 LCD video buffer |
| `1F8h` | 15 | LCD cursor |

**Physical RAM (256 B, 8 frames of 32 B):** frames 0–6 are replaceable. **Frame 7** is locked to page 15 (I/O): its Lock bit is 1 and it cannot be cached.

**Address translation** (9-bit virtual address → 8-bit physical):

$$VPN = \left\lfloor \frac{VA}{32} \right\rfloor,\quad off = VA \bmod 32,\quad PA = PFN \cdot 32 + off$$

## 7. Paging, Page Fault and replacement

The page table has 16 entries, and each one stores:

| Field | Meaning |
|---|---|
| `P` | Present in RAM |
| `PFN` | Physical frame |
| `D` | Dirty: the page was modified and must be written to disk when evicted |
| `R` | Referenced (for the Clock algorithm) |
| `L` | Lock: not replaceable (page 15) |
| `TLOAD` / `TUSE` | Load time (FIFO) and last-use time (LRU) |

```mermaid
flowchart TD
    A[Access VA] --> B{P = 1?}
    B -- Yes --> C[PA = PFN·32 + off]
    B -- No --> D[PAGE FAULT: the clock stops]
    D --> E{Free frame?}
    E -- Yes --> H
    E -- No --> F[Choose victim: FIFO / LRU / Clock]
    F --> G{D = 1?}
    G -- Yes --> G2[Swap-out to disk]
    G -- No --> H
    G2 --> H[Swap the page into the frame]
    H --> I[Update table: P=1, PFN, D=0]
    I --> J[Retry the micro-step]
```

**Policies** (`modMemory`):
- **FIFO** evicts the page with the lowest `TLOAD`.
- **LRU** evicts the page with the lowest `TUSE`.
- **Clock** is a second-chance algorithm. A hand sweeps the frames and clears `R` on every page where it is 1; it evicts the first page it finds with `R` = 0.

## 8. Cache hierarchy

| Level | Size | Organization | Write policy |
|---|---|---|---|
| L1I | 1 line × 8 B | Instructions | Read-only |
| L1D | 1 line × 8 B | Data | Write-through |
| L2 | 4 lines × 8 B = 32 B | Unified, fully associative, LRU | Write-through |

The timing model uses L1 = 1, L2 = 4, RAM = 20 and Page Fault = 200 cycles:

$$AMAT = T_{L1} + m_{L1}\,(T_{L2} + m_{L2}\,T_{RAM})$$

On every run, the **Estadísticas** sheet computes each level's hit rate, the AMAT, the Page Faults and the instruction mix.

## 9. Memory-mapped I/O: keyboard and LCD

- **Keyboard:** 8-byte circular queue at `1E0h–1E7h`.
  - `TAIL` is the write pointer (the keyboard moves it when a key arrives).
  - `HEAD` is the read pointer (the CPU moves it with `IN`).
  - `COUNT` tells whether the queue is empty (0) or full (8). When it is full, the key is rejected.
- **8×1 LCD:** 8-byte video buffer at `1F0h–1F7h`, with the cursor at `1F8h`. `OUT` writes `VRAM[cursor]` and advances the cursor. Sending `0Ch` clears the screen.
- `IN` and `OUT` run in 3 micro-steps using `En_IOA`, `En_KBD` and `Ld_LCD`.

## 10. Program catalog

| Program | What it shows |
|---|---|
| `ARITMETICO_BUCLE` | 7 × 6 by repeated addition with a `DEC CX` + `JNZ` loop. Result 42 (2Ah) in `[100h]` and on the LCD. |
| `IO_TECLADO_LCD` | Reads up to 8 keyboard characters and shows them on the LCD in uppercase. Ends with `.` |
| `ESTRES_MEMORIA` | 9 data pages over 7 free frames: Page Faults, evictions, swap-out and L1D/L2 misses. |
| `FIBONACCI_IND` | Fibonacci series until 8-bit overflow (CF = 1), using `[BX]` addressing. |

**CRUD editor** (*Editor* sheet): New, Open, Save, Save as, Delete, Validate, Assemble and load, Assemble and run, Export and Import `.asm` files.

## 11. Installation and user manual

1. Download [`SIM-8_Simulador_CPU.xlsm`](simulador/SIM-8_Simulador_CPU.xlsm).
2. Open it in **Excel for Windows** (2016 or later).
3. If you see «Protected View», click *Enable Editing* and then *Enable Content* to turn on macros.
4. On the **Portada** (cover) sheet, click **CPU · Panel principal**.
5. Pick a program from the catalog and click **CARGAR** (load).
6. Run it with **PASO µ** (one micro-step), **PASO INSTR.** (one instruction) or **RUN >** (continuous). Use **PAUSA ||** and **RESET** when needed.
7. For an I/O program, use **TECLEAR** to type on the virtual keyboard.
8. To write your own program, open **Editor CRUD**: type it, click **VALIDAR SINTAXIS** (validate) and then **ENSAMBLAR + EJECUTAR (Run)**.
9. Check **Memoria RAM / Tabla**, **MemVirtual** and **Estadísticas y gráficos** to see the RAM, the page table, the disk and the metrics.
10. On the Portada sheet, **Ejecutar pruebas automatizadas (regresión)** runs the regression tests to check that the simulator works correctly.

> 📸 *Screenshots of each screen will be added to `docs/assets/capturas/`.*

## 12. Repository layout and workflow

```
simulador/SIM-8_Simulador_CPU.xlsm   final simulator (v3.0-final)
simulador/vba/                       exported VBA modules (read-only)
docs/                                web portal (GitHub Pages)
cuantica/                            quantum module: Qiskit + AerSimulator
parcial2/                            second-midterm version (history)
assets/                              team logo
```

**Gitflow:**
- `main`: stable version.
- `developer`: integration.
- `feature/<member>/<topic>`: one branch per task.

Commits use semantic prefixes (`feat:`, `fix:`, `docs:`, `chore:`). Every branch reaches `main` through a reviewed pull request.

## 13. Video library

There are 16 capsules, each under 5 minutes, organized in 8 pairs (theory + practice), with Spanish and English closed captions. Watch them in the [portal](https://marcosarnez.github.io/FINAL-SIM-8-SIS131/#videos) gallery.

| Pair | Topic |
|---|---|
| 1 | Von Neumann, registers and the canonical cycle |
| 2 | Buses, tri-state buffers and the control word |
| 3 | L1I/L1D/L2 cache hierarchy |
| 4 | Virtual memory and Page Fault |
| 5 | Memory-mapped I/O: keyboard and LCD |
| 6 | ISA and CRUD editor |
| 7 | Kanban and Gitflow |
| 8 | Quantum computing and Qiskit |

## Quantum module

The [`cuantica/circuitos_cuanticos.py`](cuantica/README.md) script simulates three Qiskit circuits on AerSimulator (superposition, Pauli gates and a Bell state), draws each circuit and saves its histogram.
