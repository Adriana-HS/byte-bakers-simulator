# Byte Bakers — Advanced Computer Simulator

<p align="center">
  <img src="docs/logo/logo-horizontal.png" alt="Byte Bakers" width="340"/>
</p>

[Español](README.md) · **English**

[Portal](https://adriana-hs.github.io/byte-bakers-simulator/?lang=en) · [Download Excel](https://raw.githubusercontent.com/Adriana-HS/byte-bakers-simulator/main/excel/ByteBakers.xlsm) · [Videos](https://adriana-hs.github.io/byte-bakers-simulator/?lang=en#capsulas) · [Quantum lab with Qiskit](cuantica/README_EN.md)

Explore the [interactive quantum lab](https://adriana-hs.github.io/byte-bakers-simulator/lab.html?lang=en) in your browser or run the Qiskit experiments locally. The Excel simulator uses the verified [v2.0.0 workbook](https://github.com/Adriana-HS/byte-bakers-simulator/releases/tag/v2.0.0).

## Where does the extra bit go?

![Byte, our bread mascot, shows eight zeros in AX with both the carry and zero flags set.](docs/media/byte-carry.svg)

After [setting up the integrated simulator](#1-download-and-run), paste these three lines into **Programs → ASM** and select **Compile & Load**.

```asm
MOV AX, 0xFF
ADD AX, 1
HLT
```

In **Simulator**, press **Step** until each instruction finishes. After `MOV`, AX holds `FFh` (255). Adding one needs nine bits. AX keeps the low eight (`00h`), the carry sets `CF` and the zero result sets `ZF`. Check both flags before `HLT`.

**Hardware tour** · [CPU architecture](#2-cpu-architecture) → [System buses and tri-state buffers](#5-system-buses-and-tri-state-buffers) → [Memory map](#8-memory-map) → [Input/Output: keyboard and 8x1 LCD](#11-inputoutput-keyboard-and-8x1-lcd)

An 8-bit computer simulator built in **Excel + VBA**: a CPU with 4 general-purpose registers, system buses with **tri-state buffers** and high impedance (High-Z), an animated control word, an **L1I / L1D / L2** cache hierarchy, 512 bytes of **paged virtual memory** on top of 256 bytes of RAM, and memory-mapped peripherals (**keyboard** and **8x1 LCD**).

**Course:** Computer Architecture (SIS-131) — Universidad Católica Boliviana "San Pablo", Santa Cruz
**Assessment:** Final exam — Simulator and quantum computing project

---

## Team

| Member | Role | VBA modules |
|---|---|---|
| [**Adriana**](src/modControlUnit.bas) | CPU, system buses and integration | `modConfig`, `modState`, `modISA`, `modCPU`, `modALU`, `modBus`, `modControlWord`, `modControlUnit`, `modPanelCPU` |
| [**Karen**](src/modMMU.bas) | Memory hierarchy and repository tooling | `modDevTools`, `modVMem`, `modMMU`, `modMemory`, `modCache`, `modPanelMemory` |
| [**Misael**](src/modDashboard.bas) | Input/Output, software and user interface | `modUI`, `modDashboard`, `modKeyboard`, `modLCD`, `modIO`, `modAssembler`, `modLoader` |

Kanban board: [GitHub Projects](https://github.com/users/Adriana-HS/projects/4)

---

## Contents

| # | Section | Owner | Task |
|---|---|---|---|
| 1 | [Download and run](#1-download-and-run) | Adriana | [#11](https://github.com/Adriana-HS/byte-bakers-simulator/issues/11) |
| 2 | [CPU architecture](#2-cpu-architecture) | Adriana | [#10](https://github.com/Adriana-HS/byte-bakers-simulator/issues/10) |
| 3 | [Instruction set (ISA)](#3-instruction-set-isa) | Adriana | [#10](https://github.com/Adriana-HS/byte-bakers-simulator/issues/10) |
| 4 | [Instruction format](#4-instruction-format) | Adriana | [#10](https://github.com/Adriana-HS/byte-bakers-simulator/issues/10) |
| 5 | [System buses and tri-state buffers](#5-system-buses-and-tri-state-buffers) | Adriana | [#10](https://github.com/Adriana-HS/byte-bakers-simulator/issues/10) |
| 6 | [Control word](#6-control-word) | Adriana | [#10](https://github.com/Adriana-HS/byte-bakers-simulator/issues/10) |
| 7 | [Instruction cycle](#7-instruction-cycle) | Adriana | [#10](https://github.com/Adriana-HS/byte-bakers-simulator/issues/10) |
| 8 | [Memory map](#8-memory-map) | Karen | [#23](https://github.com/Adriana-HS/byte-bakers-simulator/issues/23) |
| 9 | [Virtual memory and paging](#9-virtual-memory-and-paging) | Karen | [#23](https://github.com/Adriana-HS/byte-bakers-simulator/issues/23) |
| 10 | [L1I / L1D / L2 cache hierarchy](#10-l1i--l1d--l2-cache-hierarchy) | Karen | [#23](https://github.com/Adriana-HS/byte-bakers-simulator/issues/23) |
| 11 | [Input/Output: keyboard and 8x1 LCD](#11-inputoutput-keyboard-and-8x1-lcd) | Misael | [#33](https://github.com/Adriana-HS/byte-bakers-simulator/issues/33) |
| 12 | [Assembler, editor and loader](#12-assembler-editor-and-loader) | Misael | [#33](https://github.com/Adriana-HS/byte-bakers-simulator/issues/33) |
| 13 | [User manual](#13-user-manual) | Adriana | [#127](https://github.com/Adriana-HS/byte-bakers-simulator/issues/127) |
| 14 | [Methodology](#14-methodology) | Misael | [#33](https://github.com/Adriana-HS/byte-bakers-simulator/issues/33) |
| 15 | [Repository layout](#15-repository-layout) | Adriana | [#1](https://github.com/Adriana-HS/byte-bakers-simulator/issues/1) |
| 16 | [Contributing](#16-contributing) | Karen | [#12](https://github.com/Adriana-HS/byte-bakers-simulator/issues/12) |

---

## 1. Download and run

**Direct download.** [Download ByteBakers.xlsm from main](https://raw.githubusercontent.com/Adriana-HS/byte-bakers-simulator/main/excel/ByteBakers.xlsm). Open it in **Microsoft Excel desktop for Windows** and enable macros only if you trust the file. This link downloads the file on the `main` branch. [Release v1.0.0](https://github.com/Adriana-HS/byte-bakers-simulator/releases/tag/v1.0.0) preserves the second midterm workbook.

**Integrated Simulator and source code.** This guide's screenshots and walkthroughs show the final project interface. To work with modules in development, [download the develop source archive](https://github.com/Adriana-HS/byte-bakers-simulator/archive/refs/heads/develop.zip) and extract the whole folder, or clone the branch. Keep `excel/` alongside `src/` and `programs/` so the workbook tools can find the modules and sample programs.

![Direct Excel capture of the integrated Simulator with the instruction cycle, buses, and LOAD at E2](docs/img/manual-simulator.png)

1. Open `excel/ByteBakers.xlsm` from that folder. Press **Alt + F8** to run the setup macros. Excel needs VBA project object model access to import VBA. The published workbook already contains its modules and can run without `ImportModules`.
2. Run `ImportModules`, `InstallMemoryHandlers`, and `BuildDashboard` in that order to install the integrated layout and connect the RAM selection and editing events.
3. Run `InstallCppEditor` if Programs still has the old buttons or you need to install the C++ editor. It also rebuilds the current catalog. Run `BuildISASheet` to update the ISA and signal reference.
4. In **Programs**, select **Example - Multiply**, click **Open**, and then click **Compile & Load**. Go to **Simulator** and click **Run** or **Step**. When it reaches `HLT`, `DX` and `M[080h]` contain `23h`, or 35.

See the [changelog](CHANGELOG.md) for version details. Use the [Releases page](https://github.com/Adriana-HS/byte-bakers-simulator/releases) to download a tagged version.

## 2. CPU architecture

The simulator uses a single-core **8-bit CPU** and shared main memory for instructions and data. `AX`, `BX`, `CX`, and `DX` hold bytes. `PC` and `MAR` hold 9-bit virtual addresses, `IR` holds the two instruction bytes, `MDR` holds the transferred byte, and `PADDR` holds the resolved physical address. `TA` and `TB` hold temporary ALU operands.

| Element | What to observe |
|---|---|
| Registers and ALU | The result is stored in 8 bits. For example, `200 + 100` produces `44` and sets `CF`. |
| `ZF`, `CF`, `SF` | `ZF` marks a zero result, `CF` records an ADD carry or a SUB/CMP borrow, and `SF` copies bit 7. The ISA table shows which operations preserve `CF`. |
| Control unit | The control word selects sources and destinations. The clock counts microsteps. |
| Memory | L1I and L1D are separate. L2 and RAM are shared. The MMU translates the address before the cache lookup. |

## 3. Instruction set (ISA)

The table lists all **24 valid opcodes**. `Z`, `C`, and `S` show which flags update. The [ISA reference](docs/ISA.md) includes assembly syntax, encoded examples, and binary opcodes. [modISA.bas](src/modISA.bas) generates the workbook's **ISA** sheet.

| Opcode | Mnemonic | Format | Flags | Operation |
|---|---|---|---|---|
| `0x00` | `NOP` | — | — | Advances without changing registers or memory. |
| `0x01` | `MOV` | RI | — | Loads an immediate. |
| `0x02` | `MOV` | RR | — | Copies the source register. |
| `0x03` | `LOAD` | RM | — | Reads a byte from a virtual address. |
| `0x04` | `STORE` | MR | — | Writes a register to a virtual address. |
| `0x05` | `ADD` | RR | Z C S | Adds a register. |
| `0x06` | `ADD` | RI | Z C S | Adds an immediate. |
| `0x07` | `SUB` | RR | Z C S | Subtracts a register. |
| `0x08` | `SUB` | RI | Z C S | Subtracts an immediate. |
| `0x09` | `INC` | R | Z S | Increments the register. |
| `0x0A` | `DEC` | R | Z S | Decrements the register. |
| `0x0B` | `CMP` | RR | Z C S | Compares against a register and updates FLAGS. |
| `0x0C` | `CMP` | RI | Z C S | Compares against an immediate and updates FLAGS. |
| `0x0D` | `AND` | RR | Z S | Applies bitwise AND. |
| `0x0E` | `OR` | RR | Z S | Applies bitwise OR. |
| `0x0F` | `XOR` | RR | Z S | Applies bitwise XOR. |
| `0x10` | `JMP` | A | — | Jumps unconditionally. |
| `0x11` | `JZ` | A | — | Jumps if ZF = 1. |
| `0x12` | `JNZ` | A | — | Jumps if ZF = 0. |
| `0x13` | `JC` | A | — | Jumps if CF = 1. |
| `0x14` | `JS` | A | — | Jumps if SF = 1. |
| `0x15` | `IN` | RK | — | Reads the keyboard queue. |
| `0x16` | `OUT` | LR | — | Sends a byte to the LCD. |
| `0x1F` | `HLT` | — | — | Halts execution. |

**Operands.** R = register, RR = two registers, RI = register and immediate, RM = register and memory, MR = memory and register, A = address, RK = register and keyboard, LR = LCD and register. `LOAD`, `STORE`, and jumps use direct addresses. Labels can represent those addresses where the assembler supports them.

## 4. Instruction format

Each instruction is two bytes long. The PC advances once for each byte read.

```text
Byte 0  [ opcode (7–3) | reg (2–1) | A8 (0) ]
Byte 1  [ operand (7–0) ]
```

- `reg` selects `AX=0`, `BX=1`, `CX=2`, or `DX=3`. For `STORE` and `OUT`, this field selects the source register.
- In an address format, `VA = 256 × A8 + operand`. In RI, `operand` is an immediate from 0 to 255. In RR, its two low bits select the source register.
- `LOAD BX, [0x1A5]` uses opcode `03h`, register `01b`, and `A8=1`. The high byte is `1Bh`, the low byte is `A5h`, and IR holds `1BA5h`.

## 5. System buses and tri-state buffers

| Lane | Width | Route |
|---|---:|---|
| `INT_ADDR` | 9 bits | PC or IR address field → MAR/PC. Carries virtual addresses. |
| `ADDR` | 8 bits | PADDR at the MMU output → cache, RAM, or I/O. The physical address goes outward for both LOAD and STORE. |
| `INT_DATA` | 8 bits | Registers, immediate operand, or ALU result ↔ registers and MDR. |
| `DATA` | 8 bits | Memory → MDR for LOAD, MDR → memory for STORE. For I/O it connects the keyboard and LCD to the data path. |
| Control | 27 bits + CLK | Enables drivers, receivers, memory access, and I/O. |

The internal and external data lanes show the same logical data-bus state, selected by `Bus.Internal`. An undriven lane is **High-Z**. A driver can carry `00h` as a valid value. The validator detects simultaneous drivers of the same class. **Bus collision demo** in Simulator and **FORCE COLLISION** in ISA demonstrate contention with AX and BX.

In the map, the amber **ADDR** label shows the physical address, and the coral **DATA** label shows the byte and direction of travel. Follow the thin arrows of the same color to see which route is active in that microstep.

```mermaid
flowchart LR
  subgraph CPU["8-bit CPU"]
    P["PC / IR address field"] -->|"INT_ADDR · 9 bits"| MAR
    R["AX…DX / IR immediate"] <-->|"INT_DATA · 8 bits"| MDR
    ALU["ALU · TA, TB and FLAGS"] -->|"result"| R
  end
  MAR --> MMU
  MMU -->|"ADDR · 8 bits"| Cache["L1I / L1D → L2"]
  Cache <--> RAM["RAM · 256 B"]
  RAM <-->|"32 B pages"| Swap["VMem / swap · 512 B"]
  Cache <-->|"DATA · 8 bits"| MDR
  MMU --> IO["P15 → F7 · uncached I/O"]
  IO <-->|"DATA · IN / OUT"| R
  IO --- Device["Keyboard and LCD"]
```

## 6. Control word

Each signal occupies one bit. If `bᵢ` is 1 when a signal is active, the word is `CW = Σ (bᵢ × 2ⁱ)` for `i` from 0 to 26. VBA tests an individual bit with `(CW And 2^i) <> 0`. CLK is a separate pulse. The [control-word module](src/modControlWord.bas) generates the table in **ISA**.

| Bit | Signal | Mask | Action when set |
|---:|---|---|---|
| 0 | `En_PC` | `0x0000001` | PC drives `INT_ADDR`. |
| 1 | `Ld_PC` | `0x0000002` | Loads PC from `INT_ADDR`. |
| 2 | `Inc_PC` | `0x0000004` | Advances PC by one byte. |
| 3 | `Ld_MAR` | `0x0000008` | Loads MAR from `INT_ADDR`. |
| 4 | `Ld_MDR` | `0x0000010` | Loads MDR from the data bus. |
| 5 | `En_MDR` | `0x0000020` | MDR drives the data bus. |
| 6 | `Ld_IR` | `0x0000040` | Loads the relevant byte of IR. |
| 7 | `En_IR_A` | `0x0000080` | The IR address field drives `INT_ADDR`. |
| 8 | `En_AX` | `0x0000100` | AX drives data. |
| 9 | `En_BX` | `0x0000200` | BX drives data. |
| 10 | `En_CX` | `0x0000400` | CX drives data. |
| 11 | `En_DX` | `0x0000800` | DX drives data. |
| 12 | `Ld_AX` | `0x0001000` | Loads AX from the data bus. |
| 13 | `Ld_BX` | `0x0002000` | Loads BX from the data bus. |
| 14 | `Ld_CX` | `0x0004000` | Loads CX from the data bus. |
| 15 | `Ld_DX` | `0x0008000` | Loads DX from the data bus. |
| 16 | `Ld_TA` | `0x0010000` | Loads ALU temporary operand A. |
| 17 | `Ld_TB` | `0x0020000` | Loads ALU temporary operand B. |
| 18 | `En_ALU` | `0x0040000` | The ALU result drives data. |
| 19 | `Ld_FLAGS` | `0x0080000` | Updates the applicable flags from the ALU. |
| 20 | `Mem_R` | `0x0100000` | Enables a memory read. |
| 21 | `Mem_W` | `0x0200000` | Enables a memory write. |
| 22 | `IO_R` | `0x0400000` | Enables an I/O read. |
| 23 | `IO_W` | `0x0800000` | Enables an I/O write. |
| 24 | `En_KBD` | `0x1000000` | The keyboard drives data. |
| 25 | `Ld_LCD` | `0x2000000` | The LCD latches the byte. |
| 26 | `En_IR_D` | `0x4000000` | The IR immediate field drives data. |

For a `LOAD AX, [0x025]` trace, F1 activates `En_PC + Ld_MAR` (`0x0000009`). E2 reads through `Mem_R + Ld_MDR` (`0x0100010`), then E3 writes AX through `En_MDR + Ld_AX` (`0x0001020`). Compare the active bits in **Simulator** with the corresponding rows in **Log**.

## 7. Instruction cycle

| Phase | What happens |
|---|---|
| **FETCH** | F1 drives PC into MAR, F2 reads the high byte into MDR, F3 latches it into IR and increments PC, F4 drives PC into MAR again, and F5 reads the low byte into MDR. Instruction reads use L1I. |
| **DECODE** | F6 copies the low byte from MDR into IR, increments PC, and validates and decodes the instruction. An invalid opcode stops execution and reports the fault. |
| **EXECUTE** | The microsteps depend on the operation. For ADD, the ALU receives its operands in TA/TB. For LOAD or STORE, MAR takes the effective virtual address, and the MMU translates it. |
| **STORE** | `STORE` writes MDR to the translated memory destination. |
| **WRITEBACK** | A general-purpose register captures a result. For LOAD, MDR drives the destination register. CMP updates FLAGS and stays in **EXECUTE**. |

```mermaid
flowchart LR
  F["FETCH · F1–F5"] --> D["DECODE · F6"]
  D --> E["EXECUTE · instruction-specific"]
  E --> S["STORE · memory"]
  E --> W["WRITEBACK · destination"]
  E --> N["Next instruction or HLT"]
  S --> N
  W --> N
```

Use **Step** to advance one microstep. Read the active phase, the description of the current transfer, and the **ASM** line together. A taken jump moves the source indicator to the instruction at the target address when the next fetch starts. **Log** preserves execution order even when the source line number goes backward.

## 8. Memory map

| Range | Capacity | Use |
|---|---:|---|
| Virtual `000h–1FFh` | 512 B | 16 pages of 32 B. Programs and instructions use virtual addresses. |
| Physical `00h–FFh` | 256 B | 8 frames of 32 B. F0–F6 can hold ordinary pages. F7 is reserved for mapped I/O. |
| Virtual `1E0h–1FFh` → physical `E0h–FFh` | 32 B | P15 → F7, pinned and uncached. |
| Physical `E0h–E3h` | 4 B | Device status and data registers. |
| Physical `F0h–F7h` | 8 B | Keyboard buffer. |
| Physical `F8h–FFh` | 8 B | Eight LCD cells. |

For `VA=025h`, `page=1` and `offset=05h`. If P1 is in F2, `PA=2×32+5=45h`. **Virtual memory** shows the mapping. **Physical RAM** shows the actual bytes. The same virtual address can map to a different physical address if the page moves.

## 9. Virtual memory and paging

The MMU finds `page = VA \ 32` and `offset = VA And 31`. The page table stores **Present**, **Frame**, **Dirty**, and **Ref**. **Present** marks a resident page. **Dirty** marks a modified resident page. **Ref** records whether the resident page has been accessed. On a page fault, the simulator loads the page from swap into a free frame or evicts a page. A dirty victim is written to swap before its frame is reused.

```mermaid
flowchart TD
  VA["VA → page and offset"] --> P{"Page present?"}
  P -->|"Yes"| PA["PA = frame × 32 + offset"]
  P -->|"No"| E["Page fault"]
  E --> F{"Free frame?"}
  F -->|"Yes"| LOAD["Copy 32 bytes from swap to RAM"]
  F -->|"No"| V["Choose a FIFO or LRU victim"]
  V --> D{"Dirty?"}
  D -->|"Yes"| SAVE["Write the victim's 32 bytes to swap"]
  D -->|"No"| INV["Invalidate the frame's cache lines"]
  SAVE --> INV
  INV --> LOAD
  LOAD --> TABLE["Update the page table"]
  TABLE --> PA
```

| Policy | Victim when ordinary frames are full |
|---|---|
| **FIFO** | The page that has occupied its frame the longest. A read does not change the load order. |
| **LRU** | The page whose most recent access happened earliest. A read of that page updates its recency. |

**Trace a dirty page.** Starting with a cleared simulator, select **FIFO** in **Simulator**, open **Example - Page faults** in **Programs**, and click **Compile & Load**. Step through `STORE [0x0A5], AX`. P5 holds `2Bh` at offset `05h` in RAM and shows **Dirty**. The reads of other pages fill the ordinary frames and evict P5. In **VMem / swap**, check that `0A5h` now contains `2Bh`. The final `LOAD DX, [0x0A5]` reloads P5 and gives `DX=2Bh`.

![Excel capture of the virtual memory grid and swap status](docs/img/manual-virtual-memory.png)

*This capture shows the separate FIFO/LRU comparison. P7 occupies frame F0, so virtual address `0E5h` translates to physical address `05h`.*

## 10. L1I / L1D / L2 cache hierarchy

| Level | Capacity | Path |
|---|---:|---|
| **L1I** | 8 B | Instruction bytes from Fetch. |
| **L1D** | 8 B | Data reads and writes. |
| **L2** | 32 B | Shared by instruction and data paths, with four lines of 8 B. |
| **RAM** | 256 B | Supplies the requested block after misses in L1 and L2. |

A read looks in its L1 first, then L2, then RAM. **HIT** means the level supplied the requested byte. **MISS** means the lookup continues. `STORE` updates RAM using write-through and updates matching cached lines. A write miss leaves the missing line unallocated. Mapped I/O bypasses the caches.

![Excel capture of L1I, L1D, L2, and access statistics](docs/img/manual-cache.png)

*The cache section shows line data, tags, and access counts. The path at the top shows the current transaction.*

## 11. Input/Output: keyboard and 8x1 LCD

The keyboard holds up to 8 bytes. **IN** consumes the next byte, or returns `00h` if the queue is empty. **OUT** sends the selected register to the eight-character LCD. The dashboard shows the pending keyboard bytes and the current LCD contents.

For **Example - Keyboard echo**, load the program from the catalog and enter `BYTEBAKE` using the keyboard control in **Simulator**. Click **Run** or step through `IN AX, [KBD]`, `CMP AX, 0`, `JZ`, then `OUT [LCD], AX`. The jump keeps waiting when there is no byte. Each accepted byte moves to the LCD, until it displays `BYTEBAKE`. **POP** removes the next queued byte and **CLEAR** empties the keyboard queue.

## 12. Assembler, editor and loader

Use **Programs** to select a catalog example or edit a program. Choose **Open** to load the selection into the editor, **New** to clear it, **Save** to keep an entry, and **Delete saved** to remove a selected saved entry after confirmation. Saved catalog entries retain the ASM source. Save the workbook to keep them across sessions. The two-pass assembler resolves labels and generates machine code. It accepts comments after `;` and constants in decimal or with the `0x` prefix.

In **ASM** mode, **Compile & Load** assembles the editor. In **C++** mode, the translated ASM appears alongside the source. **Compile & Load** validates the source, produces the simulator's ASM, then loads the bytes into VMem at `000h` after successful assembly. If compilation fails, the error stays in **Programs** and the previously loaded program is preserved. The supported `int main()` mode needs `gcc.exe` with C++ support available through Windows `PATH`. It handles signed integers in two's complement, integer division, and `float` values representable in exact quarters. The `uint8_t` fragment mode uses the workbook translator.

```cpp
int main() {
    int a = 9;
    int c = 46;
    int b = a + c;
}
```

Paste the example in **C++**, click **Compile & Load**, and run it to `HLT`. Its generated ASM stores `55` (`37h`) in `CX`. Click **Step** to relate the current ASM instruction to its microsteps.

For MSYS2 UCRT64, the workbook also looks for GCC in `%SystemDrive%\msys64\ucrt64\bin`.

![Direct Excel capture showing the C++ example and the ASM generated by Compile & Load](docs/img/manual-programs.jpg)

## 13. User manual

### Simulator

| Control or area | Use it to |
|---|---|
| **Step**, **Run**, **Pause** | Advance one microstep, continue execution, or stop the running clock so you can inspect or edit memory. |
| **Reset** | Restart the current program. It clears RAM and the log, and keeps the loaded virtual program and selected replacement policy. |
| **Demo** | Animate PC → MAR, memory → MDR, and MDR → IR. |
| **Instruction cycle** and **ASM** | Identify the current microstep, the active source instruction, and the data transfer. |
| **Buses**, **MMU / Memory**, **Control word** | Follow address and data paths separately and identify enabled signals. |
| **Keyboard** and **LCD** | Queue input bytes and observe the characters sent to the display. |
| **Processor**, **Cache lines**, **Physical RAM**, **Virtual memory**, **Input / Output** | Jump between sections of the integrated Simulator. |
| **Slow**, **Normal**, **Fast**, **Instant**, **Present** | Set the animation speed or use the full-screen presentation view. |
| **Log**, **ISA**, **Programs** | Open the execution history, instruction reference, or program editor. |

### Trace LOAD, STORE and a cache hit

1. In **Programs**, select **ASM** and paste this example. Click **Compile & Load** and then **Step**.
2. On `STORE`, follow the virtual address to the MMU and the physical address outward along `ADDR`. Follow `2Bh` from the CPU toward memory on `DATA`.
3. On the first `LOAD`, compare the address path with the returning data that reaches MDR. A new read of the data block exercises the misses and reads RAM.
4. On the second `LOAD`, watch the L1D hit and the transfer to DX. At `HLT`, `BX=DX=2Bh`. In **Log**, compare the write's **STORE** row with the reads' **WRITEBACK** rows.

```asm
MOV AX, 0x2B
STORE [0x025], AX
LOAD BX, [0x025]
LOAD DX, [0x025]
HLT
```

### Inspect and edit RAM

1. Pause execution. In **Virtual memory**, select a present page in the page table and read its frame number.
2. Open **Physical RAM**, choose that frame, and locate the byte by offset. The inspector shows its physical and mapped virtual address and the equivalents in hexadecimal, decimal, and binary.
3. For hexadecimal editing, type a byte such as `2B` in the selected frame's byte grid. The editor accepts one or two hexadecimal digits. Formulas and invalid entries are reverted. Check the byte in RAM and the page's **Dirty** flag. Select a present ordinary frame for editing. F7 is reserved for I/O.

![Direct Excel capture of Physical RAM, the byte editor and edit validation](docs/img/manual-memory.png)

<details>
<summary>HEX / DEC / BIN selector and red MISS</summary>

Workbooks that include [A-08 (PR #149)](https://github.com/Adriana-HS/byte-bakers-simulator/pull/149) have a **Bytes** selector that changes the representation in RAM, swap, and cache and the accepted format in the RAM editor. The same byte is displayed as `2Bh`, `43`, or `00101011`. Enter `2B`, `43`, or `00101011` in the corresponding mode. Addresses and offsets remain in hexadecimal. A rejected edit keeps the stored byte and displays a message. A cache **MISS** is labeled in red.

![Direct capture of the RAM editor and the HEX, DEC, and BIN selectors in A-08](docs/img/manual-memory-formats.jpg)

</details>

### Log and ISA

**Log** shows the chronological phase, microstep, and transfer. In the screenshot, step 16 shows the **STORE** and steps 25 and 34 show **WRITEBACK** to BX and DX. The **FAULT** at step 16 is the serviced page fault on the first access to P1. The following rows and **HALT** show that execution continued.

![Direct Excel capture of the Log with STORE and WRITEBACK rows](docs/img/manual-log.jpg)

**ISA** lists the encoding, signals, and meanings used by the current workbook. Pause execution and select **FORCE COLLISION** in ISA to show two emitters competing for a bus.

![Direct capture of the ISA reference in Excel](docs/img/manual-isa.jpg)

## 14. Methodology

Each code or documentation issue has a `feature/<person>/<topic>` branch and a PR into `develop`. The team integrates changes with **Create a merge commit**. Releases go from `release/<version>` to `main`. `v1.0.0` identifies the second midterm release.

The [team Kanban](https://github.com/users/Adriana-HS/projects/4) follows **Backlog → To Do → In Progress → In Review → Done**. Move an item to **In Review** once its PR is linked. Versioned changes reach **Done** after integration. Karen reviews Adriana's changes, Misael reviews Karen's, and Adriana reviews Misael's.

## 15. Repository layout

| Path | Contents |
|---|---|
| [`src/`](src/) | Simulator VBA modules and classes. |
| [`excel/`](excel/) | `ByteBakers.xlsm` workbook. |
| [`programs/`](programs/) | Catalog ASM programs. |
| [`docs/ISA.md`](docs/ISA.md) | Instruction and encoding reference. |
| [`docs/img/`](docs/img/) | Direct Excel screenshots used in this guide. |
| [`docs/slides/`](docs/slides/) | Defense slides. Open `index.html` from the downloaded repository. |
| [`cuantica/`](cuantica/README_EN.md) | Qiskit demonstration and results from the quantum computing exercise. |
| [`.github/`](.github/) | Issue and pull request templates. |

## 16. Contributing

1. Run `git fetch origin` and branch from `origin/develop` with `git switch -c feature/<person>/<module>-<topic> origin/develop`.
2. For VBA changes, import the modules, compile the project in Excel, and test the issue's case. Run `ExportModules` to write the tested modules back to `src/`, then review the diff before staging.
3. Stage only the files for the issue. Use `type(scope): summary (#issue)`. The team integrates features through PRs and saves the canonical workbook separately for a release.
4. Open a PR into `develop` with the [GitHub template](.github/pull_request_template.md). Include test steps, evidence, `Issue: #NN`, and `Closes #NN`. Link the issue in **Development** and request the appropriate reviewer.
