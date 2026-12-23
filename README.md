# Byte Bakers — Simulador Avanzado de Computadora

<p align="center">
  <img src="docs/logo/logo-horizontal.png" alt="Byte Bakers" width="340"/>
</p>

**Español** · [English](README_EN.md)

[Portal](https://adriana-hs.github.io/byte-bakers-simulator/) · [Descargar Excel](https://raw.githubusercontent.com/Adriana-HS/byte-bakers-simulator/main/excel/ByteBakers.xlsm) · [Videos](https://adriana-hs.github.io/byte-bakers-simulator/#capsulas) · [Laboratorio cuántico con Qiskit](cuantica/README.md)

Explora el [laboratorio cuántico interactivo](https://adriana-hs.github.io/byte-bakers-simulator/lab.html) en el navegador o ejecuta los experimentos de Qiskit en tu equipo. El simulador de Excel conserva el [libro verificado de v2.0.0](https://github.com/Adriana-HS/byte-bakers-simulator/releases/tag/v2.0.0).

## ¿Dónde va el bit que sobra?

![Byte, la mascota de pan, muestra los ocho ceros de AX y las banderas de acarreo y cero activas.](docs/media/byte-carry.svg)

Con el [simulador integrado](#1-descarga-y-ejecución) listo, pega estas tres líneas en **Programs → ASM** y pulsa **Compile & Load**.

```asm
MOV AX, 0xFF
ADD AX, 1
HLT
```

En **Simulator**, pulsa **Step** hasta completar cada instrucción. Tras `MOV`, AX vale `FFh` (255). Al sumar uno, el resultado necesita nueve bits. AX conserva los ocho inferiores (`00h`), el acarreo activa `CF` y el resultado cero activa `ZF`. Comprueba ambas banderas antes de `HLT`.

**Recorrido por el hardware** · [Arquitectura del CPU](#2-arquitectura-del-cpu) → [Buses del sistema y buffers tri-estado](#5-buses-del-sistema-y-buffers-tri-estado) → [Mapa de memoria](#8-mapa-de-memoria) → [Entrada/Salida: teclado y LCD 8x1](#11-entradasalida-teclado-y-lcd-8x1)

Simulador de una computadora de 8 bits construido en **Excel + VBA**: CPU con 4 registros de propósito general, buses del sistema con **buffers tri-estado** y alta impedancia (High-Z), palabra de control animada, jerarquía de caché **L1I / L1D / L2**, **memoria virtual paginada** de 512 bytes sobre 256 bytes de RAM, y periféricos mapeados en memoria (**teclado** y **pantalla LCD 8x1**).

**Materia:** Arquitectura de Computadoras (SIS-131) — Universidad Católica Boliviana "San Pablo", Santa Cruz
**Evaluación:** Examen final — Proyecto de simulador y computación cuántica

---

## Equipo

| Integrante | Rol | Módulos VBA |
|---|---|---|
| [**Adriana**](src/modControlUnit.bas) | CPU, buses del sistema e integración | `modConfig`, `modState`, `modISA`, `modCPU`, `modALU`, `modBus`, `modControlWord`, `modControlUnit`, `modPanelCPU` |
| [**Karen**](src/modMMU.bas) | Jerarquía de memoria y herramientas del repositorio | `modDevTools`, `modVMem`, `modMMU`, `modMemory`, `modCache`, `modPanelMemory` |
| [**Misael**](src/modDashboard.bas) | Entrada/Salida, software e interfaz | `modUI`, `modDashboard`, `modKeyboard`, `modLCD`, `modIO`, `modAssembler`, `modLoader` |

Tablero Kanban: [GitHub Projects](https://github.com/users/Adriana-HS/projects/4)

---

## Índice

| # | Sección | Responsable | Tarea |
|---|---|---|---|
| 1 | [Descarga y ejecución](#1-descarga-y-ejecución) | Adriana | [#11](https://github.com/Adriana-HS/byte-bakers-simulator/issues/11) |
| 2 | [Arquitectura del CPU](#2-arquitectura-del-cpu) | Adriana | [#10](https://github.com/Adriana-HS/byte-bakers-simulator/issues/10) |
| 3 | [Conjunto de instrucciones (ISA)](#3-conjunto-de-instrucciones-isa) | Adriana | [#10](https://github.com/Adriana-HS/byte-bakers-simulator/issues/10) |
| 4 | [Formato de instrucción](#4-formato-de-instrucción) | Adriana | [#10](https://github.com/Adriana-HS/byte-bakers-simulator/issues/10) |
| 5 | [Buses del sistema y buffers tri-estado](#5-buses-del-sistema-y-buffers-tri-estado) | Adriana | [#10](https://github.com/Adriana-HS/byte-bakers-simulator/issues/10) |
| 6 | [Palabra de control](#6-palabra-de-control) | Adriana | [#10](https://github.com/Adriana-HS/byte-bakers-simulator/issues/10) |
| 7 | [Ciclo de instrucción](#7-ciclo-de-instrucción) | Adriana | [#10](https://github.com/Adriana-HS/byte-bakers-simulator/issues/10) |
| 8 | [Mapa de memoria](#8-mapa-de-memoria) | Karen | [#23](https://github.com/Adriana-HS/byte-bakers-simulator/issues/23) |
| 9 | [Memoria virtual y paginación](#9-memoria-virtual-y-paginación) | Karen | [#23](https://github.com/Adriana-HS/byte-bakers-simulator/issues/23) |
| 10 | [Jerarquía de caché L1I / L1D / L2](#10-jerarquía-de-caché-l1i--l1d--l2) | Karen | [#23](https://github.com/Adriana-HS/byte-bakers-simulator/issues/23) |
| 11 | [Entrada/Salida: teclado y LCD 8x1](#11-entradasalida-teclado-y-lcd-8x1) | Misael | [#33](https://github.com/Adriana-HS/byte-bakers-simulator/issues/33) |
| 12 | [Ensamblador, editor y cargador](#12-ensamblador-editor-y-cargador) | Misael | [#33](https://github.com/Adriana-HS/byte-bakers-simulator/issues/33) |
| 13 | [Manual de usuario](#13-manual-de-usuario) | Adriana | [#127](https://github.com/Adriana-HS/byte-bakers-simulator/issues/127) |
| 14 | [Metodología de trabajo](#14-metodología-de-trabajo) | Misael | [#33](https://github.com/Adriana-HS/byte-bakers-simulator/issues/33) |
| 15 | [Estructura del repositorio](#15-estructura-del-repositorio) | Adriana | [#1](https://github.com/Adriana-HS/byte-bakers-simulator/issues/1) |
| 16 | [Cómo contribuir](#16-cómo-contribuir) | Karen | [#12](https://github.com/Adriana-HS/byte-bakers-simulator/issues/12) |

---

## 1. Descarga y ejecución

**Descarga directa.** [Descargar ByteBakers.xlsm desde main](https://raw.githubusercontent.com/Adriana-HS/byte-bakers-simulator/main/excel/ByteBakers.xlsm). Abre el archivo en **Microsoft Excel de escritorio para Windows** y habilita las macros solo si confías en el archivo. Esta descarga sigue el archivo de la rama `main`. La [release v1.0.0](https://github.com/Adriana-HS/byte-bakers-simulator/releases/tag/v1.0.0) conserva la entrega del Parcial 2.

**Simulador integrado y código fuente.** Las capturas y los recorridos de esta guía muestran la interfaz del final. Para trabajar con los módulos en desarrollo, descarga el [proyecto desde develop](https://github.com/Adriana-HS/byte-bakers-simulator/archive/refs/heads/develop.zip) y extrae la carpeta completa, o clona la rama. Conserva `excel/` junto a `src/` y `programs/` para que las herramientas encuentren los módulos y los ejemplos.

![Captura directa de Simulator con el ciclo, los buses y un LOAD en E2](docs/img/manual-simulator.png)

1. Abre `excel/ByteBakers.xlsm` desde esa carpeta. Usa **Alt + F8** para ejecutar las macros de preparación. Para importar VBA, Excel debe permitir el acceso al modelo de objetos del proyecto VBA. El libro publicado ya incluye sus módulos y se puede usar sin ejecutar `ImportModules`.
2. Ejecuta `ImportModules`, `InstallMemoryHandlers` y `BuildDashboard`, en ese orden. Así se instala la navegación integrada y se conectan los eventos de selección y edición de RAM.
3. Ejecuta `InstallCppEditor` si el libro todavía muestra los botones antiguos de Programs o quieres instalar el editor C++. Esta macro también reconstruye el catálogo actual. `BuildISASheet` actualiza la tabla de consulta de ISA y señales.
4. En **Programs**, elige **Example - Multiply**, pulsa **Open** y después **Compile & Load**. Ve a **Simulator** y pulsa **Run** o **Step**. Al llegar a `HLT`, `DX` y `M[080h]` contienen `23h`, es decir, 35.

Para consultar los cambios de cada versión, abre el [historial](CHANGELOG.md). Consulta [Releases](https://github.com/Adriana-HS/byte-bakers-simulator/releases) para descargar una versión etiquetada.

## 2. Arquitectura del CPU

CPU de **8 bits** con un núcleo y memoria principal compartida para instrucciones y datos. `AX`, `BX`, `CX` y `DX` guardan bytes. `PC` y `MAR` guardan direcciones virtuales de 9 bits, `IR` conserva los dos bytes de la instrucción, `MDR` contiene el byte transferido y `PADDR` la dirección física resuelta. `TA` y `TB` son los operandos temporales de la ALU.

| Elemento | Qué observar |
|---|---|
| Registros y ALU | El resultado se guarda en 8 bits. Por ejemplo, `200 + 100` produce `44` y activa `CF`. |
| `ZF`, `CF`, `SF` | `ZF` indica resultado cero. `CF` registra acarreo en ADD o préstamo en SUB y CMP. `SF` copia el bit 7; la ISA indica qué operaciones conservan `CF`. |
| Unidad de control | La palabra de control elige emisores y receptores y el reloj cuenta los micropasos. |
| Memoria | L1I y L1D están separadas. L2 y RAM se comparten. La MMU traduce la dirección antes de consultar la caché. |

## 3. Conjunto de instrucciones (ISA)

La tabla incluye los **24 opcodes** válidos. `Z`, `C` y `S` indican qué flags se actualizan. La [referencia de ISA](docs/ISA.md) incluye sintaxis, ejemplos ensamblados y los opcodes en binario. La hoja **ISA** se genera desde [modISA.bas](src/modISA.bas).

| Opcode | Mnemónico | Formato | Flags | Operación |
|---|---|---|---|---|
| `0x00` | `NOP` | — | — | Avanza sin modificar registros ni memoria. |
| `0x01` | `MOV` | RI | — | Carga un inmediato. |
| `0x02` | `MOV` | RR | — | Copia el registro fuente. |
| `0x03` | `LOAD` | RM | — | Lee un byte desde una dirección virtual. |
| `0x04` | `STORE` | MR | — | Escribe el registro en una dirección virtual. |
| `0x05` | `ADD` | RR | Z C S | Suma un registro. |
| `0x06` | `ADD` | RI | Z C S | Suma un inmediato. |
| `0x07` | `SUB` | RR | Z C S | Resta un registro. |
| `0x08` | `SUB` | RI | Z C S | Resta un inmediato. |
| `0x09` | `INC` | R | Z S | Incrementa el registro. |
| `0x0A` | `DEC` | R | Z S | Decrementa el registro. |
| `0x0B` | `CMP` | RR | Z C S | Compara con un registro y actualiza FLAGS. |
| `0x0C` | `CMP` | RI | Z C S | Compara con un inmediato y actualiza FLAGS. |
| `0x0D` | `AND` | RR | Z S | Aplica AND bit a bit. |
| `0x0E` | `OR` | RR | Z S | Aplica OR bit a bit. |
| `0x0F` | `XOR` | RR | Z S | Aplica XOR bit a bit. |
| `0x10` | `JMP` | A | — | Salto incondicional. |
| `0x11` | `JZ` | A | — | Salta si ZF = 1. |
| `0x12` | `JNZ` | A | — | Salta si ZF = 0. |
| `0x13` | `JC` | A | — | Salta si CF = 1. |
| `0x14` | `JS` | A | — | Salta si SF = 1. |
| `0x15` | `IN` | RK | — | Lee la cola del teclado. |
| `0x16` | `OUT` | LR | — | Envía un byte al LCD. |
| `0x1F` | `HLT` | — | — | Detiene la ejecución. |

**Operandos.** R = registro, RR = dos registros, RI = registro e inmediato, RM = registro y memoria, MR = memoria y registro, A = dirección, RK = registro y teclado, LR = LCD y registro. `LOAD`, `STORE` y los saltos usan direcciones directas, que también pueden representarse con etiquetas ASM donde corresponda.

## 4. Formato de instrucción

La instrucción tiene dos bytes y el PC avanza una vez por cada byte leído.

```text
Byte 0  [ opcode (7–3) | reg (2–1) | A8 (0) ]
Byte 1  [ operand (7–0) ]
```

- `reg` identifica `AX=0`, `BX=1`, `CX=2` o `DX=3`. En `STORE` y `OUT` es el registro fuente.
- En un formato de dirección, `VA = 256 × A8 + operand`. En RI, `operand` es un inmediato de 0 a 255. En RR, los dos bits bajos de `operand` identifican el registro fuente.
- `LOAD BX, [0x1A5]` usa opcode `03h`, registro `01b` y `A8=1`. El byte alto es `1Bh`, el bajo `A5h` y el IR queda en `1BA5h`.

## 5. Buses del sistema y buffers tri-estado

| Carril | Ancho | Recorrido |
|---|---:|---|
| `INT_ADDR` | 9 bits | PC o campo de dirección del IR → MAR/PC. Transporta direcciones virtuales. |
| `ADDR` | 8 bits | PADDR, a la salida de la MMU → caché, RAM o E/S. La dirección física viaja hacia fuera con LOAD y STORE. |
| `INT_DATA` | 8 bits | Registros, inmediato o resultado de ALU ↔ registros y MDR. |
| `DATA` | 8 bits | Memoria → MDR en LOAD, MDR → memoria en STORE. En E/S conecta KBD/LCD al recorrido de datos. |
| Control | 27 bits + CLK | Habilita emisores, receptores y operaciones de memoria o E/S. |

Los carriles de datos interno y externo visualizan el mismo estado lógico de datos con la selección `Bus.Internal`. Sin emisor el carril queda en **High-Z**. Un emisor puede conducir `00h`, que es un valor válido. La validación detecta dos emisores simultáneos de la misma clase y el botón **Bus collision demo** lo muestra con AX y BX.

En el mapa, el rótulo ámbar de **ADDR** muestra la dirección física, y el coral de **DATA** muestra el byte y el sentido de la transferencia. Sigue las flechas finas del mismo color para identificar el recorrido que se activó en ese micropaso.

```mermaid
flowchart LR
  subgraph CPU["CPU de 8 bits"]
    P["PC / campo de dirección del IR"] -->|"INT_ADDR · 9 bits"| MAR
    R["AX…DX / IR inmediato"] <-->|"INT_DATA · 8 bits"| MDR
    ALU["ALU · TA, TB y FLAGS"] -->|"resultado"| R
  end
  MAR --> MMU
  MMU -->|"ADDR · 8 bits"| Cache["L1I / L1D → L2"]
  Cache <--> RAM["RAM · 256 B"]
  RAM <-->|"páginas de 32 B"| Swap["VMem / swap · 512 B"]
  Cache <-->|"DATA · 8 bits"| MDR
  MMU --> IO["P15 → F7 · E/S sin caché"]
  IO <-->|"DATA · IN / OUT"| R
  IO --- Device["Teclado y LCD"]
```

## 6. Palabra de control

Cada señal ocupa un bit. Si `bᵢ` vale 1 cuando la señal está activa, la palabra es `CW = Σ (bᵢ × 2ⁱ)`, con `i` de 0 a 26. Para comprobar un bit en VBA se usa `(CW And 2^i) <> 0`. CLK es un pulso separado. El [módulo de control](src/modControlWord.bas) genera la tabla mostrada en **ISA**.

| Bit | Señal | Máscara | Acción al activarse |
|---:|---|---|---|
| 0 | `En_PC` | `0x0000001` | PC conduce `INT_ADDR`. |
| 1 | `Ld_PC` | `0x0000002` | Carga PC desde `INT_ADDR`. |
| 2 | `Inc_PC` | `0x0000004` | Incrementa PC en un byte. |
| 3 | `Ld_MAR` | `0x0000008` | Carga MAR desde `INT_ADDR`. |
| 4 | `Ld_MDR` | `0x0000010` | Carga MDR desde el bus de datos. |
| 5 | `En_MDR` | `0x0000020` | MDR conduce el bus de datos. |
| 6 | `Ld_IR` | `0x0000040` | Carga el byte correspondiente del IR. |
| 7 | `En_IR_A` | `0x0000080` | El campo de dirección del IR conduce `INT_ADDR`. |
| 8 | `En_AX` | `0x0000100` | AX conduce datos. |
| 9 | `En_BX` | `0x0000200` | BX conduce datos. |
| 10 | `En_CX` | `0x0000400` | CX conduce datos. |
| 11 | `En_DX` | `0x0000800` | DX conduce datos. |
| 12 | `Ld_AX` | `0x0001000` | Carga AX desde el bus de datos. |
| 13 | `Ld_BX` | `0x0002000` | Carga BX desde el bus de datos. |
| 14 | `Ld_CX` | `0x0004000` | Carga CX desde el bus de datos. |
| 15 | `Ld_DX` | `0x0008000` | Carga DX desde el bus de datos. |
| 16 | `Ld_TA` | `0x0010000` | Carga el operando temporal A de la ALU. |
| 17 | `Ld_TB` | `0x0020000` | Carga el operando temporal B de la ALU. |
| 18 | `En_ALU` | `0x0040000` | La salida de la ALU conduce datos. |
| 19 | `Ld_FLAGS` | `0x0080000` | Actualiza los flags aplicables de la ALU. |
| 20 | `Mem_R` | `0x0100000` | Activa una lectura de memoria. |
| 21 | `Mem_W` | `0x0200000` | Activa una escritura de memoria. |
| 22 | `IO_R` | `0x0400000` | Activa una lectura de E/S. |
| 23 | `IO_W` | `0x0800000` | Activa una escritura de E/S. |
| 24 | `En_KBD` | `0x1000000` | El teclado conduce datos. |
| 25 | `Ld_LCD` | `0x2000000` | El LCD recibe el byte. |
| 26 | `En_IR_D` | `0x4000000` | El campo inmediato del IR conduce datos. |

En **F1**, `En_PC + Ld_MAR` da `0x0000009`. En **E2** de LOAD, `Mem_R + Ld_MDR` da `0x0100010`. En **E3** de `LOAD AX`, `En_MDR + Ld_AX` da `0x0001020`. Compara estas máscaras con **CW** y **Signals** en **Log**.

El validador permite un emisor de datos, un emisor de dirección y una operación externa como máximo por micropaso. Pueden habilitarse varios receptores del mismo valor. Un paso interno puede mantener los buses externos en High-Z.

## 7. Ciclo de instrucción

```mermaid
flowchart LR
  F1["F1 · PC → MAR"] --> F2["F2 · memoria → MDR"]
  F2 --> F3["F3 · byte alto → IR, PC + 1"]
  F3 --> F4["F4 · PC → MAR"]
  F4 --> F5["F5 · memoria → MDR"]
  F5 --> F6["F6 · byte bajo → IR, PC + 1 y DECODE"]
  F6 --> EX["E1…E3 · EXECUTE"]
  EX -->|"si escribe un resultado"| WB["WRITEBACK a registro o STORE a memoria"]
  WB --> F1
  EX -->|"si termina sin escritura"| F1
```

**FETCH** abarca F1–F5 en la interfaz. **DECODE** se completa al final de F6. La lógica de ejecución usa E1–E3 según la instrucción. La pantalla muestra **WRITEBACK** cuando un micropaso carga un registro general y **STORE** cuando escribe memoria. En `CMP` la ALU actualiza FLAGS sin escribir un registro general. La línea activa se obtiene de la dirección capturada al iniciar el fetch, así que un `JNZ` hacia atrás vuelve al texto de destino.

Para seguir `LOAD AX, [0x025]`, observa **E1** (`IR(addr) → MAR`), **E2** (MMU resuelve PADDR, memoria devuelve el byte hacia MDR) y **E3** (`MDR → AX` por `INT_DATA`). **Step** avanza un micropaso y registra en **Log** la operación que acaba de ocurrir.

## 8. Mapa de memoria

| Espacio | Rango | Tamaño | Campos de dirección |
|---|---|---|---|
| Virtual | `000h–1FFh` | 512 B, 16 páginas × 32 B | VPN de 4 bits + desplazamiento de 5 bits |
| Físico | `00h–FFh` | 256 B, 8 marcos × 32 B | PFN de 3 bits + el mismo desplazamiento |

La MMU calcula `VPN = VA \ 32` y `offset = VA Mod 32`. Cuando la entrada está presente, `PA = PFN × 32 + offset`. Por ejemplo, `025h` pertenece a P1, desplazamiento `05h`. Si P1 está en F2, la base física es `40h` y el byte se busca en **`45h`**.

P0–P14 compiten por F0–F6. P15 permanece fija en F7. Esta página de E/S omite la caché y queda reservada en el editor de RAM.

| Dato de E/S | Física | Virtual |
|---|---|---|
| Inicio de cola `KBD_HEAD` | `E0h` | `1E0h` |
| Fin de cola `KBD_TAIL` | `E1h` | `1E1h` |
| Cursor `LCD_CURSOR` | `E2h` | `1E2h` |
| Tamaño ocupado `KBD_COUNT` | `E3h` | `1E3h` |
| Cola del teclado | `F0h–F7h` | `1F0h–1F7h` |
| Ocho caracteres del LCD | `F8h–FFh` | `1F8h–1FFh` |

## 9. Memoria virtual y paginación

**Virtual memory** muestra la tabla de páginas y los bytes de respaldo de `VMem`. **Physical RAM** muestra los bytes residentes en cada marco. Un `STORE` puede dejar `2Bh` en RAM y `00h` en swap mientras la página tiene **Dirty = 1**.

| Campo | Significado |
|---|---|
| `Present` y `PFN` | Indican si la página reside en RAM y en qué marco. |
| `Dirty` | La página residente se escribió desde que se cargó. |
| `Ref` | Se consultó la página desde que se cargó. |
| `LoadedAt` y `LastUse` | El motor usa el reloj de carga para FIFO y el del último acceso para LRU. |
| `Pinned` | Mantiene fija la página de E/S P15. |

```mermaid
flowchart TD
  VA["VA → VPN y offset"] --> P{"¿Página presente?"}
  P -->|"Sí"| PA["PA = PFN × 32 + offset"]
  P -->|"No"| E["Page fault"]
  E --> F{"¿Marco libre?"}
  F -->|"Sí"| LOAD["Copiar 32 bytes de VMem a RAM"]
  F -->|"No"| V["Elegir víctima con FIFO o LRU"]
  V --> D{"¿Dirty?"}
  D -->|"Sí"| SAVE["Guardar 32 bytes de la víctima en swap"]
  D -->|"No"| INV["Invalidar líneas del marco en L1I, L1D y L2"]
  SAVE --> INV
  INV --> LOAD
  LOAD --> TABLE["Actualizar la tabla de páginas"]
  TABLE --> PA
```

Los botones **FIFO** y **LRU** están junto a los marcos en **Simulator → MMU / Memory**. FIFO desaloja la página que entró primero. LRU desaloja la que lleva más tiempo sin usarse. La página P15 queda fuera de ambas políticas. Leer una página cargada refresca su último uso y puede cambiar la víctima bajo LRU.

![Captura de Excel de la tabla virtual después de un desalojo FIFO y la recarga de P7](docs/img/manual-virtual-memory.png)

En esta captura de una prueba de FIFO, P0 quedó ausente y `01Fh` en swap contiene el `2Bh` que se guardó al desalojarla. P7 pasó a **F0** y el acceso `0E5h` se reanudó en `05h`. Para reproducir un recorrido desde el catálogo, elige **Page faults** con FIFO activo y sigue **P5, offset `05h`**. Verás `2Bh` primero en RAM con Dirty, luego en swap y finalmente en `DX` tras la recarga.

## 10. Jerarquía de caché L1I / L1D / L2

Las cachés utilizan la **dirección física**. Cada línea contiene 8 B. Su tag es `PA \ 8` y la posición del byte es `PA Mod 8`.

| Caché | Capacidad | Quién la usa |
|---|---:|---|
| L1I | 8 B, una línea | Fetch de instrucciones. |
| L1D | 8 B, una línea | Lecturas y escrituras de datos. |
| L2 | 32 B, cuatro líneas, asociativa y con reemplazo LRU | Instrucciones y datos comparten este nivel. |

En una lectura se consulta L1, luego L2 si falla L1 y finalmente RAM si falla L2. Si lee RAM, el simulador llena la línea en L2 y L1. En una línea de código alineada y inicialmente vacía, los ocho fetch de cuatro instrucciones seguidas producen un miss y siete hits en L1I.

**STORE** escribe RAM de inmediato (write-through) y actualiza las líneas que ya tuvieran esa dirección en L1D o L2. Si hay miss, la escritura no asigna una línea (no-write-allocate). Las escrituras cuentan para los contadores. El editor de RAM y el desalojo de un marco invalidan las líneas afectadas.

**Cache lines** muestra el contenido de las líneas, tag, base física, último reloj y contadores por nivel. `Hit rate = hits / (hits + misses)`, expresado como porcentaje. El verde marca qué caché sirvió la lectura y el ámbar identifica una recarga o actualización efectiva.

![Captura de Excel con la recarga de L1D y L2 y los contadores por nivel](docs/img/manual-cache.png)

## 11. Entrada/Salida: teclado y LCD 8x1

**Input / Output** abre la cola circular y el LCD dentro de Simulator. Cada tecla agrega un byte ASCII si queda espacio en la cola de ocho posiciones. La cola mantiene punteros de inicio y fin. `IN AX, [KBD]` extrae un byte, lo conduce hacia AX y devuelve cero cuando la cola está vacía. `OUT [LCD], AX` escribe el byte en la posición actual del LCD y avanza el cursor dentro de las ocho celdas.

En **Programs**, abre **Example - Keyboard echo**, pulsa **Compile & Load** y ejecuta en **Simulator**. Ingresa ocho teclas desde el panel. El programa comprueba la cola, muestra cada carácter y termina al completar las ocho posiciones. El ejemplo de regresión usa `BYTEBAKE`. **POP** permite retirar manualmente un byte de la cola y **CLEAR** vaciarla.

## 12. Ensamblador, editor y cargador

**Programs** usa un ensamblador de dos pasadas. Primero calcula las direcciones de etiquetas conforme al formato de dos bytes. Después resuelve operandos y genera el código máquina. Puedes usar comentarios con `;`, etiquetas como `loop:` y constantes decimales o con prefijo `0x`.

![Captura directa de Excel con el ejemplo C++ y el ASM generado por Compile & Load](docs/img/manual-programs.jpg)

| Acción | Qué hace |
|---|---|
| **Open** | Abre un ejemplo del catálogo o un programa guardado en el editor. |
| **New / Save** | Inicia un borrador o guarda el ASM con un nombre. La sobrescritura pide confirmación. Guarda el libro para conservar las entradas al reabrirlo. |
| **Delete saved** | Muestra el nombre del programa guardado y pide confirmación. Los ejemplos de fábrica siguen en el selector. |
| **Compile & Load** | Verifica el fuente, carga a partir de VA `000h` y reinicia el PC cuando todo es válido. Si hay un error, indica la línea y conserva el programa cargado. |

**Modo C++.** Permite un fragmento didáctico `uint8_t` o un `int main()` limitado. En este último caso, **Compile & Load** usa el GCC disponible en Windows y baja el resultado a la ISA del simulador. `gcc.exe` con soporte de C++ debe estar en `PATH`. El ASM queda visible junto al fuente. Por ejemplo, `int a = 9; int c = 46; int b = a + c;` acaba con `CX = 37h` (55). El modo admite negativos en complemento a dos, división entera y fracciones representables en cuartos exactos para `float`. Los errores de sintaxis, rango o precisión bloquean la carga. El catálogo guarda el ASM del editor.

```cpp
int main() {
    int a = 9;
    int c = 46;
    int b = a + c;
}
```

Si usas MSYS2 UCRT64, el libro también busca GCC en `%SystemDrive%\msys64\ucrt64\bin`.

## 13. Manual de usuario

### Simulator

1. Lee la franja superior para ver la instrucción ASM activa, la fase, el reloj y la descripción del micropaso. La fila del código vuelve a la línea correcta después de un salto.
2. Usa **Step**, **Run**, **Pause** y **Reset**. **Reset** reinicia la máquina y el Log. **Demo** anima la secuencia PC → MAR, memoria → MDR y MDR → IR. **Slow**, **Normal**, **Fast** e **Instant** ajustan la animación. **Instant** conserva las flechas y los valores del recorrido en la vista. **Present** usa el mismo mapa a pantalla completa.
3. Usa los accesos **Processor**, **Cache lines**, **Physical RAM**, **Virtual memory** e **Input / Output** para saltar dentro de Simulator. **Programs**, **Log** e **ISA** abren sus hojas. Pulsar un componente muestra su detalle en la cabecera.

### Seguir LOAD, STORE y un acierto de caché

Para observar una lectura fría y otra repetida, pega este programa en **Programs → ASM** y pulsa **Compile & Load**.

```asm
MOV AX, 0x2B
STORE [0x025], AX
LOAD BX, [0x025]
LOAD DX, [0x025]
HLT
```

- En STORE, sigue la dirección virtual hasta la MMU. `ADDR` lleva la dirección física hacia memoria y `DATA` lleva `2Bh` desde MDR. En el primer LOAD, **E2** devuelve el byte en el sentido inverso, hacia MDR, y muestra la recarga ámbar en **Cache lines**. En el segundo LOAD, **L1D** aparece en verde y RAM queda en reposo. Al terminar, `BX` y `DX` contienen `2Bh`.

### Leer, inspeccionar y editar RAM

- En **Virtual memory**, selecciona la etiqueta de una página **Present**, por ejemplo P1. Luego abre **Physical RAM** y localiza su marco. El inspector del byte seleccionado muestra su dirección física y el valor en hex, decimal y binario. En el ejemplo ilustrado, `40h + 05h = 45h`.
- Con la ejecución pausada, escribe un byte hexadecimal como `2B` en el marco seleccionado. El editor actualiza RAM, marca la página Dirty e invalida las líneas del marco. Una fórmula, un valor inválido, un marco sin selección o F7 quedan protegidos. Los bytes de swap y caché se consultan en sus vistas.

![Captura de Excel de los ocho marcos y el byte 2B en F2, desplazamiento 05h](docs/img/manual-memory.png)

<details>
<summary>Selector HEX / DEC / BIN y MISS rojo</summary>

Los libros que incluyen [A-08, PR #149](https://github.com/Adriana-HS/byte-bakers-simulator/pull/149) muestran el selector común **Bytes** en la cabecera y los resultados explícitos `HIT` verde y `MISS` rojo por nivel. Al cambiar de base, RAM, swap y caché muestran `2Bh`, `43` o `00101011` para el mismo byte. Las direcciones y los offsets permanecen hexadecimales. Durante la edición de RAM, introduce `2B`, `43` o `00101011` según la base activa. Un valor inválido conserva el byte anterior y muestra el motivo.

![Captura de A-08 con BIN seleccionado y la edición de 00101011 en RAM](docs/img/manual-memory-formats.jpg)

</details>

### Log e ISA

**Log** registra el reloj, la fase, el micropaso, los registros, los buses, la palabra de control, las señales y los resultados de caché. En la captura, el paso 16 muestra **STORE** y los pasos 25 y 34 muestran **WRITEBACK** a BX y DX. El **FAULT** del paso 16 corresponde al fallo de página que se atendió en el primer acceso a P1. Las filas siguientes y **HALT** muestran que la ejecución continuó.

![Captura de Excel del historial de micropasos y la fase de escritura](docs/img/manual-log.jpg)

**ISA** permite comparar el opcode, el formato, los ciclos y las señales de cada instrucción. La parte inferior de la hoja contiene el desglose de los 27 bits. Para una demostración de contención, pausa la ejecución y usa **FORCE COLLISION** en ISA o **Bus collision demo** en Simulator.

![Captura de Excel de la hoja ISA con los opcodes y formatos](docs/img/manual-isa.jpg)

## 14. Metodología de trabajo

Cada issue de código o documentación tiene una rama `feature/<persona>/<tema>` y un PR hacia `develop`. La integración se hace con **Create a merge commit**. Las releases se preparan en `release/<versión>` y se integran a `main`. `v1.0.0` identifica la entrega del Parcial 2.

El [Kanban del equipo](https://github.com/users/Adriana-HS/projects/4) sigue **Backlog → To Do → In Progress → In Review → Done**. Pasa a **In Review** con el PR vinculado. Para un cambio versionado, **Done** requiere que se integre el cambio. Karen revisa los cambios de Adriana, Misael revisa los de Karen y Adriana revisa los de Misael.

## 15. Estructura del repositorio

| Ruta | Contenido |
|---|---|
| [`src/`](src/) | Módulos y clases VBA del simulador. |
| [`excel/`](excel/) | Libro `ByteBakers.xlsm`. |
| [`programs/`](programs/) | Programas ASM del catálogo. |
| [`docs/ISA.md`](docs/ISA.md) | Referencia de instrucciones y codificación. |
| [`docs/img/`](docs/img/) | Capturas directas de Excel usadas en la guía. |
| [`docs/slides/`](docs/slides/) | Diapositivas de la defensa. Abre `index.html` desde el repositorio descargado. |
| [`cuantica/`](cuantica/README.md) | Demostración con Qiskit y resultados de la práctica cuántica. |
| [`.github/`](.github/) | Plantillas de issues y pull requests. |

## 16. Cómo contribuir

1. Ejecuta `git fetch origin` y crea una rama desde `origin/develop` con `git switch -c feature/<persona>/<módulo>-<tema> origin/develop`.
2. Para cambios de VBA, importa los módulos, compila el proyecto en Excel y prueba el caso de la issue. Ejecuta `ExportModules` para devolver los módulos probados a `src/` y revisa el diff antes de preparar archivos.
3. Incluye solo los archivos de la tarea en el commit. Usa `type(scope): summary (#issue)`. Los cambios de funcionalidad se integran mediante PR. El libro canónico se guarda aparte como parte de una release.
4. Abre un PR hacia `develop` con la [plantilla de GitHub](.github/pull_request_template.md). Incluye pasos de prueba, evidencias, `Issue: #NN` y `Closes #NN`. Vincula la issue en **Development** y solicita la revisión del integrante correspondiente.
