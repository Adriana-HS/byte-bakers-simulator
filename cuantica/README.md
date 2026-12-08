# Estado de Bell con Qiskit

[English](README_EN.md)

Este experimento prepara el estado entrelazado $\lvert\Phi^+\rangle$ y mide ambos qubits 1024 veces en **AerSimulator**. Python ejecuta la demo en la CPU del equipo, por separado del simulador clásico de Excel.

## Reproducir en Windows

Desde la raíz del repositorio, con Python 3.12 disponible.

~~~powershell
py -3.12 -m venv "$env:TEMP\bytebakers-bell"
$bellPython = Join-Path $env:TEMP 'bytebakers-bell\Scripts\python.exe'
& $bellPython -m pip install -r .\cuantica\requirements.txt
& $bellPython -B .\cuantica\bell_qiskit.py
~~~

[requirements.txt](requirements.txt) fija las dependencias directas. [bell_counts.json](resultados/bell_counts.json) registra las versiones de esta ejecución, la semilla y los resultados. El script usa la semilla **131** y guarda el circuito, el histograma y los conteos en `cuantica/resultados/`. Para ensayar en otra carpeta, añade `--output-dir "$env:TEMP\bytebakers-bell-resultados"` al último comando.

## Preparación y medición

Cada qubit $q_i$ se mide en el bit $c_i$. Qiskit muestra los bits en el orden $c_1c_0$. Escribimos los estados en el mismo orden, $q_1q_0$.

$$
H=\frac{1}{\sqrt{2}}\begin{pmatrix}1&1\\1&-1\end{pmatrix},
\qquad
\lvert00\rangle
\xrightarrow{H(q_0)}
\frac{\lvert00\rangle+\lvert01\rangle}{\sqrt{2}}
\xrightarrow{\mathrm{CNOT}(q_0,q_1)}
\frac{\lvert00\rangle+\lvert11\rangle}{\sqrt{2}}.
$$

CNOT conserva $q_0$ (control) e invierte $q_1$ (objetivo) solo cuando el control vale 1. La barrera separa la preparación de la lectura. Al medir en la base computacional, el módulo al cuadrado de cada amplitud da la probabilidad del resultado. Idealmente, $P(00)=P(11)=1/2$ y $P(01)=P(10)=0$. [Ejemplo de Bell de IBM Quantum](https://quantum.cloud.ibm.com/docs/en/guides/quick-start)

![Circuito de Bell con H, CNOT, barrera y dos mediciones](resultados/bell_circuit.png)

## Resultado

Con la semilla 131, se obtuvieron **524 mediciones `00`** (51.17%) y **500 mediciones `11`** (48.83%). Los resultados `01` y `10` tuvieron cero apariciones. La diferencia respecto al reparto exacto 512/512 se debe al muestreo.

![Histograma de las 1024 mediciones para 00, 01, 10 y 11](resultados/bell_histogram.png)

## Del host clásico al hardware cuántico

- **Transmones.** Circuitos superconductores con uniones Josephson. Operan a temperaturas criogénicas y usan señales electromagnéticas, típicamente microondas, para control y lectura. [Arquitecturas de control y lectura de IBM Research](https://research.ibm.com/publications/superconducting-qubits-principles-controlreadout-architectures-and-cryoelectronic-solutions)
- **Iones atrapados.** Átomos cargados confinados por campos electromagnéticos. Sus estados internos codifican el qubit y se pueden controlar y leer mediante láseres. [Computación cuántica con iones atrapados, NIST](https://www.nist.gov/programs-projects/quantum-computing-trapped-ions)
- **Decoherencia.** La interacción con el entorno degrada el estado cuántico. $T_1$ caracteriza la relajación de energía de $\lvert1\rangle$ hacia $\lvert0\rangle$. $T_2$ caracteriza la pérdida de coherencia de fase y recoge efectos tanto de relajación como de desfasamiento. [Propiedades de qubits de IBM Quantum](https://quantum.cloud.ibm.com/docs/en/ibm-quantum-compute/qpu-information)
- **CPU host y QPU.** En hardware, el host clásico prepara y compila el circuito, coordina su envío y procesa los resultados. La electrónica de control aplica operaciones a la QPU y la de lectura convierte la señal medida en bits clásicos. Aquí AerSimulator ejecuta el modelo ideal en el host local. [Simulación con Qiskit Aer](https://quantum.cloud.ibm.com/docs/en/qiskit/simulate-with-qiskit-aer)
