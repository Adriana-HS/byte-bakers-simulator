# De un qubit al par de Bell con Qiskit

[English](README_EN.md)

Este experimento prepara el estado entrelazado $\lvert\Phi^+\rangle$ y mide ambos qubits 1024 veces en **AerSimulator**. Python ejecuta la demo en la CPU del equipo, por separado del simulador clásico de Excel.

## 1 · Antes de medir

**Predicción.** Prepará dos monedas cuánticas con una puerta H en cada qubit. Si la primera lectura da 0, ¿podés anticipar la segunda? Volvé a preguntártelo con el circuito de Bell de la sección de medición.

Un qubit puro tiene estado `α|0⟩+β|1⟩` con amplitudes complejas y `|α|²+|β|²=1`. En la esfera de Bloch los polos representan 0 y 1. Ignorando la fase global, `α=cos(θ/2)` y `β=e^{iφ}sin(θ/2)`. La latitud determina los pesos y el ángulo φ alrededor del eje Z indica la fase relativa. Los estados + y − quedan en extremos opuestos del ecuador.

Por la regla de Born, medir en la base Z da 0 con probabilidad `|α|²`. Si sale 0, el qubit queda en |0⟩ y la misma medición inmediata vuelve a dar 0 en condiciones ideales. Para muestrear la distribución hay que volver a preparar el circuito en cada intento. Con n qubits hay 2ⁿ estados de la base computacional y cada lectura devuelve una sola cadena de n bits.

## 2 · Una fase que se vuelve visible

Las puertas unitarias son reversibles por su adjunta. X intercambia las amplitudes, H transforma (a,b) en (a+b,a−b)/√2 y CNOT aplica X al objetivo si el control vale 1 en el término de la base. S y T multiplican la amplitud de |1⟩ por i y por exp(iπ/4), respectivamente. Sus inversas giran la fase en sentido contrario.

Antes de mirar la última fila, predecí si dos S cambian el resultado de H → H. Cada fila describe el estado que habría **sin medir** entre puertas.

| Desde | Amplitudes (0, 1) | P(0), P(1) |
|---|---|---|
| Inicio | (1, 0) | 1, 0 |
| H | (1, 1)/√2 | ½, ½ |
| H → S | (1, i)/√2 | ½, ½ |
| H → S → S | (1, −1)/√2 | ½, ½ |
| H → S → S → H | (0, 1) | 0, 1 |

H → H devuelve 0. Al añadir las dos S, la última H suma términos que se cancelan en 0 y se refuerzan en 1. Probá también X y H → T en [el laboratorio](experiments.py).

## 3 · Independencia y entrelazamiento

| Preparación desde 00 (orden q₁q₀) | P(00) | P(01) | P(10) | P(11) |
|---|---|---|---|---|
| H en ambos, estado ++ | ¼ | ¼ | ¼ | ¼ |
| H en q₀ y CNOT hacia q₁ | ½ | 0 | 0 | ½ |

**Respuesta.** En ++ cada amplitud vale ½ y la segunda lectura sigue siendo equiprobable. En Bell, medir 0 en un qubit deja al otro en 0. El vector de Bell no puede factorizarse en dos estados individuales. Una mezcla clásica 50/50 de 00 y 11 también produciría esas frecuencias en Z. Para distinguir estos dos casos, aplicá H a ambos antes de leer. El par Φ+ conserva las coincidencias en la base X y la mezcla da las cuatro cadenas con igual probabilidad.

[Un qubit en IBM Quantum](https://quantum.cloud.ibm.com/learning/en/courses/basics-of-quantum-information/single-systems/quantum-information) · [Sistemas compuestos](https://quantum.cloud.ibm.com/learning/en/courses/basics-of-quantum-information/multiple-systems/quantum-information)

## 4 · Comprobación en Qiskit

### Reproducir en Windows

Desde la raíz del repositorio, con Python 3.12 disponible.

~~~powershell
py -3.12 -m venv "$env:TEMP\bytebakers-bell"
$bellPython = Join-Path $env:TEMP 'bytebakers-bell\Scripts\python.exe'
& $bellPython -m pip install -r .\cuantica\requirements.txt
$env:PYTHONUTF8 = "1"
& $bellPython -B .\cuantica\experiments.py --predict --lang es
& $bellPython -B -m unittest discover -s cuantica -v
& $bellPython -B .\cuantica\bell_qiskit.py --output-dir "$env:TEMP\bytebakers-bell-resultados"
~~~

Las [dependencias](requirements.txt) tienen versiones fijadas. [Statevector](https://quantum.cloud.ibm.com/docs/en/api/qiskit/qiskit.quantum_info.Statevector) calcula amplitudes ideales paso a paso. Quitá `--predict` para ver las seis trazas juntas. Las [pruebas](test_experiments.py) verifican predicciones, fase relativa, orden de bits y conteos. Compará la salida temporal con el [registro original](resultados/bell_counts.json). Omití `--output-dir` solo para sustituir el registro intencionalmente.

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


```mermaid
flowchart LR
  A["Host CPU"] --> B["Compilación"]
  B --> C["Pulsos de control"]
  C --> D["QPU"]
  D --> E["Lectura"]
  E --> F["Bits clásicos"]
  F --> A
  B --> G["Aer · CPU"]
  G --> F
```

El modelo de Excel busca instrucciones en memoria y actualiza registros y banderas. Aquí el host compila un circuito, lo repite y cuenta cadenas de bits. Un refrigerador de dilución reduce las excitaciones térmicas en procesadores superconductores. Los iones atrapados usan enfriamiento láser y confinamiento electromagnético. La ruta local de Aer evita los pulsos y la lectura físicos.

## Mirar y comprobar

[V15 · Conceptos y hardware](https://www.youtube.com/watch?v=Me0f71icES4) → [V16 · Bell en Qiskit](https://www.youtube.com/watch?v=QkZY3qhhrro) → [Ejecutar el circuito](bell_qiskit.py). Practicá fase e independencia en las secciones 1–3 antes de V16. En la revisión de diciembre de 2026 solo se encontraron subtítulos automáticos en español en ambos videos. Falta verificar pistas manuales ES y EN.
