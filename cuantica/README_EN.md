# Bell state with Qiskit

[Español](README.md)

This experiment prepares the entangled $\lvert\Phi^+\rangle$ state and measures both qubits 1024 times on **AerSimulator**. Python runs the demo on the host CPU, separately from the classical Excel simulator.

## Reproduce on Windows

From the repository root, with Python 3.12 available.

~~~powershell
py -3.12 -m venv "$env:TEMP\bytebakers-bell"
$bellPython = Join-Path $env:TEMP 'bytebakers-bell\Scripts\python.exe'
& $bellPython -m pip install -r .\cuantica\requirements.txt
& $bellPython -B .\cuantica\bell_qiskit.py
~~~

[requirements.txt](requirements.txt) pins the direct dependencies. [bell_counts.json](resultados/bell_counts.json) records the versions for this run, the seed, and the results. The script uses seed **131** and saves the circuit, histogram, and counts to `cuantica/resultados/`. To rehearse in a separate directory, add `--output-dir "$env:TEMP\bytebakers-bell-resultados"` to the last command.

## Preparation and measurement

Each qubit $q_i$ is measured into bit $c_i$. Qiskit displays the bits in $c_1c_0$ order. The state labels use the same order, $q_1q_0$.

$$
H=\frac{1}{\sqrt{2}}\begin{pmatrix}1&1\\1&-1\end{pmatrix},
\qquad
\lvert00\rangle
\xrightarrow{H(q_0)}
\frac{\lvert00\rangle+\lvert01\rangle}{\sqrt{2}}
\xrightarrow{\mathrm{CNOT}(q_0,q_1)}
\frac{\lvert00\rangle+\lvert11\rangle}{\sqrt{2}}.
$$

CNOT leaves $q_0$ (the control) unchanged and flips $q_1$ (the target) only when the control is 1. A barrier separates preparation from readout. A measurement in the computational basis yields each outcome with probability equal to the squared magnitude of its amplitude. Ideally, $P(00)=P(11)=1/2$ and $P(01)=P(10)=0$. [IBM Quantum Bell example](https://quantum.cloud.ibm.com/docs/en/guides/quick-start)

![Bell circuit with H, CNOT, a barrier, and two measurements](resultados/bell_circuit.png)

## Result

With seed 131, the run returned **524 `00` measurements** (51.17%) and **500 `11` measurements** (48.83%). Outcomes `01` and `10` had zero counts. The difference from an exact 512/512 split comes from sampling.

![Histogram of the 1024 measurements for 00, 01, 10, and 11](resultados/bell_histogram.png)

## From classical host to quantum hardware

- **Transmons.** Superconducting circuits with Josephson junctions. They operate at cryogenic temperatures and use electromagnetic signals, typically microwaves, for control and readout. [IBM Research control and readout architectures](https://research.ibm.com/publications/superconducting-qubits-principles-controlreadout-architectures-and-cryoelectronic-solutions)
- **Trapped ions.** Electromagnetic fields confine charged atoms. Internal states encode the qubit, and lasers can control and read those states. [NIST quantum computing with trapped ions](https://www.nist.gov/programs-projects/quantum-computing-trapped-ions)
- **Decoherence.** Interaction with the environment degrades a quantum state. $T_1$ describes energy relaxation from $\lvert1\rangle$ toward $\lvert0\rangle$. $T_2$ describes loss of phase coherence and includes both relaxation and dephasing. [IBM Quantum qubit properties](https://quantum.cloud.ibm.com/docs/en/ibm-quantum-compute/qpu-information)
- **Host CPU and QPU.** In a hardware run, the classical host prepares and compiles the circuit, coordinates submission, and processes the results. Control electronics apply operations to the QPU, and readout electronics convert the measured signal into classical bits. Here AerSimulator runs the ideal model on the local host. [Simulation with Qiskit Aer](https://quantum.cloud.ibm.com/docs/en/qiskit/simulate-with-qiskit-aer)
