# From one qubit to a Bell pair with Qiskit

[Español](README.md)

This experiment prepares the entangled $\lvert\Phi^+\rangle$ state and measures both qubits 1024 times on **AerSimulator**. Python runs the demo on the host CPU, separately from the classical Excel simulator.

[Foundations](guides/theory_EN.md) · [Hardware](guides/hardware_EN.md) · [Protocol and results](guides/protocol_EN.md) · [CPU/QPU architecture](guides/architecture_EN.md)

## 1 · Before measuring

**Prediction.** Prepare two quantum coins by applying H to each qubit. If the first readout is 0, can you predict the second? Try the same question with the Bell circuit in the measurement section.

A pure qubit has state `α|0⟩+β|1⟩` with complex amplitudes and `|α|²+|β|²=1`. The Bloch sphere has 0 and 1 at its poles. Ignoring global phase, `α=cos(θ/2)` and `β=e^{iφ}sin(θ/2)`. Latitude determines the weights and the angle φ around Z gives the relative phase. The + and − states sit opposite each other on the equator.

By the Born rule, the probability of measuring 0 in the Z basis is `|α|²`. After observing 0 the qubit is in |0⟩, so an immediate repeat ideally gives 0 again. Prepare the circuit anew for each shot to sample its distribution. An n-qubit register has 2ⁿ computational basis states. Each readout returns one n-bit string.

## 2 · Making phase visible

Unitary gates are reversible by their adjoints. X swaps amplitudes, H maps (a,b) to (a+b,a−b)/√2 and CNOT applies X to the target in each basis term whose control is 1. S and T multiply the |1⟩ amplitude by i and exp(iπ/4) respectively. Their inverses rotate phase in the opposite direction.

Before reading the last row, predict whether inserting two S gates changes the result of H → H. Each row describes the state **without intermediate measurement**.

| Sequence | Amplitudes (0, 1) | P(0), P(1) |
|---|---|---|
| Start | (1, 0) | 1, 0 |
| H | (1, 1)/√2 | ½, ½ |
| H → S | (1, i)/√2 | ½, ½ |
| H → S → S | (1, −1)/√2 | ½, ½ |
| H → S → S → H | (0, 1) | 0, 1 |

H → H returns 0. With the two S gates, the final H combines terms that cancel at 0 and reinforce at 1. Try X and H → T in [the lab](experiments.py) too.

## 3 · Independence and entanglement

| Preparation from 00 (q₁q₀ order) | P(00) | P(01) | P(10) | P(11) |
|---|---|---|---|---|
| H on both, state ++ | ¼ | ¼ | ¼ | ¼ |
| H on q₀ then CNOT targeting q₁ | ½ | 0 | 0 | ½ |

**Answer.** In ++ each amplitude is ½ and the second bit remains equally likely to be 0 or 1. With the Bell pair, observing 0 on one qubit leaves the other in 0. The Bell state cannot factor into two single-qubit states. A classical 50/50 mixture of 00 and 11 also gives these frequencies in Z. To distinguish these two cases, apply H to both before readout. The Φ+ pair still agrees in the X basis while the mixture gives all four strings equally often.

[Single systems at IBM Quantum](https://quantum.cloud.ibm.com/learning/en/courses/basics-of-quantum-information/single-systems/quantum-information) · [Multiple systems](https://quantum.cloud.ibm.com/learning/en/courses/basics-of-quantum-information/multiple-systems/quantum-information)

## 4 · Verification in Qiskit

### Reproduce on Windows

From the repository root, with Python 3.12 available.

~~~powershell
py -3.12 -m venv "$env:TEMP\bytebakers-bell"
$bellPython = Join-Path $env:TEMP 'bytebakers-bell\Scripts\python.exe'
& $bellPython -m pip install -r .\cuantica\requirements.txt
$env:PYTHONUTF8 = "1"
& $bellPython -B .\cuantica\experiments.py --predict --lang en
& $bellPython -B -m unittest discover -s cuantica -v
& $bellPython -B .\cuantica\bell_qiskit.py --output-dir "$env:TEMP\bytebakers-bell-resultados"
~~~

[Dependencies](requirements.txt) are pinned. [Statevector](https://quantum.cloud.ibm.com/docs/en/api/qiskit/qiskit.quantum_info.Statevector) computes ideal amplitudes at each step. Omit `--predict` to print all six traces at once. [Tests](test_experiments.py) check the predictions, relative phase, wire order and counts. Compare the temporary output to the [archived run](resultados/bell_counts.json). Only omit `--output-dir` if intentionally replacing the archive.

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


```mermaid
flowchart LR
  A["Host CPU"] --> B["Compile"]
  B --> C["Control pulses"]
  C --> D["QPU"]
  D --> E["Readout"]
  E --> F["Classical bits"]
  F --> A
  B --> G["Aer · CPU"]
  G --> F
```

The Excel model fetches instructions from memory and updates registers and flags. Here the host compiles a circuit, repeats it and counts bit strings. A dilution refrigerator suppresses thermal excitations in superconducting processors. Trapped ions use laser cooling and electromagnetic confinement. The local Aer path bypasses physical pulses and readout.

## Watch and check

[V15 · Concepts and hardware](https://www.youtube.com/watch?v=Me0f71icES4) → [V16 · Bell in Qiskit](https://www.youtube.com/watch?v=QkZY3qhhrro) → [Run the circuit](bell_qiskit.py). Use sections 1–3 to practice phase and independence before V16. The December 2026 portal review found automatic Spanish captions only on both videos. Manual ES and EN tracks still need verification.

## 5 · Lab defense · G5 and I5

**The practical deliverable is the Φ⁺ pair.** The six traces are rehearsal exercises. During the opening 15-minute demo, open [the script](bell_qiskit.py), run the command in section 4 and show both PNGs and the JSON. Review V15 (3:15) and V16 (3:24), presented by Karen.

| Evidence | Where to look |
|---|---|
| H, CX, barrier, bit order | `build_bell_circuit()` → [circuit](resultados/bell_circuit.png) |
| Backend, shots, seed | `simulate()` → [counts](resultados/bell_counts.json) |
| Sampling vs ideal | `save_histogram()` → [bars and expected mean](resultados/bell_histogram.png) |

### Why is it reversible?

$$
X=\begin{pmatrix}0&1\\1&0\end{pmatrix},\quad
H=\frac{1}{\sqrt{2}}\begin{pmatrix}1&1\\1&-1\end{pmatrix},\quad
S=\mathrm{diag}(1,i),\quad T=\mathrm{diag}(1,e^{i\pi/4}).
$$

$$
\mathrm{CX}_{0\to1}=
\begin{pmatrix}1&0&0&0\\0&0&0&1\\0&0&1&0\\0&1&0&0\end{pmatrix},
\quad U^\dagger U=I.
$$

In 00, 01, 10, 11 order, CNOT swaps 01 and 11 because q₀ controls q₁. X and CNOT permute basis vectors. The columns of H have unit norm and inner product (1−1)/2 = 0. S and T introduce unit-modulus factors. Thus the adjoint undoes each operation and the norm is preserved. In particular, H² = I and T² = S.

### What does measurement destroy?

In `build_bell_circuit`, H creates the two amplitudes and CX correlates the bits. The barrier keeps the compiler from moving gates across the preparation/readout boundary. When reading q₀, the projector for outcome 0 retains |00⟩/√2 with squared norm ½. Normalizing gives |00⟩. Outcome 1 leaves |11⟩. Measurement destroys coherence between the branches even though the recorded bit can be read again. Each qubit has reduced density matrix I/2 even as the pair occupies a pure state.

In `simulate`, the seed makes sampling repeatable. The standard deviation of the 00 count is √(1024 × ½ × ½) = 16. The observed excess of 12 is 0.75 standard deviations. `save_histogram` keeps both zero bins visible. **Live change** in a scratch copy, insert `circuit.x(1)` before the barrier. Only 01 and 10 now occur. The Φ⁺ validator should fail. Explain why before adapting the checks to Ψ⁺.

### What limits the physical machine?

In Von Neumann execution, the PC selects instructions in memory shared with data. In a hybrid system the host CPU compiles a circuit and schedules the controller. For a transmon, calibrated microwave pulses drive the state and the resonator readout is amplified, digitized and classified into a bit. The CPU receives classical results. Aer replaces this physical chain with numerical computation.

The cold stage of the dilution refrigerator operates in the reference range of **10–15 mK**. Ion traps confine charged atoms and can laser-cool their motion. The transmon range is platform-specific. Every cable reaching the cold stage adds heat. [Control electronics at 4 K](https://research.ibm.com/publications/superconducting-qubits-principles-controlreadout-architectures-and-cryoelectronic-solutions) could reduce wiring but also dissipate power. [A modular cooling example](https://newsroom.ibm.com/2026-08-19-ibm-connects-its-first-modular-cryogenic-systems-in-milestone-toward-fault-tolerant-quantum-computing) illustrates the scaling challenge.

In a simple exponential model, excited-state population decays as exp(−t/T₁) and coherence as exp(−t/T₂). Pure dephasing can leave perfect matches in the Z histogram even as X interference fades. The ideal histogram alone cannot measure hardware quality.
