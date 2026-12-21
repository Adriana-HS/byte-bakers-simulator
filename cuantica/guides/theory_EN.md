# From amplitudes to correlation

[Español](theory.md) · [Back to the lab](../README_EN.md)

## Why does the sphere have an equator?

A normalized pure state can be written as `cos(θ/2)|0⟩ + exp(iφ) sin(θ/2)|1⟩`. We factor out a global phase because multiplying all amplitudes by the same unit-modulus number preserves every probability. The angles specify the Bloch vector `(sin θ cos φ, sin θ sin φ, cos θ)`. The north pole is |0⟩ and the south pole is |1⟩. The vertical projection gives P(0) = (1 + z)/2.

| State | (x, y, z) | P(0) in Z | P(+) in X |
|---|---|---|---|
| 0 | (0, 0, 1) | 1 | ½ |
| + | (1, 0, 0) | ½ | 1 |
| − | (−1, 0, 0) | ½ | 0 |
| +i | (0, 1, 0) | ½ | ½ |

Every equatorial state gives equally likely Z outcomes. Applying H before readout measures X. The identity `H·S²·H = H·Z·H = X` shows how two phase rotations, invisible in Z readout, flip the output bit after interference. With one T between the two H gates, P(0) = cos²(π/8) ≈ 0.8536.

## Two qubits, four amplitudes

In Qiskit's 00, 01, 10, 11 basis, q₀ is the right digit. Applying H to q₀ acts as I ⊗ H. The tensor product distributes each amplitude of the first factor over all amplitudes of the second. Thus `|0⟩ ⊗ |+⟩` gives (1,1,0,0)/√2. CX swaps positions 01 and 11, leaving (1,0,0,1)/√2.

A product state's coefficient matrix has proportional rows and zero determinant. For Φ⁺ that matrix is I/√2 with determinant ½. This proves entanglement of the **calculated ideal state**.

## The histogram trap

A mixture that randomly prepares 00 or 11 gives the same Z counts. The density matrix of Φ⁺ has two additional entries, ρ₀₀,₁₁ and ρ₁₁,₀₀, both equal to ½. Complete dephasing removes them. After H ⊗ H the branches of Φ⁺ interfere, canceling 01 and 10. Probabilities add in the mixture, leaving four outcomes at ¼ each.

With loss d, the model applies Z to q₀ with probability d/2. Coherence scales by 1−d. In X, P(00) = P(11) = (2−d)/4 and P(01) = P(10) = d/4. This compares known preparations. Matches in a single basis cannot certify entanglement.

Further reading and exercises in [IBM Quantum, single systems](https://quantum.cloud.ibm.com/learning/en/courses/basics-of-quantum-information/single-systems/quantum-information) and [multiple systems](https://quantum.cloud.ibm.com/learning/en/courses/basics-of-quantum-information/multiple-systems/quantum-information).
