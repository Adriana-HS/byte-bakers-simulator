# From pulse to readout

[Español](hardware.md) · [Back to the lab](../README_EN.md)

## Five design questions

[DiVincenzo's criteria](https://arxiv.org/abs/quant-ph/0002077) compare platforms by function. This circuit needs two addressable qubits, a known initialization, coherence during gate execution, sufficiently general operations and individual readout. Scaling the register also depends on how well we can select one qubit without disturbing its neighbor.

| Decision | Transmon | Trapped ion |
|---|---|---|
| Encoding | Two levels of a nonlinear superconducting circuit | Two internal levels of an ion |
| Preparation | Dilution cooling and active reset if needed | Motional cooling and optical pumping |
| Control | Microwaves and coupling between circuits | Optical or microwave pulses, shared motional modes |
| Readout | Discriminate resonator response | Discriminate states by fluorescence |
| Scaling challenge | Wiring, dissipation, stray coupling | Addressing, optical stability, collective modes |

In the [transmon proposed by Koch and colleagues](https://arxiv.org/abs/cond-mat/0703002), increasing the Josephson-to-charging energy ratio lowers sensitivity to charge fluctuations. Unequal transition spacings still allow a pulse to target the two levels of interest. Excessively short pulses can drive leakage into higher levels. For [trapped ions](https://www.nist.gov/programs-projects/quantum-computing-trapped-ions), cooling the motion helps control the interaction that entangles the ions.

## What the refrigerator cools

The mixing chamber at 10–15 mK suppresses thermal excitation. For an ideal two-level example with a 5 GHz transition, hf/k ≈ 0.24 K. At 15 mK the population ratio exp(−hf/kT) is about 10⁻⁷. This equilibrium estimate can underestimate excitation from stray radiation and external signals. Input lines need attenuation and thermal anchoring. Output signals need low-noise amplification. Bringing [control electronics to 4 K](https://research.ibm.com/publications/superconducting-qubits-principles-controlreadout-architectures-and-cryoelectronic-solutions) reduces long connections while consuming cooling power.

## Did we lose energy or phase?

Under exponential relaxation, prepare 1, wait t and read Z to estimate T₁. For T₂, prepare a superposition and convert phase to population with another rotation. An echo suppresses some slow fluctuations. Identify whether the reported value is echo T₂ or Ramsey T₂*.

In the [independent rate model](https://qiskit-community.github.io/qiskit-experiments/manuals/characterization/tphi.html), 1/T₂ = 1/(2T₁) + 1/Tφ. If T₁ = 60 μs and Tφ = 120 μs, then T₂ = 60 μs. After 6 μs about 90.5% of the initial coherence remains. The lab slider isolates one mechanism and omits relaxation.

## What scaling involves

The [surface code experiment](https://www.nature.com/articles/s41586-024-08449-y) studies how logical error decreases with increasing code distance under sufficiently low noise. It requires repeated detection cycles and classical processing of outcomes. The 1,024 independent Bell preparations here do not implement error correction.
