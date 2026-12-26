# From the Byte Bakers PC to a QPU

[Español](architecture.md) · [Back to the lab](../README_EN.md)

## Two execution paths

| Stage | ADD AX, 1 in the Excel CPU | Prepare and measure Φ⁺ |
|---|---|---|
| Description | Two bytes 30h and 01h in memory | A Python program builds a circuit |
| Preparation | PC points to the first byte | The host maps gates and their order to the backend |
| Execution | Six fetch pulses, then AX → TA, immediate → TB and ALU → AX | On hardware a controller schedules physical pulses on initialized qubits |
| Output | AX = 00h and CF = 1 when AX starts at FFh | Readout returns two bits per shot. The host counts strings |
| Repetition | ADD is deterministic for the same initial state | Each shot prepares the state again and samples one outcome |

The [control unit](../../src/modControlUnit.bas) updates PC and IR. The host program counter remains active while running Python. That PC does not iterate over quantum amplitudes. A hardware controller can have its own classical instructions, loops and decisions conditioned on measurements.

## Where simulation ends

**Local path.** Python → logical circuit → transpilation for Aer → numerical evolution on the CPU → sampling → counts. Pulses in the Excel interface represent teaching micro-operations. They do not specify physical quantum gate times.

**Physical path.** Python → transpilation to device gates and connectivity → sequencer → calibrated pulses → QPU → analog signal → digital discrimination → counts. A logical CNOT may require multiple physical operations. When switching devices, check the mapping between logical qubits, physical qubits and classical bits.

## Defense exercise

If a physical run produces 01, is the program broken? First check the ideal circuit, bit mapping and measurement basis. Then compare preparation, gate and readout errors with calibration data. The rule rejecting every 01 in an ideal run needs adjustment on a physical QPU.

The [Qiskit transpilation guide](https://quantum.cloud.ibm.com/docs/en/guides/transpile) explains backend constraints. Compare the local path with the [Aer guide](https://quantum.cloud.ibm.com/docs/en/qiskit/simulate-with-qiskit-aer).
