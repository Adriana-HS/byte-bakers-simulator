"""Compare Z and X readout with tunable loss of phase coherence, without sampling."""

import argparse
import json

from qiskit import QuantumCircuit
from qiskit.quantum_info import DensityMatrix


def probabilities(cnot: bool, basis: str, loss: float) -> list[float]:
    """Return exact probabilities in q1 q0 order. Loss is the fraction fully dephased."""
    if not 0 <= loss <= 1 or basis not in ("X", "Z"):
        raise ValueError("Choose X or Z and a loss in [0, 1].")
    circuit = QuantumCircuit(2)
    circuit.h(0)
    if cnot:
        circuit.cx(0, 1)
    state = DensityMatrix.from_instruction(circuit)
    # Applying Z on q0 with probability loss/2 multiplies its coherence by 1-loss.
    flip = QuantumCircuit(2)
    flip.z(0)
    mixed = DensityMatrix((1 - loss / 2) * state.data + (loss / 2) * state.evolve(flip).data)
    if basis == "X":
        rotate = QuantumCircuit(2)
        rotate.h([0, 1])
        mixed = mixed.evolve(rotate)
    return [round(float(value), 14) for value in mixed.probabilities()]


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--loss", type=float, default=0, help="0 = coherent, 1 = fully dephased")
    args = parser.parse_args()
    print(json.dumps([
        dict(cnot=cnot, basis=basis, loss=args.loss, p_00_01_10_11=probabilities(cnot, basis, args.loss))
        for cnot in (False, True) for basis in ("Z", "X")
    ], indent=2))
