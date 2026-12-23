"""Build independent Qiskit references for the browser after the quantum PR is available."""
import argparse
import json
from pathlib import Path
import sys

from qiskit import QuantumCircuit
from qiskit.quantum_info import Pauli, Statevector

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "cuantica"))
from basis_lab import probabilities


def cases():
    for cx in (False, True):
        for basis in ("Z", "X"):
            for i in range(21):
                args = [cx, basis, i / 20]
                yield dict(kind="pair", args=args, expected=probabilities(*args))

    from math import radians

    for theta in (0, 35, 90, 125, 180):
        for phi in (0, 45, 90, 170, 270, 345):
            for gate in "XHST":
                circuit = QuantumCircuit(1)
                circuit.ry(radians(theta), 0)
                circuit.rz(radians(phi), 0)
                getattr(circuit, gate.lower())(0)
                state = Statevector.from_instruction(circuit)
                xyz = [float(state.expectation_value(Pauli(axis)).real) for axis in "XYZ"]
                yield dict(kind="vector", args=[gate, theta, phi], expected=xyz)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    args.output.write_text(json.dumps(list(cases())), encoding="utf-8")
