"""Trace ideal states before measurement. Run with --predict to pause at each puzzle."""

import argparse

from qiskit import QuantumCircuit
from qiskit.quantum_info import Statevector

from bell_qiskit import build_bell_circuit


def circuits():
    """Yield (name, circuit) pairs in the order used by both guides."""
    for gates in ("x", "hh", "hssh", "ht"):
        circuit = QuantumCircuit(1)
        for gate in gates:
            getattr(circuit, gate)(0)
        yield gates.upper(), circuit

    independent = QuantumCircuit(2)
    independent.h([0, 1])
    yield "++", independent
    yield "Bell", build_bell_circuit().remove_final_measurements(inplace=False)


def trace(circuit):
    """Yield the initial state and each unitary step in Qiskit bit order."""
    state = Statevector.from_int(0, 2 ** circuit.num_qubits)
    yield "start", state
    for step in circuit.data:
        if step.operation.name == "barrier":
            continue
        wires = [circuit.find_bit(q).index for q in step.qubits]
        state = state.evolve(step.operation, qargs=wires)
        label = step.operation.name.upper() + "(" + ",".join(map(str, wires)) + ")"
        yield label, state


def show(label, state):
    print(f"  {label:9}", end="")
    for i, (amp, prob) in enumerate(zip(state.data, state.probabilities())):
        print(f"  |{i:0{state.num_qubits}b}> {amp:+.3f} ({prob:.1%})", end="")
    print()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--predict", action="store_true")
    parser.add_argument("--lang", choices=["en", "es"], default="en")
    args = parser.parse_args()
    spanish = args.lang == "es"
    print("Estado / amplitud (probabilidad)" if spanish else "State / amplitude (probability)")
    for name, circuit in circuits():
        print(f"\n{name}")
        print(circuit.draw(output="text", fold=-1))
        if args.predict:
            input("Predice las probabilidades y pulsa Enter. " if spanish
                  else "Predict the probabilities, then press Enter. ")
        for label, state in trace(circuit):
            show(label, state)


if __name__ == "__main__":
    main()
