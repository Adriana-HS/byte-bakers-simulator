"""Run from the repository root with python -B -m unittest discover -s cuantica."""

import json
import unittest
from math import sqrt
from pathlib import Path

import numpy as np
from qiskit.circuit.library import CXGate, HGate, SGate, TGate, XGate
from qiskit.quantum_info import Operator, Statevector, partial_trace

from bell_qiskit import SHOTS, build_bell_circuit, simulate
from experiments import circuits, trace


class LessonTests(unittest.TestCase):
    def test_predictions(self):
        expected = {
            "X": [0, 1], "HH": [1, 0], "HSSH": [0, 1],
            "HT": [1 / sqrt(2), (1 + 1j) / 2],
            "++": [0.5] * 4, "Bell": [1 / sqrt(2), 0, 0, 1 / sqrt(2)],
        }
        for name, circuit in circuits():
            with self.subTest(name=name):
                steps = list(trace(circuit))
                self.assertTrue(all(state.is_valid() for _, state in steps))
                final = steps[-1][1]
                self.assertTrue(final.equiv(Statevector.from_instruction(circuit)))
                np.testing.assert_allclose(final.data, expected.pop(name), atol=1e-12)
        self.assertFalse(expected)

    def test_phase_before_interference(self):
        states = [s for _, s in trace(dict(circuits())["HSSH"])]
        for state, phase in zip(states[1:4], [1, 1j, -1]):
            np.testing.assert_allclose(state.probabilities(), [0.5, 0.5])
            self.assertAlmostEqual(state.data[1] / state.data[0], phase)

    def test_bell_wire_order(self):
        steps = list(trace(dict(circuits())["Bell"]))
        self.assertEqual(steps[1][0], "H(0)")
        np.testing.assert_allclose(steps[1][1].probabilities(), [0.5, 0.5, 0, 0])
        self.assertEqual(steps[2][0], "CX(0,1)")

    def test_archived_and_fresh_shots(self):
        path = Path(__file__).parent / "resultados" / "bell_counts.json"
        archive = json.loads(path.read_text(encoding="utf-8"))
        self.assertEqual(SHOTS, 1024)
        self.assertEqual(archive["shots"], SHOTS)
        for counts in (archive["counts"], simulate(build_bell_circuit())):
            self.assertEqual(sum(counts.values()), SHOTS)
            self.assertEqual(counts["01"] + counts["10"], 0)
            self.assertAlmostEqual(counts["00"] / SHOTS, 0.5, delta=0.10)


    def test_gate_matrices_and_wire_order(self):
        for gate in (XGate(), HGate(), SGate(), TGate(), CXGate()):
            with self.subTest(gate=gate.name):
                matrix = Operator(gate).data
                np.testing.assert_allclose(
                    matrix.conj().T @ matrix, np.eye(len(matrix)), atol=1e-12
                )
        np.testing.assert_array_equal(Operator(CXGate()).data, np.eye(4)[[0, 3, 2, 1]])

    def test_bell_marginals_and_live_change(self):
        circuit = dict(circuits())["Bell"]
        state = Statevector.from_instruction(circuit)
        for wire in (0, 1):
            np.testing.assert_allclose(partial_trace(state, [wire]).data, np.eye(2) / 2)
        circuit.x(1)
        changed = Statevector.from_instruction(circuit)
        np.testing.assert_allclose(changed.probabilities(), [0, 0.5, 0.5, 0])
