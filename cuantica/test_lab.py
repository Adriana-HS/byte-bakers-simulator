"""Independent readout, statistical and coherence checks for the Bell lab."""

import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import numpy as np
from qiskit import QuantumCircuit

import bell_qiskit as bell
from basis_lab import probabilities


class LabTests(unittest.TestCase):
    def test_registers_and_barrier(self):
        circuit = bell.build_bell_circuit()
        steps = [
            (op.operation.name,
             [circuit.find_bit(q).index for q in op.qubits],
             [circuit.find_bit(c).index for c in op.clbits])
            for op in circuit.data
        ]
        self.assertEqual(steps, [
            ("h", [0], []), ("cx", [0, 1], []), ("barrier", [0, 1], []),
            ("measure", [0], [0]), ("measure", [1], [1]),
        ])

    def test_missing_cnot_fails_the_same_validator(self):
        mutant = QuantumCircuit(2, 2)
        mutant.h(0)
        mutant.barrier()
        mutant.measure([0, 1], [0, 1])
        with self.assertRaisesRegex(RuntimeError, "unequal bits"):
            bell.simulate(mutant)

    def test_same_seed_repeats(self):
        circuit = bell.build_bell_circuit()
        self.assertEqual(bell.simulate(circuit), bell.simulate(circuit))

    def test_exact_two_sided_tails(self):
        self.assertEqual(bell.balance_p_value(512), 1)
        self.assertAlmostEqual(bell.balance_p_value(524), 0.4723, delta=0.001)
        self.assertEqual(bell.balance_p_value(524), bell.balance_p_value(500))
        with self.assertRaisesRegex(RuntimeError, "imbalance"):
            bell.validate({"00": 580, "01": 0, "10": 0, "11": 444})

    def test_invalid_bins(self):
        for counts in ({"00": 512, "11": 512}, {"00": 1024, "11": -1, "01": 1, "10": 0},
                       {"00": 512, "11": 511, "01": 0, "10": 0}):
            with self.subTest(counts=counts), self.assertRaises(RuntimeError):
                bell.validate(counts)

    def test_end_to_end_outputs(self):
        with TemporaryDirectory() as folder:
            with patch("sys.argv", ["bell_qiskit.py", "--output-dir", folder]):
                bell.main()
            path = Path(folder)
            data = json.loads((path / "bell_counts.json").read_text(encoding="utf-8"))
            self.assertEqual(data["shots"], 1024)
            self.assertEqual(data["seed"], 131)
            self.assertEqual(data["bit_order"], "c1 c0")
            for key, n in data["counts"].items():
                self.assertEqual(data["probabilities"][key], n / 1024)
            for name in ["bell_circuit", "bell_histogram"]:
                image = bell.plt.imread(path / (name + ".png"))
                self.assertGreater(image.std(), 0.01)

    def test_dephasing_is_invisible_in_z(self):
        for loss in (0, 0.25, 1):
            np.testing.assert_allclose(probabilities(True, "Z", loss), [.5, 0, 0, .5])
            edge = (2 - loss) / 4
            np.testing.assert_allclose(probabilities(True, "X", loss),
                                       [edge, loss / 4, loss / 4, edge], atol=1e-12)

    def test_disconnected_qubits(self):
        np.testing.assert_allclose(probabilities(False, "Z", 0), [.5, .5, 0, 0])
        np.testing.assert_allclose(probabilities(False, "X", 0), [.5, 0, .5, 0], atol=1e-12)
