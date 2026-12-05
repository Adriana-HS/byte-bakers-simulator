"""Prepare and measure a Bell pair on the local Qiskit Aer simulator."""

import argparse
import json
from importlib.metadata import version
from pathlib import Path
from platform import python_version

import matplotlib

matplotlib.use("Agg")  # Generate figures without opening a window.

from matplotlib import pyplot as plt
from qiskit import QuantumCircuit, transpile
from qiskit_aer import AerSimulator

SHOTS = 1024
SEED = 131
OUTCOMES = ("00", "01", "10", "11")
PACKAGES = ("qiskit", "qiskit-aer", "matplotlib", "pylatexenc")


def build_bell_circuit() -> QuantumCircuit:
    """Prepare |Phi+> and measure each qubit into its corresponding bit."""
    circuit = QuantumCircuit(2, 2, name="Bell state")
    circuit.h(0)
    circuit.cx(0, 1)
    circuit.barrier()
    circuit.measure([0, 1], [0, 1])
    return circuit


def simulate(circuit: QuantumCircuit) -> dict[str, int]:
    """Return all four outcomes and check the expected ideal distribution."""
    simulator = AerSimulator(method="statevector", max_parallel_threads=1)
    compiled = transpile(circuit, simulator, seed_transpiler=SEED)
    result = simulator.run(compiled, shots=SHOTS, seed_simulator=SEED).result()
    measured = result.get_counts()
    counts = {outcome: measured.get(outcome, 0) for outcome in OUTCOMES}

    if sum(measured.values()) != SHOTS or sum(counts.values()) != SHOTS:
        raise RuntimeError(f"Expected {SHOTS} two-bit outcomes, got {measured}.")
    if counts["01"] or counts["10"]:
        raise RuntimeError(f"The ideal Bell pair produced unequal bits: {counts}.")
    if abs(counts["00"] / SHOTS - 0.5) > 0.10:
        raise RuntimeError(f"The Bell outcomes are not approximately balanced: {counts}.")
    return counts


def save_histogram(counts: dict[str, int], path: Path) -> None:
    """Plot every outcome, including those with a zero count."""
    figure, ax = plt.subplots(figsize=(7.2, 4.4), layout="constrained")
    bars = ax.bar(OUTCOMES, [counts[outcome] for outcome in OUTCOMES],
                  width=0.58, color="#C14727", edgecolor="#852C16")
    ax.bar_label(bars, padding=5, color="#1F2937", fontweight="bold")
    ax.axhline(SHOTS / 2, color="#4B5563", linestyle="--", linewidth=1.2,
               label="Ideal mean for 00 and 11")
    ax.set(title=f"Bell-state measurements | {SHOTS} shots",
           xlabel="Measured bits (c1 c0)", ylabel="Counts", ylim=(0, max(counts.values()) + 115))
    ax.legend(loc="upper center", frameon=False)
    ax.spines[["top", "right"]].set_visible(False)
    figure.savefig(path, dpi=160, facecolor="white")
    plt.close(figure)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", type=Path,
                        default=Path(__file__).resolve().parent / "resultados")
    args = parser.parse_args()

    circuit = build_bell_circuit()
    counts = simulate(circuit)
    args.output_dir.mkdir(parents=True, exist_ok=True)
    metadata = {
        "backend": "AerSimulator (ideal statevector)",
        "shots": SHOTS,
        "seed": SEED,
        "bit_order": "c1 c0",
        "counts": counts,
        "probabilities": {outcome: count / SHOTS for outcome, count in counts.items()},
        "python": python_version(),
        "packages": {package: version(package) for package in PACKAGES},
    }
    (args.output_dir / "bell_counts.json").write_text(
        json.dumps(metadata, indent=2) + "\n", encoding="utf-8"
    )

    figure = circuit.draw(output="mpl", style="iqp")
    figure.savefig(args.output_dir / "bell_circuit.png", dpi=160, bbox_inches="tight", facecolor="white")
    plt.close(figure)
    save_histogram(counts, args.output_dir / "bell_histogram.png")

    print(f"AerSimulator | shots: {SHOTS} | seed: {SEED}")
    for outcome, count in counts.items():
        print(f"{outcome}: {count:4d} ({count / SHOTS:6.2%})")
    print(f"Saved circuit, histogram and results to {args.output_dir.resolve()}")


if __name__ == "__main__":
    main()
