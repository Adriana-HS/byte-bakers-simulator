# Lab protocol

[Español](protocol.md) · [Back to the lab](../README_EN.md)

## Question and prediction

Can we distinguish Φ⁺ from a pair that lost its phase? Z readout should give only 00 and 11 in both cases. X readout should separate the preparations. The first part samples an ideal simulator. The second computes probabilities using density matrices.

## Reproducible procedure

Use the Python 3.12 environment from the main guide. Run from the repository root with that environment active.

~~~shell
python -B -m unittest discover -s cuantica -v
python -B cuantica/bell_qiskit.py --output-dir evidence
python -B cuantica/basis_lab.py --loss 0
python -B cuantica/basis_lab.py --loss 1
~~~

In the [Bell script](../bell_qiskit.py), `h(0)` distributes amplitudes, `cx(0, 1)` correlates them and `barrier()` marks the end of preparation. Each measurement writes qᵢ to cᵢ. Transpile for Aer and repeat the circuit 1,024 times with seed 131. Check backend, bit order, versions and seed in the JSON before comparing plots.

## Reference run

| c₁c₀ | Ideal | Expected | Observed | Difference |
|---|---|---|---|---|
| 00 | ½ | 512 | 524 | +12 |
| 01 | 0 | 0 | 0 | 0 |
| 10 | 0 | 0 | 0 | 0 |
| 11 | ½ | 512 | 500 | −12 |

Under the ideal model K, the number of 00 outcomes, follows Binomial(1024, ½). Its mean is 512 and its standard deviation is 16. For 524 the two-sided test sums P(K ≤ 500) + P(K ≥ 524) = 0.47231. A deviation at least this large is common. The p-value is not the probability that the circuit is correct. The validator threshold of 0.001 detects extreme imbalances while allowing a small risk of a false alarm. Any 01 or 10 fails immediately in this ideal model.

## Controls and conclusion

Removing CX leaves q₁ at 0 and yields 00 and 01. The negative test requires the same validator to reject that run. With CX, changing loss from 0 to 1 preserves (½,0,0,½) in Z and changes X to (¼,¼,¼,¼). In X, labels 0 and 1 represent + and −. Checking both bases distinguishes the two proposed models. These results do not estimate physical QPU noise.

Compare the [archived counts](../resultados/bell_counts.json) with the downloadable [Bell lab](../../.github/workflows/quantum.yml) package. Each successful workflow run retains figures, JSON, traces and both phase endpoints for 14 days.
