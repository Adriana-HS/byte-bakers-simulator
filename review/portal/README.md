# Portal review · #157

## Workbook comparison

Excel ran the simulator on a separate read-only copy of the packaged workbook from main at 9020418. Each case starts at AX = FFh. The CF = 1 case uses an earlier overflowing ADD to prime carry. Inspect AX with GetReg(0), CF in Log column Q and the pulse with CompletedMicroStep.

| Instruction | CF in | Expected AX / CF / pulse | Excel | Browser |
|---|---:|---|---|---|
| ADD AX, 1 (3001h) | 0 | 00h / 1 / 9 | 00h / 1 / 9 | 00h / 1 / 9 |
| INC AX (4800h) | 0 | 00h / 0 / 8 | 00h / 0 / 8 | 00h / 0 / 8 |
| INC AX (4800h) | 1 | 00h / 1 / 8 | 00h / 1 / 8 | 00h / 1 / 8 |
| Reserved B800h at 024h | 0 | FFh / 0 / 6 | FFh / 0 / 6 | FFh / 0 / 6 |

For B800h, the [control unit](../../src/modControlUnit.bas) logs the sixth fetch at PC = 026h, then restores the instruction address 024h before stopping. The browser shows the restored state and explains the earlier log value.

## Review steps

- Run `python -m http.server 8000 --directory docs` from the repository root. Use localhost to check playback and direct downloads.
- With Chrome and Python Playwright installed, run `python tools/check_portal.py`. The smoke test blocks external traffic. It checks English and Spanish at 390 and 1360 px, 1,536 trace inputs per model, the gallery, keyboard entry, the four challenges, local progress, Byte settings, all eight pair handoffs, short metadata, reader pages and legacy routes.
- Separate signed-out Chrome check on 20 December 2026: all 16 embedded videos began playback, longest 4:39. This measures startup and duration only. A fresh public metadata check for v3.0.0 found only automatic Spanish on V05–08 and V15–16. The existing per-video labels match. Verify manual Spanish and English tracks, synchronization and V06 presenter visibility before release. Update the per-video caption list in [portal.js](../../docs/portal.js) after checking.
- The bilingual manuals mirror the carry walkthrough, setup, contributor links and technical chapters in the root READMEs. Check the diagrams and links whenever those sources change.
- Lab pages use the two quantum guides and the four paired study guides at 98d3fa3. Install `markdown-it-py` and use `python tools/render_quantum.py` from this checkout. Check the offline equations when changing the guides.
- Compare the [desktop](console-es-1360.png), [mobile ES](console-es-390.png), [mobile EN](console-en-390.png) and [Bell](bell-es.png) previews.

## Interactive quantum lab

[Desktop](lab-es.png) · [Mobile](sphere-en.png)

Open `docs/lab.html` or use the portal's quantum section. The browser samples its own analytic model. The archived Aer run remains separate. Phase loss affects only q₀ and omits energy relaxation and readout errors.

- Compare Z and X at 0% and 100% loss with CNOT on. Z keeps equal bits. X changes from equal bits to four equally probable pairs.
- Turn off CNOT. Check the right bit and left bit separately. Select 10, 100, 1024 and 10000 shots. Download the JSON and compare counts with the theoretical probabilities.
- On the Bloch sphere, reset before each sequence. HH returns |0⟩. HSSH produces |1⟩. HT leaves a 50/50 Z measurement with a 45° relative phase.

Use Python 3.12 with the quantum dependencies for the first command. Use a Python environment with Playwright and an installed Chrome browser for the second. Write the generated references outside the checkout.

~~~shell
python -B tools/lab_reference.py ../lab-reference.json
python tools/check_lab.py --reference ../lab-reference.json
~~~

The comparison uses 84 Qiskit density matrices (21 loss settings × two bases × two CNOT states) and 120 transformed Bloch vectors (five polar angles × six azimuths × four gates). The Chrome test also checks bilingual links, exporting a sample and the guide sections at 320, 390, 1024 and 1300 px.

## Publishing

Pages serves `develop/docs`. After the release PR merges, sync the reviewed manual changes back to `develop` and verify both public manuals before tagging the merged main commit. Preserve the verified v2.0.0 workbook. Its SHA-256 is recorded in the [changelog](../../CHANGELOG.md).