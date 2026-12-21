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
- Separate signed-out Chrome check on 20 December 2026: all 16 embedded videos began playback, longest 4:39. This measures startup and duration only. The caption audit found automatic Spanish on V05–08 and V15–16. Verify manual Spanish and English tracks, synchronization and V06 presenter visibility before release. Update the per-video caption list in [portal.js](../../docs/portal.js) after checking.
- Both manual snapshots use the root READMEs at 1b0d4f5. Review chapters, diagram exports and image links again if those sources change.
- Lab pages use the two quantum guides at 4a819bc. Install `markdown-it-py` and use `python tools/render_quantum.py` after #158 merges. For an independent checkout use `--ref origin/feature/adriana/quantum-learning-module`. Check the offline equations when changing the guides.
- Compare the [desktop](console-es-1360.png), [mobile ES](console-es-390.png), [mobile EN](console-en-390.png) and [Bell](bell-es.png) previews.

## Publishing

Pages serves develop/docs. Review #158 before #157. Schedule the merge of #157 with the owner. Preserve the packaged main workbook when preparing the next release.