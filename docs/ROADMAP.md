# Roadmap

Each phase needs explicit user approval before it starts. Task IDs refer to
[BACKLOG.md](BACKLOG.md).

```mermaid
flowchart LR
  P0[Phase 0<br/>Docs ✔] --> P1[Phase 1<br/>Integrity hardening]
  P0 --> P2[Phase 2<br/>Fork identity]
  P1 --> P3[Phase 3<br/>Save engine]
  P1 --> P4[Phase 4<br/>Sheet model + rendering]
  P3 --> P6[Phase 6<br/>Merge · Group · Freeze · Resize]
  P4 --> P5[Phase 5<br/>Selection · Clipboard · Formulas]
  P4 --> P6
  P5 --> P6
```

| Phase | Goal | Key tasks | Risk | Size |
|---|---|---|---|---|
| **1. Integrity hardening** | Close every confirmed data-loss path with the smallest changes and guards | INT-01…09 | Low–Medium (small, local changes) | ~1.5–2 weeks |
| **2. Fork identity** | Own name, IDs, attribution; no publishing | FORK-01…03 | Done 2026-12-16 | ~2 days |
| **3. Save engine** | Replace ExcelJS re-serialisation with OOXML part patching | SAVE-01…05 | **High**: core of data integrity; spike first | ~4–6 weeks |
| **4. Sheet model & rendering** | Row 1 is data, filter ranges, widths/heights/hidden, merges, freeze and outline **displayed** | MODEL-01/02, FILT-01, GRID-01…06 | **High**: virtualisation changes and offset removal touch every module | ~4–6 weeks |
| **5. Selection, clipboard, formulas** | Sheets-like selection and copy feedback, formula-preserving copy/paste, A1 reference engine | UX-01…03, REF-01, CLIP-01, FORM-01 | Medium | ~2–3 weeks |
| **6. Authoring features** | Merge/unmerge, group/ungroup, freeze/unfreeze, resize write-back | FEAT-01…04 | Medium (needs Phases 3 and 4) | ~2–3 weeks |

Estimates assume one developer and will be revised after the SAVE-01, GRID-02,
GRID-04 and GRID-05 spikes.

## Ordering rationale

1. **Integrity before features.** Three confirmed paths lose data in normal use
   (CSV header, merged covered cells, shared-formula clones), and saving
   `.xlsm` destroys macros. Phase 1 fixes these with small, low-risk changes
   and guards.
2. **The save engine before anything that writes new metadata.** Writing
   merges, freeze and outline through a path that drops charts and macros would
   spread the damage further.
3. **Header decoupling early in Phase 4.** It removes the `+2` offset that
   every later feature would otherwise have to work around. Doing it later
   costs more.
4. **Display before authoring.** Rendering merges, freeze and outline from real
   files proves the model and virtualisation before users can create them.
5. **REF-01 is shared** by formula-preserving paste (CLIP-01) and structural
   edits (SAVE-05), so it goes into Phase 5 at the latest. It can start
   earlier, in parallel.

Phases 3 and 4 can run in parallel with two developers: they meet only at
MODEL-02, the metadata model.

## Feature dependencies

| Feature | Needs |
|---|---|
| Merge display | INT-06 → MODEL-02 → GRID-04 |
| Merge/unmerge | Merge display + SAVE-04 |
| Freeze | MODEL-02 → GRID-05 → SAVE-04 → FEAT-03 |
| Group | GRID-02 (variable/hidden rows) → GRID-03 → GRID-06 → FEAT-02 |
| Header/filter fix | INT-02 (P0 part) → MODEL-01 → FILT-01 |
| Formula copy/paste | REF-01 → CLIP-01 |
| Safe insert/delete | INT-05 (guard) → REF-01 + SAVE-05 (lift the guard) |
| Dimensions | MODEL-02 → GRID-01/02 → FEAT-04 |
