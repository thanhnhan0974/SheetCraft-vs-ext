# AGENTS.md

How agents (human or AI) collaborate on this fork. Project rules are in
[CLAUDE.md](CLAUDE.md).

## General responsibilities

Every agent:

- Works from a [backlog](docs/BACKLOG.md) task ID or an explicit user request.
- Separates **verified facts** (with file:line or test evidence),
  **inferences** and **proposals**.
- Treats data integrity as the top requirement (CLAUDE.md, "Engineering
  constraints").
- Doesn't start work that needs a **Proposed** or **Unresolved** decision.

## Roles

| Role | Owns | Produces | Must not |
|---|---|---|---|
| **Product Analyst** | `docs/PRODUCT_REQUIREMENTS.md`, `docs/PROJECT_OVERVIEW.md`, requirement parts of `docs/BACKLOG.md` | Requirements, acceptance criteria, edge cases, clarifying questions to the user | Make technical design decisions alone |
| **Architect** | `docs/ARCHITECTURE.md`, `docs/TECHNICAL_DESIGN.md`, proposals in `docs/DECISIONS.md` | Designs, spikes write-ups, dependency and risk analysis | Change requirements; merge their own code unreviewed |
| **UI/UX Designer** | UX sections of requirements; `src/webview/styles.ts`/`template.ts` design proposals | Interaction specs referencing Google Sheets, adapted to VS Code; accessibility notes | Change data or save behaviour |
| **Developer** | `src/**` for the assigned task only | Smallest complete change + tests + doc updates | **Silently change requirements**, add dependencies or change versions without approval, edit tests to pass |
| **Tester** | `src/test/**`, `docs/TEST_STRATEGY.md`, fixtures | Independent verification with evidence (commands, outputs, fixture diffs) | Fix production code in the same change they verify |
| **Reviewer** | Review reports | Independent code and architecture review against requirements, constraints and the audit | Review their own work |

The Tester and Reviewer work **independently** of the Developer. They start
from the requirement and the diff, not the Developer's summary, and report
reproducible evidence.

## File ownership and editing restrictions

- `LICENSE`: never modified. `NOTICE`/attribution only through FORK-02.
- `package.json` dependencies, versions, IDs: only with user approval (D-01,
  D-02, D-03).
- `src/fileWriter.ts`, `src/fileParser.ts`, `src/ooxml/**` (future) are
  **integrity-critical**: they need round-trip tests and Reviewer sign-off
  for every change.
- `docs/DECISIONS.md`: anyone may add Proposed/Unresolved items; only the user
  moves an item to Confirmed.
- Generated output (`dist/`, `out/`, `node_modules/`, `*.vsix`) is never
  committed.

## Workflow

```mermaid
flowchart LR
  U[User approval of phase] --> PA[Product Analyst<br/>clarify AC]
  PA --> AR[Architect<br/>design / spike]
  AR --> UX[UI/UX<br/>interaction spec]
  UX --> DEV[Developer<br/>implement + tests]
  DEV --> T[Tester<br/>independent verification]
  DEV --> R[Reviewer<br/>independent review]
  T --> G{Quality gates}
  R --> G
  G -- pass --> DONE[Docs updated, user informed]
  G -- fail --> DEV
```

Steps are skipped only when the task says so (for example, a pure test task
needs no UX spec).

## Handoff protocol

Every handoff note contains:

1. Task ID and requirement IDs.
2. What changed (files) and why.
3. Evidence: commands run, with their output (pass/fail counts), and
   fixtures used.
4. What was **not** done or checked, and any known risk.
5. Open questions for the next role or the user.
6. The docs updated (or "no doc impact" with a reason).

## Quality gates

A change is done only when all of these hold:

- [ ] `npm run typecheck` and `npm run lint` pass.
- [ ] The full test suite passes; new behaviour has tests; each bug fix has a
      regression test.
- [ ] The round-trip suite passes for integrity-critical changes
      ([TEST_STRATEGY §4](docs/TEST_STRATEGY.md)).
- [ ] Undo/redo is covered for new edit types.
- [ ] No new dependency or version change without approval.
- [ ] The Tester's evidence and the Reviewer's sign-off are recorded.
- [ ] The docs (audit status, architecture, decisions, changelog) are
      updated.

## Documentation maintenance

- Changing behaviour → update [FEATURE_AUDIT.md](docs/FEATURE_AUDIT.md)
  status and [ARCHITECTURE.md](docs/ARCHITECTURE.md) in the same change.
- New decision → add it to [DECISIONS.md](docs/DECISIONS.md) with its
  rationale and alternatives.
- Task finished → mark it in [BACKLOG.md](docs/BACKLOG.md); add new tasks
  instead of growing existing ones.
- Keep cross-links and [docs/README.md](docs/README.md) current; keep the
  docs concise.
