# Review: PASS — plan 20261108-003 (HTML ingestion + JSONL)

Diff: bcdf835..9ea66d4 (T1-T4 + review fixes). Full path (4 tasks, 🔴/🟠 present).

## Stage 0
Full path: the plan has 🔴/🟠 tasks and a 20-file diff.

## Stage 1: Mechanical Verification
- Layer 0 (mise): SKIP LOUDLY - no mise.toml in this repo.
- Layer 1 (agent-spec): guard 3/3 specs pass; lifecycle complete+passed for all
  three specs (5 scenarios each verified by their commands). Initial guard run
  FAILED on spec metadata (Amendments section not allowed; `- Scenario:` bullets
  not parsed) - fixed in the specs before SHIP.
- Layer 2: cargo test 118/0 default, 118/0 html, 119/0 pdf+render-hayro,
  127/0 pdf+ocr-indra-native; cargo fmt --all --check clean; clippy exit 0
  (0 new-code findings in the new files); release build green.
- Layer 3: verdict trail - .workflows/reviews/ was ABSENT before this file:
  the four tasks carry green gates but no per-task reviewer verdicts. Recorded
  as a doctrine gap (no model marks its own work done); this review is the
  integration-level gate, not a substitute for per-task verdicts.
- Layer 4: docs - README format list, docs/formats.md html section,
  cli/README.md (--format jsonl + example), CHANGELOG Plan-ID entry: all
  updated in T4.
- Layer 5 (golden evals): SKIP LOUDLY - no .workflows/evals/ in this repo.

### Judge
judge skip → mechanical-only
`bench verdicts` returned JUDGE SKIPPED (recorded fixture replay: input is not
in the verdict fixture slice) - every scenario routed to Tier 2. Tier-0
evasion-scan: CLEAN (20 files, 0 findings).

## Stage 2: Adversarial + Quality
- Bug-hunter-003 (independent subagent, scan-only): 18 findings - 0 P0, 1 P1,
  7 P2, 10 P3. Fixed: F1-F8, F10, F13-F18. Deferred (P3, reasons in the
  commit): F9 (MAX_DEPTH vs MainFilter depth), F11 (soft block cap), F12
  (inline image order), F17b (non-paragraph marks in JSONL).
- Judgment pass (before the hunter returned) found the same classes
  independently: shift_marks used backwards in two places, main_content
  fallback missing, raw-text case/quadratic scan. Fixed in 9ea66d4.
- Human callouts: none - no new dependencies (html = []), no auth, no
  migrations.

## Verdict
PASS. Archive on approval.
