# Sweep: the open Excel-compatibility items (post 3.22.0)

This sweep closes the 50 items still open in `plans/structured-table-references-and-aggregate/phase-11-excel-compatibility-sweep.md` (items 14-30, 44-56, 58, 60-84). It runs as serial family batches against the Aspose.Cells 26.7.0 oracle. Each batch is delivered to local `main` separately, so the user can cut a release per batch.

## For Future Agents
As work proceeds:
- Mark checkboxes `- [x]` as items complete.
- When a phase is done, set its status to `Complete` and write its **Phase Summary**: what was done, key decisions, and anything needed to continue with zero context.
- Run the phase's **Verification Plan** and record the result before moving on.
- When all phases are done, fill in **Final Recap** and **Deployment Plan**.

## Operating rules (user decisions, 2026-09-16)

**Execution**
- **Serial execution:** one heavy agent at a time (build or suites). The user chose to serialise because host memory killed agent wrappers four times with 1-2 agents running.
  - The controller runs `dotnet build-server shutdown` between dispatches.
  - Permission watchdogs run in short, renewed windows.
  - After any memory kill, check the session parts and `GET /permission` first.
- **Delivery per family batch:** gates, then the Claude Fable 5.1 gate, then the fix wave with closure, then a local ff-merge into `main`, then notify the user. The controller never pushes.
- **Cadence:** start the next batch immediately after notifying. Before each merge, `git fetch` and rebase the batch onto `origin/main` if the user released in between.

**Scope and rulings**
- **Controller rulings for incoherent oracles:**
  - If a re-measured oracle contradicts itself, register it as an oracle defect, keep the coherent answer and close the item.
  - If an item cannot be reproduced, close it as not reproducible, with the attempt recorded.
  - Item 23 is split into concrete items.
- **Large features** (69, 70, 72, 73, 61, 67) are in scope, placed at the END of their family batch.
- **Stop rule inside a batch:** fix only the batch's items plus regressions against the batch base. Any other finding is registered as a new sweep item with measured values.

**Lessons that apply** (`tasks/lessons.md`, 2026-09-15 section)
- Brief the full matrix (family × route × key form × fixture) before any code.
- Selection fixtures use distinct 1/2/4/8 values.
- Volatile draw findings need a call stack per draw.
- Closure reviews list their mandatory independent checks. New behaviour surfaces get a sol closure.
- Consolidate instead of spreading special cases over shared helpers.
- A rule that contradicts another measured row of the same family needs discriminating rows before it is implemented.
- Write briefs with quoted heredocs or Python.

**Agents and commits**
- Model routing: sol for implementation and review, terra only for mechanical closure checks.
- Suites run only via `dotnet run --project tests/<proj>/<proj>.csproj -c Release`.
- Commit messages carry no reference to Claude or any AI tool.

**Controller ledger:** `.superpowers/sdd/sweep-open-items/progress.md`.

## Phase 0: Re-measure and classify all 50 open items (no code)
Status: **Complete** (2026-09-16)

- [x] Create a detached worktree `MySheet-oi0` at `267725a` (v3.22.0) for measurement.
- [x] Dispatch sol with `.superpowers/sdd/sweep-open-items/phase-0-brief.md`. For every open item, it re-measures the recorded rows on Aspose 26.7.0 (PLAIN and CSE) against MySheet v3.22.0 and classifies them: STILL-DIVERGENT, NOW-MATCHES, ORACLE-INCOHERENT or NOT-REPRODUCIBLE.
- [x] Item 23: split into concrete divergences with measured values.
- [x] Items 25, 26, 30 and 51: apply the controller ruling (register the oracle defect, or close as not reproducible).
- [x] For each batch, record the matrix dimensions the batch brief must measure up front.
- [x] Update the sweep file: NOW-MATCHES items closed, oracle defects registered, item 23 replaced by its concrete items. Mark the stale "Implementation items 1-12" checklist as historical.

### Verification Plan
- `reports/phase-0-classification.md` has one row per open item (50), each with PLAIN, CSE and v3.22.0 values and a class. `grep -c` of item rows is 50 or more.
- The sweep file shows no open item without a batch assignment (Phases 1-4), a closure or a registered defect.
- **Result:** 50/50 rows are classified. The sweep file has 46 open items: 50, minus 7 closed or split, plus 3 new. Each is assigned to a batch below.

### Phase Summary
- Measured by sol on Aspose.Cells 26.7.0 against MySheet v3.22.0 (`reports/phase-0-classification.md`, raw data in `/private/tmp/claude-501/oi-phase0/measurements.tsv`). The controller spot-checked the drift rows 51, 71, 74, 23 and 49 against the raw data.
- **Closed:**
  - 51 and 71 NOW-MATCHES (the 51 oracle drifted to `#REF!`; 71 was fixed by an earlier sweep);
  - 25, 26, 30 and 78 as ORACLE-INCOHERENT, registered defects under the controller ruling;
  - 23 split into new items 85-87 (open-range broadcast, `ROWS` over a lifted open range, a lifted union), with its other rows now matching CSE.
- **Rescoped:** 49 now rests on `SUMPRODUCT(A1:A3,INDIRECT("zz"))` alone (`#VALUE!` vs `#REF!`), because the original error-criteria rows were not reproducible without their fixture. 74 is now MySheet 12 vs oracle 5.
- **Internal items** 68, 82, 83 and 84 are confirmed at their cited locations.
- **Matrix seeds per batch** are in the report's Section D. Batch briefs must include them.
- The "Implementation items 1-12" checklist is marked historical.

## Phase 1: Batch C — criteria, coercion and dates (items 28, 29, 49, 16, 17, 18, 58)
Status: Complete

- [x] C1 criteria and coercion:
  - 28: `COUNTIF` counts the text `"TRUE"` as TRUE;
  - 29: eight boolean flag slots reject the text `TRUE`/`FALSE`;
  - 49: error criteria in the criteria family.
- [x] C2 dates:
  - 16: `BondMath.Diff360Us` start-of-February rule;
  - 17: `YEARFRAC` basis 1 on ordinary spans;
  - 18: a malformed `WORKDAY.INTL`/`NETWORKDAYS.INTL` weekend mask gives `#NUM!`;
  - 58: an extreme scalar in `NETWORKDAYS` holidays.
  - Added during the batch: 94, the Excel text-to-number coercion parser (review r4).
- [x] Brief with the full matrix from Phase 0. Implement on sol, review on sol, fix rounds to Clean.
- [x] Batch gates: csharpier, Release build 0/0, both suites, union count, attribution 0, divergence probe.
- [x] Claude Fable 5.1 gate over the batch range; fix wave and closure.
- [x] Fetch, rebase onto `origin/main` if needed, local ff-merge into `main`, gates on `main`, a docs commit (sweep CLOSED-BY, registrations, lessons) with no AI reference, notify the user.

### Verification Plan
- On `main`: `dotnet run --project tests/Danfma.MySheet.Tests/Danfma.MySheet.Tests.csproj -c Release` reports `failed: 0`, and the same for `Danfma.MySheet.Excel.Tests`.
- The sweep file marks 28, 29, 49, 16, 17, 18 and 58 CLOSED with commit hashes, or registered with a reason.
- `git log <batch-base>..main --format=%B | grep -ciE 'claude|anthropic|co-authored-by|generated with|opencode'` = 0.

### Phase Summary
Completed 2026-09-16. `main` was fast-forwarded locally from `fdc6e0e` to `d6a7ac1` (16 commits, not pushed).

**Closed items** (see the sweep file's CLOSED lines for rules and hashes):
- **28** (Boolean criteria and wildcard/Boolean mismatch): `a90c321`, `240ec38`, `4aa3767`.
- **29** (text flags in nine slots): `89befd0`.
- **49** (SUMPRODUCT slot and element errors, argument-major precedence): `de33652`, `9cfcf7e`, `4aa3767`.
- **16** (`Diff360Us`): `9b6c5ca`, `dd194bb`.
- **17** (YEARFRAC basis 1): `44cfdd4`, `dd194bb`, `4aa3767`.
- **18** (weekend masks): `28b2244`, `4aa3767`.
- **58** (holiday validation and text): `28b2244`, `4fe496f`, `4aa3767`, `f86b105`.
- **94** (added during the batch; one measured `ExcelNumberText` parser with a 182-row oracle corpus): `fd81f86`, `e4549c4`, `fc97bc7`, `d6a7ac1`.
  - It is shared by arithmetic/VALUE coercion, the criteria numeric operand and text cells, SUM direct text, and NPV.
  - Numeric criteria now follow the measured per-operator rule: equality converts numeric text cells, `<>` includes every text cell, and ordered operators never match text.

**Registered during the batch:**
- 88: basis-1 bond counts.
- 89: ACCRINT multi-period and after `first_interest`.
- 90: month-year date text.
- 91: SUMPRODUCT open-range shape, batch S.
- 92: workday start/end date text.
- 93: hour-25 normalisation.
- 95: date, time and fraction text in arithmetic.
- 96: residual oracle number-text quirks.

**Oracle defects:**
- `COUPDAYSNC` basis 4 negative;
- the WORKDAY holiday-range PLAIN/CSE split;
- the SUMPRODUCT CSE scalar error-kind order.

**Process.**
- Implementation ran in C1 and C2 (plus round 2), followed by closure reviews r1-r6, the Claude Fable 5.1 gate, the fix wave, and fix rounds r2 and r4-r7, all serialised on sol.
- Each review round found real defects confirmed on the oracle.
- The batch closed by controller ruling once the remaining rows were pre-existing, pathological parser quirks (item 96).
- Ledger: `.superpowers/sdd/sweep-open-items/progress.md`. Lessons: `tasks/lessons.md` (2026-09-16 batch C).

**Gates on `main` @ `d6a7ac1`:**
- csharpier 422 clean;
- Release build 0 warnings / 0 errors;
- core 4243/0 and Excel 138/0;
- unions 329;
- attribution 0.

The divergence probe (`--mysheet-only`, 141 rows) is identical to v3.22.0.

**Known cost:** `COUNTIF(A:A,5)` over 100,000 mixed rows is +10.4% time (equality now parses text cells), with allocation unchanged.

## Phase 2: Batch L — lookup family (items 15, 24, 44, 55, 56, 64, 65, 69, 74-77, 79-84)
Status: Not started

- [ ] L1 engine consolidation and cheap fixes, first:
  - 82: one generic `FindMatch`, the absent rule inside `ExactMatcher`, one `FindExactText`;
  - 83: dead approximate wildcard guard;
  - 84: `ROW`/`COLUMN` reject-only probe;
  - 81: result-slot IF condition error gives `#N/A`;
  - 76: `MATCH` computed-array double draw.
- [ ] L2 lifting:
  - 44: lookup array slot over a lifted computation;
  - 55: lookup value as an array;
  - 64: XLOOKUP lifted return over a single cell;
  - 75: multi-cell reference keys;
  - 80: LOOKUP over a computed INDEX vector.
- [ ] L3 shapes:
  - 77: `LOOKUP(1,1/0)` split, CSE;
  - 79: short result vectors;
  - 74: a LET reference as a range endpoint;
  - 15: `INDEX(<array>,0)`;
  - 24 and 56: `AREAS` over computed or XLOOKUP results.
- [ ] L4 rules: 65, the lookup-family tilde rule. (26, 51 and 78 were closed in Phase 0.)
- [ ] L5 feature: 69 `TRANSPOSE`.
- [ ] A controller perf gate after L1 and after L2: interleaved, same harness, with the perf copies recreated.
- [ ] Batch gates, Fable gate, fix wave, merge and notify (as in Phase 1).

### Verification Plan
- Suites `failed: 0` on `main`. The perf gate is PASS, or its residuals are accepted with evidence in the ledger.
- The sweep file marks the listed items CLOSED or registered with a reason; the attribution grep is 0.

### Phase Summary
_(write when phase completes)_

## Phase 3: Batch T — TEXT and formatting (items 14, 20, 21, 60, 61, 62, 63, 66, 67, 68)
Status: Not started

- [ ] T1 section parser:
  - 60: `[Red]` colour sections;
  - 62: `General`;
  - 66: the `@` placeholder.
- [ ] T2 numbers:
  - 14: `FIXED`/`DOLLAR` with omitted decimals;
  - 63: `DOLLAR` of a negative value that rounds to zero keeps its parentheses.
- [ ] T3 date tokens:
  - 20: `A/P`;
  - 21: lone `d`/`m`/`y` in the 1900 window.
- [ ] T4 cache hardening: 68, covering `RegexCache` and `TextFormatCache` (key-length cap, no `Count` on hit, documented races).
- [ ] T5 features:
  - 61: fraction formats;
  - 67: conditional sections.
- [ ] A controller TEXT/FIXED perf gate. Batch gates, Fable gate, fix wave, merge and notify.

### Verification Plan
- Suites `failed: 0` on `main`, and the TEXT perf gate PASS or accepted with evidence. The sweep file closes or registers every listed item; the attribution grep is 0.

### Phase Summary
_(write when phase completes)_

## Phase 4: Batch S — tables, parser and formula text (items 45, 46, 47, 48, 50, 70, 72, 73, 85, 86, 87)
Status: Not started

- [ ] S1 table bands and unions:
  - 45: `ROW` over a header-only band;
  - 46: folds over a header-only band;
  - 47: a union that expands a table area.
- [ ] S1b open ranges and unions:
  - 85: `SUM(A:A*E1:E3)`, CSE `#N/A`;
  - 86: `ROWS(A:A*1)` = 1048576;
  - 87: `SUM((A1:A2,A3:A3)*1)`, CSE 6.
  - 91: `SUMPRODUCT(A:A,B1:B2)`, where the open range is judged by populated count; oracle `#VALUE!`.
- [ ] S2 parser and writer:
  - 48: `#REF!` write-back keeps its sheet qualifier;
  - 50: `Name:Name` range parsing.
- [ ] S3 features:
  - 70: the space intersection operator (parser and evaluation, structured references included);
  - 73: current-row structured references `[@Col]`, `[#This Row]`;
  - 72: xlsx export of table definitions, round-tripped through MySheet and Aspose.
- [ ] A MemoryPack check if any node is added (append-only union). Batch gates, Fable gate, fix wave, merge and notify.

### Verification Plan
- Suites `failed: 0` on `main`, with the union count append-only and Save/Load pins for any new node.
- The Excel round-trip test for tables passes. The sweep file closes or registers every listed item; the attribution grep is 0.

### Phase Summary
_(write when phase completes)_

## Final Recap
_(write when all phases complete)_

## Deployment Plan
_(write when all phases complete)_
