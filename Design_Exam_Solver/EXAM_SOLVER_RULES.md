# Design Exam Part A — Solver & Pacing Rules

Practice, review, and time-management playbook for **UCEED / NID / NIFT / AIDMT-style** Part A questions (NAT, MSQ, MCQ), distilled from our timed practice sessions.

---

## 1. Two-Pass Triage & Speed Rule (1–2 Minute Target)
Treat every practice set like a timed 120-minute Part A paper:

1. **Trust Built-In Vision First (Zero Tool Calls by Default):**
   - Solve directly from native visual inspection without running Python zoom/crop/grid scripts so Pass-1 questions finish in **< 60–90 seconds**.
   - Use Python **only when strictly necessary** (e.g., dense spot-the-difference or truly unreadable low-res edges in Pass 2).
2. **Pass 1 — Bank Fast Marks (`< 2 min`):**
   - If a question can be solved cleanly in under 2 minutes with native vision, solve it immediately and move on.
3. **Pass 2 — Mark for Review (`> 2 min`):**
   - If a question will clearly take **more than 2 minutes** (dense spot-the-difference images, massive occluded wireframes, heavy multi-step spatial folding), **do not burn clock on it upfront**.
   - Immediately flag it as **`MARK FOR REVIEW (Skip for now)`** with a 1-line note on why it's slow, finish all fast questions first, and return to flagged items in Pass 2 with your remaining buffer.

---

## 2. Standard Answer & Confidence Format
For every solved MCQ, output:
1. **Final Answer** (e.g., `Answer: (C) 32`).
2. **Confidence Breakdown** across all options `(A)`–`(D)` (e.g., `99% / <1% / 0% / 0%`), forcing explicit evaluation and elimination of every distractor rather than locking onto the first plausible choice.
3. **Concise Verification Breakdown** (layer/column sums for cubes, left-to-right spatial list for differences) + common trap notes.

---

## 3. Pacing & Anti-Rush Discipline
- **Do not speed-run and submit early:** Use the full exam budget realistically (~1.5–2 min average on Pass 1, leaving time for Pass 2 flagged questions and trap checks).
- Finishing a mock unrealistically fast leads to careless negative-marking losses (missing hidden cubes, misreading dark wireframes, or overlooking peripheral edits) and abnormal timing flags on timed platforms.
- Always check **MSQ / NAT / negative marking** rules before locking an uncertain guess.

---

## 4. Question-Type Playbooks (From Practice)

### A. Cube Counting (Isometric & Oblique)
- **Identify projection first:** Check whether the drawing is isometric (diamond tops, 3 axes at 120°) or cabinet/oblique (flat front squares + slanted depth).
- **Count by slices (layer-by-layer or column-by-column):** Never eyeball an irregular stack as one lump.
- **Check hidden support cubes:**
  - Elevated stacks always require support cubes underneath down to the base.
  - Watch for central core cubes in 3D crosses/jacks.
  - On symmetric pyramids (e.g., $3 \times 3$ base), check whether an occluded back corner completes a symmetric pattern (`total number of cubes`) vs. `minimum number of cubes` phrasing.
- **Zoom / contrast check (when practicing on low-res screenshots):** Brighten dark wireframes or inspect seams before committing if lines are faint.

### B. Spot the Difference
- **Fixed spatial sweep (never scan randomly):**
  1. Sky & clouds
  2. Roofs & skylines
  3. Windows (strictly row-by-row, left-to-right)
  4. Doors, steps & street level
  5. Foreground props (trees, tree bases, lamp posts, awnings)
  6. Far-left and far-right peripheral edges (small leaf clusters, background highlights)
- **Pre-build verification tools for offline review:** In our 12-difference test, writing and refining image-alignment scripts from scratch took ~14 minutes—far too slow for a live 120-minute budget. Keep any offline review/diff-check script pre-built and ready as a single command so post-mock analysis takes seconds.

---

## 5. Always Read Options First (Option-Guided Solving)
- **Always check options `(A)–(D)` before attempting the question:** Never hide or ignore the choices. Options define the exact range/granularity (e.g., `14 vs 15`, `10 vs 12`) so you don't get distracted or waste time over-analyzing irrelevant edge cases.
- **Use options for fast elimination & sanity checks:** Narrow the search space immediately, catch off-by-one/hidden-cube traps early, and lock the answer faster.

