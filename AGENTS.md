# Codex review follow-ups

Before treating a Codex follow-up PR (head branch `codex/review-fix-*`) as
superseded by an independent fix, including a Gemini or Antigravity fix:

1. Check for open follow-ups targeting both the original PR branch and main.
   Do this before merging the original PR or deleting its branch so GitHub
   cannot silently close an unverified follow-up when its base disappears.
2. Read each finding and the complete follow-up diff. Apply its regression tests
   to the independently fixed revision without applying the Codex production
   changes. Preserve all cases, inputs and assertions. Adapt only imports and
   test harness wiring when required. Inspect test code before running it.
3. Run the relevant Vitest cases and confirm every added case actually ran.
   Keep the regression coverage in the project and run `npm run check`.
   If a case fails, fix the implementation and repeat. If tests are absent,
   add equivalent coverage for each finding. If verification is blocked,
   leave the follow-up and its base branch intact and report the blocker.
4. Before closing a follow-up as superseded, verify the fixes and tests are
   present on the latest main and record the tested commit, commands, results
   and any test harness adaptations in the closure rationale. Recheck if main
   or the follow-up changed. A passing CI run on the follow-up alone is
   insufficient. This rule does not grant permission to merge or close PRs.
