# Codex review follow-ups

The workflow watches completed Codex review summaries on owner-authored, same-repository PRs targeting main. It ignores stale heads, closed unmerged PRs and its own codex/review-fix-* branches.

CODEX_REVIEW_TOKEN is a repository-scoped GitHub fine-grained token with pull request read/write permission. Renew it in Actions secrets before expiry. Never store OpenAI credentials here.

The linked GitHub account requests a patch via a PR comment. A task link alone cannot be applied. If no matching connector reply arrives, inspect the request and the generate job. Re-running the same revision reuses the request.

Only regular files under src, styles and tests are accepted. A separate runner applies the patch and runs npm ci and npm run check. Publication requires a matching target revision. Draft PRs target the original branch while open or main after merge. Merge manually.
