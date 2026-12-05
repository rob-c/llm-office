---
title: "Merging into main: only dist/ conflicts, and the branch moves under you"
kind: "instruction"
summary: "Merging a long-lived branch into main conflicts only on dist/index.html — rebuild it rather than merge; commit the dirty tree in groups first, and re-read main before committing."
tags: [git, merge, dist, workflow, instruction]
created: "2026-12-05T18:06:23.595Z"
updated: "2026-12-05T18:06:23.595Z"
---
Merging a long-lived worktree branch into `main` here had exactly one conflict: `dist/index.html`. That is not luck — `dist/` is generated, so the resolution is always `node scripts/build.mjs`, never a hand merge. Everything else (60+ commits of source and tests over a moving `main`) applied cleanly.

```text
main moves: 3bc0c22 → b670e09 (another session commits while you work)
        │
commit the dirty tree in groups, dist LAST
  docs skills *.md → support test → src scripts → node scripts/build.mjs && git add dist
        │
git merge --no-commit --no-ff main-covered      one conflict: dist/index.html
        │
git checkout --theirs dist/index.html && node scripts/build.mjs && git add dist
        │
node --test                                     then fix what the merge exposed
```

## Three things that cost time

- **`main` moves under a shared worktree.** The other session had committed and pushed mid-session; re-read `git log --oneline -1` before committing and check the base is still an ancestor (`git merge-base --is-ancestor <base> main`).
- **A "did the document change?" counter must not count the double's bookkeeping.** `office-writes.mjs` failed after the merge with `67 !== 56` because `writes()` counted `Excel.context.__trackSheet`, which the Office double writes itself. Filter `!call.path.includes("__trackSheet")`.
- **Commit `dist/` last.** Rebuilding before the source commits leaves a stale page in the tree and `npm run verify` then fails on a clean checkout.
