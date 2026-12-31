---
description: Finish the current changes of kompact-auto (README, tests, push, pull request, merge)
argument-hint: "[what changed, optional]"
---

Deliver the current changes of `jund-fauz/kompact-auto`: update the README, add the tests, push, open the pull request and merge it. Context from the user: `$ARGUMENTS` (default: determine it yourself from the changes since `origin/main`).

Typing `/deliver` is the permission to edit the README and the tests, commit, push, open the pull request and merge it. It is **not** permission to change `src/` (except the types and the JSDoc, see step 2) or to make a breaking change.

## 1. Check the state

- Re-read all involved files directly from disk (not from a previous turn's memory).
- `git fetch origin`, `git status -sb`, `git log --oneline origin/main..HEAD` and `git diff origin/main` — understand every change, committed or not. Uncommitted changes belong to the user: never discard, overwrite or restore them.
- If there is nothing to deliver, say so and stop.
- If uncommitted changes seem unrelated to this work, stop and ask which ones to include.
- If the branch is behind `origin/main`, merge `origin/main` into it. On a conflict in `src/`, stop and ask.

> **STOP on a breaking change.** If code that calls the library today would give another result or fail (a changed default, a removed or renamed function, option or return value), stop here and ask for the user's explicit approval of that change, before preparing the README, tests or pull request. Do not infer approval from the `/deliver` request itself. Approval the user already gave for that specific change in this conversation counts.

## 2. Types and JSDoc

- **Adjust the types to the run-time behavior** of every function/method changed since `origin/main`. Besides the JSDoc, only types may change in `src/` here (signatures, `src/<name>.types.ts`, casts), never the run-time behavior:
  - Parameters accept every value the code handles on purpose (e.g. `null` / `undefined` when it uses `?? 0`, nested arrays when it flattens) and reject what gives a wrong result or an error.
  - The return type covers every value that can be returned, and depends on the input (generic / overload) when the result does. No `any`, and no cast that hides a possible value.
  - Test it without casts: a call that must compile, and `// @ts-expect-error` for one that must not.
- A type that is wrong in j-kompact is fixed there, not worked around here: report it.
- If a narrower type would reject code that compiles today, it is a breaking change: stop and ask (step 1).
- **JSDoc for every parameter** of every function/method in `src/`, old ones included (internal helpers too), in Indonesian:
  - A short description of what the function does, then one `@param name - penjelasan` per parameter: what it is for, its default and the effect of its values.
  - One `@param options.key - penjelasan` per `options` key (and per key of any other object parameter). Keys of a named options type are described in its `.types.ts` instead.
  - The explanation only, **never the type**: no `@param {string} name`. The type is already in the TypeScript signature.
  - Follow what the code really does, and correct a description that no longer matches it.

## 3. README

- Update `README.md` (EN) **and** `README.id.md` (ID) for every changed behavior, following the README rules in `CLAUDE.md`: every parameter, every `options` key (use, default, effect of each value), the return value, the errors and logs.
- If nothing needs changing, skip.

## 4. Tests

- Make sure every new behavior has a test: in `tests/live/` if it calls Google, otherwise in `tests/`. Then run `bun run typecheck`, `bun run test`, `bun run build` and `bun run build:live`. The live tests themselves run in GitHub Actions after the merge.
- If a test fails because the behavior was changed on purpose, fix the test. If it fails because of the code, do not change the test to make it pass.

> **STOP on a critical bug.** If you find a critical bug (e.g. fatal error, data written to the wrong cell or sheet, fundamentally wrong behavior, a regression that breaks a core feature), STOP here. Do not commit, push, open a pull request or merge. Report the bug to the user, with the call that causes it, and wait for a decision — continue only after the bug is fixed (or the user explicitly decides to proceed). A limitation the user already accepted and documented is not a reason to stop.

## 5. Commit and push

- [Conventional Commits](https://www.conventionalcommits.org/), one commit per change, not a single `git add -A`. Order: code (`feat:` / `fix:` / `refactor:`), then `test:`, then `docs(readme):`.
- Check that nothing private is staged: no `Z Internal *.js`, no `.clasp.json`, no script ID, no credentials.
- Push to the upstream of the branch, even when its name differs from the local one: `git push origin HEAD:<upstream branch>`. Never push to `main` directly and never force-push.

## 6. Pull request

- If the branch already has an open pull request (`gh pr list --head <upstream branch> --state open`), update it; otherwise `gh pr create --base main --head <upstream branch>`.
- The title says what changes for the user of the library. The body lists the behavior changes (breaking ones first), known limitations, and the checks that were run.

## 7. Merge

- Stop and report instead of merging when a check fails, the pull request has conflicts, a review asks for changes, or its diff holds something you did not expect.
- Otherwise merge with a merge commit, like the earlier pull requests: `gh pr merge <number> --merge`. Do not delete the branch and do not use `--admin`.

## 8. Verify

- A merge that changes the source starts `push-gas.yml`, which pushes to the Apps Script project of the `GAS_SCRIPT_ID` secret. Watch that run: `gh run list --workflow push-gas.yml --limit 1`, then `gh run watch <id> --exit-status`.
- If it fails, read the log (`gh run view <id> --log-failed`) and report it. Do not rerun it or push a fix without asking.
- This repository has no versions and no releases: do not add a version number, a tag or a release.
- Report the pull request link, the merge commit and the result of the run.
