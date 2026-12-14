# Releasing

A release is published by GitHub Actions, not from a developer's machine. The workflow
`.github/workflows/release.yml` runs when a version tag is pushed.

## Steps

1. On `main`, with a clean working tree: set `version` in `package.json`, move the entries of `## Unreleased` in
   `CHANGELOG.md` under the new version, then run `pnpm verify` and `pnpm corpus:run && pnpm corpus:gate --release`.
2. Commit as `release: vX.Y.Z` and tag that commit with an annotated tag: `git tag -a vX.Y.Z -m "vX.Y.Z"`.
3. Push `main`, then the tag: `git push origin main`, `git push origin vX.Y.Z`.
4. The workflow checks the tagged commit: `pnpm verify` with Bun and Deno, headless Chrome, the LibreOffice oracle
   and the corpus gate; then the tests, the built package and the corpus again on the lowest supported Node.
5. Approve the `npm` environment in the run. The tarball the smoke tests installed is published through npm's
   trusted publishing with a provenance statement. No npm token exists.

## Dist-tags

The dist-tag follows from the version (`node scripts/dist-tag.mjs <version>`): a release such as `2.5.0` goes out as
`latest`, a prerelease such as `2.7.0-next.0` as `next`.

- A release becomes `latest` only when `pnpm corpus:gate --release` passes: no INTERNAL, hang or crash on the corpus,
  and nothing deferred in `test/corpus/expectations.json`.
- A version that adds a reader is published as a `next` prerelease first, and as a release once the corpus files of
  its format pass the gate and the comparison with other readers (`pnpm corpus:compare`) has been reviewed.

## Rehearsal

"Run workflow" on the Release workflow runs every check and the approval, and uploads nothing.

## When a run fails

A failed check publishes nothing. Fix it on `main` and release the fix as a new version: a version number is never
reused and a pushed tag is never moved. When only the upload failed, re-run the failed job of the same run.
