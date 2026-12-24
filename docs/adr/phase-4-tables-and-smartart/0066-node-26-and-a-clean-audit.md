# 0066 — Node 26, and a clean audit

Date: 2026-12-24
Status: **accepted** — the repository is built, tested and released on Node 26.15.1, the audits of the
root and of the website find nothing, and every tool is current except TypeScript, whose trigger has
not fired, and Playwright, which moves on its own. The packages still run on Node 24.11, and CI now runs
them there.

**Maintenance after 4.3 · supersedes the versions of
[0060](0060-the-toolchain-moves-and-typescript-waits.md), whose decisions stand, and answers its open
question 1.**

## Node 26

`.nvmrc` moves from 24.21.0 to 26.15.1, the current release of the current LTS line, and every CI job
and the release read it. The root `engines.node` is `>=26.15.0`: 26.15.0, on 7 December, is the line's
last security release. `README.md`, `CONTRIBUTING.md` and `website/README.md` say 26.15. They had said
24.11 since 0060 raised the real floor to 24.18.1, so `tools/repo/toolchain.test.ts` now holds the
three documents and `.nvmrc` to `engines.node`.

**The published packages keep `>=24.11.0`.** Node 24 is supported until April 2028, nothing in the
packages needs a newer one, and raising the floor would turn away people the packages work for. But
moving CI to 26 took away the only evidence for that claim, since 24 was what every job ran on. So the
job that packs and consumes this commit's tarballs now switches to Node 24.11.0 exactly and runs the
same install again: the consumer's smoke test, and the `pptx-studio` command.
`tools/release/gate.test.ts` holds the version in that step, the CLI's compile target and the site's
"Node 24 or newer" to the packages' own `engines`.

## What the audit found

`pnpm audit` on `main` found 23: 3 critical, 6 high, 13 moderate and 1 low, all in development
tools. None is in a package's `dependencies`, whose only outside name is `fflate`.

| tool                    | from    | to      | why it could not wait                                       |
| ----------------------- | ------- | ------- | ----------------------------------------------------------- |
| vite                    | 8.2.2   | 8.4.5   | its own advisories, and `source-map-js` through postcss     |
| vitest and `@vitest/*`  | 5.0.2   | 5.1.2   | its own advisories, and `ws` through `@vitest/browser`      |
| eslint                  | 10.11.0 | 10.17.0 | `minimatch`                                                 |
| `@changesets/cli`       | 3.0.3   | 3.2.0   | `launch-editor`                                             |
| `@arethetypeswrong/cli` | 0.18.5  | 0.18.6  | `semver`                                                    |
| pnpm                    | 11.27.1 | 11.29.1 | the `cross-spawn`, `tar`, `glob` and `minimatch` it bundles |

Five findings were left after the bumps, in `cross-spawn`, `shell-quote` and `semver`. Every parent's
range already admits the fixed version, so the lockfile moved, by `pnpm update --depth Infinity` and
`pnpm dedupe`, and there is no override to remember. The audit now finds nothing.

## fflate 0.8.4

The one runtime dependency, and not a finding: its advisory (GHSA-px8p-9vwx-vf98) stops at 0.8.2 and is
in `unzipSync`, which this repository never calls. But a fresh install already resolves to 0.8.4
through the caret, so it is the version to test. Two of its changes reach the two functions the
packages call:

- **`inflateSync`** into a buffer the caller sized threw a bare `RangeError` on a stored block longer
  than the buffer. It now stops at the buffer's end, as it always did for a compressed block, so the
  ceiling `zip-reader.ts` relies on holds for both kinds. The entry is refused either way: now by its
  CRC, as `ERR_CRC_MISMATCH`, and before as `ERR_INFLATE_FAILED`. Nine streams, damaged or declared at
  the wrong size, were put to both versions. Only that one and an empty stream are read differently,
  and the reader refuses both.
- **`deflateSync`** wrote a zero-length distance table for data with no repeats, which its changelog says
  Windows Explorer cannot extract. All 1,737 parts of the 55 corpus decks compress to the same bytes
  under both versions, so no deck here was ever affected.

The published range becomes `^0.8.4`, the version the tests run on.

## Vite 8.4, which 0060 held back

0060's question was whether vitest's `vitest:mocks:interceptor` still defines a `configureServer` hook
that Vite ignores. Put to Vite 8.4.5 as each vitest calls it, 5.0.2's plugin draws the warning and
5.1.2's does not: it passes `registerWebSocketEvents: false` and registers mocks over its own channel.

## What each bump did to the tree

- **Prettier 3.10 reads any comment containing `@type` as a type cast** and moves it, and the comment
  after it, onto the wrong member of a union. Four comments on error codes named the OOXML attribute
  that way. They now say "type", and no other file changes.
- **tsdown 0.23.11 changes every tarball and no behaviour.** The 12 tarballs hold the same 152 files,
  with chunks named by a hexadecimal hash. The syntax trees of the 22 `.js` files were compared with
  comments and the spelling of numbers left out: 19 are the same but for import and export lines, and
  the other three differ by a renamed local, `1 / 2` folded to `.5`, and a constant moved to its one
  use. The declarations export in place where 0060 left a chunk that did not. Every package gets a patch
  changeset, so npm serves what `main` builds.

## Also moved

| tool                                           | from    | to      |
| ---------------------------------------------- | ------- | ------- |
| turbo                                          | 2.11.4  | 2.11.17 |
| typescript-eslint, `@typescript-eslint/parser` | 8.70.1  | 8.77.0  |
| eslint-config-prettier                         | 10.1.8  | 10.2.0  |
| prettier                                       | 3.9.9   | 3.10.3  |
| globals                                        | 17.12.0 | 17.15.1 |
| publint                                        | 0.3.24  | 0.3.25  |
| `@types/node`                                  | 26.6.3  | 26.6.12 |
| actions/setup-node                             | 7.0.0   | 7.2.0   |
| pnpm/action-setup                              | 6.1.0   | 6.1.1   |
| actions/upload-artifact                        | 7.0.1   | 7.0.2   |
| actions/download-artifact                      | 8.0.1   | 8.0.2   |
| actions/upload-pages-artifact                  | 5.0.0   | 5.0.1   |

Each action's commit was read from its own tag. Vite is at 8.4.5 and tsdown at 0.23.11 because
8.4.6 and 0.23.12 were under a day old, which `minimumReleaseAge` refuses.

**TypeScript stays at 6.0.3.** typescript-eslint 8.77.0 and its canary 8.77.1-alpha.6 both still
declare `typescript: >=4.8.4 <6.1.0`.

## The website

`website/` is npm's and commits no lockfile (0057), so a fresh install already floats every indirect
dependency, and what it pins is its direct ones. On the old pins `npm audit` found 18: 2 critical, 6
high and 10 moderate. `next` 16.3.6 alone had 16 advisories against it. On these it finds none.

| package                              | from     | to      |
| ------------------------------------ | -------- | ------- |
| next, `@next/eslint-plugin-next`     | 16.3.6   | 16.5.3  |
| react, react-dom                     | 19.3.0   | 19.3.1  |
| fumadocs-core, fumadocs-ui           | 16.15.15 | 16.20.6 |
| fumadocs-mdx                         | 15.4.5   | 15.6.6  |
| lucide-react                         | 1.48.0   | 1.96.0  |
| tailwindcss, `@tailwindcss/postcss`  | 4.3.3    | 4.3.5   |
| `@fontsource-variable/ibm-plex-sans` | 5.3.0    | 5.3.1   |
| `@fontsource/ibm-plex-mono`          | 5.3.0    | 5.3.2   |
| `@types/react`                       | 19.3.0   | 19.3.4  |

The lint tools and `@types/node` move with the root's.

- **fumadocs 17 waits.** It is a major, released on 15 December with five patches in the nine days
  since. fumadocs-mdx 16 goes with it.
- **The docs search is a listbox now.** Its results are `role="option"` where they were buttons, so
  `deploy/check-export.mjs` no longer found one. It asks for the role, and then opens the result and
  waits for its page, which is what a reader does.
- **The pages look the same.** The landing page and the errors page are pixel for pixel the live site's at
  1280 × 800. The one visible change on the others is that code in "On this page" is smaller.

## The pull requests this replaces

| PR                      | proposed                                         | here                          |
| ----------------------- | ------------------------------------------------ | ----------------------------- |
| #75                     | vitest 5.0.3, vite 8.3.2                         | 5.1.2, 8.4.5                  |
| #77, #78                | `@types/node` 26.6.4, globals 17.13.0            | 26.6.12, 17.15.1              |
| #92                     | eslint 10.16.0, prettier 3.10.1 and its plugins  | 10.17.0, 3.10.3               |
| #96                     | tsdown 0.23.10, turbo 2.11.14, publint, attw     | 0.23.11, 2.11.17, as proposed |
| #83, #84, #89, #94, #97 | the five actions                                 | as proposed                   |
| #80                     | fumadocs 16.16.0 and 15.4.6, lucide-react 1.52.0 | 16.20.6 and 15.6.6, 1.96.0    |
| #91                     | next 16.4.6, react 19.3.1                        | 16.5.3, as proposed           |
| #93                     | the website's lint tools                         | the root's versions           |
| #95                     | tailwindcss 4.3.5 and the two fonts              | as proposed                   |

Five were open at the root, which is the limit, so `@changesets/cli`, `fflate` and the versions since
were never proposed.

## Verification

- `pnpm check` green on Node 26.15.1, and the packed packages green on Node 24.11.0 in CI.
- The website's typecheck, lint, tests and smoke test green, and its export built under the deploy's
  base path and walked in Chromium, inside every page's script budget.
- Mutants, 11 of 11 killed: the floor step on a newer Node, without the library test, without the
  command; one package asking for another Node; the CLI compiled for a newer one; the site naming
  another; `.nvmrc` on an older major, and below the floor; the README asking for the old version; an
  fflate error under another code; the CRC never compared.

## Open questions

1. TypeScript 7 waits for a typescript-eslint that admits it, as 0001 and 0060 say.
2. Playwright 1.63.0 is behind, and moves Chromium and every pixel baseline with it. It goes on its
   own.
