# 0069 — No run is red by design

Date: 2026-12-25
Status: **accepted** — a workflow run fails only when something is wrong that nobody knew about. CI
loses its dispatch trigger and the two jobs that ran only on one. The website builds nothing while
a changeset waits for its release. The canary checks the last release and waits for the registry
to serve it. The browser walk of the site moves into the jobs that gate a merge and a release.

**Maintenance during 4.4 · amends
[0041](../phase-3-text/0041-what-the-harness-was-not-gating.md),
[0046](../phase-3-text/0046-nothing-gated-the-thing-being-published.md),
[0052](../phase-3-text/0052-the-box-rounds-half-up-and-the-markup-names-its-face.md),
[0053](../phase-3-text/0053-what-linux-and-macos-said.md),
[0054](../phase-3-text/0054-a-hundred-slides-at-any-zoom.md),
[0055](../phase-3-text/0055-the-website-installs-what-it-documents.md),
[0059](0059-the-publish-job-installs-nothing.md),
[0061](0061-chromium-153-draws-what-151-drew.md) and
[0065](0065-the-runner-image-is-part-of-the-baseline.md), each where it accepted a red run.**

## What was failing

On the morning of 25 December, 18 of the last 80 workflow runs had failed. GitHub notifies the
person who started a run when it fails, and a red canary opens an issue as well, so every one of
them reached the repository's owner as mail.

| runs | workflow                                | what failed                                   | cause                                                                   |
| ---- | --------------------------------------- | --------------------------------------------- | ----------------------------------------------------------------------- |
| 4    | `website`, on #101 and then on `main`   | Typecheck                                     | by design: the site needed an API npm would not serve until the release |
| 3    | `CI`, dispatched to record baselines    | Fidelity, the macOS job, once the probe fonts | by design: a dispatch ran every job beside the one it was for           |
| 1    | `canary`, dispatched before the release | Typecheck                                     | by design: the same site, the same missing API                          |
| 1    | `canary`, dispatched just after it      | Install, `ETARGET`                            | the registry was not serving `model` 0.5.1 yet, and 0059 did not wait   |
| 5    | `probe`, on two branches of mine        | the probe's own steps                         | a workflow and its scripts pushed without being parsed or run first     |
| 4    | `CI`, on pull requests                  | Fidelity once, Test three times               | real: a runner image that moved (0065), two findings in #101, 0068      |

Eight were red by design, one was a wait that had been decided against, five were unchecked work,
and four were the checks doing their job. Their ids are at the end.

## The rule

A red run means one thing: something is wrong, and nobody knew. Three things follow from it.

1. **A check that cannot pass yet is not a job.** It is an open question in a decision record, and
   it becomes a job on the day it can be green.
2. **A check runs only where its question has an answer.** A site that needs the next release has
   no answer from npm until that release exists.
3. **A record made on a runner is not a check of a commit,** so it does not run beside one.

## CI runs on a push and a pull request, and the release requires every job it has

`ci.yml` had a `workflow_dispatch` trigger and two jobs that ran only on one. Dispatching for
either ran all seven jobs, on a branch that was by construction not ready for the others: the
branch a baseline is recorded on has that baseline removed, so `check` fails at Fidelity.

- **`record the linux baselines` is `baselines.yml`,** the same job on its own. A hand dispatches
  it, it uploads `baselines-linux-x64` and commits nothing, and `--bootstrap` still refuses a
  platform that has a baseline (0041).
- **The macOS job is removed.** 0052 added it to ask which table CoreText reads a face's box from,
  and 0053 has the answer: `hhea`, 248 of 248, the em ratio held as 16.16 fixed point. Every run
  since has been red on `advance-quantum` and `width`, which model FreeType's whole-pixel advances
  and the reader's widths. Neither holds through CoreText, and 0053 chose not to make the gates
  aware of the platform. So the job could not be green until the reader has the four width rules
  0053 lists, and a job that cannot be green says nothing the record does not already say.
- **No job in CI has an `if`, and the release's `REQUIRED` list is every job CI has.** A job that
  runs on some runs only, or that a release may ignore, is how the two above came to be there.

What the macOS job measured stays measured. `backendFor('darwin')` and the fixed-point box are
tested on every platform (0053's mutants), and `measure-in-browser.ts` and `analyse.ts` take
`--font-dir`, so the measurement can be repeated on any machine with those faces. The job returns
as a required one, together with a CoreText reading of widths.

## The website waits for the release it needs

A pull request changes the site and the API it documents together. Until that pull request's
changeset is released, `main`'s site cannot be built from npm, and `website.yml` said that was
"red here until the release, and that red is the point". It was red on three runs of #101 and
once more on `main`.

`website.yml` gains a first job, `is a release due?`. It checks out `.changeset` alone and counts
the files a release would take, with the expression `release.yml` uses to require one. The build
needs that job and runs when it answers none. A dispatch by hand builds whatever the answer.

| event                           | a changeset is waiting                 | none is                               |
| ------------------------------- | -------------------------------------- | ------------------------------------- |
| push to `main`, pull request    | nothing is built                       | built from npm; deployed if on `main` |
| `Release` completed, successful | nothing is built: one was merged since | built from npm and deployed           |
| `Release` completed, otherwise  | nothing is built                       | nothing is built                      |
| dispatch by hand                | built from npm; deployed if on `main`  | the same                              |

GitHub's documentation is what makes a skip the right tool. "A job that is skipped will report its
status as "Success". It will not prevent a pull request from merging, even if it is a required
check." And for the deploy, which needs the build: "If a job fails or is skipped, all jobs that
need it are skipped unless the jobs use a conditional expression that causes the job to continue."
The deploy's condition calls no status function, so it does not continue.

**What the skip would have cost, and where that went.** `website.yml` was the only place the
static export was built under the path Pages serves and walked in a browser. A pull request with a
changeset would no longer have been walked at all before its release. So the walk moves to where
the site is proved against the commit itself:

| proof                                                 | before                                    | now                                                           |
| ----------------------------------------------------- | ----------------------------------------- | ------------------------------------------------------------- |
| typecheck, lint, tests, smoke, build, on the tarballs | `candidate` in CI, `prove` in the release | the same                                                      |
| the export under `BASE_PATH`, walked in Chromium      | `website.yml`, on what npm serves         | `candidate` and `prove`, on the tarballs; `website.yml` still |
| a site that needs an API no release has published     | walked after its release                  | walked before its merge and before its publish                |

Both jobs set `BASE_PATH` to the expression `website.yml` uses, install Chromium the way it does,
hold `out/index.html` to the prefix, and run `npm run check-export` in the consumer the candidate
tool built. `candidate.ts` is unchanged: it passes its environment to `npm run build`, and
`website/next.config.ts` reads the path from there.

## The canary checks the last release, and waits for it

Two things made the canary red with nothing wrong in what npm serves.

**It built `main`'s site.** Run 51741015923 was dispatched sixteen seconds before the release, on
a `main` whose site needed that release, and failed at Typecheck. The canary now runs
`git describe --abbrev=0 --match '@pptx-studio/*'` and checks that tag out before it reads
anything else. The tree it then stands on is the one the release proved its tarballs with: the
site, the manifest ranges 0051 has the release write, `.nvmrc`, and the tools the later steps run.

Without `--tags`, "`git describe` only shows annotated tags", and it selects "the tag which has the
fewest commits different from the input". An annotated tag is the only kind a release leaves:
`publish.ts` makes each with `git tag -a`, and `git push --follow-tags` pushes "annotated tags in
`refs/tags`" and no others. So a tag made by hand in passing is never taken for a release.

**It did not wait for the registry.** 0059 measured npm serving a version five minutes after
accepting it and decided that "the canary does not wait"; 0054 said a canary dispatched after a
publish "should expect one red run". This morning's release, run 51741050247, is the same
measurement again:

| time (UTC) | what happened                                                                         |
| ---------- | ------------------------------------------------------------------------------------- |
| 06:42:18   | `census` 0.1.3 is published; `model` 0.5.1 at 06:42:22 and `cli` 0.4.5 at 06:42:39    |
| 06:42:54   | the release finishes, twelve packages published                                       |
| 06:43:12   | `website.yml`, run 51741590203, starts asking for each range in its manifest          |
| 06:44:33   | `census` 0.1.3 is served, on the fifth asking                                         |
| 06:46:27   | canary 51741985577 fails: `ETARGET`, nothing matches `model@^0.5.1`, 4 min 5 s old    |
| 06:47:17   | `cli` 0.4.5 is served, 4 min 38 s after its publish; the other ten on their first ask |
| 06:47:43   | the website's install succeeds on its first attempt                                   |

The website waited and was green; the canary did not, and opened issue #102. The canary now has
the website's two steps. Each published version is asked for until the registry serves it, for up
to fifteen minutes, and an install that fails with `ETARGET` or `E404` is tried again for up to
five. Anything else fails at once, and a wait that runs out fails with the version it was waiting
for, which is the finding 0059 wanted the canary to keep.

`latest` stays. 0046's reason for it, that the manifest's caret could not reach the next minor,
went when the release began writing the ranges (0051). What is left is that `latest` is what an
install naming no version resolves, which is the thing a monitor of the registry should ask for.

**One constraint comes with this.** The steps are `main`'s and the tree is the last release's. A
change to what `canary.yml` asks of the tree meets that tree only at the next release, so a step
may ask only for what the last release's tree can answer.

## A slow mirror, and the timeouts

Reading run 51754001995 for this record showed its `Install Chromium` step taking 12 min 57 s. The
browser took six seconds. The rest was `apt`: "Fetched 22.2 MB in 12min 12s (30.3 kB/s)" from
`azure.archive.ubuntu.com`, for five font packages and three of pango. The same step took 19 s two
hours earlier. That job had a 20-minute limit, and it may also wait 20 minutes for the registry.

| job                       | limit before | now    | what it has to cover                                        |
| ------------------------- | ------------ | ------ | ----------------------------------------------------------- |
| `website.yml`, the build  | 20 min       | 40 min | 15 + 5 min of waiting, and 14 min of its own steps that day |
| `canary.yml`, the install | 15 min       | 40 min | the same two waits                                          |
| `ci.yml`, `candidate`     | 20 min       | 30 min | 1 min 33 s today, and the browser install it gains          |

## The browser's tests and Node's take turns

On 26 December `pnpm test` failed on the machine this is written on. A test of `pptx-studio render`
had taken 6.3 s, of the five a test has; alone it takes 16 ms. Vitest 5.1.2 has a pool of Node
workers and a pool of browser pages. It gives each of them `maxWorkers`, which is made for a whole
machine, and runs both at once for the projects of one `sequence.groupOrder`. Every project was in
group 0. `cli` and `tools` are now in group 1, which starts when the browser's tests are done.

|          | the suite | `packages/cli/src/render/render.test.ts`  | the slowest test in it       |
| -------- | --------- | ----------------------------------------- | ---------------------------- |
| together | 49 s      | 14.2 s, and 21.3 s in the run that failed | 2.1 s, and 6.3 s in that run |
| in turn  | 61 s      | 1.1 s                                     | 0.1 s                        |

The suite is 12 s longer. No timeout changed.

## The probe branches

Five runs were mine and were not checks at all: branches pushed with a workflow that ran on a push
to them, to measure a runner. Their failures were the probe's own. A test failed, a file it was to
copy had not been written, a script named a deck that is not in the corpus, and once the workflow
file did not parse. Nothing had read them before GitHub did.

`tools/release/gate.test.ts` now names the five workflow files that may exist, so a sixth fails
`pnpm check` until it has tests there. A workflow file is parsed by those tests, and a script that
is added to one or changed is run by them, here, before it is pushed. A measurement that needs a
runner is a workflow on `main` that passed that, as `baselines.yml` is.

## Recording after a Chromium update

This replaces steps 2 and 3 of 0061's procedure. CI runs on a pull request and on `main`, so a
branch with no pull request runs nothing when it is pushed.

1. Move Playwright. On Windows, remove both `win32-x64` files and record them again with
   `pnpm fidelity --record` and `pnpm gate3 --record`. Measure `font-metrics.json` here with
   `tools/ground-truth/fonts/metrics/measure-in-browser.ts` and `analyse.ts … --fixture`, which is
   what the probe-fonts job derives again on its own runner.
2. Remove both `linux-x64` files, commit, and push the branch. Do not open the pull request.
3. Dispatch `baselines` on the branch, download `baselines-linux-x64`, and commit it with the
   manifest it wrote.
4. Open the pull request. Its first CI run is the first run the branch has had.

## The tests

`tools/release/gate.test.ts` parses all five workflows and runs eight of their scripts: under
`bash -e` as a runner does, in a directory and a git configuration of its own, with `npm`, `sleep`
and `date` replaced by functions.

- The `due` step answers none with no changeset and due with one, and fails without the folder.
- The build's and the deploy's conditions are evaluated over each event, not compared as text.
- The canary's step is run in a repository with two releases and a later commit that carries two
  tags no release made, one of another name and one that is not annotated. It stands on the second
  release, and fails where there is none. The publisher's `git tag -a` and the release's
  `--follow-tags` are held beside it.
- Each wait asks again after npm prints nothing and after it prints `E404`, and fails once its
  fifteen minutes are gone. Each install asks again after `ETARGET` and after `E404`, and fails at
  once on `ERESOLVE`.
- A job that waits for the registry has fifteen minutes beyond its waits.
- The first step of `baselines.yml` is run in a tree that holds both baselines, either, and
  neither, and each later step's condition is evaluated over what it answered. Nothing follows
  where both are held, and where one is missing its own record runs and the other's does not.

The eight are the website's count, wait and install, the canary's stand, wait, manifest and
install, and that first step. Eleven that earlier records wrote, and this one left as they were,
are parsed and not run: in the release, the gate, the step that requires a changeset, the pack,
the refusal of a `main` that moved and the digest check; in the canary, the link check, the
signature check and the two steps of its issue; in the website, the link check and the deploy's
path check.

62 mutants, one line each, 61 of the workflow files and one of the line in `publish.ts` that tags a
release: a dispatch trigger back in CI, an `if` on a job, the README counted as a changeset,
`always()` on the deploy, the `--match` or the checkout dropped from the canary, `--tags` given to
it, `--follow-tags` dropped from the release's push, `E404` dropped from a retry, `--bootstrap`
dropped from the record, a walk or its `BASE_PATH` taken out, a committed baseline read as missing,
one record run on the other's answer, a step that runs whatever the first step answered. 62 of 62
are killed, each by a test of what it broke.

## The shell a step runs in, and what stops it

The first full check of this branch failed on two of these tests, and on nothing they assert:
`Test timed out in 5000ms`. A test that runs a step starts one to three shells and each shell a
dozen processes, which on Windows is seconds. Alone, the slowest took 6.7 s in one run and 2.9 s in
another; beside the whole suite, 12.4 s. Vitest's default limit is five seconds and it cannot stop
a synchronous test: its runner fails one that overran after it has returned. So the limit that
matters is the one that stops a shell. The file gives both one minute, about five times the slowest
test measured beside the suite, and a test asserts that it is held to that limit.

**Which bash.** A Linux runner gives a step that names no shell `bash -e {0}`, and on Windows
GitHub uses "the bash shell included with Git for Windows". From a PowerShell terminal on this
machine `bash` is `C:\Windows\system32\bash.exe`, the launcher of the Windows Subsystem for Linux,
and Git's own is not on the path. The test ran whichever `bash` the path held. On Windows it now
asks `git --exec-path`, which ends `<root>/<arch>/libexec/git-core`, and runs
`<root>/usr/bin/bash.exe` with `<root>/<arch>/bin` and `<root>/usr/bin` first on the path. Without
those two directories that bash finds no `date`, `grep`, `cat`, `sleep`, `wc`, `sed` or `mktemp`,
and its `find` is Windows' own.

**What stops a step.** A step that runs to its limit is stopped and thrown, never returned as a
step that failed: a stopped shell has no exit status, and `expect(status).not.toBe(0)` accepted
that. Stopping one has to end everything it started, or the next test runs beside what the last
one left. Four ways were measured on Windows, on a loop that forks without end, on a child that
sleeps, and on a shell that ignores TERM, counting what was still running afterwards.

| stopped by                                     | running beside it | forking loop          | sleeping child | ignores TERM |
| ---------------------------------------------- | ----------------- | --------------------- | -------------- | ------------ |
| Node's limit on `spawnSync`                    | nothing           | 1 of 15 left a fork   | 3 of 3 left    | not measured |
| the same, then ending the shell's own children | nothing           | finds the fork        | 1 of 1 left    | not measured |
| Git's `timeout`, KILL at once                  | nothing           | 0 of 53 left anything | 0 of 1         | 0 of 1       |
| Git's `timeout`, TERM and then KILL            | nothing           | 0 of 52 left anything | 0 of 5         | 0 of 2       |
| the same                                       | 16 busy processes | not measured          | 1 of 6 left    | not measured |
| the same                                       | 24 busy processes | not measured          | 2 of 12 left   | not measured |
| the same                                       | 40 busy processes | not measured          | 10 of 13 left  | not measured |

A fork left by the first way had used 0.03 s of processor time and was still there 2 min 43 s
later. The second way fails on the sleeping child because its parent is a forked shell that has
already gone. Git's launcher `bin\bash.exe`, which sets the path by itself, was tried once under
Node's limit and left the shell it wraps running.

**`timeout` signals once.** `timeout` left nothing on a quiet machine, and the helper used it. The
second full check of this branch then ran while another build held all eight processors, and two
tests failed: a `sleep` was running after its step had been stopped, and the test that found it
had taken 65 s. The last three rows are that failure made again, with processes that only spin
beside the step. The limit arrives while bash is still creating the child. `timeout` signals the
process group once, the shell dies, and `timeout` exits without its KILL, because the command it
watched is gone. The child's program starts after the signal and nothing signals it again. It
holds the pipes the step's output goes to, so Node waits on them until its own limit, which is
the 65 s.

**The supervisor.** A step runs under fifteen lines of bash, `SUPERVISOR` in the test file, the
same on Windows and Linux, and `timeout` is not used. They rest on POSIX.1-2024 and on the Bash
Reference Manual, edition 5.3.

- `set -m`, in the manual: "All processes run in a separate process group." The step is started
  as a coprocess with job control on, so it and what it starts are one group, apart from the
  supervisor's.
- `fork`: "The child process shall have its own copy of the parent's file descriptors, except for
  those whose FD_CLOFORK flag is set". The step is given descriptor 8, the writing end of the
  coprocess's pipe, and nothing writes to it. Every process the step starts holds that end for as
  long as it lives.
- `read`: "If no process has the pipe open for writing, read() shall return 0 to indicate
  end-of-file." The supervisor reads the other end, with the step's limit as the time `read -t`
  is given. End of file is the system saying that nothing of the step is left, a process that was
  half made included. A `read` whose time is up "returns a status greater than 128" instead.
- `kill`: a negative process ID sends the signal "to all processes … whose process group ID is
  equal to the absolute value of pid". At the limit the supervisor sends KILL to the group, and
  again every 0.2 s until the pipe reports end of file. Then it exits 124 and the helper throws.

A step that ends is waited for. The supervisor then writes a mark and exits with the step's
status, and the helper returns a status only where it finds the mark, so a supervisor that failed
cannot pass for a step that failed.

Three things in it are measured, on bash 5.3.15, because the manual does not say them or says
otherwise.

- **Bash forgets a coprocess that has ended.** Half a second after `coproc { exit 3; }`,
  `COPROC_PID` and `COPROC` are unset, with job control and without. So the step waits for a line
  before it starts, and the supervisor sends the line once it has kept the process ID and the
  descriptor. Without that wait a step that ends at once was still caught, 40 of 40 on a quiet
  machine and 40 of 40 beside 24 busy processes. The wait is there so that the order does not
  rest on speed, which is what failed above.
- **Bash reports a job that a signal killed.** The manual has it that under `set -m`, "When a
  background job completes, the shell prints a line containing its exit status." Run from a
  script, bash printed nothing for a step that exits, 10 of 10, and `Killed coproc COPROC …` for a
  step that kills its own shell, 20 of 20, on standard error, which is the step's. The supervisor
  sends its own standard error to `/dev/null` once the step is started: 0 of 20.
- **One KILL is not enough on Windows.** A prototype that signalled the group once left a process
  in 12 of 12 runs of a step that starts a `sleep` in a loop, with nothing running beside it, and
  each run then held Node until its limit. The same single KILL left nothing on a child that
  sleeps, 12 of 12, or on a loop that forks, 12 of 12.

**Standard input.** A runner closes a step's standard input at once. Its `ProcessInvoker.cs` has
"Close the input stream. This is done to prevent commands from blocking the build waiting for
input from the user." The step is given `/dev/null`, and a test runs `cat` to its end.

**What a step is handed.** Its three standard descriptors, and 8. In a step, `ls /proc/$$/fd` lists
0, 1, 2 and 8. Descriptor 3 is the supervisor's copy of its own standard output, and it is closed
for the step. Left open it is listed too, and a step that runs `echo kept >&3` prints the word and
ends 0, where it otherwise ends 1 with `3: Bad file descriptor`. A test asks a step which of 3 to 9
it holds, and the answer is 8. Nothing comes down from above the supervisor: Node 26.15.1 starts
with "Make inherited handles noninheritable", a call to libuv's `uv_disable_stdio_inheritance`,
whose own comment is "Set the CLOEXEC flag on all open descriptors."

**What it left.** Measured on Windows, eight processors, with the text the test file holds. The
steps that are stopped have a limit of 0.5 s.

| a step that                                              | running beside it | what was left                              | returned after |
| -------------------------------------------------------- | ----------------- | ------------------------------------------ | -------------- |
| exits 3 with a line on each stream                       | nothing           | status 3 and both lines, 5 of 5            | 86–114 ms      |
| kills its own shell                                      | nothing           | status 137 and no output, 5 of 5           | 85–141 ms      |
| exits 7 and leaves a child that sleeps 0.3 s             | nothing           | status 7, once the child had ended, 5 of 5 | 451–528 ms     |
| loops, or loops and ignores TERM                         | nothing           | nothing, 5 of 5 each                       | 569–615 ms     |
| waits for a child, or ends and leaves one                | nothing           | nothing, 5 of 5 each                       | 566–640 ms     |
| is starting a hundred `sleep`s                           | nothing           | nothing, 5 of 5                            | 789–826 ms     |
| runs `node`, or a `node` that has started one of its own | nothing           | nothing, 5 of 5 and 2 of 2                 | 577–649 ms     |
| waits for a child, or ends and leaves one                | 24 busy processes | nothing, 12 of 12 each                     | 2.6–5.7 s      |
| is starting a hundred `sleep`s                           | 24 busy processes | nothing, 12 of 12                          | 2.5–5.4 s      |
| waits for a child                                        | 40 busy processes | nothing, 13 of 13                          | 4.1–7.6 s      |

Beside 24 and 40 busy processes `timeout` had left the child in 2 of 12 and 10 of 13. The file's 86
tests take 15 to 18 s here; under `timeout`, when two of its 75 listed processes through
PowerShell, they took 31 to 41 s.

**What it cannot reach.** A process that has left the group, or a step that has used descriptor
8, is outside it. Three such steps were run twice each with Node's limit at 8 s: one closes 8 and
sleeps, one writes a line to 8 and sleeps, and one turns job control on and starts a `sleep` in a
group of its own. In all six runs the `sleep` was left, the supervisor did not return, and Node's
limit ended it with `ETIMEDOUT`. In the test file that limit comes a minute after the step's, so
the test fails for its time as well. No step in the five workflows starts a process in the
background or names a descriptor above 2.

**Mutants of the runner.** 22, each one change to `SUPERVISOR` or to the helper around it, and 19
are killed.

| the test that fails                       | the mutants it kills                                                                                                        |
| ----------------------------------------- | --------------------------------------------------------------------------------------------------------------------------- |
| a step that runs past its limit is thrown | no KILL; job control off; a `read` whose time is up taken for the end; the step's limit ignored; a stopped step returned    |
| the same                                  | Node's limit no later than the step's                                                                                       |
| the same, of a step that ignores TERM     | TERM in place of KILL                                                                                                       |
| the same, of a step that waits            | KILL to the shell and not to its group                                                                                      |
| the same, of a step starting processes    | one KILL and then a wait; one KILL and then the exit                                                                        |
| a test is given the time a shell is       | `vi.setConfig` removed                                                                                                      |
| a step a signal killed                    | the status replaced by 0; the notice left on standard error                                                                 |
| a step has nothing to read                | `</dev/null` removed; Git's directories left off the path, which shows from PowerShell alone, where `cat` is then not found |
| a step holds descriptor 8 and no other    | `3>&-` removed; `8>&1` removed                                                                                              |
| a stopped step after a setup that ended   | the mark never removed                                                                                                      |
| the canary fails with no release in reach | the step run without `-e`                                                                                                   |

Three survive.

- **The step does not wait for its line.** Nothing measured changes: 80 of 80 above. What goes is
  an order bash does not promise, and a test of it would rest on speed.
- **The supervisor runs without `-e`.** No step can make one of the supervisor's own commands fail,
  so a test has nothing to give it. `-e` is kept for a `coproc` or an `exec` that fails, which
  would otherwise go on to write the mark.
- **The helper returns a status that comes beside an error from Node.** One case of that was found:
  Node's limit passing while a process out of the supervisor's reach holds the output, and by then
  the test is past its own time. A step that prints two megabytes, where Node keeps one, is ended
  by Node with `ENOBUFS` and no status, 10 of 10, and nothing of it was left. The clause is kept
  because a status beside an error is not a result.

## Verification

- `tools/release/gate.test.ts`, 86 tests, is green from Git Bash and from PowerShell, where the
  `bash` on the path is the launcher of the Windows Subsystem for Linux.
- Mutants: 62 of 62 of the workflows, and 19 of 22 of the step runner with the three accounted for
  above.
- `pnpm check` is green on Windows: 118 test files, 4,754 tests.
- CI 51788529347, on the pull request, was the step runner's first run on Linux: `ubuntu-26.04`,
  image 20261214.36.1, 118 test files and 4,747 tests, before the last seven were written. Its
  `candidate` installed Chromium in 20 s and walked the export in 9 s.
- `website` 51788529336, on the pull request: no release was due, and the site was built from npm
  and not deployed.
- `canary` 51789771309, dispatched on the branch: it stood on `0370a7e`, the last release, was
  served all twelve versions at the first asking, and found 87 versions with provenance, 12
  deprecated and none with neither.
- `website` 51789775581, dispatched on the branch: built under the repository's name, walked, and
  not deployed, the branch not being `main`.
- `baselines.yml` cannot be dispatched before it is on `main`. Its first run is after the merge,
  on a tree that holds both baselines.

## Open questions

1. **A CoreText reading of widths.** 0053's four classes are unmeasured beyond their counts, and
   until they are read the reader's widths on macOS differ from the browser's on 82 of 247 faces.
   A macOS job belongs with that work, as a required one.
2. **`apt` is inside three jobs that gate.** `check`, `candidate` and the release's `prove` each run
   `playwright install --with-deps`, which fetches fonts from the runner's Ubuntu mirror. One run
   on record was slow by twelve minutes; none has failed on it. An image or a cache that carries
   the fonts would take the mirror out, and would also pin faces the Linux baselines read.
3. **The canary's tools are the last release's.** A fix to `tools/release/registry/attestations.ts`
   reaches the canary with the next release, not with its merge.
4. **A package change with no changeset that the site needs** is never released, and `website.yml`
   sees it only on a pull request opened while no release is due.
5. **The release has not walked the export.** `prove` gains the steps the candidate ran in
   51788529347, and the tests hold the two alike. Its `BASE_PATH` is the expression run 51789775581
   evaluated on a dispatch, which is how a release is started. Its own first walk is the next
   release. `next.config.ts` refuses a path that is not `/<segment>`, so a wrong one stops `prove`
   before anything is published.
6. **The step runner needs bash 4.0.** Its NEWS lists the `coproc` reserved word, a `read -t` that
   "now supports fractional timeout values", and a `read` that "returns an exit status greater than
   128" when it times out. The runner images and Git for Windows carry bash 5. macOS ships 3.2,
   where the supervisor stops at `coproc` and every test that runs a step throws.
7. **Eleven scripts are read and not run.** Each has done its work on a runner since it was
   written: the release's five in run 51741050247, and the step that opens the canary's issue in
   run 51741985577. One is run by a test when it is next changed, and until then a slip in one
   shows on a runner first.

## The runs

`website`: 51702193960, 51704265217, 51707937949, 51708801093. `CI` by dispatch: 51619408536,
51701259014, 51742332084. `canary`: 51741015923, 51741985577. `probe`: 51704267260, 51704758887,
51706649804, 51743103595, 51745913474. `CI` on pull requests: 51297090303, 51702194044,
51704265153, 51744559026.
