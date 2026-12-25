/**
 * The release gate names jobs, so the names have to be the ones CI runs.
 *
 * The gate refuses a name it cannot find rather than passing vacuously, so a
 * rename costs a failed dispatch instead of an unguarded publish. This turns
 * that into a failed test, which is cheaper to read. ADR 0046.
 */

import { execFileSync, spawnSync } from 'node:child_process';
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, delimiter, dirname, join, resolve } from 'node:path';

import { parse } from 'yaml';
import { describe, expect, it, vi } from 'vitest';

import { repoPath } from '../repo/root.ts';

interface Step {
  readonly name?: string;
  readonly id?: string;
  readonly if?: string;
  readonly run?: string;
  readonly uses?: string;
  readonly with?: Readonly<Record<string, unknown>>;
  readonly env?: Readonly<Record<string, string>>;
  readonly 'working-directory'?: string;
}

interface Job {
  readonly name?: string;
  readonly needs?: string | readonly string[];
  readonly if?: string;
  readonly 'runs-on'?: string;
  readonly 'timeout-minutes'?: number;
  readonly permissions?: Readonly<Record<string, string>>;
  readonly env?: Readonly<Record<string, string>>;
  readonly outputs?: Readonly<Record<string, string>>;
  readonly steps?: readonly Step[];
}

interface Workflow {
  readonly on?: Readonly<Record<string, unknown>>;
  readonly permissions?: Readonly<Record<string, string>>;
  readonly env?: Readonly<Record<string, string>>;
  readonly jobs: Readonly<Record<string, Job>>;
}

function workflow(file: string): Workflow {
  return parse(readFileSync(repoPath(`.github/workflows/${file}`), 'utf8')) as Workflow;
}

const ci = workflow('ci.yml');
const release = workflow('release.yml');
const canary = workflow('canary.yml');
const website = workflow('website.yml');
const baselines = workflow('baselines.yml');

const jobNames = (w: Workflow): string[] =>
  Object.entries(w.jobs).map(([id, job]) => job.name ?? id);

const triggers = (w: Workflow): string[] => Object.keys(w.on ?? {}).sort();

const stepsOf = (job: Job | undefined): readonly Step[] => job?.steps ?? [];

const ranBy = (steps: readonly Step[], pattern: RegExp): number =>
  steps.findIndex((step) => pattern.test(step.run ?? ''));

const scriptOf = (job: Job | undefined, pattern: RegExp): string | undefined =>
  stepsOf(job).find((step) => pattern.test(step.run ?? ''))?.run;

const gateStep = release.jobs['prove']?.steps?.find((step) => step.env?.['REQUIRED'] !== undefined);
const required = (gateStep?.env?.['REQUIRED'] ?? '')
  .split('\n')
  .map((line) => line.trim())
  .filter((line) => line !== '');

interface Scratch {
  /** Bash function bodies that stand in for the commands they are named for. */
  readonly fakes?: Readonly<Record<string, string>>;
  /** Files the step finds, by path under the directory it runs in. */
  readonly files?: Readonly<Record<string, string>>;
  /** Bash run in that directory before the step. */
  readonly before?: string;
  /** Bash run in that directory after the step, whatever the step made of it. */
  readonly after?: string;
  /** Milliseconds each shell is given, for the test that stops one on purpose. */
  readonly limitMs?: number;
}

interface Ran {
  readonly status: number;
  readonly output: string;
  readonly outputs: string;
  readonly summary: string;
  readonly after: string;
}

/** A shell here takes seconds where a process is slow to start; one that waits for real is stopped. */
const STEP_TIMEOUT_MS = 60_000;

// No timer can stop a synchronous test, so the limit that stops a shell is the one a test is held to.
vi.setConfig({ testTimeout: STEP_TIMEOUT_MS });

interface Shell {
  readonly bash: string;
  readonly env: NodeJS.ProcessEnv;
}

/** The `bash` a Linux runner gives a step; on Windows Git's own, with Git's programs first on the path. */
function runnerShell(): Shell {
  if (process.platform !== 'win32') return { bash: 'bash', env: process.env };
  // `git --exec-path` ends `<root>/<arch>/libexec/git-core`; the shell and its tools are in `<root>/usr/bin`.
  const core = execFileSync('git', ['--exec-path'], { encoding: 'utf8' }).trim();
  const tools = resolve(core, '../../../usr/bin');
  const bash = join(tools, 'bash.exe');
  if (!existsSync(bash)) throw new Error(`Git for Windows keeps nothing at ${bash}`);
  const path = Object.keys(process.env).find((name) => name.toLowerCase() === 'path') ?? 'PATH';
  const first = [resolve(core, '../../bin'), tools, process.env[path] ?? ''].join(delimiter);
  return { bash, env: { ...process.env, [path]: first } };
}

const SHELL = runnerShell();

/** What the supervisor exits with once it has stopped a step: the status coreutils' `timeout` gives. */
const STOPPED = 124;

/** Bash that runs `$2` as a step for at most `$1` seconds, and ends all the step started (ADR 0069). */
const SUPERVISOR = [
  'set -e -m',
  'exec 3>&1',
  // Whatever the step starts inherits descriptor 8, one end of a pipe that nothing writes to.
  'coproc { read -r _; exec "$BASH" -e -c "$2" 8>&1 1>&3 3>&- </dev/null; }',
  'step=$COPROC_PID',
  // Under `-m` bash prints a line when a job ends, and its standard error is the step's.
  'exec 9<&"${COPROC[0]}" 2>/dev/null',
  // The step starts at this line, since bash unsets COPROC once a coprocess has ended.
  'echo >&"${COPROC[1]}"',
  // End of file on 9 means nothing holds 8 any more; `read` answers above 128 when its time is up.
  'gone() { read -r -t "$1" -u 9 _ || (( $? <= 128 )); }',
  'if ! gone "$1"; then',
  // One signal misses a process that is still being created, so the group is killed until 9 ends.
  '  until kill -KILL -- "-$step"; gone 0.2; do :; done',
  `  exit ${STOPPED}`,
  'fi',
  'status=0',
  'wait "$step" || status=$?',
  ': > "$SCRATCH/ended"',
  'exit "$status"',
].join('\n');

/** Run a step's script as a runner would, `bash -e`, in a directory and a git configuration of its own. */
function runStep(script: string | undefined, scratch: Scratch = {}): Ran {
  const root = mkdtempSync(join(tmpdir(), 'workflow-step-'));
  const work = join(root, 'work');
  for (const [path, text] of Object.entries({ '.keep': '', ...scratch.files })) {
    mkdirSync(dirname(join(work, path)), { recursive: true });
    writeFileSync(join(work, path), text);
  }
  mkdirSync(join(root, 'temp'));
  for (const file of ['outputs', 'summary', 'gitconfig']) writeFileSync(join(root, file), '');
  const env = {
    ...SHELL.env,
    SCRATCH: root,
    RUNNER_TEMP: join(root, 'temp'),
    GITHUB_OUTPUT: join(root, 'outputs'),
    GITHUB_STEP_SUMMARY: join(root, 'summary'),
    GIT_CONFIG_GLOBAL: join(root, 'gitconfig'),
    GIT_CONFIG_NOSYSTEM: '1',
    GIT_AUTHOR_NAME: 'a test',
    GIT_AUTHOR_EMAIL: 'test@example.invalid',
    GIT_COMMITTER_NAME: 'a test',
    GIT_COMMITTER_EMAIL: 'test@example.invalid',
  };
  const limit = scratch.limitMs ?? STEP_TIMEOUT_MS;
  const ended = join(root, 'ended');
  const bash = (text: string): { status: number; output: string } => {
    const supervised = ['-c', SUPERVISOR, 'supervisor', String(limit / 1000), text];
    // Node's own limit is for a step out of the supervisor's reach, and comes a test's time later.
    const result = spawnSync(SHELL.bash, supervised, {
      cwd: work,
      encoding: 'utf8',
      env,
      timeout: limit + STEP_TIMEOUT_MS,
      killSignal: 'SIGKILL',
    });
    const finished = existsSync(ended);
    rmSync(ended, { force: true });
    if (result.error !== undefined || result.status === null || !finished) {
      const stopped =
        result.status === STOPPED
          ? 'stopped at its limit, with all it had started'
          : `its supervisor exited ${result.status}: ${result.stderr}`;
      const why = result.error?.message ?? result.signal ?? stopped;
      throw new Error(`a shell given ${limit / 1000} s did not run to its end: ${why}`);
    }
    return { status: result.status, output: `${result.stdout}${result.stderr}` };
  };
  const fakes = Object.entries(scratch.fakes ?? {})
    .map(([name, body]) => `${name}() {\n${body}\n}`)
    .join('\n');
  try {
    if (scratch.before !== undefined) {
      const prepared = bash(scratch.before);
      if (prepared.status !== 0) throw new Error(`the scratch setup failed:\n${prepared.output}`);
    }
    const ran = bash(`${fakes}\n${script ?? 'exit 99'}`);
    const after = scratch.after === undefined ? '' : bash(scratch.after).output;
    const read = (file: string): string => readFileSync(join(root, file), 'utf8');
    return { ...ran, outputs: read('outputs'), summary: read('summary'), after };
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
}

/** A clock that jumps ten minutes at every reading, so a deadline passes without a wait. */
const JUMPING_CLOCK = [
  'now=$(( $(cat "$SCRATCH/clock" 2>/dev/null || echo 0) + 600 ))',
  'echo "$now" > "$SCRATCH/clock"',
  'echo "$now"',
].join('\n');

/** A `sleep` that returns at once and keeps what it was asked for. */
const NO_SLEEP = 'echo "$1" >> "$SCRATCH/slept"';
const SLEPT = 'cat "$SCRATCH/slept" 2>/dev/null || true';

type Scope = Readonly<Record<string, unknown>>;

/** What an `if` made of names, strings, `==`, `!=`, `&&`, `||` and brackets comes to. */
function holds(expression: string, scope: Scope): boolean {
  const tokens = expression.match(/'[^']*'|[()]|==|!=|&&|\|\||[\w.]+/g) ?? [];
  if (tokens.join('') !== expression.replace(/\s+/g, '')) {
    throw new Error(`an operator this reads no meaning into: ${expression}`);
  }
  let at = 0;
  const take = (): string => {
    const token = tokens[at];
    if (token === undefined) throw new Error(`the expression ends early: ${expression}`);
    at += 1;
    return token;
  };
  function value(): unknown {
    const token = take();
    if (token === '(') {
      const inner = either();
      if (take() !== ')') throw new Error(`an unclosed bracket: ${expression}`);
      return inner;
    }
    if (token.startsWith("'")) return token.slice(1, -1);
    return token
      .split('.')
      .reduce<unknown>(
        (from, key) =>
          typeof from === 'object' && from !== null
            ? (from as Record<string, unknown>)[key]
            : undefined,
        scope,
      );
  }
  function compared(): unknown {
    const left = value();
    const operator = tokens[at];
    if (operator !== '==' && operator !== '!=') return left;
    at += 1;
    return (left === value()) === (operator === '==');
  }
  function both(): unknown {
    let all = compared();
    while (tokens[at] === '&&') {
      at += 1;
      const next = compared();
      all = Boolean(all) && Boolean(next);
    }
    return all;
  }
  function either(): unknown {
    let any = both();
    while (tokens[at] === '||') {
      at += 1;
      const next = both();
      any = Boolean(any) || Boolean(next);
    }
    return any;
  }
  const result = either();
  if (at !== tokens.length) throw new Error(`unread: ${tokens.slice(at).join(' ')}`);
  return Boolean(result);
}

/** A status function in a job's `if`, which is what lets it run after a job it needs was skipped. */
const STATUS_FUNCTION = /\b(?:always|cancelled|failure|success)\(\)/;

describe('the release gate', () => {
  it('names jobs that CI actually declares', () => {
    expect(required.length).toBeGreaterThan(0);
    for (const name of required) expect(jobNames(ci), name).toContain(name);
  });

  it('requires the gate that consumes the candidate tarballs', () => {
    expect(required).toContain('the packages this commit would publish');
  });

  it('does not require anything that reaches the registry', () => {
    // The deadlock: a monitor of what is published cannot gate the release that
    // would fix it. `canary.yml` exists so this list cannot name one.
    for (const name of jobNames(canary)) expect(required).not.toContain(name);
  });

  it('requires the fixture every reader test re-derives to hold on a Windows runner', () => {
    const job = ci.jobs['probe-fonts'];
    expect(required).toContain(job?.name);
    expect(job?.['runs-on']).toMatch(/^windows/);
    const runs = (job?.steps ?? []).map((step) => step.run ?? '');
    expect(
      runs.some((run) => run.includes('--fixture corpus/ground-truth/font-metrics.json')),
    ).toBe(true);
    expect(
      runs.some((run) =>
        run.includes('git diff --exit-code -- corpus/ground-truth/font-metrics.json'),
      ),
    ).toBe(true);
  });

  it('builds the reader it scores from this commit, never from a cache', () => {
    // A replayed `dist` scores the previous reader, and every one of these jobs
    // scores `packages/cli/dist`. ADR 0044, closed in ADR 0052.
    for (const id of ['real-faces', 'probe-fonts']) {
      const build = ci.jobs[id]?.steps?.find((step) => /turbo run build/.test(step.run ?? ''));
      expect(build?.run, id).toContain('--force');
    }
  });
});

describe('no run is red by design', () => {
  it('knows every workflow, so none arrives without a test here', () => {
    const files = readdirSync(repoPath('.github/workflows')).sort();
    expect(files).toEqual(['baselines.yml', 'canary.yml', 'ci.yml', 'release.yml', 'website.yml']);
  });

  it('runs CI on a push to main and on a pull request, and on nothing a hand starts', () => {
    expect(triggers(ci)).toEqual(['pull_request', 'push']);
    expect(ci.on?.['push']).toEqual({ branches: ['main'] });
  });

  it('gives CI no job that only some of its runs run', () => {
    for (const [id, job] of Object.entries(ci.jobs)) expect(job.if, id).toBeUndefined();
  });

  it('requires every job CI has', () => {
    expect([...required].sort()).toEqual(jobNames(ci).sort());
  });
});

describe('the baselines a runner records', () => {
  const recording = baselines.jobs['record-linux-baselines'];
  const runs = stepsOf(recording).map((step) => step.run ?? '');
  const asking = scriptOf(recording, /needed=/);
  /** The files the first step looks for: the fidelity baseline, then Gate 3's. */
  const sought = [...(asking ?? '').matchAll(/\[ -f (\S+) \]/g)].map((found) => found[1] ?? '');
  const READY = ['pnpm/action-setup', 'actions/setup-node', 'Install', 'Build', 'Install Chromium'];
  const FIDELITY = ['Record the fidelity baseline', 'Report'];
  const GATE3 = ['Record the Gate 3 baseline'];
  const UPLOAD = ['actions/upload-artifact'];

  /** The steps that run after the first in a tree that holds the baselines at `held`. */
  const followedWith = (held: readonly number[]): readonly string[] => {
    const files = Object.fromEntries(held.map((at) => [sought[at] ?? '', '{}'] as const));
    const asked = runStep(asking, { files });
    if (asked.status !== 0) throw new Error(`the first step failed:\n${asked.output}`);
    const outputs: Record<string, string> = {};
    for (const line of asked.outputs.trim().split('\n')) {
      const [name = '', value = ''] = line.split('=');
      outputs[name] = value;
    }
    const steps = stepsOf(recording);
    const first = steps.findIndex((step) => step.run === asking);
    const scope = { steps: { [steps[first]?.id ?? '']: { outputs } } };
    return steps
      .slice(first + 1)
      .filter((step) => step.if === undefined || holds(step.if, scope))
      .map((step) => step.name ?? (step.uses ?? '').split('@')[0] ?? '');
  };

  it('are recorded when a hand asks, and by nothing else', () => {
    expect(triggers(baselines)).toEqual(['workflow_dispatch']);
    expect(Object.keys(baselines.jobs)).toEqual(['record-linux-baselines']);
  });

  it('are not a job in CI, where the release gate would read them', () => {
    for (const name of jobNames(baselines)) {
      expect(jobNames(ci)).not.toContain(name);
      expect(required).not.toContain(name);
    }
  });

  it('are written through --bootstrap, which refuses a platform that has one', () => {
    expect(runs).toContain('pnpm fidelity --record --bootstrap');
    expect(runs).toContain('pnpm gate3 --record --bootstrap');
  });

  it("are looked for beside the baselines of Windows, under the name of the runner's platform", () => {
    expect(new Set(sought).size).toBe(2);
    for (const path of sought) {
      expect(basename(path)).toBe('expected.linux-x64.json');
      expect(readdirSync(repoPath(dirname(path)))).toContain('expected.win32-x64.json');
    }
  });

  it.each([
    ['both', [0, 1], []],
    ['the fidelity baseline alone', [0], [...READY, ...GATE3, ...UPLOAD]],
    ["Gate 3's alone", [1], [...READY, ...FIDELITY, ...UPLOAD]],
    ['neither', [], [...READY, ...FIDELITY, ...GATE3, ...UPLOAD]],
  ])(
    'are recorded where they are missing, and nothing else is: a tree with %s',
    (_, held, steps) => {
      expect(followedWith(held)).toEqual(steps);
    },
  );

  it('are named in the summary of a run that had nothing to record', () => {
    const files = Object.fromEntries(sought.map((path) => [path, '{}'] as const));
    expect(runStep(asking, { files }).summary.match(/nothing to record\.$/gm)).toHaveLength(2);
  });

  it('are uploaded and never committed', () => {
    expect(baselines.permissions).toEqual({ contents: 'read' });
    expect(recording?.permissions).toBeUndefined();
    const checkout = stepsOf(recording).find((step) => /actions\/checkout/.test(step.uses ?? ''));
    expect(checkout?.with?.['persist-credentials']).toBe(false);
    expect(runs.some((run) => /git (?:commit|push)/.test(run))).toBe(false);
    const upload = stepsOf(recording).find((step) =>
      /actions\/upload-artifact/.test(step.uses ?? ''),
    );
    expect(upload?.with?.['if-no-files-found']).toBe('error');
    const path = upload?.with?.['path'];
    const uploaded = typeof path === 'string' ? path.trim().split('\n') : [];
    expect(uploaded).toEqual([...sought, 'corpus/ground-truth/manifest.json']);
  });
});

describe('the image a job runs on', () => {
  it('is named by version in every workflow, so only a commit can move it', () => {
    const files = readdirSync(repoPath('.github/workflows')).filter((f) => f.endsWith('.yml'));
    expect(files).toEqual(expect.arrayContaining(['ci.yml', 'release.yml', 'website.yml']));
    for (const file of files) {
      for (const [id, job] of Object.entries(workflow(file).jobs)) {
        expect(job['runs-on'], `${file}: ${id}`).toMatch(/^(ubuntu|windows|macos)-\d+(\.\d+)?$/);
      }
    }
  });
});

describe('the oldest Node the packages name', () => {
  const floors = readdirSync(repoPath('packages')).map((dir) => {
    const manifest = readFileSync(repoPath(`packages/${dir}/package.json`), 'utf8');
    return (JSON.parse(manifest) as { engines: { node: string } }).engines.node;
  });
  const [floor = ''] = floors;
  const steps = ci.jobs['candidate']?.steps ?? [];

  it('is the same in every package', () => {
    expect(floor).toMatch(/^>=\d+\.\d+\.\d+$/);
    expect(new Set(floors).size).toBe(1);
  });

  it('runs the packed packages in CI, as a library and as a command', () => {
    const chosen = steps.findIndex((step) => step.with?.['node-version'] !== undefined);
    expect(`>=${String(steps[chosen]?.with?.['node-version'])}`).toBe(floor);
    const packed = steps.findIndex((step) => step.run?.includes('candidate.ts'));
    expect(packed).toBeGreaterThan(-1);
    expect(chosen).toBeGreaterThan(packed);
    expect(steps[chosen + 1]?.run).toMatch(/^node smoke\.mjs\nnode_modules\/\.bin\/pptx-studio /);
  });

  it('is what the command is compiled for and what the site tells a reader', () => {
    const major = /^>=(\d+)/.exec(floor)?.[1];
    const said = (file: string, pattern: RegExp): string | undefined =>
      pattern.exec(readFileSync(repoPath(file), 'utf8'))?.[1];
    expect(said('packages/cli/tsdown.config.ts', /target: 'node(\d+)'/)).toBe(major);
    for (const file of [
      'content/docs/cli.mdx',
      'content/docs/index.mdx',
      'src/landing/install.tsx',
    ])
      expect(said(`website/${file}`, /Node (\d+) or newer/), file).toBe(major);
  });
});

/** A line that runs the tool, as opposed to prose that names it. */
const INSTALLS = /^\s*(?:npm|pnpm|npx)\s/m;
const runsATool = (job: Job | undefined): boolean =>
  (job?.steps ?? []).some((step) => INSTALLS.test(step.run ?? ''));
const usesAnAction = (job: Job | undefined): boolean =>
  (job?.steps ?? []).some((step) => step.uses !== undefined);

/** Seconds a job may spend waiting for the registry, read from the deadlines its steps set. */
const waitsOf = (job: Job | undefined): number =>
  stepsOf(job)
    .flatMap((step) => [
      ...(step.run ?? '').matchAll(/deadline=\$\(\( \$\(date \+%s\) \+ (\d+) \)\)/g),
    ])
    .reduce((sum, [, seconds]) => sum + Number(seconds), 0);

/** The slowest a job's own steps have run, 51754001995: fourteen minutes, twelve of them in apt. */
const OWN_STEPS_S = 15 * 60;

const WAIT = /Wait until the registry serves/;
const waitOf = (job: Job | undefined): string | undefined =>
  stepsOf(job).find((step) => WAIT.test(step.name ?? ''))?.run;
const installOf = (job: Job | undefined): string | undefined => scriptOf(job, /until npm install /);

/** What each wait asks about: the canary, every package of the release; the website, its manifest. */
const WAITS = [
  {
    file: 'canary.yml',
    script: waitOf(canary.jobs['published']),
    files: {
      'packages/a/package.json': '{ "name": "@pptx-studio/a", "version": "1.2.3" }',
      'packages/b/package.json': '{ "name": "@pptx-studio/b", "version": "0.4.0" }',
      'packages/c/package.json':
        '{ "name": "@pptx-studio/c", "version": "9.9.9", "private": true }',
    },
    early: '@pptx-studio/a@1.2.3',
    late: '@pptx-studio/b@0.4.0',
    never: '@pptx-studio/c',
  },
  {
    file: 'website.yml',
    script: waitOf(website.jobs['build']),
    files: {
      'package.json':
        '{ "dependencies": { "@pptx-studio/a": "^1.2.3", "@pptx-studio/b": "^0.4.0", "next": "16.5.3" } }',
    },
    early: '@pptx-studio/a@^1.2.3',
    late: '@pptx-studio/b@^0.4.0',
    never: 'next',
  },
] as const;

/** An `npm view` that serves `late` from its third asking, with the two answers npm gives before. */
const servesLate = (late: string): string =>
  [
    'echo "$2" >> "$SCRATCH/asked"',
    `asked=$(grep -c -F -x '${late}' "$SCRATCH/asked" || true)`,
    `if [ "$2" = '${late}' ] && [ "$asked" -eq 1 ]; then return 0; fi`,
    `if [ "$2" = '${late}' ] && [ "$asked" -eq 2 ]; then echo 'npm error code E404' >&2; return 1; fi`,
    'echo "\\"${2##*@}\\""',
  ].join('\n');

describe('the shell a step runs in', () => {
  it('is given the time its test is given, since no timer could cut the test short', ({ task }) => {
    expect(task.timeout).toBe(STEP_TIMEOUT_MS);
  });

  it('ends a step a signal killed with the status a shell gives it, and no word of its own', () => {
    expect(runStep('kill -KILL $$')).toMatchObject({ status: 128 + 9, output: '' });
  });

  it('gives a step nothing to read, as a runner does by closing its standard input', () => {
    expect(runStep('cat')).toMatchObject({ status: 0, output: '' });
  });

  it('gives a step descriptor 8 to be watched by, and no other from 3 to 9', () => {
    const held = 'for n in {3..9}; do if { true >&"$n"; } 2>/dev/null; then echo "$n"; fi; done';
    expect(runStep(held)).toMatchObject({ status: 0, output: '8\n' });
  });

  // Each runs ninety seconds if nothing stops it: longer than Node waits for one, and not for ever.
  it.each([
    ['runs past its limit', 'while (( SECONDS < 90 )); do :; done'],
    ['ignores being told to end', "trap '' TERM; while (( SECONDS < 90 )); do :; done"],
    ['waits for a child', 'sleep 90 & wait'],
    ['ends and leaves a child running', 'sleep 90 & exit 0'],
    ['is still starting processes', 'for n in {1..100}; do sleep 90 & done; wait'],
  ])(
    'stops a step that %s, with all it started, and throws rather than call it failed',
    (_, step) => {
      expect(() => runStep(step, { limitMs: 500 })).toThrow(
        /^a shell given 0\.5 s did not run to its end: stopped at its limit, with all it had started$/,
      );
    },
  );

  it('does not take a stopped step for the setup that ended before it', () => {
    expect(() => runStep('sleep 90', { limitMs: 500, before: ':' })).toThrow(
      /did not run to its end: stopped at its limit/,
    );
  });
});

describe.each(WAITS)(
  'the wait for the registry in $file',
  ({ script, files, early, late, never }) => {
    it('exists', () => {
      expect(script).toBeDefined();
    });

    it('asks for a version until it is served, whether npm says nothing or says 404', () => {
      const ran = runStep(script, {
        files,
        fakes: { npm: servesLate(late), sleep: NO_SLEEP },
        after: `${SLEPT}; cat "$SCRATCH/asked"`,
      });
      expect(ran.status, ran.output).toBe(0);
      expect(ran.output).toContain(`${early} -> `);
      expect(ran.output.split(`${late}: not served yet, asking again in 20 s`)).toHaveLength(3);
      expect(ran.output).toContain(`${late} -> `);
      expect(ran.after.split('\n').filter((line) => line === '20')).toHaveLength(2);
      expect(ran.after).not.toContain(never);
    });

    it('fails once fifteen minutes have gone, naming the version', () => {
      const ran = runStep(script, {
        files,
        fakes: { npm: 'return 0', sleep: NO_SLEEP, date: JUMPING_CLOCK },
      });
      expect(ran.status).not.toBe(0);
      expect(ran.output).toContain(
        `::error::the registry does not serve ${early} after 15 minutes`,
      );
    });
  },
);

/** An `npm install` that fails once with the code a version not yet served gives, then succeeds. */
const installsLate = (code: string): string =>
  [
    'echo asked >> "$SCRATCH/installs"',
    `if [ "$(grep -c asked "$SCRATCH/installs")" -eq 1 ]; then echo "npm error code ${code}"; return 1; fi`,
    'echo "added 300 packages"',
  ].join('\n');

// The retry loop must read npm's exit code, not that of whatever it is piped through.
describe.each([
  { file: 'website.yml', script: installOf(website.jobs['build']) },
  { file: 'canary.yml', script: installOf(canary.jobs['published']) },
])('the install from the registry in $file', ({ script }) => {
  it('exists', () => {
    expect(script).toBeDefined();
  });

  it('passes when npm does', () => {
    const ran = runStep(script, { fakes: { npm: 'echo "added 300 packages"' } });
    expect(ran.status, ran.output).toBe(0);
    expect(ran.output).toContain('added 300 packages');
  });

  it('fails at once on an error that is not the registry lagging', () => {
    const ran = runStep(script, {
      fakes: { npm: 'echo "npm error code ERESOLVE"; return 1', sleep: NO_SLEEP },
      after: SLEPT,
    });
    expect(ran.status).not.toBe(0);
    expect(ran.output).toContain('ERESOLVE');
    expect(ran.output).not.toContain('asking again');
    expect(ran.after).toBe('');
  });

  it.each(['ETARGET', 'E404'])('asks again for a version npm does not serve yet: %s', (code) => {
    const ran = runStep(script, {
      fakes: { npm: installsLate(code), sleep: NO_SLEEP },
      after: SLEPT,
    });
    expect(ran.status, ran.output).toBe(0);
    expect(ran.output.split('asking again in 20 s')).toHaveLength(2);
    expect(ran.after.trim()).toBe('20');
  });

  it('fails once five minutes have gone', () => {
    const ran = runStep(script, {
      fakes: {
        npm: 'echo "npm error code ETARGET"; return 1',
        sleep: NO_SLEEP,
        date: JUMPING_CLOCK,
      },
    });
    expect(ran.status).not.toBe(0);
    expect(ran.output).toMatch(/::error::.* not installable after 5 minutes/);
  });
});

describe('the canary', () => {
  const installing = canary.jobs['published'];
  const steps = stepsOf(installing);
  const standing = scriptOf(installing, /git describe/);

  /** Two releases, then a commit with two tags no release made: another name, and one not annotated. */
  const HISTORY = [
    'git init -q -b main .',
    'echo first > site && git add site && git commit -q -m first',
    "git tag -a '@pptx-studio/opc@0.1.0' -m first",
    'echo second > site && git commit -q -a -m second',
    "git tag -a '@pptx-studio/xml@0.2.0' -m second",
    "git tag -a '@pptx-studio/opc@0.1.1' -m second",
    'echo third > site && git commit -q -a -m third',
    "git tag -a 'v9.9.9' -m third",
    "git tag '@pptx-studio/opc@0.1.2'",
  ].join('\n');

  it('is a monitor, so it runs on a schedule and never on a push', () => {
    expect(triggers(canary)).toEqual(['schedule', 'workflow_dispatch']);
  });

  it('is not a job in CI, where the release gate would read it', () => {
    for (const name of jobNames(canary)) expect(jobNames(ci)).not.toContain(name);
  });

  it('installs what npm calls latest of every package, with no lockfile to hold a day', () => {
    const pointed = ranBy(steps, /"latest"/);
    const manifest = {
      dependencies: { '@pptx-studio/opc': '^0.1.4', '@pptx-studio/xml': '^0.1.3', next: '16.5.3' },
      devDependencies: { typescript: '6.0.3' },
    };
    const ran = runStep(steps[pointed]?.run, {
      files: { 'package.json': JSON.stringify(manifest) },
      after: 'cat package.json',
    });
    expect(ran.status, ran.output).toBe(0);
    expect(JSON.parse(ran.after)).toEqual({
      ...manifest,
      dependencies: { '@pptx-studio/opc': 'latest', '@pptx-studio/xml': 'latest', next: '16.5.3' },
    });
    expect(ranBy(steps, /until npm install /)).toBeGreaterThan(pointed);
    expect(installOf(installing)).toContain('npm install --no-package-lock ');
    for (const at of [pointed, ranBy(steps, /until npm install /)]) {
      expect(steps[at]?.['working-directory']).toBe('website');
    }
  });

  it('stands on the last release, whatever main has gained since', () => {
    const ran = runStep(standing, { before: HISTORY, after: 'git log -1 --format=%s; cat site' });
    expect(ran.status, ran.output).toBe(0);
    expect(ran.after).toBe('second\nsecond\n');
    expect(ran.summary).toMatch(
      /^The last release is @pptx-studio\/(?:xml@0\.2\.0|opc@0\.1\.1), at /,
    );
  });

  it('finds a release by the kind of tag a release pushes, an annotated one', () => {
    const publisher = readFileSync(repoPath('tools/release/registry/publish.ts'), 'utf8');
    expect(publisher).toContain("run('git', ['tag', '-a', tag, '-m', tag]);");
    const pushed = scriptOf(release.jobs['publish'], /git push/);
    expect(pushed).toBe('git push --follow-tags origin HEAD:main');
  });

  it('fails where no release is in reach, and stays where it was', () => {
    const ran = runStep(standing, {
      before:
        'git init -q -b main . && echo first > site && git add site && git commit -q -m first',
      after: 'git log -1 --format=%s',
    });
    expect(ran.status).not.toBe(0);
    expect(ran.after).toBe('first\n');
  });

  it('fetches the tags it stands on, and stands before it reads anything from the tree', () => {
    const checkout = steps.findIndex((step) => /actions\/checkout/.test(step.uses ?? ''));
    const stood = ranBy(steps, /git describe/);
    expect(steps[checkout]?.with?.['fetch-depth']).toBe(0);
    expect([checkout, stood]).toEqual([0, 1]);
  });

  it('waits for the registry before it installs, as the website does', () => {
    const loop = (script: string | undefined): string =>
      (script ?? '').slice((script ?? '').indexOf('for spec in $specs'));
    const waited = steps.findIndex((step) => WAIT.test(step.name ?? ''));
    expect(waited).toBeGreaterThan(-1);
    expect(ranBy(steps, /until npm install /)).toBeGreaterThan(waited);
    expect(loop(waitOf(installing))).toBe(loop(waitOf(website.jobs['build'])));
    expect(loop(waitOf(installing))).toContain('for spec in $specs');
  });
});

describe('a job that waits for the registry', () => {
  it.each([
    ['canary.yml', canary.jobs['published']],
    ['website.yml', website.jobs['build']],
  ] as const)('outlives its waits in %s, with room for its own steps', (_file, job) => {
    expect(waitsOf(job)).toBe(900 + 300);
    expect((job?.['timeout-minutes'] ?? 0) * 60 - waitsOf(job)).toBeGreaterThanOrEqual(OWN_STEPS_S);
  });
});

describe('the canary has an owner', () => {
  const installing = canary.jobs['published'];
  const reporting = canary.jobs['report'];

  it('reports from a job of its own, after the install has finished', () => {
    expect(reporting?.needs).toBe('published');
    expect(reporting?.if, 'a red install must not skip the report').toContain('always()');
  });

  it('opens on red and closes on green, not the other way round', () => {
    const opens = reporting?.steps?.find((step) => /gh issue create/.test(step.run ?? ''));
    const closes = reporting?.steps?.find((step) => /gh issue close/.test(step.run ?? ''));
    expect(opens?.if).toContain("needs.published.result == 'failure'");
    expect(closes?.if).toContain("needs.published.result == 'success'");
  });

  it('holds the right to write issues where nothing from the registry runs', () => {
    // 0048's isolation for a different permission: third-party code installed
    // beside `issues: write` could file, edit and close issues as this repository.
    expect(reporting?.permissions).toEqual({ issues: 'write' });
    expect(runsATool(reporting)).toBe(false);
    expect(usesAnAction(reporting)).toBe(false);
  });

  it('gives the job that installs from the registry nothing to write with', () => {
    expect(runsATool(installing), 'the install detector no longer sees the install').toBe(true);
    expect(installing?.permissions?.['issues']).toBeUndefined();
    expect(JSON.stringify(installing)).not.toContain('GITHUB_TOKEN');
    expect(canary.permissions).toEqual({ contents: 'read' });
  });

  it('asks the registry what a consumer can make of every published version', () => {
    expect(JSON.stringify(installing)).toContain('registry/attestations.ts');
    expect(JSON.stringify(installing)).not.toContain('--require-all');
  });
});

describe('the website', () => {
  const asking = website.jobs['due'];
  const building = website.jobs['build'];
  const deploying = website.jobs['deploy'];
  const counting = scriptOf(asking, /find \.changeset/);

  /** What a run is: its event, what the `due` job answered, and how the release it follows ended. */
  const run = (event: string, due: string, conclusion?: string): Scope => ({
    github: { event_name: event, event: { workflow_run: { conclusion } } },
    needs: { due: { outputs: { release: due } } },
  });

  it('is never required by the release and never a job in CI', () => {
    for (const name of jobNames(website)) {
      expect(required).not.toContain(name);
      expect(jobNames(ci)).not.toContain(name);
    }
  });

  it('follows a release rather than being run by one', () => {
    // A push made with GITHUB_TOKEN starts no workflow, so `push` never sees
    // the version commit; `workflow_run` does and widens nothing. ADR 0055.
    expect(website.on?.['workflow_run']).toMatchObject({
      workflows: ['Release'],
      types: ['completed'],
    });
    expect(JSON.stringify(release)).not.toContain('website.yml');
    expect(release.jobs['prove']?.permissions?.['actions']).toBe('read');
  });

  it('says a release is due while a changeset waits, and reads nothing else of the tree', () => {
    const files = { '.changeset/README.md': '# Changesets', '.changeset/config.json': '{}' };
    const none = runStep(counting, { files });
    expect(none.status, none.output).toBe(0);
    expect(none.outputs).toBe('release=none\n');
    expect(none.summary).toBe('');

    const due = runStep(counting, { files: { ...files, '.changeset/brave-lions-sing.md': '---' } });
    expect(due.status, due.output).toBe(0);
    expect(due.outputs).toBe('release=due\n');
    expect(due.summary).toContain('1 changeset(s) wait for a release');

    expect(runStep(counting).status).not.toBe(0);
    const checkout = stepsOf(asking).find((step) => /actions\/checkout/.test(step.uses ?? ''));
    expect(checkout?.with?.['sparse-checkout']).toBe('.changeset');
    expect(asking?.outputs?.['release']).toBe('${{ steps.changesets.outputs.release }}');
    expect(stepsOf(asking).find((step) => step.run === counting)?.id).toBe('changesets');
  });

  it('counts the changesets the release counts', () => {
    const count = (script: string | undefined): string | undefined =>
      /find \.changeset .* \| wc -l/.exec(script ?? '')?.[0];
    expect(count(counting)).toBeDefined();
    expect(count(counting)).toBe(count(scriptOf(release.jobs['prove'], /find \.changeset/)));
  });

  it('builds from npm only when npm serves what main needs, or a hand asks', () => {
    const builds = (scope: Scope): boolean => holds(building?.if ?? '', scope);
    expect(building?.needs).toBe('due');
    expect(building?.if).not.toMatch(STATUS_FUNCTION);
    for (const event of ['push', 'pull_request']) {
      expect(builds(run(event, 'none')), event).toBe(true);
      expect(builds(run(event, 'due')), event).toBe(false);
    }
    expect(builds(run('workflow_run', 'none', 'success'))).toBe(true);
    expect(builds(run('workflow_run', 'none', 'failure'))).toBe(false);
    expect(builds(run('workflow_run', 'due', 'success'))).toBe(false);
    expect(builds(run('workflow_dispatch', 'due'))).toBe(true);
    expect(builds(run('workflow_dispatch', 'none'))).toBe(true);
  });

  it('deploys what was built on main, and nothing when the build was skipped', () => {
    const deploys = (event: string, ref: string): boolean =>
      holds(deploying?.if ?? '', { github: { event_name: event, ref } });
    expect(deploying?.needs).toBe('build');
    expect(deploying?.if).not.toMatch(STATUS_FUNCTION);
    expect(deploys('push', 'refs/heads/main')).toBe(true);
    expect(deploys('workflow_run', 'refs/heads/main')).toBe(true);
    expect(deploys('pull_request', 'refs/pull/1/merge')).toBe(false);
    expect(deploys('workflow_dispatch', 'refs/heads/a-branch')).toBe(false);
  });

  it('holds the right to deploy where nothing from the registry runs', () => {
    expect(runsATool(building), 'the install detector no longer sees the install').toBe(true);
    expect(building?.permissions).toBeUndefined();
    expect(asking?.permissions).toBeUndefined();
    expect(deploying?.permissions).toEqual({ pages: 'write', 'id-token': 'write' });
    expect(runsATool(deploying)).toBe(false);
    expect((deploying?.steps ?? []).some((s) => /actions\/checkout/.test(s.uses ?? ''))).toBe(
      false,
    );
    expect(website.permissions).toEqual({ contents: 'read' });
  });

  it('cannot publish, and never asks whether it may', () => {
    expect(JSON.stringify(website)).not.toContain('publishers.ts');
    expect(JSON.stringify(website)).not.toContain('NODE_AUTH_TOKEN');
  });

  it("runs the website's own tests against what npm serves", () => {
    const steps = website.jobs['build']?.steps ?? [];
    const installed = steps.findIndex((step) => /npm install/.test(step.run ?? ''));
    const tested = steps.findIndex((step) => /^npm test$/m.test(step.run ?? ''));
    expect(tested).toBeGreaterThan(installed);
    expect(installed).toBeGreaterThanOrEqual(0);
  });
});

describe('the export is walked wherever the site is proved', () => {
  const deployed = stepsOf(website.jobs['build']);
  const indexed = /^ *grep -q .*\$BASE_PATH\/_next\/.*$/m;

  it.each([
    ['ci.yml', ci.jobs['candidate'], 'candidate'],
    ['release.yml', release.jobs['prove'], 'release'],
  ] as const)(
    'in %s, after the tarballs are consumed, under the path the deploy builds for',
    (_file, job, work) => {
      const steps = stepsOf(job);
      const consumed = steps.findIndex(
        (step) => /candidate\.ts/.test(step.run ?? '') && !/--pack-only/.test(step.run ?? ''),
      );
      const browser = ranBy(steps, /^npx playwright install --with-deps chromium$/);
      const walked = ranBy(steps, /^npm run check-export$/m);
      expect(consumed).toBeGreaterThan(-1);
      expect(browser).toBeGreaterThan(consumed);
      expect(walked).toBeGreaterThan(browser);
      for (const at of [browser, walked]) {
        expect(steps[at]?.['working-directory']).toBe(`\${{ runner.temp }}/${work}/consumer`);
      }
      expect(job?.env?.['BASE_PATH']).toBe('/${{ github.event.repository.name }}');
      expect(job?.env?.['BASE_PATH']).toBe(website.env?.['BASE_PATH']);
      const line = indexed.exec(scriptOf(website.jobs['build'], indexed) ?? '')?.[0].trim();
      expect(line).toBeDefined();
      expect(steps[walked]?.run?.split('\n').map((text) => text.trim())).toContain(line);
    },
  );

  it('is walked in CI on the Node every job runs on, before the oldest one is chosen', () => {
    const steps = stepsOf(ci.jobs['candidate']);
    const chosen = steps.findIndex((step) => step.with?.['node-version'] !== undefined);
    expect(ranBy(steps, /^npm run check-export$/m)).toBeLessThan(chosen);
  });

  it('is walked by the deploy as well, on what npm serves', () => {
    expect(ranBy(deployed, /^npx playwright install --with-deps chromium$/)).toBeGreaterThan(-1);
    expect(ranBy(deployed, /^npm run check-export$/)).toBeGreaterThan(
      ranBy(deployed, /^npx playwright install --with-deps chromium$/),
    );
  });
});

const releaseSteps = release.jobs['publish']?.steps ?? [];

describe('publishing over OIDC', () => {
  it('is proved for this release before anything is published', () => {
    const asked = ranBy(releaseSteps, /publishers[.]ts/);
    const published = ranBy(releaseSteps, /registry[/]publish[.]ts/);
    expect(asked, 'the release never asks npm whether it may publish').toBeGreaterThan(-1);
    expect(published).toBeGreaterThan(asked);
  });

  it('never lets a token onto the publish path, which would skip provenance', () => {
    // With NODE_AUTH_TOKEN set the CLI takes the legacy route and attests
    // nothing. Ten packages shipped unverifiable that way. ADR 0047.
    expect(JSON.stringify(release)).not.toContain('NODE_AUTH_TOKEN');
  });

  it('is never asked by a workflow no publisher names', () => {
    // npm answers 404 to any workflow it cannot match to a publisher on the
    // package, so a monitor could only ask by holding publish rights of its
    // own - which is a worse thing to have than the answer is worth. ADR 0049.
    expect(JSON.stringify(canary)).not.toContain('publishers.ts');
    for (const [id, job] of Object.entries(canary.jobs)) {
      expect(job.permissions?.['id-token'], id).toBeUndefined();
    }
  });
});

describe('the release keeps the right to publish apart from the registry', () => {
  const proving = release.jobs['prove'];
  const publishing = release.jobs['publish'];
  const provingSteps = proving?.steps ?? [];

  it('gives the job that installs from the registry nothing to publish or push with', () => {
    // It installs the website's tree unpinned and runs it. ADR 0048's rule, ADR 0059.
    expect(runsATool(proving), 'the install detector no longer sees the install').toBe(true);
    expect(proving?.permissions).toEqual({ contents: 'read', actions: 'read' });
    const checkout = provingSteps.find((step) => /actions\/checkout/.test(step.uses ?? ''));
    expect(checkout?.with?.['persist-credentials']).toBe(false);
    expect(release.permissions).toEqual({ contents: 'read' });
  });

  it('holds the right to publish in a job that installs and runs nothing from the registry', () => {
    expect(publishing?.permissions).toEqual({ contents: 'write', 'id-token': 'write' });
    expect(publishing?.needs).toBe('prove');
    expect(runsATool(publishing)).toBe(false);
    const runs = JSON.stringify(publishing?.steps ?? []);
    expect(runs).not.toContain('candidate.ts');
    expect(runs).not.toContain('pnpm/action-setup');
    for (const [id, job] of Object.entries(release.jobs)) {
      if (id !== 'publish') expect(job.permissions?.['id-token'], id).toBeUndefined();
    }
  });

  it('records and uploads the tarballs before the consumer installs anything', () => {
    const packed = provingSteps.findIndex((step) => /--pack-only/.test(step.run ?? ''));
    const uploaded = provingSteps.findIndex((step) =>
      /actions\/upload-artifact/.test(step.uses ?? ''),
    );
    const consumed = provingSteps.findIndex((step) => /--packed\b/.test(step.run ?? ''));
    expect(packed).toBeGreaterThan(-1);
    expect(uploaded).toBeGreaterThan(packed);
    expect(consumed).toBeGreaterThan(uploaded);
    expect(provingSteps[packed]?.run).toMatch(/digest=/);
    expect(provingSteps[packed]?.run).toMatch(/commit=/);
  });

  it('publishes only what it has held to the digests prove recorded', () => {
    const held = ranBy(releaseSteps, /sha256sum --check/);
    const asked = ranBy(releaseSteps, /publishers[.]ts/);
    expect(held).toBeGreaterThan(-1);
    expect(asked).toBeGreaterThan(held);
    expect(releaseSteps[held]?.env?.['DIGEST']).toBe('${{ needs.prove.outputs.digest }}');
    expect(releaseSteps[held]?.env?.['COMMIT']).toBe('${{ needs.prove.outputs.commit }}');
  });
});
