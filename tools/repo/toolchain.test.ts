/**
 * That one version of Node is asked of a contributor, wherever it is written. ADR 0066.
 */

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { repoPath } from './root.ts';

const read = (file: string): string => readFileSync(repoPath(file), 'utf8');
const { engines } = JSON.parse(read('package.json')) as { engines: { node: string } };
const floor = /^>=(\d+)\.(\d+)\.(\d+)$/.exec(engines.node)?.slice(1).map(Number) ?? [];

describe('the Node this repository is built with', () => {
  it('is a floor the version CI runs is on the same major of, and not below', () => {
    const [major = 0, minor = 0, patch = 0] = read('.nvmrc').trim().split('.').map(Number);
    const [least = 0, leastMinor = 0, leastPatch = 0] = floor;
    expect(floor).toHaveLength(3);
    expect(major).toBe(least);
    expect(minor * 1000 + patch).toBeGreaterThanOrEqual(leastMinor * 1000 + leastPatch);
  });

  it('is the one every document asks for', () => {
    for (const file of ['README.md', 'CONTRIBUTING.md', 'website/README.md'])
      expect(/Node ≥ ([\d.]*\d)/.exec(read(file))?.[1], file).toBe(floor.slice(0, 2).join('.'));
  });
});
