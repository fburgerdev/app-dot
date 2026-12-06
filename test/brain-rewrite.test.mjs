// The brain clone follows GitHub when GitHub's history was rewritten (a secrets purge).
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';

const brain = await import('../server/brain.js');

test('a rewritten history on GitHub is taken over, keeping only the clone\'s own unpushed commit', async () => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'app-ai-rewrite-'));
  const run = (cwd, args, env = {}) => execFileSync('git', ['-c', 'user.name=t', '-c', 'user.email=t@example.org', ...args], {
    cwd, windowsHide: true, env: { ...process.env, ...env },
  }).toString();
  const commit = (cwd, file, text, msg, at) => {
    fs.writeFileSync(path.join(cwd, file), text);
    run(cwd, ['add', '-A']);
    const when = `${at} +0000`;
    run(cwd, ['commit', '--quiet', '-m', msg], { GIT_AUTHOR_DATE: when, GIT_COMMITTER_DATE: when });
  };

  // GitHub, with two commits, one of which holds a secret.
  const origin = path.join(root, 'origin.git');
  run(root, ['init', '--quiet', '--bare', '--initial-branch=main', origin]);
  const work = path.join(root, 'work');
  run(root, ['init', '--quiet', '--initial-branch=main', work]);
  commit(work, 'a.md', 'one\n', 'seed', 1_800_000_000);
  commit(work, 'b.md', 'iban: SECRET\n', 'thinking: Stammdaten', 1_800_000_100);
  run(work, ['push', '--quiet', origin, 'main']);

  // The app's clone, which then makes a brain update that has not reached GitHub yet.
  const clone = path.join(root, 'brain');
  run(root, ['clone', '--quiet', origin, clone]);
  run(clone, ['config', 'user.name', 't']);
  run(clone, ['config', 'user.email', 't@example.org']);
  commit(clone, 'c.md', 'new\n', 'thinking: brain update', 1_800_000_200);

  // GitHub's history is rewritten: same commits, new hashes, the secret gone.
  const purge = path.join(root, 'purge');
  run(root, ['init', '--quiet', '--initial-branch=main', purge]);
  commit(purge, 'a.md', 'one\n', 'seed', 1_800_000_000);
  commit(purge, 'b.md', 'iban: {{secret:iban}}\n', 'thinking: Stammdaten', 1_800_000_100);
  run(purge, ['push', '--quiet', '--force', origin, 'main']);

  brain.initBrain({ brainDir: clone, brainBranch: 'main', hiddenPaths: [] });
  assert.equal((await brain.ensureClone()).ready, true);
  const status = await brain.refresh({ force: true });
  assert.equal(status.error, '');

  const log = run(clone, ['log', '--format=%s', 'origin/main']).trim().split('\n');
  assert.deepEqual(log, ['thinking: brain update', 'thinking: Stammdaten', 'seed'], 'the own commit sits on the rewritten history, pushed');
  assert.equal(fs.readFileSync(path.join(clone, 'b.md'), 'utf8').trim(), 'iban: {{secret:iban}}');
  assert.equal(run(clone, ['rev-parse', 'HEAD']).trim(), run(clone, ['rev-parse', 'origin/main']).trim());
});
