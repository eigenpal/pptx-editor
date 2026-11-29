// Adapted from docx-editor/scripts/test/run-parallel.test.mjs at 39a490db (EigenPal).
// PPTX Editor changes: the isolated repository has no `benchmarks/`, and it gets `pptx-suite.mjs`.
import { expect, test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import {
  closeSync,
  copyFileSync,
  mkdirSync,
  mkdtempSync,
  openSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

// Exercise the real CLI in a tiny isolated repository, including Bun's failure
// exit code. No production-suite execution or runner implementation mocks.
test('fail-fast stops dispatch after the first failure; normal mode reports both', () => {
  const root = mkdtempSync(join(tmpdir(), 'ci-runner-test-'));
  try {
    for (const dir of ['scripts/test', 'packages', 'docs', 'examples']) {
      mkdirSync(join(root, dir), { recursive: true });
    }
    for (const file of ['run-parallel.mjs', 'shard.mjs', 'output-capture.mjs', 'pptx-suite.mjs']) {
      copyFileSync(new URL(file, import.meta.url), join(root, 'scripts/test', file));
    }
    for (const name of ['first', 'second']) {
      writeFileSync(
        join(root, 'packages', `${name}.test.ts`),
        `import { test, expect } from 'bun:test';
         test('${name}', () => expect(1).toBe(2));
         test('following test', () => console.log('SECOND_TEST_EXECUTED'));`
      );
    }
    const run = (...args) =>
      spawnSync(
        process.execPath.includes('bun') ? 'node' : process.execPath,
        [join(root, 'scripts/test/run-parallel.mjs'), '--jobs', '1', ...args],
        { encoding: 'utf8', timeout: 15000 }
      );
    const fast = run('--fail-fast');
    expect(fast.status).toBe(1);
    expect(fast.stdout).toContain('FAIL packages/first.test.ts');
    expect(fast.stdout).not.toContain('FAIL packages/second.test.ts');
    expect(fast.stderr).toContain('Expected: 2');
    expect(fast.stderr).not.toContain('SECOND_TEST_EXECUTED');

    const normal = run();
    expect(normal.status).toBe(1);
    expect(normal.stdout).toContain('FAIL packages/first.test.ts');
    expect(normal.stdout).toContain('FAIL packages/second.test.ts');
    expect(normal.stdout).toContain('SECOND_TEST_EXECUTED');

    const shard = run('--shard', '2/2');
    expect(shard.status).toBe(1);
    expect(shard.stdout).not.toContain('FAIL packages/first.test.ts');
    expect(shard.stdout).toContain('FAIL packages/second.test.ts');

    const excluded = run('--exclude', 'packages/first');
    expect(excluded.status).toBe(1);
    expect(excluded.stdout).toContain('Running 1 test files');
    expect(excluded.stdout).not.toContain('FAIL packages/first.test.ts');
    expect(excluded.stdout).toContain('FAIL packages/second.test.ts');

    // Exclusion comes before shard assignment, so the one remaining file moves to shard 1/2.
    const excludedShard = run('--shard', '1/2', '--exclude', 'packages/first');
    expect(excludedShard.status).toBe(1);
    expect(excludedShard.stdout).toContain('Running 1 test files (shard 1/2)');
    expect(excludedShard.stdout).toContain('FAIL packages/second.test.ts');

    // A balanced shard still runs its files, and --durations-out lists only what this run ran.
    const out = join(root, 'durations-out.json');
    const balanced = run('--balance', '--exclude', 'packages/first', '--durations-out', out);
    expect(balanced.stdout).toContain('FAIL packages/second.test.ts');
    expect(Object.keys(JSON.parse(readFileSync(out, 'utf8')))).toEqual(['packages/second.test.ts']);

    // --retry-failed: a file that fails only on its first run passes and is reported as FLAKY;
    // a file that fails every time still fails.
    const marker = join(root, 'flaky-ran-once');
    writeFileSync(
      join(root, 'packages', 'flaky.test.ts'),
      `import { test, expect } from 'bun:test';
       import { existsSync, writeFileSync } from 'node:fs';
       test('fails only on the first run', () => {
         const first = !existsSync(${JSON.stringify(marker)});
         writeFileSync(${JSON.stringify(marker)}, '');
         expect(first).toBe(false);
       });`
    );
    const retried = run(
      '--retry-failed',
      '--exclude',
      'packages/first',
      '--exclude',
      'packages/second'
    );
    expect(retried.status).toBe(0);
    expect(retried.stdout).toContain('FLAKY packages/flaky.test.ts');
    const stillFailing = run('--retry-failed', '--exclude', 'packages/flaky');
    expect(stillFailing.status).toBe(1);
    expect(stillFailing.stdout).toContain('FAIL packages/first.test.ts');
    rmSync(join(root, 'packages', 'flaky.test.ts'));

    // --only runs just the listed files, never forwarding the paths to `bun test`.
    const list = join(root, 'only.txt');
    writeFileSync(list, 'packages/second.test.ts\n');
    const onlyRun = run('--only', list);
    expect(onlyRun.stdout).toContain('Running 1 test files');
    expect(onlyRun.stdout).toContain('FAIL packages/second.test.ts');
    expect(onlyRun.stdout).not.toContain('FAIL packages/first.test.ts');

    // A file that floods its output without end is stopped and fails with the start and end of
    // its output; the runner survives and still runs and reports the other files.
    writeFileSync(
      join(root, 'packages', 'flood.test.ts'),
      `import { test } from 'bun:test';
       test('floods stderr', () => {
         console.error('FLOOD_START');
         const line = 'x'.repeat(1023);
         for (;;) console.error(line);
       });`
    );
    // To a file: on macOS a pipe is asynchronous, and the runner's exit cuts a long report.
    const floodOut = join(root, 'flood-out.txt');
    const floodFd = openSync(floodOut, 'w');
    const flooded = spawnSync(
      process.execPath.includes('bun') ? 'node' : process.execPath,
      [join(root, 'scripts/test/run-parallel.mjs'), '--jobs', '1', '--exclude', 'packages/first'],
      { stdio: ['ignore', floodFd, floodFd], timeout: 15000 }
    );
    closeSync(floodFd);
    const floodReport = readFileSync(floodOut, 'utf8');
    expect(flooded.status).toBe(1);
    expect(floodReport).toContain('FAIL packages/flood.test.ts');
    expect(floodReport).toContain('FAIL packages/second.test.ts');
    expect(floodReport).toContain('FLOOD_START');
    expect(floodReport).toContain('bytes of output omitted');
    expect(floodReport).toContain('more than the 67108864-byte limit, and was stopped');
    expect(floodReport.length).toBeLessThan(8 * 1024 * 1024);
    rmSync(join(root, 'packages', 'flood.test.ts'));

    // A file that never finishes is stopped at the file timeout and fails with its name; the
    // per-test timeout cannot interrupt a synchronous loop. The runner still runs the other files.
    writeFileSync(
      join(root, 'packages', 'hang.test.ts'),
      `import { test } from 'bun:test';
       test('hangs', () => {
         console.log('HANG_START');
         for (;;) {}
       });`
    );
    const hung = run('--file-timeout', '2', '--exclude', 'packages/first');
    expect(hung.status).toBe(1);
    expect(hung.stdout).toContain('FAIL packages/hang.test.ts');
    expect(hung.stdout).toContain('FAIL packages/second.test.ts');
    expect(hung.stdout).toContain('HANG_START');
    expect(hung.stdout).toContain(
      'packages/hang.test.ts ran longer than the 2-second file timeout, and was stopped'
    );
    rmSync(join(root, 'packages', 'hang.test.ts'));

    const badTimeout = run('--file-timeout', '0');
    expect(badTimeout.status).toBe(1);
    expect(badTimeout.stderr).toContain('--file-timeout needs a positive number of seconds');

    const emptyExclude = run('--exclude=');
    expect(emptyExclude.status).toBe(1);
    expect(emptyExclude.stderr).toContain('non-empty path prefix');

    const invalid = run('--shard', '0/2');
    expect(invalid.status).toBe(1);
    expect(invalid.stderr).toContain('Invalid shard');
    expect(invalid.stdout).not.toContain('FAIL');
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
}, 30000);

// A failing test can leave a child holding stdout open; another active worker
// can also have spawned a compiler/server. Neither may outlive fail-fast.
test.skipIf(process.platform === 'win32')(
  'fail-fast kills worker descendants and closes inherited pipes',
  async () => {
    const { existsSync, readFileSync } = await import('node:fs');
    const { setTimeout: sleep } = await import('node:timers/promises');
    const root = mkdtempSync(join(tmpdir(), 'ci-runner-process-tree-'));
    const pids = [];
    try {
      for (const dir of ['scripts/test', 'packages', 'docs', 'examples']) {
        mkdirSync(join(root, dir), { recursive: true });
      }
      for (const file of [
        'run-parallel.mjs',
        'shard.mjs',
        'output-capture.mjs',
        'pptx-suite.mjs',
      ]) {
        copyFileSync(new URL(file, import.meta.url), join(root, 'scripts/test', file));
      }
      writeFileSync(
        join(root, 'child.mjs'),
        `
      import { writeFileSync } from 'node:fs';
      writeFileSync(process.argv[2], String(process.pid));
      setInterval(() => {}, 1000);
    `
      );
      for (const name of ['first', 'second']) {
        writeFileSync(
          join(root, 'packages', `${name}.test.ts`),
          `
        import { test, expect } from 'bun:test';
        import { spawn } from 'node:child_process';
        import { existsSync, writeFileSync } from 'node:fs';
        test('${name}', async () => {
          writeFileSync('${name}.worker.pid', String(process.pid));
          spawn('node', ['child.mjs', '${name}.pid'], { stdio: 'inherit' });
          while (!existsSync('first.pid') || !existsSync('second.pid')) await Bun.sleep(10);
          ${name === 'first' ? 'expect(1).toBe(2);' : 'await Bun.sleep(60000);'}
        }, 65000);
      `
        );
      }
      const result = spawnSync(
        'node',
        [join(root, 'scripts/test/run-parallel.mjs'), '--jobs', '2', '--fail-fast'],
        { encoding: 'utf8', timeout: 10000 }
      );
      for (const name of ['first', 'second']) {
        const file = join(root, `${name}.pid`);
        if (existsSync(file)) pids.push(Number(readFileSync(file, 'utf8')));
      }
      expect(result.error).toBeUndefined();
      expect(result.status).toBe(1);
      expect(result.stderr).toContain('Expected: 2');
      expect(pids).toHaveLength(2);
      // Allow init to reap descendants after their parent exits.
      await sleep(100);
      for (const pid of pids) {
        // Linux may retain an already-dead orphan as a zombie until init reaps it.
        const state = spawnSync('ps', ['-o', 'stat=', '-p', String(pid)], { encoding: 'utf8' });
        expect(state.stdout.trim() === '' || state.stdout.trim().startsWith('Z')).toBe(true);
      }
    } finally {
      for (const pid of pids) {
        try {
          process.kill(pid, 'SIGKILL');
        } catch {}
      }
      rmSync(root, { recursive: true, force: true });
    }
  },
  15000
);

/** A tiny repository with a copy of the runner, and a way to run it with extra environment. */
function runnerRepository(prefix) {
  const root = mkdtempSync(join(tmpdir(), prefix));
  for (const dir of ['scripts/test', 'packages', 'docs', 'examples']) {
    mkdirSync(join(root, dir), { recursive: true });
  }
  for (const file of ['run-parallel.mjs', 'shard.mjs', 'output-capture.mjs', 'pptx-suite.mjs']) {
    copyFileSync(new URL(file, import.meta.url), join(root, 'scripts/test', file));
  }
  const env = { ...process.env };
  // The CI job's own settings must not leak into these runs.
  for (const name of Object.keys(env)) {
    if (name.startsWith('TEST_') || name === 'GITHUB_ACTIONS') delete env[name];
  }
  const run = (args, extraEnv = {}, timeout = 20000) => {
    const started = Date.now();
    const result = spawnSync(
      process.execPath.includes('bun') ? 'node' : process.execPath,
      [join(root, 'scripts/test/run-parallel.mjs'), ...args],
      { encoding: 'utf8', timeout, env: { ...env, ...extraEnv } }
    );
    return { ...result, ms: Date.now() - started };
  };
  const write = (name, source) => writeFileSync(join(root, 'packages', name), source);
  const remove = (name) => rmSync(join(root, 'packages', name));
  return { root, run, write, remove };
}

test('a hung file prints its name, elapsed time, and last output at once', () => {
  const { root, run, write } = runnerRepository('ci-runner-timeout-');
  try {
    write(
      'hang.test.ts',
      `import { test } from 'bun:test';
       test('hangs', () => {
         for (let line = 1; line <= 60; line += 1) console.log('HANG_LINE_' + line);
         for (;;) {}
       });`
    );
    write(
      'pass.test.ts',
      `import { test, expect } from 'bun:test';
       test('passes', () => expect(1).toBe(1));`
    );
    // The environment variable sets the file timeout; the line prints before the summary.
    const hung = run(['--jobs', '1'], { TEST_FILE_TIMEOUT: '2' });
    expect(hung.status).toBe(1);
    expect(hung.stdout).toMatch(
      /TIMEOUT packages\/hang\.test\.ts after [2-9]s \(file timeout 2s, [\d.]+ GiB peak\); stopping it\. Last output:/
    );
    const report = hung.stdout.indexOf('TIMEOUT packages/hang.test.ts');
    const summary = hung.stdout.indexOf(`${'─'.repeat(72)}\npackages/hang.test.ts`);
    expect(report).toBeGreaterThanOrEqual(0);
    expect(summary).toBeGreaterThan(report);
    // Only the tail prints at once; the full output stays in the summary.
    const tail = hung.stdout.slice(report, summary);
    expect(tail).toContain('  | HANG_LINE_60');
    expect(tail).not.toContain('HANG_LINE_1\n');
    expect(hung.stdout.slice(summary)).toContain('HANG_LINE_1\n');
    expect(hung.stdout).toContain('1 pass');

    // The flag wins over the environment, and --retry-failed runs a hung file once more.
    const retried = run(['--jobs', '1', '--retry-failed', '--file-timeout', '1'], {
      TEST_FILE_TIMEOUT: '600',
      GITHUB_ACTIONS: 'true',
    });
    // A warning while a retry remains, an error on the last attempt.
    expect(retried.stdout).toContain(
      '::warning file=packages/hang.test.ts::Test file ran longer than the 1-second file timeout; it runs once more'
    );
    expect(retried.stdout).toContain(
      '::error file=packages/hang.test.ts::Test file ran longer than the 1-second file timeout\n'
    );
    expect(retried.status).toBe(1);
    expect(retried.stdout.match(/TIMEOUT packages\/hang\.test\.ts after \ds/g)).toHaveLength(2);
    expect(retried.stdout).toContain('FAIL packages/hang.test.ts');
    expect(retried.stdout).not.toContain('FLAKY packages/hang.test.ts');

    // A typo must not turn a limit off.
    for (const [args, env, message] of [
      [[], { TEST_FILE_TIMEOUT: 'five' }, 'TEST_FILE_TIMEOUT needs a positive number of seconds'],
      [['--file-timeout', '9999999'], {}, 'needs a positive number of seconds up to 2147483'],
      [['--file-timeout='], {}, '--file-timeout needs a positive number of seconds'],
      [['--max-memory-pause', '-1'], {}, '--max-memory-pause needs a non-negative number'],
      [[], { TEST_HEARTBEAT: 'x' }, 'TEST_HEARTBEAT needs a non-negative number'],
    ]) {
      const invalid = run(args, env);
      expect(invalid.status).toBe(1);
      expect(invalid.stderr).toContain(message);
    }
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
}, 30000);

test('a long memory pause fails with the running files; the heartbeat names them', () => {
  const { root, run, write, remove } = runnerRepository('ci-runner-pause-');
  try {
    for (const name of ['sleep-a', 'sleep-b']) {
      write(
        `${name}.test.ts`,
        `import { test } from 'bun:test';
         test('sleeps', async () => { await Bun.sleep(Number(process.env.SLEEP_MS)); }, 30000);`
      );
    }
    // No memory available: the first file runs, the second waits, and the wait has a limit.
    const paused = run(['--jobs', '2', '--max-memory-pause', '1'], {
      TEST_RUNNER_SIMULATED_AVAILABLE_BYTES: '0',
      SLEEP_MS: '15000',
    });
    expect(paused.status).toBe(1);
    // It stops at the pause limit, long before the running file would end.
    expect(paused.ms).toBeLessThan(10000);
    expect(paused.stderr).toContain('low system memory (0.0 GiB available): pausing dispatch');
    expect(paused.stdout).toMatch(
      /FAIL low system memory held dispatch for \ds \(limit 1s\); 1 files did not run/
    );
    expect(paused.stdout).toContain('Running files (age, resident memory, path):');
    expect(paused.stdout).toMatch(/GiB {2}packages\/sleep-[ab]\.test\.ts/);

    // Without a limit, the run waits for memory as it did before, and passes.
    const unlimited = run(['--jobs', '2'], {
      TEST_RUNNER_SIMULATED_AVAILABLE_BYTES: '0',
      SLEEP_MS: '500',
    });
    expect(unlimited.status).toBe(0);
    expect(unlimited.stdout).toContain('2 pass');

    // The heartbeat lists each running file with its age and memory.
    remove('sleep-b.test.ts');
    const beating = run(['--jobs', '1'], { TEST_HEARTBEAT: '1', SLEEP_MS: '3000' });
    expect(beating.status).toBe(0);
    expect(beating.stdout).toMatch(
      /heartbeat: 0\/1 files done after \ds, [\d.]+ GiB available; running:/
    );
    expect(beating.stdout).toMatch(/\ds +[\d.]+ GiB {2}packages\/sleep-a\.test\.ts/);
    // The flag wins over the environment, and 0 turns the heartbeat off.
    const quiet = run(['--jobs', '1', '--heartbeat', '0'], {
      TEST_HEARTBEAT: '1',
      SLEEP_MS: '3000',
    });
    expect(quiet.status).toBe(0);
    expect(quiet.stdout).not.toContain('heartbeat:');
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
}, 40000);

test.skipIf(process.platform === 'win32')(
  'a process that keeps the output open after its file exits cannot stall the runner',
  () => {
    const { root, run, write } = runnerRepository('ci-runner-pipes-');
    const pidFile = join(root, 'holder.pid');
    try {
      // `detached` puts the holder in its own process group, out of reach of the group kill.
      write(
        'holder.test.ts',
        `import { test } from 'bun:test';
         import { spawn } from 'node:child_process';
         import { appendFileSync } from 'node:fs';
         test('leaves a process behind', () => {
           const holder = spawn('node', ['-e', 'setInterval(() => {}, 1000)'], {
             detached: true,
             stdio: ['ignore', 'inherit', 'inherit'],
           });
           appendFileSync(${JSON.stringify(pidFile)}, holder.pid + '\\n');
           holder.unref();
         });`
      );
      // An empty variable counts as unset.
      const result = run(['--jobs', '1'], {
        TEST_RUNNER_PIPE_GRACE_MS: '1000',
        TEST_FILE_TIMEOUT: '',
      });
      expect(result.error).toBeUndefined();
      expect(result.status).toBe(0);
      expect(result.stdout).toContain(
        'WARN packages/holder.test.ts: its output stayed open 1s after its process exited'
      );
      expect(result.stdout).toContain('1 pass');
      // A file that exited is not stopped by the file timeout while the runner waits for its pipes.
      const late = run(['--jobs', '1', '--file-timeout', '1'], {
        TEST_RUNNER_PIPE_GRACE_MS: '3000',
      });
      expect(late.status).toBe(0);
      expect(late.stdout).not.toContain('TIMEOUT');
      expect(late.stdout).toContain('stayed open 3s after its process exited');
    } finally {
      try {
        for (const pid of readFileSync(pidFile, 'utf8').split('\n').filter(Boolean)) {
          try {
            process.kill(Number(pid), 'SIGKILL');
          } catch {}
        }
      } catch {}
      rmSync(root, { recursive: true, force: true });
    }
  },
  30000
);
