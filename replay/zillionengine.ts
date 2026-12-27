// ZillionEngine (https://zillionengine.com/), a local native command line, `gridz`. Like IronCalc's runner this
// reads the fixture itself: ZillionEngine's own .xlsx reader sees the original file, recalculates the whole
// workbook (no saved Excel value is kept) and prints every formula and spilled cell's value as JSON
// (`gridz recalc <book>`). Each fixture runs in a fresh process; buildMs includes process start-up,
// reading the .xlsx and the whole-workbook recalculation.
//
// Install: download the pinned Linux release
//   https://download.gridzillion.com/gridz/0.2.0/gridz-0.2.0-x86_64-unknown-linux-gnu.tar.gz
//   sha256 9995903a69d96fe1388c5ed121952374f0207a20e7471bb106418340056bbcea
// unpack it and put `gridz` on PATH, or set GRIDZ_CLI. `gridz recalc` runs in the free edition, without an account
// or a key: one processor, up to 1,048,576 rows a sheet and 10,000,000 cells, 1,048,576 of them with a formula.
// The benchmark's workbooks are far smaller.
import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import { replay, type CaseCell, type Engine, type EngineValue } from './common.ts';
import { runLimited } from './child-process.ts';

const GRIDZ_CLI = process.env.GRIDZ_CLI ?? 'gridz';

function version (): string {
  const res = spawnSync(GRIDZ_CLI, [ '--version' ], { encoding: 'utf8' });
  const match = /^gridz (\d+\.\d+\.\d+(?:-[\w.-]+)?)/m.exec(res.stdout ?? '');
  if (res.error || res.status !== 0 || !match) throw new Error('cannot read gridz --version');
  return match[1];
}

// `gridz recalc` prints {"sheets": {<sheet>: {"<row>,<col>": [value, kind]}}}: rows and columns from 0;
// kind 2 = number, 3 = boolean, 4 = text, "e" = an error (Excel's text, as #DIV/0!). A blank answer is
// absent.
type Typed = [ number | string | boolean, 2 | 3 | 4 | 'e' ];
type Values = { sheets: Record<string, Record<string, Typed>> };

function rowCol (ref: string): string {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)$/.exec(ref.toUpperCase());
  if (!m) throw new Error(`not a cell reference: ${ref}`);
  let col = 0;
  for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64;
  return `${Number(m[2]) - 1},${col - 1}`;
}

let probedVersion: string | undefined;

export const engine = {
  name: 'zillionengine',
  get version () {
    return probedVersion ??= version();
  },
  warmUp: false,
  inProcess: false,
  options: { input: 'xlsx', recalculate: true },
  async buildFile (fixture: string, _cases: CaseCell[]) {
    const budget = Math.max(5000, Number(process.env.REPLAY_TIMEOUT_MS ?? 60000) - 5000);
    const res = await runLimited(GRIDZ_CLI, [ 'recalc', fixture, '--lang', 'en' ], { timeoutMs: budget, maxBuffer: 256 * 1024 * 1024 });
    if (res.error) throw res.error;
    if (res.status !== 0) throw new Error(`gridz recalc (exit ${res.status}): ${(res.stderr || '').trim().split('\n').pop()?.slice(0, 300)}`);
    const values: Values = JSON.parse(res.stdout);
    return (c: CaseCell): EngineValue => {
      const v = values.sheets[c.sheet]?.[rowCol(c.ref)];
      return v === undefined ? null : v[0];
    };
  },
} satisfies Engine;

export function checkPrerequisites (): void {
  const res = spawnSync(GRIDZ_CLI, [ '--version' ], { encoding: 'utf8' });
  if (res.error || res.status !== 0) {
    throw new Error(`gridz not found or failed to start (download the pinned release, or set GRIDZ_CLI)`);
  }
}

// recalc-canary.xlsx: A3 is =A1+A2 over 1 and 2, its cached value poisoned to 99999.
async function verify (): Promise<void> {
  const canary = join(import.meta.dirname, 'recalc-canary.xlsx');
  const read = await engine.buildFile(canary, [ { sheet: 'Sheet1', ref: 'A3' } ]);
  const got = read({ sheet: 'Sheet1', ref: 'A3' });
  const ok = got === 3;
  console.log('recalc-canary.xlsx: A3 is =A1+A2 over 1 and 2, with its cached value set to 99999.');
  console.log(`gridz recalc returned ${got} -> ${ok ? 'RECALCULATED (scores are real)' : 'PASSED THE CACHE THROUGH (scores would be meaningless)'}`);
  process.exitCode = ok ? 0 : 1;
}

if (import.meta.main) {
  checkPrerequisites();
  if (process.argv.includes('--verify-recalc')) await verify();
  else await replay(engine, import.meta.url);
}
