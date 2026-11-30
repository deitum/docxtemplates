/**
 * Property tests over random templates (see `templateFuzz.ts`):
 *
 * - the report holds what the template says, worked out without the engine,
 *   for every template whose meaning is pinned down;
 * - the report does not depend on how the text of each paragraph is cut into
 *   runs, nor on the proofing marks, bookmarks, hyperlinks and tracked
 *   insertions Word puts between and around them. Word re-splits runs whenever
 *   it saves a document, so a template that only works with some cuts breaks
 *   after an unrelated edit.
 *
 * The seeds are fixed, so the cases are the same on every run, and a failure
 * names the case to replay. `FUZZ_SEEDS=2000` runs many more of them.
 */
import { describe, expect, it } from 'vitest';
import { createReport } from '../index';
import {
  ALL_FEATURES,
  ERROR_VALUE,
  type FuzzCase,
  type FuzzData,
  type FuzzOptions,
  fuzzCase,
  type Layout,
  randomData,
  reportShape,
  seededRandom,
  structureProblems,
  templateOf,
  unpairedBookmarks,
} from './templateFuzz';
import { type Node } from '../types';

const SEEDS = Number(process.env.FUZZ_SEEDS ?? 60);
const DATA_PER_TEMPLATE = 3;

const NONE: FuzzOptions = {
  nestedInlineIf: false,
  elseIf: false,
  tables: false,
  errors: false,
  mixedParagraphs: false,
};

const CONFIGS: {
  name: string;
  opts: FuzzOptions;
  delimiters?: [string, string];
}[] = [
  { name: 'paragraphs', opts: NONE },
  {
    name: 'tables, ELSE-IF and nested IFs',
    opts: { ...NONE, tables: true, elseIf: true, nestedInlineIf: true },
  },
  { name: 'every feature', opts: ALL_FEATURES },
  {
    name: 'every feature, ${ } delimiters',
    opts: ALL_FEATURES,
    delimiters: ['${', '}'],
  },
];

const SINGLE_RUNS: Layout = { maxCuts: 0, decorate: false };
const SPLIT_LAYOUTS: Layout[] = [
  { maxCuts: 6, decorate: false },
  { maxCuts: 6, decorate: true },
  { maxCuts: 12, decorate: false },
  { maxCuts: 12, decorate: true },
];

/** The report of a case, with its paragraphs cut into runs as `layout` says. */
const renderReport = async (
  c: FuzzCase,
  opts: FuzzOptions,
  data: FuzzData,
  layout: Layout,
  layoutSeed: number
): Promise<Node> =>
  createReport(
    {
      template: await templateOf(
        c.paragraphs,
        seededRandom(layoutSeed),
        layout
      ),
      data,
      noSandbox: true,
      cmdDelimiter: c.delimiters,
      // Small templates: a loop that runs away is a bug, and should fail fast
      maximumWalkingDepth: 200_000,
      ...(opts.errors ? { errorHandler: () => ERROR_VALUE } : {}),
    },
    'JS'
  );

/** The report, reduced to its shape, or the message of the error it threw. */
const renderCase = async (
  c: FuzzCase,
  opts: FuzzOptions,
  data: FuzzData,
  layout: Layout,
  layoutSeed: number
): Promise<string> => {
  try {
    const report = await renderReport(c, opts, data, layout, layoutSeed);
    return JSON.stringify(reportShape(report));
  } catch (err) {
    return `ERROR ${(err as Error).message}`;
  }
};

/** Every template and data set of a configuration. */
const cases = function* (opts: FuzzOptions, delimiters?: [string, string]) {
  for (let seed = 1; seed <= SEEDS; seed++) {
    const c = fuzzCase(seed, opts, delimiters);
    for (let d = 0; d < DATA_PER_TEMPLATE; d++) {
      const data = randomData(seededRandom(seed * 7919 + d));
      yield { c, data, id: `seed ${seed}, data ${d}` };
    }
  }
};

/** Keeps the failure report readable when many cases fail. */
const firstFew = (failures: string[]) =>
  failures.slice(0, 3).join('\n\n') +
  (failures.length > 3 ? `\n\n… and ${failures.length - 3} more` : '');

describe.each(CONFIGS)('$name', ({ opts, delimiters }) => {
  it('renders what the template says', { timeout: 60_000 }, async () => {
    const failures: string[] = [];
    let checked = 0;
    for (const { c, data, id } of cases(opts, delimiters)) {
      const expected = c.expected(data);
      if (expected == null) continue;
      checked++;
      const got = await renderCase(c, opts, data, SINGLE_RUNS, 0);
      if (got !== JSON.stringify(expected))
        failures.push(
          `${id}: ${JSON.stringify(c.paragraphs)}\n` +
            `data: ${JSON.stringify(data)}\n` +
            `expected: ${JSON.stringify(expected)}\n` +
            `got:      ${got}`
        );
    }
    expect(firstFew(failures)).toEqual('');
    // Make sure the generator did not drift into producing nothing checkable
    expect(checked).toBeGreaterThan(SEEDS);
  });

  it(
    'renders the same however the runs are cut',
    { timeout: 120_000 },
    async () => {
      const failures: string[] = [];
      for (const { c, data, id } of cases(opts, delimiters)) {
        const single = await renderCase(c, opts, data, SINGLE_RUNS, 0);
        for (const [k, layout] of SPLIT_LAYOUTS.entries()) {
          const layoutSeed = c.seed * 104729 + k;
          const split = await renderCase(c, opts, data, layout, layoutSeed);
          if (split === single) continue;
          failures.push(
            `${id}, layout ${k} (seed ${layoutSeed}): ` +
              `${JSON.stringify(c.paragraphs)}\n` +
              `data: ${JSON.stringify(data)}\n` +
              `one run per paragraph: ${single}\n` +
              `cut into runs:         ${split}`
          );
          break;
        }
      }
      expect(firstFew(failures)).toEqual('');
    }
  );

  it(
    'renders a document that is sound, however the runs are cut',
    { timeout: 120_000 },
    async () => {
      // Also for the templates whose report is not pinned down: whatever
      // they render, Word has to open it. The bookmarks are those Word leaves
      // between runs, see `BETWEEN_RUNS`.
      const failures: string[] = [];
      let checked = 0;
      const layouts = [SINGLE_RUNS, ...SPLIT_LAYOUTS.filter(l => l.decorate)];
      for (const { c, data, id } of cases(opts, delimiters)) {
        for (const [k, layout] of layouts.entries()) {
          const layoutSeed = c.seed * 104729 + k;
          let report: Node;
          try {
            report = await renderReport(c, opts, data, layout, layoutSeed);
          } catch {
            // A template that is rejected renders nothing to check
            continue;
          }
          checked++;
          const problems = [
            ...new Set(structureProblems(report)),
            ...Object.entries(unpairedBookmarks(report)).map(
              ([bookmark, count]) =>
                `bookmark ${bookmark}: ${count} more starts than ends`
            ),
          ];
          if (problems.length === 0) continue;
          failures.push(
            `${id}, layout ${k} (seed ${layoutSeed}): ` +
              `${JSON.stringify(c.paragraphs)}\n` +
              `data: ${JSON.stringify(data)}\n` +
              `problems: ${problems.join('; ')}`
          );
          break;
        }
      }
      expect(firstFew(failures)).toEqual('');
      expect(checked).toBeGreaterThan(SEEDS);
    }
  );
});
