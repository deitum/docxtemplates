/**
 * Random templates for property tests, along with the report each one should
 * produce.
 *
 * A template is generated as a tree of constructs (`Block`, `Inline`), then
 * written out twice: as the paragraphs and tables a user would type in Word,
 * and as the paragraphs and tables the report should contain, worked out here
 * without the engine. The XML of each paragraph is built from its text with
 * the runs cut at random places and wrapped the way Word wraps them, since Word
 * re-splits and merges runs whenever it saves a document, whatever the author
 * does.
 *
 * Everything is driven by a seeded PRNG, so a failing case can be replayed from
 * its seed.
 */
import { makeDocx, nodeText } from './helpers';
import { type Node } from '../types';

// ==========================================
// PRNG
// ==========================================

export type Random = {
  /** Uniform in [0, 1). */
  next: () => number;
  /** Uniform integer in [0, n). */
  int: (n: number) => number;
  chance: (p: number) => boolean;
  pick: <T>(items: readonly T[]) => T;
};

/** mulberry32: tiny, fast, and good enough to spread test cases around. */
export const seededRandom = (seed: number): Random => {
  let state = seed | 0;
  const next = () => {
    state = (state + 0x6d2b79f5) | 0;
    let t = Math.imul(state ^ (state >>> 15), 1 | state);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  const int = (n: number) => Math.floor(next() * n);
  return {
    next,
    int,
    chance: p => next() < p,
    pick: items => items[int(items.length)] as (typeof items)[number],
  };
};

// ==========================================
// The constructs
// ==========================================

type Cond =
  | { kind: 'flag'; i: number }
  | { kind: 'loopVar'; v: string }
  /** Throws; only generated when an `errorHandler` turns that into a value. */
  | { kind: 'broken' };

type Branches<T> = {
  cond: Cond;
  then: T[];
  elseIfs: { cond: Cond; body: T[] }[];
  otherwise?: T[];
};

interface InlineIf extends Branches<Inline> {
  t: 'if';
}

type Inline =
  | { t: 'text'; s: string }
  | { t: 'ins'; i: number }
  | { t: 'loopVar'; v: string }
  /** An INS that throws, see `Cond`. */
  | { t: 'broken' }
  | InlineIf
  | { t: 'for'; v: string; arr: number; body: Inline[] };

interface RowIf extends Branches<TableItem> {
  t: 'if';
}

/**
 * What a table is made of. Constructs around rows have their commands in rows
 * of their own, as the README shows. `span` is the other layout: an IF opening
 * in the first cell of a row and closing in its last one, which acts on the
 * cells; what that should produce is not pinned down here.
 */
type TableItem =
  /** One paragraph per cell. */
  | { t: 'row'; cells: Inline[][] }
  | RowIf
  | { t: 'for'; v: string; arr: number; body: TableItem[] }
  | { t: 'span'; cond: Cond; cells: Inline[][] };

/**
 * What shares the paragraph of a command of a construct that spans
 * paragraphs: text (and inline constructs) ahead of the command, and after it.
 */
type Around = { before: Inline[]; after: Inline[] };

interface BlockIf extends Branches<Block> {
  t: 'if';
  /** The IF paragraph, one per ELSE-IF, the ELSE one if any, then END-IF. */
  around: Around[];
}

type Block =
  | { t: 'p'; body: Inline[] }
  | BlockIf
  | {
      t: 'for';
      v: string;
      arr: number;
      body: Block[];
      open: Around;
      close: Around;
    }
  | { t: 'table'; width: number; items: TableItem[] };

export type FuzzOptions = {
  /** An IF inside an IF on the same paragraph. */
  nestedInlineIf: boolean;
  elseIf: boolean;
  tables: boolean;
  /** Commands that throw, with an `errorHandler` returning `ERROR_VALUE`. */
  errors: boolean;
  /**
   * Text ahead of and after the commands of a construct that spans
   * paragraphs, in their paragraphs.
   */
  mixedParagraphs: boolean;
};

export const ALL_FEATURES: FuzzOptions = {
  nestedInlineIf: true,
  elseIf: true,
  tables: true,
  errors: true,
  mixedParagraphs: true,
};

export const ERROR_VALUE = 'ERR!';

/**
 * `\t` is written as a `w:tab`: what is not text must not leak either. It
 * comes with text, since a paragraph whose text is nothing but commands and
 * tabs is dropped from the report, tabs and all.
 */
const WORDS = ['a', 'bb', 'c d', ' ', 'x.', 'Ж', '(e)', '  ', '\t.', 'f\tg'];

export type FuzzData = {
  c0: boolean;
  c1: boolean;
  c2: boolean;
  v0: string;
  v1: string;
  xs0: number[];
  xs1: number[];
};

export const randomData = (rnd: Random): FuzzData => {
  const list = () => Array.from({ length: rnd.int(4) }, () => 1 + rnd.int(3));
  return {
    c0: rnd.chance(0.5),
    c1: rnd.chance(0.5),
    c2: rnd.chance(0.5),
    v0: 'V0',
    v1: 'V1',
    xs0: list(),
    xs1: list(),
  };
};

const generate = (rnd: Random, opts: FuzzOptions): Block[] => {
  let loopVars = 0;
  const newLoopVar = () => `x${loopVars++}`;

  const cond = (vars: string[]): Cond => {
    if (opts.errors && rnd.chance(0.1)) return { kind: 'broken' };
    if (vars.length > 0 && rnd.chance(0.3))
      return { kind: 'loopVar', v: rnd.pick(vars) };
    return { kind: 'flag', i: rnd.int(3) };
  };

  const branches = <T>(body: () => T[], vars: string[]): Branches<T> => ({
    cond: cond(vars),
    then: body(),
    elseIfs:
      opts.elseIf && rnd.chance(0.3)
        ? Array.from({ length: 1 + rnd.int(2) }, () => ({
            cond: cond(vars),
            body: body(),
          }))
        : [],
    ...(rnd.chance(0.4) ? { otherwise: body() } : {}),
  });

  const inlines = (depth: number, vars: string[], inIf: boolean): Inline[] =>
    Array.from({ length: 1 + rnd.int(4) }, (): Inline => {
      const r = rnd.next();
      if (r < 0.4 || depth >= 2) return { t: 'text', s: rnd.pick(WORDS) };
      if (r < 0.5) return { t: 'ins', i: rnd.int(2) };
      if (r < 0.55 && vars.length > 0)
        return { t: 'loopVar', v: rnd.pick(vars) };
      if (r < 0.58 && opts.errors) return { t: 'broken' };
      if (r < 0.8 && (!inIf || opts.nestedInlineIf))
        return {
          t: 'if',
          ...branches(() => inlines(depth + 1, vars, true), vars),
        };
      const v = newLoopVar();
      return {
        t: 'for',
        v,
        arr: rnd.int(2),
        body: inlines(depth + 1, [...vars, v], inIf),
      };
    });

  const cells = (width: number, vars: string[]) =>
    Array.from({ length: width }, () => inlines(1, vars, false));

  const tableItems = (
    width: number,
    depth: number,
    vars: string[]
  ): TableItem[] =>
    Array.from({ length: 1 + rnd.int(3) }, (): TableItem => {
      const r = rnd.next();
      if (r < 0.5 || depth >= 2) return { t: 'row', cells: cells(width, vars) };
      if (r < 0.7)
        return {
          t: 'if',
          ...branches(() => tableItems(width, depth + 1, vars), vars),
        };
      if (r < 0.9 || width < 2) {
        const v = newLoopVar();
        return {
          t: 'for',
          v,
          arr: rnd.int(2),
          body: tableItems(width, depth + 1, [...vars, v]),
        };
      }
      return { t: 'span', cond: cond(vars), cells: cells(width, vars) };
    });

  // Something to put next to a command, or nothing. An IF there sits on the
  // line of the IF the command may belong to
  const aside = (vars: string[]): Inline[] =>
    opts.mixedParagraphs && rnd.chance(0.3) ? inlines(1, vars, true) : [];
  const around = (outer: string[], inner = outer): Around => ({
    before: aside(outer),
    after: aside(inner),
  });

  const blocks = (depth: number, vars: string[]): Block[] =>
    Array.from({ length: 1 + rnd.int(3) }, (): Block => {
      const r = rnd.next();
      if (r < 0.5 || depth >= 2)
        return { t: 'p', body: inlines(0, vars, false) };
      if (opts.tables && r < 0.6) {
        const width = 1 + rnd.int(3);
        return { t: 'table', width, items: tableItems(width, 0, vars) };
      }
      if (r < 0.8) {
        const b = branches(() => blocks(depth + 1, vars), vars);
        const commands = 2 + b.elseIfs.length + (b.otherwise ? 1 : 0);
        return {
          t: 'if',
          ...b,
          around: Array.from({ length: commands }, () => around(vars)),
        };
      }
      const v = newLoopVar();
      const inner = [...vars, v];
      return {
        t: 'for',
        v,
        arr: rnd.int(2),
        body: blocks(depth + 1, inner),
        open: around(vars, inner),
        close: around(inner, vars),
      };
    });

  return blocks(0, []);
};

// ==========================================
// Writing the template out
// ==========================================

/** A table: rows of cells of paragraphs. */
type TableText = string[][][];

/** What a template's body is made of, before it is turned into XML. */
export type Paragraphs = (string | { table: TableText })[];

type Delimiters = [string, string];

const condSource = (c: Cond) =>
  c.kind === 'flag'
    ? `c${c.i}`
    : c.kind === 'loopVar'
      ? `$${c.v} > 1`
      : 'missing.value';

/** The paragraphs a user would type, one string per paragraph. */
const templateSource = (
  blocks: Block[],
  [open, close]: Delimiters
): { paragraphs: Paragraphs; wellFormed: boolean } => {
  const cmd = (code: string) => `${open}${code}${close}`;
  let wellFormed = true;

  // IF, its branches and END-IF, each command turned into an `Out` by
  // `command`, each branch by `body`
  const branchesSource = <T, Out>(
    b: Branches<T>,
    body: (items: T[]) => Out[],
    command: (code: string) => Out
  ): Out[] => [
    command(`IF ${condSource(b.cond)}`),
    ...body(b.then),
    ...b.elseIfs.flatMap(e => [
      command(`ELSE-IF ${condSource(e.cond)}`),
      ...body(e.body),
    ]),
    ...(b.otherwise ? [command('ELSE'), ...body(b.otherwise)] : []),
    command('END-IF'),
  ];

  const inlineSource = (items: Inline[]): string =>
    items
      .map(item => {
        switch (item.t) {
          case 'text':
            return item.s;
          case 'ins':
            return cmd(`v${item.i}`);
          case 'loopVar':
            return cmd(`$${item.v}`);
          case 'broken':
            return cmd('missing.value');
          case 'if':
            return branchesSource(item, body => [inlineSource(body)], cmd).join(
              ''
            );
          case 'for':
            return (
              cmd(`FOR ${item.v} IN xs${item.arr}`) +
              inlineSource(item.body) +
              cmd(`END-FOR ${item.v}`)
            );
        }
      })
      .join('');

  const commandParagraph = (command: string, { before, after }: Around) =>
    inlineSource(before) + command + inlineSource(after);

  // A row holding a command, in its first cell
  const commandRow = (command: string, width: number): string[][] => [
    [command],
    ...Array.from({ length: width - 1 }, () => ['']),
  ];

  const rowsSource = (items: TableItem[], width: number): TableText =>
    items.flatMap((item): TableText => {
      switch (item.t) {
        case 'row':
          return [item.cells.map(c => [inlineSource(c)])];
        case 'if':
          return branchesSource(
            item,
            body => rowsSource(body, width),
            code => commandRow(cmd(code), width)
          );
        case 'for':
          return [
            commandRow(cmd(`FOR ${item.v} IN xs${item.arr}`), width),
            ...rowsSource(item.body, width),
            commandRow(cmd(`END-FOR ${item.v}`), width),
          ];
        case 'span': {
          wellFormed = false;
          const row = item.cells.map(c => [inlineSource(c)]);
          const first = row[0] as string[];
          const last = row[row.length - 1] as string[];
          first[0] = cmd(`IF ${condSource(item.cond)}`) + (first[0] as string);
          last[last.length - 1] =
            (last[last.length - 1] as string) + cmd('END-IF');
          return [row];
        }
      }
    });

  const write = (items: Block[]): Paragraphs =>
    items.flatMap((b): Paragraphs => {
      switch (b.t) {
        case 'p':
          return [inlineSource(b.body)];
        case 'table':
          return [{ table: rowsSource(b.items, b.width) }];
        case 'if': {
          let k = 0;
          return branchesSource(b, write, code =>
            commandParagraph(cmd(code), b.around[k++] as Around)
          );
        }
        case 'for':
          return [
            commandParagraph(cmd(`FOR ${b.v} IN xs${b.arr}`), b.open),
            ...write(b.body),
            commandParagraph(cmd(`END-FOR ${b.v}`), b.close),
          ];
      }
    });

  return { paragraphs: write(blocks), wellFormed };
};

// ==========================================
// The expected report
// ==========================================

/**
 * A report, reduced to what the tests compare: the text of each non-empty
 * paragraph, and for each table the text of each cell of each row (the text
 * of its non-empty paragraphs, joined by `|`).
 */
export type ReportShape = (string | { rows: string[][] })[];

type Env = Record<string, number>;

const evalCond = (c: Cond, data: FuzzData, env: Env): boolean => {
  switch (c.kind) {
    case 'flag':
      return data[`c${c.i}` as 'c0'];
    case 'loopVar':
      return (env[c.v] as number) > 1;
    case 'broken':
      // The errorHandler's value stands in for the condition: truthy
      return true;
  }
};

const selectBranch = <T>(
  b: Branches<T>,
  data: FuzzData,
  env: Env
): T[] | undefined => {
  if (evalCond(b.cond, data, env)) return b.then;
  const elseIf = b.elseIfs.find(e => evalCond(e.cond, data, env));
  return elseIf ? elseIf.body : b.otherwise;
};

const listOf = (arr: number, data: FuzzData) => data[`xs${arr}` as 'xs0'];

const inlineText = (items: Inline[], data: FuzzData, env: Env): string =>
  items
    .map(item => {
      switch (item.t) {
        case 'text':
          return item.s;
        case 'ins':
          return data[`v${item.i}` as 'v0'];
        case 'loopVar':
          return String(env[item.v]);
        case 'broken':
          return ERROR_VALUE;
        case 'if': {
          const branch = selectBranch(item, data, env);
          return branch ? inlineText(branch, data, env) : '';
        }
        case 'for':
          return listOf(item.arr, data)
            .map(x => inlineText(item.body, data, { ...env, [item.v]: x }))
            .join('');
      }
    })
    .join('');

const expectedRows = (
  items: TableItem[],
  data: FuzzData,
  env: Env
): string[][] =>
  items.flatMap((item): string[][] => {
    switch (item.t) {
      case 'row':
      case 'span':
        return [item.cells.map(c => inlineText(c, data, env))];
      case 'if': {
        const branch = selectBranch(item, data, env);
        return branch ? expectedRows(branch, data, env) : [];
      }
      case 'for':
        return listOf(item.arr, data).flatMap(x =>
          expectedRows(item.body, data, { ...env, [item.v]: x })
        );
    }
  });

/**
 * Collects the report while the template is walked: the text rendered, and
 * where a paragraph of the report ends. A paragraph of the template ends one
 * as soon as it is walked, whether its text renders or not; so does each pass
 * through a FOR that spans paragraphs, except the last. Text after a command
 * thus shares the paragraph of whatever renders before it there, if anything
 * does, and text ahead of a construct renders once, before it, however many
 * times the construct renders. The report leaves out the paragraphs that come
 * out empty, and the tables none of whose rows render.
 */
type Report = {
  text: (s: string) => void;
  /** The end of a paragraph. */
  end: () => void;
  table: (rows: string[][]) => void;
  shape: () => ReportShape;
};

const newReport = (): Report => {
  const shape: ReportShape = [];
  let paragraph = '';
  const end = () => {
    if (paragraph !== '') shape.push(paragraph);
    paragraph = '';
  };
  return {
    text: s => {
      paragraph += s;
    },
    end,
    table: rows => {
      end();
      // A table none of whose rows render is not in the report
      if (rows.length > 0) shape.push({ rows });
    },
    shape: () => {
      end();
      return shape;
    },
  };
};

/** The branch an IF renders, if any; `undefined` if none. */
const selectedBranch = <T>(
  b: Branches<T>,
  data: FuzzData,
  env: Env
): number | undefined => {
  if (evalCond(b.cond, data, env)) return 0;
  const elseIf = b.elseIfs.findIndex(e => evalCond(e.cond, data, env));
  if (elseIf >= 0) return 1 + elseIf;
  return b.otherwise ? 1 + b.elseIfs.length : undefined;
};

/**
 * Walks `blocks` into `report`. `rendered` is false inside what does not
 * render, which is walked once all the same: an IF whose branch is not
 * selected, a FOR with nothing to loop over.
 */
const walkBlocks = (
  blocks: Block[],
  data: FuzzData,
  env: Env,
  rendered: boolean,
  report: Report
): void => {
  const text = (items: Inline[], on: boolean, scope = env) => {
    if (on) report.text(inlineText(items, data, scope));
  };
  for (const b of blocks) {
    switch (b.t) {
      case 'p':
        text(b.body, rendered);
        report.end();
        break;
      case 'table':
        if (rendered) report.table(expectedRows(b.items, data, env));
        break;
      case 'if': {
        const selected = rendered ? selectedBranch(b, data, env) : undefined;
        const bodies = [
          b.then,
          ...b.elseIfs.map(e => e.body),
          ...(b.otherwise ? [b.otherwise] : []),
        ];
        const around = (k: number) => b.around[k] as Around;
        text(around(0).before, rendered);
        bodies.forEach((body, k) => {
          const on = k === selected;
          text(around(k).after, on);
          report.end();
          walkBlocks(body, data, env, on, report);
          text(around(k + 1).before, on);
        });
        text(around(bodies.length).after, rendered);
        report.end();
        break;
      }
      case 'for': {
        const items = rendered ? listOf(b.arr, data) : [];
        text(b.open.before, rendered);
        if (items.length === 0) {
          report.end();
          walkBlocks(b.body, data, env, false, report);
        }
        items.forEach((x, i) => {
          const scope = { ...env, [b.v]: x };
          if (i > 0) report.end();
          text(b.open.after, true, scope);
          report.end();
          walkBlocks(b.body, data, scope, true, report);
          text(b.close.before, true, scope);
        });
        text(b.close.after, rendered);
        report.end();
        break;
      }
    }
  }
};

const expectedShape = (blocks: Block[], data: FuzzData): ReportShape => {
  const report = newReport();
  walkBlocks(blocks, data, {}, true, report);
  return report.shape();
};

// ==========================================
// A test case
// ==========================================

export type FuzzCase = {
  seed: number;
  paragraphs: Paragraphs;
  delimiters: Delimiters;
  /** `null` for the templates whose report is not pinned down. */
  expected: (data: FuzzData) => ReportShape | null;
};

export const fuzzCase = (
  seed: number,
  opts: FuzzOptions,
  delimiters: Delimiters = ['+++', '+++']
): FuzzCase => {
  const rnd = seededRandom(seed);
  const blocks = generate(rnd, opts);
  const { paragraphs, wellFormed } = templateSource(blocks, delimiters);
  return {
    seed,
    paragraphs,
    delimiters,
    expected: data => (wellFormed ? expectedShape(blocks, data) : null),
  };
};

// ==========================================
// XML
// ==========================================

const escapeXml = (text: string) =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** Cuts `text` into pieces at up to `maxCuts` random places. */
const cutRandomly = (text: string, rnd: Random, maxCuts: number): string[] => {
  if (text.length < 2) return [text];
  const cuts = new Set<number>();
  const count = rnd.int(maxCuts + 1);
  for (let i = 0; i < count; i++) cuts.add(1 + rnd.int(text.length - 1));
  const at = [0, ...[...cuts].sort((a, b) => a - b), text.length];
  return at.slice(1).map((end, i) => text.slice(at[i], end));
};

const RUN_PROPS = [
  '',
  '<w:rPr><w:b/></w:rPr>',
  '<w:rPr><w:rFonts w:ascii="Times New Roman"/><w:sz w:val="18"/></w:rPr>',
];

/** What Word leaves between runs. */
const BETWEEN_RUNS = [
  '<w:proofErr w:type="spellStart"/>',
  '<w:proofErr w:type="spellEnd"/>',
  '<w:bookmarkStart w:id="0" w:name="_GoBack"/><w:bookmarkEnd w:id="0"/>',
];

/** What Word wraps runs in. */
const WRAPPERS: [string, string][] = [
  ['<w:hyperlink w:history="1">', '</w:hyperlink>'],
  ['<w:ins w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z">', '</w:ins>'],
  ['<w:smartTag w:uri="urn:x" w:element="y">', '</w:smartTag>'],
];

export type Layout = {
  /** Up to how many cuts per paragraph; 0 keeps each paragraph in one run. */
  maxCuts: number;
  /** Whether to add run properties, proofing marks and wrappers. */
  decorate: boolean;
};

/** The contents of a run: its text, with a `w:tab` for each `\t`. */
const runContent = (piece: string) =>
  piece
    .split('\t')
    .map(t => `<w:t xml:space="preserve">${escapeXml(t)}</w:t>`)
    .join('<w:tab/>');

const paragraphXml = (text: string, rnd: Random, layout: Layout): string => {
  const runs = cutRandomly(text, rnd, layout.maxCuts).map(
    piece =>
      `<w:r>${layout.decorate ? rnd.pick(RUN_PROPS) : ''}` +
      `${runContent(piece)}</w:r>`
  );
  if (!layout.decorate) return `<w:p>${runs.join('')}</w:p>`;
  const parts: string[] = [];
  for (let i = 0; i < runs.length; i++) {
    if (rnd.chance(0.2)) parts.push(rnd.pick(BETWEEN_RUNS));
    if (rnd.chance(0.15)) {
      // Wrap this run and maybe a few after it
      const [open, close] = rnd.pick(WRAPPERS);
      const end = Math.min(runs.length, i + 1 + rnd.int(3));
      parts.push(open + runs.slice(i, end).join('') + close);
      i = end - 1;
    } else parts.push(runs[i] as string);
  }
  return `<w:p>${parts.join('')}</w:p>`;
};

const tableXml = (table: TableText, rnd: Random, layout: Layout) =>
  '<w:tbl>' +
  table
    .map(
      row =>
        '<w:tr>' +
        row
          .map(
            cell =>
              '<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>' +
              cell.map(t => paragraphXml(t, rnd, layout)).join('') +
              '</w:tc>'
          )
          .join('') +
        '</w:tr>'
    )
    .join('') +
  '</w:tbl>';

export const templateOf = (
  paragraphs: Paragraphs,
  rnd: Random,
  layout: Layout
): Promise<Buffer> =>
  makeDocx({
    bodyXml: paragraphs
      .map(p =>
        typeof p === 'string'
          ? paragraphXml(p, rnd, layout)
          : tableXml(p.table, rnd, layout)
      )
      .join(''),
  });

// ==========================================
// Reading the report back
// ==========================================

const isElement = (node: Node, tag: string) =>
  !node._fTextNode && node._tag === tag;

/** The text of a paragraph, with `\t` for each `w:tab`. */
const paragraphText = (node: Node): string => {
  if (node._fTextNode) return nodeText(node);
  if (node._tag === 'w:tab') return '\t';
  return node._children.map(paragraphText).join('');
};

const nonEmptyParagraphs = (node: Node): string[] => {
  if (node._fTextNode) return [];
  if (node._tag === 'w:p') {
    const text = paragraphText(node);
    return text === '' ? [] : [text];
  }
  return node._children.flatMap(nonEmptyParagraphs);
};

const hasBelow = (node: Node, tags: string[]): boolean =>
  node._children.some(
    child =>
      !child._fTextNode && (tags.includes(child._tag) || hasBelow(child, tags))
  );

/**
 * What commands must not leave behind, as Word reports a document as damaged
 * for the last two at least: a table with no rows, a row with no cells, a
 * cell with no paragraph. One line per offender; none for a sound report.
 */
export const structureProblems = (report: Node): string[] => {
  const problems: string[] = [];
  const visit = (node: Node) => {
    if (node._fTextNode) return;
    if (node._tag === 'w:tbl' && !hasBelow(node, ['w:tr']))
      problems.push('a table with no rows');
    if (node._tag === 'w:tr' && !hasBelow(node, ['w:tc']))
      problems.push('a row with no cells');
    if (
      node._tag === 'w:tc' &&
      !node._children.some(
        child => isElement(child, 'w:p') || isElement(child, 'w:altChunk')
      )
    )
      problems.push('a cell with no paragraph');
    node._children.forEach(visit);
  };
  visit(report);
  return problems;
};

/**
 * How many more `w:bookmarkStart` than `w:bookmarkEnd` the report holds, by
 * `w:id`: nothing for a report whose bookmarks all start and end.
 */
export const unpairedBookmarks = (report: Node): Record<string, number> => {
  const balance: Record<string, number> = {};
  const visit = (node: Node) => {
    if (node._fTextNode) return;
    const step =
      node._tag === 'w:bookmarkStart'
        ? 1
        : node._tag === 'w:bookmarkEnd'
          ? -1
          : 0;
    if (step !== 0) {
      const id = String(node._attrs['w:id']);
      balance[id] = (balance[id] ?? 0) + step;
    }
    node._children.forEach(visit);
  };
  visit(report);
  return Object.fromEntries(
    Object.entries(balance).filter(([, count]) => count !== 0)
  );
};

/** The `ReportShape` of a rendered report. */
export const reportShape = (report: Node): ReportShape => {
  const shape: ReportShape = [];
  const walk = (node: Node) => {
    if (node._fTextNode) return;
    if (node._tag === 'w:p') {
      const text = paragraphText(node);
      if (text !== '') shape.push(text);
      return;
    }
    if (node._tag === 'w:tbl') {
      shape.push({
        rows: node._children
          .filter(row => isElement(row, 'w:tr'))
          .map(row =>
            row._children
              .filter(cell => isElement(cell, 'w:tc'))
              .map(cell => nonEmptyParagraphs(cell).join('|'))
          ),
      });
      return;
    }
    node._children.forEach(walk);
  };
  walk(report);
  return shape;
};
