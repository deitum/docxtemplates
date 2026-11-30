/**
 * To render a FOR iteration or the selected branch of an IF, the walk goes
 * back to the construct's opening command, and carries on from right after
 * it. Whatever precedes the command in its paragraph, row or cell renders
 * once, before the construct, whatever the construct renders: nothing of it is
 * walked again.
 *
 * Word merges and splits runs on its own whenever a document is saved, so
 * whether a command shares its run with text ahead of it is not something the
 * template author controls: several tests here render the same line cut into
 * runs in different places, and expect the same report.
 *
 * `maximumWalkingDepth` is kept low so that a regression back to the infinite
 * loops of upstream issue #340 fails fast instead of timing out.
 */
import { describe, expect, it } from 'vitest';
import { getError, makeDocx, nodeText, readFixture } from './helpers';
import { createReport } from '../index';
import { InvalidCommandError } from '../errors';
import { type Node, type UserOptions } from '../types';
import {
  type ReportShape,
  reportShape,
  structureProblems,
} from './templateFuzz';

/** A paragraph with one `w:r` per string. */
const p = (...runs: string[]) =>
  `<w:p>${runs
    .map(t => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`)
    .join('')}</w:p>`;

/** A run with `props` for its `w:rPr` (none if empty), one `w:t` per string. */
const styled = (props: string, ...texts: string[]) =>
  `<w:r>${props === '' ? '' : `<w:rPr>${props}</w:rPr>`}${texts
    .map(t => `<w:t xml:space="preserve">${t}</w:t>`)
    .join('')}</w:r>`;

/** A paragraph with properties: `<w:jc w:val="${align}"/>`. */
const aligned = (align: string, ...runs: string[]) =>
  p(...runs).replace('<w:p>', `<w:p><w:pPr><w:jc w:val="${align}"/></w:pPr>`);

/** A table, one array of cells per row; each cell is paragraph XML. */
const table = (...rows: string[][]) =>
  `<w:tbl>${rows
    .map(
      row => `<w:tr>${row.map(cell => `<w:tc>${cell}</w:tc>`).join('')}</w:tr>`
    )
    .join('')}</w:tbl>`;

/** The properties a table comes with. */
const TABLE_PROPS = '<w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid>';

/** `table`, with the properties and the column grid Word gives every table. */
const gridTable = (...rows: string[][]) =>
  table(...rows).replace('<w:tbl>', `<w:tbl>${TABLE_PROPS}`);

const TAB = '<w:r><w:tab/></w:r>';
const BREAK = '<w:r><w:br/></w:r>';
const DRAWING =
  '<w:r><w:drawing>' +
  '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
  '<wp:docPr id="7" name="Picture"/></wp:inline></w:drawing></w:r>';

type Options = Omit<UserOptions, 'template' | 'data'>;

const reportOf = async (bodyXml: string, data: object, options: Options = {}) =>
  createReport(
    {
      noSandbox: true,
      maximumWalkingDepth: 50_000,
      template: await makeDocx({ bodyXml }),
      data,
      ...options,
    },
    'JS'
  );

const render = async (
  bodyXml: string,
  data: object,
  options: Options = {}
): Promise<ReportShape> => reportShape(await reportOf(bodyXml, data, options));

/**
 * The distinct reports that `layouts`, the same template with its runs cut in
 * different places, render to: a single one, if the cuts make no difference.
 */
const renderAll = async (
  layouts: string[],
  data: object
): Promise<ReportShape[]> => {
  const shapes = await Promise.all(layouts.map(xml => render(xml, data)));
  const distinct = new Set(shapes.map(shape => JSON.stringify(shape)));
  return [...distinct].map(json => JSON.parse(json) as ReportShape);
};

// ==========================================
// Reading the XML of a report
// ==========================================

const tagOf = (node: Node) => (node._fTextNode ? null : node._tag);

/** Every node tagged `tag` below `node`, in document order. */
const allTagged = (node: Node, tag: string): Node[] =>
  node._children.flatMap(child => [
    ...(tagOf(child) === tag ? [child] : []),
    ...allTagged(child, tag),
  ]);

/** The paragraphs of the report, empty ones included. */
const paragraphs = (report: Node) => allTagged(report, 'w:p');

/** Of each paragraph: its text, `\t` for a tab, `\n` for a break, `#` for a drawing. */
const contents = (report: Node): string[] => {
  const of = (node: Node): string => {
    if (node._fTextNode) return nodeText(node);
    if (node._tag === 'w:tab') return '\t';
    if (node._tag === 'w:br') return '\n';
    if (node._tag === 'w:drawing') return '#';
    return node._children.map(of).join('');
  };
  return paragraphs(report).map(of);
};

/** The properties of each paragraph: the `w:jc` values of its `w:pPr`s. */
const alignments = (report: Node): string[][] =>
  paragraphs(report).map(para =>
    para._children
      .filter(child => tagOf(child) === 'w:pPr')
      .map(pPr => {
        const jc = pPr._children[0];
        return jc != null && !jc._fTextNode ? `${jc._attrs['w:val']}` : '';
      })
  );

/** The `w:rPr` of the run of each link of the report. */
const linkProps = (report: Node): Node[] =>
  allTagged(report, 'w:hyperlink').map(
    link => allTagged(link, 'w:rPr')[0] as Node
  );

/** What each link of the report is formatted with: the tags in its `w:rPr`. */
const linkFormats = (report: Node): (string | null)[][] =>
  linkProps(report).map(rPr => rPr._children.map(tagOf));

/**
 * The range markers of the report, in document order: `bookmarkStart#1` for
 * `<w:bookmarkStart w:id="1"/>`.
 */
const markers = (report: Node): string[] => {
  const found: string[] = [];
  const visit = (node: Node) => {
    if (node._fTextNode) return;
    if (/(Start|End)$/.test(node._tag) && node._attrs['w:id'] != null)
      found.push(`${node._tag.slice(2)}#${node._attrs['w:id']}`);
    node._children.forEach(visit);
  };
  visit(report);
  return found;
};

/** Whether every `w:pPr` and `w:rPr` is the first child of its parent. */
const propertiesComeFirst = (report: Node): boolean =>
  ['w:pPr', 'w:rPr'].every(tag =>
    [...allTagged(report, 'w:p'), ...allTagged(report, 'w:r')].every(node =>
      node._children.every((child, i) => tagOf(child) !== tag || i === 0)
    )
  );

// ==========================================
// Text ahead of a construct
// ==========================================

describe('text ahead of the opening command of a construct spanning paragraphs', () => {
  // It renders once, before the construct, which renders right after it:
  // into its paragraph first, as the rest of that paragraph is the beginning
  // of the construct.

  it('renders once with an IF, whether its branch renders or not', async () => {
    const xml =
      p('Note: ', '+++IF b+++', 'Yes') + p('more') + p('+++END-IF+++');
    expect(await render(xml, { b: true })).toEqual(['Note: Yes', 'more']);
    expect(await render(xml, { b: false })).toEqual(['Note: ']);
  });

  it('renders once with an IF that has other branches', async () => {
    const xml =
      p('Note: +++IF a+++', 'A') +
      p('+++ELSE-IF b+++B') +
      p('+++ELSE+++', 'C') +
      p('+++END-IF+++');
    expect(await render(xml, { a: true })).toEqual(['Note: A']);
    // The first pass through the IF starts out not rendering
    expect(await render(xml, { a: false, b: true })).toEqual(['Note: ', 'B']);
    expect(await render(xml, { a: false, b: false })).toEqual(['Note: ', 'C']);
  });

  it('renders once with a FOR, however many times it repeats', async () => {
    const xml =
      p('Items: +++FOR x IN xs+++', '(+++$x+++)') +
      p('-') +
      p('+++END-FOR x+++');
    expect(await render(xml, { xs: [1, 2, 3] })).toEqual([
      'Items: (1)',
      '-',
      '(2)',
      '-',
      '(3)',
      '-',
    ]);
    expect(await render(xml, { xs: [1] })).toEqual(['Items: (1)', '-']);
    expect(await render(xml, { xs: [] })).toEqual(['Items: ']);
  });

  it('renders as the README says', async () => {
    const xml =
      p('Items: +++FOR item IN items+++(+++$item+++)') +
      p('+++END-FOR item+++');
    expect(await render(xml, { items: ['a', 'b'] })).toEqual([
      'Items: (a)',
      '(b)',
    ]);
    expect(await render(xml, { items: [] })).toEqual(['Items: ']);
  });

  it('renders the same however the line is cut into runs', async () => {
    const lines = [
      p('Note: +++IF b+++Yes'),
      p('Note: ', '+++IF b+++', 'Yes'),
      p('No', 'te: +++I', 'F b++', '+Y', 'es'),
      p('Note: +++IF b+++', 'Yes'),
    ];
    for (const b of [true, false])
      expect(
        await renderAll(
          lines.map(line => line + p('more') + p('+++END-IF+++')),
          { b }
        )
      ).toEqual([b ? ['Note: Yes', 'more'] : ['Note: ']]);
  });

  it('does not run the commands ahead of the construct again', async () => {
    const xml =
      p('call #+++tick()+++; ', '+++FOR x IN xs+++') +
      p('+++$x+++') +
      p('+++END-FOR x+++');
    for (const [xs, shape] of [
      [
        [1, 2, 3],
        ['call #1; ', '1', '2', '3'],
      ],
      [[], ['call #1; ']],
    ] as const) {
      let calls = 0;
      const tick = () => ++calls;
      expect(await render(xml, { tick, xs })).toEqual(shape);
      expect(calls).toEqual(1);
    }
  });

  it('renders the tail of an IF closed ahead only if that IF renders it', async () => {
    // The shape of a paragraph Word may well have made of two
    const xml =
      p('+++IF c+++') +
      p('C+++END-IF+++ +++IF b+++') +
      p('B') +
      p('+++END-IF+++');
    expect(await render(xml, { c: true, b: true })).toEqual(['C ', 'B']);
    expect(await render(xml, { c: true, b: false })).toEqual(['C ']);
    expect(await render(xml, { c: false, b: true })).toEqual([' ', 'B']);
    expect(await render(xml, { c: false, b: false })).toEqual([' ']);
  });

  it('renders the tail of a FOR closed ahead once', async () => {
    const xml =
      p('+++FOR y IN ys+++') +
      p('Y+++$y++++++END-FOR y+++ +++IF b+++') +
      p('B') +
      p('+++END-IF+++');
    expect(await render(xml, { ys: [1, 2], b: true })).toEqual([
      'Y1',
      'Y2 ',
      'B',
    ]);
    expect(await render(xml, { ys: [1, 2], b: false })).toEqual(['Y1', 'Y2 ']);
  });

  it('renders the tail of an IF closed ahead of a FOR', async () => {
    const xml =
      p('+++IF c+++') +
      p('C+++END-IF+++ +++FOR x IN xs+++') +
      p('+++$x+++') +
      p('+++END-FOR x+++');
    expect(await render(xml, { c: false, xs: [1, 2] })).toEqual([
      ' ',
      '1',
      '2',
    ]);
    expect(await render(xml, { c: true, xs: [] })).toEqual(['C ']);
  });

  // The shape of a bank-guarantee template that broke after an unrelated edit
  it('renders one of several sequential IFs, on one line or spanning', async () => {
    const options = {
      cmdDelimiter: ['${', '}'] as [string, string],
      errorHandler: () => 'Значение не найдено',
    };
    const data = { start: '01.12', end: '31.12' };
    const onOneLine = p(
      "${IF t === 'date'}",
      'from ${',
      'start',
      '} to ${',
      'end',
      "} incl.${END-IF}  ${IF t === 'issue'}",
      'from issue to ${',
      'end',
      "} incl.${END-IF}  ${IF t === 'contract'}",
      'from contract to ${',
      'end',
      '} incl.${END-IF}'
    );
    expect(await render(onOneLine, { ...data, t: 'date' }, options)).toEqual([
      'from 01.12 to 31.12 incl.    ',
    ]);
    expect(await render(onOneLine, { ...data, t: 'issue' }, options)).toEqual([
      '  from issue to 31.12 incl.  ',
    ]);
    expect(
      await render(onOneLine, { ...data, t: 'contract' }, options)
    ).toEqual(['    from contract to 31.12 incl.']);

    const spanning =
      p("${IF t === 'date'}") +
      p('from ${start} incl.${END-IF}  ${', "IF t === 'issue'}") +
      p('from issue to ${end}') +
      p('${END-IF}');
    expect(await render(spanning, { ...data, t: 'date' }, options)).toEqual([
      'from 01.12 incl.  ',
    ]);
    expect(await render(spanning, { ...data, t: 'issue' }, options)).toEqual([
      '  ',
      'from issue to 31.12',
    ]);
    expect(await render(spanning, { ...data, t: 'none' }, options)).toEqual([
      '  ',
    ]);
  });

  it('drops the paragraph when what is ahead is only commands', async () => {
    const xml =
      p('+++EXEC n = 1+++', '+++IF b+++') + p('B') + p('+++END-IF+++');
    for (const b of [true, false]) {
      const report = await reportOf(xml, { b });
      expect(contents(report)).toEqual(b ? ['B'] : []);
    }
  });

  it('keeps the paragraph when what is ahead is a drawing', async () => {
    const xml =
      `<w:p>${DRAWING}${p('+++IF b+++').slice(5)}` + p('B') + p('+++END-IF+++');
    const report = await reportOf(xml, { b: false });
    expect(contents(report)).toEqual(['#']);
  });

  it('renders once with a FOR inside a FOR', async () => {
    const xml =
      p('+++FOR x IN xs+++') +
      p('x+++$x+++: +++FOR y IN ys+++', '+++$y+++') +
      p('+++END-FOR y+++') +
      p('+++END-FOR x+++');
    expect(await render(xml, { xs: [1, 2], ys: ['a', 'b'] })).toEqual([
      'x1: a',
      'b',
      'x2: a',
      'b',
    ]);
    expect(await render(xml, { xs: [1, 2], ys: [] })).toEqual(['x1: ', 'x2: ']);
  });

  it('renders once in a table cell, paragraphs ahead included', async () => {
    const cell = (b: boolean) =>
      render(
        table([p('Head') + p('pre+++IF b+++') + p('B') + p('+++END-IF+++')]),
        { b }
      );
    expect(await cell(true)).toEqual([{ rows: [['Head|pre|B']] }]);
    expect(await cell(false)).toEqual([{ rows: [['Head|pre']] }]);
  });

  it('renders once with a FOR from one cell to another', async () => {
    // What precedes the FOR in its cell, and the row, stay where they are
    const xml = table([
      p('Name'),
      p('Head') + p('+++FOR x IN xs+++v+++$x+++'),
      p('+++END-FOR x+++'),
    ]);
    expect(await render(xml, { xs: [1, 2] })).toEqual([
      { rows: [['Name', 'Head|v1', 'v2']] },
    ]);
    expect(await render(xml, { xs: [] })).toEqual([
      { rows: [['Name', 'Head']] },
    ]);
  });

  it('renders once with a FOR over rows', async () => {
    const xml = table(
      [p('Name'), p('+++FOR x IN xs+++')],
      [p('v+++$x+++'), p('')],
      [p('+++END-FOR x+++'), p('')]
    );
    expect(await render(xml, { xs: [1, 2] })).toEqual([
      {
        rows: [
          ['Name', ''],
          ['v1', ''],
          ['v2', ''],
        ],
      },
    ]);
    expect(await render(xml, { xs: [] })).toEqual([{ rows: [['Name', '']] }]);
  });

  it('renders once with an IF over rows', async () => {
    const xml = table(
      [p('Name'), p('+++IF c+++')],
      [p('v'), p('')],
      [p('+++END-IF+++'), p('')]
    );
    expect(await render(xml, { c: true })).toEqual([
      {
        rows: [
          ['Name', ''],
          ['v', ''],
        ],
      },
    ]);
    expect(await render(xml, { c: false })).toEqual([{ rows: [['Name', '']] }]);
  });

  it('keeps the rows of a table ahead of an IF that leaves it', async () => {
    const xml = table([p('A')], [p('+++IF b+++')]) + p('B') + p('+++END-IF+++');
    // The row of the IF holds nothing but the command
    expect(await render(xml, { b: true })).toEqual([{ rows: [['A']] }, 'B']);
    expect(await render(xml, { b: false })).toEqual([{ rows: [['A']] }]);
  });
});

// ==========================================
// Text after the commands
// ==========================================

describe('text after the commands of a construct spanning paragraphs', () => {
  it('renders after the opening command with the first branch', async () => {
    const xml = p('+++IF b+++', 'first') + p('B') + p('+++END-IF+++');
    expect(await render(xml, { b: true })).toEqual(['first', 'B']);
    expect(await render(xml, { b: false })).toEqual([]);
  });

  it('renders after the opening command of a FOR once per item', async () => {
    const xml = p('+++FOR x IN xs+++(+++$x+++)') + p('+++END-FOR x+++');
    expect(await render(xml, { xs: [1, 2] })).toEqual(['(1)', '(2)']);
  });

  it('renders around an ELSE with the branch it belongs to', async () => {
    const xml =
      p('+++IF b+++') +
      p('B') +
      p('last of IF', '+++ELSE+++', 'first of ELSE') +
      p('E') +
      p('+++END-IF+++');
    expect(await render(xml, { b: true })).toEqual(['B', 'last of IF']);
    expect(await render(xml, { b: false })).toEqual(['first of ELSE', 'E']);
  });

  it('renders around an ELSE-IF with the branch it belongs to', async () => {
    const xml =
      p('+++IF a+++') +
      p('A') +
      p('a.+++ELSE-IF b+++b.') +
      p('B') +
      p('+++ELSE+++c.') +
      p('C') +
      p('c!+++END-IF+++');
    expect(await render(xml, { a: true })).toEqual(['A', 'a.']);
    expect(await render(xml, { a: false, b: true })).toEqual(['b.', 'B']);
    expect(await render(xml, { a: false, b: false })).toEqual([
      'c.',
      'C',
      'c!',
    ]);
  });

  it('renders after the closing command once, whatever the construct renders', async () => {
    const xml = p('+++IF b+++') + p('B') + p('+++END-IF+++', ' after');
    expect(await render(xml, { b: true })).toEqual(['B', ' after']);
    expect(await render(xml, { b: false })).toEqual([' after']);
  });

  it('renders ahead of END-FOR once per item, after it once', async () => {
    const xml =
      p('+++FOR x IN xs+++') +
      p('+++$x+++') +
      p(';', '+++END-FOR x+++', ' end');
    expect(await render(xml, { xs: [1, 2] })).toEqual(['1', ';', '2', '; end']);
    expect(await render(xml, { xs: [] })).toEqual([' end']);
  });

  it('renders after END-FOR in its row once', async () => {
    const xml = table(
      [p('+++FOR x IN xs+++')],
      [p('v+++$x+++'), p('')],
      [p('+++END-FOR x+++'), p('note')]
    );
    expect(await render(xml, { xs: [1, 2] })).toEqual([
      {
        rows: [
          ['v1', ''],
          ['v2', ''],
          ['', 'note'],
        ],
      },
    ]);
    expect(await render(xml, { xs: [] })).toEqual([{ rows: [['', 'note']] }]);
  });

  it('renders around an ELSE in its row with the branch it belongs to', async () => {
    const xml = table(
      [p('+++IF c+++')],
      [p('A')],
      [p('a.'), p('+++ELSE+++'), p('b.')],
      [p('B')],
      [p('+++END-IF+++')]
    );
    expect(await render(xml, { c: true })).toEqual([
      { rows: [['A'], ['a.', '']] },
    ]);
    expect(await render(xml, { c: false })).toEqual([
      { rows: [['', 'b.'], ['B']] },
    ]);
  });

  it('repeats the paragraphs of a FOR as they are', async () => {
    const xml = p('+++FOR x IN xs+++A') + p('B+++END-FOR x+++');
    expect(await render(xml, { xs: [1, 2] })).toEqual(['A', 'B', 'A', 'B']);
  });
});

// ==========================================
// What is not text
// ==========================================

describe('what is not text, in what does not render', () => {
  // Tabs, breaks and drawings went into the report from where text did not:
  // the branches not selected, and the exploration of every construct.

  it('stays out of an inline IF that does not render', async () => {
    const xml = (mark: string) =>
      `<w:p>${p('+++IF b+++').slice(5, -6)}${mark}${p('X+++END-IF+++').slice(5)}`;
    for (const [mark, shown] of [
      [TAB, '\t'],
      [BREAK, '\n'],
      [DRAWING, '#'],
    ] as const) {
      const off = await reportOf(xml(mark), { b: false });
      expect(contents(off)).toEqual(['']);
      const on = await reportOf(xml(mark), { b: true });
      expect(contents(on)).toEqual([`${shown}X`]);
    }
  });

  it('stays out of an IF in a single run', async () => {
    const xml =
      '<w:p><w:r><w:t>+++IF b+++</w:t><w:tab/><w:t>X+++END-IF+++</w:t></w:r></w:p>';
    expect(contents(await reportOf(xml, { b: false }))).toEqual(['']);
    expect(contents(await reportOf(xml, { b: true }))).toEqual(['\tX']);
  });

  it('stays out of the branch not selected, and is not repeated', async () => {
    const xml =
      `<w:p>${p('+++IF b+++').slice(5, -6)}${TAB}` +
      `${p('X+++ELSE+++E+++END-IF+++').slice(5)}`;
    expect(contents(await reportOf(xml, { b: false }))).toEqual(['E']);
    expect(contents(await reportOf(xml, { b: true }))).toEqual(['\tX']);
  });

  it('stays out of the paragraph of a closing command', async () => {
    const xml =
      p('+++IF b+++') +
      p('B') +
      `<w:p>${DRAWING}${TAB}${p('+++END-IF+++Z').slice(5)}`;
    expect(contents(await reportOf(xml, { b: false }))).toEqual(['Z']);
    expect(contents(await reportOf(xml, { b: true }))).toEqual(['B', '#\tZ']);
  });

  it('stays out of a FOR over nothing, and is repeated with each item', async () => {
    const xml = `<w:p>${p('+++FOR x IN xs+++').slice(5, -6)}${TAB}${p('+++$x++++++END-FOR x+++').slice(5)}`;
    // A paragraph whose text is nothing but commands is dropped, tabs and all
    expect(contents(await reportOf(xml, { xs: [] }))).toEqual([]);
    expect(contents(await reportOf(xml, { xs: [1, 2] }))).toEqual(['\t1\t2']);
  });
});

// ==========================================
// The properties of what a FOR repeats
// ==========================================

describe('the paragraphs, runs, rows and cells a FOR repeats', () => {
  it('have the properties of those holding the FOR, once and first', async () => {
    const xml =
      aligned('center', '+++FOR x IN xs+++', '(+++$x+++)') +
      aligned('left', 'body') +
      aligned('right', 'tail+++END-FOR x+++');
    const report = await reportOf(xml, { xs: [1, 2] });
    expect(contents(report)).toEqual([
      '(1)',
      'body',
      'tail',
      '(2)',
      'body',
      'tail',
    ]);
    expect(alignments(report)).toEqual([
      ['center'],
      ['left'],
      ['right'],
      ['center'],
      ['left'],
      ['right'],
    ]);
    expect(propertiesComeFirst(report)).toBe(true);
  });

  it('keep the formatting of their runs', async () => {
    const run = (props: string, text: string) =>
      `<w:r><w:rPr>${props}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const xml =
      `<w:p>${run('<w:b/>', 'Hello +++FOR x IN xs+++')}${run('<w:i/>', '+++$x+++')}` +
      `${run('<w:u/>', '+++END-FOR x+++')}</w:p>`;
    const report = await reportOf(xml, { xs: [1, 2] });
    expect(contents(report)).toEqual(['Hello 12']);
    expect(propertiesComeFirst(report)).toBe(true);
    // Every run holding a value is in italics, as in the template
    const runs = allTagged(report, 'w:r').filter(r => /\d/.test(nodeText(r)));
    expect(runs.map(r => tagOf(r._children[0]!._children[0]!))).toEqual([
      'w:i',
      'w:i',
    ]);
  });

  it('come out the same for a FOR opening in the same run as one inside it', async () => {
    expect(
      await renderAll(
        [
          p('+++FOR r IN xs++++++FOR i IN xs+++a+++END-FOR i+++'),
          p('+++FOR r IN xs++++++FOR i IN xs+++a', '+++END-FOR i+++'),
          p('+++FOR r IN xs+++', '+++FOR i IN xs+++a', '+++END-FOR i+++'),
        ].map(line => line + p('b+++$r+++') + p('+++END-FOR r+++')),
        { xs: [1, 2] }
      )
    ).toEqual([['aa', 'b1', 'aa', 'b2']]);
  });

  it('come out the same with an IF inside', async () => {
    expect(
      await renderAll(
        [
          p('+++FOR r IN xs++++++IF $r > 1+++big+++END-IF+++'),
          p('+++FOR r IN xs++++++IF $r > 1+++big', '+++END-IF+++'),
        ].map(line => line + p('b+++$r+++') + p('+++END-FOR r+++')),
        { xs: [1, 2] }
      )
    ).toEqual([['b1', 'big', 'b2']]);
  });

  it('are rows, each with the properties of the row of the FOR', async () => {
    const row = (props: string, cell: string) =>
      `<w:tr>${props}<w:tc>${cell}</w:tc></w:tr>`;
    const xml =
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid>' +
      row(
        '<w:tblPrEx><w:tblW w:w="5"/></w:tblPrEx><w:trPr><w:cantSplit/></w:trPr>',
        p('+++FOR x IN xs+++v+++$x+++')
      ) +
      row('', p('+++END-FOR x+++')) +
      '</w:tbl>';
    const report = await reportOf(xml, { xs: [1, 2, 3] });
    expect(reportShape(report)).toEqual([{ rows: [['v1'], ['v2'], ['v3']] }]);
    for (const tr of allTagged(report, 'w:tr'))
      expect(tr._children.slice(0, 2).map(tagOf)).toEqual([
        'w:tblPrEx',
        'w:trPr',
      ]);
  });

  it('are rows, however the FOR shares its run', async () => {
    const rows = (line: string) =>
      table([line], [p('b+++$r+++')], [p('+++END-FOR r+++')]);
    expect(
      await renderAll(
        [
          rows(p('+++FOR r IN xs++++++FOR i IN xs+++a+++END-FOR i+++')),
          rows(p('+++FOR r IN xs++++++FOR i IN xs+++a', '+++END-FOR i+++')),
        ],
        { xs: [1, 2] }
      )
    ).toEqual([[{ rows: [['aa'], ['b1'], ['aa'], ['b2']] }]]);
  });

  it('are the cells of a row, however the FOR shares its run', async () => {
    const cells = (line: string) => table([line, p('Ж+++END-FOR r+++')]);
    expect(
      await renderAll(
        [
          cells(p('+++FOR r IN xs++++++FOR i IN xs+++a+++END-FOR i+++')),
          cells(p('+++FOR r IN xs++++++FOR i IN xs+++a', '+++END-FOR i+++')),
          cells(
            p('+++FOR r IN xs+++', '+++FOR i IN xs+++a', '+++END-FOR i+++')
          ),
        ],
        { xs: [1, 2] }
      )
    ).toEqual([[{ rows: [['aa', 'Ж', 'aa', 'Ж']] }]]);
  });

  it('are the dynamic columns of the README', async () => {
    const xml = table([
      p('+++FOR c IN cols+++'),
      p('+++INS $c+++'),
      p('+++END-FOR c+++'),
    ]);
    expect(await render(xml, { cols: ['a', 'b', 'c'] })).toEqual([
      { rows: [['a', 'b', 'c']] },
    ]);
  });
});

// ==========================================
// IMAGE, LINK and HTML ahead of a construct
// ==========================================

describe('what an IMAGE, LINK or HTML ahead of a construct produced', () => {
  it('keeps the link ahead of an IF in its run, once', async () => {
    const xml =
      p("+++LINK ({ url: 'https://a.b', label: 'here' })++++++IF b+++") +
      p('B') +
      p('+++END-IF+++');
    for (const b of [true, false]) {
      const report = await reportOf(xml, { b });
      const links = allTagged(report, 'w:hyperlink');
      expect(links.map(nodeText)).toEqual(['here']);
      expect(reportShape(report)).toEqual(b ? ['here', 'B'] : ['here']);
    }
  });

  it('keeps the image ahead of a FOR, once', async () => {
    const image = await readFixture('sample.png');
    const xml =
      p(
        "+++IMAGE ({ width: 1, height: 1, data: img, extension: '.png' })+++",
        '+++FOR x IN xs+++'
      ) +
      p('+++$x+++') +
      p('+++END-FOR x+++');
    for (const xs of [[1, 2], []]) {
      const report = await reportOf(xml, { img: image, xs });
      expect(allTagged(report, 'w:drawing')).toHaveLength(1);
      expect(reportShape(report)).toEqual(xs.map(String));
    }
  });

  it('keeps the HTML ahead of an IF, once', async () => {
    const xml =
      p("+++HTML '<b>hi</b>'+++", '+++IF b+++') + p('B') + p('+++END-IF+++');
    for (const b of [true, false]) {
      const report = await reportOf(xml, { b });
      expect(allTagged(report, 'w:altChunk')).toHaveLength(1);
      expect(reportShape(report)).toEqual(b ? ['B'] : []);
    }
  });
});

// ==========================================
// Constructs inside constructs
// ==========================================

describe('a construct inside a construct still open', () => {
  // Going back for the inner one used to open the outer one a second time,
  // which looped forever (upstream issue #340), or apply its ELSE to the
  // inner one.

  it('leaves an enclosing FOR alone', async () => {
    const xml =
      p('+++FOR x IN xs+++ +++IF b+++') +
      p('B+++$x+++') +
      p('+++END-IF+++') +
      p('+++END-FOR x+++');
    expect(await render(xml, { xs: [1, 2], b: true })).toEqual([
      ' ',
      'B1',
      ' ',
      'B2',
    ]);
    // The space is in the FOR, ahead of the IF
    expect(await render(xml, { xs: [1, 2], b: false })).toEqual([' ', ' ']);
  });

  it('leaves an enclosing IF alone, around a FOR over rows', async () => {
    const xml = table(
      [p('+++IF a+++') + p('+++FOR x IN xs+++')],
      [p('v+++$x+++')],
      [p('+++END-FOR x+++') + p('+++END-IF+++')]
    );
    expect(await render(xml, { a: true, xs: [1, 2] })).toEqual([
      { rows: [['v1'], ['v2']] },
    ]);
    // No row is left, and so no table either
    expect(await render(xml, { a: false, xs: [1, 2] })).toEqual([]);
  });

  it('leaves an enclosing FOR alone, around an IF over rows', async () => {
    const xml = table(
      [p('+++FOR y IN ys+++') + p('+++IF c+++')],
      [p('y+++$y+++')],
      [p('+++END-IF+++') + p('+++END-FOR y+++')]
    );
    expect(await render(xml, { ys: [1, 2], c: true })).toEqual([
      { rows: [['y1'], ['y2']] },
    ]);
    expect(await render(xml, { ys: [1, 2], c: false })).toEqual([]);
  });

  it('does not take an ELSE ahead of it for its own', async () => {
    const xml = (branch: string) =>
      p('+++IF a+++A') +
      p(`${branch}X+++IF b+++`) +
      p('B') +
      p('+++END-IF+++') +
      p('+++END-IF+++');
    expect(await render(xml('+++ELSE+++'), { a: false, b: true })).toEqual([
      'X',
      'B',
    ]);
    expect(
      await render(xml('+++ELSE-IF c+++'), { a: false, c: true, b: true })
    ).toEqual(['X', 'B']);
    expect(await render(xml('+++ELSE+++'), { a: true, b: true })).toEqual([
      'A',
    ]);
  });

  it('does not take an ELSE ahead of a FOR for one outside of any IF', async () => {
    const xml =
      p('+++IF a+++A') +
      p('+++ELSE+++X+++FOR x IN xs+++') +
      p('+++$x+++') +
      p('+++END-FOR x+++') +
      p('+++END-IF+++');
    expect(await render(xml, { a: false, xs: [1, 2] })).toEqual([
      'X',
      '1',
      '2',
    ]);
  });

  it('does not take an ELSE ahead of it for its own in a table cell', async () => {
    const xml = table([
      p('+++IF a+++A') +
        p('+++ELSE+++X+++IF b+++') +
        p('B') +
        p('+++END-IF+++') +
        p('+++END-IF+++'),
    ]);
    expect(await render(xml, { a: false, b: true })).toEqual([
      { rows: [['X|B']] },
    ]);
  });

  it('ignores a FOR over the variable of the FOR it is in', async () => {
    // As it always has: its END-FOR closes the outer FOR
    const xml =
      p('+++FOR x IN xs+++') +
      p('+++FOR x IN ys+++') +
      p('+++$x+++') +
      p('+++END-FOR x+++');
    expect(await render(xml, { xs: [1, 2], ys: [3] })).toEqual(['1', '2']);
  });
});

// ==========================================
// A table inside a construct
// ==========================================

describe('a table between the commands of a construct', () => {
  it('renders with the IF around it', async () => {
    const xml = p('pre+++IF b+++') + table([p('cell')]) + p('+++END-IF+++post');
    expect(await render(xml, { b: true })).toEqual([
      'pre',
      { rows: [['cell']] },
      'post',
    ]);
    expect(await render(xml, { b: false })).toEqual(['pre', 'post']);
  });

  it('renders the rows after an END-IF inside it', async () => {
    // The IF opens before the table and closes in it
    const xml =
      p('+++IF b+++') +
      table([p('x')], [p('+++END-IF+++y')]).replace(
        '<w:tbl>',
        '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid>'
      );
    expect(await render(xml, { b: true })).toEqual([{ rows: [['x'], ['y']] }]);
    const report = await reportOf(xml, { b: false });
    expect(reportShape(report)).toEqual([{ rows: [['y']] }]);
    // The table comes with its properties
    const tbl = allTagged(report, 'w:tbl')[0] as Node;
    expect(tbl._children.slice(0, 2).map(tagOf)).toEqual([
      'w:tblPr',
      'w:tblGrid',
    ]);
  });
});

// ==========================================
// The formatting of a LINK
// ==========================================

describe('a LINK after the opening command of a construct', () => {
  // A link takes the formatting of the run it stands in for: the last `w:rPr`
  // the walk went through. Going back to the opening command has to go back
  // to that as well, or the link takes whatever the walk met last, on its way
  // to the closing command.

  const LINK = "+++LINK ({ url: 'https://a.b', label: 'here' })+++";

  it('has the formatting of its run on every pass through a FOR', async () => {
    const xml =
      `<w:p>${styled('<w:b/>', '+++FOR x IN xs+++', LINK)}</w:p>` +
      p('+++END-FOR x+++');
    const report = await reportOf(xml, { xs: [1, 2, 3] });
    expect(reportShape(report)).toEqual(['here', 'here', 'here']);
    expect(linkFormats(report)).toEqual([['w:b'], ['w:b'], ['w:b']]);
  });

  it('has the formatting of its run, not that of the run of END-IF', async () => {
    const xml =
      `<w:p>${styled('<w:b/>', '+++IF b+++', LINK)}` +
      `${styled('<w:i/>', '+++END-IF+++')}</w:p>`;
    expect(linkFormats(await reportOf(xml, { b: true }))).toEqual([['w:b']]);
  });

  it('gets the underline of a link in a run with no formatting, whatever the closing command is formatted with', async () => {
    const closedBy = (command: string) =>
      `<w:p>${styled('<w:i/><w:b/>', command)}</w:p>`;
    const withIf =
      `<w:p>${styled('', '+++IF b+++', LINK)}</w:p>` + closedBy('+++END-IF+++');
    expect(linkFormats(await reportOf(withIf, { b: true }))).toEqual([['w:u']]);
    const withFor =
      `<w:p>${styled('', '+++FOR x IN xs+++', LINK)}</w:p>` +
      closedBy('+++END-FOR x+++');
    expect(linkFormats(await reportOf(withFor, { xs: [1, 2] }))).toEqual([
      ['w:u'],
      ['w:u'],
    ]);
  });

  it('has the formatting of its own run when the FOR is in another one', async () => {
    const xml =
      `<w:p>${styled('<w:b/>', '+++FOR x IN xs+++')}${styled('<w:i/>', LINK)}</w:p>` +
      p('+++END-FOR x+++');
    expect(linkFormats(await reportOf(xml, { xs: [1, 2] }))).toEqual([
      ['w:i'],
      ['w:i'],
    ]);
  });

  it('is formatted on every pass as it is outside of a construct', async () => {
    // Whatever that is: here, what the paragraph mark is formatted with
    const marked = (...runs: string[]) =>
      `<w:p><w:pPr><w:rPr><w:strike/></w:rPr></w:pPr>${runs.join('')}</w:p>`;
    const [alone] = linkFormats(await reportOf(marked(styled('', LINK)), {}));
    const xml =
      marked(styled('', '+++FOR x IN xs+++', LINK)) + p('+++END-FOR x+++');
    expect(linkFormats(await reportOf(xml, { xs: [1, 2, 3] }))).toEqual([
      alone,
      alone,
      alone,
    ]);
  });

  it('has properties of its own, which leaves those of the template alone', async () => {
    const xml =
      `<w:p>${styled('<w:b/>', '+++FOR x IN xs+++', LINK)}</w:p>` +
      p('+++END-FOR x+++');
    const report = await reportOf(xml, { xs: [1, 2, 3] });
    const props = linkProps(report);
    expect(new Set(props).size).toEqual(3);
    // Each in the run of its link
    for (const rPr of props) expect(tagOf(rPr._parent as Node)).toEqual('w:r');
    expect(new Set(props.map(rPr => rPr._parent)).size).toEqual(3);
  });
});

// ==========================================
// Tables and rows left with nothing in them
// ==========================================

describe('a table or a row that commands leave nothing of', () => {
  // Word reports a document holding a row with no cells as damaged, and a
  // table with no rows has nothing to show: neither stays in the report.

  const tables = (report: Node) => allTagged(report, 'w:tbl');

  it('goes with an IF from its first row to after it that does not render', async () => {
    const xml =
      gridTable([p('+++IF b+++')], [p('data')]) + p('after+++END-IF+++');
    const off = await reportOf(xml, { b: false });
    expect(tables(off)).toEqual([]);
    expect(contents(off)).toEqual([]);
    const on = await reportOf(xml, { b: true });
    expect(reportShape(on)).toEqual([{ rows: [['data']] }, 'after']);
    expect(structureProblems(on)).toEqual([]);
  });

  it('goes with a FOR over nothing from its first row to after it', async () => {
    const xml =
      gridTable([p('+++FOR x IN xs+++')], [p('data+++$x+++')]) +
      p('+++END-FOR x+++');
    const off = await reportOf(xml, { xs: [] });
    expect(tables(off)).toEqual([]);
    const on = await reportOf(xml, { xs: [1, 2] });
    expect(reportShape(on)).toEqual([
      { rows: [['data1']] },
      { rows: [['data2']] },
    ]);
    expect(structureProblems(on)).toEqual([]);
  });

  it('goes when the constructs in it render none of its rows', async () => {
    const xml =
      p('before') +
      gridTable([p('+++IF b+++')], [p('data')], [p('+++END-IF+++')]) +
      p('after');
    const off = await reportOf(xml, { b: false });
    expect(tables(off)).toEqual([]);
    expect(contents(off)).toEqual(['before', 'after']);
    expect(await render(xml, { b: true })).toEqual([
      'before',
      { rows: [['data']] },
      'after',
    ]);
  });

  it('goes from the cell of another table, which stays as it was', async () => {
    const inner = gridTable(
      [p('+++IF b+++')],
      [p('data')],
      [p('+++END-IF+++')]
    );
    const between = gridTable([p('before') + inner + p('after')]);
    const off = await reportOf(between, { b: false });
    expect(tables(off)).toHaveLength(1);
    expect(reportShape(off)).toEqual([{ rows: [['before|after']] }]);
    expect(await render(between, { b: true })).toEqual([
      { rows: [['before|data|after']] },
    ]);

    // A cell holding nothing else keeps a paragraph, as a cell must
    const alone = await reportOf(gridTable([inner]), { b: false });
    expect(tables(alone)).toHaveLength(1);
    expect(reportShape(alone)).toEqual([{ rows: [['']] }]);
    expect(structureProblems(alone)).toEqual([]);
  });

  it('goes for a row whose cells were all the scaffolding of a FOR', async () => {
    const row = [p('+++FOR x IN xs+++'), p('+++END-FOR x+++')];
    for (const xs of [[1, 2], []]) {
      // The only row of its table, which goes too
      const alone = await reportOf(gridTable(row), { xs });
      expect(tables(alone)).toEqual([]);
      expect(allTagged(alone, 'w:tr')).toEqual([]);
      const below = await reportOf(gridTable([p('Head')], row), { xs });
      expect(reportShape(below)).toEqual([{ rows: [['Head']] }]);
      expect(structureProblems(below)).toEqual([]);
    }
  });

  it('goes for the row of dynamic columns over nothing', async () => {
    const xml = gridTable(
      [p('Head')],
      [p('+++FOR c IN cols+++'), p('+++INS $c+++'), p('+++END-FOR c+++')]
    );
    expect(await render(xml, { cols: [] })).toEqual([{ rows: [['Head']] }]);
    expect(await render(xml, { cols: ['a', 'b'] })).toEqual([
      { rows: [['Head'], ['a', 'b']] },
    ]);
  });

  it('goes for the row of an IF over its cells that does not render', async () => {
    const xml = gridTable([p('other')], [p('+++IF b+++'), p('x+++END-IF+++')]);
    const off = await reportOf(xml, { b: false });
    expect(reportShape(off)).toEqual([{ rows: [['other']] }]);
    expect(structureProblems(off)).toEqual([]);
  });

  it('leaves a document that is sound when a FOR closes in the only row of a table', async () => {
    const xml =
      p('+++FOR x IN xs+++') +
      p('x+++$x+++') +
      gridTable([p('+++END-FOR x+++')]);
    for (const xs of [[1, 2, 3], [1], []]) {
      const report = await reportOf(xml, { xs });
      expect(structureProblems(report)).toEqual([]);
      expect(contents(report).filter(text => text !== '')).toEqual(
        xs.map(x => `x${x}`)
      );
    }
  });
});

// ==========================================
// The row a FOR repeats
// ==========================================

describe('the cells ahead of a FOR in the row it repeats', () => {
  // They render once, like everything ahead of a construct. The rows of the
  // further items hold an empty cell in the place of each, so that what
  // follows the FOR stays in its column.

  it('are empty in the rows of the further items', async () => {
    const xml = table(
      [p('Label'), p('+++FOR r IN xs+++'), p('tail +++$r+++')],
      [p('+++END-FOR r+++'), p(''), p('')]
    );
    const report = await reportOf(xml, { xs: [1, 2, 3] });
    expect(reportShape(report)).toEqual([
      {
        rows: [
          ['Label', '', 'tail 1'],
          ['', '', 'tail 2'],
          ['', '', 'tail 3'],
        ],
      },
    ]);
    expect(structureProblems(report)).toEqual([]);
  });

  it('are empty next to what follows the FOR in its own cell', async () => {
    const xml = table(
      [p('Group:'), p('+++FOR g IN gs+++', '+++$g+++')],
      [p('+++END-FOR g+++'), p('')]
    );
    expect(await render(xml, { gs: ['a', 'b'] })).toEqual([
      {
        rows: [
          ['Group:', 'a'],
          ['', 'b'],
        ],
      },
    ]);
  });

  it('keep their properties, and a paragraph', async () => {
    const cell = (width: number, body: string) =>
      `<w:tc><w:tcPr><w:tcW w:w="${width}"/><w:shd w:fill="EEEEEE"/></w:tcPr>${body}</w:tc>`;
    const xml =
      '<w:tbl>' +
      `<w:tr>${cell(11, p('Label'))}${cell(22, p('+++FOR r IN xs+++'))}` +
      `${cell(33, p('tail +++$r+++'))}</w:tr>` +
      `<w:tr>${cell(11, p('+++END-FOR r+++'))}${cell(22, p(''))}${cell(33, p(''))}</w:tr>` +
      '</w:tbl>';
    const report = await reportOf(xml, { xs: [1, 2] });
    const rows = allTagged(report, 'w:tr').map(row =>
      allTagged(row, 'w:tc').map(tc => {
        const [tcPr, ...content] = tc._children as [Node, ...Node[]];
        return [tcPr._children.map(tagOf), content.map(tagOf)];
      })
    );
    const props = ['w:tcW', 'w:shd'];
    expect(rows).toEqual([
      [
        [props, ['w:p']],
        [props, ['w:p']],
        [props, ['w:p']],
      ],
      [
        [props, ['w:p']],
        [props, ['w:p']],
        [props, ['w:p']],
      ],
    ]);
    const widths = allTagged(report, 'w:tcW').map(w =>
      w._fTextNode ? '' : w._attrs['w:w']
    );
    expect(widths).toEqual(['11', '22', '33', '11', '22', '33']);
  });

  it('are empty in the tables of the further items of a FOR that leaves the table', async () => {
    const xml =
      table([p('Label'), p('+++FOR r IN xs+++v+++$r+++')]) +
      p('+++END-FOR r+++');
    expect(await render(xml, { xs: [1, 2] })).toEqual([
      { rows: [['Label', 'v1']] },
      { rows: [['', 'v2']] },
    ]);
  });

  it('are not added to a row holding nothing but the FOR', async () => {
    // The copy of the row goes, as the row itself does
    const xml = table(
      [p('Name'), p('+++FOR x IN xs+++')],
      [p('v+++$x+++'), p('')],
      [p('+++END-FOR x+++'), p('')]
    );
    const report = await reportOf(xml, { xs: [1, 2, 3] });
    expect(allTagged(report, 'w:tr')).toHaveLength(4);
  });

  it('are not added for a FOR over the cells of the row', async () => {
    // Its further items go into the row it is in
    const xml = table([
      p('Name'),
      p('+++FOR x IN xs+++v+++$x+++'),
      p('+++END-FOR x+++'),
    ]);
    expect(await render(xml, { xs: [1, 2, 3] })).toEqual([
      { rows: [['Name', 'v1', 'v2', 'v3']] },
    ]);
  });
});

// ==========================================
// Paragraphs that start in what does not render
// ==========================================

describe('a paragraph, row or cell that starts in what does not render', () => {
  // Output can resume in the middle of it, at an ELSE or at the closing
  // command. What it holds ahead of that is not in the report: it stays for
  // what follows, and goes if that is nothing, like one holding only commands.

  it('goes when nothing follows the ELSE it ends a branch with', async () => {
    const xml =
      p('+++IF b+++') + p('no ', '+++ELSE+++') + p('yes') + p('+++END-IF+++');
    expect(contents(await reportOf(xml, { b: false }))).toEqual(['yes']);
    expect(contents(await reportOf(xml, { b: true }))).toEqual(['no ']);
  });

  it('goes when nothing follows the END-IF it closes an IF with', async () => {
    const xml = p('+++IF b+++') + p('hidden +++END-IF+++');
    expect(contents(await reportOf(xml, { b: false }))).toEqual([]);
    expect(contents(await reportOf(xml, { b: true }))).toEqual(['hidden ']);
  });

  it('stays for the text that follows the command', async () => {
    const xml = p('+++IF b+++') + p('hidden +++END-IF+++', ' after');
    expect(contents(await reportOf(xml, { b: false }))).toEqual([' after']);
    expect(contents(await reportOf(xml, { b: true }))).toEqual([
      'hidden  after',
    ]);
  });

  it('stays for what a command that follows inserts, even nothing', async () => {
    const xml = p('+++IF b+++') + p('hidden +++END-IF+++', '+++INS v+++');
    expect(contents(await reportOf(xml, { b: false, v: '' }))).toEqual(['']);
  });

  it('goes at each command of an IF with several branches', async () => {
    const xml =
      p('+++IF a+++') +
      p('a.+++ELSE-IF b+++') +
      p('B') +
      p('b.+++ELSE+++') +
      p('C') +
      p('c.+++END-IF+++');
    const of = async (a: boolean, b: boolean) =>
      contents(await reportOf(xml, { a, b }));
    expect(await of(true, false)).toEqual(['a.']);
    expect(await of(false, true)).toEqual(['B', 'b.']);
    expect(await of(false, false)).toEqual(['C', 'c.']);
  });

  it('goes when nothing follows the END-FOR of a FOR over nothing', async () => {
    const xml = p('+++FOR x IN xs+++') + p('hidden +++END-FOR x+++');
    expect(contents(await reportOf(xml, { xs: [] }))).toEqual([]);
    expect(contents(await reportOf(xml, { xs: [1, 2] }))).toEqual([
      'hidden ',
      'hidden ',
    ]);
  });

  it('goes for a row, when nothing follows the ELSE in it', async () => {
    const xml = table(
      [p('+++IF c+++')],
      [p('a.'), p('+++ELSE+++')],
      [p('B')],
      [p('+++END-IF+++')]
    );
    expect(await render(xml, { c: false })).toEqual([{ rows: [['B']] }]);
    expect(await render(xml, { c: true })).toEqual([{ rows: [['a.', '']] }]);
  });

  it('stays, as it always has, when it starts in what renders', async () => {
    // An IF closed on the line it opens: the paragraph is not part of it
    const xml = p('+++IF b+++hidden+++END-IF+++');
    expect(contents(await reportOf(xml, { b: false }))).toEqual(['']);
  });
});

// ==========================================
// Range markers
// ==========================================

describe('the markers of a range around the commands of a construct', () => {
  // A bookmark, or the text a comment is about, starts at one element and
  // ends at another. The end is in the report if the start is, and only then:
  // a range that starts in what renders ends where the output stops, and one
  // that starts in what does not render is not in the report.

  const START = '<w:bookmarkStart w:id="1" w:name="mark"/>';
  const END = '<w:bookmarkEnd w:id="1"/>';
  const BOTH = ['bookmarkStart#1', 'bookmarkEnd#1'];
  const run = (...texts: string[]) => styled('', ...texts);

  it('are both there for a range that starts ahead of an IF and ends in it', async () => {
    const xml =
      `<w:p>${run('a')}${START}${run('+++IF c+++')}${run('x')}${END}` +
      `${run('+++END-IF+++')}${run('b')}</w:p>`;
    const off = await reportOf(xml, { c: false });
    expect(markers(off)).toEqual(BOTH);
    expect(contents(off)).toEqual(['ab']);
    // Once, though the IF is walked twice
    const on = await reportOf(xml, { c: true });
    expect(markers(on)).toEqual(BOTH);
    expect(contents(on)).toEqual(['axb']);
  });

  it('are both gone for a range that starts in an IF that does not render', async () => {
    const xml =
      `<w:p>${run('a+++IF c+++')}${START}${run('x+++END-IF+++')}${END}` +
      `${run('b')}</w:p>`;
    expect(markers(await reportOf(xml, { c: false }))).toEqual([]);
    expect(markers(await reportOf(xml, { c: true }))).toEqual(BOTH);
  });

  it('are both gone for a range inside an IF that does not render', async () => {
    const xml =
      `<w:p>${run('a+++IF c+++')}${START}${run('x')}${END}` +
      `${run('+++END-IF+++b')}</w:p>`;
    expect(markers(await reportOf(xml, { c: false }))).toEqual([]);
    expect(markers(await reportOf(xml, { c: true }))).toEqual(BOTH);
  });

  it('are both there when the range ends in a paragraph that does not render', async () => {
    const xml =
      `<w:p>${START}${run('a+++IF c+++')}</w:p>` +
      `<w:p>${run('x')}${END}</w:p>` +
      p('+++END-IF+++');
    const off = await reportOf(xml, { c: false });
    expect(markers(off)).toEqual(BOTH);
    expect(contents(off)).toEqual(['a']);
    const on = await reportOf(xml, { c: true });
    expect(markers(on)).toEqual(BOTH);
    expect(contents(on)).toEqual(['a', 'x']);
  });

  it('are both there for a range that ends in a FOR over nothing', async () => {
    const xml =
      `<w:p>${START}${run('+++FOR x IN xs+++')}${run('x')}${END}` +
      `${run('+++END-FOR x+++')}${run('b')}</w:p>`;
    expect(markers(await reportOf(xml, { xs: [] }))).toEqual(BOTH);
  });

  it('are both there once, however many times a FOR the range ends in repeats', async () => {
    const inline =
      `<w:p>${START}${run('+++FOR x IN xs+++')}${run('x')}${END}` +
      `${run('+++END-FOR x+++')}${run('b')}</w:p>`;
    const report = await reportOf(inline, { xs: [1, 2, 3] });
    expect(markers(report)).toEqual(BOTH);
    expect(contents(report)).toEqual(['xxxb']);

    const spanning =
      `<w:p>${START}${run('a+++FOR x IN xs+++')}</w:p>` +
      `<w:p>${run('x')}${END}</w:p>` +
      p('+++END-FOR x+++');
    expect(markers(await reportOf(spanning, { xs: [1, 2, 3] }))).toEqual(BOTH);
  });

  it('are both there for every item of a FOR the range is in', async () => {
    const xml =
      p('+++FOR x IN xs+++') +
      `<w:p>${START}${run('x')}${END}</w:p>` +
      p('+++END-FOR x+++');
    expect(markers(await reportOf(xml, { xs: [1, 2] }))).toEqual([
      ...BOTH,
      ...BOTH,
    ]);
  });

  it('are both gone when the range starts in a paragraph output resumes in', async () => {
    const xml =
      p('+++IF c+++') +
      `<w:p>${START}${run('hidden +++END-IF+++')}${run(' tail')}${END}</w:p>`;
    const off = await reportOf(xml, { c: false });
    expect(markers(off)).toEqual([]);
    expect(contents(off)).toEqual([' tail']);
    expect(markers(await reportOf(xml, { c: true }))).toEqual(BOTH);
  });

  // The shape of the consent forms: Word's own bookmark around the signature
  // block, whose last paragraph closes an IF
  it('are both there when the range ends in a paragraph that is dropped', async () => {
    const start = `<w:p>${START}${run('a')}</w:p>`;
    const tails: [string, string[]][] = [
      // A paragraph holding only commands
      [`<w:p>${run('+++EXEC n = 1+++')}${END}</w:p>`, []],
      // One that output resumes in, with nothing after the command
      [
        p('+++IF c+++') + `<w:p>${run('hidden +++END-IF+++')}${END}</w:p>`,
        ['hidden '],
      ],
      [
        p('+++IF c+++') +
          p('hidden') +
          `<w:p>${run('+++END-IF+++')}${END}</w:p>`,
        ['hidden'],
      ],
      // The paragraph of an opening command, dropped once while the IF is
      // explored and once more after it has rendered
      [
        `<w:p>${END}${run('+++IF c+++')}</w:p>` +
          p('hidden') +
          p('+++END-IF+++'),
        ['hidden'],
      ],
    ];
    for (const [tail, shown] of tails) {
      const off = await reportOf(start + tail, { c: false });
      expect(markers(off)).toEqual(BOTH);
      expect(contents(off)).toEqual(['a']);
      const on = await reportOf(start + tail, { c: true });
      expect(markers(on)).toEqual(BOTH);
      expect(contents(on)).toEqual(['a', ...shown]);
    }
  });

  it('are both there once when the range ends in the row of an END-FOR', async () => {
    // The row is dropped on every pass, and the table with it when no row is
    // left
    const xml =
      `<w:p>${START}${run('a')}</w:p>` +
      table(
        [p('+++FOR x IN xs+++')],
        [p('v+++$x+++')],
        [`<w:p>${run('+++END-FOR x+++')}${END}</w:p>`]
      );
    const on = await reportOf(xml, { xs: [1, 2] });
    expect(markers(on)).toEqual(BOTH);
    expect(reportShape(on)).toEqual(['a', { rows: [['v1'], ['v2']] }]);
    const off = await reportOf(xml, { xs: [] });
    expect(markers(off)).toEqual(BOTH);
    expect(reportShape(off)).toEqual(['a']);
    expect(structureProblems(off)).toEqual([]);
  });

  it('are both gone for a range inside a paragraph that is dropped', async () => {
    const xml = `<w:p>${START}${run('+++EXEC n = 1+++')}${END}</w:p>` + p('a');
    const report = await reportOf(xml, {});
    expect(markers(report)).toEqual([]);
    expect(contents(report)).toEqual(['a']);
  });

  it('are both gone when the start went with a paragraph of commands', async () => {
    const xml =
      `<w:p>${START}${run('+++EXEC n = 1+++')}</w:p>` +
      `<w:p>${run('text')}${END}</w:p>`;
    const report = await reportOf(xml, {});
    expect(markers(report)).toEqual([]);
    expect(contents(report)).toEqual(['text']);
  });

  it('go by what they mark: a comment is not a bookmark', async () => {
    const xml =
      `<w:p>${START}${run('a+++IF c+++')}` +
      `<w:commentRangeStart w:id="1"/>${run('x')}<w:commentRangeEnd w:id="1"/>` +
      `${END}${run('+++END-IF+++b')}</w:p>`;
    expect(markers(await reportOf(xml, { c: false }))).toEqual(BOTH);
    expect(markers(await reportOf(xml, { c: true }))).toEqual([
      'bookmarkStart#1',
      'commentRangeStart#1',
      'commentRangeEnd#1',
      'bookmarkEnd#1',
    ]);
  });

  it('are both there for the text of a comment', async () => {
    const xml =
      `<w:p><w:commentRangeStart w:id="3"/>${run('a+++IF c+++')}${run('x')}` +
      `<w:commentRangeEnd w:id="3"/>${run('+++END-IF+++')}</w:p>`;
    expect(markers(await reportOf(xml, { c: false }))).toEqual([
      'commentRangeStart#3',
      'commentRangeEnd#3',
    ]);
  });

  it('are left alone where no construct is involved', async () => {
    const xml =
      `<w:p>${START}${run('a')}</w:p>` +
      p('b') +
      `<w:p>${run('c')}${END}</w:p>`;
    const report = await reportOf(xml, {});
    expect(markers(report)).toEqual(BOTH);
    // Where the template has them
    const [first, , last] = paragraphs(report) as [Node, Node, Node];
    expect(tagOf(first._children[0] as Node)).toEqual('w:bookmarkStart');
    expect(tagOf(last._children[1] as Node)).toEqual('w:bookmarkEnd');
  });
});

// ==========================================
// Nested IFs on a line
// ==========================================

describe('an IF nested into another on the same line or table row', () => {
  const nestedError = async (bodyXml: string, data: object) =>
    getError<InvalidCommandError>(() => reportOf(bodyXml, data));

  it('renders when it opens and closes on the line, however it is cut', async () => {
    expect(
      await renderAll(
        [
          p('+++IF a+++A+++IF b+++B+++END-IF++++++END-IF+++'),
          p('+++IF a+++A+++IF b+++', 'B+++END-IF+++', '+++END-IF+++'),
          p('+++IF a+++A', '+++IF b+++B', '+++END-IF++++++END-IF+++'),
        ],
        { a: true, b: true }
      )
    ).toEqual([['AB']]);
  });

  it('renders when it opens and closes on the line of an IF that spans', async () => {
    const xml =
      p('+++IF a+++A ', '+++IF b+++B', '+++END-IF+++') +
      p('more') +
      p('+++END-IF+++');
    expect(await render(xml, { a: true, b: true })).toEqual(['A B', 'more']);
    expect(await render(xml, { a: true, b: false })).toEqual(['A ', 'more']);
  });

  it('renders an IF closed earlier on the paragraph of one that spans', async () => {
    const xml =
      p('+++IF c+++C+++END-IF+++ +++IF b+++') + p('B') + p('+++END-IF+++');
    expect(await render(xml, { c: true, b: true })).toEqual(['C ', 'B']);
    expect(await render(xml, { c: false, b: true })).toEqual([' ', 'B']);
    expect(await render(xml, { c: true, b: false })).toEqual(['C ']);
  });

  it('is still rejected when it spans paragraphs inside another one', async () => {
    const err = await nestedError(
      p('+++IF a+++ +++IF b+++') +
        p('B') +
        p('+++END-IF+++') +
        p('+++END-IF+++'),
      { a: true, b: true }
    );
    expect(err).toBeInstanceOf(InvalidCommandError);
    expect(err.message).toEqual(
      'Invalid IF command nested into another IF command on the same line: IF b'
    );
  });

  // Regression from 1.2.0: once a harmless nested IF had been accepted and
  // closed, the row or line was left unguarded for the IFs after it.
  describe('after an inner IF that is accepted', () => {
    it('still rejects a later IF on the table row', async () => {
      const xml = table([
        p('+++IF a+++') + p('+++IF b+++B+++END-IF+++') + p('+++IF c+++'),
        p('C') + p('+++END-IF+++') + p('+++END-IF+++'),
      ]);
      for (const c of [true, false]) {
        const err = await nestedError(xml, { a: true, b: true, c });
        expect(err.message).toEqual(
          'Invalid IF command nested into another IF command on the same table row: IF c'
        );
      }
    });

    it('still rejects a later IF on the line', async () => {
      const xml =
        p('+++IF a+++A+++IF b+++B+++END-IF++++++IF c+++') +
        p('C') +
        p('+++END-IF++++++END-IF+++');
      for (const c of [true, false]) {
        const err = await nestedError(xml, { a: true, b: true, c });
        expect(err.message).toEqual(
          'Invalid IF command nested into another IF command on the same line: IF c'
        );
      }
    });
  });
});
