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
import { type ReportShape, reportShape } from './templateFuzz';

/** A paragraph with one `w:r` per string. */
const p = (...runs: string[]) =>
  `<w:p>${runs
    .map(t => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`)
    .join('')}</w:p>`;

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
    expect(await render(xml, { a: false, xs: [1, 2] })).toEqual([{ rows: [] }]);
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
    expect(await render(xml, { ys: [1, 2], c: false })).toEqual([{ rows: [] }]);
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
