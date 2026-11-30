/**
 * The OOXML structure rules, tested without running the walk.
 *
 * These are the corners where "why did my table lose a column" is decided.
 * Reaching them through `createReport` means building a template that happens
 * to hit the case; here each rule is poked at directly.
 */
import { describe, expect, it } from 'vitest';
import { newContext } from '../context';
import {
  DROP_RULES,
  fillRequiredChildren,
  HOLLOW_RULES,
  isHollow,
  PENDING_SLOTS,
  TAG_SHOULD_CONTAIN,
} from '../docx/structure';
import { isPropertiesTag, rangeMarkerOf, WTag, WpTag } from '../ooxml';
import { resolveOptions } from '../options';
import { newNonTextNode, newTextNode, tagOf } from '../reportUtils';
import { type Context, type Node } from '../types';

const ctxWith = (): Context => newContext(resolveOptions({}));

/** A context walking `cell`, whose commands span more than one cell. */
const ctxWithCell = (cell: Node): Context => {
  const ctx = ctxWith();
  ctx.walk.cell = { node: cell, spansCells: true };
  return ctx;
};

const childTags = (node: Node) => node._children.map(child => tagOf(child));

describe('TAG_SHOULD_CONTAIN', () => {
  it('gives an emptied-out table cell a paragraph back', () => {
    const cell = newNonTextNode(WTag.tc);
    fillRequiredChildren(cell);
    expect(childTags(cell)).toEqual([WTag.p]);
    expect(cell._children[0]?._parent).toBe(cell);
  });

  it('leaves a cell that still has a paragraph alone', () => {
    const cell = newNonTextNode(WTag.tc, {}, [newNonTextNode(WTag.p)]);
    fillRequiredChildren(cell);
    expect(childTags(cell)).toEqual([WTag.p]);
  });

  it('accepts an altChunk in place of a paragraph', () => {
    // This is what an HTML command leaves behind.
    const cell = newNonTextNode(WTag.tc, {}, [newNonTextNode(WTag.altChunk)]);
    fillRequiredChildren(cell);
    expect(childTags(cell)).toEqual([WTag.altChunk]);
  });

  it('does not touch tags it says nothing about', () => {
    const row = newNonTextNode(WTag.tr);
    fillRequiredChildren(row);
    expect(row._children).toEqual([]);
  });

  it('only fills with a tag it also accepts', () => {
    // Otherwise the rule would add a child on every pass, forever.
    for (const rule of TAG_SHOULD_CONTAIN) {
      expect(rule.oneOf).toContain(rule.fill);
    }
  });
});

describe('HOLLOW_RULES', () => {
  const properties = () => [
    newNonTextNode('w:tblPr'),
    newNonTextNode(WTag.tblGrid, {}, [newNonTextNode('w:gridCol')]),
  ];

  it('tells a table left with nothing but its properties', () => {
    expect(isHollow(newNonTextNode(WTag.tbl, {}, properties()))).toBe(true);
    expect(isHollow(newNonTextNode(WTag.tbl))).toBe(true);
  });

  it('leaves a table that has a row alone', () => {
    const table = newNonTextNode(WTag.tbl, {}, [
      ...properties(),
      newNonTextNode(WTag.tr, {}, [newNonTextNode(WTag.tc)]),
    ]);
    expect(isHollow(table)).toBe(false);
  });

  it('tells a row left with nothing but its properties', () => {
    const row = newNonTextNode(WTag.tr, {}, [newNonTextNode('w:trPr')]);
    expect(isHollow(row)).toBe(true);
    expect(isHollow(newNonTextNode(WTag.tr))).toBe(true);
  });

  it('leaves a row that has a cell alone, even an empty one', () => {
    const row = newNonTextNode(WTag.tr, {}, [
      newNonTextNode('w:trPr'),
      newNonTextNode(WTag.tc),
    ]);
    expect(isHollow(row)).toBe(false);
  });

  it('finds the rows and cells that are wrapped in a content control', () => {
    const wrapped = (node: Node) =>
      newNonTextNode('w:sdt', {}, [
        newNonTextNode('w:sdtPr'),
        newNonTextNode('w:sdtContent', {}, [node]),
      ]);
    const cell = newNonTextNode(WTag.tc);
    const row = newNonTextNode(WTag.tr, {}, [wrapped(cell)]);
    expect(isHollow(row)).toBe(false);
    expect(isHollow(newNonTextNode(WTag.tbl, {}, [wrapped(row)]))).toBe(false);
    // The wrapper alone is nothing
    const empty = newNonTextNode('w:sdt', {}, [newNonTextNode('w:sdtContent')]);
    expect(isHollow(newNonTextNode(WTag.tbl, {}, [empty]))).toBe(true);
  });

  it('says nothing of the other tags', () => {
    // A cell is filled instead, see `TAG_SHOULD_CONTAIN`
    for (const tag of [WTag.tc, WTag.p, WTag.r, 'w:body'])
      expect(isHollow(newNonTextNode(tag))).toBe(false);
    expect(isHollow(newTextNode(''))).toBe(false);
  });

  it('has one rule per tag, each with its reason', () => {
    const tags = HOLLOW_RULES.map(rule => rule.tag);
    expect(new Set(tags).size).toEqual(tags.length);
    for (const rule of HOLLOW_RULES) {
      expect(rule.tag).not.toEqual(rule.needs);
      expect(rule.reason.length).toBeGreaterThan(40);
    }
  });
});

describe('PENDING_SLOTS', () => {
  const kindFor = (tag: string) => {
    const slot = PENDING_SLOTS.find(s => s.tag === tag);
    if (!slot) throw new Error(`no slot for ${tag}`);
    return slot.kind;
  };

  it('has one slot per tag', () => {
    const tags = PENDING_SLOTS.map(s => s.tag);
    expect(new Set(tags).size).toEqual(tags.length);
  });

  it('takes an image, with its caption, and clears it', () => {
    const ctx = ctxWith();
    const image = newNonTextNode('image');
    const caption = [newNonTextNode(WTag.p)];
    ctx.resources.park('image', { node: image, extra: caption });

    expect(ctx.resources.takePending(kindFor(WTag.t))).toEqual({
      node: image,
      extra: caption,
    });
    expect(ctx.resources.takePending(kindFor(WTag.t))).toBeUndefined();
  });

  it('takes an image without a caption', () => {
    const ctx = ctxWith();
    const image = newNonTextNode('image');
    ctx.resources.park('image', { node: image });
    expect(ctx.resources.takePending(kindFor(WTag.t))).toEqual({ node: image });
  });

  it('puts a link at the run and an HTML chunk at the paragraph', () => {
    expect(kindFor(WTag.r)).toEqual('link');
    expect(kindFor(WTag.p)).toEqual('html');
  });

  it('takes nothing when no command parked anything', () => {
    const ctx = ctxWith();
    for (const slot of PENDING_SLOTS) {
      expect(ctx.resources.takePending(slot.kind)).toBeUndefined();
    }
  });
});

describe('Resources', () => {
  it('hands out one relationship id per resource, by kind', () => {
    const { resources } = ctxWith();
    expect(resources.addLink('https://a.test')).toEqual('link1');
    expect(resources.addLink('https://b.test')).toEqual('link2');
    expect(resources.addHtml('<p>x</p>')).toEqual('html1');
    expect(resources.links).toEqual({
      link1: { url: 'https://a.test' },
      link2: { url: 'https://b.test' },
    });
    expect(resources.htmls).toEqual({ html1: '<p>x</p>' });
  });

  it('continues shape numbering where the template left off', () => {
    // Images and shapes share one counter: both become `wp:docPr` ids, and a
    // generated one colliding with a template's own would corrupt the file.
    const ctx = newContext(resolveOptions({}), 7);
    expect(ctx.resources.lastShapeId).toEqual(7);
    expect(ctx.resources.addImage({ data: 'x', extension: '.png' })).toEqual(
      'img8'
    );
    expect(ctx.resources.nextShapeId()).toEqual(9);
    expect(ctx.resources.lastShapeId).toEqual(9);
  });
});

describe('pending nodes', () => {
  it('come back as they were saved', () => {
    // The walk goes back to them when it goes back to where a construct opened
    const { resources } = ctxWith();
    const link = { node: newNonTextNode(WTag.hyperlink) };
    resources.park('link', link);
    const saved = resources.savePending();
    expect(resources.takePending('link')).toBe(link);
    resources.park('html', { node: newNonTextNode(WTag.altChunk) });
    resources.restorePending(saved);
    expect(resources.takePending('html')).toBeUndefined();
    expect(resources.takePending('link')).toBe(link);
  });

  it('are not changed by what is parked after they are saved', () => {
    const { resources } = ctxWith();
    const saved = resources.savePending();
    resources.park('image', { node: newNonTextNode(WTag.drawing) });
    expect(saved.size).toEqual(0);
  });
});

describe('isPropertiesTag', () => {
  it('tells the properties of a node from its content', () => {
    const properties = ['w:pPr', 'w:rPr', 'w:tcPr', 'w:trPr', 'w:tblPr'];
    for (const tag of [...properties, 'w:tblPrEx', 'w:sdtPr', 'w:tblGrid'])
      expect(isPropertiesTag(tag)).toBe(true);
    for (const tag of ['w:p', 'w:r', 'w:t', 'w:tbl', 'w:tab', 'w:hyperlink'])
      expect(isPropertiesTag(tag)).toBe(false);
    // A text node
    expect(isPropertiesTag(null)).toBe(false);
  });
});

describe('rangeMarkerOf', () => {
  it('tells where a range starts from where it ends', () => {
    expect(rangeMarkerOf('w:bookmarkStart')).toEqual({
      range: 'w:bookmark',
      isStart: true,
    });
    expect(rangeMarkerOf('w:bookmarkEnd')).toEqual({
      range: 'w:bookmark',
      isStart: false,
    });
  });

  it('tells the ranges apart: their ids are counted separately', () => {
    const ranges = [
      'w:bookmark',
      'w:commentRange',
      'w:perm',
      'w:moveFromRange',
      'w:moveToRange',
    ];
    for (const range of ranges) {
      expect(rangeMarkerOf(`${range}Start`)).toEqual({ range, isStart: true });
      expect(rangeMarkerOf(`${range}End`)).toEqual({ range, isStart: false });
    }
  });

  it('knows no other tag, however it is named', () => {
    // `w:numStart` restarts the numbering of footnotes, `w:start` is a border
    for (const tag of ['w:numStart', 'w:start', 'w:end', 'w:p', 'w:r'])
      expect(rangeMarkerOf(tag)).toBeUndefined();
    // A text node
    expect(rangeMarkerOf(null)).toBeUndefined();
  });
});

describe('DROP_RULES', () => {
  const keeps = (tag: keyof typeof DROP_RULES, nodeIn: Node, nodeOut: Node) =>
    DROP_RULES[tag].keep({ nodeIn, nodeOut, ctx: ctxWith() });

  describe('paragraph', () => {
    it('keeps one that anchors an inline drawing', () => {
      const p = newNonTextNode(WTag.p, {}, [
        newNonTextNode(WTag.r, {}, [
          newNonTextNode(WTag.drawing, {}, [newNonTextNode(WpTag.inline)]),
        ]),
      ]);
      expect(keeps(WTag.p, p, p)).toBe(true);
    });

    it('keeps one that anchors a floating drawing', () => {
      const p = newNonTextNode(WTag.p, {}, [newNonTextNode(WpTag.anchor)]);
      expect(keeps(WTag.p, p, p)).toBe(true);
    });

    it('drops one that holds nothing', () => {
      const p = newNonTextNode(WTag.p, {}, [newNonTextNode(WTag.r)]);
      expect(keeps(WTag.p, p, p)).toBe(false);
    });
  });

  describe('table row', () => {
    it('keeps a row wrapping exactly one nested row', () => {
      const row = newNonTextNode(WTag.tr, {}, [newNonTextNode(WTag.tr)]);
      expect(keeps(WTag.tr, row, row)).toBe(true);
    });

    it('drops a row with no nested row', () => {
      const row = newNonTextNode(WTag.tr, {}, [newNonTextNode(WTag.tc)]);
      expect(keeps(WTag.tr, row, row)).toBe(false);
    });

    it('drops a row with more than one nested row', () => {
      const row = newNonTextNode(WTag.tr, {}, [
        newNonTextNode(WTag.tr),
        newNonTextNode(WTag.tr),
      ]);
      expect(keeps(WTag.tr, row, row)).toBe(false);
    });
  });

  describe('table cell', () => {
    it('keeps a cell whose construct opened and closed inside it', () => {
      // `doesCellSpanCells` is false for a fresh context: nothing marked the
      // cell, and no loop is open.
      const cell = newNonTextNode(WTag.tc);
      expect(keeps(WTag.tc, cell, cell)).toBe(true);
    });

    it('keeps a cell holding a nested table even when the construct spans cells', () => {
      const cell = newNonTextNode(WTag.tc, {}, [newNonTextNode(WTag.tbl)]);
      const ctx = ctxWithCell(cell);
      expect(
        DROP_RULES[WTag.tc].keep({ nodeIn: cell, nodeOut: cell, ctx })
      ).toBe(true);
    });

    it('drops a cell that is scaffolding of a multi-cell construct', () => {
      const cell = newNonTextNode(WTag.tc);
      const ctx = ctxWithCell(cell);
      expect(
        DROP_RULES[WTag.tc].keep({ nodeIn: cell, nodeOut: cell, ctx })
      ).toBe(false);
    });
  });

  it('explains itself', () => {
    // The reasons are the documentation of this corner of the engine; an empty
    // one means a rule was added without saying why.
    for (const rule of Object.values(DROP_RULES)) {
      expect(rule.name).not.toEqual('');
      expect(rule.reason.length).toBeGreaterThan(40);
    }
  });
});
