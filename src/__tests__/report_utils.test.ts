import { describe, it, expect } from 'vitest';
import {
  addChild,
  cloneNodeWithoutChildren,
  cloneTree,
  getFirstChild,
  getNextSibling,
  insertTextSiblingAfter,
  logLoop,
  newNonTextNode,
  newTextNode,
  recordOpening,
} from '../reportUtils';
import { newContext } from '../context';
import { TemplateParseError } from '../errors';
import { resolveOptions } from '../options';
import { type Node, type TextNode } from '../types';

/** `<w:r><w:t>text</w:t></w:r>`, with all the parent links wired up. */
const makeRun = (text: string) => {
  const textNode = newTextNode(text);
  const tNode = newNonTextNode('w:t', {}, [textNode]);
  const run = newNonTextNode('w:r', {}, [tNode]);
  return { run, tNode, textNode };
};

describe('newNonTextNode', () => {
  it('links the given children back to their new parent', () => {
    const child = newNonTextNode('w:t');
    const parent = newNonTextNode('w:r', { a: 'b' }, [child]);
    expect(parent._attrs).toEqual({ a: 'b' });
    expect(child._parent).toBe(parent);
  });
});

describe('cloneNodeWithoutChildren', () => {
  it('drops the children and the parent link of a non-text node', () => {
    const { run } = makeRun('hi');
    const clone = cloneNodeWithoutChildren(run);
    expect(clone).toEqual({
      _children: [],
      _fTextNode: false,
      _tag: 'w:r',
      _attrs: {},
    });
    expect(clone._parent).toBeUndefined();
  });

  it('keeps the text of a text node', () => {
    const { textNode } = makeRun('hi');
    expect(cloneNodeWithoutChildren(textNode)).toEqual({
      _children: [],
      _fTextNode: true,
      _text: 'hi',
    });
  });
});

describe('cloneTree', () => {
  it('copies a node and everything below it', () => {
    const bold = newNonTextNode('w:b', { 'w:val': '1' });
    const rPr = newNonTextNode('w:rPr', {}, [
      bold,
      newNonTextNode('w:rFonts', { 'w:ascii': 'Arial' }),
    ]);
    const copy = cloneTree(rPr);
    expect(copy).toEqual(rPr);
    expect(copy).not.toBe(rPr);
    expect(copy._children[0]).not.toBe(bold);
  });

  it('links the copies to one another, and the copy to nothing', () => {
    const { run, tNode, textNode } = makeRun('hi');
    newNonTextNode('w:p', {}, [run]);
    const copy = cloneTree(run);
    expect(copy._parent).toBeUndefined();
    const tCopy = copy._children[0] as Node;
    expect(tCopy).not.toBe(tNode);
    expect(tCopy._parent).toBe(copy);
    const textCopy = tCopy._children[0] as Node;
    expect(textCopy).toEqual({ ...textNode, _parent: tCopy });
    expect(textCopy._parent).toBe(tCopy);
  });
});

describe('recordOpening', () => {
  it('records what a LINK would be formatted with', () => {
    // So that going back to the opening command goes back to that too
    const ctx = newContext(resolveOptions({}));
    const { textNode } = makeRun('');
    ctx.walk.textOut = textNode;
    expect(recordOpening(ctx).textRunProps).toBeUndefined();
    const rPr = newNonTextNode('w:rPr', {}, [newNonTextNode('w:b')]);
    ctx.resources.textRunProps = rPr;
    const opening = recordOpening(ctx);
    ctx.resources.textRunProps = undefined;
    expect(opening.textRunProps).toBe(rPr);
  });
});

describe('getFirstChild / getNextSibling', () => {
  it('returns null when there is nothing to return', () => {
    const lonely = newNonTextNode('w:p');
    expect(getFirstChild(lonely)).toBeNull();
    // No parent at all
    expect(getNextSibling(lonely)).toBeNull();
  });

  it('walks the children of a node', () => {
    const a = newNonTextNode('a');
    const b = newNonTextNode('b');
    const parent = newNonTextNode('p', {}, [a, b]);
    expect(getFirstChild(parent)).toBe(a);
    expect(getNextSibling(a)).toBe(b);
    // `b` is the last child
    expect(getNextSibling(b)).toBeNull();
  });

  it('returns null for a node that its parent does not know about', () => {
    const parent = newNonTextNode('p', {}, [newNonTextNode('a')]);
    const orphan: Node = { ...newNonTextNode('b'), _parent: parent };
    expect(getNextSibling(orphan)).toBeNull();
  });
});

describe('addChild', () => {
  it('appends the child and sets its parent', () => {
    const parent = newNonTextNode('p');
    const child = newNonTextNode('c');
    expect(addChild(parent, child)).toBe(child);
    expect(parent._children).toEqual([child]);
    expect(child._parent).toBe(parent);
  });
});

describe('insertTextSiblingAfter', () => {
  it('inserts an empty w:t sibling right after the current one', () => {
    const { run, tNode, textNode } = makeRun('hello');
    const inserted = insertTextSiblingAfter(textNode);

    expect(inserted).toMatchObject({
      _children: [],
      _fTextNode: true,
      _text: '',
    });
    expect(run._children).toHaveLength(2);
    expect(run._children[0]).toBe(tNode);
    const newTNode = run._children[1];
    expect(newTNode).toMatchObject({ _fTextNode: false, _tag: 'w:t' });
    expect(newTNode?._children).toEqual([inserted]);
    expect(inserted._parent).toBe(newTNode);
  });

  it('copies the attributes of the w:t node it clones', () => {
    const textNode = newTextNode('hello');
    const tNode = newNonTextNode('w:t', { 'xml:space': 'preserve' }, [
      textNode,
    ]);
    newNonTextNode('w:r', {}, [tNode]);
    const inserted = insertTextSiblingAfter(textNode);
    expect(inserted._parent).toMatchObject({
      _attrs: { 'xml:space': 'preserve' },
    });
  });

  it('throws when the text node is not inside a w:t', () => {
    const textNode = newTextNode('hello');
    newNonTextNode('w:r', {}, [textNode]);
    expect(() => insertTextSiblingAfter(textNode)).toThrow(TemplateParseError);
    expect(() => insertTextSiblingAfter(textNode)).toThrow(
      'text node not within w:t'
    );
  });

  it('throws when the text node has no parent at all', () => {
    expect(() => insertTextSiblingAfter(newTextNode('hello'))).toThrow(
      'text node not within w:t'
    );
  });

  it('throws when the w:t node has no parent', () => {
    const textNode = newTextNode('hello');
    newNonTextNode('w:t', {}, [textNode]);
    expect(() => insertTextSiblingAfter(textNode)).toThrow(
      'w:t node has no parent'
    );
  });

  it('throws when the w:t node is not among its parent children', () => {
    const textNode = newTextNode('hello');
    const tNode = newNonTextNode('w:t', {}, [textNode]);
    // A parent that does not list `tNode` as one of its children
    tNode._parent = newNonTextNode('w:r');
    expect(() => insertTextSiblingAfter(textNode)).toThrow(TemplateParseError);
  });
});

describe('logLoop', () => {
  it('does nothing when there is no loop to log', () => {
    expect(() => logLoop([])).not.toThrow();
  });

  it('does not choke on either kind of loop', () => {
    const refNode: TextNode = newTextNode('');
    const ctx = newContext(resolveOptions({}));
    ctx.walk.textOut = refNode;
    const opening = recordOpening(ctx);
    expect(() =>
      logLoop([
        {
          openNode: refNode,
          opening,
          refNode,
          refNodeLevel: 1,
          varName: 'c',
          loopOver: [1, 2],
          idx: 0,
        },
        {
          openNode: refNode,
          opening,
          refNode,
          refNodeLevel: 2,
          varName: '__if_0',
          loopOver: [],
          idx: -1,
          isIf: true,
          ifCurrentBranch: 1,
          ifActiveBranch: -1,
        },
      ])
    ).not.toThrow();
  });
});

describe('newContext', () => {
  it('knows the END-IF of no IF until a walk fills that in', () => {
    // So that, outside of a walk, every nested IF gets the cautious answer
    const ctx = newContext(resolveOptions({}));
    expect(ctx.walk.constructEnds().size).toEqual(0);
  });
});
