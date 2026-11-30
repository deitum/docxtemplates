/**
 * The template walk.
 *
 * `walkTemplate` moves a cursor over the input tree and builds a second tree as
 * it goes. Commands can make it jump backwards (that is how FOR loops repeat),
 * and can make nodes it already emitted disappear again (that is how a
 * paragraph holding nothing but `+++END-FOR+++` vanishes from the report).
 */
import { type CommandProcessor, processCmd } from './commands/execute';
import {
  DROP_RULES,
  fillRequiredChildren,
  isHollow,
  PENDING_SLOTS,
} from './docx/structure';
import {
  BUFFER_TAGS,
  DrawAttr,
  isBufferTag,
  isPropertiesTag,
  rangeMarkerOf,
  VTag,
  WAttr,
  WpTag,
  WTag,
} from './ooxml';
import { DEFAULT_MAXIMUM_WALKING_DEPTH } from './options';
import { logger } from './debug';
import {
  IncompleteConditionalStatementError,
  InternalError,
  UnterminatedForLoopError,
} from './errors';
import {
  addChild,
  cloneNodeWithoutChildren,
  cloneTree,
  copyBuffers,
  debugPrintNode,
  getFirstChild,
  getNextSibling,
  isInside,
  isLoopExploring,
  tagOf,
} from './reportUtils';
import { findConstructEnds } from './template/structure';
import {
  type Context,
  EXPLORATION_PASS,
  type Htmls,
  type Images,
  type Links,
  type LoopStatus,
  type Node,
  type NonTextNode,
  type Opening,
  type ReportData,
  type TextNode,
  type WalkState,
} from './types';

/** How the cursor got to the node it is on. */
enum Move {
  jump = 'JUMP',
  down = 'DOWN',
  side = 'SIDE',
  up = 'UP',
}

type ReportOutput =
  | {
      status: 'success';
      report: Node;
      images: Images;
      links: Links;
      htmls: Htmls;
    }
  | {
      status: 'errors';
      errors: Error[];
    };

export async function produceJsReport(
  data: ReportData | undefined,
  template: Node,
  ctx: Context
): Promise<ReportOutput> {
  return walkTemplate(data, template, ctx, processCmd);
}

const isTextNodeInsideWt = (node: Node): node is TextNode =>
  node._fTextNode && tagOf(node._parent) === WTag.t;

export async function walkTemplate(
  data: ReportData | undefined,
  template: Node,
  ctx: Context,
  processor: CommandProcessor
): Promise<ReportOutput> {
  let ends: ReadonlyMap<Node, Node> | undefined;
  ctx.walk.constructEnds = () =>
    (ends ??= findConstructEnds(template, ctx.options));

  const out: Node = cloneNodeWithoutChildren(template);
  let nodeIn: Node = template;
  let nodeOut: Node = out;
  let move: Move | undefined;
  const errors: Error[] = [];

  let loopCount = 0;
  const maximumWalkingDepth =
    ctx.options.maximumWalkingDepth || DEFAULT_MAXIMUM_WALKING_DEPTH;

  for (;;) {
    // A closing command asked for another pass through its construct
    const jumpBackTo = ctx.walk.jumpBackTo;
    if (jumpBackTo != null) {
      ctx.walk.jumpBackTo = undefined;
      nodeOut = jumpBack(nodeIn, nodeOut, jumpBackTo, ctx);
      nodeIn = jumpBackTo.openNode;
      move = Move.jump;
      loopCount++;
      continue;
    }

    // 1. Move the input cursor. `null` means the walk is over.
    const step = advance({
      nodeIn,
      ctx,
      previousMove: move,
      loopCount,
      maximumWalkingDepth,
    });
    if (step == null) break;
    ({ node: nodeIn, move } = step);

    if (logger.enabled)
      logger.debug(
        `Next node [${move}, level ${ctx.walk.level}]`,
        debugPrintNode(nodeIn)
      );

    // 2. The node we just finished may have to be dropped from the output.
    if (move !== Move.down) dropDeadOutputNode(nodeIn, nodeOut, ctx);

    // 3. Apply the move to the output tree, and run the phase it triggers.
    if (move === Move.up) {
      nodeOut = moveOutputUp(nodeIn, nodeOut, ctx);
    } else {
      nodeOut = await appendOutputNode(
        data,
        nodeIn,
        nodeOut,
        ctx,
        move,
        processor,
        errors
      );
    }

    loopCount++;
  }

  collectUnterminatedConstructErrors(ctx, errors);

  if (errors.length > 0) return { status: 'errors', errors };
  return {
    status: 'success',
    report: out,
    images: ctx.resources.images,
    links: ctx.resources.links,
    htmls: ctx.resources.htmls,
  };
}

// ==========================================
// The phases of one step
// ==========================================

type Step = { node: Node; move: Move.down | Move.side | Move.up };

/**
 * Picks the next input node: down, sideways or up, in that order. Returns
 * `null` when the root has been walked out of.
 */
function advance({
  nodeIn,
  ctx,
  previousMove,
  loopCount,
  maximumWalkingDepth,
}: {
  nodeIn: Node;
  ctx: Context;
  previousMove: Move | undefined;
  loopCount: number;
  maximumWalkingDepth: number;
}): Step | null {
  // Down — but not if we have just come up, or we would walk in circles.
  if (previousMove !== Move.up) {
    const firstChild = getFirstChild(nodeIn);
    if (firstChild) {
      ctx.walk.level += 1;
      return { node: firstChild, move: Move.down };
    }
  }

  const nextSibling = getNextSibling(nodeIn);
  if (nextSibling) return { node: nextSibling, move: Move.side };

  const parent = nodeIn._parent;
  if (parent == null) {
    logger.debug(`=== parent is null, breaking after ${loopCount} loops...`);
    return null;
  }
  if (loopCount > maximumWalkingDepth) {
    // Emergency exit, in case a template manages to make the walk loop forever
    if (logger.enabled)
      logger.debug(
        `=== parent is still not null after ${loopCount} loops, something must be wrong ...`,
        debugPrintNode(parent)
      );
    throw new InternalError(
      'infinite loop or massive dataset detected. Please review and try again'
    );
  }
  ctx.walk.level -= 1;
  return { node: parent, move: Move.up };
}

/**
 * Removes the node we have just finished building from the output, if it is
 * not to stay: a paragraph, row or cell that held nothing but commands, or a
 * table or row left with nothing in it. Which survive anyway, and which are
 * hollow, is stated in `DROP_RULES` and `HOLLOW_RULES`, not here.
 *
 * A node built while output was suppressed is not in the output to begin with.
 * One built before, and left while output is still suppressed, is judged by
 * what it held when output got suppressed: say the paragraph of an IF that
 * spans paragraphs, which keeps the text ahead of the IF, whatever the IF
 * renders.
 */
function dropDeadOutputNode(nodeIn: Node, nodeOut: Node, ctx: Context): void {
  const hollow = isHollow(nodeOut);
  if (!hollow && !isBufferTag(tagOf(nodeOut))) return;
  // Not in the output, or replaced by what an HTML command produced
  const parent = nodeOut._parent as Node;
  if (parent._children[parent._children.length - 1] !== nodeOut) return;
  if (!hollow && !heldOnlyCommands(nodeIn, nodeOut, ctx)) return;

  // The node leaves the output, but keeps its parent link, so that the walk can
  // still move up the tree through it.
  parent._children.pop();
  keepRangeEnds(nodeOut, parent, ctx);
}

/**
 * Whether the paragraph, row or cell being left held nothing but commands, and
 * is not one of those that stay anyway.
 */
function heldOnlyCommands(nodeIn: Node, nodeOut: Node, ctx: Context): boolean {
  const tag = tagOf(nodeOut);
  if (!isBufferTag(tag)) return false;
  const buffers = (
    isLoopExploring(ctx) ? ctx.walk.suppressedBuffers : ctx.walk.buffers
  )[tag];
  if (buffers.text !== '' || buffers.cmds === '' || buffers.hasInsertedText)
    return false;
  const rule = DROP_RULES[tag];
  if (!rule.keep({ nodeIn, nodeOut, ctx })) return true;
  if (logger.enabled) logger.debug(`Keeping empty ${tag}: ${rule.name}`);
  return false;
}

/**
 * Moves the output cursor up one level, and finishes off the node being left
 * behind: splicing in whatever an IMAGE/LINK/HTML command produced, and keeping
 * table cells structurally valid.
 */
function moveOutputUp(nodeIn: Node, nodeOut: Node, ctx: Context): Node {
  // The walk has finished the reference node of every construct being explored
  // that `nodeIn` is the parent of, without meeting its closing command: going
  // back for the next pass will have to start from `nodeIn`. That goes for every
  // construct of the stack, not only the innermost one: one opened in the same
  // run as an inner construct would otherwise miss the climbs made while the
  // inner one was open, and jump back to the middle of a run of another cell.
  for (const loop of ctx.scope.loops) {
    if (loop.idx > EXPLORATION_PASS || nodeIn !== loop.refNode._parent)
      continue;
    loop.refNode = nodeIn;
    loop.refNodeLevel -= 1;
    if (logger.enabled)
      logger.debug(
        `Updated loop '${loop.varName}' refNode: ` + debugPrintNode(nodeIn)
      );
  }

  const nodeOutParent = nodeOut._parent;
  if (nodeOutParent == null) throw new InternalError('node parent is null');
  nodeOut = nodeOutParent;

  const tag = tagOf(nodeOut);

  // Splice in whatever an IMAGE/LINK/HTML command parked for this level.
  for (const slot of PENDING_SLOTS) {
    if (tag !== slot.tag) continue;
    const pending = ctx.resources.takePending(slot.kind);
    if (pending != null)
      replaceOutputNode(nodeOut, ctx, pending.node, pending.extra);
  }

  fillRequiredChildren(nodeOut);

  // Remember the last `w:rPr` seen, so that a LINK can inherit its formatting
  if (tag === WTag.rPr) ctx.resources.textRunProps = nodeIn as NonTextNode;
  if (tagOf(nodeIn) === WTag.r) ctx.resources.textRunProps = undefined;

  return nodeOut;
}

/**
 * Swaps the node the cursor is leaving for the one a command produced, and
 * marks the enclosing paragraph/row/cell as non-empty so that it survives.
 */
function replaceOutputNode(
  nodeOut: Node,
  ctx: Context,
  replacement: Node,
  extra?: Node[]
): void {
  const parent = nodeOut._parent;
  if (!parent) return;
  replacement._parent = parent;
  parent._children.pop();
  parent._children.push(replacement);
  if (extra) parent._children.push(...extra);
  // The replaced node may be left while output is suppressed, and be judged by
  // `suppressedBuffers` then: say a run holding a LINK and then an IF.
  for (const key of BUFFER_TAGS) {
    ctx.walk.buffers[key].hasInsertedText = true;
    ctx.walk.suppressedBuffers[key].hasInsertedText = true;
  }
}

/**
 * Copies the input node into the output tree and, when it is a text node,
 * processes the commands it contains. Note that being copied is no guarantee of
 * survival: `dropDeadOutputNode` may remove it again later.
 */
async function appendOutputNode(
  data: ReportData | undefined,
  nodeIn: Node,
  nodeOut: Node,
  ctx: Context,
  move: Move.down | Move.side,
  processor: CommandProcessor,
  errors: Error[]
): Promise<Node> {
  // Point at the new node's parent
  if (move === Move.side) {
    if (nodeOut._parent == null) throw new InternalError('node parent is null');
    nodeOut = nodeOut._parent;
  }

  // Reset the buffers when a new `w:p`, `w:tr` or `w:tc` starts
  const tag = tagOf(nodeIn);
  if (isBufferTag(tag)) {
    ctx.walk.buffers[tag] = { text: '', cmds: '', hasInsertedText: false };
    if (tag === WTag.tc) ctx.walk.cell = { node: nodeIn, spansCells: false };
  }

  const newNode: Node = cloneNodeWithoutChildren(nodeIn);
  newNode._parent = nodeOut;
  const suppressed = isLoopExploring(ctx);
  const range = rangeOf(newNode);
  if (range != null && !range.isStart) {
    appendRangeEnd(newNode, range.key, ctx);
  } else if (!suppressed) {
    nodeOut._children.push(newNode);
    if (range != null) ctx.walk.ranges.set(range.key, { start: newNode });
  } else if (isPropertiesTag(tag) || ctx.walk.properties.has(nodeOut)) {
    nodeOut._children.push(newNode);
    ctx.walk.properties.add(newNode);
  } else {
    ctx.walk.detached.add(newNode);
    if (range != null) ctx.walk.ranges.delete(range.key);
  }

  // Renumber shapes, so that copies made by a FOR loop don't share an id
  if (!suppressed && (tag === WpTag.docPr || tag === VTag.shape)) {
    if (logger.enabled) logger.debug('detected a - ', debugPrintNode(newNode));
    assignNewShapeId(newNode as NonTextNode, ctx);
  }

  if (isTextNodeInsideWt(nodeIn)) {
    ctx.walk.textOut = newNode;
    const result = await processText(data, nodeIn, ctx, processor);
    if (typeof result === 'string') {
      (newNode as TextNode)._text = result;
      if (logger.enabled)
        logger.debug(
          `Inserted command result string into node. Updated node: ` +
            debugPrintNode(newNode)
        );
    } else {
      errors.push(...result);
    }
    // The node holds one command at most, see `preprocessTemplate`; a jump
    // back sets the state of the walk itself.
    if (ctx.walk.jumpBackTo == null) afterCommand(newNode, suppressed, ctx);
  }

  return newNode;
}

/**
 * Catches up with what the command in `nodeOut` did to the output, if
 * anything: suppressed it, or made it resume.
 */
function afterCommand(
  nodeOut: Node,
  wasSuppressed: boolean,
  ctx: Context
): void {
  const suppressed = isLoopExploring(ctx);
  if (!wasSuppressed && suppressed)
    ctx.walk.suppressedBuffers = copyBuffers(ctx.walk.buffers);
  if (wasSuppressed && !suppressed) attachToOutput(nodeOut, ctx.walk);
}

/**
 * Puts a node built while output was suppressed into the output, now that
 * output resumes inside it, along with its ancestors that were left out too.
 * Each goes after the children its parent has, which are those built before
 * output was suppressed, and its properties.
 *
 * The text a paragraph, row or cell among them has held so far is not in the
 * report. It is in the report for what follows, and goes if that is nothing,
 * like one holding only commands: say the paragraph of `text+++ELSE+++` when
 * it is the ELSE that renders.
 */
function attachToOutput(node: Node, walk: WalkState): void {
  // Whatever is built while output is suppressed has a parent to go into
  for (let cur = node; walk.detached.has(cur); cur = cur._parent as Node) {
    walk.detached.delete(cur);
    (cur._parent as Node)._children.push(cur);
    const tag = tagOf(cur);
    if (isBufferTag(tag)) walk.buffers[tag].text = '';
  }
}

// ==========================================
// Range markers
// ==========================================

/**
 * The range a node marks the start or the end of, if any: `key` tells it from
 * every other range of the part.
 */
function rangeOf(node: Node): { key: string; isStart: boolean } | undefined {
  const marker = rangeMarkerOf(tagOf(node));
  if (marker == null) return undefined;
  const id = (node as NonTextNode)._attrs[WAttr.id];
  if (id == null) return undefined;
  return { key: `${marker.range} ${id}`, isStart: marker.isStart };
}

/**
 * Puts the end marker of a range where its start marker is: in the report or
 * out of it, whatever is being rendered where the range ends. Either marker
 * without the other marks nothing.
 *
 * A range that starts in what renders, and ends in what does not, ends where
 * output stops: in the nearest element around the marker that is in the
 * report. One whose start is not in the report has no end in it either:
 * because it starts in what is not rendered, or because its start went with a
 * paragraph holding nothing but commands. And a range has one end: that of
 * the first item, when it starts ahead of a FOR and ends in it.
 *
 * Whether a marker is in the report is looked up, not kept track of: what the
 * exploration of a construct builds is dropped when the construct renders.
 */
function appendRangeEnd(node: Node, key: string, ctx: Context): void {
  const { detached, ranges } = ctx.walk;
  const range = ranges.get(key);
  if (
    range == null ||
    !isInOutput(range.start) ||
    (range.end != null && isInOutput(range.end))
  ) {
    detached.add(node);
    return;
  }
  const nodeOut = node._parent as Node;
  let parent = nodeOut;
  while (detached.has(parent)) parent = parent._parent as Node;
  if (parent === nodeOut) {
    nodeOut._children.push(node);
    range.end = node;
    return;
  }
  // The walk goes on from `node`, whose parent is not in the report: a copy
  // of it goes where the report stops
  detached.add(node);
  range.end = addChild(parent, cloneNodeWithoutChildren(node));
}

/**
 * Keeps the end markers that would go with a node dropped from the output, of
 * the ranges that start outside of it: they go where the node was. The
 * paragraph holding the closing command of a construct is dropped as a rule,
 * and is where Word tends to end the bookmarks it puts around what was pasted.
 * A range that starts in the node goes with it.
 */
function keepRangeEnds(dropped: Node, parent: Node, ctx: Context): void {
  const { ranges } = ctx.walk;
  if (ranges.size === 0) return;
  const visit = (node: Node) => {
    const marker = rangeOf(node);
    if (marker == null) {
      node._children.forEach(visit);
      return;
    }
    const range = ranges.get(marker.key);
    if (marker.isStart || range == null || isInside(range.start, dropped))
      return;
    // The end on record may be a copy made here before, and dropped since:
    // the paragraph of an opening command is dropped while its construct is
    // explored, comes back when the construct renders, and is dropped again
    if (range.end !== node && range.end != null && isInOutput(range.end))
      return;
    range.end = addChild(parent, cloneNodeWithoutChildren(node));
  };
  visit(dropped);
}

/**
 * Whether a node that was put into the output is still there: neither it nor
 * anything around it has been dropped or replaced since.
 */
function isInOutput(node: Node): boolean {
  for (let cur = node; cur._parent != null; cur = cur._parent)
    if (cur._parent._children.lastIndexOf(cur) < 0) return false;
  return true;
}

// ==========================================
// Passes through a FOR/IF construct
// ==========================================

/**
 * Goes back to where the construct whose closing command has just run opened,
 * for another pass through it: the branch an IF has selected, or the next
 * item of a FOR. The walk resumes right after the opening command, so nothing
 * ahead of it is walked again: it was rendered once, before the construct
 * opened, and its commands have run.
 */
function jumpBack(
  endIn: Node,
  endOut: Node,
  loop: LoopStatus,
  ctx: Context
): Node {
  if (logger.enabled)
    logger.debug(
      `Jumping back to the opening of '${loop.varName}'`,
      debugPrintNode(loop.openNode)
    );
  const nodeOut =
    loop.idx === 0
      ? resumeAtOpening(loop.opening, ctx)
      : reopen(endIn, endOut, loop, ctx);
  ctx.walk.level = loop.opening.level;
  // What a LINK right after the opening command is formatted with: not what
  // the walk went through last, on its way to the closing command
  ctx.resources.textRunProps = loop.opening.textRunProps;
  return nodeOut;
}

/**
 * The first pass after the exploration: the output goes back to what it was
 * when the construct opened, which drops whatever the exploration built, and
 * the walk carries on where the opening command left off. The first branch or
 * item thus renders into the paragraph that holds the opening command, after
 * whatever precedes it.
 */
function resumeAtOpening(opening: Opening, ctx: Context): Node {
  for (const { node, count, child } of opening.path)
    node._children.splice(count - 1, node._children.length, child);
  ctx.walk.buffers = copyBuffers(opening.buffers);
  ctx.walk.cell = opening.cell && { ...opening.cell };
  ctx.resources.restorePending(opening.pending);
  // An IF whose first branch is not the one selected
  if (isLoopExploring(ctx))
    ctx.walk.suppressedBuffers = copyBuffers(opening.buffers);
  return opening.out;
}

/**
 * Every pass after the first one goes into a copy of the element the construct
 * repeats (the paragraph, row or cell holding its opening command, or the run
 * if it closes on the same line), with the properties of everything around the
 * opening command but nothing that precedes it. The cells that precede it in
 * its row are the exception: an empty cell stands in for each, or what follows
 * the command in the row would move to their columns.
 *
 * First, the elements the pass leaves unfinished are finished off as if the
 * walk had left them: those around the closing command, up to the level the
 * construct repeats at.
 */
function reopen(
  endIn: Node,
  endOut: Node,
  loop: LoopStatus,
  ctx: Context
): Node {
  // Both the closing command and the opening one are inside the parent of
  // the repeated element: the parents climbed through below exist
  let nodeIn = endIn;
  let nodeOut = endOut;
  for (let level = ctx.walk.level; level > loop.refNodeLevel; level--) {
    const parent = nodeIn._parent as Node;
    dropDeadOutputNode(parent, nodeOut, ctx);
    nodeOut = moveOutputUp(parent, nodeOut, ctx);
    nodeIn = parent;
  }
  dropDeadOutputNode(nodeIn, nodeOut, ctx);

  // From the repeated element down to the opening command
  const path: Node[] = [];
  for (let node = loop.openNode; node !== loop.refNode;) {
    path.unshift(node);
    node = node._parent as Node;
  }
  path.unshift(loop.refNode);

  const opening = loop.openNode as TextNode;
  let parentOut = nodeOut._parent as Node;
  for (const [i, node] of path.entries()) {
    const copy = cloneNodeWithoutChildren(node);
    copy._parent = parentOut;
    parentOut._children.push(copy);
    const next = path[i + 1];
    for (const child of node._children) {
      if (child === next) break;
      const childTag = tagOf(child);
      if (isPropertiesTag(childTag)) addChild(copy, cloneTree(child));
      else if (childTag === WTag.tc) addChild(copy, emptyCellLike(child));
    }

    // As if the walk had just started it, with the opening command
    const tag = tagOf(node);
    if (isBufferTag(tag)) {
      ctx.walk.buffers[tag] = {
        text: '',
        cmds: opening._text,
        hasInsertedText: false,
      };
      if (tag === WTag.tc) ctx.walk.cell = { node, spansCells: false };
    }
    parentOut = copy;
  }
  // What the opening command rendered to
  (parentOut as TextNode)._text = '';
  return parentOut;
}

/** A cell with the properties of `cell`, and nothing in it. */
function emptyCellLike(cell: Node): Node {
  const copy = cloneNodeWithoutChildren(cell);
  for (const child of cell._children)
    if (isPropertiesTag(tagOf(child))) addChild(copy, cloneTree(child));
  fillRequiredChildren(copy);
  return copy;
}

function collectUnterminatedConstructErrors(ctx: Context, errors: Error[]) {
  const report = (err: Error) => {
    if (ctx.options.failFast) throw err;
    errors.push(err);
  };

  if (ctx.walk.openIfCount !== ctx.walk.closedIfCount) {
    report(new IncompleteConditionalStatementError());
  }
  const { loops } = ctx.scope;
  const innermostLoop = loops[loops.length - 1];
  if (innermostLoop != null && loops.some(l => !l.isIf)) {
    report(new UnterminatedForLoopError(innermostLoop));
  }
}

// ==========================================
// Text and command extraction
// ==========================================

/**
 * Splits a text node on the command delimiters and alternates between copying
 * text to the output and feeding commands to `onCommand`, whose result (if any)
 * is inserted in the command's place.
 */
const processText = async (
  data: ReportData | undefined,
  node: TextNode,
  ctx: Context,
  onCommand: CommandProcessor
): Promise<string | Error[]> => {
  const { cmdDelimiter, failFast } = ctx.options;
  const text = node._text;
  if (text == null || text === '') return '';
  const segments = text
    .split(cmdDelimiter[0])
    .flatMap(s => s.split(cmdDelimiter[1]));

  let outText = '';
  const errors: Error[] = [];
  for (let idx = 0; idx < segments.length; idx++) {
    // Include the separators in the buffers, so that a paragraph holding only a
    // command is recognised as such
    if (idx > 0)
      appendTextToTagBuffers(cmdDelimiter[0], ctx, { isCommand: true });

    // Append the segment either to the command being collected or to the output
    const segment = segments[idx] ?? '';
    if (ctx.walk.isCollectingCommand) ctx.walk.command += segment;
    else if (!isLoopExploring(ctx)) outText += segment;
    appendTextToTagBuffers(segment, ctx, {
      isCommand: ctx.walk.isCollectingCommand,
    });

    // A delimiter follows: run the command if one was being collected, then
    // toggle between "command" and "text" mode
    if (idx < segments.length - 1) {
      if (ctx.walk.isCollectingCommand) {
        const cmdResultText = await onCommand(data, node, ctx);
        if (cmdResultText != null) {
          if (typeof cmdResultText === 'string') {
            outText += cmdResultText;
            appendTextToTagBuffers(cmdResultText, ctx, {
              isCommand: false,
              hasInsertedText: true,
            });
          } else {
            if (failFast) throw cmdResultText;
            errors.push(cmdResultText);
          }
        }
      }
      ctx.walk.isCollectingCommand = !ctx.walk.isCollectingCommand;
    }
  }
  if (errors.length > 0) return errors;
  return outText;
};

const appendTextToTagBuffers = (
  text: string,
  ctx: Context,
  options: { isCommand?: boolean; hasInsertedText?: boolean }
) => {
  const { isCommand, hasInsertedText } = options;
  const type = isCommand ? 'cmds' : 'text';
  for (const key of BUFFER_TAGS) {
    const buf = ctx.walk.buffers[key];
    buf[type] += text;
    if (hasInsertedText) buf.hasInsertedText = true;
  }
};

function assignNewShapeId(newNode: NonTextNode, ctx: Context) {
  newNode._attrs = {
    ...newNode._attrs,
    [DrawAttr.id]: String(ctx.resources.nextShapeId()),
  };
}
