import { BUFFER_TAGS } from './ooxml';
import { newResources } from './resources';
import {
  type Context,
  type CreateReportOptions,
  type Scope,
  type WalkState,
} from './types';

/**
 * The mutable state of one pass over one XML part. `createReport` builds a
 * fresh context per part (main document, then each header and footer), carrying
 * over only the image/shape id counter so that ids stay unique across the file.
 */
export function newContext(
  options: CreateReportOptions,
  lastImageAndShapeId = 0
): Context {
  return {
    options,
    walk: newWalkState(),
    scope: newScope(),
    resources: newResources(lastImageAndShapeId),
  };
}

const emptyBuffers = (): WalkState['buffers'] =>
  Object.fromEntries(
    BUFFER_TAGS.map(tag => [
      tag,
      { text: '', cmds: '', hasInsertedText: false },
    ])
  ) as WalkState['buffers'];

function newWalkState(): WalkState {
  return {
    level: 1,
    buffers: emptyBuffers(),
    suppressedBuffers: emptyBuffers(),
    detached: new WeakSet(),
    properties: new WeakSet(),
    ranges: new Map(),
    isCollectingCommand: false,
    command: '',
    openIfCount: 0,
    closedIfCount: 0,
    // Replaced by `walkTemplate`. Left empty, every IF nested into another
    // one on the same line or table row is rejected.
    constructEnds: () => new Map(),
    ifNames: new Map(),
  };
}

function newScope(): Scope {
  return {
    // Keyed by names taken from the template, hence the null prototype: a plain
    // object would report `toString` and friends as defined.
    vars: Object.create(null),
    loops: [],
    shorthands: Object.create(null),
  };
}
