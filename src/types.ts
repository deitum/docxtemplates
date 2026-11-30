import { type QualifiedAttribute } from 'sax';
import { type PendingSnapshot, type Resources } from './resources';
// Type-only, so that nothing pulls `node:vm` into the browser bundle.
import type { Script } from 'node:vm';
import { type BufferTag } from './ooxml';

// ==========================================
// Docx nodes
// ==========================================

export type Node = TextNode | NonTextNode;

type BaseNode = {
  _parent?: Node;
  _children: Array<Node>;
};

export type TextNode = BaseNode & {
  _fTextNode: true;
  _text: string;
};

export type NonTextNode = BaseNode & {
  _fTextNode: false;
  _tag: string;

  // Simplified; only need this property
  _attrs: { [key: string]: QualifiedAttribute | string } & {
    Extension?: string;
    ContentType?: string;
    PartName?: string;
  };
};

/**
 * Binary contents accepted wherever a docx file (or one of the XML files
 * inside it) is read or written: a `Uint8Array` — which includes a NodeJS
 * `Buffer` — a raw `ArrayBuffer`, or a string.
 */
export type ZipInput = Uint8Array | ArrayBuffer | string;

// ==========================================
// Commands
// ==========================================

/**
 * Every command the template language understands. The values are the names as
 * they are written in a template (upper-cased before they are matched), and are
 * the single source of truth for {@link BUILT_IN_COMMANDS}.
 */
export enum Command {
  QUERY = 'QUERY',
  /**
   * Not a command a user writes: `preprocessTemplate` leaves it behind in text
   * nodes it has emptied out, so that they are dropped from the report.
   */
  CMD_NODE = 'CMD_NODE',
  ALIAS = 'ALIAS',
  FOR = 'FOR',
  END_FOR = 'END-FOR',
  IF = 'IF',
  ELSE_IF = 'ELSE-IF',
  ELSE = 'ELSE',
  END_IF = 'END-IF',
  INS = 'INS',
  EXEC = 'EXEC',
  IMAGE = 'IMAGE',
  LINK = 'LINK',
  HTML = 'HTML',
}

/**
 * The name of a built-in command. Deliberately the union of the *string values*
 * of {@link Command} rather than the enum type itself, so that user code can
 * keep comparing `command.type` with plain string literals.
 */
export type BuiltInCommand = `${Command}`;

export const BUILT_IN_COMMANDS: readonly BuiltInCommand[] =
  Object.values(Command);

/** The single character a command may start with instead of naming itself. */
export enum CommandPrefix {
  /** `*name` — run the command a previous `ALIAS` defined under `name`. */
  shorthand = '*',
  /** `=expression` — shorthand for `INS expression`. */
  ins = '=',
  /** `!code` — shorthand for `EXEC code`. */
  exec = '!',
}

export type CommandSummary = {
  raw: string;
  type: BuiltInCommand;
  code: string;
};

/**
 * A user-provided alias map, compiled for matching: the alias is split into
 * lowercased words, and the list is sorted longest-alias-first.
 */
export type AliasList = Array<{ tokens: string[]; replacement: string }>;

// ==========================================
// Report creator
// ==========================================

export type ReportData = any;

export type QueryResolver = (
  query: string | undefined,
  queryVars: any
) => ReportData | Promise<ReportData>;

type ErrorHandler = (e: Error, raw_code?: string) => any;

type CodeTransform = (code: string) => string;

/**
 * The `ctx` a custom `runJs` sandbox receives.
 *
 * Deliberately a subset of the engine's own context rather than the whole of
 * it: the rest is the walk's business and changes as the engine does. The
 * fields kept are flat, and named as they were when `runJs` was handed the
 * entire context, so code that reads them keeps working.
 */
export type RunJsContext = {
  /** The report options, with every default filled in. */
  options: CreateReportOptions;
  /** Loop variables, exposed to snippets with a `$` prefix. */
  vars: { [name: string]: VarValue };
  /** The FOR/IF constructs currently open, innermost last. */
  loops: Array<LoopStatus>;
  /** The sandbox as it was left by the previous snippet. */
  jsSandbox: SandBox | undefined;
};

type RunJSFunc = (o: { sandbox: SandBox; ctx: RunJsContext }) => {
  modifiedSandbox: SandBox;
  result: unknown;
};

export type UserOptions = {
  /**
   * Docx file template as a Uint8Array (or e.g. ArrayBuffer or NodeJS Buffer).
   */
  template: Uint8Array;
  /**
   * Object of data to be injected or a (async) function that resolves to the data. The function gets as an argument the contents of the QUERY command as a string.
   */
  data?: ReportData | QueryResolver;
  /**
   * Gets injected into data function as second argument.
   */
  queryVars?: any;
  /**
   * Defines a custom command delimiter. This can be a String e.g. '+++' or an Array of Strings with length 2: ['{', '}'] in which the first element serves as the start delimiter and the second as the end delimiter.
   */
  cmdDelimiter?: string | [string, string];
  /**
   * The delimiter that's used to indicate literal XML that should be inserted into the docx XML tree as-is. Defaults to `||`.
   */
  literalXmlDelimiter?: string;
  /**
   * Handle linebreaks in result of commands as actual linebreaks (Default: true)
   */
  processLineBreaks?: boolean; // true by default
  /**
   * INSECURE: Set this option to true to disable running all commands in a new JS-VM. USE ONLY WITH TRUSTED TEMPLATES. Beware of arbitrary code injection risks. Can slightly improve performance on complex templates.
   */
  noSandbox?: boolean;
  /**
   * Custom sandbox. See documentation for details.
   */
  runJs?: RunJSFunc;
  /**
   * Add functions or other static data to this option to have access to it in your commands.
   *
   * ```js
   * additionalJsContext: {
   *   qrCode: url => {
   *     const dataUrl = createQrImage(url, { size: 500 });
   *     const data = dataUrl.slice('data:image/gif;base64,'.length);
   *     return { width: 6, height: 6, data, extension: '.gif' };
   *   },
   * }
   * ```
   */
  additionalJsContext?: object;
  /**
   * Whether to fail on the first error encountered in the template. Defaults to true. Can be used to collect all errors in a template (e.g. misspelled commands) before failing.
   */
  failFast?: boolean;

  /**
   * When set to `true`, this setting ensures `createReport` throws a `NullishCommandResultError` when the result of an INS, HTML, IMAGE, or LINK command is `null` or `undefined`. This is useful as nullish return values usually indicate a mistake in the template or the invoking code. Defaults to `false`.
   */
  rejectNullish?: boolean;

  /**
   * Custom error handler to catch any errors that may occur evaluating commands in the template. The value returned from this handler will be inserted into the template instead.
   */
  errorHandler?: ErrorHandler;

  /**
   * MS Word usually autocorrects JS string literal quotes with unicode 'smart' quotes ('curly' quotes). E.g. 'aubergine' -> ‘aubergine’.
   * This causes an error when evaluating commands containing these smart quotes, as they are not valid JavaScript.
   * If you set fixSmartQuotes to 'true', these smart quotes will automatically get replaced with straight quotes (') before command evaluation.
   * Defaults to false.
   */
  fixSmartQuotes?: boolean;

  /**
   * Use the new way of injecting line breaks from command results (only applies when `processLineBreaks` is `true`)
   * which has better results in LibreOffice and Google Drive.
   * (Default: false)
   */
  processLineBreaksAsNewText?: boolean;

  /**
   * Maximum loop iterations allowed when walking through the template.
   * You can increase this to generate reports with large amount of FOR loop elements.
   * Tip: You can disable infinite loop protection by using the `Infinity` constant.
   * This may be useful if you implement a process timeout instead.
   * (Default: 1,000,000)
   */
  maximumWalkingDepth?: number;
  /**
   * Whether to indent the generated XML to make it more human-readable.
   * Tip: Set this to false if you want to minimize the size of the generated docx file.
   * (Default: true)
   */
  indentXml?: boolean;
  /**
   * Whether to preserve whitespace in the generated XML.*
   * Tip: Set this to false if you want to minimize the size of the generated docx file.
   * (Default: true)
   */
  preserveSpace?: boolean;
  /**
   * Compression level for the generated docx file.
   * Integer between 0 (no compression, fastest) and 9 (maximum compression, slowest).
   * (Default: 1)
   */
  compressionLevel?: number;

  /**
   * Alternative names for the built-in commands, so that templates can be written
   * in the template author's own language. Keys are the aliases (they may contain
   * several words and are matched case-insensitively), values must be one of the
   * built-in commands (`IF`, `FOR`, `END-FOR`, `INS`, ...).
   *
   * ```js
   * commandAliases: {
   *   'ЕСЛИ': 'IF',
   *   'ИНАЧЕ ЕСЛИ': 'ELSE-IF',
   *   'ИНАЧЕ': 'ELSE',
   *   'КОНЕЦ ЕСЛИ': 'END-IF',
   * }
   * ```
   */
  commandAliases?: { [alias: string]: string };

  /**
   * Alternative names for the operators and keywords used inside command
   * expressions, so that e.g. `+++значение1 больше значение2+++` can be written
   * instead of `+++значение1 > значение2+++`. Keys are the aliases (they may
   * contain several words and are matched case-insensitively), values are the
   * JS snippet they get replaced with. Aliases are only substituted when they
   * appear as whole words outside of string literals.
   *
   * ```js
   * operatorAliases: {
   *   'больше или равно': '>=',
   *   'больше': '>',
   *   'равно': '===',
   *   'и': '&&',
   * }
   * ```
   */
  operatorAliases?: { [alias: string]: string };

  /**
   * Rewrites the JavaScript of a command before it is evaluated: the expression
   * of `INS`, `IF`, `ELSE-IF`, `FOR`, `IMAGE`, `LINK` and `HTML`, and the code of
   * `EXEC`. It receives that code once `fixSmartQuotes` and `operatorAliases`
   * have been applied, and returns the code to run instead. It applies whatever
   * the sandbox: `runJs` and `noSandbox` get the rewritten code too.
   *
   * It must be a pure function of its argument: the result is reused every time
   * the same code is evaluated again within a document part, e.g. on each
   * iteration of a loop. Errors and `errorHandler` still quote the code as the
   * template has it.
   *
   * ```js
   * // `a > b` → `compare(a, '>', b)`, with `compare` in additionalJsContext
   * transformCode: code => rewriteComparisons(code),
   * ```
   */
  transformCode?: CodeTransform;
};

/** `UserOptions` with every default filled in; see `options.ts`. */
export type CreateReportOptions = {
  cmdDelimiter: [string, string];
  literalXmlDelimiter: string;
  processLineBreaks: boolean;
  noSandbox: boolean;
  // Explicit `| undefined`: these are passed straight through from `UserOptions`,
  // where leaving them out and setting them to `undefined` mean the same thing.
  runJs?: RunJSFunc | undefined;
  additionalJsContext: object;
  failFast: boolean;
  rejectNullish: boolean;
  errorHandler: ErrorHandler | null;
  fixSmartQuotes: boolean;
  processLineBreaksAsNewText: boolean;
  maximumWalkingDepth?: number | undefined;
  indentXml: boolean;
  preserveSpace: boolean;
  compressionLevel: number;
  commandAliases: AliasList;
  operatorAliases: AliasList;
  transformCode?: CodeTransform | undefined;
};

// ==========================================
// Engine state
// ==========================================

export type SandBox = {
  __code__: string | undefined;
  __result__: unknown | undefined;
  [k: string]: unknown;
};

/**
 * The evaluation context and compiled-snippet cache of one document part; see
 * `jsSandbox.ts`. Opaque to everything but the sandbox itself.
 */
export type SandboxRuntime = {
  context: SandBox;
  scripts: Map<string, Script>;
};

/**
 * The mutable state of one pass over one XML part; see `context.ts`.
 *
 * Split three ways, because it was one flat bag of twenty-seven fields mixing
 * four unrelated concerns. Ten of them belonged to three commands
 * (IMAGE/LINK/HTML) yet were declared on the engine's own type and incremented
 * from wherever, which is what {@link Resources} now hides.
 */
export type Context = {
  options: CreateReportOptions;
  /** Where the cursor is and what it has seen; see {@link WalkState}. */
  walk: WalkState;
  /** The data and definitions commands are evaluated against. */
  scope: Scope;
  /** What IMAGE/LINK/HTML have accumulated. */
  resources: Resources;
};

/** Where the walk is, and what it has collected on the way. */
export type WalkState = {
  /** Depth in the input tree. */
  level: number;
  /**
   * The construct a closing command has asked to go through once more, from
   * its opening; see `LoopStatus.opening`.
   */
  jumpBackTo?: LoopStatus | undefined;
  /** The output node of the text node whose commands are running. */
  textOut?: Node | undefined;
  /** Text and commands seen so far in the enclosing `w:p` / `w:tr` / `w:tc`. */
  buffers: Record<BufferTag, BufferStatus>;
  /** The table cell being walked, if any. */
  cell?: CellStatus | undefined;
  /**
   * `buffers` as they were when output was last suppressed (see
   * `isLoopExploring`). A node built before that, and left while output is
   * still suppressed, is dropped or kept for what it held then: the rest of it
   * is not rendered, and may never be.
   */
  suppressedBuffers: Record<BufferTag, BufferStatus>;
  /**
   * The output nodes built while output was suppressed, which the walk moves
   * through but leaves out of their parent: none of it reaches the report,
   * not even what is not text (a tab, a drawing). A node output resumes in
   * joins the report then, along with those of its ancestors that are in
   * here.
   */
  detached: WeakSet<Node>;
  /**
   * Formatting built while output was suppressed: unlike content, it goes into
   * its parent, so that a node joining the report later comes with its
   * properties. See `isPropertiesTag`.
   */
  properties: WeakSet<Node>;

  /**
   * The markers of each range (a bookmark, the text of a comment...) that the
   * walk last built into the output, by range and id; see `rangeMarkerOf`.
   * The end of a range goes where its start is, into the report or not, and
   * there once.
   */
  ranges: Map<string, { start: Node; end?: Node }>;

  /** Whether the cursor is between an opening and a closing delimiter. */
  isCollectingCommand: boolean;
  /** The command collected so far. */
  command: string;

  /** How many IF and END-IF commands have been seen, which must agree. */
  openIfCount: number;
  closedIfCount: number;
  /**
   * The text node holding the closing command of each FOR/IF construct of the
   * part, keyed by the one holding its opening command; see
   * `findConstructEnds`. Worked out on first use: few templates need it.
   */
  constructEnds: () => ReadonlyMap<Node, Node>;
  /**
   * The internal name each IF / END-IF node has been given, assigned the first
   * time the node is reached. Kept here rather than on the node itself: a
   * parsed template is input, and writing render state into it is what stopped
   * one from being rendered twice.
   */
  ifNames: Map<Node, string>;
};

/** What a command's JavaScript is evaluated against. */
export type Scope = {
  /** Loop variables, exposed to snippets with a `$` prefix. */
  vars: { [name: string]: VarValue };
  /** The FOR/IF constructs currently open, innermost last. */
  loops: Array<LoopStatus>;
  /** Names defined by ALIAS, and the commands they stand for. */
  shorthands: { [shorthand: string]: string };
  /** The sandbox as it was left by the last snippet. */
  jsSandbox?: SandBox;
  /** The evaluation context snippets of this part share; see `jsSandbox.ts`. */
  jsRuntime?: SandboxRuntime;
  /** What `transformCode` made of each snippet of this part, by snippet. */
  transformedCode?: Map<string, string>;
};

/** The text and the commands seen so far inside a `w:p`, `w:tr` or `w:tc`. */
export type BufferStatus = {
  text: string;
  cmds: string;
  /** Whether a command inserted text here, which keeps the node alive. */
  hasInsertedText: boolean;
};

/** The table cell (`w:tc`) that is currently being walked. */
export type CellStatus = {
  /** The cell node, in the input tree. */
  node: Node;
  /**
   * Whether the commands in the cell are part of a FOR/IF construct that starts
   * or ends in another cell (as in the dynamic-columns pattern). Only such a
   * cell is deleted when it renders to nothing.
   */
  spansCells: boolean;
};

type VarValue = unknown;

/**
 * `LoopStatus.idx` while the construct is being explored, i.e. walked once
 * without rendering anything — which is how empty FOR loops are detected, and
 * how the branch an IF construct will render gets selected.
 */
export const EXPLORATION_PASS = -1;

export type LoopStatus = {
  /**
   * The text node the construct's opening command was found in. `refNode`
   * starts out there, but moves up the tree while the construct is explored.
   */
  openNode: Node;
  refNode: Node;
  refNodeLevel: number;
  varName: string;
  loopOver: Array<VarValue>;
  /** Index of the item being rendered, or {@link EXPLORATION_PASS}. */
  idx: number;
  isIf?: boolean;
  /**
   * Where the opening command sits in the report, for each pass through the
   * construct to start from.
   */
  opening: Opening;

  // The following fields are only used by IF loops, to support
  // IF / ELSE-IF / ELSE / END-IF constructs. They are reset back to `undefined`
  // between passes, hence the explicit `| undefined`.

  /** Index of the branch that is currently being walked (0 is the IF branch). */
  ifCurrentBranch?: number | undefined;
  /** Index of the branch whose condition evaluated truthy (-1 if none). */
  ifActiveBranch?: number | undefined;
  /** Whether one of the branches has already been selected. */
  ifBranchTaken?: boolean | undefined;
  /** Index of the final (unconditional) ELSE branch, if it has been seen already. */
  ifElseBranch?: number | undefined;
};

/**
 * The state of the walk right after the opening command of a FOR/IF construct
 * has run, which every pass through the construct starts from: none walks
 * what precedes the command again. That is rendered once, before the
 * construct, and stays in the report whatever the construct renders.
 */
export type Opening = {
  /** The output text node of the opening command. */
  out: Node;
  /**
   * The output nodes around `out`, innermost first, each with the number of
   * children it had, the last of which leads to `out`. Only as far up as
   * they are in the report.
   */
  path: Array<{ node: Node; count: number; child: Node }>;
  /** Depth of the opening command in the input tree. */
  level: number;
  buffers: Record<BufferTag, BufferStatus>;
  cell: CellStatus | undefined;
  /** The nodes IMAGE/LINK/HTML commands ahead of it had left to splice in. */
  pending: PendingSnapshot;
  /** What a LINK would be formatted with; see `Resources.textRunProps`. */
  textRunProps: NonTextNode | undefined;
};

// ==========================================
// Embedded resources
// ==========================================

export const ImageExtensions = [
  '.png',
  '.gif',
  '.jpg',
  '.jpeg',
  '.svg',
] as const;

type ImageExtension = (typeof ImageExtensions)[number];

export type Image = {
  extension: ImageExtension;
  data: ZipInput;
};

export type Images = { [id: string]: Image };

type Link = { url: string };
export type Links = { [id: string]: Link };

export type Htmls = { [id: string]: string };

export type ImagePars = {
  /**
   * Desired width of the image in centimeters.
   */
  width: number;

  /**
   * Desired height of the image in centimeters.
   */
  height: number;

  /**
   * The image data, as a Uint8Array (e.g. a NodeJS Buffer), an ArrayBuffer, or
   * a base64-encoded string.
   */
  data: ZipInput;

  /**
   * Optional. When injecting an SVG image, a fallback non-SVG (png/jpg/gif, etc.) image can be provided. This thumbnail is used when SVG images are not supported (e.g. older versions of Word) or when the document is previewed by e.g. Windows Explorer. See usage example below.
   */
  thumbnail?: Image;

  /**
   * One of '.png', '.gif', '.jpg', '.jpeg', '.svg'.
   */
  extension: ImageExtension;

  /**
   * Optional alt text.
   */
  alt?: string;

  /**
   * Optional rotation in degrees, with positive angles moving clockwise.
   */
  rotation?: number;

  /**
   * Optional caption
   */
  caption?: string;
};

export type LinkPars = {
  url: string;
  label?: string;
};
