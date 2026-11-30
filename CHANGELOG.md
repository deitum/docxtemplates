# @deitum/docxtemplates

## 1.4.0

### Minor Changes

- 8978940: Fix templates that render differently depending on how Word happens to have
  split their lines into runs, and text around the commands of a FOR or IF that
  spans paragraphs.

  **Some templates that worked render differently**, which is why this is not a
  patch release. What precedes the opening command of a `FOR` that spans
  paragraphs or rows, in its paragraph or row, used to be rendered again with
  every item. It is now rendered once, before the loop:

  - `Item: +++FOR i IN [1, 2, 3]+++ +++INS $i+++`, closed by `+++END-FOR i+++` in
    the next paragraph, rendered `Item: 1`, `Item: 2`, `Item: 3`. It now renders
    `Item: 1`, `2`, `3`. To have the text with every item, put it after the
    `FOR`: `+++FOR i IN [1, 2, 3]+++Item: +++INS $i+++`.
  - A command there ran again with every item, and now runs once. After
    `+++EXEC n = 0+++`, `+++EXEC n++ +++ +++FOR i IN [1, 2, 3]+++ +++INS n+++`
    rendered `2`, `3`, `4`, and now renders `1`, `1`, `1`.
  - In a loop over table rows, the cells ahead of the `FOR` in its row were
    repeated in every row, after a stray empty cell that moved them one column
    to the right. They now render in the row of the first item only, and the rows
    of the other items have empty cells in their place. To repeat a whole row,
    put the `FOR` in its first cell or in a row of its own, as the README shows.

  To render a FOR iteration or the selected branch of an IF, the engine went
  back to the paragraph (or run, row, cell) holding the opening command, and
  walked all of it again. That went wrong in several ways, all of which predate
  this fork. Every pass through a construct now starts right after its opening
  command, so that nothing ahead of it is walked twice:

  - Text and commands ahead of the `IF` or `FOR` render once, before it, whatever
    the construct renders. They used to be rendered again on every pass:
    `Hello +++IF b+++` rendered `Hello Hello`, the text ahead of a `FOR` came out
    once per iteration, and the tail of an earlier `IF` that ends there
    (`… text+++END-IF+++ +++IF b+++`) leaked into the report even when that `IF`
    was false. When the construct spanned paragraphs and rendered nothing, the
    text ahead of it was lost instead.
  - What follows the opening command renders with the first iteration or
    branch, into the same paragraph; every further iteration of a `FOR` goes into
    a copy of that paragraph, row or cell with its own properties. The copies used
    to be built inside the paragraph of `END-FOR`, which ended up with two
    `w:pPr`, the formatting of the `END-FOR` paragraph, and the cells of a `FOR`
    across cells merged into one.
  - Text ahead of an `ELSE` or `ELSE-IF` in its paragraph renders with the branch
    it ends, instead of being lost; so does the cell holding the `END-FOR` of a
    loop over rows, so that the other cells of the row stay in their columns.
  - What is not text — tabs, breaks, drawings — no longer comes out of branches
    that are not selected or of loops over nothing, and a tab in a branch that is
    not selected no longer comes out twice. The exploration of a construct leaves
    no empty runs behind either, which makes the XML smaller.
  - An enclosing `FOR` or `IF` is no longer opened a second time, which looped
    until `maximumWalkingDepth` (upstream issue #340), and an enclosing `ELSE` or
    `ELSE-IF` is no longer applied to the `IF` being rendered.
  - Whether an `IF` nested into another on the same line was accepted depended on
    the runs: `+++IF a+++A+++IF b+++B+++END-IF++++++END-IF+++` rendered as one run,
    and was rejected once Word split it.

  Since Word re-splits runs whenever it saves a document, any of these could
  start or stop happening after an unrelated edit.

  What a construct that renders nothing leaves behind is tidied up as well, which
  removes empty tables, rows and paragraphs that used to be in the report:

  - A table none of whose rows are left, and a row none of whose cells are, are
    removed: a table of dynamic columns over an empty list, say, or a table whose
    first row opens an `IF` that closes after it. They used to stay as an empty
    `w:tbl` or `w:tr`, and Word reports a document holding a row with no cells
    as damaged.
  - A paragraph or row that starts in a branch that is not rendered, and holds
    the `ELSE`, `ELSE-IF`, `END-IF` or `END-FOR` that output resumes at, no longer
    stays as an empty paragraph or row when nothing follows the command in it.
  - The end of a bookmark, or of the text a comment is about, is in the report
    exactly when its start is. A range that starts ahead of a construct and ends
    inside what is not rendered ends where the output stops; one that starts in
    what is not rendered is left out. Either marker used to come out without the
    other.
  - A `LINK` in the run of an `IF` or `FOR` no longer takes the formatting of the
    run that holds the closing command.

  Also fix a regression from 1.2.0: once a harmless nested `IF` had been accepted
  and closed, the next `IF` on the same line or table row was no longer checked,
  so a template that 1.1.0 rejected looped until `maximumWalkingDepth`, or lost
  content with no error. It is rejected again, with the same message as before.

## 1.3.0

### Minor Changes

- 2fe7a73: Add a `transformCode` option, which rewrites the JavaScript of a command before
  it is evaluated.

  It receives the code of every command that runs some — the expression of `INS`,
  `IF`, `ELSE-IF`, `FOR`, `IMAGE`, `LINK` and `HTML`, and the code of `EXEC` —
  once `fixSmartQuotes` and `operatorAliases` have been applied, and returns the
  code to run instead. That makes room for what no option covers, such as
  comparing `dd.mm.yyyy` strings as dates rather than as strings:

  ```js
  createReport({
    template,
    data,
    // `a > b` → `compare(a, '>', b)`
    transformCode: code => rewriteComparisons(code),
    additionalJsContext: { compare },
  });
  ```

  The rewrite applies whatever the sandbox, `runJs` and `noSandbox` included, and
  is done once per distinct snippet and document part, so a loop does not redo it
  on every iteration. Errors and `errorHandler` still quote the command as the
  template has it. Templates rendered without the option behave exactly as before.

## 1.2.1

### Patch Changes

- 673e5fd: Require jszip 3.10.2, which recognises binary data (`Uint8Array`,
  `ArrayBuffer`) created in another realm — an iframe, say — and reads a `Blob`
  through `blob.arrayBuffer()` where there is no `FileReader`, as in Node.

## 1.2.0

### Minor Changes

- 54add6f: Allow an `IF` nested into another one on the same line or table row, where that
  is safe.

  Until now, any such `IF` was rejected:

  ```
  Invalid IF command nested into another IF command on the same table row
  ```

  That ruled out a common layout — a table cell whose content depends on one
  condition, with a detail inside it that depends on another:

  ```
  +++IF company.type === 'LLC'+++
  +++company.name+++
  Represented by: +++IF signer.byProxy+++proxy+++ELSE+++director+++END-IF+++
  +++END-IF+++
  ```

  The rule guarded against an infinite loop (upstream issue #340): to render the
  branch it has selected, an `IF` goes back to where it starts, and if that
  takes it over the outer `IF`, it opens the outer one a second time. Whether
  that happens depends on where the inner block ends, and the engine now works
  that out before rendering. An inner block that ends in its own paragraph, or in
  the same cell when it starts in a paragraph of its own, renders; one that would
  run into the outer `IF` is still rejected, with the same error as before.

  Nothing that rendered before renders differently. An `IF` that is still
  rejected is rejected at the same point, with the same message, so a template
  with no safe nested `IF` produces exactly the errors it did before, in the same
  order, with `failFast: false` too. A part that uses `*shorthands` keeps the old
  rule, since a shorthand might stand for an `END-IF`.

## 1.1.0

### Minor Changes

- 1dc49f2: Reject options of the wrong type instead of ignoring them.

  The motivating case:

  ```ts
  errorHandler: typeof options.errorHandler === 'function' ? options.errorHandler : null,
  ```

  Pass anything but a function and the handler simply never ran — no error, no
  warning, and a report full of the failures it was meant to catch. `template` was
  not checked at all, so passing the wrong thing surfaced as an opaque complaint
  from JSZip about not finding the end of a central directory.

  Every documented option is now checked against its type, and a mismatch throws
  the new `InvalidOptionError`, which names the option, what it expected and what
  it got:

  ```
  Option 'errorHandler' must be a function, but received a string
  ```

  **This can break code that is passing a bad value today** and getting the
  default behaviour by accident — hence the minor. Setting an option to
  `undefined` is still the same as leaving it out.

  Unknown option names are _not_ rejected: they go to the debug log. TypeScript
  already catches a typo for anyone who has types, and in plain JavaScript an
  extra key on a shared options object is more often deliberate than not.

- 0676640: Give every error a `properties` object saying where it came from.

  A report is rendered from `word/document.xml` plus every header and footer, and
  with `failFast: false` the errors come back as one flat array. Until now nothing
  in an error said which of those files it came from, or carried a code you could
  branch on without matching against the message text.

  ```js
  try {
    await createReport({ template, data, failFast: false });
  } catch (errors) {
    for (const e of errors) {
      console.log(e.properties.part); // 'header1.xml'
      console.log(e.properties.id); // 'command_execution'
      console.log(e.properties.command); // 'user.fullName'
      console.log(e.properties.explanation); // what to do about it
    }
  }
  ```

  `id` values are listed in the exported `ErrorId` and are stable across releases;
  prefer them to `message`, which is prose. Every error class now descends from the
  exported `TemplateError`, so they can all be caught as one type.

  Nothing existing changes: the class names, the messages, the fields the classes
  already had (`command`, `alias`, `result`, `err`) and the array thrown when
  `failFast` is off are all exactly as they were.

  `src/index.ts` also lists its error exports explicitly instead of re-exporting
  the whole module, so internal helpers cannot drift into the public API. The
  exported names are unchanged apart from the additions above.

### Patch Changes

- c8aedee: Narrow the `ctx` a custom `runJs` sandbox receives.

  `runJs` was handed the engine's entire internal context — twenty-seven fields of
  walk state, output buffers and half-built resources, none of which a sandbox has
  any business with, and all of which change as the engine does. It now gets four:

  ```ts
  runJs: ({ sandbox, ctx }) => {
    ctx.options; // the report options, with defaults filled in
    ctx.vars; // loop variables, as `$name` in snippets
    ctx.loops; // the FOR/IF constructs currently open
    ctx.jsSandbox; // the sandbox as the previous snippet left it
    // ...
  };
  ```

  Those four keep the names and the shapes they had, and are still live references
  to the engine's own state, so a sandbox reading any of them works unchanged. A
  sandbox reaching further in will no longer type-check — in TypeScript at the call
  site, in JavaScript not at all — which is the point: those fields were never
  meant to be part of the contract.

- f3ef93f: Make report generation substantially faster, and fix two sandbox bugs that fell
  out of the way it used to work.

  Every command used to get a brand new JS evaluation context: `vm.createContext`
  ran once per command, per loop iteration. Contextifying an object is by far the
  most expensive thing `vm` does, so on a template with loops it accounted for
  almost all of the generation time. Each document part now evaluates its snippets
  in one context, and compiled snippets are cached. A report with a 2000-iteration
  `FOR` and three insertions per row went from 784 ms to 35 ms.

  Two consequences of the old behaviour are fixed by this, both cases where a
  snippet could not see what an earlier snippet had done:

  - A function defined in one snippet closed over the context it was defined in,
    so calling it from a later snippet updated variables nobody could read again.
    `EXEC bump = () => (counter += 1)` followed by `EXEC bump()` now increments the
    `counter` that the rest of the template sees.
  - Values built in one snippet were made with that context's built-ins, so
    `items instanceof Array` answered `false` in the next snippet. It now answers
    `true`.

  Serialising the output tree also stopped concatenating buffers per node, which
  copied every byte once per level of nesting, and looking up a node's next
  sibling no longer scans the parent's children — quadratic on the tens of
  thousands of children a long document hangs off `w:body`. Together those cut a
  20 000-paragraph document from 204 ms to 157 ms.

  No change to the generated .docx: the whole fixture corpus renders byte for byte
  as before.

- f6673b5: Fix relationships generated for header and footer parts. `LINK` and `HTML`
  commands used in a header or footer registered their relationship in
  `word/_rels/document.xml.rels` instead of the part's own `.rels`, so Word could
  not resolve the `r:id` and refused to open the report. Two headers (or a header
  and the main document) using `HTML` also overwrote each other's chunk file,
  because both were named after the main document.

  Each part now writes its images, hyperlinks and HTML chunks into its own
  relationships, as images already did.

## 1.0.1

### Patch Changes

- 08f9cfa: Fix `ImageError` so that it is recognised by `instanceof`. `CommandExecutionError`
  reset the prototype of every instance to its own, which meant that errors thrown
  by `IMAGE` commands were reported as plain `CommandExecutionError`s and
  `err instanceof ImageError` was always `false`.
- 2c26b7f: Stop deleting table cells that only contain commands but are not part of a
  multi-cell construct. A cell holding a complete `FOR`…`END-FOR` or `IF`…`END-IF`
  (or just an `EXEC`) used to disappear from the report when it rendered to
  nothing — for instance a `FOR` loop over an empty array — which left the row
  with fewer cells and shifted the remaining ones into the wrong columns. Such a
  cell is now kept, empty. Cells whose loop spans several cells, as in the
  dynamic-columns pattern (`FOR` in one cell, `END-FOR` in another), are still
  deleted.

Releases from 1.0.0 onwards are managed with [changesets](https://github.com/changesets/changesets); everything below 4.15.0 is the history inherited from the upstream project.

## 1.0.0

- **Renamed**: the package is now published as `@deitum/docxtemplates`, starting at version 1.0.0. It is a fork of [`docx-templates`](https://github.com/guigrpa/docx-templates) v4.15.0; update your imports from `docx-templates` to `@deitum/docxtemplates`. The API is unchanged. Links to issues and PRs in the entries below refer to the upstream repository.
- Add `commandAliases` and `operatorAliases` options, so templates can use alternative names for the built-in commands (e.g. `ЕСЛИ` for `IF`) and for JS operators and keywords (e.g. `больше` for `>`, `ИЗ` for the `IN` of `FOR` loops). `listCommands` accepts the same aliases as a third argument.
- Add `ELSE-IF` and `ELSE` commands, so that `IF`…`END-IF` blocks can define alternative branches. Only the contents of the first branch whose condition is truthy are rendered; commands in the other branches are not evaluated.
- **Ship both ESM and CommonJS builds behind an `exports` map.** `import createReport from '@deitum/docxtemplates'` now yields the function itself under native Node ESM; previously the package was CommonJS-only, so the default import resolved to the module namespace object instead (the same class of problem as upstream issue [#405](https://github.com/guigrpa/docx-templates/issues/405)).
- **Build output moved from `lib/` to `dist/`.** The polyfilled browser bundle is now exposed as the `@deitum/docxtemplates/browser` subpath (`dist/browser.mjs`), and is what unpkg/jsDelivr serve by default. Deep imports of `lib/**` no longer work.
- Only `dist/` and the usual metadata files are published. The previous `.npmignore`-based setup was shipping IDE settings, `tsconfig.json` and the Rollup config to npm.
- Widened the types of the binary inputs (`template`, `IMAGE` data, `listCommands`) to `Uint8Array | ArrayBuffer | string`, matching what the implementation has always accepted at runtime.
- Requires Node.js 20 or later.

## 4.15.0 (2025-12-03)

- [#432](https://github.com/guigrpa/docx-templates/pull/432): add `indentXml`, `preserveSpace` and `compressionLevel` options to let users trade readability for smaller file size when generating reports.
- [#426](https://github.com/guigrpa/docx-templates/pull/426): allow `IMAGE` commands to emit empty Alt Text values instead of forcing the placeholder `"desc"`.
- [#368](https://github.com/guigrpa/docx-templates/pull/368): pass the evaluated command code to `errorHandler` callbacks so they can inspect what failed.
- Fix a minor typo in the README.

## 4.14.1 (2025-03-10)

- Issue [#405](https://github.com/guigrpa/docx-templates/issues/405): fix "The requested module 'docx-templates' does not provide an export named 'default'" error by reverting "Add `"type": "module"` to `package.json`.". Rename Rollup config file to `.mjs` extension instead, which fixes the original Rollup problem.

## 4.14.0 (2025-03-09)

- Add UnterminatedForLoopError to README by @davidjb in https://github.com/guigrpa/docx-templates/pull/372
- Fix: corrupted docx issue caused by duplicate extensions in ContentType.xml with different casing by @ACHP in https://github.com/guigrpa/docx-templates/pull/400
- Feat: improve table row and column deletion logic by @PleBea in https://github.com/guigrpa/docx-templates/pull/402
- Use `Buffer` instead of string concatenation for huge XML support by @AlexC-ux in https://github.com/guigrpa/docx-templates/pull/386
- Add `"type": "module"` to `package.json`.
- Various Dependabot dependency updates.

## 4.13.0 (2024-04-17)

- [MR 360](https://github.com/guigrpa/docx-templates/pull/360) Added `maximumWalkingDepth` option for supporting large documents.
- Updated dependencies.

## 4.12.0 (2024-04-01)

- [#15](https://github.com/guigrpa/docx-templates/issues/15) Generate columns for a table using `FOR` loop.

## 4.11.5 (2024-03-24)

- [#340](https://github.com/guigrpa/docx-templates/issues/340) Fix for infinite loop bug: don't allow nested IFs on same `w:p` or `w:tr` tag.
- [#356](https://github.com/guigrpa/docx-templates/issues/356) Simplify documentation of INS commands.
- [#355](https://github.com/guigrpa/docx-templates/issues/355) Retain original sandbox errors (from different JavaScript realms) without coercion.

## 4.11.4 (2024-01-12)

- Replace weak `Object` types of `runJs` arguments.
- Remove unnecessary use of `eval()` internally.
- [#341](https://github.com/guigrpa/docx-templates/issues/341) Add result to `ObjectCommandResultError`. When a `ObjectCommandResultError` is thrown, this change attaches the computed result to the error in case a custom error handler wants to use it for some reason. (thanks @emilong!)
- [#345](https://github.com/guigrpa/docx-templates/issues/345): Make types for template more liberal. What works with Buffer should work with ArrayBuffer, with the benefit that browsers don't need a `Buffer` polyfill.

## 4.11.3 (2023-08-08)

- ([PR #321](https://github.com/guigrpa/docx-templates/pull/321)) Fix `InvalidCommandError` referring to `'Unexpected END-IF outside of IF statement context:'` when the problem was actually an unexpected `END-FOR`. Thanks @davidjb
- Issue [#322](https://github.com/guigrpa/docx-templates/issues/322): Fix silent failure caused by unterminated for-loop in template, leading to a (partially) empty report. Throw new `UnterminatedForLoopError` when `FOR` loop is not properly terminated with an `END-FOR`.
- Remove unnecessary runtime dependency (`timm`).
- Upgrade `jszip` dependency to latest version.

## 4.11.2 (2023-07-14)

- Issue [#296](https://github.com/guigrpa/docx-templates/issues/296): Fix bug caused by Shapes having the same ID they are generated from a FOR loop. ([PR #315](https://github.com/guigrpa/docx-templates/pull/315)) Thanks @SuchiraD!
- Issue [#314](https://github.com/guigrpa/docx-templates/issues/314): Ensure all custom error types are exported.

## 4.11.1 (2023-04-04)

- ([PR #305](https://github.com/guigrpa/docx-templates/pull/305)) the `IncompleteConditionalStatementError` is now thrown when an 'IF' statement lacks a corresponding 'END-IF' command. Thanks @RoXuS !

## 4.11.0 (2023-03-02)

- [Issue #143](https://github.com/guigrpa/docx-templates/issues/143): Add optional `processLineBreaksAsNewText` toggle which provides an alternative way of inserting line breaks from commands into the docx XML. This should improve rendering of newlines in a few docx readers, like LibreOffice. ([PR #182](https://github.com/guigrpa/docx-templates/pull/182)). Thanks @khaled-iva-docs !
- Updated dependencies.

## 4.10.0 (2023-02-03)

- [Issue #194](https://github.com/guigrpa/docx-templates/issues/194): add ability to provide captions for images ([PR #286](https://github.com/guigrpa/docx-templates/pull/286)).
- Ensure XMLs are processed in a deterministic order (mainly relevant for `listCommands()`), see commit 8b2ba5526df78da675eaf59f88cb76035ffac5bd.
- Various minor code quality and typing improvements.
- Bumped dependencies.

## 4.9.2 (2022-04-04)

- [PR 266](https://github.com/guigrpa/docx-templates/pull/266) Fix types for Deno bundle (by @mathe42).

## 4.9.1 (2022-02-18)

- [Issue #259](https://github.com/guigrpa/docx-templates/issues/259) Fix issue that caused inserted images to be overwritten when `createReport()` was invoked a second time on the resulting template.

## 4.9.0 (2022-01-20)

- Updated dependencies.
- [PR 253](https://github.com/guigrpa/docx-templates/pull/253) Add support for Deno through the browser bundle. Thanks @mathe42!

## 4.8.2 (2021-09-28)

- [PR 233](https://github.com/guigrpa/docx-templates/pull/233) Prevent adding empty paragraph if cell contains altChunk. Thanks @pkozul!

## 4.8.1 (2021-09-28)

- [#239](https://github.com/guigrpa/docx-templates/issues/239) Fixed issue that prevented the `listCommands` function from detecting commands in the template's header and footer.

## 4.8.0 (2021-08-06)

- [#231](https://github.com/guigrpa/docx-templates/issues/231) The library now also comes with a pre-compiled and polyfilled browser build. See [documentation](https://github.com/guigrpa/docx-templates#polyfilled-browser-ready-bundle) in README. Thanks @mathe42!
- [PR 229](https://github.com/guigrpa/docx-templates/pull/229) Minor change to how filenames of HTML snippets are formatted in the final .docx file so the resulting documents work with picky parsers.

## 4.7.0 (2021-07-12)

- [#221](https://github.com/guigrpa/docx-templates/issues/221) New feature: user can now optionally specify image rotation when using IMAGE commands.
- [#218](https://github.com/guigrpa/docx-templates/issues/218) Fixed bug that caused redundant copies of images to be inserted into the docx file.
- [#133](https://github.com/guigrpa/docx-templates/issues/133) Fix for the INTERNAL ERROR thrown when using links inside for loops.
- [#222](https://github.com/guigrpa/docx-templates/issues/222) Fix for bug that caused HTML commands to produce corrupted docx files.

## 4.6.4 (2021-07-02)

- Fixed bug that caused IMAGE commands in the document body to be ignored when a shape or image was already present in the document's header or footer. ([#217](https://github.com/guigrpa/docx-templates/issues/217)).

## 4.6.3 (2021-06-05)

- Allow arrays as the result of INS commands again ([#214](https://github.com/guigrpa/docx-templates/issues/214)). Thanks @LexAckson for pointing this out.

## 4.6.2 (2021-06-03)

- Fix for issues [#190](https://github.com/guigrpa/docx-templates/issues/190) and [#144](https://github.com/guigrpa/docx-templates/issues/144). Image IDs in the rendered XML are now ensured to be globally unique to avoid warnings of file corruption in some popular editors (like MS Word).

## 4.6.1 (2021-06-01)

- Fix for issue [#213](https://github.com/guigrpa/docx-templates/issues/213): throw an error when user tries to iterate over a non-array in a template with a FOR loop. This used to create an infinite loop.
- Throw `ObjectCommandResultError` when the result of an `INS` command is an Object. This ensures you don't accidentally put `'[object Object]'` in your report.

## 4.6.0 (2021-03-27)

- Add support for `.docm` (macro-enabled) templates (issue [#195](https://github.com/guigrpa/docx-templates/issues/195)). Thanks @brockfanning!

## 4.5.4 (2021-03-05)

- Improve error messages.
- Export error types at the library level.
- Update dependencies.

## 4.5.3 (2020-12-18)

- Correctly export `getMetadata` function from library index module / entrypoint.

## 4.5.2 (2020-11-13)

- Corrected check for valid image data. ArrayBuffers are now also valid image data containers, as the type definitions suggest (issue [#166](https://github.com/guigrpa/docx-templates/issues/166)).

## 4.5.1 (2020-10-24)

- Enhancement: extensive validation of `IMAGE` command parameters before execution to prevent silent failures caused by user error, particularly in plain javascript and untyped settings. Related to issue [#158](https://github.com/guigrpa/docx-templates/issues/158).

## 4.5.0 (2020-09-16)

- Feature: added `fixSmartQuotes` flag (see [PR #152](https://github.com/guigrpa/docx-templates/pull/152)). Thanks @speedpro! MS Word usually autocorrects JS string literal quotes with unicode 'smart' quotes ('curly' quotes). E.g. 'aubergine' -> ‘aubergine’. This causes an error when evaluating commands containing these smart quotes, as they are not valid JavaScript. If you set `fixSmartQuotes` to 'true', these smart quotes will automatically get replaced with straight quotes (') before command evaluation. Defaults to false.

## 4.4.0 (2020-08-19)

- Feature: added `getMetadata` function to extract the metadata fields from a document, such as the number of pages or words (see [issue #94](https://github.com/guigrpa/docx-templates/issues/94)).
- Feature: user can now provide a custom `errorHandler` callback to handle any errors that may occur when executing commands from a template. The value returned by this callback will be inserted into the rendered document instead (see [issue #138](https://github.com/guigrpa/docx-templates/issues/138)).
- Restructured `CommandExecutionError` to make it contain the full Error original object that caused it to be thrown.

## 4.3.0 (2020-06-23)

- Feature: added `listCommands` function to find and list all commands in a document (see [issue #90](https://github.com/guigrpa/docx-templates/issues/90)).
- Minor refactoring.
- Updated jszip dependency.

## 4.2.0 (2020-06-15)

- Feature: added 'rejectNullish' setting. When set to `true`, this setting ensures `createReport` throws a `NullishCommandResultError` when the result of an INS, HTML, IMAGE, or LINK command is `null` or `undefined`. This is useful as nullish return values usually indicate a mistake in the template or the invoking code. Defaults to `false`.
- Enhancement: typed Errors to facilitate more fine-grained downstream error handling.

## 4.1.1 (2020-06-06)

- [PR #121](https://github.com/guigrpa/docx-templates/pull/121) Improved detection of built-in commands in templates to avoid confusion with javascript symbols.
- [#107](https://github.com/guigrpa/docx-templates/issues/107) Library now correctly recognizes user-defined commands with non-alphanumeric names (like Chinese characters).
- [#131](https://github.com/guigrpa/docx-templates/issues/131): .docx template files originating from Office365 or SharePoint can now be used (PR [#132](https://github.com/guigrpa/docx-templates/pull/121))

## 4.1.0 (2020-4-25)

- #112 Failing on the first error that is encountered while rendering a template is now optional behaviour (but still the default). Use `failFast: false` to collect all errors in a template before failing. This allows for less cumbersome interactive correction of typos or other mistakes in template commands.
- #33 SVGs can now be inserted into the templates directly, based on excellent work by @lwallent.
- #113 fixed a regression caused by relying on incomplete jsZip type definitions.
- #83 fixed a bug that occurred when links were used in FOR loops.
- Added docstrings (thanks @mathe42 !)

## 4.0.0 (2020-04-13)

- Removed Flow and switched entire codebase over to TypeScript. In the process a few minor soundness issues were fixed.

- **Breaking change** Removed dependency on Node filesystem APIs so the library no longer needs a separate node and browser entrypoint, simplifying maintenance and development. This has the following implications for the public API, justifying the version bump to 4.0.0:
  - You can no longer provide image data as a path, and need to provide an `ArrayBuffer` or base64-encoded string instead.

  - You can no longer provide a template as a filesystem path, and you'll need to read it into a Buffer first.

  - Removed `output: 'buffer'` argument. The output of `createReport` is now always a `Uint8Array`, unless the debug argument `_probe` is specified.

The README and examples have also been updated to reflect the above changes.

## 3.1.1 (2019-8-20)

- Avoid issue when a single paragraph contains `END-IF/FOR` for a previous loop and `IF/FOR` for a new one (#72).
- Fix hyperlink styles (#64).

## 3.1.0 (2019-8-20)

- Allow different left/right command delimiters, e.g. `cmdDelimiter: ['{', '}']` (#66, #70).
- Allow omission of the `INS` (or `=`) command (#70).

## 3.0.0 (2019-2-17)

- **Breaking change**: removed `replaceImages`, `replaceImagesBase64` options (deprecated since v2.4.0). Please use the `IMAGE` command instead.
- **Breaking change for users of the `vm2` sandbox**: replaced `vm2Sandbox` option (which caused headaches for users in the browser) with `runJs`, a custom hook for JS snippet execution. If you want to use vm2:

```js
import createReport from '@deitum/docxtemplates';
import { VM, VMScript } from 'vm2';

createReport({
  template: /* ... */,
  data: /* ... */,
  runJs: ({ sandbox }) => {
    const script = new VMScript(
      `
      __result__ = eval(__code__);
      `
    ).compile();
    const vm2 = new VM({ sandbox });
    vm2.run(script);
    const { VMError, Buffer, ...modifiedSandbox } = vm2._context;
    const result = modifiedSandbox.__result__;
    return { modifiedSandbox, result };
  }
})
```

## 2.10.0 (2019-2-16)

- Let alternate text be specified for images (@emilong, #57).

## 2.9.1 (2019-1-3)

## 2.9.0 (2018-11-30)

## 2.9.0-rc.1 (2018-11-22)

## 2.9.0-rc.0 (2018-11-19)

- Fix race condition in which a file was generated and was later used by another section of the processor (added cache in zip module) (should solve #44).

## 2.8.0 (2018-11-19)

- Accept Buffer in `template` and `'buffer'` in `output`.

## 2.7.3 (2018-10-19)

- Support `null` as output from a JS snippet in Word (#39).

## 2.7.2 (2018-9-21)

## 2.7.1 (2018-9-20)

- `IMAGE`: add BMP support (#34).

## 2.7.0 (2018-9-20)

- Add `HTML` command (!!!) (@vdechef, #32).
- Fix browser examples by shimming `vm2` (@vdechef, #35).

## 2.6.0 (2018-7-16)

- Add `LINK` command (!!!) (#20).

## 2.5.2 (2018-7-15)

- Bugfix: fix multiline query extraction (#21).
- Bugfix: correctly escape output attributes to avoid issues like #24 (watermask).

## 2.5.1 (2018-7-15)

- Bugfix: avoid messing up of images inserted in the document body with those inserted in the header (#25).

## 2.5.0 (2018-7-14)

- Add `vm2Sandbox` option for higher security in JS execution (@nheisterkamp, #26).

## 2.4.1 (2018-5-5)

- Support `IMAGE` command in headers, footers, etc. (#19).

## 2.4.0 (2018-2-7)

- Add `IMAGE` command (!!!).
- Made it a monorepo: main package + examples.
- **Deprecates** `replaceImages` and `replaceImagesBase64` options (please use the `IMAGE` command).

## 2.3.2 (2018-1-29)

- Compress generated reports to reduce size (@vdechef, #13).

## 2.3.1 (2018-1-19)

- Add **browser support** (@vdechef, #10)
- Add `IF`/`END-IF`

## 2.2.2 (Jul. 14, 2017)

- Bugfix: Remove `babel-polyfill` dependency, replace by the lightweight `babel-runtime` + `babel-plugin-transform-runtime` (#7)

## 2.2.0, 2.2.1 (Jul. 11, 2017)

- Add `replaceImages` option (including base64 support via `replaceImagesBase64` option) [based on #5]

## 2.1.1 (Jan. 25, 2017)

- Fix a case in which the tool hangs indefinitely when a query is expected and not found.

## 2.1.0 (Jan. 24, 2017)

- [M] Add support for commands in headers, footers and elsewhere

## 2.0.0 (Jan. 6, 2017)

- **Breaking changes:**
  - `SHORTHAND` has been renamed `ALIAS`
  - Alias resolution syntax has changed: `+++[name]+++` is no longer supported; use `+++*name+++` instead (for coherence with other commands)
- **Non-breaking:**
  - [M] Add support for **JS code** in `INS`, `VAR` and `FOR`
  - [M] Add `EXEC` command (no output)
  - [M] Add shorthand notation: `=` for `INS`, `!` for `EXEC`, `*` shorthand for alias resolution
  - [M] Improve robustness:
    - Much more robust internal algorithm
    - Now allows command delimiters to be split across multiple `w:t` elements+
    - Better handling of spaces in commands
    - Better handling of spaces in text with interspersed commands
  - [M] Process **line breaks in input strings** correctly, producing `<w:br/>` tags (can be disabled)
  - [M] Allow insertion of **literal XML** (with configurable delimiter, `||` by default)
  - [m] Allow customisation of the command delimiter
  - [M] Allow **loops in a single paragraph**
  - [m] Remove archive.bulk() deprecation warning

## 1.0.1, 1.0.2 (Dec. 15, 2016)

- [M] Add docs

## 1.0.0 (Dec. 15, 2016)

- [M] First public release
