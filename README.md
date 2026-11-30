# @deitum/docxtemplates

[![npm version](https://img.shields.io/npm/v/@deitum/docxtemplates.svg)](https://www.npmjs.com/package/@deitum/docxtemplates)
[![CI](https://github.com/deitum/docxtemplates/actions/workflows/ci.yml/badge.svg)](https://github.com/deitum/docxtemplates/actions/workflows/ci.yml)
[![license](https://img.shields.io/npm/l/@deitum/docxtemplates.svg)](./LICENSE)

## Why?

- **Write documents naturally using Word**, just adding some commands where needed for dynamic contents
- **Express your data needs (queries) in the template itself** (`QUERY` command), in whatever query language you want (e.g. in GraphQL). This is similar to _the Relay way™_: in [Relay](https://facebook.github.io/relay/), data requirements are declared alongside the React components that need the data
- **Execute JavaScript snippets** (`EXEC` command, or `!` for short)
- **Insert the result of JavaScript snippets** in your document (`INS`, `=` or just _nothing_)
- **Embed images, hyperlinks and even HTML dynamically** (`IMAGE`, `LINK`, `HTML`). Dynamic images can be great for on-the-fly QR codes, downloading photos straight to your reports, charts… even maps!
- Add **loops** with `FOR`/`END-FOR` commands, with support for table rows, nested loops, and JavaScript processing of elements (filter, sort, etc)
- Include contents **conditionally**, `IF` a certain JavaScript expression is truthy, with support for alternative branches (`ELSE-IF`, `ELSE`)
- Define custom **aliases** for some commands (`ALIAS`) — useful for writing table templates!
- Run all JavaScript in a **separate Node VM** or a user-provided sandbox.
- Include **literal XML**
- Written in TypeScript, so ships with type definitions.
- Plenty of **examples** in this repo (with Node, Webpack and plain browser scripts)
- Supports `.docm` templates in addition to regular `.docx` files.

Contributions are welcome!

# Table of contents

- [Installation](#installation)
- [Node usage](#node-usage)
- [Deno usage](#deno-usage)
- [Browser usage](#browser-usage)
  - [Polyfilled browser-ready bundle](#polyfilled-browser-ready-bundle)
  - [Browser template compatibility caveat](#browser-template-compatibility-caveat)
  - [Running within a Web Worker](#running-within-a-web-worker)
- [Writing templates](#writing-templates)
  - [Authoring templates with Claude Code](#authoring-templates-with-claude-code)
  - [Custom command delimiters](#custom-command-delimiters)
  - [Supported commands](#supported-commands)
    - [`QUERY`](#query)
    - [`INS` (`=`, or nothing at all)](#ins--or-nothing-at-all)
    - [`EXEC` (`!`)](#exec-)
    - [`IMAGE`](#image)
    - [`LINK`](#link)
    - [`HTML`](#html)
    - [`FOR` and `END-FOR`](#for-and-end-for)
    - [`IF`, `ELSE-IF`, `ELSE` and `END-IF`](#if-else-if-else-and-end-if)
    - [`ALIAS` (and alias resolution with `*`)](#alias-and-alias-resolution-with-)
  - [Localizing commands and operators](#localizing-commands-and-operators)
  - [Inserting literal XML](#inserting-literal-xml)
- [Error handling](#error-handling)
  - [Error types](#error-types)
  - [Custom error handler](#custom-error-handler)
- [Inspecting templates](#inspecting-templates)
- [Performance & security](#performance--security)
- [Similar projects](#similar-projects)
- [License (MIT)](#license-mit)

# Installation

```
$ npm install @deitum/docxtemplates
```

...or using yarn or pnpm:

```
$ yarn add @deitum/docxtemplates
$ pnpm add @deitum/docxtemplates
```

Requires Node.js 20 or later. The package ships both ESM and CommonJS builds along with TypeScript declarations, so all of these work:

```js
import createReport from '@deitum/docxtemplates'; // ESM, default export
import { createReport } from '@deitum/docxtemplates'; // ESM, named export
const { createReport } = require('@deitum/docxtemplates'); // CommonJS
```

There is also a pre-polyfilled, browser-ready build under the `@deitum/docxtemplates/browser` subpath — see [Browser usage](#browser-usage).

# Node usage

Here is a simple example, with report data injected directly as an object:

```js
import createReport from '@deitum/docxtemplates';
import fs from 'fs';

const template = fs.readFileSync('myTemplate.docx');

const buffer = await createReport({
  template,
  data: {
    name: 'John',
    surname: 'Appleseed',
  },
});

fs.writeFileSync('report.docx', buffer);
```

You can also **provide a sync or Promise-returning callback function (query resolver)** instead of a `data` object:

```js
const report = await createReport({
  template,
  data: query => graphqlServer.execute(query),
});
```

Your resolver callback will receive the query embedded in the template (in a `QUERY` command) as an argument.

Other options (with defaults):

```js
const report = await createReport({
  // ...
  additionalJsContext: {
    // all of these will be available to JS snippets in your template commands (see below)
    foo: 'bar',
    qrCode: async url => {
      /* build QR and return image data */
    },
  },
  cmdDelimiter: '+++',
    /* default for backwards compatibility; but even better: ['{', '}'] */
  literalXmlDelimiter: '||',
  processLineBreaks: true,
  noSandbox: false,

  /**
   * Whether to fail on the first error encountered in the template. Defaults to true. Can be used to collect all errors in a template (e.g. misspelled commands) before failing.
   */
  failFast: true,

  /**
   * When set to `true`, this setting ensures createReport throws an error when the result of an INS, HTML, IMAGE, or LINK command turns out to be null or undefined,
   * as this usually indicates a mistake in the template or the invoking code (defaults to `false`).
   */
  rejectNullish: false,

  /**
   * MS Word usually autocorrects JS string literal quotes with unicode 'smart' quotes ('curly' quotes). E.g. 'aubergine' -> ‘aubergine’.
   * This causes an error when evaluating commands containing these smart quotes, as they are not valid JavaScript.
   * If you set fixSmartQuotes to 'true', these smart quotes will automatically get replaced with straight quotes (') before command evaluation.
   * Defaults to false.
   */
  fixSmartQuotes: false,

  /**
   * Maximum loop iterations allowed when walking through the template.
   * You can increase this to generate reports with large amount of FOR loop elements.
   * Tip: You can disable infinite loop protection by using the `Infinity` constant.
   * This may be useful if you implement a process timeout instead.
   * (Default: 1,000,000)
   */
  maximumWalkingDepth: 1_000_000,
  /**
   * Whether to indent the generated XML to make it more human-readable.
   * Tip: Set this to true if you want to inspect the generated XML or if you want to use a diff tool to compare the generated docx file with another one.
   * Leaving this option to false will result in a smaller file size.
   * (Default: false)
   */
  indentXml?: boolean;
  /**
   * Whether to preserve whitespace in the generated XML.*
   * Tip: Set this to true if your template contains significant whitespace that you want to preserve in the output document.
   * Leaving this option to false will result in a smaller file size.
   * (Default: false)
   */
  preserveSpace?: boolean;
  /**
   * Compression level for the generated docx file.
   * Integer between 0 (no compression, fastest) and 9 (maximum compression, slowest).
   * (Default: 1)
   */
  compressionLevel?: number;

  /**
   * Alternative names for the built-in commands, so templates can be written in
   * the template author's own language. See "Localizing commands and operators".
   */
  commandAliases: { ЕСЛИ: 'IF', 'КОНЕЦ ЕСЛИ': 'END-IF' },

  /**
   * Alternative names for the operators/keywords used inside command expressions.
   * See "Localizing commands and operators".
   */
  operatorAliases: { больше: '>', 'больше или равно': '>=' },

  /**
   * Rewrites the JavaScript of a command before it is evaluated.
   * See "Rewriting the code of commands".
   */
  transformCode: code => code,
});
```

Check out the [Node examples folder](https://github.com/deitum/docxtemplates/tree/master/examples/example-node).

# Deno usage

You can use @deitum/docxtemplates in Deno! Just follow the Browser guide and import the polyfilled bundle, for example from unpkg:

```ts
// @deno-types="https://unpkg.com/@deitum/docxtemplates/dist/browser.d.mts"
import { createReport } from 'https://unpkg.com/@deitum/docxtemplates/dist/browser.mjs';
```

> Note that you have to set `noSandbox: true` or bring your own sandbox with the `runJs` option.

# Browser usage

You can use @deitum/docxtemplates in the browser (yay!). Just as when using it in Node, you need to provide the template contents as a `Buffer`-like object.

For example when the template is on your server you can get it with something like:

```js
const template = await fetch('./template.docx').then(res => res.arrayBuffer());
```

Or if the user provides the template you can get a `File` object with:

```html
<input type="file" />
```

Then read this file in an ArrayBuffer, feed it to @deitum/docxtemplates, and download the result:

```js
import createReport from '@deitum/docxtemplates';

const onTemplateChosen = async () => {
  const template = await readFileIntoArrayBuffer(myFile);
  const report = await createReport({
    template,
    data: { name: 'John', surname: 'Appleseed' },
  });
  saveDataToFile(
    report,
    'report.docx',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  );
};

// Load the user-provided file into an ArrayBuffer
const readFileIntoArrayBuffer = fd =>
  new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = reject;
    reader.onload = () => {
      resolve(reader.result);
    };
    reader.readAsArrayBuffer(fd);
  });
```

You can find an example implementation of `saveDataToFile()` [in the Webpack example](https://github.com/deitum/docxtemplates/blob/master/examples/example-webpack/client/index.js).

Check out the examples [using Webpack](https://github.com/deitum/docxtemplates/tree/master/examples/example-webpack) and [plain browser scripts](https://github.com/deitum/docxtemplates/tree/master/examples/example-browser), or use the pre-polyfilled bundle directly as discussed below.

## Polyfilled browser-ready bundle

As this library depends on the internal NodeJS module `vm` and the `Buffer` global, your build tools have to polyfill these when using the library in the browser. We provide a browser build which includes the required polyfills, exposed as the `browser` subpath:

```js
import { createReport } from '@deitum/docxtemplates/browser';
```

Its file size is about 200K uncompressed, or roughly 60K / 50K with gzip / brotli compression. It is an ES module; bundle it with your app, host `dist/browser.mjs` yourself, or import it straight from a CDN:

```ts
import { createReport } from 'https://unpkg.com/@deitum/docxtemplates/dist/browser.mjs';
```

this is good for testing or prototyping but you should keep in mind that `browser.mjs` is `es2017` code which is supported by only 95% of users. If you have to support IE or old browser versions, you are better off compiling it to your target. Also see the support table for `es2017` [here](https://caniuse.com/sr_es8).

## Browser template compatibility caveat

Note that the JavaScript code in your .docx template will be run as-is by the browser. Transpilers like Babel can't see this code, and won't be able to polyfill it. This means that the JS code in your template needs to be compatible with the browsers you are targeting. In other words: don't use fancy modern syntax and functions in your template if you want older browsers, like IE11, to be able to render it.

## Running within a Web Worker

Note that you need to disable the sandbox mode using the `noSandbox: true` option to be able to run `createReport` from within a web worker. This is because the default sandbox mode browser polyfills require access to the `iframe` API, which is not available from a web worker context. Make sure you are aware of the security implications of disabling the sandbox.

# Writing templates

You can find several template examples in this repo:

- [SWAPI](https://github.com/deitum/docxtemplates/tree/master/examples/example-node), a good example of what you can achieve embedding a template (GraphQL in this case) in your report, including a simple script for report generation. Uses the freak-ish online [Star Wars GraphQL API](https://github.com/graphql/swapi-graphql).
- [Dynamic images](https://github.com/deitum/docxtemplates/tree/master/examples/example-node): with examples of images that are dynamically downloaded or created. Check out the _images-many-tiles_ example for a taste of this powerful feature.
- Browser-based examples [using Webpack](https://github.com/deitum/docxtemplates/tree/master/examples/example-webpack) and [plain browser scripts](https://github.com/deitum/docxtemplates/tree/master/examples/example-browser).

## Authoring templates with Claude Code

Writing a template by hand means opening Word, retyping commands and hoping they
render. This repo ships a [Claude Code](https://claude.com/claude-code) skill
that does it from filled-out documents instead: give it two signed contracts, or
one contract plus the data behind it, and it works out what varies, writes the
template, and — because the skill lives inside the render engine — renders it
with sample data to prove it works.

```
/plugin marketplace add deitum/docxtemplates
/plugin install docx-template@deitum
```

Then `/docx-template path/to/document.docx`. The skill lives in
[`skills/docx-template/`](./skills/docx-template) and works in any project, not
just this one.

## Custom command delimiters

You can use different **left/right command delimiters** by passing an array to `cmdDelimiter`:

```js
const report = await createReport({
  // ...
  cmdDelimiter: ['{', '}'],
});
```

This allows much cleaner-looking templates!

Then you can add commands and JS snippets in your template like this: `{foo}`, `{project.name}` `{QUERY ...}`, `{FOR ...}`.

When choosing a delimiter, take care not to introduce conflicts with JS syntax, especially if you are planning to use larger JS code snippets in your templates. For example, with `['{', '}']` you may run into conflicts as the brackets in your JS code may be mistaken for command delimiters. As an alternative, consider using multi-character delimiters, like `{#` and `#}` (see upstream issue [#102](https://github.com/guigrpa/docx-templates/issues/102)).

## Supported commands

Currently supported commands are defined below.

### Insert data with the `INS` command ( or using `=`, or nothing at all)

Inserts the result of a given JavaScript snippet as follows.

Using code like this:

```js
const report = await createReport({
  template,
  data: { name: 'John', surname: 'Appleseed' },
  cmdDelimiter: ['+++', '+++'],
});
```

And a template like this:

```
+++name+++ +++surname+++
```

Will produce a result docx file that looks like this:

```
John Appleseed
```

Alternatively, you can use the more explicit `INS` (insert) command syntax.

```
+++INS name+++ +++INS surname+++
```

Note that the last evaluated expression is inserted into the document, so you can include more complex code if you wish:

```
+++INS
const a = Math.random();
const b = Math.round((a - 0.5) * 20);
`A number between -10 and 10: ${b}.`
+++
```

You can also use `=` as shorthand notation instead of `INS`:

```
+++= name+++ +++= surname+++
```

Even shorter (and with custom `cmdDelimiter: ['{', '}']`):

```
{name} {surname}
```

You can also access functions in the `additionalJsContext` parameter to `createReport()`, which may even return a Promise. The resolved value of the Promise will be inserted in the document.

Use JavaScript's ternary operator to implement an _if-else_ structure:

```
+++= $details.year != null ? `(${$details.year})` : ''+++
```

### `QUERY`

You can use GraphQL, SQL, whatever you want: the query will be passed unchanged to your `data` query resolver.

```
+++QUERY
query getData($projectId: Int!) {
  project(id: $projectId) {
    name
    details { year }
    people(sortedBy: "name") { name }
  }
}
+++
```

For the following sections (except where noted), we assume the following dataset:

```js
const data = {
  project: {
    name: '@deitum/docxtemplates',
    details: { year: '2016' },
    people: [
      { name: 'John', since: 2015 },
      { name: 'Robert', since: 2010 },
    ],
  },
};
```

### `EXEC` (`!`)

Executes a given JavaScript snippet, just like `INS` or `=`, but doesn't insert anything in the document. You can use `EXEC`, for example, to define functions or constants before using them elsewhere in your template.

```
+++EXEC
myFun = () => Math.random();
MY_CONSTANT = 3;
+++

+++! ANOTHER_CONSTANT = 5; +++
```

Usage elsewhere will then look like

```
+++= MY_CONSTANT +++
+++= ANOTHER_CONSTANT +++
+++= myFun() +++
```

**A note on scoping:**

When disabling sandbox mode (noSandbox: true), the scoping behaviour is slightly different. Disabling the sandbox will execute each EXEC snippet's code in a `with(this){...}` context, where this is the 'context' object. This 'context' object is re-used between the code snippets of your template. The critical difference outside of sandbox mode is that you are not declaring functions and variables in the global scope by default. The only way to assign to the global scope is to assign declarations as properties of the context object. This is simplified by the `with(context){}` wrapper: all global declarations are actually added as properties to this context object. Locally scoped declarations are not. _The above examples should work in both `noSandbox: true` and `noSandbox: false`.

This example declares the test function in the context object, making it callable from another snippet.

```js
test = () => {};
```

While the below example only declares test in the local scope of the snippet, meaning it gets garbage collected after the snippet has executed.

```js
function test() {}
```

### `IMAGE`

Includes an image with the data resulting from evaluating a JavaScript snippet:

```
+++IMAGE qrCode(project.url)+++
```

In this case, we use a function from `additionalJsContext` object passed to `createReport()` that looks like this:

```js
  additionalJsContext: {
    qrCode: url => {
      const dataUrl = createQrImage(url, { size: 500 });
      const data = dataUrl.slice('data:image/gif;base64,'.length);
      return { width: 6, height: 6, data, extension: '.gif' };
    },
  }
```

The JS snippet must return an _image object_ or a Promise of an _image object_, containing:

- `width`: desired width of the image on the page _in cm_. Note that the aspect ratio should match that of the input image to avoid stretching.
- `height` desired height of the image on the page _in cm_.
- `data`: either an ArrayBuffer or a base64 string with the image data
- `extension`: one of `'.png'`, `'.gif'`, `'.jpg'`, `'.jpeg'`, `'.svg'`.
- `thumbnail` _[optional]_: when injecting an SVG image, a fallback non-SVG (png/jpg/gif, etc.) image can be provided. This thumbnail is used when SVG images are not supported (e.g. older versions of Word) or when the document is previewed by e.g. Windows Explorer. See usage example below.
- `alt` _[optional]_: optional alt text.
- `rotation` _[optional]_: optional rotation in degrees, with positive angles moving clockwise.
- `caption` _[optional]_: optional caption displayed below the image

In the .docx template:

```
+++IMAGE injectSvg()+++
```

Note that you can center the image by centering the IMAGE command in the template.

In the `createReport` call:

```js
additionalJsContext: {
  injectSvg: () => {
    const svg_data = Buffer.from(
      `<svg  xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink">
                                  <rect x="10" y="10" height="100" width="100" style="stroke:#ff0000; fill: #0000ff"/>
                                </svg>`,
      'utf-8'
    );

    // Providing a thumbnail is technically optional, as newer versions of Word will just ignore it.
    const thumbnail = {
      data: fs.readFileSync('sample.png'),
      extension: '.png',
    };
    return {
      width: 6,
      height: 6,
      data: svg_data,
      extension: '.svg',
      thumbnail,
    };
  };
}
```

### `LINK`

Includes a hyperlink with the data resulting from evaluating a JavaScript snippet:

```
+++LINK ({ url: project.url, label: project.name })+++
```

If the `label` is not specified, the URL is used as a label.

### `HTML`

Takes the HTML resulting from evaluating a JavaScript snippet and converts it to Word contents.

**Important:** This uses [altchunk](https://blogs.msdn.microsoft.com/ericwhite/2008/10/26/how-to-use-altchunk-for-document-assembly/), which is only supported in Microsoft Word, and not in e.g. LibreOffice or Google Docs.

```
+++HTML `
<meta charset="UTF-8">
<body>
  <h1>${film.title}</h1>
  <h3>${film.releaseDate.slice(0, 4)}</h3>
  <p>
    <strong style="color: red;">This paragraph should be red and strong</strong>
  </p>
</body>
`+++
```

### `FOR` and `END-FOR`

Loop over a group of elements (resulting from the evaluation of a JavaScript expression):

```
+++FOR person IN project.people+++
+++INS $person.name+++ (since +++INS $person.since+++)
+++END-FOR person+++
```

Note that inside the loop, the variable relative to the current element being processed must be prefixed with `$`.

It is possible to get the current element index of the inner-most loop with the variable `$idx`, starting from `0`. For example:

```
+++FOR company IN companies+++
Company (+++$idx+++): +++INS $company.name+++
Executives:
+++FOR executive IN $company.executives+++
-	+++$idx+++ +++$executive+++
+++END-FOR executive+++
+++END-FOR company+++
```

Since JavaScript expressions are supported, you can for example filter the loop domain:

```
+++FOR person IN project.people.filter(person => person.since > 2013)+++
...
```

`FOR` loops also work over table rows:

```
----------------------------------------------------------
| Name                         | Since                   |
----------------------------------------------------------
| +++FOR person IN             |                         |
| project.people+++            |                         |
----------------------------------------------------------
| +++INS $person.name+++       | +++INS $person.since+++ |
----------------------------------------------------------
| +++END-FOR person+++         |                         |
----------------------------------------------------------
```

And let you dynamically generate columns:

```
+-------------------------------+--------------------+------------------------+
| +++ FOR row IN rows+++        |                    |                        |
+===============================+====================+========================+
| +++ FOR column IN columns +++ | +++INS $row+++     | +++ END-FOR column +++ |
|                               |                    |                        |
|                               | Some cell content  |                        |
|                               |                    |                        |
|                               | +++INS $column+++  |                        |
+-------------------------------+--------------------+------------------------+
| +++ END-FOR row+++            |                    |                        |
+-------------------------------+--------------------+------------------------+
```

The cells holding the `FOR` and `END-FOR` commands above are deleted, which is what
makes the generated columns line up. This only happens to cells whose loop (or `IF`
construct) spans several cells: a cell containing a complete `FOR`…`END-FOR` (or
`IF`…`END-IF`) is kept, even when it renders to nothing, so that the other cells of
the row stay in their columns. A row all of whose cells are deleted is deleted with
them, since Word reports a document holding a row with no cells as damaged, and so is a table left
with no rows.

A command does not need a paragraph of its own. What precedes the opening command of a loop (or an
`IF` block) that spans paragraphs, rows or cells is rendered once, before it, however many times the
loop repeats, and even when it repeats zero times. What follows the opening command is the beginning
of the loop: the first item renders into the same paragraph, and every other one into a copy of it,
with the same formatting. So, with `items` being `['a', 'b']`:

```
Items: +++FOR item IN items+++(+++$item+++)
+++END-FOR item+++
```

renders `Items: (a)`, then `(b)`, and just `Items: ` when `items` is empty.

The same goes for a loop over table rows whose `FOR` is not in the first cell of its row: the cells
ahead of it render once, in the row of the first item, and the rows of the other items have empty
cells in their place, so that what follows the `FOR` stays in its column. Put the `FOR` in the first
cell, or in a row of its own as above, to repeat the whole row.

Finally, you can nest loops (this example assumes a different data set):

```
+++FOR company IN companies+++
+++INS $company.name+++
+++FOR person IN $company.people+++
* +++INS $person.firstName+++
+++FOR project IN $person.projects+++
    - +++INS $project.name+++
+++END-FOR project+++
+++END-FOR person+++

+++END-FOR company+++
```

### `IF`, `ELSE-IF`, `ELSE` and `END-IF`

Include contents conditionally (depending on the evaluation of a JavaScript expression):

```
+++IF person.name === 'Guillermo'+++
+++= person.fullName +++
+++END-IF+++
```

Alternative branches can be added with `ELSE-IF` (which takes a JavaScript expression, just like `IF`)
and `ELSE` (which takes no expression). Only the contents of the first branch whose expression is
truthy are included in the document; if none of them is truthy, the contents of the `ELSE` branch
(if there is one) are included instead:

```
+++IF person.age >= 65+++
Senior
+++ELSE-IF person.age >= 18+++
Adult
+++ELSE-IF person.age >= 3+++
Child
+++ELSE+++
Toddler
+++END-IF+++
```

A few notes on `ELSE-IF`/`ELSE`:

- You can add as many `ELSE-IF` branches as you want, but at most one `ELSE`, and it must be the last branch.
- The expressions of the branches following the selected one are not evaluated at all, and neither are the commands they contain.
- An `ELSE-IF`/`ELSE` command outside of an `IF`…`END-IF` block raises an `InvalidCommandError`.

Similarly to the `FOR` command, it also works over table rows. You can also nest `IF` commands
and mix & match `IF` and `FOR` commands. In fact, for the technically inclined: the `IF` command
is implemented as a `FOR` command with 1 or 0 iterations, depending on the expression value.

A complete `IF`…`END-IF` block, including its `ELSE-IF`/`ELSE` branches, can also live inside a
single paragraph or table cell:

```
Status: +++IF ok+++fine+++ELSE+++not so fine+++END-IF+++
```

Blocks can be nested within one paragraph or table row as well, with one restriction on where the
inner block ends: inside the largest element (paragraph, table cell or row) that holds its own `IF`
but not the outer one. Closing it in the paragraph it starts in
is always fine, as is closing it in the same table cell when it starts in a paragraph of its own:

```
+----------------------------------------------------------------------------+
| +++IF company.type === 'LLC'+++                                            |
| +++company.name+++                                                         |
| Represented by: +++IF signer.byProxy+++proxy+++ELSE+++director+++END-IF+++ |
| +++END-IF+++                                                               |
+----------------------------------------------------------------------------+
```

An inner block that ends further away — in another cell while the outer `IF` is in the same cell,
say, or in another paragraph while the outer `IF` is in the same paragraph — is rejected with an
`InvalidCommandError`. So is any `IF` nested within one paragraph or row of a template that uses
`*shorthands` (see `ALIAS` below): a shorthand might stand for an `END-IF`, and then it cannot be
told where the blocks end.

### `ALIAS` (and alias resolution with `*`)

Define a name for a complete command (especially useful for formatting tables):

```
+++ALIAS name INS $person.name+++
+++ALIAS since INS $person.since+++

----------------------------------------------------------
| Name                         | Since                   |
----------------------------------------------------------
| +++FOR person IN             |                         |
| project.people+++            |                         |
----------------------------------------------------------
| +++*name+++                  | +++*since+++            |
----------------------------------------------------------
| +++END-FOR person+++         |                         |
----------------------------------------------------------
```

## Localizing commands and operators

Command names and JS operators can be given alternative names, so that people who
write the templates can use words from their own language instead of `IF`, `>=`,
`&&`, and so on. Two options control this:

- `commandAliases` maps an alias to one of the built-in commands (`QUERY`, `ALIAS`,
  `FOR`, `END-FOR`, `IF`, `ELSE-IF`, `ELSE`, `END-IF`, `INS`, `EXEC`, `IMAGE`,
  `LINK`, `HTML`). It is applied to the **command name**, i.e. the first word(s) of
  a command.
- `operatorAliases` maps an alias to the JS snippet that replaces it. It is applied
  to the **expression** of the commands that take one (`FOR`, `IF`, `ELSE-IF`,
  `INS`, `EXEC`, `IMAGE`, `LINK` and `HTML`), which also makes it the place to
  rename the `IN` keyword of `FOR` loops.

Aliases may consist of several words, are matched case-insensitively, and are only
matched as whole words. When several aliases match at the same place, the longest
one wins, so `больше или равно` is not mistaken for `больше`. Operator aliases are
never substituted inside string literals.

Given this template:

```
+++ЕСЛИ значение больше или равно 10+++
Большое значение
+++ИНАЧЕ ЕСЛИ значение больше 5+++
Среднее значение
+++ИНАЧЕ+++
Маленькое значение
+++КОНЕЦ ЕСЛИ+++

+++ДЛЯ товар ИЗ товары+++
+++$товар.название+++
+++КОНЕЦ ДЛЯ товар+++
```

…the report is created like this:

```js
const report = await createReport({
  template,
  data: { значение: 42, товары: [{ название: 'Стол' }] },
  commandAliases: {
    ЕСЛИ: 'IF',
    'ИНАЧЕ ЕСЛИ': 'ELSE-IF',
    ИНАЧЕ: 'ELSE',
    'КОНЕЦ ЕСЛИ': 'END-IF',
    ДЛЯ: 'FOR',
    'КОНЕЦ ДЛЯ': 'END-FOR',
  },
  operatorAliases: {
    'больше или равно': '>=',
    'меньше или равно': '<=',
    'не равно': '!==',
    больше: '>',
    меньше: '<',
    равно: '===',
    и: '&&',
    или: '||',
    ИЗ: 'IN',
  },
});
```

Operator aliases work in any command, so a bare comparison also does the trick:

```
+++значение1 больше значение2+++
```

`listCommands` accepts the same aliases as a third argument, so that it reports
built-in command names for templates that use aliases:

```js
const commands = await listCommands(template, undefined, {
  commandAliases,
  operatorAliases,
});
```

## Rewriting the code of commands

`transformCode` receives the JavaScript of every command that runs some — the
expression of `INS`, `IF`, `ELSE-IF`, `FOR`, `IMAGE`, `LINK` and `HTML`, and the
code of `EXEC` — and returns the code to run instead. It sees that code once
`fixSmartQuotes` and `operatorAliases` have been applied, and it applies whatever
the sandbox, `runJs` and `noSandbox` included.

It is the place for what no other option covers. JavaScript compares
`'01.02.2024' > '15.01.2024'` as strings, for instance, which gets dates in the
`dd.mm.yyyy` format wrong; routing every comparison through a helper fixes that
without touching the templates:

```js
const report = await createReport({
  template,
  data,
  // `a > b` → `compare(a, '>', b)`, typically done with a JS parser such as acorn
  transformCode: code => rewriteComparisons(code),
  additionalJsContext: {
    // compares two dd.mm.yyyy strings as dates, anything else as JS would
    compare: (a, operator, b) => {
      /* ... */
    },
  },
});
```

The transform must be a pure function of its argument: its result is reused
whenever the same code is evaluated again within a document part, e.g. on every
iteration of a loop. Errors, and the code `errorHandler` receives, still quote the
command as the template has it, and `listCommands` is not affected.

## Inserting literal XML

You can also directly insert Office Open XML markup into the document using the `literalXmlDelimiter`, which is by default set to `||`.

E.g. if you have a template like this:

```
+++INS text+++
```

```js
await createReport({
  template,
  data: { text: 'foo||<w:br/>||bar' },
}
```

See http://officeopenxml.com/anatomyofOOXML.php for a good reference of the internal XML structure of a docx file.

# Error handling

By default, the Promise returned by `createReport` will reject with an error immediately when a problem is encountered in the template, such as a bad command (i.e. it 'fails fast'). In some cases, however, you may want to collect all errors that may exist in the template before failing. For example, this is useful when you are letting your users create templates interactively. You can disable fast-failing by providing the `failFast: false` parameter as shown below. This will make `createReport` reject with an array of errors instead of a single error so you can get a more complete picture of what is wrong with the template.

```typescript
try {
  const report = await createReport({
    template,
    data: {
      name: 'John',
      surname: 'Appleseed',
    },
    failFast: false,
  });
} catch (errors) {
  if (Array.isArray(errors)) {
    // An array of errors likely caused by bad commands in the template.
    console.log(errors);
  } else {
    // Not an array of template errors, indicating something more serious.
    throw errors;
  }
}
```

## Error types

The library exposes the following error types. See the `errors.ts` module for details.

```
NullishCommandResultError // thrown when rejectNullish is set to true and a command returns null or undefined
ObjectCommandResultError // thrown when the result of an `INS` command is an Object. This ensures you don't accidentally put `'[object Object]'` in your report.
CommandSyntaxError
InvalidCommandError
InvalidAliasError // thrown when the commandAliases or operatorAliases options are invalid
CommandExecutionError
ImageError
InternalError
TemplateParseError
IncompleteConditionalStatementError // thrown when an IF-statement has no corresponding END-IF command
UnterminatedForLoopError // thrown when a `FOR` loop is not properly terminated with an `END-FOR`
```

## Custom error handler

A custom error handler callback can be provided to handle any errors that may occur when executing commands from a template. The value returned by this callback will be inserted into the rendered document instead. The callback is provided with two arguments: the error that was caught and the raw code of the command.

```typescript
const report = await createReport({
  template,
  data: {
    name: 'John',
    surname: 'Appleseed',
  },
  errorHandler: (err, command_code) => {
    return 'command failed!';
  },
});
```

Using a custom `errorHandler` in combination with `rejectNullish = true` allows users to intelligently replace the result of commands that returned `null` or `undefined` (make sure to check for `NullishCommandResultError`).

# Inspecting templates

The `listCommands` function lets you list all the commands in a docx template using the same parser as `createReport`.

```typescript
import { listCommands } from '@deitum/docxtemplates';
const template_buffer = fs.readFileSync('template.docx');
const commands = await listCommands(template_buffer, ['{', '}']);

// `commands` will contain something like:
[
  { raw: 'INS some_variable', code: 'some_variable', type: 'INS' },
  { raw: 'IMAGE svgImgFile()', code: 'svgImgFile()', type: 'IMAGE' },
];
```

The `getMetadata` function lets you extract the metadata fields from a document, such as the number of pages or words. Note that this feature has a few limitations:

- Not all fields may be available, depending on the document.
- These metadata fields, including the number of pages, are only updated by MS Word (or LibreOffice) when saving the document. @deitum/docxtemplates does not alter these metadata fields, so the number of pages may not reflect the actual size of your rendered document (see upstream issue [#240](https://github.com/guigrpa/docx-templates/issues/240)). @deitum/docxtemplates can not reliably determine the number of pages in a document, as this requires a full-fledged docx renderer (e.g. MS Word).

```typescript
    import { getMetadata } from '@deitum/docxtemplates';
    const template = fs.readFileSync('template.docx');
    await getMetadata(template)
    // result:
      Object {
        "category": undefined,
        "characters": 24,
        "company": undefined,
        "created": "2015-08-16T18:55:00Z",
        "creator": "Someone Else",
        "description": undefined,
        "lastModifiedBy": "Grau Panea, Guillermo",
        "lastPrinted": undefined,
        "lines": 1,
        "modified": "2016-12-15T11:21:00Z",
        "pages": 1,
        "paragraphs": 1,
        "revision": "32",
        "subject": undefined,
        "template": "Normal.dotm",
        "title": undefined,
        "words": 4,
      }
```

# Performance & security

**Templates can contain arbitrary javascript code. Beware of code injection risks!**

Obviously, this is less of an issue when running @deitum/docxtemplates in a browser environment.

Regardless of whether you are using sandboxing or not (`noSandbox: true`), be aware that allowing users to upload arbitrary templates to be executed on your server poses a significant security threat. Use at your own risk.

The library uses `require('vm')` as its default sandboxing environment. Note that this sandbox is explicitly [_not_ meant to be used as a security mechanism](https://nodejs.org/api/vm.html#vm_vm_executing_javascript). You can provide your own sandboxing environment if you want, as shown in [this example project](https://github.com/deitum/docxtemplates/tree/master/examples/example-vm2).

Note that turning off the sandbox (`noSandbox: true`) is known to give significant performance improvements when working with large templates or datasets. However, before you do this, make sure you are aware of the security implications.

# Similar projects

- [docxtemplater](https://github.com/open-xml-templating/docxtemplater), a very similarly-named project. It provides lots of goodies, but doesn't allow (AFAIK) embedding queries or JS snippets.

- [docx](https://github.com/dolanmiu/docx) and similar ones - generate docx files from scratch, programmatically. Drawbacks of this approach: they typically do not support all Word features, and producing a complex document can be challenging.

# License (MIT)

This Project is licensed under the MIT License. See [LICENSE](LICENSE) for more information.
