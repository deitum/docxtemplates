---
'@deitum/docxtemplates': minor
---

Fix templates that render differently depending on how Word happens to have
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
