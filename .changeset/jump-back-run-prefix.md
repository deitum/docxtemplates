---
'@deitum/docxtemplates': patch
---

Fix templates that render differently depending on how Word happens to have
split their lines into runs, and text around the commands of a FOR or IF that
spans paragraphs.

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

Also fix a regression from 1.2.0: once a harmless nested `IF` had been accepted
and closed, the next `IF` on the same line or table row was no longer checked,
so a template that 1.1.0 rejected looped until `maximumWalkingDepth`, or lost
content with no error. It is rejected again, with the same message as before.
