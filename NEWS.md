# officer 0.7.11

## These need a look at your code

- **Date-times are written in the time zone of their column**, the time R
  shows. 'Excel' has no time zone, and the time written was the UTC one, so
  that 10:30 in Paris showed as 09:30. 'writexl' and 'openxlsx' write the time
  R shows too. A column in UTC is unchanged.
- **What a cell cannot hold is left out with a warning, where it stopped with
  an error.** An equation in a paragraph written into a cell stopped
  `sheet_write_data()`; it is now left out, and a warning names it. An image,
  a field or a footnote, which failed with an error of R, are left out the
  same way, a line break and a tab become the characters a cell shows, and a
  bookmark and a link keep their text. An infinite value of a data.frame,
  written `<v>Inf</v>`, which is not a number, leaves its cell empty.
- **Arguments are checked, and what was written into a file 'Excel' repairs
  is refused.** `start_row` and `start_col` (`0` wrote `A0`, `1.5` was cut to
  1); the columns, rows and sizes of `sheet_set_widths()`,
  `sheet_get_widths()` and `sheet_set_heights()` (a row taller than the 409
  points 'Excel' takes, a column wider than its 255 digits, a negative size);
  a merge of a single cell, beyond the last cell of a sheet, or overlapping
  another merge; a drawing at a negative position or with a size of zero; a
  sheet name that differs from another only by its case, as 'Excel' compares
  names without case, or "History", which 'Excel' keeps for itself. Each
  message says what is expected.

## Features: 'Excel' workbooks

- New `xlsx_sheet_ref()`, `xlsx_range_ref()`, `xlsx_col_letters()` and
  `xlsx_check_sheet_name()`: the references a formula of a workbook holds, in
  one place, for officer and for the packages that write formulas into a
  workbook. `xlsx_sheet_ref()` quotes a sheet name as 'Excel' wants it
  (`'it''s'`), `xlsx_range_ref()` forms `'it''s'!$A$2:$A$3`, and
  `xlsx_check_sheet_name()` applies the rules of `add_sheet()`. The text
  returned is the formula, not escaped for XML.
- `sheet_write_data()` takes `fp_c`, a `fp_cell()`, for a `fpar()` or a
  `block_list()`: the background, the borders, the vertical alignment and the
  text direction of the cell; the horizontal alignment is the one of the
  paragraph. 'Excel' has no border widths, so a width is written as the word
  'Excel' paints nearest to it: 'hair', 'thin' (about 0.75 points), 'medium'
  (1.5) or 'thick' (2.25).
- New `sheet_merge_cells()`, `sheet_set_widths()`, `sheet_get_widths()` and
  `sheet_set_heights()`. A width given in inches is written in digits
  of the font of the Normal style of the workbook, the unit of 'Excel':
  checked in 'Excel', a column of 1 inch is 1 inch.

## Fixes: 'Excel' workbooks

- A line break written without `fp_c` shows in 'Excel': a text, a column of
  a data.frame or a `fpar` that holds one gets a cell format that wraps, and
  'Excel' drew the break only in such a cell. The alignment of a `fpar`
  written without `fp_c` is kept too.
- A border given to a cell that is then merged runs along the whole merged
  range: the cells of the range that were not written take the style of its
  first cell. 'Excel' draws each border from the cell it runs along, and the
  border covered the first column only. A cell written in the range keeps its
  own style.
Written into another sheet, or another sheet removed:

- A sheet is found by its tab, not by the number of its file. Once tabs
  had been moved in 'Excel', the order of the tabs was no longer the order
  of the files (`sheet1.xml`, `sheet2.xml`): `sheet_write_data()` and
  `sheet_add_drawing()` wrote into another sheet than the one named, and
  `sheet_remove()` deleted the file of another sheet. The drawings of
  'mschart' and 'rvg', which find the sheet the same way, are fixed with
  them.
- `add_sheet()` keeps the sheets already in the workbook as they are: it
  rewrote the list of sheets from their names alone, so that a hidden sheet
  of a workbook read from a file was shown again.
- `sheet_select()` makes the right sheet active once a sheet has been
  removed: the active tab was set from the id of the sheet, not from its
  position, so that two tabs looked selected, or the active one did not
  exist. `sheet_remove()` keeps the active sheet, or makes active the one
  taking the place of the removed sheet.

Written in an order or a form the format does not allow:

- The control characters XML does not allow, which made the sheet
  unreadable, are left out of a text with a warning, and a text longer than
  the 32767 characters a cell holds is cut, with a warning.
- A drawing added to a sheet that holds a table of 'Excel' or comments is
  placed before `tableParts` and `legacyDrawing`, where the format wants it.
- `sheet_set_widths()` on a column that a range of the sheet already holds,
  as 'Excel' writes `<col min="1" max="5">`, cuts the range around it: it
  added a second range overlapping the first, which 'Excel' repairs.
- The cells of a row are written in the order of their columns: a cell
  written to the left of another one of the same row came after it.
- An image whose file name has no known extension is typed by its first
  bytes: a JPEG named without an extension was stored as `.png` and declared
  as a PNG. A file that is none of PNG, JPEG, GIF or BMP is refused.

Lost or changed on the way:

- The spaces that start or end a column name or a text of a data.frame are
  kept: they were written without `xml:space="preserve"`, and 'Excel'
  dropped them. A character vector already kept them.
- Writing into a sheet read from a file keeps the attributes of its rows:
  heights, hidden rows and outline levels were removed.
- `sheet_write_data()` writes a `ftext()` that has no properties: it stopped
  with "argument is of length zero".

The same code, the same file, and faster:

- An image added to a sheet is named by its content, as in 'Word' documents:
  it was named at random, so that a workbook written twice was not the same
  file, whatever `options(officer_datetime = )`.
- A cell format already in the workbook is found again rather than added a
  second time.
- Writing into a sheet no longer costs the whole sheet at each call. Cells
  are kept in a store and written once, by `print()`, as a stream; a sheet was
  turned into text, parsed and written to disk at each `sheet_write_data()`,
  so that n cells cost n squared, and the XML trees built at each call were
  not freed. 2000 cells written one by one: 0.42 s and 208 MB instead of
  26 s and 6.3 GB; 100 000 cells at once: 0.30 s and 217 MB instead of 0.38 s
  and 535 MB; ten sheets of 10 000 cells: 0.33 s and 204 MB instead of 1.3 s
  and 1.2 GB.

## Fixes: messages

- The messages about a sheet name say what 'Excel' takes, and an `NA` name is
  refused. `sheet_merge_cells()` takes a range in lower case, as an anchor
  does, and `sheet_select()` and `add_sheet()` check that they are given a
  workbook.

# officer 0.7.10

## Breaking changes

These four need a look at your code.

- **RTF documents: the even header and footer were swapped.** `header_default`
  was written for the left pages of RTF, which are the even pages, so the
  default header went to the even pages and `header_even` to the odd ones. If
  you swapped `header_default` and `header_even` (or the footers) to get the
  right pages, **swap them back**.

- **`docx_summary()` returns more rows for tables that hold empty cells.** It
  now returns a row for every table cell, including a cell written as empty by
  'Word' -- those were lost before, and with them the shape of the table (10
  cells out of 742 in a test document). An empty cell has the text `""`, a cell
  covered by a merge has `NA`. Code that counts the rows of a table, or indexes
  them, will see different numbers. The rows that were already returned are
  unchanged, and an empty paragraph outside a table still has no row.

- **`docx_summary()`: `col_span` is an integer**, as `row_span` already was. It
  was text, so `col_span > 1` compared strings. The values themselves are
  unchanged.

- **`docx_summary()` returns its rows in the order of the document** with
  `detailed = FALSE`, the default. Paragraphs and table cells were summarised
  apart and bound paragraphs first, so a paragraph after a table came before
  that table's cells. `detailed = TRUE` was not affected. Only the order
  changes.

## Your documents will look slightly different

Nothing to do here, but a rendering you have already checked may move.

- `fp_par(shading.color = )` is now written to RTF. It was accepted and silently
  dropped before, so a paragraph you meant to shade was not, and now is.
- RTF: the space before a paragraph is `padding.top` and the space after is
  `padding.bottom`, as in 'Word'. The two were swapped.
- RTF: a table cell that is not merged is no longer marked as the start of a
  vertical merge. 'Word' drew the rows of such tables slightly too tall; they
  now match the docx rendering, and **page breaks after them can move**.
- RTF: the text properties of a run no longer apply to the runs after it. A run
  with `bold = FALSE` after a bold one was still bold. This affected `rtf_add()`
  with `fpar()`, `run_word_field()` and the captions of 'flextable' tables; the
  cells of those tables were not affected.
- RTF: JPEG images are written as they are instead of being converted to PNG.
  The file is smaller -- a third of the size for a photograph -- and the image
  is not re-encoded. Other formats are still converted.
- The bookmarks of a 'Word' document are numbered when it is written, where
  their id was a UUID. The same document now gives the same file twice.
  Bookmarks written by 'Word' or by a template keep their id.

## Features

- `fp_text()`, `fp_text_lite()` and `update.fp_text()` gain `hidden`: hidden
  text keeps its other properties but is neither displayed nor printed by
  'Word' (`w:vanish`), `\v` in RTF, `display:none` in HTML. 'PowerPoint' has
  no hidden text, the property is ignored there. Nothing is written when the
  text is not hidden, so that existing documents do not change.
- `fpar()` gains `fp_mark`, the text properties of the paragraph mark (the
  end of the paragraph) in 'Word' and RTF documents. The paragraph mark gives
  its height to an empty paragraph and to the last line of a paragraph:
  `fpar(fp_mark = fp_text_lite(font.size = 1, hidden = TRUE))` is an empty
  paragraph that takes no room. `NULL` (default) changes nothing.
- `fp_par()`, `fp_par_lite()` and `update.fp_par()` gain
  `page_break_before`: the paragraph starts a new page ('Word' option "Page
  break before", `\pagebb` in RTF, `break-before:page` in HTML). Unlike a
  page break added with `run_pagebreak()`, it takes no room, so that a
  paragraph after a table filling its page does not leave a blank page.
- `docx_dim()` also returns `body`, the width and height of the body of the
  page (the page without its margins and gutter), the room that a table split
  into pages can take. It also measures a section made with `prop_section()`
  and the default section of an RTF document made with `rtf_doc()`.

## Fixes: RTF documents

Most of these lost text or alignment without a word.

- Text holding a `\`, a `{` or a `}` is no longer lost. These three characters
  are the syntax of RTF and were written as they were: a `{` made the file
  unreadable, a `}` dropped everything after it and a `\` ate the next word, all
  silently. A path, a laboratory code or a formula coming from your data could
  disappear from a report. This affected `rtf_add()` and the cells of
  'flextable' tables alike.
- A decimal, right or centered tab stop now applies to its own paragraph. The
  first line of a column of numbers aligned on a decimal tab was not aligned
  with the others.
- A digit right after `run_linebreak()` or `run_pagebreak()` is no longer lost:
  "12 rue du Port" after a line break came out as "rue du Port".
- Text after a highlighted or a transparent shading no longer loses its first
  character, and a highlighted run no longer eats the next run's leading space,
  which rendered two words joined.
- A reference to a bookmark whose name holds a `:` or a `-` is no longer empty.
  'Word' reads only letters, digits and `_` in the name of a bookmark of an RTF
  document, so the bookmark was not created and `run_reference()` gave nothing,
  silently. These are the labels of 'bookdown' (`tab:x`) and of 'Quarto'
  (`tbl-x`). Such a name is now written with `_` in place of those characters,
  shortened and followed by a short hash, so that two different names never give
  the same one. Names 'Word' already reads, and docx documents, are unchanged.
- `run_autonum(start_at = )` no longer writes "Error! Bookmark not defined.",
  and `run_autonum(tnd = )` writes the number of the heading instead of its whole
  text.
- A section with a header or a footer for its first page no longer loses the
  default header and footer on the pages after it.
- A document no longer starts with a blank page when a `block_section` is added
  before any content, the pattern of `?rtf_add`. Such a section now defines the
  first section of the document.
- A picture that is neither PNG nor JPEG needs package 'magick' to be converted;
  the error now says so when the package is missing.

## Fixes: 'Word' documents

- A document read and written again no longer loses links and images whose
  relationship id is not of the form `rIdN`, such as "Ra88d5b3b687d4616", which
  'Word' and 'PowerPoint' write in some cases and which the format allows. The
  link was sent to the id itself, and the image was deleted as unused, silently.
  The warning "relationship file contains invalid id(s)" is gone with the bug.
- An image whose `<a:blip>` holds a file path is now found whatever comes before
  `r:embed`, such as a namespace declaration. Raw XML written by another tool --
  a Python library, copied as it is by 'pandoc' in a 'Quarto' document -- was
  left with an unresolved image that `flextable::repair_docx()` could not repair.
- `docx_summary()` summarises the document as it is written, and no longer
  damages it. With `remove_fields = TRUE` it removed the fields from the document
  itself, so a document written afterwards had lost its page numbers; and it left
  index attributes in the document. For a document built in the session, links
  and images are now reported -- they get their relationships only when the
  document is written.
- `body_remove()` no longer fails with "x$nodes_names[x$which] == what is not
  TRUE" after a block was inserted anywhere but at the end of the document.
- `update()` on a `fp_border()` keeps the decimals of `width`: it truncated them,
  so `update(border, width = 0.75)` gave a border of width 0, which is not drawn.
  The thin line between the header rows of a 'flextable' made with
  `theme_booktabs()` was lost this way; it is drawn again.
- `external_img(guess_size = TRUE)` and the other users of the size of an image
  no longer fail on BMP files such as those of `grDevices::bmp()`.
- HTML: a paragraph made with `fp_par_lite()` no longer fails with "missing value
  where TRUE/FALSE needed".

## Fixes: 'PowerPoint' presentations

- `pptx_summary()` reads the merged cells of a table written by 'flextable'.
  `hMerge` and `vMerge` are XML booleans, which 'flextable' writes `"true"`;
  they were read as integers, so that a cell covered by a merge was taken for a
  cell of its own, with a warning "NAs introduced by coercion" for each: its
  `col_span` and `row_span` were 1, the vertical merge above it was cut into
  rows of one, and its text was not set to `NA`. `"false"` and `"0"`, which
  say a cell is not merged, were taken for a merge.
- `pptx_summary()` returns a zero-row data.frame instead of `NULL` when the
  presentation holds no content, so its type no longer depends on what it finds.
  As a consequence `as.matrix()` on a presentation without tables says "No tables
  to extract" rather than dying with "argument is of length zero".
- `layout_properties()` names what the presentation holds when given a layout or
  master name it does not have, where it yielded zero rows -- which read as "this
  layout has no placeholder" rather than as a misspelling. A layout that genuinely
  carries no placeholder still answers with zero rows.
- `shape_properties_tags()` can be called with no argument at all. Its default
  was `linecmpd = "solid"`, which is not one of its values, and would have
  written something DrawingML does not allow.
- `slide_visible()` refuses an index given to both `hide` and `show`. The check
  accepted one overlapping index and `show` silently won, so
  `slide_visible(x, hide = 1, show = 1)` left slide 1 visible where `hide = 1`
  alone hides it.

## Fixes: performance

- `body_add_*()` no longer slows down as the document grows (#738). 2000
  paragraphs added one by one take 0.3 s instead of 3.5 s, and the cost per block
  no longer grows with the size of the document.
- `docx_summary()` on a document built in the session takes 1 s instead of 63 s
  for 3000 paragraphs added with `body_add_par()`.
- Writing a 'Word' document with `print()` takes less memory and time: on a 20 MB
  report, 149 MB instead of 245 MB beyond the document already read, and 1.0 s
  instead of 1.5 s.
- `print()` reads the body and the other parts of a 'Word' document once instead
  of twice before writing them: the namespace cleanup is done at the first
  read, and the nodes added afterwards (a final section, the header and footer
  references of `copy_header_refs` and `copy_footer_refs`) are created by name
  so that they need no cleanup. On a document of 2.6 MB of XML, 41 MB instead
  of 73 MB beyond the document already read.

The files written are unchanged in all four, except for one detail: the header
and footer references added by `copy_header_refs` and `copy_footer_refs` are
now empty elements, where they held a line break.

## Fixes: error messages

The aim of this pass is that a message says what was expected and what was given,
and names something that answers.

- Arguments of the wrong class, type or length are refused with a message that
  says the argument, what was expected and what was given, in place of the source
  code of the check: `body_add_blocks(x, 3)` says "Incorrect input for `blocks` /
  Expected <block_list> but got <numeric>" where it said
  "inherits(blocks, \"block_list\") is not TRUE". 48 checks are concerned, across
  `body_add_*()`, `body_replace_*()`, `sheet_*()`, `block_table()`,
  `unordered_list()`, `image_dims()`, `run_autonum()`, `rtf_styles_info()`,
  `rtf_set_paragraph_style()`, `as.matrix()` on a presentation and the `format()`
  methods of `fp_text()`, `fp_par()` and `fp_cell()`.
- An error raised by an argument check names the function that was called: "Error
  in body_add_blocks(x, 3) :" instead of "Error :". This also applies to the
  checks that were already in place, such as those of `remove_slide()` and
  `ph_with()`.
- Eleven messages were written at two or more places, and each duplicate was a
  check that was missing somewhere. They now share one message, which says what
  the duplicate had no room for: a missing bookmark lists the bookmarks the
  document holds and names `docx_bookmarks()`; an empty presentation names
  `add_slide()`; a document with no text names `body_add_par()`; a refused colour
  shows the value and how to write one; a refused `style_id` names the character
  it refuses, where it said "ascii characters" and a space is one. Three messages
  covered two causes each and now tell them apart: `additional_ns` distinguishes
  the wrong type from missing names, a cell reference distinguishes a shape it
  cannot read from a row number below 1, and `pack_folder()` says which zip entry
  and which signature.
- Errors of `ph_location_type()`, `ph_location_id()` and `as_ph_location()` name
  a function that answers: `layout_properties()` for the types, the ids and the
  columns expected, `plot_layout_properties()` and `layout_summary()` for a layout
  without placeholders.
- Several functions that take one path checked its value without checking its
  shape, so a vector reached an `if` and R answered "the condition has length
  > 1" or "argument is of length zero" -- neither of which says what was
  expected. `body_add_img()`, `body_add_docx()`, `unpack_folder()`,
  `read_docx()`, `read_pptx()` and `layout_default()` now say it.
  `external_img()` keeps accepting several files, as it always did, but placing
  one of those now says that one file is placed at a time.
- The same holds for the `sheet` argument of `sheet_select()`, `sheet_remove()`,
  `sheet_write_data()` and `sheet_add_drawing()`: `sheet = character(0)` or two
  sheet names said "argument is of length zero" or "the condition has length
  > 1", and now say that a single string is expected. A sheet that does not
  exist is reported in the name of the function called.
- `ph_with()` given an object of 'flextable', 'mschart' or 'rvg' while that
  package is not loaded -- a table read back with `readRDS()`, say -- names the
  package to load, where R said "no applicable method for 'ph_with' applied to
  an object of class "flextable"". `body_add()` given one of them names the
  function that adds it, `flextable::body_add_flextable()`,
  `mschart::body_add_chart()` or `rvg::body_add_vg()`: none of the three
  packages adds a `body_add()` method. Any other object is refused by name.
- `layout_properties()` says what it expects when given something that is not an
  `rpptx`, where it failed on an internal field with "$ operator is invalid for
  atomic vectors".
- A missing optional package is reported once instead of three times, and offers
  to install it in an interactive session. The 13 checks of 'rsvg', 'ggplot2',
  'magick', 'equatags', 'rmarkdown', 'knitr', 'dplyr' and 'tidyr' go through
  `rlang::check_installed()`, which also compares the version where one is needed.
  `docx_embed_font()` keeps its own message, which names a way out other than
  installing 'gdtools': giving the font files through `regular`, `bold` and the
  others.
- `get_reference_value()` refuses a LaTeX output where it detects it, and says
  that a LaTeX or PDF output takes its styling from a template. It detected one
  and refused it four lines below, with a message about formats. A format that is
  neither LaTeX nor a reference-doc format, such as `"odt"`, no longer gets told
  about LaTeX templates.
- `print()` on a presentation that is open in 'PowerPoint', or whose target does
  not end in `.pptx`, says so the way `print()` on a document already did.
- `image_to_base64()` names what is wrong with its input instead of raising an
  error of `cli`, and no longer fails on a file whose name holds a brace.
- A Base64 element that cannot be decoded is no longer pasted whole into the
  message: a 400x400 png gave a message of 6416 characters.
- `from_base64("")` gives `""` as `as_base64("")` does, where it raised, breaking
  the round trip the documentation promises.
- `as.matrix()` on a presentation writes the slide and shape ids instead of
  "No data in slide_id=%s, id=%s199".
- `ph_remove()` and its family no longer write "label 'Title 1'and with id 5".
- `check_unit()` no longer prints a stray quote after the value, lists the units
  it accepts, and checks every value when several are allowed.
- Two messages were only half printed: the bullets of `resolve_location()` and
  `slide_visible()` are shown.

## Documentation

- `?body_add_toc` and `?block_toc` say that 'Word' does not find a custom style
  that has the name of a built-in style in the language of its interface
  ("Légende" in a French 'Word'): the table is then empty. Other names, accented
  or not, work.
- `?prop_section` says that 'Word' uses `header_even` and `footer_even` only with
  `docx_set_settings(even_and_odd_headers = TRUE)`, and its example sets it.
- `?fp_tabs` explains how to align numbers with decimal tabs in the cells of a
  table, where 'Word' follows a particular rule.

# officer 0.7.9

## Features

- new function `run_equation()`: an equation written in LaTeX, to be used in
a paragraph made with `fpar()`. It works in 'Word' documents
(`body_add_fpar()`), in 'PowerPoint' presentations (`ph_with()`) and in
'Excel' workbooks, in a text box (`sheet_add_drawing()`). It is written as an
'Office' equation, which stays editable. As in 'Word', an equation alone in
its paragraph uses the display style and follows the alignment of the
paragraph; an equation in a sentence uses the inline style. The package
'equatags' (>= 0.4.0) converts the equations. In HTML, equations are drawn
by 'KaTeX', at the size of the text; in RTF documents (`rtf_add()`), they
are images placed on the baseline of the text (R >= 4.3).
- `sheet_add_drawing()` adds a paragraph made with `fpar()` or a `block_list()`
of paragraphs in a text box of an 'Excel' sheet. 'Excel' does not accept
equations in cells: `sheet_write_data()` stops with an explicit error.

## Issues

- `print()` of very large Word documents (more than about 10 million XML
nodes, for example a listing of several hundred pages made with 'flextable')
failed with "growing nodeset hit limit" or made R crash. The XML queries run
by `print()`, and those of the bookmark, comment and style functions, no
longer build the set of all the nodes of the document (flextable#737).
- The alternative text of images (`external_img(alt =)`,
`floating_external_img(alt =)`) and the name of frames in 'PowerPoint'
(`newlabel` of the location functions) were written in the XML without
escaping: a text with `&`, `<` or `"` gave an invalid document and an error
(#737). They are now escaped, in 'Word', 'PowerPoint', 'Excel' and HTML. A
text already escaped to work around this problem (`"A &amp; B"`) must now be
given as is (`"A & B"`), otherwise it is escaped twice.

# officer 0.7.8

## Features

- new function `image_dims()` returns the size in pixels of an image file or of
a raster object. The size of 'png', 'jpeg' and 'gif' files is read from their
header, without decoding the image.
- `guess_size = TRUE` in `external_img()` and `floating_external_img()` uses it:
it is much faster and 'magick' is no longer required for these formats.
- Option `officer_datetime` sets the "created" and "modified" properties written
in documents and leaves "lastModifiedBy" empty, so that the same code produces
the same document, whoever runs it.
- `set_doc_properties()` now works with Excel workbooks (`rxlsx` objects),
including custom properties.


- A shape that cannot be found on a slide now lists what the slide holds, and
  names `slide_summary()`. An `id` that names no shape says the range, a
  `NULL` one says so instead of leaving a hole in the sentence, and a
  `ph_location` passed where a string is expected names `ph_with()`.

- A bad `anchor` for a drawing in a sheet says which of its faults it has.
  Three different mistakes -- a wrong type, several values, the empty string --
  shared one message and none showed the value, while the check two lines
  below, for a malformed cell reference, already did both.

- An unknown RTF style now lists the styles the document holds, as
  `rtf_set_paragraph_style()` already did: `resolve_rtf_style()` named
  `rtf_styles_info()` as the way to list them while holding the list itself.
  An unsupported chunk highlight names the colour that was asked for, rather
  than the internal marker `%ftshading:orange%`, and points at
  `fp_text(color = )` for a colour RTF's fixed highlight table does not hold.

- The cursor functions say what to do, not only what is wrong. A bookmark that
  starts in one paragraph and ends in another said "does not end in the same
  paragraph (or is on the whole paragraph)", a sentence holding two situations
  and explaining neither; it now points at `body_replace_text_at_bkm()`, which
  does not move the cursor. An index out of range shows the range and names
  `docx_summary()`, and an empty document says to add content first.
  `cursor_reach_index()` also checks that its index is a single number:
  `"trois"` and `c(1, 2)` reached `between()` as they were.

- A document that cannot be written now says why and where. The five bare
  `stop()` calls of `pack_folder()` said "I cannot write there" five ways, and
  two cases never reached them at all: a folder that exists but cannot be
  written answered "cannot open the connection", and a file that exists and
  cannot be written answered "Cannot open zip file ... @rzip.c:198". The hint
  about a document still open in Word or PowerPoint is given where it can
  apply.

## Issues

- Two checks of `pack_folder()` could never fire: `file.access(path)` was
  called without `mode`, which tests existence, and both branches are reached
  only when the path exists. They now ask about writing.

- The twenty remaining bare `stop()` calls of `ooxml_run_objects.R` and
  `ooxml_block_objects.R` now show the value they refuse and name the function
  that makes what was wanted: `prop_section()` points at `block_list()`,
  `page_size()`, `page_mar()` and `section_columns()`, and a run that is not a
  run names the four functions that make one. Two sentences that stood twice
  are written once. `external_img()` and `floating_external_img()` say which
  file is missing, and no longer fail with "invalid 'file' argument" when
  given something that is not a character vector.

- `block_pour_docx()` now names the character of the path it refuses, and says
  that every folder of the path counts: the message said "please rename your
  file" where the character could sit in a folder, leaving nothing to rename.
  `"`, `<` and `>` break the document as `&` does and were not checked at all;
  they reached xml2 and failed with "attributes construct error [65]". A space
  is still refused in the file name alone -- a folder of the path may hold one.

- `update()` on an `fp_par` now applies `line_spacing` and `tabs`. Neither was
  declared in the method's signature, so both were silently dropped:
  `update(x, line_spacing = 2)` left the spacing untouched while
  `fp_par(line_spacing = 2)` set it. The four `update()` methods also call
  `chkDots()`, so an argument none of them knows is reported rather than
  ignored.

- `fp_par()` now checks `keep_with_next` and `tabs`, as `update()` already
  did. `keep_with_next = "oui"` was stored as a string and the paragraph came
  out without `<w:keepNext/>`, the opposite of what was asked; an invalid
  `tabs` only failed later, when writing, with a message naming neither the
  argument nor `fp_tabs()`.

- Warnings now carry bullets, show the value they refuse and name a function
  that answers, as the errors do. In particular, a replacement that matched
  nothing names `docx_show_chunk()`, which is documented as the way to see how
  Word holds the text; `set_doc_properties()` says what the value was rather
  than only what it is not; and `body_remove()` points at the cursor
  functions. The seven remaining bare `warning()` calls are gone.

- A vector given to an argument of `fp_text()`, `fp_par()`, `fp_cell()` or
  `fp_border()` is refused for its length, as it always was, but now says so:
  these functions used to raise R's own `'length = 2' in coercion to
  'logical(1)'`, which named neither the argument nor the function. The length
  test was written in the condition but placed after `is.na()`, which answers
  once per element.

- The checks of `fp_text()`, `fp_par()`, `fp_cell()` and `fp_border()` now show
  the value they refuse and name the function that was called. Six of the
  package's duplicated messages were one sentence written once in each of the
  two check families of `formatting_properties.R`; both families now say the
  same thing, and `fp_border()` is named as the way out when a border is
  expected.

- `rtf_add()`, `body_add()`, `ph_with()`, `sheet_write_data()`,
`sheet_add_drawing()`, `set_notes()` and the `ph_location*()` and
`notes_location_*()` functions now warn about arguments they do not use instead
of ignoring them silently, e.g. `rtf_add(doc, "text", pos = "before")`.
- Files written by officer no longer depend on the time zone, the locale or the
time of writing, except for the "created", "modified" and "lastModifiedBy"
properties: with option `officer_datetime`, the same code produces the same file.
- The "lastModifiedBy" property now comes from `Sys.info()`, which works on all
platforms, instead of the `USER` environment variable.
- Argument `rm_images` of `remove_slide()` is deprecated: it has no effect and
now gives a warning. Images no longer used are removed when the file is saved.
- Documentation: `?officer` now points to the main functions for each format;
`?ph_with` explains that each call creates a new shape, whose appearance comes
from the template (`ph_location_*()`) or from the arguments (`ph_location()`);
`?body_add` says that it always adds content at the end of the document, whatever
the cursor.

## Issues

- The "created" and "modified" properties of documents were the local time
marked as UTC: they are now written in UTC, also by `set_doc_properties()`.
- Documents created from the default templates now get the current time as
"created" property, instead of the date of the template, and no "creator": Excel
workbooks had a wrong creator name. The templates no longer contain a last
author, and the Excel template no longer contains a company name.
- `ph_with()` no longer pads logical values to the same width: `c(TRUE, FALSE)`
was written with a space before `TRUE`.
- PowerPoint files no longer keep the images of removed slides: the cleaning done
when saving a pptx never deleted anything, because of a wrong path (#516).
- `remove_slide()` now also removes the notes of the slide. They stayed in the
file, with a link to a slide that no longer existed.
- The text that `annotate_base()` writes in each placeholder now shows `type_idx`
and `id` (previously labelled `index`), the values expected by
`ph_location_type()` and `ph_location_id()`.
- After `print()`, `slide_summary()` no longer returns the text of shapes
surrounded by line breaks and spaces.
- `layout_properties()` now returns the name of the master when the master has
no shapes. It was `NA` (#488).
- `read_pptx()` now gives a clear error when the file has no slide layout, instead
of an error about a `merge()` (#612).
- `body_add()` now uses the default paragraph style for character vectors,
numbers and factors when `style` is not set. The paragraph had no valid style.
- In RTF documents, images that are not PNG files are now converted to PNG: they
were declared as PNG but written in their original format.
- `ph_location_template()` now uses `newlabel`: the label of the new shape was
always empty.

# officer 0.7.7

## Features

- `body_add_gg()` gains an `alt_text` argument (as `ph_with()` for ggplot
objects); if empty, the alt text defined with `ggplot2::labs(alt = ...)` is
used. `body_add_img()` gains an `alt` argument, passed to `external_img()`
(discussion #733).
- `docx_summary()` gains a `para_id` column containing the unique paragraph
id, allowing to join its results with those of `docx_comments()`
(discussion #732).

## Issues

- headers and footers no longer disappear from even pages when a document is
opened with `read_docx()` and saved again. The "different odd and even pages"
option of the document was always switched on, even when it was off.
- a Word document created with officer and containing headers or footers can
now be opened again with `read_docx()` and saved without error.
- with `print(copy_header_refs = TRUE, copy_footer_refs = TRUE)`, headers and
footers of the default section are now added to the other sections without
replacing the ones a section already defines, and Word opens the result
without complaint.
- adding a list with `block_list_items()` no longer removes the numbering of
the numbered headings of a template.
- lists added with `block_list_items()` in a footnote, a comment, a header or
a footer are now displayed correctly by Word.
- images such as previews of embedded objects (e.g. EMF) are no longer lost
when saving a document (#730).


# officer 0.7.6

## Issues

- drop deprecated special names (`.Names`, `.Dim`, `.Dimnames`) in `structure()`
calls, flagged as a NOTE by r-devel checks (#728).

# officer 0.7.5

## Word

- drop deprecated `seqfield` argument in `run_word_field()` and remove `run_seqfield()`
(old duplicate of `run_word_field()`) .

## RTF

- RTF sections were debugged and now behave correctly: page orientation,
columns, margins and per-section headers / footers all apply as expected,
including multi-column layouts (#726, thanks to Nathan Kosiba).

- New paragraph style API for RTF, aligned with `docx_set_paragraph_style()`
on the Word side. `rtf_set_paragraph_style()` is now exported and takes
`style_id`, `style_name`, `base_on`, `fp_p`, `fp_t` and `outline_level`;
`rtf_styles_info()` returns the document's style table. `rtf_add()` accepts
a `style` argument so paragraphs (character, factor, double, fpar,
block_list) can reference a named style. `rtf_doc()` registers built-in
`"heading 1"` / `"heading 2"` / `"heading 3"` styles with `\outlinelevel`
values, so styled paragraphs feed Word's navigation pane and TOC field.
Use `rtf_set_paragraph_style()` after `rtf_doc()` to override a built-in
style; the row keyed by `style_id` is updated in place.

- `rtf_add()` now accepts [block_toc()] objects and emits a TOC field
in the RTF stream, in parity with `body_add_toc()` for Word. Word
populates the table at open time using the outline levels carried by
the built-in heading styles; LibreOffice does not render the TOC
automatically.

## Excel features

- Images and ggplot drawings placed on Excel sheets with
`sheet_add_drawing()` can now be anchored to cells. Pass
`anchor = "B2:H20"` (a cell range) to make the drawing move and
size with cells, Excel's default behaviour. Pass `anchor = "B2"`
(a single cell) to make it move but keep its own size. Omit
`anchor` for the previous fixed-position layout. The `edit_as`
argument controls what happens when rows or columns are resized.
The same options are available to charts inserted via 'mschart'.
- Excel sheets can host the chartEx chart family (boxplot, funnel,
histogram, pareto, sunburst, treemap, waterfall) in addition to the
classic chart types. The new helper `ooxml_chart_uris()` returns the
identifiers needed by `xlsx_drawing` to wire either family.
- Two new building blocks for packages that emit OOXML directly
(such as 'mschart'): `solid_fill(color)` returns a DrawingML
solid-fill fragment with optional alpha; `to_pml()` now has an
`sp_line` method exposing line-properties conversion that was
previously internal.

# officer 0.7.4

## Features

### Excel

- new functions `sheet_write_data()` and `sheet_add_drawing()` for writing
data and inserting drawings (charts, vector graphics) into xlsx workbooks.
`sheet_write_data()` is an S3 generic: beside `data.frame`, it also accepts
a `character` vector (one cell per element, vertical by default; 
`direction = "horizontal"` for a row), an [`fpar()`] (richtext inline cell honouring
bold, italic, underline, strikethrough, size, colour, font, sub/superscript)
and a [`block_list()`] (one cell per `fpar` item, stacked).
`sheet_add_drawing()` has an `external_img` method and a `gg` method.
- new function `sheet_remove()` to delete a sheet from an xlsx workbook.
`add_sheet()` is purely additive and never drops any sheet; call
`sheet_remove()` explicitly if the template's default sheet is not wanted.

### Word

- `write_docx_settings()` now preserves the existing `settings.xml`
content instead of rebuilding it from scratch. This fixes the loss of
embedded font settings, math properties, footnote/endnote settings and 
other XML elements during docx roundtrips (#554).
- new function `docx_embed_font()` to embed TrueType or OpenType font
files into Word documents. Embedded fonts ensure correct rendering on
systems where the font is not installed (#554).

### Word & PowerPoint

- new functions `list_item()`, `block_list_items()` and
`body_add_list()` to create bullet or numbered lists with rich text
(`fpar`) and multi-level nesting. Works in both Word and PowerPoint
documents (#314).

### Formatting properties

- `fp_par()` and `fp_par_lite()` gain `first_line` and `hanging`
arguments to control paragraph first-line and hanging indents (in
points). Honored by the Word, PowerPoint, HTML and RTF renderers.
`hanging` wins when both are provided (flextable #704).

## Issues

- `sheet_select()` now deselects other sheets, fixing the issue where
multiple tabs appeared selected when opening the workbook.

# officer 0.7.3

## Features

- function `remove_slide()` now supports deletion of multiple slides
thanks to Wahiduzzaman Khan (#691).
- add `cursor_reach_index()` to set the cursor at a specific index position in
the document (#574).
- `set_doc_properties()` gains a new argument `hyperlink_base` to set the base
URL for relative hyperlinks in Word documents. `doc_properties()` now returns
the `HyperlinkBase` property when available (#630).

## Issues

- fix feed_from_xml for 'officedown'.
- `remove_field` argument of function `docx_summary()` now work as expected.
- also remove relationships in `sanitize_images()` (#708).
- Package now supports read-only installations (e.g., when installed as root or 
via Nix). Previously, attempting to create presentations would fail with 
permission errors in read-only environments (#706).


- Every error of the package now goes through `cli`, with the offending value
  and a way out. An unknown style, type, label, geometry or format lists what
  is available; a document read or written with the wrong extension says which
  one is expected; a file name with a space says that only the name counts,
  not the folders above it.

- Defunct function `docx_reference_img()`.

# officer 0.7.2

## Issues

- RTF support strike text setting.
- fix an issue with bookmark selections in `docx_summary()`.
- fix `fp_par_lite()` management of argument `tabs`.
- there was a regression with svg in docx, it is solved now.

## Features

- new internal utilities `base64_to_image()`, `as_base64()`, `from_base64()` 
and `plot_in_png()`.


# officer 0.7.1

## Features

- new function `floating_external_img()` to add a floating image in a 'Word' 
document.

## Changes

- Refactoring of `docx_summary()`: the function now provide more run-level 
information (text formatting, images, hyperlinks, bookmarks). 
- Refactoring of `sanitize_images()`: the function now works as expected. It will
be unexported soon since it is now automatically called before writing documents
and is therefore no longer useful to end users.
- Remove defunct `slip_in*` functions.

## Issues

- Fix RTF sections that were sometimes invisible
- issue with image in google docs should now be fixed (#689)
- add automatically namespaces when calling `write_elements_to_context()`
- Fix lists styles with `body_import_docx()` thanks to Sean Anderson.

# officer 0.7.0

## Features

- new function `docx_set_settings()` to set document settings of a Word document.
This function can be used to specify if the document should handle odd and even headers and footers,
to change the list separator, etc.
- new function `body_import_docx()` to import content from an external Word document.
- `fp_text()` now supports `strike` argument to set strikethrough text.
- `ph_with()` now handles `Date` objects without prior conversion to character. 
  The date format can be set locally via the `date_format` arg or globally via 
  `options(officer.date_format = ...)` (#683)

## Issues

- Fix Rmd output with paragraphs `fpar()` so that no stylename is used.
- Improve `set_doc_properties()` error and warning messages.
- `page_size()` now manage correctly sizes if `orient = "landscape"` and not 
`unit = "in"`.
- `phs_with()` and `add_slide()` now have a more informative error message if 
the ph label is unknown (#672)
- Function `set_doc_properties()` now supports NULL and NA custom properties in 
a Word document.
- argument `separator` is not used anymore in `block_toc`. Now the Word field is 
generated with no separator making it more portable over the different locales 
Word users could have.

# officer 0.6.10

## Issues

- Fix RTF generation so that `fp_par_lite()` works also for RTF output.
- Fix `doc_summary(... detailed=TRUE)` when the runs has a shading (w:shd) with 
a fill but no color attribute.
- `plot_layout_properties()`: new `slide_idx` arg to specify which slide's layout 
  to plot. The plot title now also contains the master's name (#666)

# officer 0.6.9

## Features

- New functions `body_append_start_context()`, `write_elements_to_context()` and 
  `body_append_stop_context()` to append elements at the end of a Word document
  in a faster way. This is useful when the document is large and the user wants to
  only append elements at the end of the document. 
- New function `block_gg()` to add a ggplot object to a Word document. It is 
  handy when the user wants to add a ggplot object to a Word document with 
  new function `write_elements_to_context()`.
- New function `fp_par_lite()` to create a paragraph formatting object with only the 
  properties that are needed. It is useful when the user wants to create a 
  paragraph object with only the properties that are needed and not all the 
  properties. It can also be used to create a paragraph formatting object 
  that reuse a style but with some modifications.
- Function `print.rdocx()` gains new arguments `copy_header_refs` and 
  `copy_footer_refs` to copy header and footer references from the
  default section to other sections. This should be useful when the user
  wants to add sections but also propagate the header and footer references.
  

## Performances

- Refactored `body_add.block_list()` to speed up the process of adding a block 
  list to a Word document, optimization of the process is made by minimizing call 
  to `docx_current_block_xml()`.
- `print.rdocx()` execution time improvements.

## Issues

- `add_slide()`: It now suffices to specify a unique `layout`. The `master` will be inferred automatically.  
  Also, the default values for the `layout` (`"Title and Content"`) and `master` (`"Office Theme"`) arg were removed. 
  They only applied to the default pptx template used by `read_pptx()`. To avoid breaking changes in old code, 
  `add_slide()` now throws a deprecation warning, if no layout is specified (either via the `layout` arg or by setting 
  a default layout). It then uses the `layout` arg's former default value (`"Title and Content"`). This makes sure, 
  that the behavior of `add_slide()` does not change and avoids backward compatibility issues (#635)
- `layout_default()` sets a default layout for `add_slide()` (#635).
- `print.rpptx` now uses pluralization and marks the default layout (if set by `layout_default()`) with an asterisk (#635)
- Fixed `docx_summary()` when a text run is associated with a text style and 
  when paragraph or text styles are not registered in the Word document style 
  table (thanks to Kaspar Meili).
- `plot_layout_properties()` now takes `cex` as a vector or a list and matches by position, name or partial name. 
  Zero values now hide the text. A single value now applies to all three cex parameters (label, type, and id) (#645)
- `plot_layout_properties()` now shows the default layout, if one is set and there are not slides yet (#645)
- Default page size is now set to exact A4 format for Word documents: `11906 / 1440` and `16838 / 1440` 
instead of `21 / 2.54` and `29.7 / 2.54`.

## Changes

- Deprecate function `docx_reference_img()` as it is no longer useful..

# officer 0.6.8

## Issues

- Simplified input format for `location` arg in `ph_with_*` functions (#623). Instead of a `location` object 
  created by the `ph_location_*` function family, `ph_with_*` functions now resolves certain short form
  input into corresponding `location` objects. For example, instead of using `ph_location_label("<label>")`
  you can now simply pass the `"<label>"` to the `location` arg. The functionn will convert the string into
  the corresponding location object automatically. Other examples are `"body [1]"` for 
  `ph_location_type(type = "body", type_idx = 1)`, or the integer `1` for `ph_location_id(id = 1)`
- Add `slide_visible()` to get and set the visibility of slides (#622).
- debug selector for `ph_remove()` (see #625) that was not working for rvg outputs.
- `phs_with`: filling multiple placeholders on one or more slides at once using key-value pair syntax (#639).
- `add_slide`: new args `...` and `.dots`, both passed to `phs_with` to create slide and fill placeholders in one step (#639).
- add support for pdf in office extensions (#613).

## Internals

- remove old visual tests

# officer 0.6.7

## Issues

- store paddings as numeric values and not integer values.
- remove_fields in `docx_summary()` now also removes "w:fldData" nodes.
- complete the manual of `body_add_docx()` with a note about the file basename
that can not contain ' ' and trigger an error if it contains a ' '. 
- `plot_layout_properties()` gains a 'title' parameter, which will add the layout name as the plot title. Defaults to 
`FALSE`, to not alter the old behavior. Also, the slide width and height are now correctly displayed in the plot. 
Before, a box was drawn around the plot area. However, the plot area var with device size, not slide size.
- class `dir_collection`: Files are now added to a container in the order of their trailing numeric index (#596).
For example, `slideLayout2.xml` will now preceed `slideLayout10.xml`. Before, alphabetical sorting was used, where 
`slideLayout10.xml` comes before `slideLayout2.xml`.
- `layout_properties()` now returns all placeholders in case of multiple master (#597). Also, the internal `xfrmize()` 
now sorts the resulting data by placeholder position. This yields an intuitive order, with placeholders sorted from 
top to bottom and left to right.
- `ph_location_type()` now throws an error if the `id` for a `type` is out of range (#602) and a more 
informative error message if the type is not present in layout (#601).
- `plot_layout_properties()` assignment order fixed for `labels= FALSE` (#604)
- `layout_properties()` gains a `type_idx` column to index phs of the same type on a layout. Indexing is performed based on ph position, following a top-to-bottom, left-to-right order (#606).
- `plot_layout_properties()` plots more information by default now: layout name, ph label, ph id, ph type + index by default (#606).
- `ph_location_type()`: new `type_idx` arg replaces the deprecated `id` arg (#606).
- Add `ph_location_id()` as a new member to the `ph_location_*` family. It references a placeholder via its unique id (#606).
- `plot_layout_properties()`: Now accepts the layout index (see `layout_summary()`) as an alternative to the layout name.
  Gains an argument `legend` to add a legend to the plot. Also prints the current slide's layout by 
  default now, if not layout name is provided explicitly (#595).
  
## Features

- `layout_rename_ph_labels()` to rename ph labels (#610).
- add `layout_dedupe_ph_labels()` to handle duplicate placeholder labels (#589). 
By default, it will only detect duplicate labels, but apply no changes. With 
`action = "rename"`, it auto-renames duplicate labels and `action = "delete"` 
deletes duplicates, only keeping their first occurrence.
- new convenience functions `body_replace_gg_at_bkm()` and `body_replace_plot_at_bkm()`
to replace text content enclosed in a bookmark with a ggplot or a base plot.
- add `unit` (in, cm, mm) argument in function `page_size()`.

# officer 0.6.6

## Issues

- Fix. `docx_summary` preserves non-breaking hyphens. Non-breaking hyphens are 
replaced with a hyphen-minus (Unicode character 002D). Closes #573.
- `docx_summary()` gains parameter 'detailed' which allows to get a detailed 
summary including formatting properties of runs in a paragraph. Formatting 
properties are stored in a list column `run`, where each element 
is a dataframe with rows corresponding to a single 
run and columns containing the information on formatting properties.
- Fix. Add alt text to ggplot's added to a pptx with ph_with.gg. Closes #556.
- embedded image in PPT can now be associated with an hyperlink
- add a check to `block_pour_docx()` to avoid working with file paths 
containing '&'.

## Features

- add coverage to rtf, contributions from Davide Garolini at roche.
- `cursor_reach()` gains new argument `fixed` to enable exact matching.
It defaults to FALSE for backward compatibility.
- `remove_slide()` gains new argument `rm_images` to enable images deletion
from ppt/media.
- new function `body_comment()` adds a comment on an existing paragraph 
at the cursor position.
- `docx_summary()` gains parameter 'remove_field' to prevent field codes 
from appearing in the returned data.frame. 

# officer 0.6.5

## Features 

- new function `fp_tabs()` to enable tabulation marks settings 
with flextable (for Word and RTF).

## Issues

- let the package be used with R < 4 by not using `\(x)` syntax

# officer 0.6.4

## Features 

- `fp_border()` gains support for all line border styles listed in ECMA-376 
  section 17.18.2 and allowed CSS border styles. Closes #165 and #443.

## Changes

- the dataframe returned by `docx_comments()` gains a list column `para_id` containing 
the id(s) of the parent paragraph(s). A possible breaking change is that the `commented_text` 
is now returned as a list column to account for comments spanning multiple runs.
The docs gain a description of the columns of the returned dataframe.
- `opts_current_table()` now ignore 'Quarto' setting.

## Issues

- Fix. Refactor `docx_comments()` to (properly) account for comments spanning 
multiple paragraphs, multiple comments in the same paragraph and replies. Closes #541.
- Check and stop if `fp_text_lite()` is using a *shading.color* but no *color*.
- Check used style in `body_add_caption()`.
- fix `ph_remove()`, `ph_slidelink()` and `ph_hyperlink()` that were not working since
the latest refactoring.
- Use fake attribute `stlname` if available in `docx_summary()`.
- calls to `file.copy(from = "template/*.xml")` are now done with argument 
`copy.mode = FALSE` for compatibility with 'nix'.

# officer 0.6.3

## Features

- new function `run_comment()` to create a run with a comment.
- new function `docx_comments()` to read comments in a Word document as a data.frame.
- Add pptx support for invalid pptx files downloaded from https://slides.new.

## Issues

- Internal function `is_doc_open()` replaces `is_office_doc_edited()` to check if a document is open on Windows. This solves the issue where RStudio crashed while trying to write to an open Office document.
- Add option `preserve` to preserve cell line breaks to `docx_summary()`.
- fix `ph_hyperlink()` when several hyperlinks are inside one slide and refactored `ph_remove()`.

# officer 0.6.2

## Issues

- encode char to rtf from 128 instead of 256
- force 'firstLineChars' to 0 so that Chinese users don't get 
unwanted first indentation.
- avoid segfaults with SVG images by using the function `image_read_svg()`
when source is SVG in `external_img()`.

# officer 0.6.1

## Features

- add support for flextable in `block_list()`.
- add RTF support for `run_autonum()` and `run_reference()`, 
this enables captions support for flextable.

## Changes

- 'ragg' is used instead of base png because it manages 
any fonts.
- defunct `slip_in_footnote()`.

## Issues

- fix for `to_wml.block_caption()`


# officer 0.6.0

## Features

- add RTF support, see `rtf_doc()` and `rtf_add()`.

## Internals

- provides `image_to_base64()` and `uuid_generate()` as a tool 
for other 'officeverse' packages.
- styles are now injected as is and updated with `process_stylenames()`,
this allow to depend on a reference doc (now `convert_custom_styles_in_wml()`).

# officer 0.5.2

## Features

- if magick is available and argument `guess_size=TRUE`, image 
size is read and do not need to be provided.

## Issues

- fix images and links in sections headers and footer.
- fix `body_add()` content order.
- fix issue with properties in 'Office' documents.
- check arguments of `run_autonum()` and add tests.
- update only officer sections

## Internals

- remove `$get_at_cursor()`

# officer 0.5.1

## Issues

- manage also even/first/default sections not defined with officer (indicate 
there is even/first/default parts).
- fix behavior regression with headers and footers replace_text_at_bkm. 
The previous behavior "don't trigger an error if a bookmark is missing" 
is back. 
- force Word default continuous section if no type is specified and first 
page footer/header if it is seen.
- drop "Compatibility Mode" from Word documents.

## Changes

- Change license to MIT.
- drop internal `get_at_cursor()`
- use images sha1 value for filename with package 'openssl'. This should fix 
issues with duplicated images basenames, or non utf names, etc.

## Features

- export `shape_properties_tags()` for pptx extentions.

# officer 0.5.0

## New features

- new function `docx_set_character_style()` to add or 
replace a Word character style.
- new function `docx_set_paragraph_style()` to add or 
replace a Word paragraph style.
- new function `run_wordtext()` to add a chunk of text 
associated with a Word character style.
- `potx` and `dotx` files are now supported.
- SVG images are now supported
- Word sections can now have headers and footers. See `prop_section()`.
- function `cursor_reach_test()` to test if an expression has 
a match in the document.
- add function `docx_current_block_xml()` to let developpers access 
the xml content where the cursor is.  
- `ph_with.xml_document` now manages images paths in slide and 
treats them in the relevant documents.

## Issues

- close 'Slide Master View' automatically.
- more careful reading of document properties
- fix cursor behavior, when `pos='before'`, cursor 
is now set on element added 'before'. Internals about 
cursors have been refactored.

## Changes

- function `slip_in_footnote()` is deprecated. Use `run_footnote()` instead.

# officer 0.4.4

## New features

- `fp_par()` now have argument `word_style`
- add support for `ln` for `external_img` provided by Angus Moore
- add word_title and word_description to table properties (`prop_table()`). 
These values can be used as alternative text for Word tables. These values 
can also be set as "knitr" chunk options.

## Issues

- fix for `is_office_doc_edited()` provided by Andrew Tungate.
- `tab.lp` is no more set to null with usual rmarkdown outputs
- autofit was never used when outputting prop_table to xml

## Changes

- Function `opts_current_table()` read some Quarto values related to 
captions in order to reuse them later.

# officer 0.4.3

## New features

* `set_doc_properties()` now supports any character property. 
It provides an easy way to insert arbitrary fields. Given the challenges 
that can be encountered with find-and-replace in word with officer, the 
use of document fields and quick text fields provides a much more robust 
approach to automatic document generation from R.
* Adding support for fields (e.g. auto slide number) in Powerpoint (#429), 
see `empty_content()`.
* add functionality to set shape geometry and outline, 
see `ph_location(geam=...)`.

## Changes

- drop shortcuts$slip_in_tableref() and shortcuts$slip_in_plotref()
- defunct slip_in_column_break() and slip_in_xml()
- defunct slip_in_text()
- remove defunct functions `slip_in_img()`, `ph_add_fpar()`, 
`ph_add_par()` and `ph_add_text()`


# officer 0.4.2

## New features

* new as.matrix method for pptx to automatically extract one or all matrices
from the file.
* simple ([character()] and [block_list()]) speaker notes can 
now be added to a pptx presentation

## Changes

* deprecate slip_in_column_break and slip_in_text
* doc: use 'title case' for the titles of function manuals
* closing issues tab, opening discussion 
# officer 0.4.1

## Issues

* fix a bug in `ph_with.external_img()` that could be seen when `alt_text` was null
* change default value for `tab.cap.sep` from ":" to ": "
* fix an issue with `body_end_section_columns()` that is expected as 'continuous'.

## New features

* new parameter `scale` added to `ph_with.gg`, `body_add_gg` and `body_add.gg` 
to set the scale of ggplot outputs (like in ggsave).
* new function `set_autonum_bookmark()` to recycle an object 
made by `run_autonum()` by changing the bookmark value.
* add `tnd` argument to prefix a autonumber with the 
title number (i.e. 4.3-2 for figure 2 of chapter 4.3).
* `unordered_list()` now supports `level_list` < 1 which 
will be interpreted as 'no bullet'.
* add support to knitr table options `tab.cap.fp_text` to let format caption prefix 
in function `opts_current_table()`.

## Deprecation 

* deprecate almost all `slip_in*()` and `ph_add*()` functions. Functions `ftext()` and related 
used with `fpar()` are to be used as replacement.

# officer 0.4.0

## New features

* new function `fp_text_lite()` that do not force to provide a value 
for each properties - if a value is not provided, its attribute will 
not be written and as a result, the default properties will be applied. 
Function `fp_text()` has also been adapted, it now supports NA meaning 
to not write the attributes as in `fp_text_lite()`.
* new function `run_footnote` to add footnotes in a Word document (it 
also makes possible to deprecate totally slip_in* functions).

## Issues

* fix a bug when creating the XML of table properties for Word documents

# officer 0.3.19

## New features

* On Windows, the pptx file will not be overwritten if it is edited.
* `run_autonum` gained new argument start_at.
* `tab.topcaption` is now supported by `opts_current_table()`

## Issues

* fix issue with document properties that are null
* angle was not always preserved in PowerPoint
* fix pptx scrapping for grouped object containing a table
* fix invalid hyperlinks in docx and pptx
* fix issue with duplicated images basenames
* internal `get_reference_value` - fix - if reference_data is not an existing file, 
it is appened to `opts_knit$get("output.dir")`.

# officer 0.3.18

## Change

The sections are now corrected as follow, each section will be completed with 
the values of the default section if the value is missing. This should solve 
issue that lot of users have with page breaks when using sections. Now page 
breaks should disappear. 

# officer 0.3.17

## New features

* alt-text for images
* On Windows, the docx file will not be overwritten if it is edited.
* `fp_text` gained arguments to specify different fonts when mixing 
  CJK and latin characters: `cs.family`, `eastasia.family`, `hansi.family`.

## Issues

* fix issue with document properties where values have to be html-escaped


# officer 0.3.16

## New features

* new chunk function `hyperlink_ftext()`.

## Change

* drop cairo usage and let user settings do the job

## Issues

* fix annotate_base that was not presenting the correct informatons (thanks to John Harrold).


# officer 0.3.15

## New features

* new function `body_add_plot()` and `body_add_caption()`
* new function `run_bookmark()` to create a run with a bookmark.
* new function `body_set_default_section()` that changes default section properties
of a Word document.

## Issues

* fix #333: issue with &, <, > in `to_wml.block_table`.
* fix https://github.com/davidgohel/officedown/issues/41: when a space was in the path, pandoc send the short path format
instead of the real path name, it needed to be transformed with `normalizePath`.

## Change

* The documentation has been rewritten and can now be found
at the following URL: https://ardata-fr.github.io/officeverse/.
* `run_word_field` will supersed `run_seqfield`.
* argument `prop` of `ftext()` now default to NULL

# officer 0.3.14

## Issues

* revert PR#319 that introduced a major issue with repeated images
in Word document.

## Changes

* remove defunct functions (ph_with_*at) and set deprecated as defunct (other ph_with_*at)

# officer 0.3.13

## Issues

* fix sections issue with page margin (it effected also officedown).
* fix issue #320 (with URL encoding in .rel files).
* fix encoding issue with ftext
* explicit coding of bold, italic and uunderline attributes
* ftext with a name for chunk style is fixed

## New features

* change_styles - support for run/character, paragraph and table styles.
* new function `table_stylenames()` to define columns stylenames to be used in
tables, it benefits to `block_table` and `body_add_table`.
* line spacing is now a feature of `fp_par`
* run_autonum, run_seqfield and run_reference can now be formatted with
an object of class `fp_text`.

# officer 0.3.12

## New features

* added `body_end_block_section` and `body_add.block_section` so that users are free to add any
section they want

## Issues

* Use pandoc.exe when platform is windows

# officer 0.3.11

## Issues

* pandoc availability is now checked (for solaris and CRAN policy)

# officer 0.3.10

## New features

* new argument `level_list` in function `ph_with.block_list` ; you can now format block_list
as lists in PowerPoint.
* functions `body_add_table`, `ph_with.data.frame`, `body_add.data.frame` get
new argument `alignment` for column alignments.

## Issues

* run_reference now bookmarks only the number.

# officer 0.3.9

## Issues

* fix issues with invisible images when using ph_location_fullsize and a *blank* layout
* Embedded files in initial Word document were lost when they were read and printed
* fix run_reference issue with characters '-', '_'.

## New features

* enrich table blocks (`block_table()`) with table parameters such as width, layout. See `prop_table()`.
* new function `plot_layout_properties()` to help identifying placeholders on layouts
# officer 0.3.8

## Issues

* fix border issues with word paragraphs
* reverse changes to `body_add_blocks` and `body_add_gg` as it generated issues with cursor
* let pptx template have an empty master slide

## Changes

* internals ; drop digest from dependencies

# officer 0.3.7

## New features

* new function `get_reference_value` to read reference template used
by R Markdown.
* `fp_par` now have an argument "keep_with_next" that specifies that the paragraph (or at least
part of it) should be rendered on the same page as the next paragraph when possible.
* new experimental function `body_add` and associated methods

## Changes

* internals ; drop Rcpp and htmltools dependencies

## Issues

* fix ph_with.external_img #265 (placeholder properties were not used)
* fix ph_add_text when paragraph was empty and no content was rendered

# officer 0.3.6

## Enhancement

* support now for template generated from google docs thanks to Adam Lyon
* ph_location results can now be assigned and used as normal objetcs (and not only
as quosures).

## Changes

* `id_chr` is now depreacted in favor of `id` in function `ph_remove`, `ph_slidelink`, `ph_hyperlink`,
  `ph_add_text`, `ph_add_par`, `ph_add_fpar`.

## Issues

* fix ph_with.xml_document so that placeholders' labels are not forgotten (for rvg, flextable, etc.)
* fix underline text issue when used with powerpoint (#229).
* fix slip_in_text issue by escaping HTML entities (#234).
* fix issue with move_slide (#223).


# officer 0.3.5

## Enhancement

* new method `ph_with.xml_document` that will replace `ph_with` and `ph_with_at`.

## Issues

* fix properties inheritance with `ph_with` function.

# officer 0.3.4

## Enhancement

* new function `sanitize_images` to avoid file size inflation when replacing images
* svg support (will require rsvg package)

## Issues

* fix `external_img` size issue with method `ph_with`.
* fix bg inheritance when using `ph_with functions.

# officer 0.3.3

## Enhancement

* new generic function `ph_with()` and function `ph_location*()` to ease insertion
  of elements.
* new function `slide_size()` provide size of slides.

## Issues

* fix issue with fonts when east asian characters are used in Word.

# officer 0.3.2

## Enhancement

* new function `change_styles()` to change paragraph styles in
  a Word document.
* new function `move_slide()`: move a slide in a presentation.
* fix body_add_docx examples

## Issues

* fix issue with text underlined  and justified paragraphs in Word.
* skip errored test on macOS that can be read on CRAN check page.
* all examples are now generated in `tempdir()`.

# officer 0.3.1

## Issues

* fix function `body_add_fpar()` when argument `style` was used.
* `slide_summary` was using a bad xpath query.
* fixed character encoding issue for filename whith windows OS

# officer 0.3.0

## Enhancement

* function cursor_bookmark now let set the cursor in a text box thanks to
  Noam Ross. cursor_forward and cursor_backward can now fail if cursor
  is on a textbox but an error message will explain it to the user.
* Word documents support now footnotes.
* Word section functions have been refactored.
* New functions for replacement in headers and footers in Word documents.
  See functions `headers_replace*` and `footers_replace*`
* PowerPoint processing optimisation when generating more than few slides.

## Issues

* fix an issue with `layout_properties` when master layout is empty.

# officer 0.2.2

## Enhancement

* rdocx objects support external docx insertion
* Word margins can be modified now (thanks to Jonathan Cooper)
* New function `ph_fpars_at()` to add several formated paragraphs
  in a new shape.
* Function annotate_base will generate a slide to identify the
  placeholder indexes, master names and indexes.

## Issues

* fix issue with duplicated lines in layout_properties(#103)
* new argument par_default in ph_add_fpar so fpar par. properties
  can be kept as is.
* fix issue with images when duplicated `basename()`s

# officer 0.2.1

## Issues

* fix issue #97 with function `pptx_summary()`


# officer 0.2.0

## Enhancement

* new function `body_replace_all_text()` to replace
  any text in a Word document
* new functions for xlsx files (experimental).
* new functions `ph_with_gg()` and `ph_with_gg_at()` to make easier
  production of ggplot objects in PowerPoint
* new functions `ph_with_ul()` to make easier
  production of unordered lists of text in PowerPoint

## Issues

* an error is raised when adding an image with blank(s) in
  its basename (i.e. /home/user/bla bla.png).

# officer 0.1.8

## Issues

* decrease execution time necessary to add elements into big slide deck
* fix encoding issue in function "*_add_table"
* fix an issue with complex slide layouts (there is still an issue left but
  don't know how to manage it for now)

## Changes

* Functions slide_summary and layout_properties now return inches.

# officer 0.1.7

## Enhancement

* new function `body_replace_at` to replace text inside bookmark
* argument header for `body_add_table` and `ph_with_table`.
* `layout_properties` now returns placeholder id when available.

## Issues

* an error is now occurring when an incorrect index is used with ph_with_* functions.

# officer 0.1.6

## Enhancement

* function `ph_empty_at` can now make new shapes inherit
  properties from template

## Changes

* drop gdtools dependency

# officer 0.1.5

## Enhancement

* new function `body_default_section`
* fp_border supports width in double precision

## Issues

* characters <, > and & are now html encoded
* on_slide index is now the correct slide number id.

## Changes

* drop dplyr deprecated verbs from code
* rename `break_column` to `break_column_before`.

# officer 0.1.4

## Issues

* `body_end_section` is supposed to only work with cursor on a paragraph, an error is raised now if ending a section on something else than a paragraph.

## Enhancement

* read_pptx run faster than in previous version thanks to some code refactoring


# officer 0.1.3

## new feature

* new function media_extract to extract a media file from a document object. This function can be used to access images stored in a PowerPoint file.

## Issues

* drop magick dependence

# officer 0.1.2

## new features

* new functions `docx_summary` and `pptx_summary` to import content of an Office document into a tidy data.frame.
* new function `docx_dim()` is returning current page dimensions.
* new functions `set_doc_properties` and `doc_properties` to let you modify/access metadata of Word and PowerPoint documents.
* cursor can now reach paragraphs with a bookmark (functions `body_bookmark` and `cursor_bookmark`).
* Content can be inserted at any arbitrary location in PowerPoint (functions `ph_empty_at`, `ph_with_img_at` and `ph_with_table_at`).

## Issues

* cast all columns of data.frame as character when using ph_with_table and body_add_table
* fix pptx when more than 9 slides

# officer 0.1.1

## Enhancement

* argument `style` of functions `body_add*` and `slip_in*` now will use docx default style if not specified
* new function body_add_gg to add ggplots to Word documents
* new function test_zip for diagnostic purpose

## API changes

* classes `docx` and `pptx` have been renamed `rdocx` and `pptx` to avoid conflict with package ReporteRs.

