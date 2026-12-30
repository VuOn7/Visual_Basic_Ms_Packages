# Word Citation Linker (VBA)

VBA macros for Microsoft Word that turn in-text citations into clickable links that jump to the matching entry in the reference list.

Current version of `CitationLinker.bas`: **1.2.0**. See [What changed](#what-changed).

## Which file should I use?

| File | Use it for |
|---|---|
| **`CitationLinker.bas`** (recommended) | Any citation style, including numbered ones such as IEEE. Works with Mendeley Cite, the Mendeley Desktop plugin, Zotero, EndNote, Word's own citations, and citations typed by hand. Runs on Windows and Mac. |
| `LinkMendeleyCitations_Fixed.bas` (original) | Mendeley author-date styles (APA, Harvard) on Windows only. It does not work for numbered styles like IEEE `[1]`, and it can link to the right author but the wrong year. Kept for reference only. |

## What CitationLinker handles

- **Numbered styles:** IEEE `[1]`, `[1]–[3]`, `[2, 5–7]`, Vancouver `1.`, and superscript numbers like `1,3–5` (Nature, AMA, ACS). Page and figure numbers such as `[4, p. 12]` are not treated as references. Reference lists numbered with Word's automatic numbering, or laid out in a table, also work.
- **Author-date styles:** APA, Harvard, Chicago and similar, including `2020a`/`2020b`, `n.d.`, `in press`, narrative citations like "Smith (2020)", and groups like `(Smith, 2019, 2020; Lee & Kim, 2021)`.
- Citations in footnotes and endnotes. Superscript numbers typed by hand are linked in the main text only.
- Documents that mix reference-manager citations with ones typed by hand.
- **No guessing:** in author-date styles the publication year, the first author and any named co-authors must all match. If no reference fits, or several fit equally well, the citation is left unlinked and listed at the end.
- For citations like "Watson and others (2016)", both the names and the year are clickable.
- Links are blue, or keep the citation's normal look if you prefer. Hovering over a citation shows the full reference.
- It is safe to run more than once. `RemoveCitationLinks` removes everything it added.

## How to use

1. Finish all your citing first and keep a backup copy of the document.
2. In Word, open the VBA editor: `Alt+F11` on Windows, or **Tools › Macro › Visual Basic Editor** on Mac.
3. Choose **Insert › Module** and paste in the whole contents of `CitationLinker.bas` (or use **File › Import File**).
4. Back in Word, go to **View › Macros**, choose **LinkCitations**, and click **Run**.
5. Choose the citation style (see below) and whether the links should be blue. A message shows how many links were made and lists the first 10 citations it could not link. Check those by hand.
6. If it says it can't find the reference list, select the whole reference list with the mouse and run it again.
7. Save as `.docx` to keep the links without the macro, or `.docm` to keep the macro too.

Ctrl+Click (Cmd+Click on Mac) a citation to jump to its reference.

**Important:** Mendeley, Zotero and EndNote rewrite citations whenever they refresh them, which removes the links. Run the macro as your last step before submitting, and run it again after any refresh.

## Choosing the style

The macro asks which citation style the document uses. Type a number, a style or a journal name:

| Type | Citations look like | For example |
|---|---|---|
| `1` | Detect automatically | Works for most documents |
| `2` | (Smith, 2020) | APA 7th, Harvard, Chicago author-date, Journal of Glaciology, The Cryosphere |
| `3` | [1] | IEEE, MDPI journals, PLOS ONE |
| `4` | (1) | Vancouver, Science, PNAS |
| `5` | Superscript 1 | AMA, Nature, The Lancet |

About 150 style and journal names are recognised. They were checked against the [Citation Style Language database](https://github.com/citation-style-language/styles) in December 2026. For any other journal, choose the number that matches how citations look in your text. To add a journal, put its name in the `StyleFromName` list.

**This does not reformat your citations.** It tells the macro what to look for. To change a paper from APA to IEEE, change the style in Mendeley, Zotero or EndNote first, then run the macro.

## Options

At the top of `CitationLinker.bas`:

- `ASK_OPTIONS` – `False` skips the questions and uses `DEFAULT_STYLE` and `KEEP_ORIGINAL_LOOK`.
- `KEEP_ORIGINAL_LOOK` – `True` keeps citations looking as they did; `False` shows them as blue underlined links.
- `SHOW_TOOLTIP` – `True` shows the full reference when hovering over a citation.

## What it can't link

- Citations in text boxes or images.
- Numbers typed in round brackets, such as `(1)`, unless you choose style 4.
- Styles without a year or number, such as MLA, and footnote styles such as Chicago notes.
- Citations that fit several references, such as two papers by Watson and others from 2016. Use 2016a and 2016b to tell them apart.
- Abbreviations that differ from the reference list, such as `(WHO, 2021)` when the entry only says "World Health Organization". These are listed at the end.

## What changed

### 1.2.0 (December 2026)

- Added a choice of citation style, by number, style name or journal name.
- Added a choice between blue links and the citation's normal look. Blue is now the default.
- "Watson and others (2016)": the names are now clickable, not only the year.
- Author-date citations are now linked when the reference list is numbered.
- Added support for typed numbers in round brackets, `(1)`.

### 1.1.0 (December 2026)

- Fixed links that could go to the wrong author-date reference:
  - a year inside a DOI, web address or page range is no longer read as the publication year
  - "Smith & Jones (2020)" no longer links to "Jones (2020)"
  - "van der Berg" and "Berg" are told apart
  - citations that fit several references are reported instead of linked to the first one
- Citations typed by hand are now linked even if the document also has Mendeley, Zotero, EndNote or Word citations.
- Typed citations in footnotes and endnotes, and typed ones with pages such as `[4, p. 12]`, are now linked.
- Typed author-date citations with no matching reference are now listed.
- `RemoveCitationLinks` no longer records its removals as tracked changes.

### 1.0.0 (October 2026)

- First version of `CitationLinker.bas`.

## Using the original macro

Import `LinkMendeleyCitations_Fixed.bas`, run `LinkMendeleyCitations_Try2`, and check the Immediate window (`Ctrl+G`) for diagnostic messages.

## License
GNU General Public License v3.0
> This software is free: you can redistribute it and/or modify it under the terms of the GPL-3.0.
