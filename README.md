# Word Citation Linker (VBA)

VBA macros for Microsoft Word that turn in-text citations into clickable links that jump to the matching entry in the reference list.

## Which file should I use?

| File | Use it for |
|---|---|
| **`CitationLinker.bas`** (recommended) | Any citation style, including numbered ones such as IEEE. Works with Mendeley Cite, the Mendeley Desktop plugin, Zotero, EndNote, Word's own citations, and citations typed by hand. Runs on Windows and Mac. |
| `LinkMendeleyCitations_Fixed.bas` (original) | Mendeley author-date styles (APA, Harvard) on Windows only. It matches citations by surname and year, so it does not work for numbered styles like IEEE `[1]`. |

## What CitationLinker handles

- **Numbered styles:** IEEE `[1]`, `[1]–[3]`, `[2, 5–7]`, Vancouver `1.`, and superscript numbers like `1,3–5` (Nature, AMA, ACS). Page and figure numbers such as `[4, p. 12]` are not treated as references. Reference lists numbered with Word's automatic numbering, or laid out in a table, also work.
- **Author-date styles:** APA, Harvard, Chicago and similar, including `2020a`/`2020b`, `n.d.`, `in press`, narrative citations like "Smith (2020)", and groups like `(Smith, 2019, 2020; Lee & Kim, 2021)`.
- Citations in footnotes and endnotes.
- Links keep the citation's original colour, and hovering over a citation shows the full reference.
- It is safe to run more than once. `RemoveCitationLinks` removes everything it added.

## How to use

1. Finish all your citing first and keep a backup copy of the document.
2. In Word, open the VBA editor: `Alt+F11` on Windows, or **Tools › Macro › Visual Basic Editor** on Mac.
3. Choose **Insert › Module** and paste in the whole contents of `CitationLinker.bas` (or use **File › Import File**).
4. Back in Word, go to **View › Macros**, choose **LinkCitations**, and click **Run**. A message shows how many links were made and lists any citations it could not match.
5. If it says it can't find the reference list, select the whole reference list with the mouse and run it again.
6. Save as `.docx` to keep the links without the macro, or `.docm` to keep the macro too.

Ctrl+Click (Cmd+Click on Mac) a citation to jump to its reference.

**Important:** Mendeley, Zotero and EndNote rewrite citations whenever they refresh them, which removes the links. Run the macro as your last step before submitting, and run it again after any refresh.

## Options

At the top of `CitationLinker.bas`:

- `KEEP_ORIGINAL_LOOK` – `True` keeps citations looking as they did; `False` shows them as blue underlined links.
- `SHOW_TOOLTIP` – `True` shows the full reference when hovering over a citation.

## Using the original macro

Import `LinkMendeleyCitations_Fixed.bas`, run `LinkMendeleyCitations_Try2`, and check the Immediate window (`Ctrl+G`) for diagnostic messages.

## License
GNU General Public License v3.0
> This software is free: you can redistribute it and/or modify it under the terms of the GPL-3.0.
