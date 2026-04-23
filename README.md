# docx merger

A small Python utility that merges several Word (`.docx`) files into a
single `.docx`, preserving each source document's formatting and page
layout.

## How the merge order is determined

Files are merged in the order encoded by the **leading digit(s) in each
file name**, as specified by the task. For example, with these inputs:

```
3_conclusion.docx
1_intro.docx
2_body.docx
```

the merged document will contain `1_intro.docx`, then `2_body.docx`,
then `3_conclusion.docx`.

Multi-digit prefixes work naturally — `10_chapter.docx` comes after
`9_chapter.docx`. If a file name does not start with a digit, the first
character of the file name is used as the sort key instead.

## Preserving per-document formatting

Each input document's text, styles, numbering, images and section
properties are carried over. Between documents a section break of type
`nextPage` is inserted, so that per-document page settings — page
size, margins, orientation, columns, and so on — remain independent in
the merged result. This means a portrait document followed by a
landscape one will keep both orientations in the combined file.

## Installation

```bash
pip install -r requirements.txt
```

Dependencies:

- [`python-docx`](https://pypi.org/project/python-docx/)
- [`docxcompose`](https://pypi.org/project/docxcompose/)

## Usage

### Command line

Merge individual files:

```bash
python merge_docx.py 1_intro.docx 2_body.docx 3_conclusion.docx -o merged.docx
```

Merge every `.docx` in a folder:

```bash
python merge_docx.py ./my_folder -o merged.docx
```

If `-o / --output` is omitted, the result is written to `./merged.docx`.

### Programmatic

```python
from merge_docx import merge_docx_files

merge_docx_files(
    ["1_intro.docx", "2_body.docx", "3_conclusion.docx"],
    "merged.docx",
)
```

## Notes and caveats

- Header/footer references are stripped from each appended section's
  properties because they point to parts of the source package by
  relationship id. The main document's headers/footers are kept.
- `.docx` files whose name starts with `~$` (Word lock files) are
  ignored when expanding a directory input.
