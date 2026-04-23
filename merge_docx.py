"""Merge multiple Word (.docx) files into a single .docx file.

The files are merged in the order indicated by the leading digit(s) in
each file name (e.g. ``1_intro.docx``, ``2_body.docx``,
``3_conclusion.docx``). If a file name does not start with a digit, its
first character is used as the sort key, matching the task specification
that "the first character in file names will represent an ascending
order of numbers, indicating the merge order".

The merger preserves each source document's formatting, styles,
numbering, images and – crucially – its *page layout* (page size,
margins, orientation, columns, ...) by wrapping every document in its
own Word section. Section breaks (``w:type = nextPage``) are inserted
between documents so that each one keeps its own section properties
(``w:sectPr``) in the merged result.

Usage
-----

Command line::

    python merge_docx.py 1_first.docx 2_second.docx 3_third.docx -o merged.docx

You may also pass a directory; every ``.docx`` inside will be merged::

    python merge_docx.py ./input_folder -o merged.docx

Programmatic::

    from merge_docx import merge_docx_files
    merge_docx_files(["1_intro.docx", "2_body.docx"], "merged.docx")
"""

from __future__ import annotations

import argparse
import copy
import os
import re
import sys
from typing import Iterable, List, Sequence

from docx import Document
from docx.oxml.ns import qn
from docxcompose.composer import Composer


_LEADING_NUMBER_RE = re.compile(r"^\s*(\d+)")


def _sort_key(path: str) -> tuple:
    """Return the sort key for ``path`` based on its file name.

    The task specifies that *the first character* of each file name
    encodes the merge order. To also behave naturally when multi-digit
    prefixes are used (so that ``10_chapter.docx`` comes after
    ``9_chapter.docx``) we first read a run of leading digits; if none
    are present we fall back to the first character.
    """

    name = os.path.basename(path)
    match = _LEADING_NUMBER_RE.match(name)
    if match:
        return (0, int(match.group(1)), name.lower())
    first_char = name[:1]
    return (1, first_char, name.lower())


def _order_files(paths: Iterable[str]) -> List[str]:
    return sorted(paths, key=_sort_key)


def _expand_inputs(inputs: Sequence[str]) -> List[str]:
    """Expand any directory entry in ``inputs`` to the ``.docx`` it contains."""

    expanded: List[str] = []
    for item in inputs:
        if os.path.isdir(item):
            for entry in os.listdir(item):
                if entry.lower().endswith(".docx") and not entry.startswith("~$"):
                    expanded.append(os.path.join(item, entry))
        else:
            expanded.append(item)
    return expanded


def _ensure_section_type(sect_pr, value: str) -> None:
    """Ensure ``sect_pr`` carries a ``w:type`` child with ``w:val=value``."""

    type_el = sect_pr.find(qn("w:type"))
    if type_el is None:
        type_el = sect_pr.makeelement(qn("w:type"), {qn("w:val"): value})
        sect_pr.insert(0, type_el)
    else:
        type_el.set(qn("w:val"), value)


def _strip_header_footer_refs(sect_pr) -> None:
    """Remove header/footer references from ``sect_pr``.

    These reference other parts of the source package by relationship
    id. Copying them verbatim into the merged document would leave
    dangling rIds, so we strip them. Page geometry (``w:pgSz``,
    ``w:pgMar``, ``w:cols``, ``w:orient``, ...) is preserved.
    """

    for tag in ("w:headerReference", "w:footerReference"):
        for ref in list(sect_pr.findall(qn(tag))):
            sect_pr.remove(ref)


def _close_current_section(base_doc) -> None:
    """Turn the body-level ``sectPr`` into a paragraph-level section break.

    After this call, whatever content currently lives in ``base_doc``
    is terminated by a paragraph that carries the (now relocated) section
    properties, marked as a page-break section. The body no longer has a
    trailing ``sectPr`` – the caller is expected to put the next one
    there before appending more content.
    """

    body = base_doc.element.body
    old_sect_pr = body.find(qn("w:sectPr"))
    if old_sect_pr is None:
        return
    body.remove(old_sect_pr)

    _ensure_section_type(old_sect_pr, "nextPage")

    paragraph = base_doc.add_paragraph()
    paragraph._p.get_or_add_pPr().append(old_sect_pr)


def _set_body_section(base_doc, source_doc) -> None:
    """Set the body-level section properties of ``base_doc`` from ``source_doc``."""

    body = base_doc.element.body
    existing = body.find(qn("w:sectPr"))
    if existing is not None:
        body.remove(existing)

    source_sect_pr = source_doc.element.body.find(qn("w:sectPr"))
    if source_sect_pr is None:
        return

    new_sect_pr = copy.deepcopy(source_sect_pr)
    _strip_header_footer_refs(new_sect_pr)
    body.append(new_sect_pr)


def merge_docx_files(input_paths: Sequence[str], output_path: str) -> str:
    """Merge ``input_paths`` into one ``.docx`` written to ``output_path``.

    Parameters
    ----------
    input_paths:
        Paths to ``.docx`` files. Directories are expanded to the
        ``.docx`` files they contain. The final order is decided by
        :func:`_sort_key` (leading digits in the file name, falling back
        to the first character).
    output_path:
        Destination file.

    Returns
    -------
    str
        The absolute path of the written file.
    """

    files = _expand_inputs(list(input_paths))
    if not files:
        raise ValueError("No .docx files were provided.")

    missing = [f for f in files if not os.path.isfile(f)]
    if missing:
        raise FileNotFoundError(
            "The following input files do not exist: " + ", ".join(missing)
        )

    ordered = _order_files(files)

    base_doc = Document(ordered[0])
    composer = Composer(base_doc)

    for next_path in ordered[1:]:
        next_doc = Document(next_path)

        _close_current_section(base_doc)
        _set_body_section(base_doc, next_doc)

        composer.append(next_doc)

    output_dir = os.path.dirname(os.path.abspath(output_path))
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)

    composer.save(output_path)
    return os.path.abspath(output_path)


def _build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Merge multiple .docx files into a single .docx, preserving "
            "each document's formatting and page layout. The merge order "
            "is determined by the leading digit(s) in each file name."
        )
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        help=(
            "Paths to .docx files, or directories containing them. When a "
            "directory is given, every .docx it contains is merged."
        ),
    )
    parser.add_argument(
        "-o",
        "--output",
        default="merged.docx",
        help="Output .docx path (default: ./merged.docx).",
    )
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    args = _build_arg_parser().parse_args(argv)
    try:
        files = _expand_inputs(list(args.inputs))
        out = merge_docx_files(args.inputs, args.output)
    except (ValueError, FileNotFoundError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1

    print(f"Merged {len(files)} file(s) into {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
