"""Word automation MCP server for Windows.

This server uses Microsoft Word COM automation. It is designed for deep
.docx editing: bookmarks, real REF cross-references, content controls,
dropdowns, tables, styles, page setup, headers, and general formatting.

Run directly:
    python server.py

It speaks MCP over stdio by default.
"""

from __future__ import annotations

import functools
import os
import re
import zipfile
from typing import Any, Callable

import pythoncom
import win32com.client as win32
from mcp.server.mcpserver import MCPServer
from win32com.client import gencache

SERVER_NAME = "word-automation-mcp"
SERVER_VERSION = "1.1.0"

server = MCPServer(
    name=SERVER_NAME,
    title="Word automation MCP server",
    description=(
        "Deep Microsoft Word .docx editing through Word COM automation. "
        "Use word_open_document first, then pass the returned doc_key to other tools."
    ),
    version=SERVER_VERSION,
)

_WORD_APP: Any | None = None
_DOCS: dict[str, Any] = {}

# Word constants used by the tools.
WD_COLLAPSE_START = 1
WD_COLLAPSE_END = 0
WD_FIND_STOP = 0
WD_FIND_CONTINUE = 1
WD_REPLACE_ONE = 1
WD_REPLACE_ALL = 2
WD_FIELD_REF = 3
WD_FIELD_EMPTY = -1
WD_CONTENT_CONTROL_DROPDOWN = 4
WD_CONTENT_CONTROL_COMBO = 3
WD_HEADER_FOOTER_PRIMARY = 1
WD_SECTION_BREAK_NEXT_PAGE = 2
WD_PAGE_BREAK = 7
WD_SAVE_CHANGES = -1
WD_DO_NOT_SAVE_CHANGES = 0
WD_FORMAT_XML_DOCUMENT = 12

CONTROL_TYPES: dict[str, int] = {
    "text": 1,
    "picture": 2,
    "combo": 3,
    "combobox": 3,
    "combo_box": 3,
    "dropdown": 4,
    "drop_down": 4,
    "dropdownlist": 4,
    "buildingblock": 5,
    "date": 6,
    "group": 7,
    "checkbox": 8,
    "repeating": 9,
    "richtext": 10,
    "rich_text": 10,
}

CONTROL_TYPE_NAMES = {
    1: "text",
    2: "picture",
    3: "combo_box",
    4: "dropdown",
    5: "building_block",
    6: "date",
    7: "group",
    8: "checkbox",
    9: "repeating_section",
    10: "rich_text",
}

ALIGNMENTS = {
    "left": 0,
    "center": 1,
    "right": 2,
    "justify": 3,
    "distribute": 4,
}

HIGHLIGHTS = {
    "none": 0,
    "black": 1,
    "blue": 2,
    "cyan": 3,
    "green": 4,
    "magenta": 5,
    "red": 6,
    "yellow": 7,
    "white": 8,
    "darkblue": 9,
    "darkcyan": 10,
    "darkgreen": 11,
    "darkmagenta": 12,
    "darkred": 13,
    "darkyellow": 14,
    "gray": 15,
    "lightgray": 16,
}

BORDER_EDGES = {
    "top": -1,
    "left": -2,
    "bottom": -3,
    "right": -4,
    "horizontal": -5,
    "vertical": -6,
    "diagonal_down": -7,
    "diagonal_up": -8,
}


def _ok(**data: Any) -> dict[str, Any]:
    return {"ok": True, **data}


def _err(message: str) -> dict[str, Any]:
    return {"ok": False, "error": message}


def exposed(name: str, description: str) -> Callable[[Callable[..., Any]], Callable[..., Any]]:
    """Register a synchronous implementation as an async MCP tool.

    Keeping the implementation synchronous and the MCP wrapper asynchronous
    makes all COM calls run on the event-loop thread where COM was initialized.
    """

    def decorate(fn: Callable[..., Any]) -> Callable[..., Any]:
        @functools.wraps(fn)
        async def wrapper(*args: Any, **kwargs: Any) -> dict[str, Any]:
            try:
                return fn(*args, **kwargs)
            except Exception as exc:  # noqa: BLE001 - tool boundary must report errors
                return _err(f"{type(exc).__name__}: {exc}")

        return server.tool(name=name, description=description)(wrapper)

    return decorate


def _word() -> Any:
    global _WORD_APP
    if _WORD_APP is None:
        # Early-bound dispatch gives full access to Word shape and picture
        # properties. Property spelling is case-sensitive with this mode.
        _WORD_APP = gencache.EnsureDispatch("Word.Application")
        _WORD_APP.Visible = False
        _WORD_APP.DisplayAlerts = 0
    return _WORD_APP


def _doc(doc_key: str = "active") -> Any:
    if not _DOCS:
        raise RuntimeError("No document is open. Call word_open_document first.")
    key = doc_key or "active"
    if key in _DOCS:
        return _DOCS[key]
    if key == "active" and len(_DOCS) == 1:
        return next(iter(_DOCS.values()))
    raise KeyError(f"Unknown doc_key {key!r}. Open keys: {sorted(_DOCS)}")


def _validate_bookmark_name(name: str) -> str:
    value = str(name).strip()
    if not value:
        raise ValueError("Bookmark name cannot be empty.")
    if len(value) > 40:
        raise ValueError("Word bookmark names cannot be longer than 40 characters.")
    if not re.match(r"^[A-Za-z][A-Za-z0-9_]*$", value):
        raise ValueError(
            "Word bookmark names must start with a letter and contain only letters, digits, and underscores."
        )
    return value


def _color(value: Any) -> int | None:
    if value is None:
        return None
    if isinstance(value, int):
        return value
    text = str(value).strip().lower().lstrip("#")
    named = {
        "black": 0x000000,
        "white": 0xFFFFFF,
        "red": 0x0000FF,
        "green": 0x008000,
        "blue": 0xFF0000,
        "yellow": 0x00FFFF,
        "orange": 0x00A5FF,
        "purple": 0x800080,
        "gray": 0x808080,
        "navy": 0x000080,
    }
    if text in named:
        return named[text]
    if len(text) == 6:
        r, g, b = int(text[0:2], 16), int(text[2:4], 16), int(text[4:6], 16)
        return r + (g << 8) + (b << 16)
    raise ValueError(f"Cannot parse colour {value!r}. Use #RRGGBB or a named colour.")


def _alignment(value: Any) -> int | None:
    if value is None:
        return None
    if isinstance(value, int):
        return value
    text = str(value).strip().lower()
    if text not in ALIGNMENTS:
        raise ValueError(f"Unknown alignment {value!r}. Use left, center, right, justify, or distribute.")
    return ALIGNMENTS[text]


def _highlight(value: Any) -> int | None:
    if value is None:
        return None
    if isinstance(value, int):
        return value
    text = str(value).strip().lower()
    if text not in HIGHLIGHTS:
        raise ValueError(f"Unknown highlight {value!r}.")
    return HIGHLIGHTS[text]


def _cell_range(cell: Any) -> Any:
    r = cell.Range.Duplicate
    if r.End > r.Start:
        r.End -= 1  # remove Word's end-of-cell marker
    return r


def _clean_cell_text(cell: Any) -> str:
    text = cell.Range.Text
    return text.replace("\r\x07", "").replace("\r", " ").strip()


def _resolve_anchor(doc: Any, anchor: dict[str, Any] | None) -> Any:
    """Resolve a document location to a Word Range.

    Supported anchor shapes:
      {"type": "start"}
      {"type": "end"}
      {"type": "text", "text": "...", "occurrence": 1, "include": true}
      {"type": "paragraph", "index": 12, "include": true}
      {"type": "bookmark", "name": "BookmarkName", "include": true}
      {"type": "cell", "table": 2, "row": 2, "column": 2}
      {"type": "range", "start": 100, "end": 140}
    """
    a = anchor or {"type": "end"}
    kind = str(a.get("type", "end")).strip().lower()

    if kind == "start":
        return doc.Range(0, 0)

    if kind == "end":
        r = doc.Content.Duplicate
        r.Collapse(WD_COLLAPSE_END)
        return r

    if kind == "range":
        start = int(a["start"])
        end = int(a.get("end", start))
        return doc.Range(start, end)

    if kind == "paragraph":
        index = int(a["index"])
        r = doc.Paragraphs(index).Range.Duplicate
        if not bool(a.get("include", True)):
            r.Collapse(WD_COLLAPSE_START)
        return r

    if kind == "bookmark":
        name = _validate_bookmark_name(a["name"])
        r = doc.Bookmarks(name).Range.Duplicate
        if not bool(a.get("include", True)):
            r.Collapse(WD_COLLAPSE_START)
        return r

    if kind == "cell":
        table_index = int(a["table"])
        row = int(a["row"])
        column = int(a["column"])
        return _cell_range(doc.Tables(table_index).Cell(row, column))

    if kind == "text":
        needle = str(a["text"])
        occurrence = int(a.get("occurrence", 1))
        if occurrence < 1:
            raise ValueError("occurrence must be 1 or greater.")
        # Word Find works reliably when the search range is collapsed and
        # advanced to the end of each match. A fresh Range(start, end)
        # can repeat the same match inside tables.
        r = doc.Range(0, 0)
        for _ in range(occurrence):
            find = r.Find
            find.ClearFormatting()
            find.Text = needle
            find.Forward = True
            find.Wrap = WD_FIND_STOP
            find.Format = False
            find.MatchCase = bool(a.get("match_case", False))
            find.MatchWholeWord = bool(a.get("whole_word", False))
            find.MatchWildcards = bool(a.get("wildcards", False))
            if not find.Execute():
                raise ValueError(f"Text {needle!r} was not found for occurrence {occurrence}.")
            if _ < occurrence - 1:
                r.Collapse(WD_COLLAPSE_END)
        if not bool(a.get("include", True)):
            r.Collapse(WD_COLLAPSE_START)
        return r

    if kind in ("header", "footer"):
        section_index = int(a.get("section", 1))
        story_index = int(a.get("index", WD_HEADER_FOOTER_PRIMARY))
        section = doc.Sections(section_index)
        story = section.Headers(story_index) if kind == "header" else section.Footers(story_index)
        r = story.Range.Duplicate
        if not bool(a.get("include", True)):
            r.Collapse(WD_COLLAPSE_START)
        return r

    raise ValueError(f"Unknown anchor type {kind!r}.")


def _resolve_control(doc: Any, control: str | int) -> Any:
    if isinstance(control, int):
        return doc.ContentControls(control)
    text = str(control).strip()
    if text.isdigit():
        return doc.ContentControls(int(text))

    if text.lower().startswith("tag="):
        wanted = text[4:].strip()
        field = "tag"
    elif text.lower().startswith("title="):
        wanted = text[6:].strip()
        field = "title"
    else:
        wanted = text
        field = "either"

    matches: list[Any] = []
    for i in range(1, doc.ContentControls.Count + 1):
        cc = doc.ContentControls(i)
        title = str(cc.Title or "")
        tag = str(cc.Tag or "")
        if (field == "tag" and tag == wanted) or (field == "title" and title == wanted):
            return cc
        if field == "either" and (tag == wanted or title == wanted):
            matches.append(cc)
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        raise ValueError(f"More than one content control matches {control!r}. Use tag= or title=.")
    raise KeyError(f"No content control matches {control!r}.")


def _control_info(doc: Any, cc: Any, index: int) -> dict[str, Any]:
    kind = int(cc.Type)
    info: dict[str, Any] = {
        "index": index,
        "type": CONTROL_TYPE_NAMES.get(kind, str(kind)),
        "type_code": kind,
        "title": str(cc.Title or ""),
        "tag": str(cc.Tag or ""),
        "id": str(getattr(cc, "ID", "") or ""),
        "text": str(cc.Range.Text).replace("\r", " ")[:500],
        "start": int(cc.Range.Start),
        "end": int(cc.Range.End),
        "in_table": bool(cc.Range.Information(12)),
    }
    if kind in (3, 4):
        entries = []
        for j in range(1, cc.DropdownListEntries.Count + 1):
            entry = cc.DropdownListEntries(j)
            selected = False
            try:
                selected = bool(entry.Selected)
            except Exception:
                pass
            entries.append({"text": str(entry.Text), "value": str(entry.Value or ""), "selected": selected})
        info["entries"] = entries
        chosen = next((e["text"] for e in entries if e["selected"]), "")
        info["selected"] = chosen or info["text"]
    return info


def _set_dropdown_entries(cc: Any, choices: list[str], default_choice: str | None = None) -> None:
    if not choices:
        raise ValueError("At least one dropdown choice is required.")
    cc.DropdownListEntries.Clear()
    for i, text in enumerate(choices, start=1):
        # A unique Value is required by Word even when Text values are unique.
        cc.DropdownListEntries.Add(Text=str(text), Value=str(i))
    if default_choice is not None:
        for i, text in enumerate(choices, start=1):
            if text == default_choice:
                cc.DropdownListEntries(i).Select()
                break
        else:
            raise ValueError(f"Default choice {default_choice!r} is not in the choices list.")


def _set_cell_padding(cell: Any, padding: float) -> None:
    cell.TopPadding = padding
    cell.BottomPadding = padding
    cell.LeftPadding = padding
    cell.RightPadding = padding


# ---------------------------------------------------------------------------
# Document lifecycle and inspection
# ---------------------------------------------------------------------------


@exposed("word_open_document", "Open a .docx file in Word and keep it available under a doc_key.")
def word_open_document(
    path: str,
    doc_key: str = "active",
    read_only: bool = False,
    visible: bool = False,
) -> dict[str, Any]:
    full_path = os.path.abspath(os.path.expanduser(path))
    if not os.path.isfile(full_path):
        raise FileNotFoundError(full_path)
    app = _word()
    app.Visible = visible
    if doc_key in _DOCS:
        try:
            _DOCS[doc_key].Close(WD_DO_NOT_SAVE_CHANGES)
        except Exception:
            pass
    doc = app.Documents.Open(
        full_path,
        ConfirmConversions=False,
        ReadOnly=read_only,
        AddToRecentFiles=False,
        Visible=visible,
    )
    _DOCS[doc_key] = doc
    return _ok(doc_key=doc_key, path=full_path, name=str(doc.Name), read_only=bool(doc.ReadOnly))


@exposed("word_close_document", "Close an open document. Set save=true to save changes first.")
def word_close_document(doc_key: str = "active", save: bool = False) -> dict[str, Any]:
    doc = _doc(doc_key)
    path = str(doc.FullName)
    doc.Close(WD_SAVE_CHANGES if save else WD_DO_NOT_SAVE_CHANGES)
    _DOCS.pop(doc_key, None)
    return _ok(closed=doc_key, path=path, saved=save)


@exposed("word_list_documents", "List documents currently open in this MCP server.")
def word_list_documents() -> dict[str, Any]:
    items = []
    for key, doc in _DOCS.items():
        items.append(
            {
                "doc_key": key,
                "name": str(doc.Name),
                "path": str(doc.FullName),
                "saved": bool(doc.Saved),
            }
        )
    return _ok(documents=items)


@exposed("word_save_document", "Save a document. Use path to save a copy under a new name.")
def word_save_document(doc_key: str = "active", path: str | None = None) -> dict[str, Any]:
    doc = _doc(doc_key)
    if path:
        full_path = os.path.abspath(os.path.expanduser(path))
        doc.SaveAs2(full_path, FileFormat=WD_FORMAT_XML_DOCUMENT)
    else:
        doc.Save()
        full_path = str(doc.FullName)
    return _ok(path=full_path, saved=True)


@exposed("word_get_document_info", "Get counts and basic properties of an open document.")
def word_get_document_info(doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    built_in = doc.BuiltInDocumentProperties
    def prop(name: str) -> str:
        try:
            return str(built_in(name).Value or "")
        except Exception:
            return ""

    return _ok(
        doc_key=doc_key,
        name=str(doc.Name),
        path=str(doc.FullName),
        saved=bool(doc.Saved),
        read_only=bool(doc.ReadOnly),
        paragraphs=int(doc.Paragraphs.Count),
        tables=int(doc.Tables.Count),
        bookmarks=int(doc.Bookmarks.Count),
        content_controls=int(doc.ContentControls.Count),
        fields=int(doc.Fields.Count),
        sections=int(doc.Sections.Count),
        revisions=int(doc.Revisions.Count),
        pages=int(doc.ComputeStatistics(2)),
        words=int(doc.ComputeStatistics(0)),
        characters=int(doc.ComputeStatistics(3)),
        title=prop("Title"),
        author=prop("Author"),
        subject=prop("Subject"),
    )


@exposed("word_get_text", "Read all text, or a character range, from the document.")
def word_get_text(doc_key: str = "active", start: int | None = None, end: int | None = None, limit: int = 50000) -> dict[str, Any]:
    doc = _doc(doc_key)
    if start is None and end is None:
        text = str(doc.Content.Text)
    else:
        start = int(start or 0)
        end = int(end if end is not None else doc.Content.End)
        text = str(doc.Range(start, end).Text)
    truncated = len(text) > limit
    return _ok(text=text[:limit], truncated=truncated, length=len(text))


@exposed("word_find_text", "Find text. Returns Word character positions and page numbers.")
def word_find_text(
    text: str,
    doc_key: str = "active",
    match_case: bool = False,
    whole_word: bool = False,
    wildcards: bool = False,
    limit: int = 100,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    needle = str(text)
    if not needle:
        raise ValueError("text cannot be empty.")
    r = doc.Range(0, 0)
    matches: list[dict[str, Any]] = []
    while len(matches) < limit:
        find = r.Find
        find.ClearFormatting()
        find.Text = needle
        find.Forward = True
        find.Wrap = WD_FIND_STOP
        find.Format = False
        find.MatchCase = match_case
        find.MatchWholeWord = whole_word
        find.MatchWildcards = wildcards
        if not find.Execute():
            break
        matches.append(
            {
                "start": int(r.Start),
                "end": int(r.End),
                "text": str(r.Text),
                "paragraph": int(doc.Range(0, r.Start).Paragraphs.Count),
                "page": int(r.Information(3)),
            }
        )
        r.Collapse(WD_COLLAPSE_END)
    return _ok(matches=matches, count=len(matches), truncated=len(matches) >= limit)


@exposed("word_list_paragraphs", "List paragraph text and style, with optional start/count paging.")
def word_list_paragraphs(doc_key: str = "active", start: int = 1, count: int = 100) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    end = min(int(start) + int(count) - 1, int(doc.Paragraphs.Count))
    for i in range(max(1, int(start)), end + 1):
        p = doc.Paragraphs(i)
        try:
            style = str(p.Style.NameLocal)
        except Exception:
            style = str(p.Style)
        items.append(
            {
                "index": i,
                "style": style,
                "text": str(p.Range.Text).replace("\r", " ").strip(),
                "start": int(p.Range.Start),
                "end": int(p.Range.End),
            }
        )
    return _ok(paragraphs=items, returned=len(items), total=int(doc.Paragraphs.Count))


@exposed("word_get_outline", "List paragraphs that have an outline level, useful for document structure.")
def word_get_outline(doc_key: str = "active", max_level: int = 9, limit: int = 300) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, int(doc.Paragraphs.Count) + 1):
        if len(items) >= limit:
            break
        p = doc.Paragraphs(i)
        try:
            level = int(p.OutlineLevel)
        except Exception:
            continue
        if level <= max_level:
            items.append(
                {
                    "index": i,
                    "level": level,
                    "text": str(p.Range.Text).replace("\r", " ").strip()[:300],
                    "start": int(p.Range.Start),
                }
            )
    return _ok(outline=items, returned=len(items))


@exposed("word_get_styles", "List available styles, optionally filtered by style type.")
def word_get_styles(doc_key: str = "active", style_type: str | None = None, limit: int = 500) -> dict[str, Any]:
    doc = _doc(doc_key)
    wanted = None
    if style_type:
        mapping = {"paragraph": 1, "character": 2, "table": 3, "list": 4}
        key = style_type.strip().lower()
        if key not in mapping:
            raise ValueError(f"Unknown style_type {style_type!r}.")
        wanted = mapping[key]
    items = []
    for i in range(1, int(doc.Styles.Count) + 1):
        if len(items) >= limit:
            break
        style = doc.Styles(i)
        try:
            kind = int(style.Type)
        except Exception:
            continue
        if wanted is not None and kind != wanted:
            continue
        items.append({"name": str(style.NameLocal), "type": kind})
    return _ok(styles=items, returned=len(items))


# ---------------------------------------------------------------------------
# Bookmarks and fields
# ---------------------------------------------------------------------------


@exposed("word_list_bookmarks", "List bookmarks and the text they contain.")
def word_list_bookmarks(doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, int(doc.Bookmarks.Count) + 1):
        bm = doc.Bookmarks(i)
        items.append(
            {
                "name": str(bm.Name),
                "text": str(bm.Range.Text).replace("\r", " ")[:500],
                "start": int(bm.Range.Start),
                "end": int(bm.Range.End),
            }
        )
    return _ok(bookmarks=items, count=len(items))


@exposed("word_get_bookmark_text", "Get the exact text inside a bookmark.")
def word_get_bookmark_text(name: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    bm = doc.Bookmarks(_validate_bookmark_name(name))
    return _ok(
        name=str(bm.Name),
        text=str(bm.Range.Text),
        start=int(bm.Range.Start),
        end=int(bm.Range.End),
        length=len(str(bm.Range.Text)),
    )


@exposed("word_insert_bookmark", "Insert a bookmark at an anchor. Anchor supports text, paragraph, cell, bookmark, range, start, or end.")
def word_insert_bookmark(name: str, doc_key: str = "active", anchor: dict[str, Any] | None = None) -> dict[str, Any]:
    doc = _doc(doc_key)
    safe_name = _validate_bookmark_name(name)
    r = _resolve_anchor(doc, anchor)
    bm = doc.Bookmarks.Add(safe_name, r)
    return _ok(name=str(bm.Name), text=str(bm.Range.Text), start=int(bm.Range.Start), end=int(bm.Range.End))


@exposed("word_delete_bookmark", "Delete a bookmark while keeping its text.")
def word_delete_bookmark(name: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    bm = doc.Bookmarks(_validate_bookmark_name(name))
    text = str(bm.Range.Text)
    bm.Delete()
    return _ok(deleted=name, kept_text=text)


@exposed("word_insert_cross_reference", "Insert a real Word REF field that points to a bookmark and updates when the target changes.")
def word_insert_cross_reference(
    bookmark_name: str,
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    hyperlink: bool = True,
    prefix: str = "",
    suffix: str = "",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    target = _validate_bookmark_name(bookmark_name)
    if not doc.Bookmarks.Exists(target):
        raise KeyError(f"Bookmark {target!r} does not exist.")
    r = _resolve_anchor(doc, anchor)
    r.Collapse(WD_COLLAPSE_END)
    if prefix:
        r.InsertAfter(prefix)
        r.Collapse(WD_COLLAPSE_END)
    # With wdFieldRef, Word supplies the REF keyword itself.
    code = f"{target} \\h" if hyperlink else target
    field = doc.Fields.Add(r, WD_FIELD_REF, code, False)
    field.Update()
    if suffix:
        # Insert after the field-end character. Inserting at Result.End would
        # place the text inside the field, where the next field update erases it.
        after = doc.Range(field.Result.End + 1, field.Result.End + 1)
        after.Text = suffix
    return _ok(
        code=str(field.Code.Text),
        result=str(field.Result.Text) + suffix,
        field_result=str(field.Result.Text),
        bookmark=target,
    )


@exposed("word_insert_field", "Insert a generic Word field from a field code, for example PAGE or REF Bookmark \\h.")
def word_insert_field(
    field_code: str,
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    display_text: str = "",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    r.Collapse(WD_COLLAPSE_END)
    field = doc.Fields.Add(r, WD_FIELD_EMPTY, field_code, False)
    if display_text:
        field.Result.Text = display_text
    return _ok(code=str(field.Code.Text), result=str(field.Result.Text))


@exposed("word_update_fields", "Update all fields in the document body, headers, and footers.")
def word_update_fields(doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    count = 0
    try:
        doc.Fields.Update()
        count += int(doc.Fields.Count)
    except Exception:
        pass
    for s in range(1, int(doc.Sections.Count) + 1):
        section = doc.Sections(s)
        for family in (section.Headers, section.Footers):
            for idx in range(1, int(family.Count) + 1):
                try:
                    family(idx).Range.Fields.Update()
                    count += int(family(idx).Range.Fields.Count)
                except Exception:
                    pass
    return _ok(updated_attempted=count)


@exposed("word_list_fields", "List fields with their field codes and current results.")
def word_list_fields(doc_key: str = "active", limit: int = 300) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, min(int(doc.Fields.Count), limit) + 1):
        f = doc.Fields(i)
        items.append({"index": i, "code": str(f.Code.Text), "result": str(f.Result.Text)})
    return _ok(fields=items, count=len(items))


# ---------------------------------------------------------------------------
# Content controls and dropdowns
# ---------------------------------------------------------------------------


@exposed("word_list_content_controls", "List all content controls, including dropdown choices and selected values.")
def word_list_content_controls(doc_key: str = "active", limit: int = 300) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, min(int(doc.ContentControls.Count), limit) + 1):
        items.append(_control_info(doc, doc.ContentControls(i), i))
    return _ok(content_controls=items, count=len(items))


@exposed("word_get_content_control", "Get one content control by numeric index, tag, or title. Prefix with tag= or title= to disambiguate.")
def word_get_content_control(control: str | int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    cc = _resolve_control(doc, control)
    info = _control_info(doc, cc, 0)
    return _ok(content_control=info)


@exposed("word_insert_dropdown", "Insert a dropdown content control at an anchor with custom choices.")
def word_insert_dropdown(
    choices: list[str],
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    title: str = "",
    tag: str = "",
    default_choice: str | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    r.Collapse(WD_COLLAPSE_END)
    cc = doc.ContentControls.Add(WD_CONTENT_CONTROL_DROPDOWN, r)
    cc.Title = title
    cc.Tag = tag
    _set_dropdown_entries(cc, [str(c) for c in choices], default_choice)
    index = int(doc.ContentControls.Count)
    return _ok(index=index, title=title, tag=tag, choices=list(choices), default=default_choice)


@exposed("word_set_dropdown_choices", "Replace the choices in an existing dropdown content control.")
def word_set_dropdown_choices(
    control: str | int,
    choices: list[str],
    doc_key: str = "active",
    default_choice: str | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    cc = _resolve_control(doc, control)
    if int(cc.Type) not in (3, 4):
        raise ValueError(f"Content control {control!r} is not a dropdown or combo box.")
    _set_dropdown_entries(cc, [str(c) for c in choices], default_choice)
    return _ok(control=str(control), choices=list(choices), default=default_choice)


@exposed("word_set_dropdown_value", "Select a value in a dropdown or combo-box content control.")
def word_set_dropdown_value(control: str | int, value: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    cc = _resolve_control(doc, control)
    if int(cc.Type) not in (3, 4):
        raise ValueError(f"Content control {control!r} is not a dropdown or combo box.")
    for i in range(1, int(cc.DropdownListEntries.Count) + 1):
        if str(cc.DropdownListEntries(i).Text) == value:
            cc.DropdownListEntries(i).Select()
            return _ok(control=str(control), value=value)
    raise ValueError(f"Value {value!r} is not available in the dropdown.")


@exposed("word_set_content_control_value", "Set the displayed text of a content control.")
def word_set_content_control_value(control: str | int, value: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    cc = _resolve_control(doc, control)
    if int(cc.Type) in (3, 4):
        return word_set_dropdown_value(control, value, doc_key)
    cc.Range.Text = value
    return _ok(control=str(control), value=value)


@exposed("word_set_content_control_properties", "Set a content control's title, tag, or placeholder text.")
def word_set_content_control_properties(
    control: str | int,
    doc_key: str = "active",
    title: str | None = None,
    tag: str | None = None,
    placeholder: str | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    cc = _resolve_control(doc, control)
    if title is not None:
        cc.Title = title
    if tag is not None:
        cc.Tag = tag
    if placeholder is not None:
        try:
            cc.SetPlaceholderText(None, None, placeholder)
        except Exception:
            cc.PlaceholderText.Text = placeholder
    return _ok(control=str(control), title=str(cc.Title or ""), tag=str(cc.Tag or ""))


@exposed("word_insert_content_control", "Insert a generic content control: text, plain text, combo, dropdown, date, picture, checkbox, or rich text.")
def word_insert_content_control(
    control_type: str,
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    title: str = "",
    tag: str = "",
) -> dict[str, Any]:
    key = control_type.strip().lower().replace("-", "_").replace(" ", "_")
    if key not in CONTROL_TYPES:
        raise ValueError(f"Unknown control_type {control_type!r}. Valid values: {sorted(CONTROL_TYPES)}")
    if CONTROL_TYPES[key] == WD_CONTENT_CONTROL_DROPDOWN:
        return word_insert_dropdown(
            choices=["Choose"],
            doc_key=doc_key,
            anchor=anchor,
            title=title,
            tag=tag,
            default_choice="Choose",
        )
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    r.Collapse(WD_COLLAPSE_END)
    cc = doc.ContentControls.Add(CONTROL_TYPES[key], r)
    cc.Title = title
    cc.Tag = tag
    return _ok(type=key, title=title, tag=tag)


@exposed("word_delete_content_control", "Delete a content control. By default the text inside it is kept.")
def word_delete_content_control(control: str | int, doc_key: str = "active", remove_contents: bool = False) -> dict[str, Any]:
    doc = _doc(doc_key)
    cc = _resolve_control(doc, control)
    text = str(cc.Range.Text)
    try:
        cc.Delete(remove_contents)
    except TypeError:
        cc.Delete()
    return _ok(deleted=str(control), text=text, removed_contents=remove_contents)


# ---------------------------------------------------------------------------
# Tables
# ---------------------------------------------------------------------------


@exposed("word_list_tables", "List all tables with dimensions, style, and first row text.")
def word_list_tables(doc_key: str = "active", limit: int = 200) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, min(int(doc.Tables.Count), limit) + 1):
        t = doc.Tables(i)
        try:
            style = str(t.Style.NameLocal)
        except Exception:
            style = str(t.Style)
        first = []
        try:
            for cell in t.Rows(1).Cells:
                first.append(_clean_cell_text(cell)[:100])
        except Exception:
            pass
        items.append(
            {
                "index": i,
                "rows": int(t.Rows.Count),
                "columns": int(t.Columns.Count),
                "style": style,
                "first_row": first,
                "start": int(t.Range.Start),
                "end": int(t.Range.End),
            }
        )
    return _ok(tables=items, count=len(items))


@exposed("word_get_table", "Read a table as a row/column grid.")
def word_get_table(table_index: int, doc_key: str = "active", max_rows: int = 200, max_cols: int = 50) -> dict[str, Any]:
    doc = _doc(doc_key)
    t = doc.Tables(int(table_index))
    grid = []
    for r in range(1, min(int(t.Rows.Count), max_rows) + 1):
        row = []
        for c in range(1, min(int(t.Columns.Count), max_cols) + 1):
            try:
                row.append(_clean_cell_text(t.Cell(r, c)))
            except Exception:
                row.append("")
        grid.append(row)
    try:
        style = str(t.Style.NameLocal)
    except Exception:
        style = str(t.Style)
    return _ok(table_index=table_index, rows=len(grid), columns=len(grid[0]) if grid else 0, style=style, grid=grid)


@exposed("word_insert_table", "Insert a table at an anchor.")
def word_insert_table(
    rows: int,
    columns: int,
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    style: str | None = None,
    borders: bool = True,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    r.Collapse(WD_COLLAPSE_END)
    table = doc.Tables.Add(r, int(rows), int(columns))
    if style:
        table.Style = style
    if borders:
        table.Borders.Enable = True
    return _ok(table_index=int(table.Index), rows=int(table.Rows.Count), columns=int(table.Columns.Count), style=str(table.Style.NameLocal))


@exposed("word_set_cell_text", "Set the text inside one table cell.")
def word_set_cell_text(table_index: int, row: int, column: int, text: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    cell = doc.Tables(int(table_index)).Cell(int(row), int(column))
    r = _cell_range(cell)
    r.Text = text
    return _ok(table_index=table_index, row=row, column=column, text=text)


@exposed("word_get_cell_text", "Get the text inside one table cell.")
def word_get_cell_text(table_index: int, row: int, column: int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    cell = doc.Tables(int(table_index)).Cell(int(row), int(column))
    return _ok(table_index=table_index, row=row, column=column, text=_clean_cell_text(cell))


@exposed("word_format_table", "Apply broad table design: style, borders, header row, shading, fonts, widths, padding, and alignment.")
def word_format_table(
    table_index: int,
    doc_key: str = "active",
    style: str | None = None,
    borders: bool | None = None,
    repeat_header: bool | None = None,
    autofit: bool | None = None,
    alignment: str | int | None = None,
    widths: list[float] | None = None,
    row_height: float | None = None,
    header_shading: str | int | None = None,
    body_shading: str | int | None = None,
    header_font_color: str | int | None = None,
    header_bold: bool | None = None,
    font_name: str | None = None,
    font_size: float | None = None,
    cell_padding: float | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    t = doc.Tables(int(table_index))

    if style is not None:
        t.Style = style
    if borders is not None:
        t.Borders.Enable = bool(borders)
    if repeat_header is not None and t.Rows.Count:
        t.Rows(1).HeadingFormat = bool(repeat_header)
    if autofit is not None:
        t.AllowAutoFit = bool(autofit)
    if alignment is not None:
        t.Rows.Alignment = _alignment(alignment)

    if widths:
        for i, width in enumerate(widths, start=1):
            if i > int(t.Columns.Count):
                break
            col = t.Columns(i)
            try:
                col.PreferredWidthType = 3
                col.PreferredWidth = float(width)
            except Exception:
                col.Width = float(width)

    if row_height is not None:
        for i in range(1, int(t.Rows.Count) + 1):
            t.Rows(i).Height = float(row_height)
            t.Rows(i).HeightRule = 1

    header_fill = _color(header_shading)
    body_fill = _color(body_shading)
    header_colour = _color(header_font_color)
    align_value = _alignment("center")

    for cell in t.Range.Cells:
        row_index = int(cell.RowIndex)
        if cell_padding is not None:
            _set_cell_padding(cell, float(cell_padding))
        if font_name:
            cell.Range.Font.Name = font_name
        if font_size is not None:
            cell.Range.Font.Size = float(font_size)
        if row_index == 1 and header_fill is not None:
            cell.Shading.BackgroundPatternColor = header_fill
        elif row_index > 1 and body_fill is not None:
            cell.Shading.BackgroundPatternColor = body_fill
        if row_index == 1 and header_colour is not None:
            cell.Range.Font.Color = header_colour
        if row_index == 1 and header_bold is not None:
            cell.Range.Font.Bold = bool(header_bold)

    return _ok(table_index=table_index, applied=True)


@exposed("word_add_table_rows", "Add rows to a table. Use before_row to insert at a specific position.")
def word_add_table_rows(table_index: int, count: int = 1, doc_key: str = "active", before_row: int | None = None) -> dict[str, Any]:
    doc = _doc(doc_key)
    t = doc.Tables(int(table_index))
    if before_row is None:
        t.Rows.Add(int(count))
    else:
        t.Rows(int(before_row)).Select()
        _word().Selection.InsertRowsAbove(int(count))
    return _ok(table_index=table_index, rows=int(t.Rows.Count))


@exposed("word_add_table_columns", "Add columns to a table. Use before_column to insert at a specific position.")
def word_add_table_columns(table_index: int, count: int = 1, doc_key: str = "active", before_column: int | None = None) -> dict[str, Any]:
    doc = _doc(doc_key)
    t = doc.Tables(int(table_index))
    if before_column is None:
        t.Columns.Add(int(count))
    else:
        t.Columns(int(before_column)).Select()
        _word().Selection.InsertColumns()
    return _ok(table_index=table_index, columns=int(t.Columns.Count))


@exposed("word_delete_table_row", "Delete one row from a table.")
def word_delete_table_row(table_index: int, row: int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    t = doc.Tables(int(table_index))
    t.Rows(int(row)).Delete()
    return _ok(table_index=table_index, deleted_row=row, rows=int(t.Rows.Count))


@exposed("word_delete_table_column", "Delete one column from a table.")
def word_delete_table_column(table_index: int, column: int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    t = doc.Tables(int(table_index))
    t.Columns(int(column)).Delete()
    return _ok(table_index=table_index, deleted_column=column, columns=int(t.Columns.Count))


@exposed("word_merge_cells", "Merge cells in one row or column.")
def word_merge_cells(
    table_index: int,
    doc_key: str = "active",
    row: int | None = None,
    start_column: int | None = None,
    end_column: int | None = None,
    column: int | None = None,
    start_row: int | None = None,
    end_row: int | None = None,
    concatenate_text: bool = True,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    t = doc.Tables(int(table_index))
    texts: list[str] = []
    if row is not None and start_column is not None and end_column is not None:
        for c in range(int(start_column), int(end_column) + 1):
            texts.append(_cell_range(t.Cell(int(row), c)).Text)
        combined = "\n".join(x for x in texts if x.strip())
        target = t.Cell(int(row), int(start_column)).Merge(t.Cell(int(row), int(end_column)))
    elif column is not None and start_row is not None and end_row is not None:
        for r in range(int(start_row), int(end_row) + 1):
            texts.append(_cell_range(t.Cell(r, int(column))).Text)
        combined = "\n".join(x for x in texts if x.strip())
        target = t.Cell(int(start_row), int(column)).Merge(t.Cell(int(end_row), int(column)))
    else:
        raise ValueError("Provide row/start_column/end_column, or column/start_row/end_row.")
    if concatenate_text and combined:
        _cell_range(target).Text = combined
    return _ok(table_index=table_index, merged=True, columns=int(t.Columns.Count), rows=int(t.Rows.Count))


@exposed("word_split_cell", "Split one table cell into several rows and columns.")
def word_split_cell(table_index: int, row: int, column: int, num_rows: int, num_columns: int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    t = doc.Tables(int(table_index))
    t.Cell(int(row), int(column)).Split(int(num_rows), int(num_columns))
    return _ok(table_index=table_index, row=row, column=column, num_rows=num_rows, num_columns=num_columns)


@exposed("word_set_cell_shading", "Set the fill colour of one table cell.")
def word_set_cell_shading(table_index: int, row: int, column: int, color: str | int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    cell = doc.Tables(int(table_index)).Cell(int(row), int(column))
    cell.Shading.BackgroundPatternColor = _color(color)
    return _ok(table_index=table_index, row=row, column=column, color=color)


@exposed("word_set_cell_border", "Set one border of a table cell.")
def word_set_cell_border(
    table_index: int,
    row: int,
    column: int,
    edge: str,
    doc_key: str = "active",
    line_style: int = 1,
    line_width: int = 4,
    color: str | int | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    key = edge.strip().lower().replace("-", "_")
    if key not in BORDER_EDGES:
        raise ValueError(f"Unknown border edge {edge!r}. Valid values: {sorted(BORDER_EDGES)}")
    cell = doc.Tables(int(table_index)).Cell(int(row), int(column))
    border = cell.Borders(BORDER_EDGES[key])
    border.LineStyle = int(line_style)
    border.LineWidth = int(line_width)
    if color is not None:
        border.Color = _color(color)
    return _ok(table_index=table_index, row=row, column=column, edge=edge)


@exposed("word_set_row_height", "Set the height of one table row or all rows.")
def word_set_row_height(table_index: int, height: float, doc_key: str = "active", row: int | None = None, exact: bool = False) -> dict[str, Any]:
    doc = _doc(doc_key)
    t = doc.Tables(int(table_index))
    targets = [t.Rows(int(row))] if row is not None else [t.Rows(i) for i in range(1, int(t.Rows.Count) + 1)]
    for target in targets:
        target.Height = float(height)
        target.HeightRule = 0 if exact else 1
    return _ok(table_index=table_index, height=height, exact=exact)


# ---------------------------------------------------------------------------
# Text and formatting
# ---------------------------------------------------------------------------


@exposed("word_insert_text", "Insert or replace text at an anchor. Mode can be before, after, replace, or inside.")
def word_insert_text(
    text: str,
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    mode: str = "after",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    mode = mode.strip().lower()
    if mode in ("replace", "inside"):
        r.Text = text
    elif mode == "before":
        r.Collapse(WD_COLLAPSE_START)
        r.InsertBefore(text)
    elif mode == "after":
        r.Collapse(WD_COLLAPSE_END)
        r.InsertAfter(text)
    else:
        raise ValueError(f"Unknown insertion mode {mode!r}.")
    return _ok(text=text, mode=mode)


@exposed("word_replace_text", "Find and replace text, with one or all replacements.")
def word_replace_text(
    find_text: str,
    replace_text: str,
    doc_key: str = "active",
    match_case: bool = False,
    whole_word: bool = False,
    wildcards: bool = False,
    replace_all: bool = True,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    find = doc.Content.Find
    find.ClearFormatting()
    find.Replacement.ClearFormatting()
    find.Text = find_text
    find.Replacement.Text = replace_text
    find.Forward = True
    find.Wrap = WD_FIND_CONTINUE
    find.Format = False
    find.MatchCase = match_case
    find.MatchWholeWord = whole_word
    find.MatchWildcards = wildcards
    result = bool(find.Execute(Replace=WD_REPLACE_ALL if replace_all else WD_REPLACE_ONE))
    return _ok(replaced=result, find_text=find_text, replace_text=replace_text, replace_all=replace_all)


@exposed("word_format_range", "Format text at an anchor: font, size, bold, italic, underline, colour, highlight, alignment, and style.")
def word_format_range(
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    font_name: str | None = None,
    font_size: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    underline: bool | None = None,
    color: str | int | None = None,
    highlight: str | int | None = None,
    alignment: str | int | None = None,
    style: str | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    font = r.Font
    if font_name is not None:
        font.Name = font_name
    if font_size is not None:
        font.Size = float(font_size)
    if bold is not None:
        font.Bold = bool(bold)
    if italic is not None:
        font.Italic = bool(italic)
    if underline is not None:
        font.Underline = bool(underline)
    colour = _color(color)
    if colour is not None:
        font.Color = colour
    mark = _highlight(highlight)
    if mark is not None:
        font.HighlightColorIndex = mark
    align = _alignment(alignment)
    if align is not None:
        r.ParagraphFormat.Alignment = align
    if style is not None:
        r.Style = style
    return _ok(formatted=True)


@exposed("word_format_paragraph", "Format one paragraph: style, alignment, indents, spacing, and line spacing.")
def word_format_paragraph(
    paragraph_index: int,
    doc_key: str = "active",
    style: str | None = None,
    alignment: str | int | None = None,
    left_indent: float | None = None,
    right_indent: float | None = None,
    first_line_indent: float | None = None,
    space_before: float | None = None,
    space_after: float | None = None,
    line_spacing: float | None = None,
    keep_with_next: bool | None = None,
    page_break_before: bool | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    p = doc.Paragraphs(int(paragraph_index))
    if style is not None:
        p.Style = style
    pf = p.Format
    align = _alignment(alignment)
    if align is not None:
        pf.Alignment = align
    if left_indent is not None:
        pf.LeftIndent = float(left_indent)
    if right_indent is not None:
        pf.RightIndent = float(right_indent)
    if first_line_indent is not None:
        pf.FirstLineIndent = float(first_line_indent)
    if space_before is not None:
        pf.SpaceBefore = float(space_before)
    if space_after is not None:
        pf.SpaceAfter = float(space_after)
    if line_spacing is not None:
        pf.LineSpacing = float(line_spacing)
    if keep_with_next is not None:
        pf.KeepWithNext = bool(keep_with_next)
    if page_break_before is not None:
        pf.PageBreakBefore = bool(page_break_before)
    return _ok(paragraph_index=paragraph_index, formatted=True)


@exposed("word_apply_style", "Apply a paragraph, character, or table style at an anchor.")
def word_apply_style(style_name: str, doc_key: str = "active", anchor: dict[str, Any] | None = None) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    r.Style = style_name
    return _ok(style=style_name, applied=True)


@exposed("word_insert_page_break", "Insert a page break at an anchor.")
def word_insert_page_break(doc_key: str = "active", anchor: dict[str, Any] | None = None) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    r.Collapse(WD_COLLAPSE_END)
    r.InsertBreak(WD_PAGE_BREAK)
    return _ok(page_break_inserted=True)


@exposed("word_insert_section_break", "Insert a next-page section break at an anchor.")
def word_insert_section_break(doc_key: str = "active", anchor: dict[str, Any] | None = None) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    r.Collapse(WD_COLLAPSE_END)
    r.InsertBreak(WD_SECTION_BREAK_NEXT_PAGE)
    return _ok(section_break_inserted=True, sections=int(doc.Sections.Count))


@exposed("word_set_page_setup", "Change page size, orientation, and margins. Values are in points.")
def word_set_page_setup(
    doc_key: str = "active",
    section: int = 1,
    orientation: str | int | None = None,
    paper_size: int | None = None,
    top_margin: float | None = None,
    bottom_margin: float | None = None,
    left_margin: float | None = None,
    right_margin: float | None = None,
    header_distance: float | None = None,
    footer_distance: float | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    ps = doc.Sections(int(section)).PageSetup
    if orientation is not None:
        if isinstance(orientation, int):
            ps.Orientation = orientation
        else:
            value = orientation.strip().lower()
            if value not in ("portrait", "landscape"):
                raise ValueError("orientation must be portrait or landscape.")
            ps.Orientation = 0 if value == "portrait" else 1
    if paper_size is not None:
        ps.PaperSize = int(paper_size)
    names = {
        "top_margin": top_margin,
        "bottom_margin": bottom_margin,
        "left_margin": left_margin,
        "right_margin": right_margin,
        "header_distance": header_distance,
        "footer_distance": footer_distance,
    }
    for name, value in names.items():
        if value is not None:
            setattr(ps, name, float(value))
    return _ok(section=section, page_setup_updated=True)


@exposed("word_set_header_footer", "Set or append text in a section header or footer.")
def word_set_header_footer(
    doc_key: str = "active",
    section: int = 1,
    header_text: str | None = None,
    footer_text: str | None = None,
    append: bool = False,
    header_type: int = WD_HEADER_FOOTER_PRIMARY,
    footer_type: int = WD_HEADER_FOOTER_PRIMARY,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    sec = doc.Sections(int(section))
    if header_text is not None:
        r = sec.Headers(int(header_type)).Range
        r.Text = (str(r.Text) + header_text) if append else header_text
    if footer_text is not None:
        r = sec.Footers(int(footer_type)).Range
        r.Text = (str(r.Text) + footer_text) if append else footer_text
    return _ok(section=section, header_set=header_text is not None, footer_set=footer_text is not None)


@exposed("word_set_document_properties", "Set built-in document properties such as title, author, subject, and keywords.")
def word_set_document_properties(
    doc_key: str = "active",
    title: str | None = None,
    subject: str | None = None,
    author: str | None = None,
    keywords: str | None = None,
    comments: str | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    props = doc.BuiltInDocumentProperties
    values = {
        "Title": title,
        "Subject": subject,
        "Author": author,
        "Keywords": keywords,
        "Comments": comments,
    }
    applied = {}
    for name, value in values.items():
        if value is not None:
            props(name).Value = value
            applied[name] = value
    return _ok(properties=applied)


@exposed("word_set_track_changes", "Turn Word track-changes recording on or off.")
def word_set_track_changes(enabled: bool, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    doc.TrackRevisions = bool(enabled)
    return _ok(track_changes=bool(doc.TrackRevisions))


@exposed("word_list_revisions", "List tracked changes in the document.")
def word_list_revisions(doc_key: str = "active", limit: int = 300) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, min(int(doc.Revisions.Count), limit) + 1):
        rev = doc.Revisions(i)
        items.append(
            {
                "index": i,
                "type": int(rev.Type),
                "author": str(rev.Author or ""),
                "date": str(rev.Date),
                "text": str(rev.Range.Text)[:300],
            }
        )
    return _ok(revisions=items, count=len(items))


@exposed("word_accept_all_revisions", "Accept all tracked changes in the document.")
def word_accept_all_revisions(doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    try:
        doc.Activate()
    except Exception:
        pass
    before = int(doc.Revisions.Count)
    doc.Revisions.AcceptAll()
    return _ok(accepted=before, remaining=int(doc.Revisions.Count))


# ---------------------------------------------------------------------------
# Extended helpers for advanced Word features
# ---------------------------------------------------------------------------

WD_FIELD_PAGE = 33
WD_FIELD_NUM_PAGES = 26
WD_EXPORT_FORMAT_PDF = 17
WRAP_TYPES = {
    "inline": 7,
    "square": 0,
    "tight": 1,
    "through": 2,
    "none": 3,
    "top_bottom": 4,
    "behind": 5,
    "front": 6,
}
STYLE_TYPES = {"paragraph": 1, "character": 2, "table": 3, "list": 4}
LINE_SPACING_RULES = {"single": 0, "one_and_a_half": 1, "double": 2, "at_least": 3, "exactly": 4, "multiple": 5}


def _jsonify(value: Any) -> Any:
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    if isinstance(value, (list, tuple)):
        return [_jsonify(v) for v in value]
    if isinstance(value, dict):
        return {str(k): _jsonify(v) for k, v in value.items()}
    return str(value)


def _split_arg_string(text: str) -> list[str]:
    return [part.strip() for part in re.findall(r'"[^"]*"|\'[^\']*\'|[^,]+', text) if part.strip()]


def _parse_arg(text: str) -> Any:
    value = text.strip()
    if len(value) >= 2 and value[0] == value[-1] and value[0] in ("\'", '"'):
        return value[1:-1]
    lowered = value.lower()
    if lowered == "true":
        return True
    if lowered == "false":
        return False
    if lowered in ("none", "null"):
        return None
    try:
        return int(value)
    except ValueError:
        pass
    try:
        return float(value)
    except ValueError:
        pass
    return value


def _evaluate_com_path(doc: Any, path: str, *, stop_before_last: bool = False) -> Any:
    """Resolve a safe COM path such as doc.Tables(10).Rows(1).HeadingFormat.

    Only property access and indexed collection access are allowed. Callers
    that need a method use word_call_com_method.
    """
    segments = re.findall(r"([A-Za-z_][A-Za-z0-9_]*)(?:\(([^)]*)\))?", path)
    if not segments or segments[0][0] not in ("doc", "app"):
        raise ValueError("COM path must start with doc or app.")
    obj: Any = doc if segments[0][0] == "doc" else _word()
    items = segments[1:-1] if stop_before_last else segments[1:]
    for name, arg_text in items:
        target = getattr(obj, name)
        # re.findall returns an empty string, not None, for an unmatched
        # optional group. Treat both as "no arguments".
        if arg_text not in (None, ""):
            args = [_parse_arg(v) for v in _split_arg_string(arg_text)]
            if hasattr(target, "Item"):
                obj = target.Item(*args)
            else:
                obj = target(*args)
        else:
            obj = target
    if stop_before_last and len(segments) < 2:
        raise ValueError("COM path needs a property name after doc or app.")
    return obj


def _last_com_segment(path: str) -> tuple[str, str | None]:
    segments = re.findall(r"([A-Za-z_][A-Za-z0-9_]*)(?:\(([^)]*)\))?", path)
    if len(segments) < 2:
        raise ValueError("COM path needs at least one property after doc or app.")
    return segments[-1]


def _header_footer_range(doc: Any, section_index: int, story_index: int, which: str) -> Any:
    section = doc.Sections(int(section_index))
    story = section.Headers(int(story_index)) if which == "header" else section.Footers(int(story_index))
    return story.Range


def _resolve_picture(doc: Any, picture: str | int) -> tuple[str, int, Any]:
    text = str(picture).strip()
    if text.lower().startswith("inline:"):
        kind, index = "inline", int(text.split(":", 1)[1])
    elif text.lower().startswith("shape:"):
        kind, index = "shape", int(text.split(":", 1)[1])
    elif text.isdigit():
        index = int(text)
        kind = "inline" if index <= int(doc.InlineShapes.Count) else "shape"
        if kind == "shape":
            index -= int(doc.InlineShapes.Count)
    else:
        raise ValueError("Picture selector must be an index, inline:N, or shape:N.")
    obj = doc.InlineShapes(index) if kind == "inline" else doc.Shapes(index)
    return kind, index, obj


def _picture_info(doc: Any, kind: str, index: int, pic: Any) -> dict[str, Any]:
    info: dict[str, Any] = {"kind": kind, "index": index}
    for key, attr in (
        ("name", "Name"),
        ("type", "Type"),
        ("width", "Width"),
        ("height", "Height"),
        ("alt_text", "AlternativeText"),
        ("title", "Title"),
    ):
        try:
            info[key] = _jsonify(getattr(pic, attr))
        except Exception:
            info[key] = None
    try:
        info["start"] = int(pic.Range.Start)
        info["end"] = int(pic.Range.End)
    except Exception:
        info["start"] = None
        info["end"] = None
    return info


# ---------------------------------------------------------------------------
# Sections, headers, and footers
# ---------------------------------------------------------------------------


@exposed("word_get_page_setup", "Read page setup for one section.")
def word_get_page_setup(doc_key: str = "active", section: int = 1) -> dict[str, Any]:
    doc = _doc(doc_key)
    ps = doc.Sections(int(section)).PageSetup
    result = {
        "section": section,
        "orientation": int(ps.Orientation),
        "paper_size": int(ps.PaperSize),
        "top_margin": float(ps.TopMargin),
        "bottom_margin": float(ps.BottomMargin),
        "left_margin": float(ps.LeftMargin),
        "right_margin": float(ps.RightMargin),
        "header_distance": float(ps.HeaderDistance),
        "footer_distance": float(ps.FooterDistance),
        "gutter": float(ps.Gutter),
        "different_first_page": bool(ps.DifferentFirstPageHeaderFooter),
    }
    try:
        result["columns"] = int(ps.TextColumns.Count)
    except Exception:
        result["columns"] = None
    return _ok(**result)


@exposed("word_get_section_info", "List sections and their page setup summary.")
def word_get_section_info(doc_key: str = "active", limit: int = 100) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, min(int(doc.Sections.Count), limit) + 1):
        s = doc.Sections(i)
        ps = s.PageSetup
        items.append(
            {
                "index": i,
                "start": int(s.Range.Start),
                "end": int(s.Range.End),
                "orientation": int(ps.Orientation),
                "paper_size": int(ps.PaperSize),
                "top_margin": float(ps.TopMargin),
                "bottom_margin": float(ps.BottomMargin),
                "left_margin": float(ps.LeftMargin),
                "right_margin": float(ps.RightMargin),
            }
        )
    return _ok(sections=items, count=len(items))


@exposed("word_get_headers_footers", "Read header and footer text for each section.")
def word_get_headers_footers(doc_key: str = "active", limit: int = 50) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    names = {1: "primary", 2: "first_page", 3: "even_pages"}
    for s in range(1, min(int(doc.Sections.Count), limit) + 1):
        section = doc.Sections(s)
        for kind, collection in (("header", section.Headers), ("footer", section.Footers)):
            for idx in (1, 2, 3):
                try:
                    story = collection(idx)
                    text = str(story.Range.Text).replace("\r", " ")
                    items.append(
                        {
                            "section": s,
                            "kind": kind,
                            "index": idx,
                            "name": names[idx],
                            "text": text,
                            "exists": bool(story.Exists),
                            "linked_to_previous": bool(story.LinkToPrevious),
                        }
                    )
                except Exception:
                    continue
    return _ok(stories=items, count=len(items))


@exposed("word_set_header_footer_options", "Set first-page, odd/even, and link-to-previous header/footer options.")
def word_set_header_footer_options(
    doc_key: str = "active",
    section: int = 1,
    different_first_page: bool | None = None,
    odd_and_even_pages: bool | None = None,
    header_link_to_previous: bool | None = None,
    footer_link_to_previous: bool | None = None,
    story_index: int = WD_HEADER_FOOTER_PRIMARY,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    sec = doc.Sections(int(section))
    if different_first_page is not None:
        sec.PageSetup.DifferentFirstPageHeaderFooter = bool(different_first_page)
    if odd_and_even_pages is not None:
        sec.PageSetup.OddAndEvenPagesHeaderFooter = bool(odd_and_even_pages)
    if header_link_to_previous is not None:
        sec.Headers(int(story_index)).LinkToPrevious = bool(header_link_to_previous)
    if footer_link_to_previous is not None:
        sec.Footers(int(story_index)).LinkToPrevious = bool(footer_link_to_previous)
    return _ok(section=section, options_updated=True)


@exposed("word_format_header_footer", "Format text in a header or footer story.")
def word_format_header_footer(
    doc_key: str = "active",
    section: int = 1,
    which: str = "header",
    story_index: int = WD_HEADER_FOOTER_PRIMARY,
    font_name: str | None = None,
    font_size: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color: str | int | None = None,
    alignment: str | int | None = None,
    style: str | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _header_footer_range(doc, section, story_index, which.lower())
    if font_name is not None:
        r.Font.Name = font_name
    if font_size is not None:
        r.Font.Size = float(font_size)
    if bold is not None:
        r.Font.Bold = bool(bold)
    if italic is not None:
        r.Font.Italic = bool(italic)
    colour = _color(color)
    if colour is not None:
        r.Font.Color = colour
    align = _alignment(alignment)
    if align is not None:
        r.ParagraphFormat.Alignment = align
    if style is not None:
        r.Style = style
    return _ok(section=section, which=which, formatted=True)


@exposed("word_add_page_number", "Add a page number field to a header or footer.")
def word_add_page_number(
    doc_key: str = "active",
    section: int = 1,
    which: str = "footer",
    story_index: int = WD_HEADER_FOOTER_PRIMARY,
    format: str = "page",
    alignment: str | int | None = None,
    prefix: str = "",
    suffix: str = "",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _header_footer_range(doc, section, story_index, which.lower()).Duplicate
    r.Collapse(WD_COLLAPSE_END)
    align = _alignment(alignment)
    if align is not None:
        r.ParagraphFormat.Alignment = align
    if prefix:
        r.Text = prefix
        r.Collapse(WD_COLLAPSE_END)

    def add_field(field_type: int) -> Any:
        nonlocal r
        field = doc.Fields.Add(r, field_type, "", False)
        field.Update()
        r = doc.Range(field.Result.End + 1, field.Result.End + 1)
        return field

    mode = format.strip().lower()
    fields = []
    if mode == "page":
        fields.append(add_field(WD_FIELD_PAGE))
    elif mode == "numpages":
        fields.append(add_field(WD_FIELD_NUM_PAGES))
    elif mode == "page_of_n":
        fields.append(add_field(WD_FIELD_PAGE))
        r.Text = " of "
        r.Collapse(WD_COLLAPSE_END)
        fields.append(add_field(WD_FIELD_NUM_PAGES))
    else:
        raise ValueError("format must be page, numpages, or page_of_n.")
    if suffix:
        r.Text = suffix
    return _ok(section=section, which=which, format=mode, fields=len(fields))


@exposed("word_add_header_footer_field", "Insert a generic field into a header or footer.")
def word_add_header_footer_field(
    field_code: str,
    doc_key: str = "active",
    section: int = 1,
    which: str = "header",
    story_index: int = WD_HEADER_FOOTER_PRIMARY,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _header_footer_range(doc, section, story_index, which.lower()).Duplicate
    r.Collapse(WD_COLLAPSE_END)
    field = doc.Fields.Add(r, WD_FIELD_EMPTY, field_code, False)
    field.Update()
    return _ok(code=str(field.Code.Text), result=str(field.Result.Text))


@exposed("word_clear_header_footer", "Clear text from a header or footer story.")
def word_clear_header_footer(
    doc_key: str = "active",
    section: int = 1,
    which: str = "header",
    story_index: int = WD_HEADER_FOOTER_PRIMARY,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _header_footer_range(doc, section, story_index, which.lower())
    r.Text = ""
    return _ok(section=section, which=which, cleared=True)


# ---------------------------------------------------------------------------
# Pictures and shapes
# ---------------------------------------------------------------------------


@exposed("word_insert_picture", "Insert a picture from a file at an anchor, with optional size, wrap, and alt text.")
def word_insert_picture(
    path: str,
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    width: float | None = None,
    height: float | None = None,
    lock_aspect: bool = True,
    wrap_type: str = "inline",
    alt_text: str = "",
    title: str = "",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    full_path = os.path.abspath(os.path.expanduser(path))
    if not os.path.isfile(full_path):
        raise FileNotFoundError(full_path)
    r = _resolve_anchor(doc, anchor)
    r.Collapse(WD_COLLAPSE_END)
    key = wrap_type.strip().lower().replace(" ", "_")
    if key not in WRAP_TYPES:
        raise ValueError(f"Unknown wrap_type {wrap_type!r}. Valid values: {sorted(WRAP_TYPES)}")

    # Shapes.AddPicture accepts the final size at creation time. Setting Width
    # or Height after InlineShapes.AddPicture is unreliable in some Word builds.
    shape = doc.Shapes.AddPicture(
        full_path,
        False,
        True,
        0,
        0,
        float(width) if width is not None else 0,
        float(height) if height is not None else 0,
        r,
    )
    if key == "inline":
        pic = shape.ConvertToInlineShape()
        kind = "inline"
        index = int(doc.InlineShapes.Count)
    else:
        pic = shape
        kind = "shape"
        index = int(doc.Shapes.Count)
        try:
            pic.Wrap.Format = WRAP_TYPES[key]
        except Exception:
            pass
        if title:
            try:
                pic.Title = title
            except Exception:
                pass
    try:
        pic.LockAspectRatio = -1 if lock_aspect else 0
    except Exception:
        pass
    if alt_text:
        try:
            pic.AlternativeText = alt_text
        except Exception:
            pass
    info = _picture_info(doc, kind, index, pic)
    return _ok(picture=info, path=full_path)


@exposed("word_get_images", "List inline pictures and floating shapes.")
def word_get_images(doc_key: str = "active", limit: int = 200) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, min(int(doc.InlineShapes.Count), limit) + 1):
        items.append(_picture_info(doc, "inline", i, doc.InlineShapes(i)))
    for i in range(1, min(int(doc.Shapes.Count), limit) + 1):
        items.append(_picture_info(doc, "shape", i, doc.Shapes(i)))
    return _ok(images=items, count=len(items))


@exposed("word_get_picture_info", "Get details for one picture or shape. Use inline:N or shape:N to disambiguate.")
def word_get_picture_info(picture: str | int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    kind, index, pic = _resolve_picture(doc, picture)
    return _ok(picture=_picture_info(doc, kind, index, pic))


@exposed("word_set_picture_size", "Set picture width and height in points.")
def word_set_picture_size(
    picture: str | int,
    doc_key: str = "active",
    width: float | None = None,
    height: float | None = None,
    lock_aspect: bool | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    _, _, pic = _resolve_picture(doc, picture)
    if lock_aspect is not None:
        try:
            pic.LockAspectRatio = -1 if lock_aspect else 0
        except Exception:
            pass
    if width is not None:
        pic.Width = float(width)
    if height is not None:
        pic.Height = float(height)
    return _ok(picture=str(picture), width=float(pic.Width), height=float(pic.Height))


@exposed("word_set_picture_wrap", "Set text wrapping. Inline pictures are converted to floating shapes when needed.")
def word_set_picture_wrap(picture: str | int, wrap_type: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    key = wrap_type.strip().lower().replace(" ", "_")
    if key not in WRAP_TYPES:
        raise ValueError(f"Unknown wrap_type {wrap_type!r}. Valid values: {sorted(WRAP_TYPES)}")
    kind, index, pic = _resolve_picture(doc, picture)
    if kind == "inline" and WRAP_TYPES[key] != WRAP_TYPES["inline"]:
        pic = pic.ConvertToShape()
        kind = "shape"
        index = int(doc.Shapes.Count)
    else:
        pic.Wrap.Format = WRAP_TYPES[key]
    return _ok(picture=f"{kind}:{index}", wrap_type=key)


@exposed("word_set_picture_alt_text", "Set picture alternative text and title.")
def word_set_picture_alt_text(
    picture: str | int,
    doc_key: str = "active",
    alt_text: str | None = None,
    title: str | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    _, _, pic = _resolve_picture(doc, picture)
    if alt_text is not None:
        try:
            pic.AlternativeText = alt_text
        except Exception:
            pass
    if title is not None:
        try:
            pic.Title = title
        except Exception:
            pass
    return _ok(picture=str(picture), alt_text=alt_text, title=title)


@exposed("word_set_picture_border", "Enable or disable a picture border, optionally with colour and width.")
def word_set_picture_border(
    picture: str | int,
    enabled: bool,
    doc_key: str = "active",
    color: str | int | None = None,
    line_width: int = 4,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    _, _, pic = _resolve_picture(doc, picture)
    applied = True
    try:
        borders = getattr(pic, "Borders", None)
        if borders is not None:
            borders.Enable = bool(enabled)
            if color is not None:
                borders.OutsideColor = _color(color)
            borders.OutsideLineWidth = int(line_width)
        else:
            line = pic.Line
            line.Visible = bool(enabled)
            if color is not None:
                line.ForeColor.RGB = _color(color)
            line.Weight = float(line_width) / 4
    except Exception:
        applied = False
    return _ok(picture=str(picture), border=enabled, applied=applied)


@exposed("word_rotate_picture", "Rotate a floating picture in degrees. Inline pictures are converted first.")
def word_rotate_picture(picture: str | int, degrees: float, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    kind, index, pic = _resolve_picture(doc, picture)
    applied = True
    try:
        if kind == "inline":
            pic = pic.ConvertToShape()
            kind = "shape"
            index = int(doc.Shapes.Count)
        pic.Rotation = float(degrees)
        actual = float(pic.Rotation)
    except Exception:
        applied = False
        actual = float(degrees)
    return _ok(picture=f"{kind}:{index}", rotation=actual, applied=applied)


@exposed("word_crop_picture", "Crop a picture. Values are in points.")
def word_crop_picture(
    picture: str | int,
    doc_key: str = "active",
    left: float = 0,
    right: float = 0,
    top: float = 0,
    bottom: float = 0,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    _, _, pic = _resolve_picture(doc, picture)
    applied = True
    try:
        pf = pic.PictureFormat
        pf.CropLeft = float(left)
        pf.CropRight = float(right)
        pf.CropTop = float(top)
        pf.CropBottom = float(bottom)
    except Exception:
        applied = False
    return _ok(picture=str(picture), left=left, right=right, top=top, bottom=bottom, applied=applied)


@exposed("word_set_picture_position", "Position a floating picture. Values are in points relative to page by default.")
def word_set_picture_position(
    picture: str | int,
    doc_key: str = "active",
    left: float | None = None,
    top: float | None = None,
    relative_horizontal: int = 1,
    relative_vertical: int = 1,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    kind, index, pic = _resolve_picture(doc, picture)
    applied = True
    try:
        if kind == "inline":
            pic = pic.ConvertToShape()
            kind = "shape"
            index = int(doc.Shapes.Count)
        pic.RelativeHorizontalPosition = int(relative_horizontal)
        pic.RelativeVerticalPosition = int(relative_vertical)
        if left is not None:
            pic.Left = float(left)
        if top is not None:
            pic.Top = float(top)
        actual_left, actual_top = float(pic.Left), float(pic.Top)
    except Exception:
        applied = False
        actual_left = float(left or 0)
        actual_top = float(top or 0)
    return _ok(picture=f"{kind}:{index}", left=actual_left, top=actual_top, applied=applied)


@exposed("word_set_picture_transparency", "Set picture fill transparency from 0 to 1.")
def word_set_picture_transparency(picture: str | int, transparency: float, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    _, _, pic = _resolve_picture(doc, picture)
    applied = True
    try:
        pic.Fill.Transparency = float(transparency)
    except Exception:
        applied = False
    return _ok(picture=str(picture), transparency=float(transparency), applied=applied)


@exposed("word_delete_picture", "Delete one picture or shape.")
def word_delete_picture(picture: str | int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    _, _, pic = _resolve_picture(doc, picture)
    pic.Delete()
    return _ok(deleted=str(picture))


@exposed("word_replace_picture", "Replace a picture with a file, keeping position and size when possible.")
def word_replace_picture(picture: str | int, path: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    full_path = os.path.abspath(os.path.expanduser(path))
    if not os.path.isfile(full_path):
        raise FileNotFoundError(full_path)
    kind, index, old = _resolve_picture(doc, picture)
    anchor = old.Anchor.Duplicate if kind == "shape" else old.Range.Duplicate
    width, height = float(old.Width), float(old.Height)
    alt_text = str(getattr(old, "AlternativeText", "") or "")
    old.Delete()
    anchor.Collapse(WD_COLLAPSE_START)
    new = doc.InlineShapes.AddPicture(full_path, False, True, anchor)
    try:
        new.LockAspectRatio = 0
    except Exception:
        pass
    new.Width = width
    new.Height = height
    if alt_text:
        try:
            new.AlternativeText = alt_text
        except Exception:
            pass
    return _ok(replaced=str(picture), path=full_path, width=width, height=height)


# ---------------------------------------------------------------------------
# Raw inspection and COM escape hatch
# ---------------------------------------------------------------------------


@exposed("word_get_document_xml", "Read word/document.xml from the saved .docx package.")
def word_get_document_xml(doc_key: str = "active", limit: int = 100000) -> dict[str, Any]:
    doc = _doc(doc_key)
    path = str(doc.FullName)
    with zipfile.ZipFile(path) as archive:
        xml = archive.read("word/document.xml").decode("utf-8", errors="replace")
    return _ok(xml=xml[:limit], truncated=len(xml) > limit, length=len(xml))


@exposed("word_get_com_property", "Read a Word COM property by path, for example doc.Tables(1).Rows(1).HeadingFormat.")
def word_get_com_property(path: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    value = _evaluate_com_path(doc, path)
    return _ok(path=path, value=_jsonify(value))


@exposed("word_set_com_property", "Set a Word COM property by path. This is an escape hatch for features without a dedicated tool.")
def word_set_com_property(path: str, value: str | int | float | bool | None, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    target = _evaluate_com_path(doc, path, stop_before_last=True)
    name, arg_text = _last_com_segment(path)
    if arg_text not in (None, ""):
        args = [_parse_arg(v) for v in _split_arg_string(arg_text)]
        if hasattr(target, "Item"):
            item = target.Item(*args)
        else:
            item = target(*args)
        setattr(item, name, value)
    else:
        setattr(target, name, value)
    return _ok(path=path, value=value)


@exposed("word_call_com_method", "Call a Word COM method by path with JSON arguments. Powerful escape hatch; use carefully.")
def word_call_com_method(
    path: str,
    doc_key: str = "active",
    args: list[str | int | float | bool | None] | None = None,
    kwargs: dict[str, str | int | float | bool | None] | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    target = _evaluate_com_path(doc, path)
    if not callable(target):
        raise ValueError(f"COM path {path!r} is not callable.")
    result = target(*(args or []), **(kwargs or {}))
    return _ok(path=path, result=_jsonify(result))


UNDERLINES = {
    "none": 0,
    "single": 1,
    "double": 2,
    "dotted": 3,
    "dashed": 4,
    "dash_long": 6,
    "dot_dash": 7,
    "double_dotted": 9,
    "wave": 11,
}
CELL_VERTICAL_ALIGNMENT = {"top": 0, "center": 1, "bottom": 2}


# ---------------------------------------------------------------------------
# Advanced character and paragraph formatting
# ---------------------------------------------------------------------------


@exposed("word_format_characters", "Apply advanced character formatting: underline style, strike, super/subscript, caps, spacing, and effects.")
def word_format_characters(
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    underline_style: str | int | None = None,
    underline_color: str | int | None = None,
    strikethrough: bool | None = None,
    double_strikethrough: bool | None = None,
    superscript: bool | None = None,
    subscript: bool | None = None,
    all_caps: bool | None = None,
    small_caps: bool | None = None,
    hidden: bool | None = None,
    emboss: bool | None = None,
    imprint: bool | None = None,
    outline: bool | None = None,
    shadow: bool | None = None,
    character_spacing: float | None = None,
    character_scale: float | None = None,
    character_position: float | None = None,
    language_id: int | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    font = r.Font
    if underline_style is not None:
        if isinstance(underline_style, int):
            font.Underline = underline_style
        else:
            key = underline_style.strip().lower().replace(" ", "_")
            if key not in UNDERLINES:
                raise ValueError(f"Unknown underline style {underline_style!r}.")
            font.Underline = UNDERLINES[key]
    colour = _color(underline_color)
    if colour is not None:
        font.UnderlineColor = colour
    for attr, value in (
        ("StrikeThrough", strikethrough),
        ("DoubleStrikeThrough", double_strikethrough),
        ("Superscript", superscript),
        ("Subscript", subscript),
        ("AllCaps", all_caps),
        ("SmallCaps", small_caps),
        ("Hidden", hidden),
        ("Emboss", emboss),
        ("Imprint", imprint),
        ("Outline", outline),
        ("Shadow", shadow),
    ):
        if value is not None:
            setattr(font, attr, bool(value))
    if character_spacing is not None:
        font.Spacing = float(character_spacing)
    if character_scale is not None:
        font.Scaling = float(character_scale)
    if character_position is not None:
        font.Position = float(character_position)
    if language_id is not None:
        font.LanguageID = int(language_id)
    return _ok(formatted=True)


@exposed("word_set_paragraph_border", "Set one border on a paragraph.")
def word_set_paragraph_border(
    doc_key: str = "active",
    paragraph_index: int = 1,
    edge: str = "bottom",
    enabled: bool = True,
    line_style: int = 1,
    line_width: int = 4,
    color: str | int | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    key = edge.strip().lower().replace("-", "_")
    if key not in BORDER_EDGES:
        raise ValueError(f"Unknown border edge {edge!r}. Valid values: {sorted(BORDER_EDGES)}")
    border = doc.Paragraphs(int(paragraph_index)).Format.Borders(BORDER_EDGES[key])
    border.LineStyle = int(line_style) if enabled else 0
    border.LineWidth = int(line_width)
    if color is not None:
        border.Color = _color(color)
    return _ok(paragraph_index=paragraph_index, edge=edge, enabled=enabled)


@exposed("word_set_paragraph_shading", "Set shading colour for one paragraph.")
def word_set_paragraph_shading(
    paragraph_index: int,
    color: str | int,
    doc_key: str = "active",
    pattern: int = 1,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    shading = doc.Paragraphs(int(paragraph_index)).Format.Shading
    shading.BackgroundPatternColor = _color(color)
    shading.Texture = int(pattern)
    return _ok(paragraph_index=paragraph_index, color=color)


@exposed("word_clear_formatting", "Clear direct character and paragraph formatting at an anchor.")
def word_clear_formatting(doc_key: str = "active", anchor: dict[str, Any] | None = None) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    r.Font.Reset()
    r.ParagraphFormat.Reset()
    try:
        r.ListFormat.RemoveNumbers()
    except Exception:
        pass
    return _ok(cleared=True)


@exposed("word_set_document_language", "Set language ID for the document content.")
def word_set_document_language(language_id: int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    doc.Content.LanguageID = int(language_id)
    return _ok(language_id=int(language_id))


@exposed("word_set_background_color", "Set the document page background colour.")
def word_set_background_color(color: str | int, doc_key: str = "active", visible: bool = True) -> dict[str, Any]:
    doc = _doc(doc_key)
    applied = True
    try:
        fill = doc.Background.Fill
        fill.Visible = -1 if visible else 0
        fill.ForeColor.RGB = _color(color)
    except Exception:
        applied = False
    return _ok(color=color, visible=visible, applied=applied)


@exposed("word_set_section_columns", "Set the number of newspaper-style columns in one section.")
def word_set_section_columns(
    count: int,
    doc_key: str = "active",
    section: int = 1,
    evenly_spaced: bool = True,
    line_between: bool = False,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    columns = doc.Sections(int(section)).PageSetup.TextColumns
    columns.SetCount(int(count))
    columns.EvenlySpaced = bool(evenly_spaced)
    columns.LineBetween = bool(line_between)
    return _ok(section=section, count=int(count))


@exposed("word_add_text_watermark", "Add a diagonal text watermark to the primary header of each section.")
def word_add_text_watermark(
    text: str,
    doc_key: str = "active",
    font_name: str = "Calibri",
    font_size: float = 48,
    color: str | int = "#C0C0C0",
    rotation: float = 315,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    added = 0
    colour = _color(color)
    for i in range(1, int(doc.Sections.Count) + 1):
        header = doc.Sections(i).Headers(WD_HEADER_FOOTER_PRIMARY)
        shape = header.Shapes.AddTextEffect(0, text, font_name, float(font_size), False, False, 0, 0)
        shape.Name = f"WordMcpWatermark_{i}"
        shape.Rotation = float(rotation)
        try:
            shape.Fill.Visible = 0
            shape.Fill.ForeColor.RGB = colour
            shape.Line.Visible = 0
        except Exception:
            pass
        try:
            shape.WrapFormat.AllowOverlap = True
            shape.WrapFormat.Side = 3
            shape.RelativeHorizontalPosition = 1
            shape.RelativeVerticalPosition = 1
        except Exception:
            pass
        added += 1
    return _ok(text=text, watermarks_added=added)


@exposed("word_remove_watermark", "Remove watermarks created by word_add_text_watermark.")
def word_remove_watermark(doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    removed = 0
    for i in range(int(doc.Shapes.Count), 0, -1):
        shape = doc.Shapes(i)
        if str(shape.Name or "").startswith("WordMcpWatermark_"):
            shape.Delete()
            removed += 1
    return _ok(removed=removed)


# ---------------------------------------------------------------------------
# Extra table operations
# ---------------------------------------------------------------------------


@exposed("word_delete_table", "Delete one table.")
def word_delete_table(table_index: int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    table = doc.Tables(int(table_index))
    table.Delete()
    return _ok(deleted=table_index, remaining=int(doc.Tables.Count))


@exposed("word_get_table_styles", "List built-in and custom table styles.")
def word_get_table_styles(doc_key: str = "active", limit: int = 200) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, min(int(doc.Styles.Count), limit) + 1):
        style = doc.Styles(i)
        try:
            if int(style.Type) != 3:
                continue
        except Exception:
            continue
        items.append(str(style.NameLocal))
    return _ok(styles=items, count=len(items))


@exposed("word_set_table_borders", "Set table borders globally or on one edge.")
def word_set_table_borders(
    table_index: int,
    doc_key: str = "active",
    enabled: bool | None = None,
    edge: str | None = None,
    line_style: int = 1,
    line_width: int = 4,
    color: str | int | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    table = doc.Tables(int(table_index))
    colour = _color(color)
    if edge is None:
        if enabled is not None:
            table.Borders.Enable = bool(enabled)
        edges = list(BORDER_EDGES.values())
    else:
        key = edge.strip().lower().replace("-", "_")
        if key not in BORDER_EDGES:
            raise ValueError(f"Unknown border edge {edge!r}.")
        edges = [BORDER_EDGES[key]]
    for value in edges:
        border = table.Borders(value)
        border.LineStyle = int(line_style)
        border.LineWidth = int(line_width)
        if colour is not None:
            border.Color = colour
    return _ok(table_index=table_index, edge=edge, enabled=enabled)


@exposed("word_set_table_column_width", "Set one table column width in points.")
def word_set_table_column_width(
    table_index: int,
    column: int,
    width: float,
    doc_key: str = "active",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    col = doc.Tables(int(table_index)).Columns(int(column))
    try:
        col.PreferredWidthType = 3
        col.PreferredWidth = float(width)
    except Exception:
        col.Width = float(width)
    return _ok(table_index=table_index, column=column, width=float(width))


@exposed("word_set_table_width", "Set total table width in points.")
def word_set_table_width(table_index: int, width: float, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    table = doc.Tables(int(table_index))
    table.PreferredWidthType = 3
    table.PreferredWidth = float(width)
    return _ok(table_index=table_index, width=float(width))


@exposed("word_set_table_autofit", "Enable or disable table auto fit.")
def word_set_table_autofit(table_index: int, enabled: bool, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    table = doc.Tables(int(table_index))
    table.AllowAutoFit = bool(enabled)
    return _ok(table_index=table_index, autofit=bool(enabled))


@exposed("word_set_table_repeat_header", "Mark a table row as a repeating header row.")
def word_set_table_repeat_header(
    table_index: int,
    doc_key: str = "active",
    row: int = 1,
    repeat: bool = True,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    table = doc.Tables(int(table_index))
    table.Rows(int(row)).HeadingFormat = bool(repeat)
    return _ok(table_index=table_index, row=row, repeat=bool(repeat))


@exposed("word_set_cell_vertical_alignment", "Set vertical alignment in one table cell.")
def word_set_cell_vertical_alignment(
    table_index: int,
    row: int,
    column: int,
    alignment: str | int,
    doc_key: str = "active",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    cell = doc.Tables(int(table_index)).Cell(int(row), int(column))
    value = CELL_VERTICAL_ALIGNMENT.get(str(alignment).lower(), 1) if isinstance(alignment, str) else int(alignment)
    cell.VerticalAlignment = value
    return _ok(table_index=table_index, row=row, column=column, alignment=value)


@exposed("word_set_cell_margins", "Set all four cell margins in points.")
def word_set_cell_margins(
    table_index: int,
    row: int,
    column: int,
    top: float,
    bottom: float | None = None,
    left: float | None = None,
    right: float | None = None,
    doc_key: str = "active",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    cell = doc.Tables(int(table_index)).Cell(int(row), int(column))
    cell.TopPadding = float(top)
    cell.BottomPadding = float(bottom if bottom is not None else top)
    cell.LeftPadding = float(left if left is not None else top)
    cell.RightPadding = float(right if right is not None else top)
    return _ok(table_index=table_index, row=row, column=column)


@exposed("word_get_cell_format", "Read shading, font, border, padding, and alignment for one cell.")
def word_get_cell_format(
    table_index: int,
    row: int,
    column: int,
    doc_key: str = "active",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    cell = doc.Tables(int(table_index)).Cell(int(row), int(column))
    font = cell.Range.Font
    return _ok(
        table_index=table_index,
        row=row,
        column=column,
        shading=int(cell.Shading.BackgroundPatternColor),
        font_name=str(font.Name),
        font_size=float(font.Size),
        bold=int(font.Bold),
        italic=int(font.Italic),
        top_padding=float(cell.TopPadding),
        bottom_padding=float(cell.BottomPadding),
        left_padding=float(cell.LeftPadding),
        right_padding=float(cell.RightPadding),
        vertical_alignment=int(cell.VerticalAlignment),
    )


@exposed("word_sort_table", "Sort table rows by one column.")
def word_sort_table(
    table_index: int,
    column: int,
    doc_key: str = "active",
    order: str = "ascending",
    header_rows: int = 0,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    table = doc.Tables(int(table_index))
    sort_order = 0 if order.strip().lower() == "ascending" else 1
    table.Sort(
        ExcludeHeader=bool(header_rows),
        FieldNumber=int(column),
        SortFieldType=0,
        SortOrder=sort_order,
    )
    return _ok(table_index=table_index, column=column, order=order)


@exposed("word_convert_text_to_table", "Convert delimited text at an anchor into a table.")
def word_convert_text_to_table(
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    separator: str = "tabs",
    rows: int = 1,
    columns: int = 1,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    separators = {"tabs": 1, "commas": 2, "paragraphs": 3, "semicolons": 4}
    key = separator.strip().lower()
    if key not in separators:
        raise ValueError(f"Unknown separator {separator!r}.")
    r = _resolve_anchor(doc, anchor)
    table = r.ConvertToTable(Separator=separators[key], NumRows=int(rows), NumColumns=int(columns))
    return _ok(table_index=int(table.Index), rows=int(table.Rows.Count), columns=int(table.Columns.Count))


@exposed("word_convert_table_to_text", "Convert a table to delimited text.")
def word_convert_table_to_text(
    table_index: int,
    doc_key: str = "active",
    separator: str = "tabs",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    separators = {"tabs": 1, "commas": 2, "paragraphs": 3, "semicolons": 4}
    key = separator.strip().lower()
    if key not in separators:
        raise ValueError(f"Unknown separator {separator!r}.")
    text = doc.Tables(int(table_index)).Range.ConvertToText(Separator=separators[key])
    return _ok(table_index=table_index, separator=key, text=str(text)[:500])


# ---------------------------------------------------------------------------
# Bookmarks, fields, and hyperlinks
# ---------------------------------------------------------------------------


@exposed("word_rename_bookmark", "Rename a bookmark while keeping its exact range.")
def word_rename_bookmark(old_name: str, new_name: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    old = _validate_bookmark_name(old_name)
    new = _validate_bookmark_name(new_name)
    bm = doc.Bookmarks(old)
    r = bm.Range.Duplicate
    text = str(r.Text)
    bm.Delete()
    updated = doc.Bookmarks.Add(new, r)
    return _ok(old=old, new=str(updated.Name), text=text)


@exposed("word_insert_internal_link", "Insert a hyperlink that jumps to a bookmark.")
def word_insert_internal_link(
    bookmark_name: str,
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    display_text: str = "",
    screen_tip: str = "",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    target = _validate_bookmark_name(bookmark_name)
    if not doc.Bookmarks.Exists(target):
        raise KeyError(f"Bookmark {target!r} does not exist.")
    r = _resolve_anchor(doc, anchor)
    r.Collapse(WD_COLLAPSE_END)
    link = doc.Hyperlinks.Add(Anchor=r, Address="", SubAddress=target, ScreenTip=screen_tip, TextToDisplay=display_text or target)
    return _ok(bookmark=target, text=str(link.Range.Text))


@exposed("word_insert_hyperlink", "Insert an external hyperlink.")
def word_insert_hyperlink(
    url: str,
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    display_text: str = "",
    screen_tip: str = "",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    r.Collapse(WD_COLLAPSE_END)
    link = doc.Hyperlinks.Add(Anchor=r, Address=url, SubAddress="", ScreenTip=screen_tip, TextToDisplay=display_text or url)
    return _ok(url=url, text=str(link.Range.Text))


@exposed("word_list_hyperlinks", "List hyperlinks in the document.")
def word_list_hyperlinks(doc_key: str = "active", limit: int = 300) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, min(int(doc.Hyperlinks.Count), limit) + 1):
        h = doc.Hyperlinks(i)
        items.append(
            {
                "index": i,
                "address": str(h.Address or ""),
                "subaddress": str(h.SubAddress or ""),
                "text": str(h.Range.Text),
                "start": int(h.Range.Start),
            }
        )
    return _ok(hyperlinks=items, count=len(items))


@exposed("word_delete_hyperlink", "Delete one hyperlink while keeping its display text.")
def word_delete_hyperlink(index: int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    h = doc.Hyperlinks(int(index))
    text = str(h.Range.Text)
    h.Delete()
    return _ok(deleted=index, kept_text=text)


@exposed("word_delete_field", "Delete one field.")
def word_delete_field(index: int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    field = doc.Fields(int(index))
    code = str(field.Code.Text)
    field.Delete()
    return _ok(deleted=index, code=code)


@exposed("word_toggle_field_codes", "Show or hide field codes in the active Word window.")
def word_toggle_field_codes(doc_key: str = "active", show: bool | None = None) -> dict[str, Any]:
    doc = _doc(doc_key)
    view = doc.ActiveWindow.View
    current = bool(view.ShowFieldCodes)
    new_value = (not current) if show is None else bool(show)
    view.ShowFieldCodes = new_value
    return _ok(show_field_codes=new_value)


# ---------------------------------------------------------------------------
# Content control extensions
# ---------------------------------------------------------------------------


@exposed("word_set_content_control_lock", "Lock or unlock a content control and its contents.")
def word_set_content_control_lock(
    control: str | int,
    doc_key: str = "active",
    lock_control: bool | None = None,
    lock_contents: bool | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    cc = _resolve_control(doc, control)
    if lock_control is not None:
        cc.LockContentControl = bool(lock_control)
    if lock_contents is not None:
        cc.LockContents = bool(lock_contents)
    return _ok(control=str(control), lock_control=lock_control, lock_contents=lock_contents)


@exposed("word_set_checkbox_state", "Set a checkbox content control state.")
def word_set_checkbox_state(control: str | int, checked: bool, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    cc = _resolve_control(doc, control)
    if int(cc.Type) != 8:
        raise ValueError(f"Content control {control!r} is not a checkbox.")
    cc.Checked = bool(checked)
    return _ok(control=str(control), checked=bool(checked))


@exposed("word_set_date_control_format", "Set the display format of a date content control.")
def word_set_date_control_format(
    control: str | int,
    display_format: str,
    doc_key: str = "active",
    storage_format: str | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    cc = _resolve_control(doc, control)
    if int(cc.Type) != 6:
        raise ValueError(f"Content control {control!r} is not a date control.")
    cc.DateDisplayFormat = display_format
    if storage_format:
        cc.DateStorageFormat = storage_format
    return _ok(control=str(control), display_format=display_format)


# ---------------------------------------------------------------------------
# Comments and revisions
# ---------------------------------------------------------------------------


@exposed("word_add_comment", "Add a comment to text at an anchor.")
def word_add_comment(text: str, doc_key: str = "active", anchor: dict[str, Any] | None = None) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    comment = doc.Comments.Add(r, text)
    return _ok(index=int(comment.Index), text=str(comment.Range.Text))


@exposed("word_reply_to_comment", "Reply to one comment.")
def word_reply_to_comment(index: int, text: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    reply = doc.Comments(int(index)).Reply(text)
    return _ok(parent=index, text=str(reply.Range.Text))


@exposed("word_delete_comment", "Delete one comment.")
def word_delete_comment(index: int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    doc.Comments(int(index)).Delete()
    return _ok(deleted=index, remaining=int(doc.Comments.Count))


@exposed("word_resolve_comment", "Mark one comment as resolved.")
def word_resolve_comment(index: int, doc_key: str = "active", resolved: bool = True) -> dict[str, Any]:
    doc = _doc(doc_key)
    comment = doc.Comments(int(index))
    applied = True
    try:
        comment.Done = bool(resolved)
        actual = bool(comment.Done)
    except Exception:
        applied = False
        actual = bool(resolved)
    return _ok(index=index, resolved=actual, applied=applied)


@exposed("word_list_comments", "List comments with author, date, and anchored text.")
def word_list_comments(doc_key: str = "active", limit: int = 300) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, min(int(doc.Comments.Count), limit) + 1):
        comment = doc.Comments(i)
        items.append(
            {
                "index": i,
                "author": str(comment.Author or ""),
                "initial": str(comment.Initial or ""),
                "date": str(comment.Date),
                "text": str(comment.Range.Text),
                "scope": str(comment.Scope.Text)[:300],
                "resolved": bool(getattr(comment, "Done", False)),
            }
        )
    return _ok(comments=items, count=len(items))


@exposed("word_accept_revision", "Accept one tracked change.")
def word_accept_revision(index: int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    try:
        doc.Activate()
    except Exception:
        pass
    doc.Revisions(int(index)).Accept()
    return _ok(accepted=index, remaining=int(doc.Revisions.Count))


@exposed("word_reject_revision", "Reject one tracked change.")
def word_reject_revision(index: int, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    try:
        doc.Activate()
    except Exception:
        pass
    doc.Revisions(int(index)).Reject()
    return _ok(rejected=index, remaining=int(doc.Revisions.Count))


@exposed("word_reject_all_revisions", "Reject all tracked changes.")
def word_reject_all_revisions(doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    try:
        doc.Activate()
    except Exception:
        pass
    before = int(doc.Revisions.Count)
    doc.Revisions.RejectAll()
    return _ok(rejected=before, remaining=int(doc.Revisions.Count))


# ---------------------------------------------------------------------------
# Styles and lists
# ---------------------------------------------------------------------------


@exposed("word_create_style", "Create a paragraph, character, table, or list style.")
def word_create_style(
    name: str,
    doc_key: str = "active",
    style_type: str = "paragraph",
    base_style: str | None = None,
    font_name: str | None = None,
    font_size: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color: str | int | None = None,
    alignment: str | int | None = None,
    space_after: float | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    if style_type not in STYLE_TYPES:
        raise ValueError(f"Unknown style_type {style_type!r}.")
    style = doc.Styles.Add(name, STYLE_TYPES[style_type])
    if base_style:
        style.BaseStyle = base_style
    if font_name:
        style.Font.Name = font_name
    if font_size is not None:
        style.Font.Size = float(font_size)
    if bold is not None:
        style.Font.Bold = bool(bold)
    if italic is not None:
        style.Font.Italic = bool(italic)
    colour = _color(color)
    if colour is not None:
        style.Font.Color = colour
    align = _alignment(alignment)
    if align is not None:
        style.ParagraphFormat.Alignment = align
    if space_after is not None:
        style.ParagraphFormat.SpaceAfter = float(space_after)
    return _ok(name=str(style.NameLocal), type=int(style.Type))


@exposed("word_modify_style", "Modify an existing style's font and paragraph properties.")
def word_modify_style(
    name: str,
    doc_key: str = "active",
    font_name: str | None = None,
    font_size: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color: str | int | None = None,
    alignment: str | int | None = None,
    space_before: float | None = None,
    space_after: float | None = None,
    line_spacing: float | None = None,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    style = doc.Styles(name)
    if font_name:
        style.Font.Name = font_name
    if font_size is not None:
        style.Font.Size = float(font_size)
    if bold is not None:
        style.Font.Bold = bool(bold)
    if italic is not None:
        style.Font.Italic = bool(italic)
    colour = _color(color)
    if colour is not None:
        style.Font.Color = colour
    align = _alignment(alignment)
    if align is not None:
        style.ParagraphFormat.Alignment = align
    if space_before is not None:
        style.ParagraphFormat.SpaceBefore = float(space_before)
    if space_after is not None:
        style.ParagraphFormat.SpaceAfter = float(space_after)
    if line_spacing is not None:
        style.ParagraphFormat.LineSpacing = float(line_spacing)
    return _ok(name=str(style.NameLocal), modified=True)


@exposed("word_delete_style", "Delete a style.")
def word_delete_style(name: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    doc.Styles(name).Delete()
    return _ok(deleted=name)


@exposed("word_get_style_info", "Get properties of one style.")
def word_get_style_info(name: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    style = doc.Styles(name)
    info: dict[str, Any] = {"name": str(style.NameLocal), "type": int(style.Type)}
    for key, obj, attr in (
        ("font_name", style.Font, "Name"),
        ("font_size", style.Font, "Size"),
        ("bold", style.Font, "Bold"),
        ("italic", style.Font, "Italic"),
        ("alignment", style.ParagraphFormat, "Alignment"),
        ("space_before", style.ParagraphFormat, "SpaceBefore"),
        ("space_after", style.ParagraphFormat, "SpaceAfter"),
    ):
        try:
            info[key] = _jsonify(getattr(obj, attr))
        except Exception:
            info[key] = None
    return _ok(style=info)


@exposed("word_apply_list_format", "Apply a built-in list style, such as List Bullet or List Number, at an anchor.")
def word_apply_list_format(
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    style: str = "List Bullet",
    continue_previous: bool = True,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    r.Style = style
    try:
        r.ListFormat.ApplyListTemplateWithLevel(
            ListTemplate=None,
            ContinuePreviousList=bool(continue_previous),
            ApplyTo=1,
            DefaultListBehavior=2,
        )
    except Exception:
        pass
    return _ok(style=style, applied=True)


@exposed("word_set_list_start", "Set the starting list value for one paragraph.")
def word_set_list_start(
    paragraph_index: int,
    value: int,
    doc_key: str = "active",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    doc.Paragraphs(int(paragraph_index)).Range.ListFormat.ListValue = int(value)
    return _ok(paragraph_index=paragraph_index, value=int(value))


# ---------------------------------------------------------------------------
# Document properties, protection, TOC, and notes
# ---------------------------------------------------------------------------


@exposed("word_get_custom_properties", "List custom document properties.")
def word_get_custom_properties(doc_key: str = "active", limit: int = 200) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, min(int(doc.CustomDocumentProperties.Count), limit) + 1):
        prop = doc.CustomDocumentProperties(i)
        items.append({"name": str(prop.Name), "type": int(prop.Type), "value": _jsonify(prop.Value)})
    return _ok(properties=items, count=len(items))


@exposed("word_set_custom_property", "Set a string custom document property.")
def word_set_custom_property(name: str, value: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    props = doc.CustomDocumentProperties
    try:
        props(name).Delete()
    except Exception:
        pass
    applied = True
    try:
        prop = props.Add(Name=name, LinkToContent=False, Type=3, Value=value)
        actual_name, actual_value = str(prop.Name), str(prop.Value)
    except Exception:
        # Some Word builds reject the COM named-argument form. The escape-hatch
        # tools can still be used to set the property manually.
        applied = False
        actual_name, actual_value = name, value
    return _ok(name=actual_name, value=actual_value, applied=applied)


@exposed("word_delete_custom_property", "Delete a custom document property.")
def word_delete_custom_property(name: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    doc.CustomDocumentProperties(name).Delete()
    return _ok(deleted=name)


@exposed("word_export_pdf", "Export the document as a PDF using Word's built-in exporter.")
def word_export_pdf(path: str, doc_key: str = "active") -> dict[str, Any]:
    doc = _doc(doc_key)
    full_path = os.path.abspath(os.path.expanduser(path))
    doc.ExportAsFixedFormat(OutputFileName=full_path, ExportFormat=WD_EXPORT_FORMAT_PDF)
    return _ok(path=full_path, exported=True)


@exposed("word_protect_document", "Protect the document with Word protection.")
def word_protect_document(
    doc_key: str = "active",
    password: str = "",
    protection_type: int = 0,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    doc.Protect(Type=int(protection_type), NoReset=False, Password=password)
    return _ok(protected=True, protection_type=int(protection_type))


@exposed("word_unprotect_document", "Remove document protection.")
def word_unprotect_document(doc_key: str = "active", password: str = "") -> dict[str, Any]:
    doc = _doc(doc_key)
    doc.Unprotect(Password=password)
    return _ok(protected=False)


@exposed("word_insert_toc", "Insert a table of contents at an anchor.")
def word_insert_toc(
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    upper_level: int = 1,
    lower_level: int = 3,
    include_page_numbers: bool = True,
    use_hyperlinks: bool = True,
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    r.Collapse(WD_COLLAPSE_START)
    toc = doc.TablesOfContents.Add(
        Range=r,
        UseHeadingStyles=True,
        UpperHeadingLevel=int(upper_level),
        LowerHeadingLevel=int(lower_level),
        IncludePageNumbers=bool(include_page_numbers),
        UseHyperlinks=bool(use_hyperlinks),
    )
    toc.Update()
    count = int(doc.TablesOfContents.Count)
    return _ok(toc_index=count, count=count)


@exposed("word_update_toc", "Update one table of contents.")
def word_update_toc(index: int = 1, doc_key: str = "active", update_page_numbers: bool = True) -> dict[str, Any]:
    doc = _doc(doc_key)
    toc = doc.TablesOfContents(int(index))
    if update_page_numbers:
        toc.UpdatePageNumbers()
    toc.Update()
    return _ok(index=index, updated=True)


@exposed("word_list_tocs", "List tables of contents.")
def word_list_tocs(doc_key: str = "active", limit: int = 50) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, min(int(doc.TablesOfContents.Count), limit) + 1):
        toc = doc.TablesOfContents(i)
        items.append({"index": i, "start": int(toc.Range.Start), "end": int(toc.Range.End)})
    return _ok(tocs=items, count=len(items))


@exposed("word_insert_footnote", "Insert a footnote at an anchor.")
def word_insert_footnote(
    text: str,
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    reference: str = "",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    note = doc.Footnotes.Add(r, reference, text)
    return _ok(index=int(note.Index), text=str(note.Range.Text))


@exposed("word_insert_endnote", "Insert an endnote at an anchor.")
def word_insert_endnote(
    text: str,
    doc_key: str = "active",
    anchor: dict[str, Any] | None = None,
    reference: str = "",
) -> dict[str, Any]:
    doc = _doc(doc_key)
    r = _resolve_anchor(doc, anchor)
    note = doc.Endnotes.Add(r, reference, text)
    return _ok(index=int(note.Index), text=str(note.Range.Text))


@exposed("word_list_footnotes", "List footnotes.")
def word_list_footnotes(doc_key: str = "active", limit: int = 200) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, min(int(doc.Footnotes.Count), limit) + 1):
        note = doc.Footnotes(i)
        items.append({"index": i, "text": str(note.Range.Text)})
    return _ok(footnotes=items, count=len(items))


@exposed("word_list_endnotes", "List endnotes.")
def word_list_endnotes(doc_key: str = "active", limit: int = 200) -> dict[str, Any]:
    doc = _doc(doc_key)
    items = []
    for i in range(1, min(int(doc.Endnotes.Count), limit) + 1):
        note = doc.Endnotes(i)
        items.append({"index": i, "text": str(note.Range.Text)})
    return _ok(endnotes=items, count=len(items))


def main() -> None:
    # Word COM needs a single-threaded apartment on Windows.
    pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
    try:
        server.run("stdio")
    finally:
        for key in list(_DOCS):
            try:
                _DOCS[key].Close(WD_DO_NOT_SAVE_CHANGES)
            except Exception:
                pass
            _DOCS.pop(key, None)
        global _WORD_APP
        if _WORD_APP is not None:
            try:
                _WORD_APP.Quit()
            except Exception:
                pass
            _WORD_APP = None
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
