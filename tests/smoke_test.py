"""End-to-end smoke test for word-automation-mcp.

Runs the server over stdio and exercises the main tool groups on a copy of a
real .docx file. Requires Microsoft Word on Windows.

Usage:
    python tests/smoke_test.py --source path/to/input.docx --output-dir path/to/dir
"""

from __future__ import annotations

import argparse
import asyncio
import base64
import json
import shutil
import sys
from pathlib import Path

from mcp import ClientSession
from mcp.client.stdio import StdioServerParameters, stdio_client

SERVER = Path(__file__).resolve().parents[1] / "server.py"

PNG_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAF"
    "AAH/q842iQAAAABJRU5ErkJggg=="
)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser()
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--output-dir", type=Path, required=True)
    return parser.parse_args()


async def main() -> None:
    args = parse_args()
    args.output_dir.mkdir(parents=True, exist_ok=True)
    source = args.source.resolve()
    if not source.is_file():
        raise SystemExit(f"Source document not found: {source}")

    test_doc = args.output_dir / "smoke_input.docx"
    output_doc = args.output_dir / "smoke_output.docx"
    output_pdf = args.output_dir / "smoke_output.pdf"
    picture = args.output_dir / "pixel.png"
    shutil.copy2(source, test_doc)
    picture.write_bytes(base64.b64decode(PNG_B64))

    params = StdioServerParameters(command=sys.executable, args=[str(SERVER)])
    async with stdio_client(params) as (read, write):
        async with ClientSession(read, write) as session:
            await session.initialize()
            tools = await session.list_tools()
            names = {tool.name for tool in tools.tools}
            print(f"tools registered: {len(names)}")
            if len(names) < 139:
                raise SystemExit("Expected at least 139 registered tools")

            async def call(tool: str, **arguments: object) -> dict:
                result = await session.call_tool(tool, arguments)
                text = result.content[0].text if result.content else ""
                print(f"{tool}: {text[:180]}")
                if result.is_error:
                    raise RuntimeError(f"{tool} failed: {text}")
                try:
                    payload = json.loads(text)
                except json.JSONDecodeError:
                    payload = {"ok": True, "text": text}
                if isinstance(payload, dict) and payload.get("ok") is False:
                    raise RuntimeError(f"{tool} returned error: {payload}")
                return payload

            await call("word_open_document", path=str(test_doc), doc_key="smoke")
            await call("word_get_document_info", doc_key="smoke")

            # Core workflow from the original request.
            await call("word_set_cell_text", table_index=2, row=2, column=2, text="Aisha", doc_key="smoke")
            await call(
                "word_insert_bookmark",
                name="Candidate_First_Name",
                doc_key="smoke",
                anchor={"type": "cell", "table": 2, "row": 2, "column": 2},
            )
            await call("word_get_bookmark_text", name="Candidate_First_Name", doc_key="smoke")
            await call(
                "word_insert_cross_reference",
                bookmark_name="Candidate_First_Name",
                doc_key="smoke",
                anchor={"type": "cell", "table": 13, "row": 1, "column": 2},
                prefix="Applicant: ",
                suffix=" - confirmed",
            )
            await call(
                "word_set_dropdown_choices",
                control="4",
                choices=["Choose", "Native", "Fluent", "Intermediate", "Basic", "None"],
                default_choice="Fluent",
                doc_key="smoke",
            )
            await call("word_set_dropdown_value", control="4", value="Fluent", doc_key="smoke")
            await call(
                "word_format_table",
                table_index=10,
                doc_key="smoke",
                style="Table Grid",
                borders=True,
                repeat_header=True,
                header_shading="#1F4E79",
                body_shading="#EAF2F8",
                header_font_color="#FFFFFF",
                header_bold=True,
            )

            # Advanced formatting.
            await call(
                "word_format_characters",
                doc_key="smoke",
                anchor={"type": "bookmark", "name": "Candidate_First_Name"},
                underline_style="single",
                bold=True,
                character_spacing=1,
            )
            await call("word_set_paragraph_border", paragraph_index=1, edge="bottom", color="#1F4E79", doc_key="smoke")
            await call("word_set_paragraph_shading", paragraph_index=1, color="#F2F2F2", doc_key="smoke")
            await call("word_set_document_language", language_id=1033, doc_key="smoke")
            await call("word_set_background_color", color="#FFFFFF", doc_key="smoke")

            # Headers and footers.
            await call(
                "word_set_header_footer",
                doc_key="smoke",
                section=1,
                header_text="Civilian Employment Form",
                footer_text="",
            )
            await call("word_add_page_number", doc_key="smoke", section=1, which="footer", format="page_of_n", alignment="center")
            await call("word_format_header_footer", doc_key="smoke", section=1, which="header", font_size=9, bold=True, alignment="center")
            await call("word_set_header_footer_options", doc_key="smoke", section=1, different_first_page=False, odd_and_even_pages=False)
            await call("word_get_headers_footers", doc_key="smoke")

            # Pictures.
            await call(
                "word_insert_picture",
                path=str(picture),
                doc_key="smoke",
                anchor={"type": "end"},
                width=48,
                height=48,
                lock_aspect=False,
                alt_text="Smoke test pixel",
                title="Smoke test picture",
            )
            await call("word_get_images", doc_key="smoke")
            await call("word_get_picture_info", picture="inline:1", doc_key="smoke")
            await call("word_set_picture_alt_text", picture="inline:1", alt_text="Updated alt text", doc_key="smoke")
            await call("word_set_picture_size", picture="inline:1", width=36, height=36, lock_aspect=False, doc_key="smoke")
            await call("word_set_picture_border", picture="inline:1", enabled=True, color="#1F4E79", doc_key="smoke")
            await call("word_crop_picture", picture="inline:1", left=0.1, right=0.1, top=0.1, bottom=0.1, doc_key="smoke")
            await call("word_set_picture_wrap", picture="inline:1", wrap_type="square", doc_key="smoke")
            await call("word_rotate_picture", picture="shape:2", degrees=10, doc_key="smoke")

            # Full table operations.
            await call("word_get_table_styles", doc_key="smoke")
            await call("word_set_table_borders", table_index=10, doc_key="smoke", enabled=True, edge="top", color="#1F4E79")
            await call("word_set_table_column_width", table_index=10, column=1, width=120, doc_key="smoke")
            await call("word_set_table_width", table_index=10, width=480, doc_key="smoke")
            await call("word_set_table_autofit", table_index=10, enabled=False, doc_key="smoke")
            await call("word_set_table_repeat_header", table_index=10, row=1, repeat=True, doc_key="smoke")
            await call("word_set_cell_vertical_alignment", table_index=10, row=1, column=1, alignment="center", doc_key="smoke")
            await call("word_set_cell_margins", table_index=10, row=1, column=1, top=4, doc_key="smoke")
            await call("word_get_cell_format", table_index=10, row=1, column=1, doc_key="smoke")
            await call("word_sort_table", table_index=11, column=1, doc_key="smoke")

            # Bookmarks, fields, links, and content controls.
            await call("word_insert_internal_link", bookmark_name="Candidate_First_Name", doc_key="smoke", anchor={"type": "end"}, display_text="Go to applicant")
            await call("word_insert_hyperlink", url="https://example.com", doc_key="smoke", anchor={"type": "end"}, display_text="Example")
            await call("word_list_hyperlinks", doc_key="smoke")
            await call("word_list_fields", doc_key="smoke")
            await call("word_toggle_field_codes", doc_key="smoke", show=False)
            await call("word_set_date_control_format", control="1", display_format="dd/MM/yyyy", doc_key="smoke")
            await call("word_set_content_control_lock", control="4", lock_contents=False, doc_key="smoke")

            # Comments and tracked changes.
            await call("word_add_comment", text="Check this name", doc_key="smoke", anchor={"type": "bookmark", "name": "Candidate_First_Name"})
            await call("word_list_comments", doc_key="smoke")
            await call("word_resolve_comment", index=1, resolved=True, doc_key="smoke")
            await call("word_set_track_changes", enabled=True, doc_key="smoke")
            await call("word_insert_text", text=" Reviewed", doc_key="smoke", anchor={"type": "end"})
            await call("word_list_revisions", doc_key="smoke")
            await call("word_accept_all_revisions", doc_key="smoke")
            await call("word_set_track_changes", enabled=False, doc_key="smoke")

            # Styles and lists.
            await call("word_create_style", name="McpSmokeStyle", doc_key="smoke", font_name="Calibri", font_size=10, color="#1F4E79")
            await call("word_get_style_info", name="McpSmokeStyle", doc_key="smoke")
            await call("word_modify_style", name="McpSmokeStyle", bold=True, doc_key="smoke")
            await call("word_apply_style", style_name="McpSmokeStyle", doc_key="smoke", anchor={"type": "paragraph", "index": 1})
            await call("word_apply_list_format", doc_key="smoke", anchor={"type": "end"}, style="List Bullet")
            await call("word_delete_style", name="McpSmokeStyle", doc_key="smoke")

            # Notes, TOC, and document properties.
            await call("word_insert_footnote", text="Smoke test footnote", doc_key="smoke", anchor={"type": "end"})
            await call("word_insert_endnote", text="Smoke test endnote", doc_key="smoke", anchor={"type": "end"})
            await call("word_list_footnotes", doc_key="smoke")
            await call("word_list_endnotes", doc_key="smoke")
            await call("word_insert_toc", doc_key="smoke", anchor={"type": "end"})
            await call("word_list_tocs", doc_key="smoke")
            await call("word_update_toc", index=1, doc_key="smoke")
            await call("word_set_custom_property", name="McpSmoke", value="passed", doc_key="smoke")
            await call("word_get_custom_properties", doc_key="smoke")
            await call("word_add_text_watermark", text="SMOKE TEST", doc_key="smoke")
            await call("word_get_page_setup", doc_key="smoke")
            await call("word_get_section_info", doc_key="smoke")
            await call("word_get_document_xml", doc_key="smoke", limit=2000)

            # COM escape hatch.
            value = await call("word_get_com_property", path="doc.Tables(10).Rows(1).HeadingFormat", doc_key="smoke")
            await call("word_set_com_property", path="doc.Tables(10).Rows(1).HeadingFormat", value=value["value"], doc_key="smoke")

            # Protection and export.
            await call("word_protect_document", doc_key="smoke", password="smoke", protection_type=0)
            await call("word_unprotect_document", doc_key="smoke", password="smoke")
            await call("word_update_fields", doc_key="smoke")
            await call("word_save_document", doc_key="smoke", path=str(output_doc))
            await call("word_export_pdf", path=str(output_pdf), doc_key="smoke")
            await call("word_close_document", doc_key="smoke")

            print(f"SMOKE TEST PASSED: {output_doc}")
            print(f"PDF EXPORTED: {output_pdf}")


if __name__ == "__main__":
    asyncio.run(main())
