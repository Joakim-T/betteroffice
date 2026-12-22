"""Rewrites fixtures/edit_session.json with edits the browser engine made. Needs bun and the docx wasm."""

import base64
import io
import json
import subprocess
import sys
import zipfile
from pathlib import Path

import betteroffice_docx as bo
from conftest import PARTS, ROOT, W, W14, R

HERE = Path(__file__).parent


XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
MICROSOFT = "http://schemas.microsoft.com/office/2011/relationships"
WORD_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml"


def run(text):
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def paragraph(para_id, content):
    return f'<w:p w14:paraId="{para_id}">{content}</w:p>'


def comment(comment_id, author, para_id, text):
    return (
        f'<w:comment w:id="{comment_id}" w:author="{author}" w:date="2026-03-01T00:00:00Z">'
        f"{paragraph(para_id, run(text))}</w:comment>"
    )


def with_entries(xml, entries, end):
    return xml.replace(end, entries + end)


def source():
    body = "".join(
        paragraph(f"6000000{index}", run(f"{name} plain"))
        for index, name in enumerate(["Alpha", "Gamma", "Delta"], 1)
    )
    body += paragraph(
        "60000004",
        run("Keeps ") + '<w:commentRangeStart w:id="1"/>' + run("marked")
        + '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>',
    )
    parts = {
        **PARTS,
        "[Content_Types].xml": with_entries(
            PARTS["[Content_Types].xml"],
            f'<Override PartName="/word/comments.xml" ContentType="{WORD_TYPE}.comments+xml"/>'
            '<Override PartName="/word/commentsExtended.xml"'
            f' ContentType="{WORD_TYPE}.commentsExtended+xml"/>',
            "</Types>",
        ),
        "word/_rels/document.xml.rels": with_entries(
            PARTS["word/_rels/document.xml.rels"],
            f'<Relationship Id="rIdComments" Type="{R}/comments" Target="comments.xml"/>'
            f'<Relationship Id="rIdExtended" Type="{MICROSOFT}/commentsExtended"'
            ' Target="commentsExtended.xml"/>',
            "</Relationships>",
        ),
        "word/comments.xml": (
            f'{XML}<w:comments xmlns:w="{W}" xmlns:w14="{W14}">'
            f'{comment(1, "Ann", "61000001", "Remark")}{comment(2, "Bo", "61000002", "Reply")}'
            "</w:comments>"
        ),
        "word/commentsExtended.xml": (
            f'{XML}<w15:commentsEx xmlns:w15="{W15}">'
            '<w15:commentEx w15:paraId="61000001" w15:done="1"/>'
            '<w15:commentEx w15:paraId="61000002" w15:paraIdParent="61000001" w15:done="0"/>'
            "</w15:commentsEx>"
        ),
        "word/document.xml": (
            f'{XML}<w:document xmlns:w="{W}" xmlns:w14="{W14}" xmlns:r="{R}"><w:body>{body}'
            '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/>'
            '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440"'
            ' w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
            "</w:sectPr></w:body></w:document>"
        ),
        "word/header1.xml": (
            f'{XML}<w:hdr xmlns:w="{W}" xmlns:w14="{W14}">'
            f'{paragraph("60000009", run("Header plain"))}</w:hdr>'
        ),
    }
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, text in parts.items():
            archive.writestr(zipfile.ZipInfo(name), text, zipfile.ZIP_DEFLATED)
    return buffer.getvalue()


def main(bun):
    encode = lambda data: base64.b64encode(data).decode()
    package = source()
    opening = bo.EditSession.prepare(package, generation="draft-1")
    given = {"source": encode(package), "seed": encode(opening.seed)}
    edited = subprocess.run(
        [bun, str(HERE / "edit_session_updates.ts"), "hf:rIdHeader"],
        input=json.dumps(given), capture_output=True, text=True, cwd=ROOT, timeout=120,
    )
    if edited.returncode:
        raise SystemExit(
            f"edit_session_updates.ts exited with {edited.returncode}:\n"
            f"{edited.stderr or edited.stdout}"
        )
    fixture = {
        **given,
        "generation": opening.generation,
        "record": encode(opening.record),
        "digest": encode(opening.head.digest),
        "updates": json.loads(edited.stdout),
    }
    target = HERE / "fixtures" / "edit_session.json"
    target.parent.mkdir(exist_ok=True)
    target.write_text(json.dumps(fixture, indent=1) + "\n")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "bun")
