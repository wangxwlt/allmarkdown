"""Core orchestration tests: skip logic, registration, convert_to_md and convert_all."""

import os
from pathlib import Path

import pytest

from allmarkdown.core import (
    _CONVERTERS,
    SUPPORTED_EXTENSIONS,
    _should_skip,
    convert_all,
    convert_to_md,
    register,
)


def test_should_skip():
    assert _should_skip(Path(".DS_Store")) is True
    assert _should_skip(Path("Thumbs.db")) is True
    assert _should_skip(Path("~$temp.docx")) is True
    assert _should_skip(Path("._resource")) is True
    assert _should_skip(Path(".hidden")) is True
    assert _should_skip(Path("normal.txt")) is False


def test_register():
    ext = ".testxyz"

    @register(ext)
    def fake_convert(file_path, **options):
        return "fake"

    try:
        assert ext in SUPPORTED_EXTENSIONS
        assert _CONVERTERS[ext] is fake_convert
    finally:
        SUPPORTED_EXTENSIONS.discard(ext)
        _CONVERTERS.pop(ext, None)


def test_convert_to_md_doc_rejected(tmp_path):
    doc = tmp_path / "old.doc"
    doc.write_text("x", encoding="utf-8")
    with pytest.raises(ValueError, match=r"\.doc format"):
        convert_to_md(doc)


def test_convert_to_md_unsupported_ext(tmp_path):
    f = tmp_path / "file.xyz"
    f.write_text("x", encoding="utf-8")
    with pytest.raises(ValueError, match="Unsupported file format"):
        convert_to_md(f)


def test_convert_to_md_no_output_dir(tmp_path):
    txt = tmp_path / "doc.txt"
    txt.write_text("正文\n", encoding="utf-8")
    path, content = convert_to_md(txt)
    assert path == txt
    assert "正文" in content


def test_convert_to_md_with_output_dir(tmp_path):
    txt = tmp_path / "doc.txt"
    txt.write_text("正文\n", encoding="utf-8")
    out = tmp_path / "out"
    path, content = convert_to_md(txt, output_dir=out)
    assert path == out / "doc.md"
    assert path.exists()
    assert "正文" in content


def test_convert_to_md_add_toc(tmp_path):
    txt = tmp_path / "doc.txt"
    txt.write_text("第一章 总则\n\n正文\n", encoding="utf-8")
    _, content = convert_to_md(txt, output_dir=tmp_path / "out", add_toc=True)
    assert "## 目录" in content
    assert "[第一章 总则]" in content


def test_convert_all_basic(tmp_path):
    (tmp_path / "a.txt").write_text("第一章 总则\n\n正文\n", encoding="utf-8")
    (tmp_path / "b.txt").write_text("第二章 分则\n\n正文\n", encoding="utf-8")
    out = tmp_path / "out"
    results = convert_all(tmp_path, output_dir=out)
    assert len(results) == 2
    assert all(r["error"] is None for r in results)
    assert (out / "a.md").exists()
    assert (out / "b.md").exists()


def test_convert_all_skips_unsupported_and_hidden(tmp_path):
    (tmp_path / "a.txt").write_text("正文\n", encoding="utf-8")
    (tmp_path / "b.xyz").write_text("x", encoding="utf-8")
    (tmp_path / ".hidden").write_text("x", encoding="utf-8")
    results = convert_all(tmp_path, output_dir=tmp_path / "out")
    assert len(results) == 1
    assert results[0]["file_path"] == "a.txt"


def test_convert_all_cache(tmp_path):
    src = tmp_path / "a.txt"
    src.write_text("正文\n", encoding="utf-8")
    out = tmp_path / "out"
    out.mkdir()
    md = out / "a.md"
    md.write_text("cached content", encoding="utf-8")
    newer = src.stat().st_mtime + 10
    os.utime(md, (newer, newer))
    results = convert_all(tmp_path, output_dir=out)
    assert len(results) == 1
    assert results[0]["error"] is None
    assert results[0]["md_content"] == "cached content"


@pytest.mark.parametrize("force", [False, True])
def test_convert_all_same_stem_keeps_both_formats(tmp_path, force):
    from docx import Document

    src, out = tmp_path / "src", tmp_path / "out"
    folder = src / "invoices"
    folder.mkdir(parents=True)
    (folder / "may.txt").write_text("text invoice", encoding="utf-8")
    doc = Document()
    doc.add_paragraph("word invoice")
    doc.save(folder / "may.docx")
    (src / "may.txt").write_text("summary", encoding="utf-8")
    legacy = out / "invoices" / "may.md"
    legacy.parent.mkdir(parents=True)
    legacy.write_text("ambiguous old output", encoding="utf-8")
    newer = legacy.stat().st_mtime + 10
    os.utime(legacy, (newer, newer))

    rows = convert_all(src, out, force_reconvert=force)
    expected = {
        "invoices/may.txt": ("text invoice", "invoices/may.txt.md"),
        "invoices/may.docx": ("word invoice", "invoices/may.docx.md"),
        "may.txt": ("summary", "may.md"),
    }
    assert len(rows) == len(expected)
    for row in rows:
        assert row["error"] is None
        content, target = expected[Path(row["file_path"]).as_posix()]
        assert content in row["md_content"]
        assert (out / target).read_text(encoding="utf-8") == row["md_content"]
    assert legacy.read_text(encoding="utf-8") == "ambiguous old output"


def test_convert_all_same_stem_caches_each_file_separately(tmp_path):
    src, out = tmp_path / "src", tmp_path / "out"
    src.mkdir()
    out.mkdir()
    for ext in ("txt", "pdf"):
        file = src / f"notes.{ext}"
        file.touch()
        cache = out / f"notes.{ext}.md"
        cache.write_text(f"cached {ext}", encoding="utf-8")
        newer = file.stat().st_mtime + 10
        os.utime(cache, (newer, newer))
    rows = convert_all(src, out)
    assert {r["file_path"]: r["md_content"] for r in rows} == {
        "notes.txt": "cached txt", "notes.pdf": "cached pdf",
    }


def test_convert_all_after_removing_one_format(tmp_path, monkeypatch):
    src, out = tmp_path / "src", tmp_path / "out"
    src.mkdir()
    text, sibling = src / "week.txt", src / "week.pdf"
    text.write_text("remaining document", encoding="utf-8")
    os.utime(text, (1700000000, 1700000000))
    sibling.touch()
    monkeypatch.setitem(_CONVERTERS, ".pdf", lambda *args, **kwargs: "PDF")
    convert_all(src, out)
    assert (out / "week.txt.md").is_file()
    sibling.unlink()
    convert_all(src, out)
    target = out / "week.md"
    assert "remaining document" in target.read_text(encoding="utf-8")

    def unexpected_conversion(*args, **kwargs):
        pytest.fail("Expected a cache hit after the first run without week.pdf")

    monkeypatch.setitem(_CONVERTERS, ".txt", unexpected_conversion)
    assert convert_all(src, out)[0]["md_content"] == target.read_text(encoding="utf-8")


@pytest.mark.parametrize(("name", "sibling", "expected"), [
    ("may.txt", "may.pdf", "may.txt.md"),
    ("may.pdf.txt", None, "may.pdf.txt.md"),
    ("may.txt", "may.unsupported", "may.md"),
])
def test_single_and_batch_use_same_name(tmp_path, name, sibling, expected, monkeypatch):
    monkeypatch.setitem(_CONVERTERS, ".pdf", lambda *args, **kwargs: "PDF")
    src = tmp_path / "src"
    src.mkdir()
    text = src / name
    text.write_text("invoice", encoding="utf-8")
    if sibling:
        (src / sibling).touch()
    single, content = convert_to_md(text, tmp_path / "single")
    assert single.name == expected
    convert_all(src, tmp_path / "batch")
    assert (tmp_path / "batch" / expected).read_text(encoding="utf-8") == content


def test_convert_all_compound_stem_cannot_take_another_files_cache(tmp_path):
    src = tmp_path / "week.pdf.txt"
    src.write_text("plain text", encoding="utf-8")
    out = tmp_path / "out"
    out.mkdir()
    cache = out / "week.pdf.md"
    cache.write_text("converted PDF", encoding="utf-8")
    newer = src.stat().st_mtime + 10
    os.utime(cache, (newer, newer))
    rows = convert_all(tmp_path, out)
    assert "plain text" in rows[0]["md_content"]
    assert (out / "week.pdf.txt.md").read_text(encoding="utf-8") == rows[0]["md_content"]
    assert cache.read_text(encoding="utf-8") == "converted PDF"


def test_convert_all_force_reconvert(tmp_path):
    src = tmp_path / "a.txt"
    src.write_text("正文\n", encoding="utf-8")
    out = tmp_path / "out"
    out.mkdir()
    md = out / "a.md"
    md.write_text("cached content", encoding="utf-8")
    newer = src.stat().st_mtime + 10
    os.utime(md, (newer, newer))
    results = convert_all(tmp_path, output_dir=out, force_reconvert=True)
    assert len(results) == 1
    assert "cached content" not in results[0]["md_content"]


def test_convert_all_error_isolation(tmp_path, monkeypatch):
    (tmp_path / "a.txt").write_text("正文\n", encoding="utf-8")
    (tmp_path / "b.txt").write_text("正文\n", encoding="utf-8")
    out = tmp_path / "out"

    real_convert = convert_to_md

    def flaky(file_path, output_dir=None, **kwargs):
        if file_path.name == "b.txt":
            raise RuntimeError("boom")
        return real_convert(file_path, output_dir, **kwargs)

    monkeypatch.setattr("allmarkdown.core.convert_to_md", flaky)
    results = convert_all(tmp_path, output_dir=out)
    assert len(results) == 2
    errors = {r["file_path"]: r["error"] for r in results}
    assert errors["a.txt"] is None
    assert "boom" in errors["b.txt"]
    assert (out / "a.md").exists()
    assert not (out / "b.md").exists()


def test_convert_all_no_output_dir(tmp_path):
    (tmp_path / "a.txt").write_text("正文\n", encoding="utf-8")
    results = convert_all(tmp_path)
    assert len(results) == 1
    assert results[0]["error"] is None
    assert not (tmp_path / "a.md").exists()


def test_convert_all_progress_callback(tmp_path):
    (tmp_path / "a.txt").write_text("正文\n", encoding="utf-8")
    calls = []
    convert_all(tmp_path, output_dir=tmp_path / "out",
                progress_callback=lambda *args: calls.append(args))
    assert calls
    assert calls[-1][0].startswith("Done:")