"""CLI entry-point tests: argument parsing, file/directory dispatch and exit codes."""

import pytest

import allmarkdown
import allmarkdown.cli as cli


def test_help_exits_zero(capsys):
    with pytest.raises(SystemExit) as exc:
        cli.main(["--help"])
    assert exc.value.code == 0
    assert "Convert docx / pdf / xlsx / xls / txt" in capsys.readouterr().out


def test_version_exits_zero(capsys):
    with pytest.raises(SystemExit) as exc:
        cli.main(["--version"])
    assert exc.value.code == 0
    out = capsys.readouterr().out
    assert "allmarkdown" in out
    assert allmarkdown.__version__ in out


def test_missing_path_errors(capsys):
    with pytest.raises(SystemExit) as exc:
        cli.main(["/nonexistent/path"])
    assert exc.value.code == 2
    assert "does not exist" in capsys.readouterr().err


def test_invalid_fill_merged_cells_errors():
    with pytest.raises(SystemExit) as exc:
        cli.main(["--fill-merged-cells", "invalid", "x.txt"])
    assert exc.value.code == 2


def test_single_file(tmp_path, capsys):
    txt = tmp_path / "doc.txt"
    txt.write_text("第一章 总则\n\n正文\n", encoding="utf-8")
    assert cli.main([str(txt)]) == 0
    assert "Converted:" in capsys.readouterr().out
    assert (tmp_path / "doc.md").exists()


def test_single_file_output_dir(tmp_path, capsys):
    txt = tmp_path / "doc.txt"
    txt.write_text("正文\n", encoding="utf-8")
    out = tmp_path / "out"
    assert cli.main([str(txt), "-o", str(out)]) == 0
    assert (out / "doc.md").exists()


def test_single_file_add_toc(tmp_path):
    txt = tmp_path / "doc.txt"
    txt.write_text("第一章 总则\n\n正文\n", encoding="utf-8")
    assert cli.main([str(txt), "--add-toc"]) == 0
    assert "## 目录" in (tmp_path / "doc.md").read_text(encoding="utf-8")


def test_directory(tmp_path, capsys):
    (tmp_path / "a.txt").write_text("第一章 总则\n\n正文\n", encoding="utf-8")
    (tmp_path / "b.txt").write_text("第二章 分则\n\n正文\n", encoding="utf-8")
    assert cli.main([str(tmp_path)]) == 0
    assert "Done: 2 succeeded, 0 failed" in capsys.readouterr().out
    assert (tmp_path / "a.md").exists()
    assert (tmp_path / "b.md").exists()


def test_directory_failure(tmp_path, capsys, monkeypatch):
    (tmp_path / "a.txt").write_text("正文\n", encoding="utf-8")

    def fake_convert_all(*args, **kwargs):
        return [
            {"file_path": "a.txt", "error": None},
            {"file_path": "b.txt", "error": "boom"},
        ]

    monkeypatch.setattr(cli, "convert_all", fake_convert_all)
    assert cli.main([str(tmp_path)]) == 1
    out = capsys.readouterr().out
    assert "Done: 1 succeeded, 1 failed" in out
    assert "b.txt: boom" in out