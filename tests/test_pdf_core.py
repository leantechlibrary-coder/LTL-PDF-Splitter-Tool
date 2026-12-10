"""PDF処理のスモークテスト。

Dependabotの更新PR（PyMuPDF・PyQt6）はこのテストが通ることを前提に取り込む。
テスト用PDFはその場で作る（バイナリをリポジトリに置かない）。
"""
import pymupdf
import pytest

import pdf_splitter as ps


def make_pdf(path, pages=3, **save_kwargs):
    doc = pymupdf.open()
    for i in range(pages):
        page = doc.new_page()
        page.insert_text((72, 72), f"page {i + 1}")
    doc.save(path, **save_kwargs)
    doc.close()
    return path


# --- 基本動作 -----------------------------------------------------------------

def test_mupdf_version_is_reported():
    assert "MuPDF" in ps.mupdf_version()


def test_split_normal_pdf(tmp_path):
    src = make_pdf(tmp_path / "evidence.pdf", pages=3)
    doc = ps.open_pdf_document(src)
    ranges = ps.compute_ranges([0, 2], doc.page_count)
    assert ranges == [(0, 1), (2, 2)]

    out_dir = ps.make_output_dir(src)
    files = ps.split_document(doc, ranges, out_dir, "evidence")
    doc.close()

    assert [f.name for f in files] == ["evidence_001.pdf", "evidence_002.pdf"]
    counts = [pymupdf.open(f).page_count for f in files]
    assert counts == [2, 1]


def test_output_dir_gets_numbered(tmp_path):
    src = make_pdf(tmp_path / "a.pdf")
    first = ps.make_output_dir(src)
    second = ps.make_output_dir(src)
    assert first.name == "a_分割"
    assert second.name == "a_分割_2"


def test_compute_ranges_ignores_out_of_range():
    assert ps.compute_ranges([], 5) == [(0, 4)]
    assert ps.compute_ranges([0, 3, 3, 99], 5) == [(0, 2), (3, 4)]


# --- 信頼できない入力（M5, L2, M3） -------------------------------------------

def test_rejects_svg_with_pdf_extension(tmp_path):
    fake = tmp_path / "fake.pdf"
    fake.write_text(
        '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"></svg>'
    )
    with pytest.raises(ps.PDFLoadError):
        ps.open_pdf_document(fake)


def test_rejects_garbage(tmp_path):
    bad = tmp_path / "bad.pdf"
    bad.write_bytes(b"%PDF-1.7\n" + b"\x00garbage" * 100)
    with pytest.raises(ps.PDFLoadError):
        ps.open_pdf_document(bad)


def test_rejects_user_password_pdf(tmp_path):
    src = make_pdf(
        tmp_path / "locked.pdf",
        encryption=pymupdf.PDF_ENCRYPT_AES_256, owner_pw="o", user_pw="u",
    )
    with pytest.raises(ps.PDFLoadError, match="パスワード"):
        ps.open_pdf_document(src)


def test_rejects_too_many_pages(tmp_path, monkeypatch):
    monkeypatch.setattr(ps, "MAX_PAGES", 5)
    src = make_pdf(tmp_path / "many.pdf", pages=6)
    with pytest.raises(ps.PDFLoadError, match="ページ数"):
        ps.open_pdf_document(src)


def test_rejects_too_large_file(tmp_path, monkeypatch):
    monkeypatch.setattr(ps, "MAX_FILE_SIZE", 10)
    src = make_pdf(tmp_path / "big.pdf")
    with pytest.raises(ps.PDFLoadError, match="大きすぎ"):
        ps.open_pdf_document(src)


def test_thumbnail_zoom_limits():
    assert ps.thumbnail_zoom(pymupdf.Rect(0, 0, 595, 842), 250) == pytest.approx(250 / 595)
    # 幅1pt×高さ14400ptのような異常なページは描画しない
    assert ps.thumbnail_zoom(pymupdf.Rect(0, 0, 1, 14400), 250) is None
    assert ps.thumbnail_zoom(pymupdf.Rect(0, 0, 0.5, 100), 250) is None
    assert ps.thumbnail_zoom(pymupdf.Rect(0, 0, 20000, 20000), 250) is None
    # 縦長ページは高さで倍率を抑える
    zoom = ps.thumbnail_zoom(pymupdf.Rect(0, 0, 100, 1500), 250)
    assert 1500 * zoom <= 250 * 1.5 + 1e-6


# --- 制限付きPDF（M2） ---------------------------------------------------------

def test_detects_owner_password_restrictions(tmp_path):
    plain = make_pdf(tmp_path / "plain.pdf")
    restricted = make_pdf(
        tmp_path / "restricted.pdf",
        encryption=pymupdf.PDF_ENCRYPT_AES_256, owner_pw="owner",
        permissions=pymupdf.PDF_PERM_PRINT,
    )
    with ps.open_pdf_document(plain) as doc:
        assert not ps.has_restrictions(doc)
    with ps.open_pdf_document(restricted) as doc:
        assert ps.has_restrictions(doc)


# --- 危険なリンク・注釈の除去（M1） --------------------------------------------

def test_split_removes_links_and_dangerous_annots(tmp_path):
    src = tmp_path / "malicious.pdf"
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_link({
        "kind": pymupdf.LINK_URI, "from": pymupdf.Rect(10, 10, 100, 30),
        "uri": "https://attacker.example/track",
    })
    page.insert_link({
        "kind": pymupdf.LINK_LAUNCH, "from": pymupdf.Rect(10, 40, 100, 60),
        "file": "C:\\Windows\\System32\\calc.exe",
    })
    page.add_text_annot((200, 200), "相手方のコメント")
    page.add_file_annot((300, 300), b"payload", "payload.exe")
    note = page.add_text_annot((250, 250), "action")
    doc.xref_set_key(note.xref, "A", "<</S/URI/URI(https://attacker.example/a)>>")
    doc.xref_set_key(page.xref, "AA", "<</O<</S/URI/URI(https://attacker.example/open)>>>>")
    widget = pymupdf.Widget()
    widget.field_type = pymupdf.PDF_WIDGET_TYPE_TEXT
    widget.field_name = "f1"
    widget.rect = pymupdf.Rect(10, 400, 200, 420)
    page.add_widget(widget)
    doc.save(src)
    doc.close()

    doc = ps.open_pdf_document(src)
    out_dir = ps.make_output_dir(src)
    (out,) = ps.split_document(doc, [(0, 0)], out_dir, "malicious")
    doc.close()

    result = pymupdf.open(out)
    page = result[0]
    assert page.get_links() == []
    assert list(page.widgets()) == []
    annots = list(page.annots())
    # ふつうのコメント注釈は証拠の一部として残す
    assert [a.info["content"] for a in annots] == ["相手方のコメント"]
    assert result.xref_get_key(page.xref, "AA")[0] == "null"
    assert result.embfile_count() == 0
    raw = result.tobytes()
    assert b"attacker.example" not in raw
    assert b"calc.exe" not in raw
