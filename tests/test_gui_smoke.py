"""GUIの起動確認（画面は出さない）"""
import pymupdf
import pytest

from PyQt6.QtWidgets import QApplication, QMessageBox

import pdf_splitter as ps


@pytest.fixture(scope="module")
def app():
    return QApplication.instance() or QApplication([])


def test_window_loads_and_resets(app, tmp_path, monkeypatch):
    src = tmp_path / "gui.pdf"
    doc = pymupdf.open()
    for _ in range(12):
        doc.new_page()
    doc.save(src)
    doc.close()

    window = ps.PDFSplitterWindow()
    window.load_pdf(str(src))
    assert window.pdf_document is not None
    assert len(window.thumbnails) == 12
    assert window.split_button.isEnabled()
    assert not window._busy

    # 不正なファイルを開くと状態が片付き、ボタンも無効になる
    fake = tmp_path / "fake.pdf"
    fake.write_text("not a pdf")
    errors = []
    monkeypatch.setattr(QMessageBox, "critical", lambda *a, **k: errors.append(a))
    window.load_pdf(str(fake))
    assert errors
    assert window.pdf_document is None
    assert window.pdf_path is None
    assert window.thumbnails == []
    assert not window.split_button.isEnabled()
    window.close()


def test_about_dialog_builds(app):
    dlg = ps.AboutDialog()
    assert dlg.windowTitle()
    dlg.close()
