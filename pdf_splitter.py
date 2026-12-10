import sys
import os
import logging
from pathlib import Path
import pymupdf  # PyMuPDF
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QScrollArea, QLabel, QFileDialog, QMessageBox,
    QStatusBar, QFrame, QGridLayout, QSlider, QDialog, QTextEdit,
    QProgressDialog
)
from PyQt6.QtCore import Qt, QSize, QTimer, QUrl
from PyQt6.QtGui import (
    QPixmap, QImage, QDragEnterEvent, QDropEvent, QFont, QColor,
    QDesktopServices
)


APP_VERSION = "1.1.0"

logger = logging.getLogger("pdf_splitter")


# ============================================================================
# PDF処理（GUIに依存しない部分。tests/ から直接テストする）
# ============================================================================

# 入力の上限（細工されたPDFによるフリーズ・メモリ枯渇の防止）
MAX_FILE_SIZE = 500 * 1024 * 1024   # 500MB
PAGE_WARN_THRESHOLD = 1000          # これを超えたら読み込み前に確認
MAX_PAGES = 10000                   # これを超えたら読み込まない

# サムネイル描画を諦めるページ寸法（pt）
MIN_PAGE_SIDE = 1.0
MAX_PAGE_SIDE = 14400.0             # PDF仕様上のページ寸法の上限
MAX_ASPECT_RATIO = 20.0

# 分割後のPDFから取り除く注釈の種類（クリックで外部ファイル・メディアを開くもの）
DANGEROUS_ANNOT_TYPES = {
    pymupdf.PDF_ANNOT_FILE_ATTACHMENT,
    pymupdf.PDF_ANNOT_SOUND,
    pymupdf.PDF_ANNOT_MOVIE,
    pymupdf.PDF_ANNOT_SCREEN,
    pymupdf.PDF_ANNOT_RICH_MEDIA,
}


class PDFLoadError(Exception):
    """利用者にそのまま見せてよい読み込みエラー"""


def mupdf_version() -> str:
    """同梱されているPyMuPDF / MuPDFのバージョン（脆弱性の追従確認用）"""
    return f"PyMuPDF {pymupdf.VersionBind} / MuPDF {pymupdf.VersionFitz}"


def open_pdf_document(file_path):
    """信頼できないPDFを検証してから開く。

    中身がPDFでないファイル（拡張子だけ .pdf のSVG・XPS等）、閲覧パスワード付き、
    0ページ、大きすぎるファイルは PDFLoadError にする。
    """
    path = Path(file_path)
    try:
        size = path.stat().st_size
    except OSError:
        raise PDFLoadError("ファイルを開けませんでした。")
    if size > MAX_FILE_SIZE:
        raise PDFLoadError(
            f"ファイルが大きすぎます（上限 {MAX_FILE_SIZE // (1024 * 1024)}MB）。"
        )

    with open(path, "rb") as f:
        head = f.read(1024)
    if b"%PDF-" not in head:
        raise PDFLoadError("PDFファイルではありません。")

    try:
        doc = pymupdf.open(path, filetype="pdf")
    except Exception:
        logger.exception("pymupdf.open failed")
        raise PDFLoadError("PDFファイルが壊れているか、読み込めない形式です。")

    if not doc.is_pdf:
        doc.close()
        raise PDFLoadError("PDFファイルではありません。")
    if doc.needs_pass:
        doc.close()
        raise PDFLoadError(
            "閲覧パスワードが設定されたPDFには対応していません。\n"
            "事前にパスワードを解除してから開いてください。"
        )
    if doc.page_count == 0:
        doc.close()
        raise PDFLoadError("ページがありません。")
    if doc.page_count > MAX_PAGES:
        count = doc.page_count
        doc.close()
        raise PDFLoadError(
            f"ページ数が多すぎます（{count}ページ。上限 {MAX_PAGES}ページ）。"
        )
    return doc


def has_restrictions(doc) -> bool:
    """オーナーパスワード（印刷・編集などの制限）が付いているか"""
    return bool(doc.metadata.get("encryption"))


def thumbnail_zoom(rect, size):
    """サムネイルの倍率。異常な寸法のページは None（描画しない）"""
    w, h = rect.width, rect.height
    if (
        w < MIN_PAGE_SIDE or h < MIN_PAGE_SIDE
        or w > MAX_PAGE_SIDE or h > MAX_PAGE_SIDE
        or max(w / h, h / w) > MAX_ASPECT_RATIO
    ):
        return None
    # 幅だけでなく高さでも上限をかける
    return min(size / w, size * 1.5 / h)


def compute_ranges(selected_pages, page_count):
    """分割の先頭ページ（0始まり）から (開始, 終了) の範囲リストを作る"""
    ranges = []
    start = 0
    for page_num in sorted(set(selected_pages)):
        if page_num <= 0 or page_num >= page_count:
            continue
        ranges.append((start, page_num - 1))
        start = page_num
    ranges.append((start, page_count - 1))
    return ranges


def make_output_dir(pdf_path) -> Path:
    """出力先フォルダを作成（同名フォルダがある場合は連番を付与）"""
    pdf_path = Path(pdf_path)
    parent_dir = pdf_path.parent
    base_name = pdf_path.stem
    output_dir = parent_dir / f"{base_name}_分割"
    counter = 2
    while output_dir.exists():
        output_dir = parent_dir / f"{base_name}_分割_{counter}"
        counter += 1
    output_dir.mkdir()
    return output_dir


def _has_action(doc, xref) -> bool:
    for key in ("A", "AA"):
        kind, _ = doc.xref_get_key(xref, key)
        if kind != "null":
            return True
    return False


def sanitize_document(doc):
    """分割後のPDFから、クリック等で外部を開く仕掛けを取り除く。

    通常の注釈（コメント・ハイライト等）は証拠の一部でありうるので残す。
    """
    for page in doc:
        # ページを開いた時に動くアクション
        if doc.xref_get_key(page.xref, "AA")[0] != "null":
            doc.xref_set_key(page.xref, "AA", "null")
        for annot in list(page.annots()):
            if annot.type[0] in DANGEROUS_ANNOT_TYPES or _has_action(doc, annot.xref):
                page.delete_annot(annot)
        for widget in list(page.widgets()):
            page.delete_widget(widget)


def split_document(doc, ranges, output_dir, base_name):
    """範囲ごとに新しいPDFを作って保存し、出力パスのリストを返す"""
    output_dir = Path(output_dir)
    output_files = []
    for i, (start, end) in enumerate(ranges, 1):
        output_path = output_dir / f"{base_name}_{i:03d}.pdf"
        new_pdf = pymupdf.open()
        try:
            # リンク・フォームは引き継がない（分割でページ内リンクは壊れるため実害は無い）
            new_pdf.insert_pdf(
                doc, from_page=start, to_page=end, links=False, widgets=False
            )
            sanitize_document(new_pdf)
            new_pdf.save(output_path, garbage=3, deflate=True)
        finally:
            new_pdf.close()
        output_files.append(output_path)
    return output_files


def setup_logging():
    """エラー詳細は画面ではなくログファイルに残す"""
    base = os.environ.get("LOCALAPPDATA") or str(Path.home() / ".local" / "state")
    log_dir = Path(base) / "LeanTechLibrary" / "PDFSplitter"
    try:
        log_dir.mkdir(parents=True, exist_ok=True)
        handler = logging.FileHandler(log_dir / "pdf_splitter.log", encoding="utf-8")
    except OSError:
        handler = logging.NullHandler()
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    logger.addHandler(handler)
    logger.setLevel(logging.INFO)
    logger.info("start v%s (%s)", APP_VERSION, mupdf_version())
    return log_dir


# ============================================================================
# GUI
# ============================================================================


class TextViewerDialog(QDialog):
    """テキスト全文表示用の子ダイアログ"""

    def __init__(self, parent, title: str, content: str):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.resize(620, 500)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)

        text_edit = QTextEdit()
        text_edit.setReadOnly(True)
        text_edit.setPlainText(content)
        text_edit.setFont(QFont("Yu Gothic UI", 9))
        text_edit.moveCursor(text_edit.textCursor().MoveOperation.Start)
        layout.addWidget(text_edit)

        close_btn = QPushButton("閉じる")
        close_btn.setFixedWidth(100)
        close_btn.clicked.connect(self.accept)
        btn_layout = QHBoxLayout()
        btn_layout.addStretch()
        btn_layout.addWidget(close_btn)
        layout.addLayout(btn_layout)


class AboutDialog(QDialog):
    """カスタムAboutダイアログ（操作説明書・README・ライセンス情報へのリンク付き）"""

    # --- 埋め込みテキスト定数 ---
    # MSIX / Microsoft Store 配布前提で改訂済み

    README_TEXT = (
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
        "PDF証拠整理ツール\n"
        "README\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "この度はPDF証拠整理ツールをご利用いただき、\n"
        "誠にありがとうございます。\n\n"
        "本ツールは、訴訟・紛争案件における証拠整理業務を\n"
        "効率化するために開発された専用ツールです。\n\n\n"
        "■ 販売・更新終了のお知らせ（2026年12月10日）\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "本ツールの機能は、新しい「書証準備ツール」に統合します。\n"
        "本アップデートをもって、不具合修正・セキュリティ対応を含む\n"
        "本ツールの更新を終了します。\n\n"
        "引き続きお使いいただくことはできますが、今後見つかった不具合や\n"
        "セキュリティ上の問題は修正されません。\n"
        "「書証準備ツール」は近日公開予定です。\n\n"
        "これまでご利用いただき、誠にありがとうございました。\n\n\n"
        "■ 収録ツール\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "・PDF分割ツール\n"
        "  PDFファイルを複数の分割ポイントで一度に分割\n\n"
        "・証拠番号付与ツール\n"
        "  PDFファイルに証拠番号（甲第○号証等）を自動付与\n\n\n"
        "■ 動作環境\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "OS：Windows 10 / 11（64bit）\n"
        "メモリ：8GB以上推奨\n"
        "ストレージ：500MB以上の空き容量\n\n\n"
        "■ 起動方法\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Microsoft Storeからインストール後、\n"
        "スタートメニューから起動してください。\n\n\n"
        "■ クイックスタート\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "＜PDF分割ツール＞\n"
        "1. 「PDFを開く」で対象ファイルを選択\n"
        "2. 分割したい先頭ページをクリック（複数選択可）\n"
        "3. 「分割実行」をクリック\n\n"
        "＜証拠番号付与ツール＞\n"
        "1. 「フォルダを開く」でPDFファイルを読み込み\n"
        "2. ファイルの順番を調整（ドラッグ＆ドロップ）\n"
        "3. 証拠種別（甲/乙等）とフォント設定\n"
        "4. 「証拠番号を付与して保存」をクリック\n\n\n"
        "■ よくある質問\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Q. 元のPDFファイルが変更されることはありますか？\n"
        "A. ありません。常に新しいファイルとして保存されます。\n\n"
        "Q. Googleドライブに保存できますか？\n"
        "A. Googleドライブデスクトップの同期フォルダを\n"
        "   出力先に指定することで可能です。\n\n"
        "Q. 何号証まで対応していますか？\n"
        "A. システム上は9999号証まで対応しています。\n\n\n"
        "■ ご注意事項\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "・本ツールは現状有姿での提供となります\n"
        "・閲覧パスワード付きのPDFには対応していません\n"
        "・印刷・編集などの制限が付いたPDFを分割すると、分割後のファイルには\n"
        "  制限が付きません（分割前に確認画面が出ます）\n"
        "・分割後のファイルからは、リンク・フォーム・添付ファイル注釈など\n"
        "  外部を開く仕掛けを取り除いています\n"
        "・重要なファイルは必ずバックアップを取ってからご使用ください\n\n\n"
        "■ 免責事項\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "本ソフトウェアの使用により生じたいかなる損害についても、\n"
        "開発者は一切の責任を負いかねます。\n\n\n"
        "■ 著作権とライセンス\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "開発・販売：Lean Tech Library\n\n"
        "本ソフトウェアはAGPL-3.0ライセンスの下で配布されています。\n"
        "再配布の際はライセンス条件に従ってください。\n\n"
        "ソースコード：\n"
        "https://github.com/leantechlibrary-coder/LTL-PDF-Splitter-Tool\n"
    )

    MANUAL_TEXT = (
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
        "PDF証拠整理ツール 操作説明書\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "■ 目次\n"
        "  1. PDF分割ツールの使い方\n"
        "  2. 証拠番号付与ツールの使い方\n"
        "  3. よくある質問（FAQ）\n\n\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
        "1. PDF分割ツールの使い方\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "【基本操作】\n\n"
        "(1) PDFファイルを開く\n"
        "  ・「PDFを開く」ボタンをクリック\n"
        "  ・または、PDFファイルをウィンドウにドラッグ＆ドロップ\n\n"
        "(2) 分割ポイントを選択\n"
        "  ・サムネイル一覧が表示されます\n"
        "  ・分割したい先頭ページをクリック（青い枠が表示されます）\n"
        "  ・複数選択可能です（再クリックで解除）\n\n"
        "(3) 分割実行\n"
        "  ・「分割実行」ボタンをクリック\n"
        "  ・確認ダイアログが表示されるので「Yes」を選択\n"
        "  ・分割完了後、出力フォルダが自動的に開きます\n\n"
        "【サムネイル表示の調整】\n"
        "  ・画面右上のスライダーでサムネイルサイズと列数を調整できます\n"
        "  ・サイズ：100px～500px\n"
        "  ・列数：2列～6列\n\n"
        "【出力について】\n"
        "  ・出力先：元のPDFファイルと同じフォルダ内に\n"
        "    「元ファイル名_分割」フォルダを自動作成\n"
        "  ・同名フォルダがある場合は「_分割_2」「_分割_3」と連番が付きます\n"
        "  ・ファイル名：元ファイル名_001.pdf、元ファイル名_002.pdf...\n\n\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
        "2. 証拠番号付与ツールの使い方\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "【基本操作】\n\n"
        "(1) PDFファイルを読み込む\n"
        "  ・「フォルダを開く」：フォルダ内の全PDFファイルを読み込み\n"
        "  ・「ファイルを追加」：個別にファイルを選択して追加\n"
        "  ・ドラッグ＆ドロップ：ファイル/フォルダをウィンドウに直接ドロップ\n\n"
        "(2) ファイルの順番を調整\n"
        "  ・ファイルリストをドラッグ＆ドロップで並び替え\n"
        "  ・または「↑上へ」「↓下へ」ボタンで移動\n\n"
        "(3) 枝番の設定（必要な場合のみ）\n"
        "  ・枝番にしたいファイルを選択\n"
        "  ・「枝番にする」ボタンをクリック\n"
        "  ・例：第2号証の後に枝番を設定すると「甲02の1」「甲02の2」\n"
        "  ・解除する場合は「枝番を解除」ボタン\n\n"
        "(4) 証拠番号の設定\n"
        "  ・証拠種別：甲/乙/その他（カスタム文字列）\n"
        "  ・開始番号：通常は1から\n"
        "  ・証拠番号を印字する：チェックONで1ページ目右上に番号を印字\n"
        "  ・フォントサイズ：8pt～72pt（デフォルト16pt）\n"
        "  ・フォント色：赤/黒/青（デフォルト赤）\n\n"
        "(5) 実行\n"
        "  ・「証拠番号を付与して保存」ボタンをクリック\n"
        "  ・確認ダイアログで内容を確認\n"
        "  ・完了後、出力フォルダが自動的に開きます\n\n"
        "【出力について】\n"
        "  ・出力先：読み込んだファイルの親フォルダ内に\n"
        "    「親フォルダ名_番号付」フォルダを自動作成\n"
        "  ・ファイル名：「甲01.pdf」「甲02.pdf」「甲03の1.pdf」など\n\n\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
        "3. よくある質問（FAQ）\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Q. Googleドライブに保存できますか？\n"
        "A. Googleドライブデスクトップの同期フォルダを\n"
        "   出力先に指定することで可能です。\n\n"
        "Q. 何号証まで対応していますか？\n"
        "A. システム上は9999号証まで対応しています。\n\n"
        "Q. 元のファイルが上書きされることはありますか？\n"
        "A. ありません。常に別フォルダに新規ファイルとして出力されます。\n\n"
        "Q. 同じPDFを2回分割するとどうなりますか？\n"
        "A. 出力フォルダに「_分割_2」「_分割_3」と連番が付き、\n"
        "   前回の分割結果は上書きされません。\n\n"
        "Q. PDFにパスワードがかかっている場合は？\n"
        "A. 閲覧パスワード付きのPDFには対応していません。\n"
        "   事前にパスワードを解除してから処理してください。\n"
        "   印刷・編集の制限だけが付いたPDFは開けますが、分割後のファイルには\n"
        "   制限が付きません。分割前に確認画面が表示されます。\n\n"
        "Q. 分割後のPDFでリンクが消えています。\n"
        "A. 安全のため、分割後のファイルからはリンク・フォーム・添付ファイル注釈を\n"
        "   取り除いています。コメントやハイライトなどの注釈はそのまま残ります。\n\n"
        "Q. 開けるPDFの上限は？\n"
        "A. 500MB・10000ページまでです。1000ページを超える場合は確認画面が出ます。\n"
    )

    LICENSE_TEXT = (
        "================================================================================\n"
        "THIRD-PARTY SOFTWARE LICENSES\n"
        "PDF証拠整理ツール\n"
        "================================================================================\n\n"
        "本ソフトウェアは、以下のオープンソースソフトウェアを使用しています。\n"
        "各ソフトウェアのライセンス条項に従い、ライセンス情報を記載します。\n\n\n"
        "================================================================================\n"
        "1. PyMuPDF (fitz)\n"
        "================================================================================\n\n"
        "License: GNU Affero General Public License v3.0 (AGPL-3.0)\n"
        "Copyright: Artifex Software, Inc.\n"
        "Website: https://github.com/pymupdf/PyMuPDF\n\n"
        "ライセンス全文：https://www.gnu.org/licenses/agpl-3.0.txt\n\n\n"
        "================================================================================\n"
        "2. PyQt6\n"
        "================================================================================\n\n"
        "License: GNU General Public License v3.0 (GPL-3.0)\n"
        "Copyright: Riverbank Computing Limited\n"
        "Website: https://www.riverbankcomputing.com/software/pyqt/\n\n"
        "ライセンス全文：https://www.gnu.org/licenses/gpl-3.0.txt\n\n\n"
        "================================================================================\n"
        "3. Python\n"
        "================================================================================\n\n"
        "License: Python Software Foundation License (PSF)\n"
        "Copyright: Python Software Foundation\n"
        "Website: https://www.python.org/\n\n"
        "ライセンス全文：https://docs.python.org/3/license.html\n\n\n"
        "================================================================================\n"
        "本ソフトウェアのライセンス\n"
        "================================================================================\n\n"
        "本ソフトウェア（PDF証拠整理ツール）は、\n"
        "GNU Affero General Public License v3.0 (AGPL-3.0) の下で配布されます。\n"
        "再配布の際はライセンス条件に従ってください。\n\n"
        "ソースコード：\n"
        "https://github.com/leantechlibrary-coder/LTL-PDF-Splitter-Tool\n\n\n"
        "================================================================================\n"
        "免責事項\n"
        "================================================================================\n\n"
        "本ソフトウェアは「現状有姿」(AS IS) で提供され、いかなる保証もありません。\n"
        "本ソフトウェアの使用により生じたいかなる損害についても、開発者は\n"
        "一切の責任を負いません。\n"
    )

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("このソフトについて")
        self.resize(520, 480)
        self.setMinimumSize(400, 350)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 20, 20, 16)
        layout.setSpacing(12)

        title_label = QLabel(f"PDF分割ツール v{APP_VERSION}")
        title_label.setFont(QFont("Yu Gothic UI", 12, QFont.Weight.Bold))
        title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(title_label)

        about_text = QTextEdit()
        about_text.setReadOnly(True)
        about_text.setFont(QFont("Yu Gothic UI", 9))
        about_text.setPlainText(
            "【動作環境】\n"
            "Windows 10 / 11 (64bit)\n\n"
            "【重要】\n"
            "本ソフトウェアは法律専門職の業務効率化を目的としており、\n"
            "専門知識を前提とした設計です。\n\n"
            "【免責事項】\n"
            "本ソフトウェアは「現状有姿」(AS IS) で提供されます。\n"
            "本ソフトウェアの使用により生じたいかなる損害についても、\n"
            "開発者は一切の責任を負いません。\n"
            "重要なファイルは必ずバックアップを取ってからご使用ください。\n\n"
            "【お知らせ（2026年12月10日）】\n"
            "本ツールの機能は、新しい「書証準備ツール」に統合します。\n"
            "本アップデートをもって、不具合修正・セキュリティ対応を含む\n"
            "更新を終了します。\n\n"
            "【開発・販売】\n"
            "Lean Tech Library\n\n"
            f"【PDFエンジン】\n{mupdf_version()}\n\n"
            "ご使用前に操作説明書・READMEをご確認ください。"
        )
        layout.addWidget(about_text)

        link_layout = QHBoxLayout()
        link_layout.setSpacing(8)

        manual_btn = QPushButton("操作説明書")
        manual_btn.setToolTip("操作説明書を表示します")
        manual_btn.clicked.connect(self._show_manual)

        readme_btn = QPushButton("README")
        readme_btn.setToolTip("READMEを表示します")
        readme_btn.clicked.connect(self._show_readme)

        license_btn = QPushButton("ライセンス情報")
        license_btn.setToolTip("サードパーティライセンス情報を表示します")
        license_btn.clicked.connect(self._show_licenses)

        link_layout.addWidget(manual_btn)
        link_layout.addWidget(readme_btn)
        link_layout.addWidget(license_btn)
        layout.addLayout(link_layout)

        close_layout = QHBoxLayout()
        close_layout.addStretch()
        close_btn = QPushButton("閉じる")
        close_btn.setFixedWidth(100)
        close_btn.clicked.connect(self.accept)
        close_layout.addWidget(close_btn)
        close_layout.addStretch()
        layout.addLayout(close_layout)

    def _show_manual(self):
        dlg = TextViewerDialog(self, "操作説明書", self.MANUAL_TEXT)
        dlg.exec()

    def _show_readme(self):
        dlg = TextViewerDialog(self, "README", self.README_TEXT)
        dlg.exec()

    def _show_licenses(self):
        dlg = TextViewerDialog(self, "ライセンス情報", self.LICENSE_TEXT)
        dlg.exec()


def show_about_dialog():
    """Aboutダイアログを表示"""
    dlg = AboutDialog()
    dlg.exec()


class ThumbnailWidget(QFrame):
    """サムネイル表示用のウィジェット"""
    def __init__(self, page_num, pixmap, main_window, parent=None):
        super().__init__(parent)
        self.page_num = page_num
        self.selected = False
        self.main_window = main_window
        
        # フレームスタイルを設定
        self.setFrameShape(QFrame.Shape.Box)
        self.setLineWidth(2)
        
        layout = QVBoxLayout()
        layout.setContentsMargins(10, 10, 10, 10)
        
        # サムネイル画像
        self.image_label = QLabel()
        self.image_label.setPixmap(pixmap)
        self.image_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.image_label.mousePressEvent = self.mousePressEvent  # クリックイベントを転送
        
        # ページ番号
        self.page_label = QLabel(f"{page_num + 1}")
        self.page_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.page_label.setStyleSheet("font-size: 14pt; font-weight: bold;")
        self.page_label.mousePressEvent = self.mousePressEvent  # クリックイベントを転送
        
        layout.addWidget(self.image_label)
        layout.addWidget(self.page_label)
        self.setLayout(layout)
        
        self.update_style()
        
    def mousePressEvent(self, event):
        """クリックで選択状態を切り替え"""
        self.selected = not self.selected
        self.update_style()
        self.main_window.update_status()
        
    def update_style(self):
        """選択状態に応じてスタイルを更新"""
        from PyQt6.QtGui import QPalette
        
        if self.selected:
            # 選択時：青い太枠と水色背景
            self.setLineWidth(5)
            palette = self.palette()
            palette.setColor(QPalette.ColorRole.Window, QColor("#E3F2FD"))
            self.setAutoFillBackground(True)
            self.setPalette(palette)
            self.setStyleSheet("QFrame { border: 5px solid #2196F3; }")
            self.page_label.setStyleSheet("font-size: 14pt; font-weight: bold; color: #2196F3;")
        else:
            # 非選択時：細いグレー枠と白背景
            self.setLineWidth(2)
            palette = self.palette()
            palette.setColor(QPalette.ColorRole.Window, QColor("white"))
            self.setAutoFillBackground(True)
            self.setPalette(palette)
            self.setStyleSheet("QFrame { border: 2px solid #CCCCCC; }")
            self.page_label.setStyleSheet("font-size: 14pt; font-weight: bold; color: black;")

class PDFSplitterWindow(QMainWindow):
    """PDF分割ツールのメインウィンドウ"""
    def __init__(self):
        super().__init__()
        self.pdf_path = None
        self.pdf_document = None
        self.thumbnails = []
        self._busy = False

        # スライダー操作が止まってから再描画するためのタイマー
        self.reload_timer = QTimer(self)
        self.reload_timer.setSingleShot(True)
        self.reload_timer.setInterval(300)
        self.reload_timer.timeout.connect(self.reload_pdf)

        self.init_ui()
        
    def init_ui(self):
        """UIの初期化"""
        self.setWindowTitle("PDF分割ツール")
        self.setGeometry(100, 100, 1000, 800)
        
        # メインウィジェット
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        
        # メインレイアウト
        main_layout = QVBoxLayout()
        main_widget.setLayout(main_layout)
        
        # ツールバー
        toolbar = QHBoxLayout()
        
        self.open_button = QPushButton("PDFを開く")
        self.open_button.clicked.connect(self.open_pdf)
        
        self.split_button = QPushButton("分割実行")
        self.split_button.clicked.connect(self.split_pdf)
        self.split_button.setEnabled(False)
        
        self.clear_button = QPushButton("クリア")
        self.clear_button.clicked.connect(self.clear_selection)
        self.clear_button.setEnabled(False)
        
        toolbar.addWidget(self.open_button)
        toolbar.addWidget(self.split_button)
        toolbar.addWidget(self.clear_button)
        toolbar.addStretch()
        
        # Aboutリンク
        about_label = QLabel('<a href="#" style="color: #888;">About</a>')
        about_label.setOpenExternalLinks(False)
        about_label.linkActivated.connect(lambda: show_about_dialog())
        toolbar.addWidget(about_label)
        
        main_layout.addLayout(toolbar)
        
        # 使い方説明とサムネイル調整
        help_and_control_layout = QHBoxLayout()
        
        help_label = QLabel(
            "使い方：\n"
            "分割したい先頭ページをクリック（複数選択可）→「分割実行」で分割されます\n"
            "「クリア」で全選択解除\n"
            "※枝番を付与する証拠は、枝番ごとに分割してください"
        )
        help_label.setStyleSheet("""
            QLabel {
                background-color: #FFF9C4;
                padding: 10px;
                border: 1px solid #FBC02D;
                font-size: 11pt;
            }
        """)
        help_and_control_layout.addWidget(help_label, stretch=3)
        
        # サムネイル調整コントロール
        control_widget = QWidget()
        control_widget.setStyleSheet("""
            QWidget {
                background-color: #E8F5E9;
                padding: 10px;
                border: 1px solid #4CAF50;
            }
        """)
        control_layout = QVBoxLayout()
        control_layout.setContentsMargins(5, 5, 5, 5)
        
        # サイズ調整
        size_layout = QHBoxLayout()
        size_label = QLabel("サイズ:")
        self.size_slider = QSlider(Qt.Orientation.Horizontal)
        self.size_slider.setMinimum(100)
        self.size_slider.setMaximum(500)
        self.size_slider.setValue(250)
        self.size_slider.setTickPosition(QSlider.TickPosition.TicksBelow)
        self.size_slider.setTickInterval(100)
        self.size_value_label = QLabel("250px")
        self.size_value_label.setMinimumWidth(50)
        
        size_layout.addWidget(size_label)
        size_layout.addWidget(self.size_slider)
        size_layout.addWidget(self.size_value_label)
        
        # 列数調整
        column_layout = QHBoxLayout()
        column_label = QLabel("列数:")
        self.column_slider = QSlider(Qt.Orientation.Horizontal)
        self.column_slider.setMinimum(2)
        self.column_slider.setMaximum(6)
        self.column_slider.setValue(3)
        self.column_slider.setTickPosition(QSlider.TickPosition.TicksBelow)
        self.column_slider.setTickInterval(1)
        self.column_value_label = QLabel("3列")
        self.column_value_label.setMinimumWidth(50)
        
        column_layout.addWidget(column_label)
        column_layout.addWidget(self.column_slider)
        column_layout.addWidget(self.column_value_label)
        
        control_layout.addLayout(size_layout)
        control_layout.addLayout(column_layout)
        control_widget.setLayout(control_layout)
        
        help_and_control_layout.addWidget(control_widget, stretch=2)
        
        main_layout.addLayout(help_and_control_layout)
        
        # スライダーの変更イベントを接続
        self.size_slider.valueChanged.connect(self.on_slider_changed)
        self.column_slider.valueChanged.connect(self.on_slider_changed)
        
        # スクロールエリア
        scroll_area = QScrollArea()
        scroll_area.setWidgetResizable(True)
        scroll_area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        
        # サムネイルコンテナ
        self.thumbnail_container = QWidget()
        self.thumbnail_layout = QGridLayout()
        self.thumbnail_layout.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self.thumbnail_layout.setSpacing(10)
        self.thumbnail_container.setLayout(self.thumbnail_layout)
        
        scroll_area.setWidget(self.thumbnail_container)
        main_layout.addWidget(scroll_area)
        
        # ステータスバー
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.status_bar.showMessage("PDFファイルを開いてください")
        
        # ドラッグ&ドロップを有効化
        self.setAcceptDrops(True)
        
        # 最大化
        self.showMaximized()
        
    def on_slider_changed(self):
        """スライダーが変更された時にラベルを更新し、少し待ってから再描画"""
        size = self.size_slider.value()
        columns = self.column_slider.value()
        self.size_value_label.setText(f"{size}px")
        self.column_value_label.setText(f"{columns}列")

        # ドラッグ中に何度も全ページを描画しないよう、操作が止まってから再描画する
        if self.pdf_document is not None:
            self.reload_timer.start()

    def reload_pdf(self):
        """現在のPDFを新しい設定で再描画"""
        if self.pdf_document is None or self._busy:
            return
        selected_pages = {t.page_num for t in self.thumbnails if t.selected}
        if not self._build_thumbnails(selected_pages):
            # 中止された場合は閉じる（中途半端な一覧を残さない）
            self.reset_document()
            self.status_bar.showMessage("表示を中止しました。PDFファイルを開いてください")
            return
        self.update_status()

    def _set_busy(self, busy):
        """読み込み中は他の操作（別PDFのドロップ等）を受け付けない"""
        self._busy = busy
        self.setAcceptDrops(not busy)
        self.open_button.setEnabled(not busy)
        self.size_slider.setEnabled(not busy)
        self.column_slider.setEnabled(not busy)
        has_doc = self.pdf_document is not None and not busy
        self.split_button.setEnabled(has_doc)
        self.clear_button.setEnabled(has_doc)

    def _placeholder_pixmap(self, size):
        pixmap = QPixmap(size, int(size * 1.4))
        pixmap.fill(QColor("#EEEEEE"))
        return pixmap

    def _render_thumbnail(self, page, size):
        zoom = thumbnail_zoom(page.rect, size)
        if zoom is None:
            logger.warning("page %d: abnormal size %s", page.number, page.rect)
            return self._placeholder_pixmap(size)
        try:
            pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        except Exception:
            logger.exception("page %d: render failed", page.number)
            return self._placeholder_pixmap(size)
        img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888)
        return QPixmap.fromImage(img.copy())

    def _remove_thumbnails(self):
        for thumbnail in self.thumbnails:
            self.thumbnail_layout.removeWidget(thumbnail)
            thumbnail.deleteLater()
        self.thumbnails.clear()

    def _build_thumbnails(self, selected_pages=()):
        """サムネイルを作り直す。中止されたら False"""
        self._remove_thumbnails()
        doc = self.pdf_document
        size = self.size_slider.value()
        columns = self.column_slider.value()
        total = doc.page_count

        progress = QProgressDialog("サムネイルを作成しています...", "中止", 0, total, self)
        progress.setWindowTitle("読み込み中")
        progress.setWindowModality(Qt.WindowModality.WindowModal)
        progress.setMinimumDuration(500)
        self._set_busy(True)
        try:
            for page_num in range(total):
                if progress.wasCanceled():
                    return False
                pixmap = self._render_thumbnail(doc[page_num], size)
                thumbnail = ThumbnailWidget(page_num, pixmap, self)
                if page_num in selected_pages:
                    thumbnail.selected = True
                    thumbnail.update_style()
                self.thumbnails.append(thumbnail)
                self.thumbnail_layout.addWidget(thumbnail, page_num // columns, page_num % columns)

                if (page_num + 1) % 10 == 0:
                    progress.setValue(page_num + 1)
                    self.status_bar.showMessage(f"読み込み中... {page_num + 1}/{total}ページ")
                    QApplication.processEvents()
            progress.setValue(total)
            return True
        finally:
            progress.close()
            self._set_busy(False)

    def dragEnterEvent(self, event: QDragEnterEvent):
        """ドラッグされたファイルを受け入れる"""
        if not self._busy and event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent):
        """ドロップされたファイルを処理"""
        if self._busy:
            return
        urls = event.mimeData().urls()
        if urls:
            file_path = urls[0].toLocalFile()
            if file_path.lower().endswith('.pdf'):
                self.load_pdf(file_path)
            else:
                QMessageBox.warning(self, "エラー", "PDFファイルをドロップしてください")

    def open_pdf(self):
        """PDFファイルを開く"""
        if self._busy:
            return
        file_path, _ = QFileDialog.getOpenFileName(
            self, "PDFファイルを選択", "", "PDF Files (*.pdf)"
        )
        if file_path:
            self.load_pdf(file_path)

    def load_pdf(self, file_path):
        """PDFを検証して読み込み、サムネイルを表示"""
        if self._busy:
            return
        self.reset_document()

        try:
            doc = open_pdf_document(file_path)
        except PDFLoadError as e:
            QMessageBox.critical(self, "エラー", f"PDFを開けませんでした。\n\n{e}")
            return
        except Exception:
            logger.exception("load failed")
            QMessageBox.critical(
                self, "エラー",
                "PDFの読み込みに失敗しました。\nファイルが壊れていないか確認してください。"
            )
            return

        if doc.page_count > PAGE_WARN_THRESHOLD:
            reply = QMessageBox.question(
                self, "確認",
                f"{doc.page_count}ページあります。表示に時間がかかり、"
                "メモリを多く使います。続けますか？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            )
            if reply != QMessageBox.StandardButton.Yes:
                doc.close()
                return

        self.pdf_document = doc
        self.pdf_path = file_path
        try:
            completed = self._build_thumbnails()
        except Exception:
            logger.exception("thumbnail build failed")
            self.reset_document()
            QMessageBox.critical(
                self, "エラー",
                "PDFの読み込みに失敗しました。\nファイルが壊れていないか確認してください。"
            )
            return
        if not completed:
            self.reset_document()
            self.status_bar.showMessage("読み込みを中止しました")
            return

        self.status_bar.showMessage(
            f"{Path(file_path).name} を読み込みました ({doc.page_count}ページ)"
        )

    def reset_document(self):
        """サムネイルと開いているPDFをすべて片付ける"""
        self.reload_timer.stop()
        self._remove_thumbnails()
        if self.pdf_document is not None:
            self.pdf_document.close()
        self.pdf_document = None
        self.pdf_path = None
        self.split_button.setEnabled(False)
        self.clear_button.setEnabled(False)

    def clear_selection(self):
        """選択をすべてクリア"""
        for thumbnail in self.thumbnails:
            if thumbnail.selected:
                thumbnail.selected = False
                thumbnail.update_style()
        self.update_status()

    def update_status(self):
        """ステータスバーを更新"""
        if self.pdf_document is None:
            return
        selected_pages = sorted(t.page_num + 1 for t in self.thumbnails if t.selected)
        if selected_pages:
            self.status_bar.showMessage(f"選択中: {', '.join(map(str, selected_pages))}ページ目")
        else:
            self.status_bar.showMessage(
                f"{Path(self.pdf_path).name} を読み込みました ({self.pdf_document.page_count}ページ)"
            )

    def split_pdf(self):
        """PDFを分割"""
        if self.pdf_document is None or self._busy:
            return
        selected_pages = sorted(t.page_num for t in self.thumbnails if t.selected)

        if not selected_pages:
            QMessageBox.warning(self, "警告", "分割ポイントを選択してください")
            return

        ranges = compute_ranges(selected_pages, self.pdf_document.page_count)

        # 確認ダイアログ
        message = f"{len(ranges)}つのファイルに分割します。よろしいですか?\n\n"
        for i, (start, end) in enumerate(ranges, 1):
            message += f"ファイル{i}: {start + 1}〜{end + 1}ページ\n"
        if has_restrictions(self.pdf_document):
            message += (
                "\n【注意】このPDFには印刷・編集などの制限（セキュリティ設定）が"
                "付いています。\n分割後のファイルには制限が付きません。\n"
            )

        reply = QMessageBox.question(
            self, "確認", message,
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply != QMessageBox.StandardButton.Yes:
            return

        try:
            output_dir = make_output_dir(self.pdf_path)
            split_document(self.pdf_document, ranges, output_dir, Path(self.pdf_path).stem)
        except PermissionError:
            logger.exception("split failed (permission)")
            QMessageBox.critical(
                self, "エラー",
                "分割に失敗しました。\n出力先フォルダに書き込めるか確認してください。"
            )
            return
        except Exception:
            logger.exception("split failed")
            QMessageBox.critical(self, "エラー", "分割に失敗しました。")
            return

        QMessageBox.information(self, "完了", f"{len(ranges)}個のファイルに分割しました")

        # 出力フォルダを開く（シェルを経由しない）
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(output_dir)))


def main():
    setup_logging()
    app = QApplication(sys.argv)
    window = PDFSplitterWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == '__main__':
    main()
