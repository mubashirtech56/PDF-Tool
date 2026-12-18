"""PDF Studio — Modern iLovePDF-inspired Desktop PDF & Office Toolkit."""

from __future__ import annotations

import os
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

from PySide6.QtCore import QObject, QSize, Qt, QThread, Signal
from PySide6.QtGui import QColor, QDragEnterEvent, QDropEvent, QIcon, QImage, QPixmap
from PySide6.QtPdf import QPdfDocument
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QCheckBox,
    QColorDialog,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QSlider,
    QSpinBox,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

import pdf_ops


@dataclass(frozen=True)
class ToolSpec:
    tool_id: str
    title: str
    category: str
    description: str
    accent: str
    badge: str


TOOLS: list[ToolSpec] = [
    ToolSpec("merge", "Merge PDF", "Organize", "Combine multiple PDFs in any order with bookmarks.", "#e5322d", "MERGE"),
    ToolSpec("split", "Split PDF", "Organize", "Separate pages by ranges, fixed intervals, or extract.", "#f97316", "SPLIT"),
    ToolSpec("organize", "Organize Pages", "Organize", "Visually reorder, rotate, duplicate, or delete pages.", "#0ea5e9", "PAGES"),
    ToolSpec("rotate", "Rotate PDF", "Organize", "Batch-rotate all or specific pages by 90°, 180°, 270°.", "#06b6d4", "ROTATE"),
    ToolSpec("compress", "Compress PDF", "Optimize", "Reduce PDF file size with Ghostscript quality presets.", "#10b981", "SHRINK"),
    ToolSpec("watermark", "Watermark PDF", "Edit", "Stamp custom diagonal, centered, or tiled text watermarks.", "#8b5cf6", "STAMP"),
    ToolSpec("page_numbers", "Page Numbers", "Edit", "Add customizable page numbering and header/footer tags.", "#6366f1", "1 2 3"),
    ToolSpec("metadata", "Edit Metadata", "Edit", "Inspect and edit PDF Title, Author, Subject, and Keywords.", "#64748b", "INFO"),
    ToolSpec("img_to_pdf", "Images to PDF", "Convert", "Turn JPG, PNG, WebP, and TIFF images into a single PDF.", "#eab308", "IMG→PDF"),
    ToolSpec("pdf_to_img", "PDF to Images", "Convert", "Export PDF pages as crisp PNG or JPEG images at custom DPI.", "#f59e0b", "PDF→IMG"),
    ToolSpec("office_to_pdf", "Office / PPT to PDF", "Convert", "Convert PPTX, PPT, DOCX, XLSX via LibreOffice & auto-merge.", "#2563eb", "PPT→PDF"),
    ToolSpec("extract", "Extract Text / Images", "Convert", "Pull plain text (.txt) or embedded images out of PDFs.", "#14b8a6", "EXTRACT"),
    ToolSpec("protect", "Protect PDF", "Security", "Encrypt PDFs with AES-256 passwords and permissions.", "#dc2626", "LOCK"),
    ToolSpec("unlock", "Unlock PDF", "Security", "Remove password protection from encrypted PDF files.", "#16a34a", "UNLOCK"),
]

TOOL_MAP: dict[str, ToolSpec] = {t.tool_id: t for t in TOOLS}

PDF_FILTER = "PDF files (*.pdf)"
IMAGE_FILTER = "Images (*.png *.jpg *.jpeg *.webp *.bmp *.tif *.tiff)"
OFFICE_FILTER = (
    "Office & PowerPoint files (*.pptx *.ppt *.odp *.docx *.doc *.odt *.xlsx *.xls *.ods *.rtf *.txt)"
)


def open_path_in_os(path_str: str) -> None:
    """Open a folder or file in the system file manager."""
    target = Path(path_str)
    if target.is_file():
        target = target.parent
    if not target.exists():
        return
    if sys.platform.startswith("linux"):
        subprocess.Popen(["xdg-open", str(target)])
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(target)])
    elif os.name == "nt":
        os.startfile(str(target))  # type: ignore[attr-defined]


class TaskWorker(QObject):
    """Runs any blocking PDF/Office operation off the Qt UI thread."""

    finished = Signal(bool, str, str)
    progress = Signal(str)

    def __init__(self, fn: Callable[[Callable[[str], None]], str], open_target: str):
        super().__init__()
        self.fn = fn
        self.open_target = open_target

    def run(self) -> None:
        try:
            message = self.fn(self.progress.emit)
            self.finished.emit(True, message, self.open_target)
        except Exception as exc:
            self.finished.emit(False, str(exc), "")


class DropFileListWidget(QListWidget):
    """File list supporting OS drag-and-drop and internal drag reordering."""

    files_dropped = Signal(list)
    order_changed = Signal()

    def __init__(self, allowed_exts: set[str], single_file: bool = False):
        super().__init__()
        self.allowed_exts = allowed_exts
        self.single_file = single_file
        self.setAcceptDrops(True)
        self.setSelectionMode(
            QListWidget.SelectionMode.SingleSelection
            if single_file
            else QListWidget.SelectionMode.ExtendedSelection
        )
        if not single_file:
            self.setDragDropMode(QListWidget.DragDropMode.InternalMove)
            self.setDefaultDropAction(Qt.DropAction.MoveAction)
        self.setAlternatingRowColors(True)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        if event.mimeData().hasUrls():
            paths: list[str] = []
            for url in event.mimeData().urls():
                if url.isLocalFile():
                    p = Path(url.toLocalFile())
                    if p.is_file() and (not self.allowed_exts or p.suffix.lower() in self.allowed_exts):
                        paths.append(str(p))
            if paths:
                self.files_dropped.emit(paths)
            event.acceptProposedAction()
        else:
            super().dropEvent(event)
            self.order_changed.emit()


class FileQueueWidget(QWidget):
    """Reusable file picker + queue manager with drag-drop, sort, reorder, and info display."""

    files_changed = Signal()

    def __init__(
        self,
        title: str,
        file_filter: str,
        allowed_exts: set[str],
        single_file: bool = False,
        allow_reorder: bool = True,
        default_dir: str | None = None,
    ):
        super().__init__()
        self.file_filter = file_filter
        self.allowed_exts = allowed_exts
        self.single_file = single_file
        self.default_dir = default_dir or str(Path.cwd())

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(8)

        header = QHBoxLayout()
        self.title_label = QLabel(title)
        self.title_label.setObjectName("sectionLabel")
        self.summary_label = QLabel("Drag & drop files here or click Add Files")
        self.summary_label.setObjectName("mutedLabel")
        header.addWidget(self.title_label)
        header.addStretch(1)
        header.addWidget(self.summary_label)
        root.addLayout(header)

        self.list_widget = DropFileListWidget(allowed_exts, single_file=single_file)
        self.list_widget.setMinimumHeight(175 if not single_file else 74)
        self.list_widget.files_dropped.connect(self.add_paths)
        self.list_widget.order_changed.connect(self._update_summary)
        self.list_widget.order_changed.connect(self.files_changed.emit)
        root.addWidget(self.list_widget, 1)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(6)

        add_btn = QPushButton("Select File..." if single_file else "+ Add Files")
        add_btn.setObjectName("secondaryAccentBtn")
        add_btn.clicked.connect(self.browse_files)
        btn_row.addWidget(add_btn)

        if not single_file and allow_reorder:
            up_btn = QPushButton("↑ Up")
            up_btn.clicked.connect(lambda: self.move_selected(-1))
            down_btn = QPushButton("↓ Down")
            down_btn.clicked.connect(lambda: self.move_selected(1))
            sort_btn = QPushButton("Sort A→Z (1-10)")
            sort_btn.clicked.connect(self.sort_natural)
            rev_btn = QPushButton("Reverse")
            rev_btn.clicked.connect(self.reverse_order)
            btn_row.addWidget(up_btn)
            btn_row.addWidget(down_btn)
            btn_row.addWidget(sort_btn)
            btn_row.addWidget(rev_btn)

        btn_row.addStretch(1)

        if not single_file:
            rem_btn = QPushButton("Remove")
            rem_btn.clicked.connect(self.remove_selected)
            btn_row.addWidget(rem_btn)

        clear_btn = QPushButton("Clear")
        clear_btn.clicked.connect(self.clear)
        btn_row.addWidget(clear_btn)

        root.addLayout(btn_row)

    def browse_files(self) -> None:
        if self.single_file:
            path, _ = QFileDialog.getOpenFileName(
                self, "Select File", self.default_dir, self.file_filter
            )
            if path:
                self.default_dir = str(Path(path).parent)
                self.add_paths([path])
        else:
            paths, _ = QFileDialog.getOpenFileNames(
                self, "Select Files", self.default_dir, self.file_filter
            )
            if paths:
                self.default_dir = str(Path(paths[0]).parent)
                self.add_paths(paths)

    def add_paths(self, paths: list[str]) -> None:
        existing = set(self.files())
        if self.single_file:
            self.list_widget.clear()
            paths = paths[:1]
            existing.clear()

        for raw in paths:
            p = Path(raw)
            if not p.is_file():
                continue
            resolved = str(p)
            if resolved in existing:
                continue
            existing.add(resolved)
            item = QListWidgetItem(self._format_item_text(p))
            item.setData(Qt.ItemDataRole.UserRole, resolved)
            item.setToolTip(resolved)
            self.list_widget.addItem(item)

        self._update_summary()
        self.files_changed.emit()

    def _format_item_text(self, path: Path) -> str:
        size_str = pdf_ops.format_size(path.stat().st_size)
        if path.suffix.lower() == ".pdf":
            info = pdf_ops.get_pdf_info(str(path))
            if info["encrypted"]:
                extra = f"Locked • {size_str}"
            elif info["pages"]:
                extra = f"{info['pages']} pg • {size_str}"
            else:
                extra = size_str
        else:
            extra = size_str
        return f"{path.name}   [{extra}]   —   {path.parent}"

    def files(self) -> list[str]:
        return [
            self.list_widget.item(i).data(Qt.ItemDataRole.UserRole)
            for i in range(self.list_widget.count())
        ]

    def move_selected(self, delta: int) -> None:
        rows = sorted(
            {self.list_widget.row(item) for item in self.list_widget.selectedItems()},
            reverse=(delta > 0),
        )
        if not rows:
            return
        for row in rows:
            target = row + delta
            if 0 <= target < self.list_widget.count():
                item = self.list_widget.takeItem(row)
                self.list_widget.insertItem(target, item)
                item.setSelected(True)
        self._update_summary()
        self.files_changed.emit()

    def sort_natural(self) -> None:
        current = sorted(self.files(), key=pdf_ops.natural_sort_key)
        self._rebuild(current)

    def reverse_order(self) -> None:
        current = list(reversed(self.files()))
        self._rebuild(current)

    def _rebuild(self, ordered_paths: list[str]) -> None:
        self.list_widget.clear()
        for raw in ordered_paths:
            p = Path(raw)
            item = QListWidgetItem(self._format_item_text(p))
            item.setData(Qt.ItemDataRole.UserRole, raw)
            item.setToolTip(raw)
            self.list_widget.addItem(item)
        self._update_summary()
        self.files_changed.emit()

    def remove_selected(self) -> None:
        for item in list(self.list_widget.selectedItems()):
            self.list_widget.takeItem(self.list_widget.row(item))
        self._update_summary()
        self.files_changed.emit()

    def clear(self) -> None:
        self.list_widget.clear()
        self._update_summary()
        self.files_changed.emit()

    def _update_summary(self) -> None:
        paths = self.files()
        if not paths:
            self.summary_label.setText("Drag & drop files here or click Add Files")
            return
        total_bytes = sum(Path(p).stat().st_size for p in paths if Path(p).exists())
        self.summary_label.setText(f"{len(paths)} file(s) • {pdf_ops.format_size(total_bytes)}")


class OutputPicker(QWidget):
    """Output file or folder selector with quick Open button."""

    def __init__(self, mode: str = "dir", default_value: str = "", save_filter: str = PDF_FILTER):
        super().__init__()
        self.mode = mode
        self.save_filter = save_filter

        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(8)

        label_text = "Output file:" if mode == "file" else "Output folder:"
        lbl = QLabel(label_text)
        lbl.setObjectName("sectionLabel")
        self.edit = QLineEdit(default_value)
        browse_btn = QPushButton("Browse...")
        browse_btn.clicked.connect(self.browse)
        open_btn = QPushButton("Open Folder")
        open_btn.clicked.connect(lambda: open_path_in_os(self.edit.text().strip()))

        layout.addWidget(lbl)
        layout.addWidget(self.edit, 1)
        layout.addWidget(browse_btn)
        layout.addWidget(open_btn)

    def path(self) -> str:
        return self.edit.text().strip()

    def set_path(self, val: str) -> None:
        self.edit.setText(val)

    def browse(self) -> None:
        current = self.edit.text().strip() or str(Path.cwd())
        if self.mode == "file":
            chosen, _ = QFileDialog.getSaveFileName(self, "Save Output As", current, self.save_filter)
        else:
            chosen = QFileDialog.getExistingDirectory(self, "Choose Output Folder", current)
        if chosen:
            if self.mode == "file" and self.save_filter == PDF_FILTER and not chosen.lower().endswith(".pdf"):
                chosen += ".pdf"
            self.edit.setText(chosen)


class BaseToolPage(QWidget):
    """Base class for tool pages providing consistent header, action button, and run hook."""

    run_requested = Signal(object, str)

    def __init__(self, spec: ToolSpec):
        super().__init__()
        self.spec = spec
        self._outer = QVBoxLayout(self)
        self._outer.setContentsMargins(24, 20, 24, 20)
        self._outer.setSpacing(14)

        header_card = QFrame()
        header_card.setObjectName("toolHeaderCard")
        hbox = QHBoxLayout(header_card)
        hbox.setContentsMargins(16, 14, 16, 14)
        hbox.setSpacing(14)

        badge = QLabel(spec.badge)
        badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        badge.setFixedSize(64, 42)
        badge.setStyleSheet(
            f"background: {spec.accent}; color: white; font-weight: 700; "
            f"font-size: 11px; border-radius: 8px;"
        )

        text_col = QVBoxLayout()
        text_col.setSpacing(2)
        title_lbl = QLabel(spec.title)
        title_lbl.setObjectName("pageTitle")
        desc_lbl = QLabel(spec.description)
        desc_lbl.setObjectName("mutedLabel")
        text_col.addWidget(title_lbl)
        text_col.addWidget(desc_lbl)

        hbox.addWidget(badge)
        hbox.addLayout(text_col, 1)
        self._outer.addWidget(header_card)

        self.body_layout = QVBoxLayout()
        self.body_layout.setSpacing(12)
        self._outer.addLayout(self.body_layout, 1)

        self.action_btn = QPushButton(spec.title)
        self.action_btn.setObjectName("primaryActionBtn")
        self.action_btn.setStyleSheet(
            f"QPushButton#primaryActionBtn {{ background: {spec.accent}; color: white; "
            f"border: none; border-radius: 9px; padding: 13px 20px; font-weight: 700; font-size: 15px; }}"
            f"QPushButton#primaryActionBtn:hover {{ background: #1e293b; }}"
            f"QPushButton#primaryActionBtn:disabled {{ background: #cbd5e1; color: #64748b; }}"
        )
        self.action_btn.clicked.connect(self.on_execute)
        self._outer.addWidget(self.action_btn)

    def on_execute(self) -> None:
        raise NotImplementedError

    def set_busy(self, busy: bool) -> None:
        self.action_btn.setEnabled(not busy)


class MergeToolPage(BaseToolPage):
    def __init__(self):
        super().__init__(TOOL_MAP["merge"])
        self.queue = FileQueueWidget("PDF Files to Combine (drag to reorder)", PDF_FILTER, {".pdf"})
        self.body_layout.addWidget(self.queue, 1)

        opts = QGroupBox("Merge Options")
        form = QFormLayout(opts)
        self.bookmarks_cb = QCheckBox("Add bookmark (outline entry) for each input PDF")
        self.bookmarks_cb.setChecked(True)
        form.addRow(self.bookmarks_cb)
        self.body_layout.addWidget(opts)

        default_out = str(Path.cwd() / "Merged.pdf")
        self.output = OutputPicker("file", default_out, PDF_FILTER)
        self.body_layout.addWidget(self.output)
        self.action_btn.setText("Merge PDF Files")

    def on_execute(self) -> None:
        files = self.queue.files()
        out_path = self.output.path()
        if len(files) < 2:
            QMessageBox.warning(self, "Need more files", "Add at least 2 PDF files to merge.")
            return
        if not out_path:
            QMessageBox.warning(self, "Output missing", "Choose an output PDF file path.")
            return
        add_bm = self.bookmarks_cb.isChecked()
        self.run_requested.emit(
            lambda cb: pdf_ops.merge_pdfs(files, out_path, add_bookmarks=add_bm, progress_cb=cb),
            out_path,
        )


class SplitToolPage(BaseToolPage):
    def __init__(self):
        super().__init__(TOOL_MAP["split"])
        self.queue = FileQueueWidget("Source PDF", PDF_FILTER, {".pdf"}, single_file=True)
        self.queue.files_changed.connect(self._update_page_hint)
        self.body_layout.addWidget(self.queue)

        self.page_hint = QLabel("Select a PDF to inspect its page count.")
        self.page_hint.setObjectName("infoBanner")
        self.body_layout.addWidget(self.page_hint)

        opts = QGroupBox("Split Method")
        vbox = QVBoxLayout(opts)

        self.mode_group = QButtonGroup(self)
        self.rb_every = QRadioButton("Split every N pages (e.g. 1 = one PDF per page)")
        self.rb_ranges = QRadioButton("Split by custom page ranges (creates one PDF per range)")
        self.rb_extract = QRadioButton("Extract selected pages into a single new PDF")
        self.rb_every.setChecked(True)
        for rb in (self.rb_every, self.rb_ranges, self.rb_extract):
            self.mode_group.addButton(rb)
            vbox.addWidget(rb)

        form = QFormLayout()
        self.every_spin = QSpinBox()
        self.every_spin.setRange(1, 9999)
        self.every_spin.setValue(1)
        self.ranges_edit = QLineEdit()
        self.ranges_edit.setPlaceholderText("e.g. 1-3, 4-6, 7-end  (or odd / even)")
        form.addRow("Pages per file (N):", self.every_spin)
        form.addRow("Page range(s):", self.ranges_edit)
        vbox.addLayout(form)
        self.body_layout.addWidget(opts)

        self.output = OutputPicker("dir", str(Path.cwd() / "split_output"))
        self.body_layout.addWidget(self.output)
        self.body_layout.addStretch(1)
        self.action_btn.setText("Split PDF")

    def _update_page_hint(self) -> None:
        files = self.queue.files()
        if not files:
            self.page_hint.setText("Select a PDF to inspect its page count.")
            return
        info = pdf_ops.get_pdf_info(files[0])
        if info["encrypted"]:
            self.page_hint.setText("This PDF is password-protected. Unlock it first.")
        elif info["pages"]:
            self.page_hint.setText(f"Total pages: {info['pages']}  •  Size: {pdf_ops.format_size(int(info['size']))}")
        else:
            self.page_hint.setText("Could not read PDF page count.")

    def on_execute(self) -> None:
        files = self.queue.files()
        out_dir = self.output.path()
        if not files:
            QMessageBox.warning(self, "No file", "Select a PDF file to split.")
            return
        if not out_dir:
            QMessageBox.warning(self, "No output folder", "Choose an output folder.")
            return
        if self.rb_every.isChecked():
            mode = "every_n"
        elif self.rb_ranges.isChecked():
            mode = "ranges"
        else:
            mode = "extract_one"
        every_n = self.every_spin.value()
        ranges_spec = self.ranges_edit.text().strip()
        self.run_requested.emit(
            lambda cb: pdf_ops.split_pdf(
                files[0], out_dir, mode=mode, every_n=every_n, ranges_spec=ranges_spec, progress_cb=cb
            ),
            out_dir,
        )


class OrganizeToolPage(BaseToolPage):
    """Visual page thumbnail grid to reorder, rotate, duplicate, or delete pages."""

    def __init__(self):
        super().__init__(TOOL_MAP["organize"])
        self.current_pdf: str = ""
        self.pdf_doc = QPdfDocument(self)
        self.base_thumbs: dict[int, QImage] = {}
        # Each entry: [0-based page_idx, rotation_deg]
        self.page_entries: list[list[int]] = []

        top_row = QHBoxLayout()
        self.file_label = QLineEdit()
        self.file_label.setReadOnly(True)
        self.file_label.setPlaceholderText("Load a PDF to preview and organize all pages...")
        load_btn = QPushButton("Open PDF...")
        load_btn.setObjectName("secondaryAccentBtn")
        load_btn.clicked.connect(self.choose_pdf)
        top_row.addWidget(self.file_label, 1)
        top_row.addWidget(load_btn)
        self.body_layout.addLayout(top_row)

        toolbar = QHBoxLayout()
        toolbar.setSpacing(6)
        for text, slot in (
            ("← Move Left", lambda: self._move_selected(-1)),
            ("Move Right →", lambda: self._move_selected(1)),
            ("↺ Rotate -90°", lambda: self._rotate_selected(-90)),
            ("↻ Rotate +90°", lambda: self._rotate_selected(90)),
            ("Duplicate", self._duplicate_selected),
            ("Delete", self._delete_selected),
            ("Reverse All", self._reverse_all),
            ("Reset", self._reset_pages),
        ):
            btn = QPushButton(text)
            btn.clicked.connect(slot)
            toolbar.addWidget(btn)
        toolbar.addStretch(1)
        self.body_layout.addLayout(toolbar)

        self.page_grid = QListWidget()
        self.page_grid.setViewMode(QListWidget.ViewMode.IconMode)
        self.page_grid.setResizeMode(QListWidget.ResizeMode.Adjust)
        self.page_grid.setMovement(QListWidget.Movement.Static)
        self.page_grid.setIconSize(QSize(132, 176))
        self.page_grid.setGridSize(QSize(160, 215))
        self.page_grid.setSpacing(8)
        self.page_grid.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        self.page_grid.setMinimumHeight(270)
        self.body_layout.addWidget(self.page_grid, 1)

        self.output = OutputPicker("file", str(Path.cwd() / "Organized.pdf"), PDF_FILTER)
        self.body_layout.addWidget(self.output)
        self.action_btn.setText("Save Organized PDF")

    def choose_pdf(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Select PDF", str(Path.cwd()), PDF_FILTER)
        if path:
            self.load_pdf(path)

    def load_pdf(self, path: str) -> None:
        info = pdf_ops.get_pdf_info(path)
        if info["encrypted"]:
            QMessageBox.warning(self, "Encrypted PDF", "Unlock this PDF first before organizing pages.")
            return
        status = self.pdf_doc.load(path)
        if status != QPdfDocument.Status.Ready and self.pdf_doc.pageCount() <= 0:
            QMessageBox.critical(self, "Load Error", f"Could not render PDF pages for '{Path(path).name}'.")
            return

        self.current_pdf = path
        self.file_label.setText(f"{path}  ({self.pdf_doc.pageCount()} pages)")
        p = Path(path)
        self.output.set_path(str(p.parent / f"{p.stem}_organized.pdf"))
        self.base_thumbs.clear()
        self._reset_pages()

    def _reset_pages(self) -> None:
        count = self.pdf_doc.pageCount()
        self.page_entries = [[i, 0] for i in range(count)]
        self._refresh_grid()

    def _render_thumb(self, page_idx: int, rotation: int) -> QIcon:
        if page_idx not in self.base_thumbs:
            pt_size = self.pdf_doc.pagePointSize(page_idx)
            w = max(1.0, pt_size.width())
            h = max(1.0, pt_size.height())
            scale = min(132.0 / w, 176.0 / h)
            target = QSize(max(24, int(w * scale)), max(24, int(h * scale)))
            img = self.pdf_doc.render(page_idx, target)
            self.base_thumbs[page_idx] = img

        img = self.base_thumbs[page_idx]
        if rotation % 360 != 0:
            from PySide6.QtGui import QTransform

            img = img.transformed(QTransform().rotate(rotation % 360))
        return QIcon(QPixmap.fromImage(img))

    def _refresh_grid(self, keep_selection: list[int] | None = None) -> None:
        self.page_grid.clear()
        for pos, (page_idx, rot) in enumerate(self.page_entries):
            rot_note = f" ({rot % 360}°)" if rot % 360 != 0 else ""
            item = QListWidgetItem(
                self._render_thumb(page_idx, rot),
                f"#{pos + 1} (Orig p.{page_idx + 1}){rot_note}",
            )
            self.page_grid.addItem(item)
        if keep_selection:
            for row in keep_selection:
                if 0 <= row < self.page_grid.count():
                    self.page_grid.item(row).setSelected(True)

    def _selected_rows(self) -> list[int]:
        return sorted(self.page_grid.row(it) for it in self.page_grid.selectedItems())

    def _move_selected(self, delta: int) -> None:
        rows = self._selected_rows()
        if not rows:
            return
        iter_rows = reversed(rows) if delta > 0 else rows
        new_sel: list[int] = []
        for row in iter_rows:
            target = row + delta
            if 0 <= target < len(self.page_entries):
                self.page_entries[row], self.page_entries[target] = (
                    self.page_entries[target],
                    self.page_entries[row],
                )
                new_sel.append(target)
            else:
                new_sel.append(row)
        self._refresh_grid(new_sel)

    def _rotate_selected(self, delta: int) -> None:
        rows = self._selected_rows()
        if not rows:
            return
        for row in rows:
            self.page_entries[row][1] = (self.page_entries[row][1] + delta) % 360
        self._refresh_grid(rows)

    def _duplicate_selected(self) -> None:
        rows = self._selected_rows()
        if not rows:
            return
        offset = 0
        for row in rows:
            entry = list(self.page_entries[row + offset])
            self.page_entries.insert(row + offset + 1, entry)
            offset += 1
        self._refresh_grid()

    def _delete_selected(self) -> None:
        rows = self._selected_rows()
        if not rows:
            return
        if len(rows) >= len(self.page_entries):
            QMessageBox.warning(self, "Cannot delete all", "At least one page must remain.")
            return
        for row in reversed(rows):
            del self.page_entries[row]
        self._refresh_grid()

    def _reverse_all(self) -> None:
        self.page_entries.reverse()
        self._refresh_grid()

    def on_execute(self) -> None:
        if not self.current_pdf or not self.page_entries:
            QMessageBox.warning(self, "No PDF loaded", "Open a PDF file first.")
            return
        out_path = self.output.path()
        if not out_path:
            QMessageBox.warning(self, "No output path", "Choose an output PDF file path.")
            return
        plan = [(p, r) for p, r in self.page_entries]
        src = self.current_pdf
        self.run_requested.emit(
            lambda cb: pdf_ops.organize_pdf(src, out_path, plan, progress_cb=cb),
            out_path,
        )


class RotateToolPage(BaseToolPage):
    def __init__(self):
        super().__init__(TOOL_MAP["rotate"])
        self.queue = FileQueueWidget("PDF Files to Rotate", PDF_FILTER, {".pdf"}, allow_reorder=False)
        self.body_layout.addWidget(self.queue, 1)

        opts = QGroupBox("Rotation Settings")
        form = QFormLayout(opts)
        self.angle_combo = QComboBox()
        self.angle_combo.addItem("90° Clockwise", 90)
        self.angle_combo.addItem("180° Flip", 180)
        self.angle_combo.addItem("270° (90° Counter-Clockwise)", 270)
        self.pages_edit = QLineEdit("all")
        self.pages_edit.setPlaceholderText("all, odd, even, or e.g. 1-3, 5")
        form.addRow("Angle:", self.angle_combo)
        form.addRow("Pages:", self.pages_edit)
        self.body_layout.addWidget(opts)

        self.output = OutputPicker("dir", str(Path.cwd() / "rotated_output"))
        self.body_layout.addWidget(self.output)
        self.action_btn.setText("Rotate PDF")

    def on_execute(self) -> None:
        files = self.queue.files()
        out_dir = self.output.path()
        if not files:
            QMessageBox.warning(self, "No files", "Add at least one PDF file.")
            return
        angle = int(self.angle_combo.currentData())
        page_spec = self.pages_edit.text().strip() or "all"
        self.run_requested.emit(
            lambda cb: pdf_ops.rotate_pdf(files, out_dir, angle=angle, page_spec=page_spec, progress_cb=cb),
            out_dir,
        )


class CompressToolPage(BaseToolPage):
    def __init__(self):
        super().__init__(TOOL_MAP["compress"])
        self.queue = FileQueueWidget("PDF Files to Compress", PDF_FILTER, {".pdf"}, allow_reorder=False)
        self.body_layout.addWidget(self.queue, 1)

        opts = QGroupBox("Compression Level")
        vbox = QVBoxLayout(opts)
        self.rb_extreme = QRadioButton("Extreme Compression (72 DPI — smallest size, lowest image quality)")
        self.rb_rec = QRadioButton("Recommended Compression (150 DPI — best balance of size & quality)")
        self.rb_less = QRadioButton("Less Compression (300 DPI — high quality, moderate savings)")
        self.rb_rec.setChecked(True)
        for rb in (self.rb_extreme, self.rb_rec, self.rb_less):
            vbox.addWidget(rb)
        self.body_layout.addWidget(opts)

        self.output = OutputPicker("dir", str(Path.cwd() / "compressed_output"))
        self.body_layout.addWidget(self.output)
        self.action_btn.setText("Compress PDF")

    def on_execute(self) -> None:
        files = self.queue.files()
        out_dir = self.output.path()
        if not files:
            QMessageBox.warning(self, "No files", "Add at least one PDF file.")
            return
        level = "extreme" if self.rb_extreme.isChecked() else ("less" if self.rb_less.isChecked() else "recommended")
        self.run_requested.emit(
            lambda cb: pdf_ops.compress_pdf(files, out_dir, level=level, progress_cb=cb),
            out_dir,
        )


class WatermarkToolPage(BaseToolPage):
    def __init__(self):
        super().__init__(TOOL_MAP["watermark"])
        self.color_hex = "#e11d48"
        self.queue = FileQueueWidget("PDF Files to Watermark", PDF_FILTER, {".pdf"}, allow_reorder=False)
        self.body_layout.addWidget(self.queue, 1)

        opts = QGroupBox("Watermark Style")
        form = QFormLayout(opts)

        self.text_edit = QLineEdit("CONFIDENTIAL")
        self.size_spin = QSpinBox()
        self.size_spin.setRange(8, 160)
        self.size_spin.setValue(46)

        opacity_row = QHBoxLayout()
        self.opacity_slider = QSlider(Qt.Orientation.Horizontal)
        self.opacity_slider.setRange(5, 100)
        self.opacity_slider.setValue(25)
        self.opacity_lbl = QLabel("25%")
        self.opacity_slider.valueChanged.connect(lambda v: self.opacity_lbl.setText(f"{v}%"))
        opacity_row.addWidget(self.opacity_slider, 1)
        opacity_row.addWidget(self.opacity_lbl)

        self.angle_spin = QSpinBox()
        self.angle_spin.setRange(-90, 90)
        self.angle_spin.setValue(45)

        self.pos_combo = QComboBox()
        for label, val in (
            ("Center", "center"),
            ("Tiled Pattern", "tile"),
            ("Top Header", "top"),
            ("Bottom Footer", "bottom"),
        ):
            self.pos_combo.addItem(label, val)

        color_row = QHBoxLayout()
        self.color_btn = QPushButton("Choose Color")
        self.color_swatch = QLabel("  ")
        self.color_swatch.setFixedSize(28, 22)
        self._apply_swatch()
        self.color_btn.clicked.connect(self._pick_color)
        color_row.addWidget(self.color_swatch)
        color_row.addWidget(self.color_btn)
        color_row.addStretch(1)

        self.pages_edit = QLineEdit("all")

        form.addRow("Watermark text:", self.text_edit)
        form.addRow("Position:", self.pos_combo)
        form.addRow("Font size:", self.size_spin)
        form.addRow("Opacity:", opacity_row)
        form.addRow("Angle (deg):", self.angle_spin)
        form.addRow("Color:", color_row)
        form.addRow("Pages:", self.pages_edit)
        self.body_layout.addWidget(opts)

        self.output = OutputPicker("dir", str(Path.cwd() / "watermarked_output"))
        self.body_layout.addWidget(self.output)
        self.action_btn.setText("Add Watermark")

    def _apply_swatch(self) -> None:
        self.color_swatch.setStyleSheet(
            f"background: {self.color_hex}; border: 1px solid #cbd5e1; border-radius: 4px;"
        )

    def _pick_color(self) -> None:
        chosen = QColorDialog.getColor(QColor(self.color_hex), self, "Select Watermark Color")
        if chosen.isValid():
            self.color_hex = chosen.name()
            self._apply_swatch()

    def on_execute(self) -> None:
        files = self.queue.files()
        out_dir = self.output.path()
        text = self.text_edit.text().strip()
        if not files:
            QMessageBox.warning(self, "No files", "Add at least one PDF file.")
            return
        if not text:
            QMessageBox.warning(self, "No text", "Enter watermark text.")
            return
        size = self.size_spin.value()
        opacity = self.opacity_slider.value() / 100.0
        angle = self.angle_spin.value()
        pos = str(self.pos_combo.currentData())
        color = self.color_hex
        pages = self.pages_edit.text().strip() or "all"
        self.run_requested.emit(
            lambda cb: pdf_ops.watermark_pdf(
                files, out_dir, text, size, opacity, angle, color, pos, pages, progress_cb=cb
            ),
            out_dir,
        )


class PageNumbersToolPage(BaseToolPage):
    def __init__(self):
        super().__init__(TOOL_MAP["page_numbers"])
        self.queue = FileQueueWidget("PDF Files to Number", PDF_FILTER, {".pdf"}, allow_reorder=False)
        self.body_layout.addWidget(self.queue, 1)

        opts = QGroupBox("Numbering Options")
        form = QFormLayout(opts)
        self.pos_combo = QComboBox()
        for label, val in (
            ("Bottom Center", "bottom_center"),
            ("Bottom Right", "bottom_right"),
            ("Bottom Left", "bottom_left"),
            ("Top Center", "top_center"),
            ("Top Right", "top_right"),
            ("Top Left", "top_left"),
        ):
            self.pos_combo.addItem(label, val)

        self.fmt_combo = QComboBox()
        for label, val in (
            ("1 / 10", "{n} / {total}"),
            ("Page 1 of 10", "Page {n} of {total}"),
            ("1", "{n}"),
            ("- 1 -", "- {n} -"),
        ):
            self.fmt_combo.addItem(label, val)

        self.start_spin = QSpinBox()
        self.start_spin.setRange(0, 9999)
        self.start_spin.setValue(1)

        self.size_spin = QSpinBox()
        self.size_spin.setRange(7, 36)
        self.size_spin.setValue(11)

        self.margin_spin = QSpinBox()
        self.margin_spin.setRange(8, 120)
        self.margin_spin.setValue(24)

        self.skip_first_cb = QCheckBox("Skip first page (cover page)")

        form.addRow("Position:", self.pos_combo)
        form.addRow("Format:", self.fmt_combo)
        form.addRow("Start number:", self.start_spin)
        form.addRow("Font size:", self.size_spin)
        form.addRow("Margin (pt):", self.margin_spin)
        form.addRow(self.skip_first_cb)
        self.body_layout.addWidget(opts)

        self.output = OutputPicker("dir", str(Path.cwd() / "numbered_output"))
        self.body_layout.addWidget(self.output)
        self.action_btn.setText("Add Page Numbers")

    def on_execute(self) -> None:
        files = self.queue.files()
        out_dir = self.output.path()
        if not files:
            QMessageBox.warning(self, "No files", "Add at least one PDF file.")
            return
        pos = str(self.pos_combo.currentData())
        fmt = str(self.fmt_combo.currentData())
        start = self.start_spin.value()
        size = self.size_spin.value()
        margin = self.margin_spin.value()
        skip = self.skip_first_cb.isChecked()
        self.run_requested.emit(
            lambda cb: pdf_ops.add_page_numbers(
                files, out_dir, pos, fmt, start, size, margin, skip, progress_cb=cb
            ),
            out_dir,
        )


class MetadataToolPage(BaseToolPage):
    def __init__(self):
        super().__init__(TOOL_MAP["metadata"])
        self.queue = FileQueueWidget("Select PDF", PDF_FILTER, {".pdf"}, single_file=True)
        self.queue.files_changed.connect(self._load_meta)
        self.body_layout.addWidget(self.queue)

        opts = QGroupBox("PDF Document Metadata")
        form = QFormLayout(opts)
        self.title_edit = QLineEdit()
        self.author_edit = QLineEdit()
        self.subject_edit = QLineEdit()
        self.keywords_edit = QLineEdit()
        self.creator_edit = QLineEdit()
        form.addRow("Title:", self.title_edit)
        form.addRow("Author:", self.author_edit)
        form.addRow("Subject:", self.subject_edit)
        form.addRow("Keywords:", self.keywords_edit)
        form.addRow("Creator:", self.creator_edit)
        self.body_layout.addWidget(opts)

        self.output = OutputPicker("file", str(Path.cwd() / "Updated_Metadata.pdf"), PDF_FILTER)
        self.body_layout.addWidget(self.output)
        self.body_layout.addStretch(1)
        self.action_btn.setText("Save Updated Metadata")

    def _load_meta(self) -> None:
        files = self.queue.files()
        if not files:
            return
        info = pdf_ops.get_pdf_info(files[0])
        meta = info.get("metadata") or {}
        if isinstance(meta, dict):
            self.title_edit.setText(meta.get("title", ""))
            self.author_edit.setText(meta.get("author", ""))
            self.subject_edit.setText(meta.get("subject", ""))
            self.keywords_edit.setText(meta.get("keywords", ""))
            self.creator_edit.setText(meta.get("creator", ""))
        p = Path(files[0])
        self.output.set_path(str(p.parent / f"{p.stem}_metadata.pdf"))

    def on_execute(self) -> None:
        files = self.queue.files()
        out_path = self.output.path()
        if not files:
            QMessageBox.warning(self, "No file", "Select a PDF file.")
            return
        meta = {
            "title": self.title_edit.text(),
            "author": self.author_edit.text(),
            "subject": self.subject_edit.text(),
            "keywords": self.keywords_edit.text(),
            "creator": self.creator_edit.text(),
        }
        self.run_requested.emit(
            lambda cb: pdf_ops.edit_metadata(files[0], out_path, meta, progress_cb=cb),
            out_path,
        )


class ImagesToPdfToolPage(BaseToolPage):
    def __init__(self):
        super().__init__(TOOL_MAP["img_to_pdf"])
        self.queue = FileQueueWidget(
            "Images to Combine into PDF",
            IMAGE_FILTER,
            {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"},
        )
        self.body_layout.addWidget(self.queue, 1)

        opts = QGroupBox("Page Layout")
        form = QFormLayout(opts)
        self.size_combo = QComboBox()
        self.size_combo.addItem("Fit page to image size", "fit")
        self.size_combo.addItem("A4", "a4")
        self.size_combo.addItem("US Letter", "letter")

        self.orient_combo = QComboBox()
        self.orient_combo.addItem("Auto (match image)", "auto")
        self.orient_combo.addItem("Portrait", "portrait")
        self.orient_combo.addItem("Landscape", "landscape")

        self.margin_spin = QSpinBox()
        self.margin_spin.setRange(0, 100)
        self.margin_spin.setValue(18)

        form.addRow("Page size:", self.size_combo)
        form.addRow("Orientation:", self.orient_combo)
        form.addRow("Margin (pt):", self.margin_spin)
        self.body_layout.addWidget(opts)

        self.output = OutputPicker("file", str(Path.cwd() / "Images.pdf"), PDF_FILTER)
        self.body_layout.addWidget(self.output)
        self.action_btn.setText("Convert Images to PDF")

    def on_execute(self) -> None:
        files = self.queue.files()
        out_path = self.output.path()
        if not files:
            QMessageBox.warning(self, "No images", "Add at least one image file.")
            return
        psize = str(self.size_combo.currentData())
        orient = str(self.orient_combo.currentData())
        margin = self.margin_spin.value()
        self.run_requested.emit(
            lambda cb: pdf_ops.images_to_pdf(files, out_path, psize, orient, margin, progress_cb=cb),
            out_path,
        )


class PdfToImagesToolPage(BaseToolPage):
    def __init__(self):
        super().__init__(TOOL_MAP["pdf_to_img"])
        self.queue = FileQueueWidget("PDF Files to Export", PDF_FILTER, {".pdf"}, allow_reorder=False)
        self.body_layout.addWidget(self.queue, 1)

        opts = QGroupBox("Image Export Settings")
        form = QFormLayout(opts)
        self.fmt_combo = QComboBox()
        self.fmt_combo.addItem("PNG (lossless)", "png")
        self.fmt_combo.addItem("JPEG (smaller files)", "jpeg")

        self.dpi_combo = QComboBox()
        self.dpi_combo.addItem("150 DPI (Standard)", 150)
        self.dpi_combo.addItem("300 DPI (High Quality)", 300)
        self.dpi_combo.addItem("72 DPI (Screen / Fast)", 72)

        self.pages_edit = QLineEdit("all")
        self.pages_edit.setPlaceholderText("all, odd, even, or e.g. 1-5")

        form.addRow("Image format:", self.fmt_combo)
        form.addRow("Resolution:", self.dpi_combo)
        form.addRow("Pages:", self.pages_edit)
        self.body_layout.addWidget(opts)

        self.output = OutputPicker("dir", str(Path.cwd() / "pdf_images_output"))
        self.body_layout.addWidget(self.output)
        self.action_btn.setText("Export PDF to Images")

    def on_execute(self) -> None:
        files = self.queue.files()
        out_dir = self.output.path()
        if not files:
            QMessageBox.warning(self, "No files", "Add at least one PDF file.")
            return
        fmt = str(self.fmt_combo.currentData())
        dpi = int(self.dpi_combo.currentData())
        pages = self.pages_edit.text().strip() or "all"
        self.run_requested.emit(
            lambda cb: pdf_ops.pdf_to_images(files, out_dir, fmt, dpi, pages, progress_cb=cb),
            out_dir,
        )


class OfficeToPdfToolPage(BaseToolPage):
    def __init__(self):
        super().__init__(TOOL_MAP["office_to_pdf"])
        self.queue = FileQueueWidget(
            "PowerPoint & Office Files (.pptx, .ppt, .docx, .xlsx, .odp, ...)",
            OFFICE_FILTER,
            {".pptx", ".ppt", ".odp", ".docx", ".doc", ".odt", ".xlsx", ".xls", ".ods", ".rtf", ".txt"},
        )
        self.body_layout.addWidget(self.queue, 1)

        opts = QGroupBox("Conversion Options")
        form = QFormLayout(opts)
        self.merge_cb = QCheckBox("Automatically merge all converted PDFs into one combined PDF")
        self.merged_name_edit = QLineEdit("Combined_Presentations.pdf")
        self.merged_name_edit.setEnabled(False)
        self.merge_cb.toggled.connect(self.merged_name_edit.setEnabled)
        form.addRow(self.merge_cb)
        form.addRow("Combined filename:", self.merged_name_edit)
        self.body_layout.addWidget(opts)

        self.output = OutputPicker("dir", str(Path.cwd() / "converted_pdfs"))
        self.body_layout.addWidget(self.output)
        self.action_btn.setText("Convert Office Files to PDF")

    def on_execute(self) -> None:
        files = self.queue.files()
        out_dir = self.output.path()
        if not files:
            QMessageBox.warning(self, "No files", "Add at least one PowerPoint or Office file.")
            return
        merge_out = self.merge_cb.isChecked()
        merged_name = self.merged_name_edit.text().strip() or "Combined_Presentations.pdf"
        self.run_requested.emit(
            lambda cb: pdf_ops.office_to_pdf(
                files, out_dir, merge_output=merge_out, merged_name=merged_name, progress_cb=cb
            ),
            out_dir,
        )


class ExtractToolPage(BaseToolPage):
    def __init__(self):
        super().__init__(TOOL_MAP["extract"])
        self.queue = FileQueueWidget("PDF Files", PDF_FILTER, {".pdf"}, allow_reorder=False)
        self.body_layout.addWidget(self.queue, 1)

        opts = QGroupBox("Extraction Mode")
        vbox = QVBoxLayout(opts)
        self.rb_text = QRadioButton("Extract all text to .txt files")
        self.rb_images = QRadioButton("Extract embedded images to PNG files")
        self.rb_text.setChecked(True)
        vbox.addWidget(self.rb_text)
        vbox.addWidget(self.rb_images)
        self.body_layout.addWidget(opts)

        self.output = OutputPicker("dir", str(Path.cwd() / "extracted_output"))
        self.body_layout.addWidget(self.output)
        self.action_btn.setText("Extract from PDF")

    def on_execute(self) -> None:
        files = self.queue.files()
        out_dir = self.output.path()
        if not files:
            QMessageBox.warning(self, "No files", "Add at least one PDF file.")
            return
        mode = "text" if self.rb_text.isChecked() else "images"
        self.run_requested.emit(
            lambda cb: pdf_ops.extract_from_pdf(files, out_dir, mode=mode, progress_cb=cb),
            out_dir,
        )


class ProtectToolPage(BaseToolPage):
    def __init__(self):
        super().__init__(TOOL_MAP["protect"])
        self.queue = FileQueueWidget("PDF Files to Encrypt", PDF_FILTER, {".pdf"}, allow_reorder=False)
        self.body_layout.addWidget(self.queue, 1)

        opts = QGroupBox("Password & Permissions (AES-256)")
        form = QFormLayout(opts)
        self.user_pwd = QLineEdit()
        self.user_pwd.setEchoMode(QLineEdit.EchoMode.Password)
        self.user_pwd.setPlaceholderText("Required to open PDF")
        self.owner_pwd = QLineEdit()
        self.owner_pwd.setEchoMode(QLineEdit.EchoMode.Password)
        self.owner_pwd.setPlaceholderText("Optional separate owner password")
        self.show_pwd_cb = QCheckBox("Show passwords")
        self.show_pwd_cb.toggled.connect(self._toggle_echo)
        self.allow_print_cb = QCheckBox("Allow printing")
        self.allow_print_cb.setChecked(True)
        self.allow_copy_cb = QCheckBox("Allow copying text & images")
        self.allow_copy_cb.setChecked(True)

        form.addRow("Open password:", self.user_pwd)
        form.addRow("Owner password:", self.owner_pwd)
        form.addRow(self.show_pwd_cb)
        form.addRow(self.allow_print_cb)
        form.addRow(self.allow_copy_cb)
        self.body_layout.addWidget(opts)

        self.output = OutputPicker("dir", str(Path.cwd() / "protected_output"))
        self.body_layout.addWidget(self.output)
        self.action_btn.setText("Protect PDF")

    def _toggle_echo(self, checked: bool) -> None:
        mode = QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password
        self.user_pwd.setEchoMode(mode)
        self.owner_pwd.setEchoMode(mode)

    def on_execute(self) -> None:
        files = self.queue.files()
        out_dir = self.output.path()
        pwd = self.user_pwd.text()
        owner = self.owner_pwd.text()
        if not files:
            QMessageBox.warning(self, "No files", "Add at least one PDF file.")
            return
        if not pwd:
            QMessageBox.warning(self, "Password required", "Enter a password to protect the PDF.")
            return
        allow_print = self.allow_print_cb.isChecked()
        allow_copy = self.allow_copy_cb.isChecked()
        self.run_requested.emit(
            lambda cb: pdf_ops.protect_pdf(
                files, out_dir, pwd, owner, allow_print, allow_copy, progress_cb=cb
            ),
            out_dir,
        )


class UnlockToolPage(BaseToolPage):
    def __init__(self):
        super().__init__(TOOL_MAP["unlock"])
        self.queue = FileQueueWidget("Locked PDF Files", PDF_FILTER, {".pdf"}, allow_reorder=False)
        self.body_layout.addWidget(self.queue, 1)

        opts = QGroupBox("Decryption")
        form = QFormLayout(opts)
        self.pwd_edit = QLineEdit()
        self.pwd_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.pwd_edit.setPlaceholderText("Enter PDF password")
        self.show_cb = QCheckBox("Show password")
        self.show_cb.toggled.connect(
            lambda c: self.pwd_edit.setEchoMode(QLineEdit.EchoMode.Normal if c else QLineEdit.EchoMode.Password)
        )
        form.addRow("Password:", self.pwd_edit)
        form.addRow(self.show_cb)
        self.body_layout.addWidget(opts)

        self.output = OutputPicker("dir", str(Path.cwd() / "unlocked_output"))
        self.body_layout.addWidget(self.output)
        self.action_btn.setText("Unlock PDF")

    def on_execute(self) -> None:
        files = self.queue.files()
        out_dir = self.output.path()
        pwd = self.pwd_edit.text()
        if not files:
            QMessageBox.warning(self, "No files", "Add at least one PDF file.")
            return
        self.run_requested.emit(
            lambda cb: pdf_ops.unlock_pdf(files, out_dir, pwd, progress_cb=cb),
            out_dir,
        )


class HomeDashboardPage(QWidget):
    """iLovePDF-style colorful tool grid with quick search and workspace PDF loader."""

    tool_selected = Signal(str)

    def __init__(self):
        super().__init__()
        outer = QVBoxLayout(self)
        outer.setContentsMargins(28, 22, 28, 20)
        outer.setSpacing(14)

        hero = QFrame()
        hero.setObjectName("heroBanner")
        hero_l = QVBoxLayout(hero)
        hero_l.setContentsMargins(20, 18, 20, 18)
        hero_l.setSpacing(6)
        h_title = QLabel("Every tool you need to work with PDFs, 100% offline")
        h_title.setObjectName("heroTitle")
        h_sub = QLabel(
            "Merge, split, visually organize pages, compress, watermark, number, "
            "convert images & Office/PowerPoint files, and protect PDFs."
        )
        h_sub.setWordWrap(True)
        h_sub.setObjectName("mutedLabel")
        hero_l.addWidget(h_title)
        hero_l.addWidget(h_sub)
        outer.addWidget(hero)

        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("Search tools (e.g. merge, split, compress, watermark, ppt)...")
        self.search_edit.textChanged.connect(self._filter_cards)
        outer.addWidget(self.search_edit)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        container = QWidget()
        self.grid = QGridLayout(container)
        self.grid.setSpacing(12)
        self.grid.setContentsMargins(2, 2, 2, 10)
        self.cards: list[tuple[ToolSpec, QPushButton]] = []

        for spec in TOOLS:
            card = self._build_card(spec)
            self.cards.append((spec, card))

        self._relayout_cards("")
        scroll.setWidget(container)
        outer.addWidget(scroll, 1)

    def _build_card(self, spec: ToolSpec) -> QPushButton:
        btn = QPushButton()
        btn.setObjectName("toolCard")
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        btn.setMinimumHeight(124)

        lay = QVBoxLayout(btn)
        lay.setContentsMargins(14, 14, 14, 14)
        lay.setSpacing(6)

        top = QHBoxLayout()
        badge = QLabel(spec.badge)
        badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        badge.setFixedSize(58, 24)
        badge.setStyleSheet(
            f"background: {spec.accent}; color: white; font-weight: 700; "
            f"font-size: 10px; border-radius: 6px;"
        )
        cat = QLabel(spec.category.upper())
        cat.setStyleSheet("color: #94a3b8; font-size: 10px; font-weight: 700; background: transparent;")
        top.addWidget(badge)
        top.addStretch(1)
        top.addWidget(cat)

        title = QLabel(spec.title)
        title.setStyleSheet("font-size: 15px; font-weight: 700; color: #0f172a; background: transparent;")
        desc = QLabel(spec.description)
        desc.setWordWrap(True)
        desc.setStyleSheet("font-size: 12px; color: #64748b; background: transparent;")

        for lbl in (badge, cat, title, desc):
            lbl.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)

        lay.addLayout(top)
        lay.addWidget(title)
        lay.addWidget(desc)
        lay.addStretch(1)

        btn.clicked.connect(lambda _=False, tid=spec.tool_id: self.tool_selected.emit(tid))
        return btn

    def _filter_cards(self, query: str) -> None:
        self._relayout_cards(query.strip().lower())

    def _relayout_cards(self, query: str) -> None:
        while self.grid.count():
            item = self.grid.takeAt(0)
            if item.widget():
                item.widget().hide()

        cols = 3
        vis_idx = 0
        for spec, card in self.cards:
            haystack = f"{spec.title} {spec.category} {spec.description} {spec.badge}".lower()
            if query in haystack:
                row, col = divmod(vis_idx, cols)
                self.grid.addWidget(card, row, col)
                card.show()
                vis_idx += 1
        self.grid.setRowStretch((vis_idx // cols) + 1, 1)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("PDF Studio — All-in-One PDF & Office Toolkit")
        self.resize(1160, 760)
        self.setMinimumSize(920, 620)

        self.thread: QThread | None = None
        self.worker: TaskWorker | None = None
        self.nav_buttons: dict[str, QPushButton] = {}
        self.tool_pages: dict[str, BaseToolPage] = {}

        central = QWidget()
        root = QHBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # Left sidebar
        sidebar = QFrame()
        sidebar.setObjectName("sidebar")
        sidebar.setFixedWidth(238)
        sb_layout = QVBoxLayout(sidebar)
        sb_layout.setContentsMargins(14, 16, 14, 14)
        sb_layout.setSpacing(6)

        brand = QLabel("PDF Studio")
        brand.setObjectName("brandTitle")
        brand_sub = QLabel("Offline iLovePDF Toolkit")
        brand_sub.setObjectName("brandSub")
        sb_layout.addWidget(brand)
        sb_layout.addWidget(brand_sub)
        sb_layout.addSpacing(8)

        home_btn = QPushButton("All Tools")
        home_btn.setCheckable(True)
        home_btn.setObjectName("navBtn")
        home_btn.clicked.connect(lambda: self.switch_to("home"))
        self.nav_buttons["home"] = home_btn
        sb_layout.addWidget(home_btn)

        nav_scroll = QScrollArea()
        nav_scroll.setWidgetResizable(True)
        nav_scroll.setFrameShape(QFrame.Shape.NoFrame)
        nav_scroll.setObjectName("navScroll")
        nav_inner = QWidget()
        nav_inner.setObjectName("navInner")
        nav_v = QVBoxLayout(nav_inner)
        nav_v.setContentsMargins(0, 4, 0, 4)
        nav_v.setSpacing(3)

        last_cat = None
        for spec in TOOLS:
            if spec.category != last_cat:
                last_cat = spec.category
                cat_lbl = QLabel(spec.category.upper())
                cat_lbl.setObjectName("navCat")
                nav_v.addSpacing(6)
                nav_v.addWidget(cat_lbl)
            btn = QPushButton(f"  {spec.title}")
            btn.setCheckable(True)
            btn.setObjectName("navBtn")
            btn.clicked.connect(lambda _=False, tid=spec.tool_id: self.switch_to(tid))
            self.nav_buttons[spec.tool_id] = btn
            nav_v.addWidget(btn)

        nav_v.addStretch(1)
        nav_scroll.setWidget(nav_inner)
        sb_layout.addWidget(nav_scroll, 1)

        # Right workspace area
        right_col = QWidget()
        right_v = QVBoxLayout(right_col)
        right_v.setContentsMargins(0, 0, 0, 0)
        right_v.setSpacing(0)

        self.stack = QStackedWidget()
        self.home_page = HomeDashboardPage()
        self.home_page.tool_selected.connect(self.switch_to)
        self.stack.addWidget(self.home_page)

        pages: list[BaseToolPage] = [
            MergeToolPage(),
            SplitToolPage(),
            OrganizeToolPage(),
            RotateToolPage(),
            CompressToolPage(),
            WatermarkToolPage(),
            PageNumbersToolPage(),
            MetadataToolPage(),
            ImagesToPdfToolPage(),
            PdfToImagesToolPage(),
            OfficeToPdfToolPage(),
            ExtractToolPage(),
            ProtectToolPage(),
            UnlockToolPage(),
        ]
        for page in pages:
            page.run_requested.connect(self.run_task)
            self.tool_pages[page.spec.tool_id] = page
            self.stack.addWidget(page)

        right_v.addWidget(self.stack, 1)

        # Bottom status bar
        status_bar = QFrame()
        status_bar.setObjectName("statusBar")
        sb_row = QHBoxLayout(status_bar)
        sb_row.setContentsMargins(20, 8, 20, 8)
        sb_row.setSpacing(12)
        self.status_label = QLabel("Ready — choose a tool or drop files to begin.")
        self.status_label.setObjectName("mutedLabel")
        self.progress = QProgressBar()
        self.progress.setRange(0, 0)
        self.progress.setFixedWidth(180)
        self.progress.hide()
        sb_row.addWidget(self.status_label, 1)
        sb_row.addWidget(self.progress)
        right_v.addWidget(status_bar)

        root.addWidget(sidebar)
        root.addWidget(right_col, 1)
        self.setCentralWidget(central)

        self._apply_styles()
        self.switch_to("home")

    def switch_to(self, page_id: str) -> None:
        for key, btn in self.nav_buttons.items():
            btn.setChecked(key == page_id)
        if page_id == "home":
            self.stack.setCurrentWidget(self.home_page)
        elif page_id in self.tool_pages:
            self.stack.setCurrentWidget(self.tool_pages[page_id])

    def run_task(self, fn: Callable[[Callable[[str], None]], str], open_target: str) -> None:
        if self.thread is not None:
            QMessageBox.information(self, "Busy", "Please wait for the current task to finish.")
            return

        for page in self.tool_pages.values():
            page.set_busy(True)
        self.progress.show()
        self.status_label.setText("Processing...")

        self.thread = QThread(self)
        self.worker = TaskWorker(fn, open_target)
        self.worker.moveToThread(self.thread)

        self.thread.started.connect(self.worker.run)
        self.worker.progress.connect(self.status_label.setText)
        self.worker.finished.connect(self.thread.quit)
        self.worker.finished.connect(self.worker.deleteLater)
        self.worker.finished.connect(self._task_finished)
        self.thread.start()

    def _task_finished(self, success: bool, message: str, open_target: str) -> None:
        thread = self.thread
        if thread is not None:
            thread.quit()
            thread.wait()
            thread.deleteLater()
        self.thread = None
        self.worker = None
        for page in self.tool_pages.values():
            page.set_busy(False)
        self.progress.hide()

        if success:
            self.status_label.setText("Completed successfully.")
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Icon.Information)
            box.setWindowTitle("Task Completed")
            box.setText(message)
            open_btn = box.addButton("Open Output Folder", QMessageBox.ButtonRole.ActionRole)
            box.addButton(QMessageBox.StandardButton.Ok)
            box.exec()
            if box.clickedButton() == open_btn and open_target:
                open_path_in_os(open_target)
        else:
            self.status_label.setText("Task failed.")
            QMessageBox.critical(self, "Operation Failed", message)

    def closeEvent(self, event) -> None:
        if self.thread is not None and self.thread.isRunning():
            QMessageBox.information(
                self,
                "Task Running",
                "Please wait for the current task to finish before closing.",
            )
            event.ignore()
            return
        super().closeEvent(event)

    def _apply_styles(self) -> None:
        self.setStyleSheet("""
            QMainWindow, QWidget {
                background: #f8fafc;
                color: #0f172a;
                font-family: "Inter", "Segoe UI", "Noto Sans", sans-serif;
                font-size: 13px;
            }
            QFrame#sidebar {
                background: #0f172a;
                border-right: 1px solid #1e293b;
            }
            QWidget#navInner, QScrollArea#navScroll {
                background: #0f172a;
            }
            QLabel#brandTitle {
                color: #ffffff;
                font-size: 20px;
                font-weight: 800;
                background: transparent;
            }
            QLabel#brandSub {
                color: #94a3b8;
                font-size: 11px;
                background: transparent;
            }
            QLabel#navCat {
                color: #64748b;
                font-size: 10px;
                font-weight: 700;
                padding-left: 8px;
                background: transparent;
            }
            QPushButton#navBtn {
                text-align: left;
                color: #cbd5e1;
                background: transparent;
                border: none;
                border-radius: 7px;
                padding: 8px 10px;
                font-weight: 500;
            }
            QPushButton#navBtn:hover {
                background: #1e293b;
                color: #ffffff;
            }
            QPushButton#navBtn:checked {
                background: #e5322d;
                color: #ffffff;
                font-weight: 700;
            }
            QFrame#heroBanner, QFrame#toolHeaderCard {
                background: #ffffff;
                border: 1px solid #e2e8f0;
                border-radius: 12px;
            }
            QLabel#heroTitle {
                font-size: 21px;
                font-weight: 800;
                color: #0f172a;
                background: transparent;
            }
            QLabel#pageTitle {
                font-size: 19px;
                font-weight: 800;
                color: #0f172a;
                background: transparent;
            }
            QLabel#sectionLabel {
                font-weight: 700;
                color: #1e293b;
            }
            QLabel#mutedLabel {
                color: #64748b;
                background: transparent;
            }
            QLabel#infoBanner {
                background: #eff6ff;
                color: #1d4ed8;
                border: 1px solid #bfdbfe;
                border-radius: 8px;
                padding: 8px 12px;
                font-weight: 600;
            }
            QPushButton#toolCard {
                background: #ffffff;
                border: 1px solid #e2e8f0;
                border-radius: 12px;
                text-align: left;
            }
            QPushButton#toolCard:hover {
                border: 1px solid #e5322d;
                background: #fff5f5;
            }
            QGroupBox {
                background: #ffffff;
                border: 1px solid #e2e8f0;
                border-radius: 10px;
                margin-top: 10px;
                padding: 14px 12px 12px 12px;
                font-weight: 700;
                color: #334155;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 12px;
                padding: 0 6px;
                background: #f8fafc;
            }
            QListWidget, QLineEdit, QComboBox, QSpinBox {
                background: #ffffff;
                border: 1px solid #cbd5e1;
                border-radius: 8px;
                padding: 7px 10px;
                color: #0f172a;
            }
            QListWidget::item {
                padding: 6px;
                border-radius: 5px;
            }
            QListWidget::item:selected {
                background: #fee2e2;
                color: #991b1b;
            }
            QPushButton {
                background: #ffffff;
                border: 1px solid #cbd5e1;
                border-radius: 8px;
                padding: 7px 13px;
                color: #1e293b;
                font-weight: 600;
            }
            QPushButton:hover {
                background: #f1f5f9;
            }
            QPushButton#secondaryAccentBtn {
                background: #0f172a;
                color: #ffffff;
                border: none;
            }
            QPushButton#secondaryAccentBtn:hover {
                background: #334155;
            }
            QFrame#statusBar {
                background: #ffffff;
                border-top: 1px solid #e2e8f0;
            }
            QProgressBar {
                border: 1px solid #cbd5e1;
                border-radius: 5px;
                background: #f1f5f9;
                height: 10px;
            }
            QProgressBar::chunk {
                background: #e5322d;
                border-radius: 4px;
            }
        """)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())
