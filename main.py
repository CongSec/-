# ai.py
# -*- coding: utf-8 -*-
import csv
import json
import os
import re
import shutil
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from uuid import uuid4
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

from PyQt5 import QtCore, QtGui, QtWidgets

try:
    import docx
except Exception:
    docx = None

try:
    import openpyxl
except Exception:
    openpyxl = None

try:
    import xlrd
except Exception:
    xlrd = None

try:
    from win32com.client import Dispatch
    WIN32_AVAILABLE = True
except ImportError:
    WIN32_AVAILABLE = False

try:
    import subprocess
    SUBPROCESS_AVAILABLE = True
except ImportError:
    SUBPROCESS_AVAILABLE = False

try:
    import textract
except ImportError:
    pass

APP_NAME = "上下文提示词工具 by CongSec"
DEFAULT_CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json")
FILE_SIZE_LIMIT = 20 * 1024 * 1024
MAX_CONCURRENT_FILES = 5

ALLOWED_TEXT_EXTS = {
    ".txt", ".md", ".py", ".java", ".c", ".h", ".cpp", ".hpp", ".js", ".ts",
    ".json", ".yml", ".yaml", ".xml", ".html", ".css", ".go", ".rs", ".sh",
    ".bat", ".ps1", ".sql", ".ini", ".cfg", ".toml", ".log", ".csv", ".tsv",
    ".doc", ".docx", ".xls", ".xlsx"
}

STYLESHEET = """
QMainWindow {
    background-color: #f5f6fa;
}
QWidget {
    font-family: "Microsoft YaHei", "Segoe UI", sans-serif;
    font-size: 13px;
    color: #2c3e50;
}
QGroupBox {
    border: 1px solid #dcdde1;
    border-radius: 6px;
    margin-top: 10px;
    padding-top: 16px;
    font-weight: bold;
    color: #2c3e50;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 12px;
    padding: 0 6px;
    color: #34495e;
}
QPushButton {
    background-color: #3498db;
    color: white;
    border: none;
    border-radius: 4px;
    padding: 6px 14px;
    min-height: 26px;
    font-weight: bold;
}
QPushButton:hover {
    background-color: #2980b9;
}
QPushButton:pressed {
    background-color: #2471a3;
}
QPushButton:disabled {
    background-color: #bdc3c7;
    color: #ecf0f1;
}
QLineEdit, QPlainTextEdit, QListWidget, QComboBox {
    border: 1px solid #dcdde1;
    border-radius: 4px;
    padding: 4px;
    background-color: white;
    selection-background-color: #d5e8f7;
}
QLineEdit:focus, QPlainTextEdit:focus, QComboBox:focus {
    border-color: #3498db;
}
QListWidget {
    border: 1px solid #dcdde1;
    border-radius: 4px;
    background-color: white;
}
QListWidget::item {
    padding: 6px 8px;
    border-bottom: 1px solid #f0f0f0;
}
QListWidget::item:hover {
    background-color: #eef2f7;
}
QListWidget::item:selected {
    background-color: #d5e8f7;
    color: #2c3e50;
}
QComboBox {
    padding: 4px 8px;
    min-height: 26px;
}
QComboBox:hover {
    border-color: #3498db;
}
QComboBox::drop-down {
    border: none;
    width: 22px;
}
QComboBox QAbstractItemView {
    background-color: white;
    border: 1px solid #dcdde1;
    selection-background-color: #d5e8f7;
    outline: none;
}
QProgressBar {
    border: 1px solid #dcdde1;
    border-radius: 4px;
    background-color: white;
    text-align: center;
    height: 20px;
}
QProgressBar::chunk {
    background-color: #3498db;
    border-radius: 3px;
}
QSplitter::handle {
    background-color: #dcdde1;
    width: 2px;
}
QSplitter::handle:hover {
    background-color: #3498db;
}
QStatusBar {
    background-color: #ecf0f1;
    border-top: 1px solid #dcdde1;
    color: #7f8c8d;
}
QLabel {
    color: #2c3e50;
}
QMenu {
    background-color: white;
    border: 1px solid #dcdde1;
    border-radius: 4px;
    padding: 4px;
}
QMenu::item {
    padding: 6px 24px;
    border-radius: 3px;
}
QMenu::item:selected {
    background-color: #d5e8f7;
}
QScrollBar:vertical {
    background: transparent;
    width: 8px;
}
QScrollBar::handle:vertical {
    background: #c0c4cc;
    border-radius: 4px;
    min-height: 30px;
}
QScrollBar::handle:vertical:hover {
    background: #909399;
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0;
}
QScrollBar:horizontal {
    background: transparent;
    height: 8px;
}
QScrollBar::handle:horizontal {
    background: #c0c4cc;
    border-radius: 4px;
    min-width: 30px;
}
QScrollBar::handle:horizontal:hover {
    background: #909399;
}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {
    width: 0;
}
"""


def now_label() -> str:
    return QtCore.QDateTime.currentDateTime().toString("yyyy-MM-dd hh:mm:ss")


def safe_filename(name: str) -> str:
    name = re.sub(r"[^\w\-. ]+", "_", name.strip())
    return name if name else "untitled"


def read_doc_file_with_win32com(path: str) -> str:
    try:
        word = Dispatch('Word.Application')
        word.Visible = False
        doc = word.Documents.Open(os.path.abspath(path))
        content = doc.Content.Text
        doc.Close()
        word.Quit()
        return content.strip()
    except Exception as e:
        return f"[win32com 读取失败: {str(e)}]"


def read_doc_file_with_antiword(path: str) -> str:
    try:
        result = subprocess.run(
            ['antiword', path],
            capture_output=True,
            text=True,
            timeout=30,
            encoding='utf-8',
            errors='ignore'
        )
        if result.returncode == 0:
            return result.stdout
        else:
            return f"[antiword 转换失败: {result.stderr}]"
    except Exception as e:
        return f"[antiword 转换异常: {str(e)}]"


def read_doc_file_with_catdoc(path: str) -> str:
    try:
        result = subprocess.run(
            ['catdoc', path],
            capture_output=True,
            text=True,
            timeout=30,
            encoding='utf-8',
            errors='ignore'
        )
        if result.returncode == 0:
            return result.stdout
        else:
            return f"[catdoc 转换失败: {result.stderr}]"
    except Exception as e:
        return f"[catdoc 转换异常: {str(e)}]"


def read_doc_file_with_unoconv(path: str) -> str:
    try:
        result = subprocess.run(['unoconv', '--version'],
                                capture_output=True, text=True, timeout=10)
        if result.returncode != 0:
            return "[unoconv 不可用]"

        import tempfile
        import shutil
        temp_dir = tempfile.mkdtemp()
        temp_txt = os.path.join(temp_dir, 'output.txt')

        cmd = ['unoconv', '-f', 'txt', '-o', temp_dir, path]
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=60)

        if result.returncode == 0 and os.path.exists(temp_txt):
            with open(temp_txt, 'r', encoding='utf-8', errors='ignore') as f:
                content = f.read()
            shutil.rmtree(temp_dir)
            return content
        else:
            if os.path.exists(temp_dir):
                shutil.rmtree(temp_dir)
            return f"[unoconv 转换失败]"
    except Exception as e:
        return f"[unoconv 转换异常: {str(e)}]"


def read_doc_file_with_textract(path: str) -> str:
    try:
        import textract
        content = textract.process(path).decode('utf-8', errors='ignore')
        return content
    except Exception as e:
        return f"[textract 转换失败: {str(e)}]"


def read_text_from_any_file(path: str) -> str:
    ext = os.path.splitext(path)[1].lower()

    if ext == ".csv" or ext == ".tsv":
        with open(path, "r", encoding="utf-8", errors="ignore", newline="") as f:
            delimiter = "," if ext == ".csv" else "\t"
            reader = csv.reader(f, delimiter=delimiter)
            rows = []
            for row in reader:
                rows.append("\t".join(row))
            return "\n".join(rows)

    if ext == ".doc":
        if WIN32_AVAILABLE:
            try:
                content = read_doc_file_with_win32com(path)
                if not content.startswith("[win32com 读取失败"): return content
            except: pass

        if SUBPROCESS_AVAILABLE:
            try:
                content = read_doc_file_with_antiword(path)
                if not content.startswith("["): return content
            except: pass

            try:
                content = read_doc_file_with_catdoc(path)
                if not content.startswith("["): return content
            except: pass

            try:
                content = read_doc_file_with_unoconv(path)
                if not content.startswith("["): return content
            except: pass

        try:
            content = read_doc_file_with_textract(path)
            if not content.startswith("["): return content
        except: pass

        if docx is not None:
            try:
                doc = docx.Document(path)
                out = [p.text for p in doc.paragraphs]
                if "".join(out).strip(): return "\n".join(out)
            except: pass

        return "[.doc 读取失败，请安装 antiword/catdoc 或 office]"

    if ext == ".docx":
        if docx is None:
            return "[不支持的格式: .docx]\npip install python-docx"
        try:
            doc = docx.Document(path)
            out = []
            for p in doc.paragraphs:
                out.append(p.text)
            for table in doc.tables:
                for row in table.rows:
                    out.append(" | ".join([cell.text.strip() for cell in row.cells]))
            return "\n".join(out)
        except Exception as e:
            return f"[读取 .docx 失败]\n{str(e)}"

    if ext == ".xlsx":
        if openpyxl is None:
            return "[不支持的格式: .xlsx]\npip install openpyxl"
        try:
            wb = openpyxl.load_workbook(path, data_only=True)
            out_lines = []
            for name in wb.sheetnames:
                ws = wb[name]
                out_lines.append(f"[Sheet: {name}]")
                for row in ws.iter_rows(values_only=True):
                    out_lines.append("\t".join([str(v) if v is not None else "" for v in row]))
                out_lines.append("")
            return "\n".join(out_lines)
        except Exception as e:
            return f"[读取 .xlsx 失败]\n{str(e)}"

    if ext == ".xls":
        if xlrd is None:
            return "[不支持的格式: .xls]\npip install xlrd"
        try:
            book = xlrd.open_workbook(path, formatting_info=True)
            out_lines = []
            for s_index in range(book.nsheets):
                sheet = book.sheet_by_index(s_index)
                out_lines.append(f"[Sheet: {sheet.name}]")
                for r in range(sheet.nrows):
                    row = []
                    for c in range(sheet.ncols):
                        val = sheet.cell(r, c).value
                        row.append(str(val))
                    out_lines.append("\t".join(row))
                out_lines.append("")
            return "\n".join(out_lines)
        except Exception as e:
            return f"[读取 .xls 失败]\n{str(e)}"

    try:
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read()
    except Exception as e:
        return f"[读取文件失败: {path}]\n{str(e)}"


def search_text_files_recursive(root_dir: str) -> List[str]:
    result = []
    total_size = 0
    file_count = 0
    max_files = 1000

    for dirpath, dirnames, filenames in os.walk(root_dir):
        skip_dirs = {'.git', '__pycache__', 'node_modules', '.idea', 'target', 'build'}
        dirnames[:] = [d for d in dirnames if d not in skip_dirs]

        for fn in filenames:
            if file_count >= max_files:
                result.append(f"[警告: 已达到最大文件数量限制 {max_files}，停止扫描]")
                return result

            ext = os.path.splitext(fn)[1].lower()
            if ext in ALLOWED_TEXT_EXTS:
                full_path = os.path.join(dirpath, fn)
                try:
                    file_size = os.path.getsize(full_path)
                    if file_size > FILE_SIZE_LIMIT:
                        continue
                    total_size += file_size
                    if total_size > 500 * 1024 * 1024:
                        result.append(f"[警告: 总文件大小超过500MB，停止扫描]")
                        return result
                    result.append(full_path)
                    file_count += 1
                except OSError:
                    continue

    return result


def guess_display_name_from_content(content: str) -> str:
    for line in content.splitlines():
        if line.strip():
            return line.strip()[:80]
    return content.strip()[:80]


@dataclass
class DataItem:
    kind: str
    payload: Dict[str, Any]
    note: str = ""
    _id: str = field(default_factory=lambda: uuid4().hex)

    def display_label(self) -> str:
        if self.kind == "manual":
            preview = self.payload.get("text", "").strip().splitlines()[0][:60]
            base = preview if preview else "(空)"
        elif self.kind == "text_file":
            size = self.payload.get("size", 0)
            name = self.payload.get("rel_path")
            if not name:
                name = os.path.basename(self.payload.get("file_path", "文件"))
            size_str = f"{size:,} bytes" if size > 1000 else f"{size} bytes"
            base = f"{name} ({size_str})"
        elif self.kind == "folder":
            path = self.payload.get("folder_path", "")
            count = len(self.payload.get("files", []))
            base = f"{path} ({count} 个文件)"
        else:
            base = self.kind

        return f"[备注]{self.note}" if self.note else base

    def to_dict(self) -> Dict[str, Any]:
        return {"kind": self.kind, "payload": self.payload, "note": self.note, "_id": self._id}

    @staticmethod
    def from_dict(d: Dict[str, Any]) -> "DataItem":
        return DataItem(kind=d["kind"], payload=d["payload"], note=d.get("note", ""), _id=d["_id"])


class FileProcessor(QtCore.QObject):
    file_processed = QtCore.pyqtSignal(object)
    progress_updated = QtCore.pyqtSignal(int, int, str)
    finished = QtCore.pyqtSignal()

    def __init__(self, file_paths: List[str], root_dir: Optional[str] = None):
        super().__init__()
        self.file_paths = file_paths
        self.root_dir = root_dir
        self._cancelled = False

    def cancel(self):
        self._cancelled = True

    def process_files(self):
        total = len(self.file_paths)

        def read_single_file(fp: str, root_d: Optional[str]) -> Tuple[str, str, int, str]:
            try:
                size = os.path.getsize(fp)
                rel_path_str = os.path.basename(fp)
                if root_d:
                    try:
                        rel = os.path.relpath(fp, root_d)
                        rel = rel.replace("\\", "/")
                        if not rel.startswith("../") and not rel.startswith("/"):
                            rel = f"./{rel}"
                        rel_path_str = rel
                    except Exception:
                        pass

                if size > FILE_SIZE_LIMIT:
                    return fp, rel_path_str, size, f"[文件过大，未读取: {os.path.basename(fp)} ({size} bytes)]"

                content = read_text_from_any_file(fp)
                return fp, rel_path_str, size, content
            except Exception as e:
                return fp, os.path.basename(fp), 0, f"[读取失败: {os.path.basename(fp)}]\n{str(e)}"

        with ThreadPoolExecutor(max_workers=MAX_CONCURRENT_FILES) as executor:
            future_to_file = {
                executor.submit(read_single_file, fp, self.root_dir): fp
                for fp in self.file_paths
            }

            completed_count = 0
            for future in as_completed(future_to_file):
                if self._cancelled:
                    break

                fp, rel_path, size, content = future.result()
                completed_count += 1

                display_name = None
                if not content.startswith("[文件过大") and not content.startswith("[读取失败"):
                    display_name = guess_display_name_from_content(content)

                payload = {
                    "file_path": fp,
                    "rel_path": rel_path,
                    "content": content,
                    "size": size,
                    "display_name": display_name or os.path.basename(fp)
                }
                item = DataItem(kind="text_file", payload=payload)
                self.file_processed.emit(item)
                self.progress_updated.emit(completed_count, total, f"处理文件 {completed_count}/{total}")

        self.finished.emit()


class SavedPromptsManager:
    def __init__(self, cfg_path: str = DEFAULT_CONFIG_PATH):
        self.cfg_path = cfg_path
        self._lock = threading.Lock()
        self._ensure_file()

    def _ensure_file(self):
        if not os.path.exists(self.cfg_path):
            self._save_data({"prompt_sets": [], "list_items": []})

    def _load_data(self) -> Dict[str, Any]:
        with self._lock:
            if os.path.exists(self.cfg_path):
                try:
                    with open(self.cfg_path, "r", encoding="utf-8") as f:
                        data = json.load(f)
                except Exception:
                    data = {}
            else:
                data = {}
            if "prompt_sets" not in data:
                data["prompt_sets"] = []
            if "list_items" not in data:
                data["list_items"] = []
            return data

    def _save_data(self, data: Dict[str, Any]):
        with self._lock:
            try:
                with open(self.cfg_path, "w", encoding="utf-8") as f:
                    json.dump(data, f, ensure_ascii=False, indent=2)
            except Exception:
                pass

    def list_sets(self) -> List[Dict[str, Any]]:
        return self._load_data().get("prompt_sets", [])

    def save_set(self, name: str, note: str, items: List[Dict[str, Any]]):
        name = name.strip()
        if not name:
            return
        data = self._load_data()
        existing = next((s for s in data["prompt_sets"] if s["name"] == name), None)
        if existing:
            existing["items"] = items
            existing["note"] = note.strip() if note else ""
            existing["updated"] = now_label()
        else:
            data["prompt_sets"].append({
                "name": name,
                "note": note.strip() if note else "",
                "items": items,
                "created": now_label(),
                "updated": now_label()
            })
        self._save_data(data)

    def delete_set(self, name: str):
        data = self._load_data()
        data["prompt_sets"] = [s for s in data["prompt_sets"] if s["name"] != name]
        self._save_data(data)

    def save_list_items(self, items: List[Dict[str, Any]]):
        data = self._load_data()
        data["list_items"] = items
        self._save_data(data)

    def load_list_items(self) -> List[Dict[str, Any]]:
        return self._load_data().get("list_items", [])


class AddArea(QtWidgets.QWidget):
    filesDropped = QtCore.pyqtSignal(list)
    folderSelected = QtCore.pyqtSignal(str)
    manualSubmitted = QtCore.pyqtSignal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.init_ui()

    def init_ui(self):
        layout = QtWidgets.QVBoxLayout(self)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(10)

        title = QtWidgets.QLabel("数据源")
        title.setStyleSheet("font-size: 15px; font-weight: bold; padding: 4px 0;")
        layout.addWidget(title)

        manual_box = QtWidgets.QGroupBox("手动提示词")
        manual_layout = QtWidgets.QVBoxLayout(manual_box)
        self.manual_edit = QtWidgets.QPlainTextEdit()
        self.manual_edit.setPlaceholderText("在此输入提示词文本...")
        self.manual_edit.setMinimumHeight(120)
        manual_layout.addWidget(self.manual_edit)
        add_manual_btn = QtWidgets.QPushButton("添加到右侧")
        add_manual_btn.clicked.connect(self._on_add_manual)
        manual_layout.addWidget(add_manual_btn)
        layout.addWidget(manual_box)

        drop_box = QtWidgets.QGroupBox("拖入文件")
        drop_layout = QtWidgets.QVBoxLayout(drop_box)
        self.drop_label = QtWidgets.QLabel("将文本 / Office 文件拖入此处")
        self.drop_label.setStyleSheet("border: 2px dashed #bdc3c7; padding: 20px; border-radius: 6px; color: #95a5a6;")
        self.drop_label.setAlignment(QtCore.Qt.AlignCenter)
        drop_layout.addWidget(self.drop_label)
        layout.addWidget(drop_box)

        folder_box = QtWidgets.QGroupBox("选择文件夹")
        folder_layout = QtWidgets.QHBoxLayout(folder_box)
        self.folder_path = QtWidgets.QLineEdit()
        self.folder_path.setPlaceholderText("选择目录...")
        choose_btn = QtWidgets.QPushButton("选择...")
        scan_btn = QtWidgets.QPushButton("扫描并添加")
        folder_layout.addWidget(self.folder_path)
        folder_layout.addWidget(choose_btn)
        folder_layout.addWidget(scan_btn)
        choose_btn.clicked.connect(self._choose_folder)
        scan_btn.clicked.connect(self._scan_folder)
        layout.addWidget(folder_box)

        layout.addStretch(1)

    def dragEnterEvent(self, event: QtGui.QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event: QtGui.QDragMoveEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event: QtGui.QDropEvent):
        files = []
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if os.path.isdir(path):
                files.append(path)
            elif os.path.isfile(path):
                files.append(path)
        if files:
            folders = [f for f in files if os.path.isdir(f)]
            plain_files = [f for f in files if os.path.isfile(f)]
            if folders:
                self.folderSelected.emit(folders[0])
            if plain_files:
                self.filesDropped.emit(plain_files)
            event.acceptProposedAction()
        else:
            super().dropEvent(event)

    def _on_add_manual(self):
        text = self.manual_edit.toPlainText().strip()
        if not text:
            QtWidgets.QMessageBox.information(self, "提示", "请先输入内容")
            return
        self.manualSubmitted.emit(text)

    def _choose_folder(self):
        path = QtWidgets.QFileDialog.getExistingDirectory(self, "选择文件夹")
        if path:
            self.folder_path.setText(path)

    def _scan_folder(self):
        path = self.folder_path.text().strip()
        if not path or not os.path.isdir(path):
            QtWidgets.QMessageBox.information(self, "提示", "请先选择有效目录")
            return
        self.folderSelected.emit(path)


class ReorderListWidget(QtWidgets.QListWidget):
    itemMoved = QtCore.pyqtSignal()
    itemDeleted = QtCore.pyqtSignal()
    itemDuplicated = QtCore.pyqtSignal()
    itemsContentRequested = QtCore.pyqtSignal(list)
    itemNoteEdited = QtCore.pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setIconSize(QtCore.QSize(18, 18))
        self.setSelectionMode(QtWidgets.QAbstractItemView.ExtendedSelection)
        self.setDragEnabled(True)
        self.setDragDropMode(QtWidgets.QAbstractItemView.InternalMove)
        self.setDefaultDropAction(QtCore.Qt.MoveAction)
        self.setContextMenuPolicy(QtCore.Qt.CustomContextMenu)
        self.customContextMenuRequested.connect(self._on_context_menu)

    def dropEvent(self, e: QtGui.QDropEvent):
        super().dropEvent(e)
        self.itemMoved.emit()

    def _on_context_menu(self, pos):
        item = self.itemAt(pos)
        if not item:
            return
        menu = QtWidgets.QMenu(self)
        act_note = menu.addAction("编辑备注")
        menu.addSeparator()
        act_dup = menu.addAction("复制内容")
        act_del = menu.addAction("删除")
        act = menu.exec_(self.mapToGlobal(pos))

        selected_items = self.selectedItems() or [item]

        if act == act_note:
            data = item.data(QtCore.Qt.UserRole)
            if data:
                di = DataItem.from_dict(data)
                note, ok = QtWidgets.QInputDialog.getMultiLineText(
                    self, "编辑备注", "备注内容（不在合并复制中出现）:", di.note
                )
                if ok:
                    di.note = note.strip() if note else ""
                    item.setData(QtCore.Qt.UserRole, di.to_dict())
                    item.setText(di.display_label())
                    self.itemNoteEdited.emit()
        elif act == act_del:
            if QtWidgets.QMessageBox.Yes == QtWidgets.QMessageBox.question(
                self.parent(), "确认", f"删除 {len(selected_items)} 个项目？"
            ):
                for it in selected_items:
                    self.takeItem(self.row(it))
                self.itemDeleted.emit()
        elif act == act_dup:
            selected_items = sorted(selected_items, key=lambda it: self.row(it))
            items_to_copy = []
            for it in selected_items:
                data = it.data(QtCore.Qt.UserRole)
                if data:
                    items_to_copy.append(DataItem.from_dict(data))
            if items_to_copy:
                self.itemsContentRequested.emit(items_to_copy)


class MainWindow(QtWidgets.QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_NAME)
        self.resize(1100, 700)
        self.items: List[DataItem] = []
        self.saved_manager = SavedPromptsManager()
        self.file_processor = None
        self.processing_files = False

        self.init_ui()
        self.setStyleSheet(STYLESHEET)
        self.load_list_data()
        self.refresh_set_combo()

    def init_ui(self):
        central = QtWidgets.QWidget(self)
        self.setCentralWidget(central)
        h = QtWidgets.QHBoxLayout(central)
        h.setContentsMargins(8, 8, 8, 8)
        h.setSpacing(0)

        self.add_area = AddArea()
        self.add_area.filesDropped.connect(self.on_files_dropped)
        self.add_area.folderSelected.connect(self.on_folder_selected)
        self.add_area.manualSubmitted.connect(self.on_manual_submitted)

        right = QtWidgets.QWidget()
        v_right = QtWidgets.QVBoxLayout(right)
        v_right.setContentsMargins(8, 0, 0, 0)
        v_right.setSpacing(6)

        toolbar = QtWidgets.QHBoxLayout()
        toolbar.setSpacing(6)
        self.save_set_btn = QtWidgets.QPushButton("保存当前列表")
        self.set_combo = QtWidgets.QComboBox()
        self.set_combo.setMinimumWidth(160)
        self.load_set_btn = QtWidgets.QPushButton("加载")
        self.delete_set_btn = QtWidgets.QPushButton("删除")
        toolbar.addWidget(self.save_set_btn)
        toolbar.addWidget(self.set_combo, 1)
        toolbar.addWidget(self.load_set_btn)
        toolbar.addWidget(self.delete_set_btn)
        self.backup_btn = QtWidgets.QPushButton("备份")
        toolbar.addWidget(self.backup_btn)
        v_right.addLayout(toolbar)

        list_label = QtWidgets.QLabel("数据项列表")
        list_label.setStyleSheet("font-size: 14px; font-weight: bold; padding: 2px 0;")
        v_right.addWidget(list_label)

        self.list = ReorderListWidget()
        self.list.itemMoved.connect(self.on_list_item_moved)
        self.list.itemDeleted.connect(self.on_list_item_moved)
        self.list.itemNoteEdited.connect(self.save_list_data)
        self.list.itemsContentRequested.connect(self.on_copy_items_content)
        v_right.addWidget(self.list, 1)

        controls = QtWidgets.QHBoxLayout()
        controls.setSpacing(6)
        self.merge_btn = QtWidgets.QPushButton("合并并复制")
        self.clear_btn = QtWidgets.QPushButton("清空")
        self.cancel_btn = QtWidgets.QPushButton("取消处理")
        self.cancel_btn.setVisible(False)
        self.progress = QtWidgets.QProgressBar()
        self.progress.setMaximumHeight(22)
        controls.addWidget(self.merge_btn)
        controls.addWidget(self.clear_btn)
        controls.addWidget(self.cancel_btn)
        controls.addWidget(self.progress, 1)
        v_right.addLayout(controls)

        self.log_view = QtWidgets.QPlainTextEdit()
        self.log_view.setReadOnly(True)
        self.log_view.setMaximumHeight(80)
        v_right.addWidget(self.log_view)

        splitter = QtWidgets.QSplitter()
        splitter.addWidget(self.add_area)
        splitter.addWidget(right)
        splitter.setSizes([380, 720])
        h.addWidget(splitter)

        self.statusBar().showMessage("就绪")

        self.save_set_btn.clicked.connect(self.on_save_set)
        self.load_set_btn.clicked.connect(self.on_load_set)
        self.delete_set_btn.clicked.connect(self.on_delete_set)
        self.backup_btn.clicked.connect(self.on_backup)
        self.merge_btn.clicked.connect(self.on_merge_and_copy)
        self.clear_btn.clicked.connect(self.on_clear_list)
        self.cancel_btn.clicked.connect(self.on_cancel_processing)

    def log(self, msg: str):
        self.log_view.appendPlainText(f"[{now_label()}] {msg}")

    def set_processing_state(self, processing: bool):
        self.processing_files = processing
        self.cancel_btn.setVisible(processing)
        self.merge_btn.setEnabled(not processing)
        self.clear_btn.setEnabled(not processing)
        self.add_area.setEnabled(not processing)

    def on_manual_submitted(self, text: str):
        item = DataItem(kind="manual", payload={"text": text})
        self.add_item(item)

    def on_files_dropped(self, file_paths: List[str], root_dir: Optional[str] = None):
        if self.processing_files:
            return
        if not file_paths:
            return

        if len(file_paths) > 100:
            if QtWidgets.QMessageBox.Yes != QtWidgets.QMessageBox.question(
                self, "确认", f"处理 {len(file_paths)} 个文件？"
            ):
                return

        self.set_processing_state(True)
        self.statusBar().showMessage(f"正在处理 {len(file_paths)} 个文件...")

        self.file_processor = FileProcessor(file_paths, root_dir=root_dir)
        self.file_processor.file_processed.connect(self.add_item)
        self.file_processor.progress_updated.connect(self._set_progress)
        self.file_processor.finished.connect(self.on_file_processing_finished)

        thread = threading.Thread(target=self.file_processor.process_files, daemon=True)
        thread.start()

    def on_folder_selected(self, folder: str):
        if self.processing_files:
            return
        self.statusBar().showMessage("扫描中...")
        QtWidgets.QApplication.processEvents()

        files = search_text_files_recursive(folder)
        if not files:
            QtWidgets.QMessageBox.information(self, "提示", "无有效文件")
            return

        valid_files = [f for f in files if not f.startswith("[警告:")]
        if valid_files:
            if QtWidgets.QMessageBox.Yes == QtWidgets.QMessageBox.question(
                self, "确认", f"扫描到 {len(valid_files)} 个文件。开始处理？"
            ):
                self.on_files_dropped(valid_files, root_dir=folder)

    def on_file_processing_finished(self):
        self.set_processing_state(False)
        self._set_progress(0, 1, "完成")

    def on_cancel_processing(self):
        if self.file_processor:
            self.file_processor.cancel()
        self.set_processing_state(False)

    @QtCore.pyqtSlot(int, int, str)
    def _set_progress(self, cur, total, msg):
        self.progress.setRange(0, total if total > 0 else 1)
        self.progress.setValue(cur)
        self.statusBar().showMessage(msg)

    @QtCore.pyqtSlot(object)
    def add_item(self, item: DataItem):
        self.items.append(item)

        icon_color = "#9e9e9e"
        if item.kind == "manual":
            icon_color = "#3f8efc"
        elif item.kind == "text_file":
            icon_color = "#4db6ac"

        pm = QtGui.QPixmap(16, 16)
        pm.fill(QtGui.QColor(icon_color))

        lw_item = QtWidgets.QListWidgetItem(QtGui.QIcon(pm), item.display_label())
        lw_item.setData(QtCore.Qt.UserRole, item.to_dict())
        self.list.addItem(lw_item)
        self.save_list_data()

    def on_merge_and_copy(self):
        items = []
        for i in range(self.list.count()):
            d = self.list.item(i).data(QtCore.Qt.UserRole)
            if d:
                items.append(DataItem.from_dict(d))

        if not items:
            QtWidgets.QMessageBox.information(self, "提示", "列表为空")
            return

        merged_lines = []
        sep = "\n" + "-" * 80 + "\n"

        for idx, item in enumerate(items):
            content = ""
            header = ""

            if item.kind == "manual":
                preview = item.payload.get("text", "").strip().splitlines()[0][:60]
                header = f"【{preview}】" if preview else "【】"
                content = item.payload.get("text", "")
            elif item.kind == "text_file":
                fname = item.payload.get("rel_path")
                if not fname:
                    fname = os.path.basename(item.payload.get("file_path", "文件"))
                header = f"【{fname}】"
                content = item.payload.get("content", "")

            merged_lines.append(f"{header}\n{content}\n")
            if idx < len(items) - 1:
                merged_lines.append(sep)

        full_text = "".join(merged_lines)
        QtWidgets.QApplication.clipboard().setText(full_text)
        self.log("已合并并复制")

    def on_clear_list(self):
        if self.list.count() > 0 and QtWidgets.QMessageBox.Yes == QtWidgets.QMessageBox.question(
            self, "确认", "清空列表？"
        ):
            self.items.clear()
            self.list.clear()
            self.save_list_data()

    def on_list_item_moved(self):
        self.items = []
        for i in range(self.list.count()):
            d = self.list.item(i).data(QtCore.Qt.UserRole)
            if d:
                self.items.append(DataItem.from_dict(d))
        self.save_list_data()

    def on_copy_items_content(self, items: List[DataItem]):
        if not items:
            return
        contents = []
        for item in items:
            c = ""
            if item.kind == "manual":
                c = item.payload.get("text", "")
            elif item.kind == "text_file":
                c = item.payload.get("content", "")

            if len(items) > 1 and c:
                label = item.display_label()
                if item.note:
                    label = label.replace(f"  —  {item.note}", "")
                contents.append(f"【{label}】\n{c}\n")
            else:
                contents.append(c)

        text = ("\n" + "-" * 80 + "\n").join(contents)
        QtWidgets.QApplication.clipboard().setText(text)
        self.log(f"已复制 {len(items)} 项")

    def save_list_data(self):
        try:
            items = [self.list.item(i).data(QtCore.Qt.UserRole) for i in range(self.list.count())]
            self.saved_manager.save_list_items(items)
        except Exception:
            pass

    def load_list_data(self):
        try:
            for d in self.saved_manager.load_list_items():
                self.add_item(DataItem.from_dict(d))
        except Exception:
            pass

    def refresh_set_combo(self):
        self.set_combo.clear()
        sets = self.saved_manager.list_sets()
        if not sets:
            self.set_combo.addItem("(无已保存的提示词集)")
        else:
            for s in sets:
                note = s.get("note", "")
                display = f"{s['name']}  -  {note}" if note else s["name"]
                self.set_combo.addItem(display, userData=s["name"])

    def on_save_set(self):
        items = [self.list.item(i).data(QtCore.Qt.UserRole) for i in range(self.list.count())]
        if not items:
            QtWidgets.QMessageBox.information(self, "提示", "列表为空，无法保存")
            return

        name, ok = QtWidgets.QInputDialog.getText(self, "保存提示词集", "请输入名称:")
        if not ok or not name.strip():
            return
        name = name.strip()

        sets = self.saved_manager.list_sets()
        existing = next((s for s in sets if s["name"] == name), None)
        if existing:
            ret = QtWidgets.QMessageBox.question(
                self, "确认", f"名称 \"{name}\" 已存在，是否覆盖？",
                QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No
            )
            if ret != QtWidgets.QMessageBox.Yes:
                return

        note, ok = QtWidgets.QInputDialog.getText(
            self, "备注", "请输入整体备注（可选）:",
            QtWidgets.QLineEdit.Normal,
            existing.get("note", "") if existing else ""
        )
        if not ok:
            note = ""

        self.saved_manager.save_set(name, note, items)
        self.refresh_set_combo()
        self.log(f"已保存提示词集: {name}")

    def on_load_set(self):
        idx = self.set_combo.currentIndex()
        if idx < 0:
            return
        name = self.set_combo.itemData(idx)
        if not name:
            return

        sets = self.saved_manager.list_sets()
        set_data = next((s for s in sets if s["name"] == name), None)
        if not set_data:
            return

        if self.list.count() > 0:
            ret = QtWidgets.QMessageBox.question(
                self, "确认", f"加载 \"{name}\" 将清空当前列表，是否继续？",
                QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No
            )
            if ret != QtWidgets.QMessageBox.Yes:
                return

        self.items.clear()
        self.list.clear()
        for d in set_data.get("items", []):
            self.add_item(DataItem.from_dict(d))
        self.log(f"已加载提示词集: {name}")

    def on_delete_set(self):
        idx = self.set_combo.currentIndex()
        if idx < 0:
            return
        name = self.set_combo.itemData(idx)
        if not name:
            return

        if QtWidgets.QMessageBox.Yes == QtWidgets.QMessageBox.question(
            self, "确认", f"删除提示词集 \"{name}\"？"
        ):
            self.saved_manager.delete_set(name)
            self.refresh_set_combo()
            self.log(f"已删除提示词集: {name}")

    def on_backup(self):
        if not os.path.exists(DEFAULT_CONFIG_PATH):
            QtWidgets.QMessageBox.information(self, "提示", "配置文件不存在")
            return
        backup_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "backup")
        os.makedirs(backup_dir, exist_ok=True)
        date_str = QtCore.QDate.currentDate().toString("yyyy-MM-dd")
        dest = os.path.join(backup_dir, f"config-{date_str}.json")
        shutil.copy2(DEFAULT_CONFIG_PATH, dest)
        self.log(f"已备份到: {dest}")


if __name__ == "__main__":
    QtWidgets.QApplication.setAttribute(QtCore.Qt.AA_EnableHighDpiScaling, True)
    QtWidgets.QApplication.setAttribute(QtCore.Qt.AA_UseHighDpiPixmaps, True)
    app = QtWidgets.QApplication([])
    w = MainWindow()
    w.show()
    app.exec_()
