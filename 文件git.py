# -*- coding: utf-8 -*-
"""
文件版本提交器
功能：
1. 手动将本地文件或文件夹提交到 OneDrive 本地同步目录
2. 每次提交创建独立版本文件夹
3. 生成“修改说明.md”
4. 维护“版本日志.md”
5. 维护“.history/history.json”
6. 展示历史提交记录

运行环境：
- Windows 10 / Windows 11
- Python 3.10+
- PyQt6
"""

from __future__ import annotations

import ctypes
import json
import os
import re
import shutil
import sys
import tempfile
import uuid
import winreg

from datetime import datetime
from pathlib import Path
from typing import Any

from PyQt6.QtCore import Qt
from PyQt6.QtGui import QCloseEvent, QFont
from PyQt6.QtWidgets import (
    QApplication,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)


APP_TITLE = "📤 文件版本提交器"
HISTORY_FOLDER_NAME = ".history"
HISTORY_JSON_NAME = "history.json"
VERSION_LOG_NAME = "版本日志.md"
CHANGE_NOTE_NAME = "修改说明.md"

# Windows 文件名中不允许出现的字符
INVALID_WINDOWS_FILENAME_CHARS = r'[<>:"/\\|?*\x00-\x1F]'

# Windows 保留名称
WINDOWS_RESERVED_NAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


def detect_onedrive_root() -> Path:
    """
    自动检测 OneDrive 本地同步根目录。

    优先级：
    1. 注册表 Personal 账户的 UserFolder
    2. 环境变量 OneDrive
    3. 环境变量 OneDriveConsumer
    4. 用户目录下的 OneDrive
    """
    registry_paths = [
        r"Software\Microsoft\OneDrive\Accounts\Personal",
    ]

    for registry_path in registry_paths:
        try:
            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                registry_path,
                0,
                winreg.KEY_READ,
            ) as key:
                value, _ = winreg.QueryValueEx(key, "UserFolder")
                if value:
                    path = Path(os.path.expandvars(str(value))).expanduser()
                    if path.exists() and path.is_dir():
                        return path
        except (FileNotFoundError, OSError):
            pass

    # 注册表读取失败时，尝试常见环境变量
    for environment_name in ("OneDrive", "OneDriveConsumer"):
        value = os.environ.get(environment_name)
        if value:
            path = Path(value).expanduser()
            if path.exists() and path.is_dir():
                return path

    # 最后回退到 C:\Users\用户名\OneDrive
    fallback_path = Path.home() / "OneDrive"
    return fallback_path


def set_hidden_attribute(path: Path) -> None:
    """
    在 Windows 中为目录设置隐藏属性。

    目录名称以点开头并不会自动成为 Windows 隐藏目录，
    因此额外调用 Windows API 设置 FILE_ATTRIBUTE_HIDDEN。
    """
    try:
        FILE_ATTRIBUTE_HIDDEN = 0x02
        FILE_ATTRIBUTE_NORMAL = 0x80
        INVALID_FILE_ATTRIBUTES = 0xFFFFFFFF

        get_attributes = ctypes.windll.kernel32.GetFileAttributesW
        set_attributes = ctypes.windll.kernel32.SetFileAttributesW

        get_attributes.argtypes = [ctypes.c_wchar_p]
        get_attributes.restype = ctypes.c_uint32

        set_attributes.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32]
        set_attributes.restype = ctypes.c_int

        current_attributes = get_attributes(str(path))

        if current_attributes == INVALID_FILE_ATTRIBUTES:
            current_attributes = FILE_ATTRIBUTE_NORMAL

        set_attributes(
            str(path),
            current_attributes | FILE_ATTRIBUTE_HIDDEN,
        )
    except Exception:
        # 设置隐藏属性失败不影响核心提交功能
        pass


def remove_path(path: Path) -> None:
    """安全删除文件、符号链接或目录。"""
    if not path.exists() and not path.is_symlink():
        return

    if path.is_dir() and not path.is_symlink():
        shutil.rmtree(path)
    else:
        path.unlink()


def atomic_write_text(path: Path, content: str) -> None:
    """
    原子写入文本文件。

    先写入同目录临时文件，再替换正式文件，
    避免程序异常退出时留下不完整的日志文件。
    """
    path.parent.mkdir(parents=True, exist_ok=True)

    temporary_path = path.with_name(
        f".{path.name}.{uuid.uuid4().hex}.tmp"
    )

    try:
        temporary_path.write_text(content, encoding="utf-8")
        os.replace(temporary_path, path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink(missing_ok=True)


def restore_file(path: Path, existed: bool, original_content: bytes | None) -> None:
    """提交失败时恢复原日志文件。"""
    try:
        if existed and original_content is not None:
            temporary_path = path.with_name(
                f".{path.name}.{uuid.uuid4().hex}.restore"
            )
            temporary_path.write_bytes(original_content)
            os.replace(temporary_path, path)
        elif not existed and path.exists():
            path.unlink()
    except Exception:
        # 回滚日志失败时不覆盖原始异常
        pass


def validate_version_name(version_name: str) -> tuple[bool, str]:
    """检查版本文件夹名称是否符合 Windows 文件名规则。"""
    version_name = version_name.strip()

    if not version_name:
        return False, "版本文件夹名称不能为空。"

    if version_name in {".", ".."}:
        return False, "版本文件夹名称不能是“.”或“..”。"

    if re.search(INVALID_WINDOWS_FILENAME_CHARS, version_name):
        return (
            False,
            '版本文件夹名称不能包含以下字符：< > : " / \\ | ? *',
        )

    if version_name.endswith((" ", ".")):
        return False, "版本文件夹名称不能以空格或英文句点结尾。"

    base_name = version_name.split(".")[0].upper()
    if base_name in WINDOWS_RESERVED_NAMES:
        return False, f"“{version_name}”是 Windows 保留名称，不能使用。"

    if len(version_name) > 120:
        return False, "版本文件夹名称过长，请控制在 120 个字符以内。"

    return True, ""


def markdown_escape_table_text(value: Any) -> str:
    """转义 Markdown 表格中的特殊字符和换行。"""
    text = str(value or "")
    text = text.replace("\\", "\\\\")
    text = text.replace("|", "\\|")
    text = text.replace("\r\n", "<br>")
    text = text.replace("\n", "<br>")
    text = text.replace("\r", "<br>")
    return text


def build_comment_summary(comment: str, max_length: int = 50) -> str:
    """生成历史列表和版本日志中使用的注释摘要。"""
    normalized = " ".join(comment.split())

    if len(normalized) <= max_length:
        return normalized

    return normalized[:max_length].rstrip() + "…"


def build_change_note(record: dict[str, Any]) -> str:
    """生成版本文件夹中的“修改说明.md”内容。"""
    comment = str(record["comment"]).strip()
    comment_lines = comment.splitlines() or [comment]

    # 多行修改注释中的每一行都转换为 Markdown 引用
    quoted_comment = "\n".join(
        f"> {line}" if line.strip() else ">"
        for line in comment_lines
    )

    return (
        "# 修改说明\n\n"
        f"- **提交时间**：{record['submitted_at']}\n"
        f"- **本地来源**：{record['source']}\n"
        f"- **版本名称**：{record['version']}\n"
        "- **修改注释**：\n\n"
        f"{quoted_comment}\n"
    )


def build_version_log(records: list[dict[str, Any]]) -> str:
    """根据全部历史记录重新生成“版本日志.md”文件。"""
    lines = [
        "# 版本日志",
        "",
        "| 版本 | 提交时间 | 来源 | 修改注释 |",
        "|------|----------|------|----------|",
    ]

    for record in records:
        version = markdown_escape_table_text(record.get("version", ""))
        submitted_at = markdown_escape_table_text(
            record.get("submitted_at_minute", "")
        )
        source = markdown_escape_table_text(record.get("source", ""))
        summary = markdown_escape_table_text(
            record.get("comment_summary", "")
        )

        lines.append(
            f"| {version} | {submitted_at} | {source} | {summary} |"
        )

    lines.append("")
    return "\n".join(lines)


def build_history_json(records: list[dict[str, Any]]) -> str:
    """生成格式化的 JSON 历史记录文本。"""
    history_data = {
        "format_version": 1,
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "records": records,
    }

    return json.dumps(
        history_data,
        ensure_ascii=False,
        indent=2,
    ) + "\n"


def load_history_records(target_directory: Path) -> list[dict[str, Any]]:
    """
    从 .history/history.json 加载提交历史。

    JSON 文件不存在时返回空列表。
    JSON 文件损坏时抛出异常，防止静默覆盖已有历史。
    """
    history_json_path = (
        target_directory
        / HISTORY_FOLDER_NAME
        / HISTORY_JSON_NAME
    )

    if not history_json_path.exists():
        return []

    try:
        history_data = json.loads(
            history_json_path.read_text(encoding="utf-8")
        )
    except UnicodeDecodeError as exc:
        raise ValueError(
            f"历史文件编码异常：{history_json_path}\n"
            "请确认该文件使用 UTF-8 编码。"
        ) from exc
    except json.JSONDecodeError as exc:
        raise ValueError(
            f"历史文件格式损坏：{history_json_path}\n"
            f"错误位置：第 {exc.lineno} 行，第 {exc.colno} 列。"
        ) from exc

    if isinstance(history_data, list):
        # 兼容直接使用数组作为根节点的旧格式
        records = history_data
    elif isinstance(history_data, dict):
        records = history_data.get("records", [])
    else:
        raise ValueError(
            f"历史文件格式无效：{history_json_path}\n"
            "JSON 根节点必须是对象或数组。"
        )

    if not isinstance(records, list):
        raise ValueError(
            f"历史文件格式无效：{history_json_path}\n"
            "records 字段必须是数组。"
        )

    valid_records: list[dict[str, Any]] = []

    for item in records:
        if isinstance(item, dict):
            valid_records.append(item)

    return valid_records


def get_safe_source_destination(
    version_directory: Path,
    source_path: Path,
) -> Path:
    """
    计算源文件或源文件夹在版本目录中的目标路径。

    为防止源文件正好名为“修改说明.md”而被说明文件覆盖，
    遇到重名时自动改为“原文件_修改说明.md”。
    """
    destination_name = source_path.name

    if source_path.is_file() and destination_name.casefold() == CHANGE_NOTE_NAME.casefold():
        destination_name = f"原文件_{destination_name}"

    destination_path = version_directory / destination_name
    counter = 2

    while destination_path.exists():
        stem = source_path.stem
        suffix = source_path.suffix

        if source_path.is_dir():
            destination_name = f"{source_path.name}_{counter}"
        else:
            destination_name = f"{stem}_{counter}{suffix}"

        destination_path = version_directory / destination_name
        counter += 1

    return destination_path


class FileVersionSubmitter(QMainWindow):
    """文件版本提交器主窗口。"""

    def __init__(self) -> None:
        super().__init__()

        self.onedrive_root = detect_onedrive_root()
        self.current_history: list[dict[str, Any]] = []

        self.setWindowTitle(APP_TITLE)
        self.resize(700, 650)
        self.setMinimumSize(620, 560)

        self.create_widgets()
        self.create_layout()
        self.connect_signals()
        self.apply_styles()
        self.center_window()

        # 程序启动后尝试加载默认目标目录的历史记录
        self.load_history_for_current_target(show_error=False)
        self.update_submit_button_state()

    def create_widgets(self) -> None:
        """创建界面控件。"""
        self.title_label = QLabel(APP_TITLE)
        self.title_label.setObjectName("titleLabel")
        self.title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)

        self.description_label = QLabel(
            "将本地文件或文件夹提交到 OneDrive 本地同步目录，"
            "并生成版本说明与提交历史。"
        )
        self.description_label.setObjectName("descriptionLabel")
        self.description_label.setWordWrap(True)
        self.description_label.setAlignment(Qt.AlignmentFlag.AlignCenter)

        # 本地来源路径
        self.source_path_edit = QLineEdit()
        self.source_path_edit.setPlaceholderText(
            r"请选择或输入本地文件/文件夹路径，例如 E:\工作\项目A\报告.docx"
        )
        self.source_path_edit.setClearButtonEnabled(True)

        self.browse_source_file_button = QPushButton("浏览文件")
        self.browse_source_folder_button = QPushButton("浏览文件夹")

        # OneDrive 目标路径
        self.target_path_edit = QLineEdit()
        self.target_path_edit.setText(str(self.onedrive_root))
        self.target_path_edit.setPlaceholderText(
            r"请选择 OneDrive 本地同步目录下的目标文件夹"
        )
        self.target_path_edit.setClearButtonEnabled(True)

        self.browse_target_button = QPushButton("浏览")

        # 版本文件夹名称
        self.version_name_edit = QLineEdit()
        self.version_name_edit.setPlaceholderText(
            "例如：v3_20260805 或 终稿_给领导看"
        )
        self.version_name_edit.setClearButtonEnabled(True)

        # 修改注释
        self.comment_edit = QTextEdit()
        self.comment_edit.setPlaceholderText(
            "必须填写本次修改了什么、为什么修改……"
        )
        self.comment_edit.setMinimumHeight(110)

        self.comment_required_label = QLabel("修改注释为必填项")
        self.comment_required_label.setObjectName("requiredLabel")

        # 提交按钮
        self.submit_button = QPushButton("提交到 OneDrive")
        self.submit_button.setObjectName("submitButton")
        self.submit_button.setMinimumHeight(44)
        self.submit_button.setCursor(
            Qt.CursorShape.PointingHandCursor
        )
        self.submit_button.setToolTip("填写修改注释后即可提交")

        # 历史区域
        self.history_title_label = QLabel("历史提交记录")
        self.history_title_label.setObjectName("sectionTitle")

        self.refresh_history_button = QPushButton("刷新历史")
        self.open_target_button = QPushButton("打开目标目录")

        self.history_table = QTableWidget()
        self.history_table.setColumnCount(4)
        self.history_table.setHorizontalHeaderLabels(
            ["版本号", "时间", "来源", "注释摘要"]
        )
        self.history_table.setEditTriggers(
            QTableWidget.EditTrigger.NoEditTriggers
        )
        self.history_table.setSelectionBehavior(
            QTableWidget.SelectionBehavior.SelectRows
        )
        self.history_table.setSelectionMode(
            QTableWidget.SelectionMode.SingleSelection
        )
        self.history_table.setAlternatingRowColors(True)
        self.history_table.setSortingEnabled(False)
        self.history_table.verticalHeader().setVisible(False)

        header = self.history_table.horizontalHeader()
        header.setSectionResizeMode(
            0,
            QHeaderView.ResizeMode.ResizeToContents,
        )
        header.setSectionResizeMode(
            1,
            QHeaderView.ResizeMode.ResizeToContents,
        )
        header.setSectionResizeMode(
            2,
            QHeaderView.ResizeMode.Stretch,
        )
        header.setSectionResizeMode(
            3,
            QHeaderView.ResizeMode.Stretch,
        )

        self.status_label = QLabel("准备就绪")
        self.status_label.setObjectName("statusLabel")

    def create_layout(self) -> None:
        """创建窗口布局。"""
        central_widget = QWidget()
        self.setCentralWidget(central_widget)

        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(24, 20, 24, 20)
        main_layout.setSpacing(12)

        main_layout.addWidget(self.title_label)
        main_layout.addWidget(self.description_label)

        form_layout = QFormLayout()
        form_layout.setLabelAlignment(
            Qt.AlignmentFlag.AlignLeft
            | Qt.AlignmentFlag.AlignVCenter
        )
        form_layout.setFormAlignment(
            Qt.AlignmentFlag.AlignTop
        )
        form_layout.setHorizontalSpacing(14)
        form_layout.setVerticalSpacing(12)

        source_layout = QHBoxLayout()
        source_layout.setSpacing(8)
        source_layout.addWidget(self.source_path_edit, 1)
        source_layout.addWidget(self.browse_source_file_button)
        source_layout.addWidget(self.browse_source_folder_button)

        target_layout = QHBoxLayout()
        target_layout.setSpacing(8)
        target_layout.addWidget(self.target_path_edit, 1)
        target_layout.addWidget(self.browse_target_button)

        comment_layout = QVBoxLayout()
        comment_layout.setContentsMargins(0, 0, 0, 0)
        comment_layout.setSpacing(4)
        comment_layout.addWidget(self.comment_edit)
        comment_layout.addWidget(self.comment_required_label)

        form_layout.addRow("① 本地文件路径：", source_layout)
        form_layout.addRow("② OneDrive 目标路径：", target_layout)
        form_layout.addRow("③ 版本文件夹名称：", self.version_name_edit)
        form_layout.addRow("④ 修改注释：", comment_layout)

        main_layout.addLayout(form_layout)
        main_layout.addWidget(self.submit_button)

        history_header_layout = QHBoxLayout()
        history_header_layout.addWidget(self.history_title_label)
        history_header_layout.addStretch()
        history_header_layout.addWidget(self.refresh_history_button)
        history_header_layout.addWidget(self.open_target_button)

        main_layout.addLayout(history_header_layout)
        main_layout.addWidget(self.history_table, 1)
        main_layout.addWidget(self.status_label)

    def connect_signals(self) -> None:
        """连接按钮和表单控件的信号。"""
        self.browse_source_file_button.clicked.connect(
            self.browse_source_file
        )
        self.browse_source_folder_button.clicked.connect(
            self.browse_source_folder
        )
        self.browse_target_button.clicked.connect(
            self.browse_target_folder
        )
        self.submit_button.clicked.connect(
            self.submit_version
        )
        self.refresh_history_button.clicked.connect(
            lambda: self.load_history_for_current_target(show_error=True)
        )
        self.open_target_button.clicked.connect(
            self.open_target_directory
        )

        self.comment_edit.textChanged.connect(
            self.update_submit_button_state
        )
        self.source_path_edit.textChanged.connect(
            self.update_submit_button_state
        )
        self.target_path_edit.textChanged.connect(
            self.update_submit_button_state
        )
        self.version_name_edit.textChanged.connect(
            self.update_submit_button_state
        )

        # 手动输入目标路径并离开输入框后，刷新历史
        self.target_path_edit.editingFinished.connect(
            lambda: self.load_history_for_current_target(show_error=False)
        )

        # 双击历史记录时打开对应版本目录
        self.history_table.cellDoubleClicked.connect(
            self.open_selected_version_directory
        )

    def apply_styles(self) -> None:
        """使用简单 QSS 美化界面。"""
        self.setStyleSheet(
            """
            QMainWindow {
                background-color: #f5f7fa;
            }

            QWidget {
                font-family: "Microsoft YaHei UI", "Microsoft YaHei";
                font-size: 13px;
                color: #202124;
            }

            QLabel#titleLabel {
                font-size: 24px;
                font-weight: 700;
                color: #1f2937;
                padding: 4px;
            }

            QLabel#descriptionLabel {
                color: #5f6368;
                padding-bottom: 8px;
            }

            QLabel#sectionTitle {
                font-size: 16px;
                font-weight: 700;
                color: #1f2937;
                padding-top: 6px;
            }

            QLabel#requiredLabel {
                color: #d93025;
                font-size: 12px;
            }

            QLabel#statusLabel {
                color: #5f6368;
                padding-top: 3px;
            }

            QLineEdit,
            QTextEdit,
            QTableWidget {
                background-color: #ffffff;
                border: 1px solid #d6d9de;
                border-radius: 6px;
            }

            QLineEdit {
                padding: 7px 9px;
                min-height: 24px;
            }

            QTextEdit {
                padding: 7px;
            }

            QLineEdit:focus,
            QTextEdit:focus {
                border: 1px solid #2563eb;
            }

            QPushButton {
                background-color: #ffffff;
                border: 1px solid #c9cdd3;
                border-radius: 6px;
                padding: 7px 13px;
            }

            QPushButton:hover {
                background-color: #eef3fb;
                border-color: #8ba8d8;
            }

            QPushButton:pressed {
                background-color: #e2e8f0;
            }

            QPushButton#submitButton {
                background-color: #2563eb;
                color: #ffffff;
                border: none;
                font-size: 15px;
                font-weight: 700;
                padding: 10px;
            }

            QPushButton#submitButton:hover {
                background-color: #1d4ed8;
            }

            QPushButton#submitButton:pressed {
                background-color: #1e40af;
            }

            QPushButton#submitButton:disabled {
                background-color: #b8c0cc;
                color: #edf0f4;
            }

            QTableWidget {
                gridline-color: #e1e4e8;
                selection-background-color: #dbeafe;
                selection-color: #111827;
            }

            QHeaderView::section {
                background-color: #e9edf3;
                color: #1f2937;
                border: none;
                border-right: 1px solid #d5d9df;
                border-bottom: 1px solid #cfd4dc;
                padding: 7px;
                font-weight: 700;
            }
            """
        )

    def center_window(self) -> None:
        """将窗口居中显示。"""
        screen = QApplication.primaryScreen()
        if screen is None:
            return

        available_geometry = screen.availableGeometry()
        frame_geometry = self.frameGeometry()
        frame_geometry.moveCenter(available_geometry.center())
        self.move(frame_geometry.topLeft())

    def browse_source_file(self) -> None:
        """选择单个本地文件。"""
        current_text = self.source_path_edit.text().strip()
        start_directory = self.get_browse_start_directory(
            current_text,
            fallback=Path("E:/") if Path("E:/").exists() else Path.home(),
        )

        selected_file, _ = QFileDialog.getOpenFileName(
            self,
            "选择需要提交的文件",
            str(start_directory),
            "所有文件 (*.*)",
        )

        if selected_file:
            self.source_path_edit.setText(
                str(Path(selected_file))
            )

    def browse_source_folder(self) -> None:
        """选择整个本地文件夹。"""
        current_text = self.source_path_edit.text().strip()
        start_directory = self.get_browse_start_directory(
            current_text,
            fallback=Path("E:/") if Path("E:/").exists() else Path.home(),
        )

        selected_folder = QFileDialog.getExistingDirectory(
            self,
            "选择需要提交的文件夹",
            str(start_directory),
            QFileDialog.Option.ShowDirsOnly,
        )

        if selected_folder:
            self.source_path_edit.setText(
                str(Path(selected_folder))
            )

    def browse_target_folder(self) -> None:
        """选择 OneDrive 本地同步目录中的目标文件夹。"""
        current_text = self.target_path_edit.text().strip()
        start_directory = self.get_browse_start_directory(
            current_text,
            fallback=self.onedrive_root,
        )

        selected_folder = QFileDialog.getExistingDirectory(
            self,
            "选择 OneDrive 目标文件夹",
            str(start_directory),
            QFileDialog.Option.ShowDirsOnly,
        )

        if selected_folder:
            self.target_path_edit.setText(
                str(Path(selected_folder))
            )
            self.load_history_for_current_target(show_error=True)

    @staticmethod
    def get_browse_start_directory(
        input_path: str,
        fallback: Path,
    ) -> Path:
        """根据输入框内容确定文件选择器的初始目录。"""
        if input_path:
            candidate = Path(
                os.path.expandvars(input_path)
            ).expanduser()

            if candidate.exists():
                if candidate.is_dir():
                    return candidate
                return candidate.parent

            if candidate.parent.exists():
                return candidate.parent

        if fallback.exists():
            return fallback

        return Path.home()

    def update_submit_button_state(self) -> None:
        """
        根据修改注释内容更新提交按钮状态。

        修改注释为空时必须禁用提交按钮。
        """
        comment_exists = bool(
            self.comment_edit.toPlainText().strip()
        )

        self.submit_button.setEnabled(comment_exists)

        if comment_exists:
            self.comment_required_label.setText("修改注释已填写")
            self.comment_required_label.setStyleSheet(
                "color: #188038;"
            )
            self.submit_button.setToolTip("提交当前版本到 OneDrive")
        else:
            self.comment_required_label.setText("修改注释为必填项")
            self.comment_required_label.setStyleSheet(
                "color: #d93025;"
            )
            self.submit_button.setToolTip("必须填写修改注释")

    def validate_form(
        self,
    ) -> tuple[bool, Path | None, Path | None, str, str]:
        """校验表单内容并返回标准化后的字段。"""
        source_text = self.source_path_edit.text().strip()
        target_text = self.target_path_edit.text().strip()
        version_name = self.version_name_edit.text().strip()
        comment = self.comment_edit.toPlainText().strip()

        if not source_text:
            QMessageBox.warning(
                self,
                "缺少本地路径",
                "请选择或输入需要提交的本地文件或文件夹路径。",
            )
            self.source_path_edit.setFocus()
            return False, None, None, "", ""

        if not target_text:
            QMessageBox.warning(
                self,
                "缺少目标路径",
                "请选择或输入 OneDrive 目标路径。",
            )
            self.target_path_edit.setFocus()
            return False, None, None, "", ""

        if not version_name:
            QMessageBox.warning(
                self,
                "缺少版本名称",
                "必须填写版本文件夹名称。",
            )
            self.version_name_edit.setFocus()
            return False, None, None, "", ""

        if not comment:
            QMessageBox.warning(
                self,
                "缺少修改注释",
                "必须填写修改注释。",
            )
            self.comment_edit.setFocus()
            return False, None, None, "", ""

        version_name_valid, version_name_error = validate_version_name(
            version_name
        )

        if not version_name_valid:
            QMessageBox.warning(
                self,
                "版本名称无效",
                version_name_error,
            )
            self.version_name_edit.setFocus()
            return False, None, None, "", ""

        source_path = Path(
            os.path.expandvars(source_text)
        ).expanduser()

        target_path = Path(
            os.path.expandvars(target_text)
        ).expanduser()

        if not source_path.exists():
            QMessageBox.warning(
                self,
                "本地路径不存在",
                f"以下本地路径不存在：\n\n{source_path}",
            )
            self.source_path_edit.setFocus()
            return False, None, None, "", ""

        if not source_path.is_file() and not source_path.is_dir():
            QMessageBox.warning(
                self,
                "不支持的来源类型",
                "本地来源必须是普通文件或文件夹。",
            )
            return False, None, None, "", ""

        if not target_path.exists():
            answer = QMessageBox.question(
                self,
                "目标路径不存在",
                f"以下目标路径不存在：\n\n{target_path}\n\n"
                "是否现在创建该目录？",
                QMessageBox.StandardButton.Yes
                | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes,
            )

            if answer != QMessageBox.StandardButton.Yes:
                return False, None, None, "", ""

            try:
                target_path.mkdir(parents=True, exist_ok=True)
            except Exception as exc:
                QMessageBox.critical(
                    self,
                    "创建目录失败",
                    f"无法创建目标目录：\n\n{target_path}\n\n"
                    f"原因：{exc}",
                )
                return False, None, None, "", ""

        if not target_path.is_dir():
            QMessageBox.warning(
                self,
                "目标路径无效",
                "OneDrive 目标路径必须是文件夹。",
            )
            self.target_path_edit.setFocus()
            return False, None, None, "", ""

        # 防止将目标目录放在源目录内部，从而在复制时递归复制自身
        try:
            resolved_source = source_path.resolve()
            resolved_target = target_path.resolve()

            if source_path.is_dir() and resolved_target.is_relative_to(
                resolved_source
            ):
                QMessageBox.warning(
                    self,
                    "路径冲突",
                    "OneDrive 目标目录不能位于待提交的源文件夹内部，"
                    "否则会导致递归复制。",
                )
                return False, None, None, "", ""
        except (OSError, RuntimeError):
            pass

        return (
            True,
            source_path,
            target_path,
            version_name,
            comment,
        )

    def submit_version(self) -> None:
        """执行完整的版本提交过程。"""
        (
            valid,
            source_path,
            target_path,
            version_name,
            comment,
        ) = self.validate_form()

        if not valid or source_path is None or target_path is None:
            return

        version_directory = target_path / version_name
        version_existed = version_directory.exists()

        if version_existed:
            answer = QMessageBox.question(
                self,
                "版本已存在",
                f"版本文件夹已经存在：\n\n{version_directory}\n\n"
                "是否覆盖？覆盖后原文件夹内容将被替换。",
                QMessageBox.StandardButton.Yes
                | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )

            if answer != QMessageBox.StandardButton.Yes:
                return

        self.set_submission_controls_enabled(False)
        self.status_label.setText("正在复制文件并写入版本记录……")
        QApplication.processEvents()

        temporary_version_directory: Path | None = None
        backup_version_directory: Path | None = None

        history_directory = target_path / HISTORY_FOLDER_NAME
        history_json_path = history_directory / HISTORY_JSON_NAME
        version_log_path = target_path / VERSION_LOG_NAME

        history_json_existed = history_json_path.exists()
        version_log_existed = version_log_path.exists()

        original_history_json: bytes | None = None
        original_version_log: bytes | None = None

        try:
            # 在正式修改之前保存日志文件原内容，便于异常时回滚
            if history_json_existed:
                original_history_json = history_json_path.read_bytes()

            if version_log_existed:
                original_version_log = version_log_path.read_bytes()

            existing_records = load_history_records(target_path)

            now = datetime.now()
            submitted_at = now.strftime("%Y-%m-%d %H:%M:%S")
            submitted_at_minute = now.strftime("%Y-%m-%d %H:%M")

            source_type = "folder" if source_path.is_dir() else "file"

            record: dict[str, Any] = {
                "id": uuid.uuid4().hex,
                "version": version_name,
                "submitted_at": submitted_at,
                "submitted_at_minute": submitted_at_minute,
                "source": str(source_path),
                "source_type": source_type,
                "comment": comment,
                "comment_summary": build_comment_summary(comment),
                "destination": str(version_directory),
            }

            # 如果是覆盖同名版本，历史中移除旧的同名记录，
            # 再将本次新记录放到第一行
            filtered_records = [
                item
                for item in existing_records
                if str(item.get("version", "")) != version_name
            ]
            updated_records = [record] + filtered_records

            # 先在目标目录下创建临时版本文件夹，
            # 复制成功后再替换为正式版本文件夹
            temporary_version_directory = target_path / (
                f".{version_name}.{uuid.uuid4().hex}.tmp"
            )
            temporary_version_directory.mkdir(
                parents=False,
                exist_ok=False,
            )

            source_destination = get_safe_source_destination(
                temporary_version_directory,
                source_path,
            )

            if source_path.is_file():
                # copy2 可保留文件修改时间等元数据
                shutil.copy2(source_path, source_destination)
            else:
                # 按要求使用 copytree 递归复制整个文件夹
                shutil.copytree(
                    source_path,
                    source_destination,
                    copy_function=shutil.copy2,
                )

            # 在临时版本文件夹内生成修改说明
            change_note_path = (
                temporary_version_directory / CHANGE_NOTE_NAME
            )
            change_note_path.write_text(
                build_change_note(record),
                encoding="utf-8",
            )

            # 覆盖时先把旧版本目录改名备份，
            # 所有操作成功后再删除备份
            if version_existed:
                backup_version_directory = target_path / (
                    f".{version_name}.{uuid.uuid4().hex}.backup"
                )
                version_directory.rename(
                    backup_version_directory
                )

            # 将临时目录改名为正式版本目录
            temporary_version_directory.rename(
                version_directory
            )
            temporary_version_directory = None

            # 创建并隐藏历史目录
            history_directory.mkdir(
                parents=True,
                exist_ok=True,
            )
            set_hidden_attribute(history_directory)

            # 原子写入 JSON 和 Markdown 日志
            atomic_write_text(
                history_json_path,
                build_history_json(updated_records),
            )
            atomic_write_text(
                version_log_path,
                build_version_log(updated_records),
            )

            # 所有操作完成后删除旧版本备份
            if (
                backup_version_directory is not None
                and backup_version_directory.exists()
            ):
                remove_path(backup_version_directory)
                backup_version_directory = None

            self.current_history = updated_records
            self.populate_history_table(updated_records)

            self.status_label.setText(
                f"提交成功：{version_name}"
            )

            QMessageBox.information(
                self,
                "提交成功",
                f"✅ 已提交到 OneDrive：{version_name}",
            )

            # 提交完成后保留路径，仅清空版本名和注释，
            # 方便继续提交下一个版本
            self.version_name_edit.clear()
            self.comment_edit.clear()

        except Exception as exc:
            # 删除尚未完成的临时目录
            if (
                temporary_version_directory is not None
                and temporary_version_directory.exists()
            ):
                try:
                    remove_path(temporary_version_directory)
                except Exception:
                    pass

            # 如果新版本目录已经生成，则先删除新版本
            if version_directory.exists():
                try:
                    remove_path(version_directory)
                except Exception:
                    pass

            # 恢复被备份的旧版本目录
            if (
                backup_version_directory is not None
                and backup_version_directory.exists()
            ):
                try:
                    backup_version_directory.rename(
                        version_directory
                    )
                except Exception:
                    pass

            # 恢复提交前的日志文件
            restore_file(
                history_json_path,
                history_json_existed,
                original_history_json,
            )
            restore_file(
                version_log_path,
                version_log_existed,
                original_version_log,
            )

            self.status_label.setText("提交失败")

            QMessageBox.critical(
                self,
                "提交失败",
                "提交过程中发生错误，程序已尽可能恢复原有文件。\n\n"
                f"错误原因：{exc}",
            )

        finally:
            self.set_submission_controls_enabled(True)
            self.update_submit_button_state()

    def set_submission_controls_enabled(self, enabled: bool) -> None:
        """提交过程中暂时禁用可能改变路径的控件。"""
        self.source_path_edit.setEnabled(enabled)
        self.target_path_edit.setEnabled(enabled)
        self.version_name_edit.setEnabled(enabled)
        self.comment_edit.setEnabled(enabled)
        self.browse_source_file_button.setEnabled(enabled)
        self.browse_source_folder_button.setEnabled(enabled)
        self.browse_target_button.setEnabled(enabled)
        self.refresh_history_button.setEnabled(enabled)
        self.open_target_button.setEnabled(enabled)

        if not enabled:
            self.submit_button.setEnabled(False)

    def load_history_for_current_target(
        self,
        show_error: bool,
    ) -> None:
        """读取当前目标目录中的历史 JSON 并更新表格。"""
        target_text = self.target_path_edit.text().strip()

        if not target_text:
            self.current_history = []
            self.populate_history_table([])
            self.status_label.setText("尚未选择目标目录")
            return

        target_path = Path(
            os.path.expandvars(target_text)
        ).expanduser()

        if not target_path.exists() or not target_path.is_dir():
            self.current_history = []
            self.populate_history_table([])
            self.status_label.setText("目标目录不存在")
            return

        try:
            records = load_history_records(target_path)
            self.current_history = records
            self.populate_history_table(records)

            if records:
                self.status_label.setText(
                    f"已加载 {len(records)} 条历史记录"
                )
            else:
                self.status_label.setText(
                    "当前目标目录暂无提交记录"
                )

        except Exception as exc:
            self.current_history = []
            self.populate_history_table([])
            self.status_label.setText("历史记录加载失败")

            if show_error:
                QMessageBox.warning(
                    self,
                    "读取历史失败",
                    f"无法读取当前目标目录的历史记录。\n\n{exc}",
                )

    def populate_history_table(
        self,
        records: list[dict[str, Any]],
    ) -> None:
        """将历史记录显示在表格中。"""
        self.history_table.setRowCount(0)

        for row_index, record in enumerate(records):
            self.history_table.insertRow(row_index)

            version = str(record.get("version", ""))
            submitted_at = str(
                record.get(
                    "submitted_at_minute",
                    record.get("submitted_at", ""),
                )
            )
            source = str(record.get("source", ""))
            summary = str(
                record.get(
                    "comment_summary",
                    build_comment_summary(
                        str(record.get("comment", ""))
                    ),
                )
            )

            values = [
                version,
                submitted_at,
                source,
                summary,
            ]

            for column_index, value in enumerate(values):
                item = QTableWidgetItem(value)
                item.setToolTip(value)

                if column_index in (0, 1):
                    item.setTextAlignment(
                        Qt.AlignmentFlag.AlignCenter
                        | Qt.AlignmentFlag.AlignVCenter
                    )

                self.history_table.setItem(
                    row_index,
                    column_index,
                    item,
                )

        self.history_table.resizeRowsToContents()

    def open_target_directory(self) -> None:
        """使用 Windows 资源管理器打开当前目标目录。"""
        target_text = self.target_path_edit.text().strip()

        if not target_text:
            QMessageBox.warning(
                self,
                "未选择目录",
                "请先选择 OneDrive 目标路径。",
            )
            return

        target_path = Path(
            os.path.expandvars(target_text)
        ).expanduser()

        if not target_path.exists() or not target_path.is_dir():
            QMessageBox.warning(
                self,
                "目录不存在",
                f"目标目录不存在：\n\n{target_path}",
            )
            return

        try:
            os.startfile(str(target_path))
        except Exception as exc:
            QMessageBox.critical(
                self,
                "打开失败",
                f"无法打开目标目录：\n\n{exc}",
            )

    def open_selected_version_directory(
        self,
        row: int,
        column: int,
    ) -> None:
        """双击历史记录时打开相应版本文件夹。"""
        del column

        version_item = self.history_table.item(row, 0)
        if version_item is None:
            return

        target_text = self.target_path_edit.text().strip()
        if not target_text:
            return

        target_path = Path(
            os.path.expandvars(target_text)
        ).expanduser()

        version_directory = target_path / version_item.text()

        if not version_directory.exists():
            QMessageBox.warning(
                self,
                "版本目录不存在",
                f"未找到版本目录：\n\n{version_directory}",
            )
            return

        try:
            os.startfile(str(version_directory))
        except Exception as exc:
            QMessageBox.critical(
                self,
                "打开失败",
                f"无法打开版本目录：\n\n{exc}",
            )

    def closeEvent(self, event: QCloseEvent) -> None:
        """关闭窗口。"""
        event.accept()


def install_exception_hook() -> None:
    """
    安装全局异常处理器。

    避免未捕获异常只输出到控制台，
    在无控制台打包模式下也能看到友好错误信息。
    """
    original_hook = sys.excepthook

    def exception_hook(
        exception_type: type[BaseException],
        exception_value: BaseException,
        traceback_object: Any,
    ) -> None:
        error_message = (
            "程序发生未处理的异常：\n\n"
            f"{exception_type.__name__}: {exception_value}"
        )

        try:
            QMessageBox.critical(
                None,
                "程序错误",
                error_message,
            )
        except Exception:
            pass

        original_hook(
            exception_type,
            exception_value,
            traceback_object,
        )

    sys.excepthook = exception_hook


def main() -> int:
    """程序入口。"""
    app = QApplication(sys.argv)
    app.setApplicationName("文件版本提交器")
    app.setOrganizationName("LocalTools")

    # 设置默认字体，确保中文显示效果
    default_font = QFont("Microsoft YaHei UI", 10)
    app.setFont(default_font)

    install_exception_hook()

    window = FileVersionSubmitter()
    window.show()

    return app.exec()


if __name__ == "__main__":
    sys.exit(main())