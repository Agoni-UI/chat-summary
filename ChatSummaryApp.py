# -*- coding: utf-8 -*-
"""
聊天记录总结 —— QQ 群导出 Excel → Word 报告（桌面版）

· 拖入聊天记录 xlsx（4 个工作表：聊天记录 / 统计信息 / 发送者统计 / 资源列表）
· 自动统计消息量、类型分布、时段与星期分布、Top 成员、关键词、高频词、资源类型与体积
· 一键生成六章 Word 报告，可直接打开或定位文件

打包（onedir，启动快）：
    pyinstaller --noconfirm --clean --windowed --onedir ^
        --name 聊天记录总结 ^
        --collect-submodules openpyxl --collect-submodules docx ^
        --hidden-import lxml._elementpath --hidden-import lxml.etree ^
        --icon logo.ico ChatSummaryApp.py

命令行：
    ChatSummaryApp.exe                         图形界面
    ChatSummaryApp.exe "群聊.xlsx"             界面打开并预填文件
    ChatSummaryApp.exe --selftest in.xlsx out.docx   无界面自检
"""

from __future__ import annotations

import os
import sys
import traceback
from datetime import datetime

from PyQt5.QtCore import QThread, Qt, QUrl, pyqtSignal
from PyQt5.QtGui import QDesktopServices, QFont, QIcon
from PyQt5.QtWidgets import (
    QApplication,
    QCheckBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

import chat_core

APP_TITLE = "聊天记录总结"
APP_VERSION = "1.1.0"
EXCEL_SUFFIXES = (".xlsx", ".xlsm")

STYLE = """
* { font-family: "Microsoft YaHei UI", "微软雅黑"; }
QMainWindow, #root { background: #F5F7FB; }
#card { background: #FFFFFF; border: 1px solid #E3E9F4; border-radius: 12px; }
#title { font-size: 20px; font-weight: 700; color: #16233D; }
#subtitle { font-size: 12px; color: #7A869C; }
#fieldLabel { font-size: 12px; color: #5A6478; }
QLineEdit, QSpinBox {
    background: #F7F9FD; border: 1px solid #DDE4F0; border-radius: 8px;
    padding: 7px 10px; font-size: 12px; color: #1D2A44; selection-background-color: #2F6FED;
}
QLineEdit:focus, QSpinBox:focus { border: 1px solid #2F6FED; background: #FFFFFF; }
QPushButton {
    background: #FFFFFF; border: 1px solid #D6DEEE; border-radius: 8px;
    padding: 8px 16px; font-size: 12px; color: #2A3550;
}
QPushButton:hover { border-color: #2F6FED; color: #2F6FED; }
QPushButton:disabled { color: #A9B3C6; border-color: #E6EBF5; }
#primary {
    background: #2F6FED; border: none; color: #FFFFFF; font-weight: 600; font-size: 13px;
    padding: 10px 26px; border-radius: 9px;
}
#primary:hover { background: #255FD4; }
#primary:disabled { background: #B9C8E8; }
#dropZone {
    border: 2px dashed #C9D5EA; border-radius: 12px; background: #FBFCFF;
}
#dropZone[dragging="true"] { border-color: #2F6FED; background: #F2F6FF; }
#dropTitle { font-size: 14px; font-weight: 600; color: #2B3852; }
#dropHint { font-size: 12px; color: #8592A8; }
#status { font-size: 12px; color: #5A6478; }
QProgressBar {
    border: none; border-radius: 4px; background: #E9EEF8; height: 8px; text-align: center;
}
QProgressBar::chunk { border-radius: 4px; background: #2F6FED; }
QPlainTextEdit {
    background: #FBFCFE; border: 1px solid #E6ECF6; border-radius: 8px;
    font-family: Consolas, "Microsoft YaHei UI"; font-size: 11px; color: #4C5870;
    padding: 8px;
}
QCheckBox { font-size: 12px; color: #5A6478; }
"""


class Worker(QThread):
    """后台跑统计，避免 8 万行解析卡界面。"""

    progressed = pyqtSignal(int, str)
    finished_ok = pyqtSignal(str, dict)
    failed = pyqtSignal(str)

    def __init__(self, src, out, title, top_n):
        super().__init__()
        self.src, self.out, self.title, self.top_n = src, out, title, top_n

    def run(self):
        try:
            stats = chat_core.analyze(
                self.src, top_n=self.top_n,
                progress=lambda p, m: self.progressed.emit(int(p), m),
            )
            chat_core.build_doc(
                stats, self.title, self.out, top_n=self.top_n,
                progress=lambda p, m: self.progressed.emit(int(p), m),
            )
            self.finished_ok.emit(self.out, {
                "total": stats["total"],
                "days": stats["days"],
                "senders": stats["active_senders"],
                "resources": stats["res_total"],
            })
        except Exception:
            self.failed.emit(traceback.format_exc())


class DropZone(QFrame):
    dropped = pyqtSignal(str)
    clicked = pyqtSignal()

    def __init__(self):
        super().__init__()
        self.setObjectName("dropZone")
        self.setAcceptDrops(True)
        self.setMinimumHeight(128)
        self.setCursor(Qt.PointingHandCursor)
        lay = QVBoxLayout(self)
        lay.setSpacing(6)
        lay.setContentsMargins(20, 18, 20, 18)
        self.icon = QLabel("📄")
        self.icon.setAlignment(Qt.AlignCenter)
        self.icon.setStyleSheet("font-size: 26px;")
        self.title = QLabel("把 QQ 群导出的 xlsx 拖到这里")
        self.title.setObjectName("dropTitle")
        self.title.setAlignment(Qt.AlignCenter)
        self.hint = QLabel("也可以点击选择文件　·　需包含「聊天记录 / 发送者统计 / 资源列表」工作表")
        self.hint.setObjectName("dropHint")
        self.hint.setAlignment(Qt.AlignCenter)
        for w in (self.icon, self.title, self.hint):
            lay.addWidget(w)

    def _valid(self, url):
        return url.isLocalFile() and url.toLocalFile().lower().endswith(EXCEL_SUFFIXES)

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls() and any(self._valid(u) for u in e.mimeData().urls()):
            e.acceptProposedAction()
            self.setProperty("dragging", True)
            self.style().unpolish(self)
            self.style().polish(self)

    def dragLeaveEvent(self, e):
        self.setProperty("dragging", False)
        self.style().unpolish(self)
        self.style().polish(self)

    def dropEvent(self, e):
        self.setProperty("dragging", False)
        self.style().unpolish(self)
        self.style().polish(self)
        for u in e.mimeData().urls():
            if self._valid(u):
                self.dropped.emit(u.toLocalFile())
                break

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            self.clicked.emit()


class MainWindow(QMainWindow):
    def __init__(self, preset=None):
        super().__init__()
        self.worker = None
        self.last_output = ""
        self.setWindowTitle(f"{APP_TITLE} v{APP_VERSION} · 群聊天记录 → Word 报告")
        self.resize(820, 700)
        self.setMinimumSize(760, 640)
        icon_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo.ico")
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))
        self._build_ui()
        self.setAcceptDrops(True)
        if preset:
            self.set_input(preset)

    # ---------------- UI ----------------
    def _build_ui(self):
        root = QWidget()
        root.setObjectName("root")
        self.setCentralWidget(root)
        outer = QVBoxLayout(root)
        outer.setContentsMargins(22, 20, 22, 18)
        outer.setSpacing(14)

        head = QHBoxLayout()
        col = QVBoxLayout()
        col.setSpacing(2)
        t = QLabel("聊天记录总结")
        t.setObjectName("title")
        s = QLabel("QQ 群导出 Excel → 统计 → Word 报告，全程本地处理")
        s.setObjectName("subtitle")
        col.addWidget(t)
        col.addWidget(s)
        head.addLayout(col)
        head.addStretch(1)
        badge = QLabel("本地运行")
        badge.setStyleSheet(
            "background:#EAF1FF;color:#2F6FED;border-radius:9px;padding:4px 10px;font-size:11px;"
        )
        head.addWidget(badge, 0, Qt.AlignTop)
        outer.addLayout(head)

        card = QFrame()
        card.setObjectName("card")
        cv = QVBoxLayout(card)
        cv.setContentsMargins(18, 16, 18, 16)
        cv.setSpacing(12)

        self.drop = DropZone()
        self.drop.dropped.connect(self.set_input)
        self.drop.clicked.connect(self.pick_input)
        cv.addWidget(self.drop)

        grid = QGridLayout()
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(9)

        grid.addWidget(self._label("输入文件"), 0, 0)
        self.in_edit = QLineEdit()
        self.in_edit.setPlaceholderText("拖入或选择 xlsx")
        self.in_edit.setReadOnly(True)
        grid.addWidget(self.in_edit, 0, 1)
        btn_in = QPushButton("选择")
        btn_in.clicked.connect(self.pick_input)
        grid.addWidget(btn_in, 0, 2)

        grid.addWidget(self._label("群名称"), 1, 0)
        self.title_edit = QLineEdit()
        self.title_edit.setPlaceholderText("留空则取文件名")
        grid.addWidget(self.title_edit, 1, 1)
        self.top_spin = QSpinBox()
        self.top_spin.setRange(5, 50)
        self.top_spin.setValue(20)
        self.top_spin.setPrefix("Top ")
        self.top_spin.setToolTip("排行榜与词表取前多少名")
        grid.addWidget(self.top_spin, 1, 2)

        grid.addWidget(self._label("输出文件"), 2, 0)
        self.out_edit = QLineEdit()
        self.out_edit.setPlaceholderText("默认与 Excel 同目录，文件名加“_总结.docx”")
        grid.addWidget(self.out_edit, 2, 1)
        btn_out = QPushButton("另存为")
        btn_out.clicked.connect(self.pick_output)
        grid.addWidget(btn_out, 2, 2)

        grid.setColumnStretch(1, 1)
        cv.addLayout(grid)

        row = QHBoxLayout()
        self.auto_open = QCheckBox("完成后自动打开报告")
        self.auto_open.setChecked(True)
        row.addWidget(self.auto_open)
        row.addStretch(1)
        self.btn_run = QPushButton("开始生成")
        self.btn_run.setObjectName("primary")
        self.btn_run.clicked.connect(self.start)
        row.addWidget(self.btn_run)
        cv.addLayout(row)

        self.bar = QProgressBar()
        self.bar.setRange(0, 100)
        self.bar.setValue(0)
        self.bar.setTextVisible(False)
        cv.addWidget(self.bar)

        self.status = QLabel("等待文件…")
        self.status.setObjectName("status")
        cv.addWidget(self.status)

        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setFixedHeight(112)
        self.log.setPlaceholderText("运行日志")
        cv.addWidget(self.log)

        outer.addWidget(card)
        outer.addStretch(1)

        foot = QHBoxLayout()
        self.btn_open = QPushButton("打开报告")
        self.btn_open.clicked.connect(self.open_report)
        self.btn_open.setEnabled(False)
        self.btn_folder = QPushButton("打开所在文件夹")
        self.btn_folder.clicked.connect(self.open_folder)
        self.btn_folder.setEnabled(False)
        foot.addWidget(self.btn_open)
        foot.addWidget(self.btn_folder)
        foot.addStretch(1)
        tip = QLabel(f"v{APP_VERSION}　·　依赖：openpyxl、python-docx")
        tip.setObjectName("subtitle")
        foot.addWidget(tip)
        outer.addLayout(foot)

    def _label(self, text):
        lb = QLabel(text)
        lb.setObjectName("fieldLabel")
        return lb

    # ---------------- 行为 ----------------
    def set_input(self, path):
        path = os.path.abspath(path)
        if not path.lower().endswith(EXCEL_SUFFIXES):
            self.warn("请选择 .xlsx / .xlsm 文件。")
            return
        self.in_edit.setText(path)
        base = os.path.splitext(os.path.basename(path))[0]
        if not self.title_edit.text().strip():
            self.title_edit.setText(base.split("_")[0])
        self.out_edit.setText(os.path.join(os.path.dirname(path), f"{base}_总结.docx"))
        self.status.setText(f"已选择：{os.path.basename(path)}")
        self.log_line(f"输入：{path}")
        self.btn_run.setEnabled(True)

    def pick_input(self):
        path, _ = QFileDialog.getOpenFileName(self, "选择聊天记录 Excel", "", "Excel 文件 (*.xlsx *.xlsm)")
        if path:
            self.set_input(path)

    def pick_output(self):
        start = self.out_edit.text() or os.path.join(os.path.expanduser("~"), "聊天记录总结.docx")
        path, _ = QFileDialog.getSaveFileName(self, "保存报告", start, "Word 文档 (*.docx)")
        if path:
            if not path.lower().endswith(".docx"):
                path += ".docx"
            self.out_edit.setText(path)

    def start(self):
        src = self.in_edit.text().strip()
        if not src or not os.path.exists(src):
            self.warn("请先选择一个存在的 Excel 文件。")
            return
        out = self.out_edit.text().strip() or os.path.splitext(src)[0] + "_总结.docx"
        if not out.lower().endswith(".docx"):
            out += ".docx"
        os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
        title = self.title_edit.text().strip() or os.path.splitext(os.path.basename(src))[0]

        self.btn_run.setEnabled(False)
        self.btn_run.setText("生成中…")
        self.btn_open.setEnabled(False)
        self.btn_folder.setEnabled(False)
        self.bar.setValue(0)
        self.status.setText("正在读取 Excel …")
        self.log_line(f"开始生成：{datetime.now():%H:%M:%S}")

        self.worker = Worker(src, out, title, self.top_spin.value())
        self.worker.progressed.connect(self.on_progress)
        self.worker.finished_ok.connect(self.on_done)
        self.worker.failed.connect(self.on_fail)
        self.worker.finished.connect(self.reset_button)
        self.worker.start()

    def reset_button(self):
        self.btn_run.setEnabled(True)
        self.btn_run.setText("开始生成")

    def on_progress(self, pct, msg):
        self.bar.setValue(max(0, min(100, pct)))
        self.status.setText(msg)
        if msg.endswith("…"):
            self.log_line(msg)

    def on_done(self, out, info):
        self.last_output = out
        self.bar.setValue(100)
        self.status.setText(
            f"完成：{info['total']:,} 条消息 / {info['days']} 天 / "
            f"{info['senders']:,} 位成员 / {info['resources']:,} 个资源"
        )
        self.log_line(f"已生成：{out}")
        self.btn_open.setEnabled(True)
        self.btn_folder.setEnabled(True)
        if self.auto_open.isChecked():
            QDesktopServices.openUrl(QUrl.fromLocalFile(out))

    def on_fail(self, detail):
        self.bar.setValue(0)
        self.status.setText("生成失败，详见日志")
        self.log_line(detail)
        self.warn("生成失败：\n\n" + detail.strip().splitlines()[-1])

    def open_report(self):
        if self.last_output and os.path.exists(self.last_output):
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.last_output))

    def open_folder(self):
        if self.last_output:
            QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(self.last_output)))

    def log_line(self, text):
        self.log.appendPlainText(text)

    def warn(self, text):
        QMessageBox.warning(self, APP_TITLE, text)

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for u in e.mimeData().urls():
            if u.isLocalFile() and u.toLocalFile().lower().endswith(EXCEL_SUFFIXES):
                self.set_input(u.toLocalFile())
                break


def run_selftest(src, out):
    """无界面自检：跑完整流程，用退出码报告结果，便于打包后验证。"""
    src, out = os.path.abspath(src), os.path.abspath(out)
    log_path = os.path.join(os.path.dirname(out), "selftest.log")

    def write_log(text):
        for target in (log_path, os.path.join(os.path.expanduser("~"), "聊天记录总结_selftest.log")):
            try:
                os.makedirs(os.path.dirname(target), exist_ok=True)
                with open(target, "w", encoding="utf-8") as f:
                    f.write(text)
                return target
            except OSError:
                continue
        return ""

    if not os.path.exists(src):
        write_log(f"FAIL 输入文件不存在：{src}\n")
        return 3
    try:
        os.makedirs(os.path.dirname(out), exist_ok=True)
        stats = chat_core.analyze(src, top_n=20)
        chat_core.build_doc(stats, os.path.splitext(os.path.basename(src))[0], out, top_n=20)
        write_log(
            f"OK total={stats['total']} days={stats['days']} "
            f"senders={stats['active_senders']} resources={stats['res_total']}\nout={out}\n"
        )
        return 0
    except Exception:
        write_log(traceback.format_exc())
        return 1


def main():
    # 兼容「拖到 exe 图标」和手动粘贴路径时带上引号的情况
    argv = [a.strip().strip('"').strip("'") for a in sys.argv[1:] if a.strip()]
    mode = argv[0].lower() if argv else ""

    # 无界面模式：不创建 QApplication，方便计划任务在后台静默跑
    if mode in ("--scan", "-scan"):
        import auto_task

        cfg = next((a for a in argv[1:] if a.lower().endswith(".json")), None)
        try:
            done, failed, skipped = auto_task.scan(cfg, force="--force" in argv)
        except Exception:
            auto_task.log_line(
                auto_task.load_config(cfg)["日志"],
                "扫描异常：\n" + traceback.format_exc(),
            )
            return 1
        return 0 if not failed else 1

    if mode in ("--auto", "-auto"):
        if len(argv) < 2:
            return 2
        import auto_task

        try:
            auto_task.summarize_one(argv[1], argv[2] if len(argv) > 2 else None)
            return 0
        except Exception:
            auto_task.log_line(
                auto_task.load_config(None)["日志"],
                f"单文件失败：{argv[1]}\n" + traceback.format_exc(),
            )
            return 1

    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv)
    app.setApplicationName(f"{APP_TITLE} v{APP_VERSION}")
    app.setFont(QFont("Microsoft YaHei UI", 9))
    app.setStyleSheet(STYLE)

    try:
        if argv and argv[0].lower() in ("--selftest", "-selftest"):
            if len(argv) < 3:
                QMessageBox.warning(
                    APP_TITLE,
                    "自检用法：\n\n聊天记录总结.exe --selftest \"输入.xlsx\" \"输出.docx\"",
                )
                return 2
            return run_selftest(argv[1], argv[2])

        preset = argv[0] if argv and os.path.exists(argv[0]) else None
        win = MainWindow(preset=preset)
        win.show()
        if argv and not preset:
            win.status.setText("参数不是有效的 xlsx 路径，请重新拖入文件。")
        return app.exec_()
    except Exception:
        detail = traceback.format_exc()
        try:
            log_path = os.path.join(os.path.expanduser("~"), "聊天记录总结_错误.log")
            with open(log_path, "w", encoding="utf-8") as f:
                f.write(detail)
        except OSError:
            log_path = "（日志写入失败）"
        QMessageBox.critical(
            APP_TITLE,
            "程序遇到未处理的错误：\n\n" + detail.strip().splitlines()[-1] + f"\n\n详细日志：{log_path}",
        )
        return 1


if __name__ == "__main__":
    sys.exit(main())
