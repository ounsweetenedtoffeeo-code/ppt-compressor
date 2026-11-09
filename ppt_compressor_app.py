"""Glass-inspired Windows interface for the PPT compressor.

The processing engine lives in ppt_image_compressor.py. Run this file to open
the desktop application; no command-line arguments are needed for normal use.
"""

from __future__ import annotations

import argparse
from pathlib import Path
import subprocess
import sys

from PySide6.QtCore import Property, QEasingCurve, QPointF, QRect, QRectF, QSize, Qt, QPropertyAnimation, QThread, QObject, Signal, QTimer, QUrl
from PySide6.QtGui import QColor, QDesktopServices, QFont, QIcon, QImage, QLinearGradient, QPainter, QPalette, QPen, QPixmap, QRadialGradient
from PySide6.QtWidgets import (
    QAbstractSpinBox, QApplication, QCheckBox, QDoubleSpinBox, QFileDialog, QFrame,
    QGridLayout, QHBoxLayout, QLabel, QLineEdit, QMainWindow,
    QMessageBox, QProgressBar, QPushButton, QScrollArea, QSizePolicy, QStackedWidget, QToolTip,
    QVBoxLayout, QWidget,
)

from ppt_image_compressor import IMAGE_MODES, MODE_NOTES, MODES, NATIVE_MODES, VIDEO_SETTINGS, compress, default_output, mb
from glass_theme import GlassRoot, GlassCard, STYLE as GLASS_STYLE, app_icon, line_icon, decorate_button, message_box
from number_controls import DoubleSpinBox


def asset_path(name: str) -> Path:
    return Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)) / name


def label(text: str, name: str = "", wrap: bool = False) -> QLabel:
    item = QLabel(text)
    if name:
        item.setObjectName(name)
    item.setWordWrap(wrap)
    return item


def help_body(text: str) -> QLabel:
    item = label(text, "helpBody", True)
    item.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
    return item


def button(text: str, kind: str = "secondary") -> QPushButton:
    item = QPushButton(text)
    item.setObjectName(f"{kind}Button")
    item.setCursor(Qt.CursorShape.PointingHandCursor)
    item.setMinimumHeight(42)
    icon_name = "folder" if any(word in text for word in ("位置", "文件夹", "文件")) else \
        "image" if "图片" in text else "help" if "说明" in text else "compress" if "压缩" in text else "right"
    if "打开 PPT" in text:
        icon_name = "deck"
    decorate_button(item, icon_name, "#ffffff" if kind in ("primary", "hero") else "#5274a9")
    return item


def card() -> tuple[QFrame, QVBoxLayout]:
    item = GlassCard(radius=23, tint=98)
    item.setObjectName("glassCard")
    layout = QVBoxLayout(item)
    layout.setContentsMargins(24, 21, 24, 22)
    layout.setSpacing(12)
    return item, layout


def feature_icon(name: str) -> QPixmap:
    pixmap=QPixmap(110,110);pixmap.fill(Qt.GlobalColor.transparent)
    painter=QPainter(pixmap);painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    gradient=QLinearGradient(0,0,110,110)
    gradient.setColorAt(0,QColor(250,255,255,245));gradient.setColorAt(1,QColor(191,218,255,160))
    painter.setBrush(gradient);painter.setPen(QPen(QColor(255,255,255,230),2))
    painter.drawRoundedRect(QRectF(4,4,102,102),28,28)
    painter.drawPixmap(24,24,62,62,line_icon(name,"#5681cd").pixmap(QSize(62,62)))
    painter.end();pixmap.setDevicePixelRatio(2)
    return pixmap


def section_heading(number: str, title: str, caption: str = "") -> QWidget:
    row = QWidget()
    layout = QHBoxLayout(row)
    layout.setContentsMargins(0, 0, 0, 0)
    layout.setSpacing(10)
    number_label = label(number, "numberPill")
    number_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
    number_label.setFixedSize(28, 28)
    layout.addWidget(number_label)
    layout.addWidget(label(title, "sectionTitle"))
    if caption:
        hint = label(caption, "mutedText")
        layout.addWidget(hint)
    layout.addStretch(1)
    return row


class Wallpaper(GlassRoot):
    """Cached glass backdrop shared with the watermark tool."""



class HeroCard(GlassCard):
    def __init__(self, on_native, on_image):
        super().__init__(radius=27, tint=86)
        self.setMinimumHeight(218)
        outer = QHBoxLayout(self)
        outer.setContentsMargins(30, 24, 24, 25)
        outer.setSpacing(15)
        layout = QVBoxLayout()
        layout.setSpacing(8)
        eyebrow = label("PPT · PPTX   /   在本机完成", "heroEyebrow")
        title = label("更轻巧的演示文件。", "heroTitle")
        subtitle = label("保留可编辑内容，或制作适合分享的图片 PPT。", "heroSubtitle", True)
        layout.addWidget(eyebrow);layout.addWidget(title);layout.addWidget(subtitle)
        layout.addSpacing(8)
        row = QHBoxLayout()
        start = button("压缩源文件", "hero")
        start.clicked.connect(on_native)
        image = button("制作图片 PPT", "heroOutline")
        image.clicked.connect(on_image)
        row.addWidget(start)
        row.addWidget(image)
        row.addStretch(1)
        layout.addLayout(row)
        outer.addLayout(layout, 1)
        self.artwork = QLabel()
        self.artwork.setPixmap(QPixmap(str(asset_path("assets/compressor.png"))).scaled(182,182,
            Qt.AspectRatioMode.KeepAspectRatio,Qt.TransformationMode.SmoothTransformation))
        self.artwork.setFixedSize(188,188)
        self.artwork.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.artwork.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        outer.addWidget(self.artwork)

    def paintEvent(self, event) -> None:
        super().paintEvent(event)


class NavButton(QPushButton):
    def __init__(self, symbol: str, text: str):
        super().__init__(text)
        self.symbol = symbol
        self.icon_name={"概览":"home","源文件压缩":"compress","图片 PPT":"image", "处理结果":"check", "使用说明":"help"}.get(text,"deck")
        self._hover = 0.0
        self.selected = False
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFixedHeight(49)
        self.setFlat(True)
        self.animation = QPropertyAnimation(self, b"hoverProgress", self)
        self.animation.setDuration(180)
        self.animation.setEasingCurve(QEasingCurve.Type.OutCubic)

    def get_hover(self) -> float:
        return self._hover

    def set_hover(self, value: float) -> None:
        self._hover = value
        self.update()

    hoverProgress = Property(float, get_hover, set_hover)

    def animate_hover(self, target: float) -> None:
        self.animation.stop()
        self.animation.setStartValue(self._hover)
        self.animation.setEndValue(target)
        self.animation.start()

    def enterEvent(self, event) -> None:
        self.animate_hover(1.0)
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:
        self.animate_hover(0.0)
        super().leaveEvent(event)

    def set_selected(self, selected: bool) -> None:
        self.selected = selected
        self.update()

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = QRectF(self.rect()).adjusted(1, 1, -1, -1)
        if self.selected:
            painter.setBrush(QColor(255, 255, 255, 214))
            painter.setPen(QPen(QColor(255, 255, 255, 238), 1))
        else:
            painter.setBrush(QColor(255, 255, 255, round(85 * self._hover)))
            painter.setPen(Qt.PenStyle.NoPen)
        painter.drawRoundedRect(rect, 16, 16)
        if self.selected:
            painter.setBrush(QColor("#6487f0"))
            painter.setPen(Qt.PenStyle.NoPen)
            painter.drawRoundedRect(QRectF(2, 13, 4, 23), 2, 2)
        painter.setPen(QColor("#5678df") if self.selected else QColor("#63718d" if self.isEnabled() else "#afbdcf"))
        icon_color="#5678df" if self.selected else "#607da2" if self.isEnabled() else "#9aaeca"
        painter.drawPixmap(21,(self.height()-22)//2,22,22,line_icon(self.icon_name,icon_color).pixmap(QSize(44,44)))
        painter.setPen(QColor("#1b3155") if self.selected else QColor("#475b79" if self.isEnabled() else "#aab9cd"))
        font = QFont("Microsoft YaHei UI", 10)
        font.setWeight(QFont.Weight.DemiBold if self.selected else QFont.Weight.Medium)
        painter.setFont(font)
        painter.drawText(QRect(58, 0, self.width() - 70, self.height()), Qt.AlignmentFlag.AlignVCenter, self.text())
        painter.end()


class FileEdit(QLineEdit):
    fileDropped = Signal(str)

    def __init__(self, suffixes: tuple[str, ...]):
        super().__init__()
        self.suffixes = suffixes
        self.setAcceptDrops(True)

    def dragEnterEvent(self, event) -> None:
        urls = event.mimeData().urls()
        if urls and urls[0].isLocalFile() and Path(urls[0].toLocalFile()).suffix.lower() in self.suffixes:
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dropEvent(self, event) -> None:
        urls = event.mimeData().urls()
        if urls and urls[0].isLocalFile():
            path = urls[0].toLocalFile()
            if Path(path).suffix.lower() in self.suffixes:
                self.setText(path)
                self.fileDropped.emit(path)
                event.acceptProposedAction()
                return
        super().dropEvent(event)


class ModeTile(QFrame):
    clicked = Signal(str)

    def __init__(self, key: str, title: str, subtitle: str):
        super().__init__()
        self.key = key
        self.setObjectName("modeTile")
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setMinimumHeight(77)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 12, 16, 11)
        layout.setSpacing(2)
        title_label = label(title, "tileTitle")
        subtitle_label = label(subtitle, "tileSubtitle", True)
        for child in (title_label, subtitle_label):
            child.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        layout.addWidget(title_label)
        layout.addWidget(subtitle_label)
        self.set_selected(False)

    def set_selected(self, selected: bool) -> None:
        if selected:
            self.setStyleSheet("QFrame#modeTile {background: rgba(241,248,255,185); border: 2px solid #88abeb; border-radius: 17px;}")
        else:
            self.setStyleSheet("QFrame#modeTile {background: rgba(255,255,255,108); border: 1px solid rgba(255,255,255,205); border-radius: 17px;} QFrame#modeTile:hover {background: rgba(248,251,255,200); border: 1px solid #a7c4ee;}")

    def mouseReleaseEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit(self.key)
        super().mouseReleaseEvent(event)


class CompressionWorker(QObject):
    progress = Signal(float, str)
    finished = Signal(object)
    failed = Signal(str)

    def __init__(self, source: str, output: str, mode: str, target_mb: float | None, video: bool):
        super().__init__()
        self.source = source
        self.output = output
        self.mode = mode
        self.target_mb = target_mb
        self.video = video

    def run(self) -> None:
        try:
            result = compress(self.source, self.output, self.mode, self.target_mb,
                              self.progress.emit, overwrite=True, compress_video=self.video)
            self.finished.emit(result)
        except Exception as exc:
            self.failed.emit(str(exc))


class HomePage(QWidget):
    def __init__(self, on_native, on_image, on_help):
        super().__init__()
        root = QVBoxLayout(self)
        root.setContentsMargins(5, 5, 12, 8)
        root.setSpacing(17)
        root.addWidget(HeroCard(on_native, on_image))

        heading = label("按用途选择工作流", "sectionTitle")
        root.addWidget(heading)
        grid = QHBoxLayout()
        grid.setSpacing(16)
        for eyebrow, title, description, action, action_text in (
            ("01  /  KEEP EDITABLE", "压缩源文件 PPT", "保留文字、动画、版式与可编辑内容。可选择性压缩内嵌视频。", on_native, "进入源文件压缩  →"),
            ("02  /  IMAGE DECK", "制作图片 PPT", "每页转为图片，可先保留 PNG，再继续选择轻度、标准或极限压缩。", on_image, "进入图片 PPT  →"),
        ):
            item, column = card()
            symbols = QHBoxLayout()
            icon_label = QLabel()
            icon_label.setPixmap(feature_icon("compress" if "EDITABLE" in eyebrow else "image"))
            icon_label.setFixedSize(55,55)
            symbols.addWidget(icon_label);symbols.addStretch()
            badge=label("保留可编辑" if "EDITABLE" in eyebrow else "逐页图片化", "featureBadge")
            badge.setFixedHeight(27)
            symbols.addWidget(badge,alignment=Qt.AlignmentFlag.AlignVCenter)
            column.addLayout(symbols)
            column.addWidget(label(title, "featureTitle"))
            column.addWidget(label(description, "bodyText", True))
            column.addStretch(1)
            go = button(action_text, "link")
            go.clicked.connect(action)
            column.addWidget(go, alignment=Qt.AlignmentFlag.AlignLeft)
            item.setMinimumHeight(202)
            grid.addWidget(item, 1)
        root.addLayout(grid)

        recent, recent_layout = card()
        recent_header = QHBoxLayout()
        recent_header.addWidget(label("本次处理记录", "sectionTitle"))
        recent_header.addStretch(1)
        help_button = button("查看使用说明  →", "link")
        help_button.clicked.connect(on_help)
        recent_header.addWidget(help_button)
        recent_layout.addLayout(recent_header)
        self.recent_label = label("还没有处理记录。选择上方的一项即可开始。", "bodyText", True)
        recent_layout.addWidget(self.recent_label)
        root.addWidget(recent)
        root.addStretch(1)

    def set_recent(self, source: str, output: str, result) -> None:
        change = (1 - result.output_bytes / max(1, result.source_bytes)) * 100
        text = f"{Path(source).name}  ·  {mb(result.source_bytes)} → {mb(result.output_bytes)}  ·  "
        text += f"缩小 {change:.1f}%" if change >= 0 else f"增加 {-change:.1f}%"
        self.recent_label.setText(text + f"\n输出：{output}")


class WorkflowPage(QWidget):
    def __init__(self, kind: str, main_window):
        super().__init__()
        self.kind = kind
        self.main_window = main_window
        self.current_mode = "native_extreme" if kind == "native" else "normal"
        self.mode_tiles: dict[str, ModeTile] = {}
        self.progress_animation: QPropertyAnimation | None = None

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setObjectName("pageScroll")
        scroll.viewport().setAutoFillBackground(False)
        outer.addWidget(scroll)
        content = QWidget()
        content.setObjectName("scrollContent")
        scroll.setWidget(content)
        layout = QVBoxLayout(content)
        layout.setContentsMargins(5, 5, 15, 22)
        layout.setSpacing(16)

        if kind == "native":
            intro = "保留文字、动画和可编辑结构，只处理文件内的图片与可选视频。"
            allowed = (".pptx",)
        else:
            intro = "把幻灯片转换为整页图片。可先得到 PNG 图片 PPT，再按画质档位继续压缩。"
            allowed = (".ppt", ".pptx", ".pptm")
        layout.addWidget(label(intro, "pageIntro", True))

        files, files_layout = card()
        files_layout.addWidget(section_heading("01", "选择文件", "支持拖入文件"))
        files_layout.addSpacing(2)
        files_layout.addWidget(label("原始 PPT 文件", "fieldLabel"))
        source_row = QHBoxLayout()
        source_row.setSpacing(10)
        self.source_edit = FileEdit(allowed)
        self.source_edit.setPlaceholderText("将 PPT 文件拖到这里，或点击右侧选择")
        self.source_edit.textChanged.connect(self._source_changed)
        source_row.addWidget(self.source_edit, 1)
        self.source_button = button("选择文件")
        self.source_button.clicked.connect(self.choose_source)
        source_row.addWidget(self.source_button)
        files_layout.addLayout(source_row)
        files_layout.addWidget(label("输出位置", "fieldLabel"))
        output_row = QHBoxLayout()
        output_row.setSpacing(10)
        self.output_edit = QLineEdit()
        self.output_edit.setPlaceholderText("压缩后 PPTX 的保存位置")
        output_row.addWidget(self.output_edit, 1)
        self.output_button = button("选择位置")
        self.output_button.clicked.connect(self.choose_output)
        output_row.addWidget(self.output_button)
        files_layout.addLayout(output_row)
        layout.addWidget(files)

        settings, settings_layout = card()
        mode_header = section_heading("02", "选择处理方式")
        if kind == "native":
            self.video_check = QCheckBox("压缩内嵌视频")
            self.video_check.setChecked(False)
            self.video_check.setToolTip("默认关闭。勾选后按当前档位压缩；转码后没有变小时保留原视频。")
            self.video_check.toggled.connect(self.update_default_output)
            mode_header.layout().insertWidget(mode_header.layout().count() - 1, self.video_check)
        else:
            self.video_check = None
        settings_layout.addWidget(mode_header)
        grid = QGridLayout()
        grid.setHorizontalSpacing(11)
        grid.setVerticalSpacing(11)
        if kind == "native":
            choices = (
                ("lossless", "严格无损", "图片像素不变 · 体积变化较小"),
                ("native_high", "高清压缩", "图片最高 2400 px · 视频最高 1080p"),
                ("native_extreme", "极限压缩", "图片最高 1280 px · 视频最高 720p"),
                ("native_ultra", "超级极限压缩", "图片最高 960 px · 视频最高 480p"),
            )
        else:
            choices = (
                ("image_only", "仅转图片 PPT", "每页 PNG · 转换后可继续压缩"),
                ("light", "轻度压缩", "JPEG 质量 90 · 细节优先"),
                ("normal", "标准压缩", "JPEG 质量 85 · 日常分享"),
                ("extreme", "极限压缩", "JPEG 质量 75 · 更小体积"),
            )
        for index, (key, title, subtitle) in enumerate(choices):
            tile = ModeTile(key, title, subtitle)
            tile.clicked.connect(self.select_mode)
            self.mode_tiles[key] = tile
            grid.addWidget(tile, index // 2, index % 2)
        settings_layout.addLayout(grid)
        self.mode_note = label("", "hintText", True)
        settings_layout.addWidget(self.mode_note)

        if kind == "native":
            self.target_check = None
            self.target_spin = None
        else:
            option = QFrame()
            option.setObjectName("optionBar")
            option_layout = QHBoxLayout(option)
            option_layout.setContentsMargins(16, 11, 16, 11)
            option_layout.setSpacing(10)
            self.target_check = QCheckBox("尝试控制目标大小")
            self.target_check.toggled.connect(self._target_toggled)
            self.target_spin = DoubleSpinBox()
            self.target_spin.setRange(1, 10000)
            self.target_spin.setDecimals(1)
            self.target_spin.setValue(20)
            self.target_spin.setSuffix(" MB")
            self.target_spin.setEnabled(False)
            self.target_spin.setFixedWidth(132)
            option_layout.addWidget(self.target_check)
            option_layout.addWidget(self.target_spin)
            option_layout.addWidget(label("尽量接近，无法保证达到", "mutedText"))
            option_layout.addStretch(1)
            settings_layout.addWidget(option)
        layout.addWidget(settings)

        action, action_layout = card()
        action_layout.addWidget(section_heading("03", "开始处理"))
        action_row = QHBoxLayout()
        action_row.setSpacing(15)
        status_column = QVBoxLayout()
        status_column.setSpacing(7)
        self.status_label = label("准备就绪", "statusText")
        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        status_column.addWidget(self.status_label)
        status_column.addWidget(self.progress)
        action_row.addLayout(status_column, 1)
        self.start_button = button("开始压缩" if kind == "native" else "开始处理  →", "primary")
        self.start_button.setMinimumWidth(170)
        self.start_button.setMinimumHeight(50)
        self.start_button.clicked.connect(lambda: self.main_window.start_job(self))
        action_row.addWidget(self.start_button)
        action_layout.addLayout(action_row)
        layout.addStretch(1)
        footer = QWidget()
        footer_layout = QHBoxLayout(footer)
        footer_layout.setContentsMargins(5, 0, 15, 5)
        footer_layout.addWidget(action)
        outer.addWidget(footer)
        self.select_mode(self.current_mode)

    def _source_changed(self, text: str) -> None:
        if text.strip():
            self.update_default_output()

    def choose_source(self) -> None:
        filter_text = "PowerPoint 文件 (*.pptx)" if self.kind == "native" else "PowerPoint 文件 (*.ppt *.pptx *.pptm)"
        path, _ = QFileDialog.getOpenFileName(self, "选择 PowerPoint 文件", self.source_edit.text(), filter_text)
        if path:
            self.source_edit.setText(path)

    def choose_output(self) -> None:
        initial = self.output_edit.text() or "output.pptx"
        path, _ = QFileDialog.getSaveFileName(self, "保存处理后的 PPTX", initial, "PowerPoint 文件 (*.pptx)")
        if path:
            self.output_edit.setText(path if path.lower().endswith(".pptx") else path + ".pptx")

    def set_source(self, path: str) -> None:
        self.source_edit.setText(path)

    def select_mode(self, mode: str) -> None:
        self.current_mode = mode
        for key, tile in self.mode_tiles.items():
            tile.set_selected(key == mode)
        self.mode_note.setText(MODE_NOTES[mode])
        if self.video_check is not None:
            available = mode in VIDEO_SETTINGS
            if not available:
                self.video_check.setChecked(False)
            self.video_check.setEnabled(available)
        if self.target_check is not None:
            available = mode != "image_only"
            if not available:
                self.target_check.setChecked(False)
            self.target_check.setEnabled(available)
            self.target_spin.setEnabled(available and self.target_check.isChecked())
        self.update_default_output()

    def update_default_output(self) -> None:
        source = self.source_edit.text().strip()
        if source:
            video = bool(self.video_check and self.video_check.isChecked())
            self.output_edit.setText(default_output(source, self.current_mode, video))

    def _target_toggled(self, checked: bool) -> None:
        if self.target_spin is not None:
            self.target_spin.setEnabled(checked)

    def get_options(self) -> tuple[str, str, str, float | None, bool]:
        target = self.target_spin.value() if self.target_check is not None and self.target_check.isChecked() else None
        video = bool(self.video_check and self.video_check.isChecked())
        return (self.source_edit.text().strip(), self.output_edit.text().strip(), self.current_mode, target, video)

    def set_busy(self, busy: bool) -> None:
        for item in (self.source_edit, self.source_button, self.output_edit, self.output_button, self.start_button):
            item.setEnabled(not busy)
        for tile in self.mode_tiles.values():
            tile.setEnabled(not busy)
        if self.video_check is not None:
            self.video_check.setEnabled(not busy and self.current_mode in VIDEO_SETTINGS)
        if self.target_check is not None:
            self.target_check.setEnabled(not busy and self.current_mode != "image_only")
            self.target_spin.setEnabled(not busy and self.target_check.isChecked() and self.current_mode != "image_only")
        if busy:
            self.progress.setValue(0)
            self.status_label.setText("正在准备文件…")

    def set_progress(self, fraction: float, message: str) -> None:
        self.status_label.setText(message)
        target = max(0, min(100, round(fraction * 100)))
        if self.progress_animation is None:
            self.progress_animation = QPropertyAnimation(self.progress, b"value", self)
            self.progress_animation.setDuration(190)
            self.progress_animation.setEasingCurve(QEasingCurve.Type.OutCubic)
        else:
            self.progress_animation.stop()
        self.progress_animation.setStartValue(self.progress.value())
        self.progress_animation.setEndValue(target)
        self.progress_animation.start()


class ResultPage(QWidget):
    def __init__(self, main_window):
        super().__init__()
        self.main_window = main_window
        self.output_path = ""
        self.mode = ""
        root = QVBoxLayout(self)
        root.setContentsMargins(5, 5, 14, 12)
        root.setSpacing(18)
        root.addStretch(1)
        panel, layout = card()
        layout.setContentsMargins(34, 30, 34, 30)
        self.mark = label("✓", "successMark")
        self.mark.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.mark.setFixedSize(64, 64)
        layout.addWidget(self.mark, alignment=Qt.AlignmentFlag.AlignHCenter)
        self.heading = label("处理完成", "resultTitle")
        self.heading.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.heading)
        self.caption = label("文件已保存", "bodyText", True)
        self.caption.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.caption)
        layout.addSpacing(12)
        sizes = QHBoxLayout()
        sizes.setSpacing(12)
        self.before = self._metric("原始文件")
        self.after = self._metric("处理后文件")
        self.reduction = self._metric("体积变化")
        for metric in (self.before[0], self.after[0], self.reduction[0]):
            sizes.addWidget(metric, 1)
        layout.addLayout(sizes)
        layout.addSpacing(6)
        self.details = label("", "hintText", True)
        layout.addWidget(self.details)
        self.path = QLineEdit()
        self.path.setReadOnly(True)
        layout.addWidget(self.path)
        actions = QHBoxLayout()
        actions.setSpacing(10)
        self.open_button = button("打开 PPT 文件", "primary")
        self.open_button.clicked.connect(self.open_file)
        self.folder_button = button("打开文件所在位置")
        self.folder_button.clicked.connect(self.open_folder)
        self.continue_button = button("继续压缩图片 PPT  →", "secondary")
        self.continue_button.clicked.connect(self.continue_image)
        actions.addWidget(self.open_button)
        actions.addWidget(self.folder_button)
        actions.addWidget(self.continue_button)
        actions.addStretch(1)
        layout.addLayout(actions)
        root.addWidget(panel)
        root.addStretch(2)

    def _metric(self, caption: str) -> tuple[QFrame, QLabel]:
        item = QFrame()
        item.setObjectName("metricCard")
        content = QVBoxLayout(item)
        content.setContentsMargins(16, 13, 16, 13)
        content.setSpacing(5)
        content.addWidget(label(caption, "mutedText"))
        value = label("—", "metricValue")
        content.addWidget(value)
        return item, value

    def set_result(self, result, output: str) -> None:
        self.output_path = output
        self.mode = result.mode
        self.path.setText(output)
        self.before[1].setText(mb(result.source_bytes))
        self.after[1].setText(mb(result.output_bytes))
        change = (1 - result.output_bytes / max(1, result.source_bytes)) * 100
        self.reduction[1].setText(f"缩小 {change:.1f}%" if change >= 0 else f"增加 {-change:.1f}%")
        if result.mode == "image_only":
            self.heading.setText("图片 PPT 已生成")
            self.caption.setText("每页是一张 PNG 图片。可以直接使用，也可以继续选择压缩档位。")
            self.details.setText(f"共 {result.slides} 页 · 图片长边最高 {result.width}px · 原动画与视频不包含在输出中")
            self.continue_button.show()
        elif result.mode in NATIVE_MODES:
            self.heading.setText("源文件压缩完成")
            self.caption.setText("文字、动画与页面结构已保留。")
            details = f"共 {result.slides} 页 · 图片 {result.optimized_images} 张 · WDP {result.optimized_wdps} 张"
            if result.video_requested:
                details += f" · 视频 {result.videos_compressed}/{result.videos_found} 条，节省 {mb(result.video_bytes_saved)}"
            elif result.videos_found:
                details += f" · {result.videos_found} 条视频原样保留"
            self.details.setText(details)
            self.continue_button.hide()
        else:
            self.heading.setText("图片 PPT 压缩完成")
            self.caption.setText("每页已转换为一张图片，适合演示和发送。")
            details = f"共 {result.slides} 页 · 图片长边 {result.width}px · JPEG 质量 {result.quality}"
            if not result.target_met:
                details += " · 未达到目标体积"
            self.details.setText(details)
            self.continue_button.hide()

    def open_file(self) -> None:
        path = Path(self.output_path)
        if path.is_file():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(path)))
        else:
            message_box(self, "文件不存在", "输出文件已被移动或删除。", QMessageBox.Icon.Warning)

    def open_folder(self) -> None:
        path = Path(self.output_path)
        if path.is_file():
            subprocess.Popen(["explorer.exe", "/select,", str(path)])
        else:
            message_box(self, "文件不存在", "输出文件已被移动或删除。", QMessageBox.Icon.Warning)

    def continue_image(self) -> None:
        if Path(self.output_path).is_file():
            page = self.main_window.image_page
            page.set_source(self.output_path)
            page.select_mode("normal")
            self.main_window.navigate("image")
        else:
            message_box(self, "文件不存在", "刚生成的图片 PPT 文件已被移动或删除。", QMessageBox.Icon.Warning)


class HelpPage(QWidget):
    def __init__(self, on_native, on_image):
        super().__init__()
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setObjectName("pageScroll")
        scroll.viewport().setAutoFillBackground(False)
        outer.addWidget(scroll)
        content = QWidget()
        content.setObjectName("scrollContent")
        scroll.setWidget(content)
        layout = QVBoxLayout(content)
        layout.setContentsMargins(5, 5, 15, 24)
        layout.setSpacing(15)

        lead, lead_layout = card()
        lead_layout.addWidget(label("使用说明", "featureTitle"))
        lead_layout.addWidget(help_body("选择文件 → 选择处理方式 → 开始处理。程序不会覆盖原文件；处理完成后可直接打开 PPT 或定位所在文件夹。"))
        actions = QHBoxLayout()
        to_native = button("源文件压缩  →", "secondary")
        to_native.clicked.connect(on_native)
        to_image = button("图片 PPT  →", "secondary")
        to_image.clicked.connect(on_image)
        actions.addWidget(to_native)
        actions.addWidget(to_image)
        actions.addStretch(1)
        lead_layout.addLayout(actions)
        layout.addWidget(lead)

        sections = (
            ("01", "源文件 PPT 压缩", "只支持 .pptx。严格无损保持图片像素；高清、极限、超级极限会重编码内嵌图片。幻灯片中的文字、动画、备注、链接和可编辑结构继续保留。图片压缩强度越高，细节损失可能越明显。"),
            ("02", "压缩内嵌视频", "默认关闭，只能在源文件的高清、极限、超级极限档位勾选。视频分别按最高 1080p、720p、480p 转为 MP4；如果转码失败或体积没有变小，原视频会被保留。外部链接视频不在 PPTX 内，不会被处理。"),
            ("03", "图片 PPT：先转换", "选择“仅转图片 PPT”，程序会将每页渲染为一张最高 3840px 的 PNG，放入新的 PPTX。PNG 中间文件可能比原文件大。完成页可点“继续压缩图片 PPT”，随后选择轻度、标准或极限。"),
            ("04", "图片 PPT：直接压缩", "直接选择轻度、标准或极限，程序会将每页转换成 JPEG 图片 PPT。目标大小仅适用于这三个档位，程序会尽量达到，但无法保证。图片 PPT 不再保留可单独编辑的文字、原动画或可播放视频。"),
            ("05", "常见问题", "源文件压缩需要 PowerPoint 吗？不需要。图片 PPT 转换需要本机安装 Microsoft PowerPoint。\n\n为什么严格无损压缩得少？JPEG 等图片本身已经压缩，保持像素不变时可节省的空间有限。\n\n为什么勾选视频后仍没变小？视频可能已经足够小，或其格式无法安全转码；程序会保留原视频。"),
        )
        for number, title, text in sections:
            item, column = card()
            column.addWidget(section_heading(number, title))
            column.addWidget(help_body(text))
            layout.addWidget(item)
        layout.addStretch(1)


STYLE = GLASS_STYLE + """
QLabel#appName { color: #213758; font-size: 18px; font-weight: 700; }
QLabel#sidebarCaption { color: #657b9f; font-size: 11px; }
QLabel#sidebarFooter { color: #5f7697; font-size: 11px; }
QLabel#headerTitle { color: #193254; font-size: 27px; font-weight: 700; }
QLabel#headerSubtitle { color: #60718e; font-size: 12px; }
QLabel#statusPill { color: #367e77; background: rgba(218,249,240,145); border: 1px solid rgba(255,255,255,225); border-radius: 15px; padding: 6px 12px; font-size: 11px; }
QLabel#heroEyebrow { color: #5c7dba; font-size: 11px; font-weight: 600; }
QLabel#heroTitle { color: #213758; font-size: 29px; font-weight: 700; }
QLabel#heroSubtitle { color: #536889; font-size: 13px; }
QLabel#featureTitle { color: #213758; font-size: 18px; font-weight: 700; }
QLabel#featureBadge { color: #5677ab; background: rgba(245,250,255,155); border: 1px solid rgba(255,255,255,180); border-radius: 10px; padding: 5px 10px; font-size: 11px; }
QLabel#sectionTitle { color: #213758; font-size: 15px; font-weight: 700; }
QLabel#bodyText, QLabel#pageIntro { color: #4c6283; font-size: 13px; }
QLabel#helpBody { color: #344b6b; font-size: 14px; }
QLabel#mutedText, QLabel#hintText { color: #5e7394; font-size: 11px; }
QLabel#fieldLabel { color: #3b5275; font-size: 12px; font-weight: 600; }
QLabel#statusText { color: #476283; font-size: 12px; }
QLabel#numberPill { color: #4f79bb; background: rgba(224,238,255,180); border: 1px solid rgba(255,255,255,200); border-radius: 12px; font-size: 11px; font-weight: 700; }
QLabel#tileTitle { color: #294566; font-size: 13px; font-weight: 700; }
QLabel#tileSubtitle { color: #5e7394; font-size: 11px; }
QLabel#successMark { color: #458d7b; background: rgba(219,249,235,180); border: 1px solid rgba(255,255,255,210); border-radius: 32px; font-size: 30px; }
QLabel#resultTitle { color: #1c365b; font-size: 24px; font-weight: 700; }
QLabel#metricValue { color: #284469; font-size: 22px; font-weight: 700; }
QFrame#metricCard, QFrame#optionBar { background: rgba(247,252,255,95); border: 1px solid rgba(255,255,255,200); border-radius: 16px; }
QLineEdit { min-height: 31px; }
QPushButton#primaryButton, QPushButton#heroButton { color: white; font-weight: 700; border: 1px solid rgba(135,180,255,220); border-radius: 15px; padding: 9px 19px; background: qlineargradient(x1:0,y1:0,x2:1,y2:1,stop:0 #629eff,stop:0.5 #377eea,stop:1 #6172dd); }
QPushButton#primaryButton:hover, QPushButton#heroButton:hover { background: #658ff0; }
QPushButton#primaryButton:disabled, QPushButton#heroButton:disabled { background: rgba(134,161,217,155); color: #e7f0ff; }
QPushButton#linkButton { color: #426ebc; background: rgba(255,255,255,25); border: none; text-align: left; padding: 4px 0; }
QPushButton#linkButton:hover { color: #2959b6; }
QPushButton#heroOutlineButton { color: #4267a1; padding: 9px 17px; }
QProgressBar { min-height: 10px; max-height: 10px; }
QProgressBar::chunk { background: qlineargradient(x1:0,y1:0,x2:1,y2:0,stop:0 #78bbe8,stop:1 #748fe8); }
QScrollArea#pageScroll, QWidget#scrollContent { background: transparent; border: none; }
"""


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("PPT 压缩工具")
        self.resize(1320, 900)
        self.setMinimumSize(990, 680)
        icon = asset_path("assets/compressor.png")
        if icon.is_file():
            self.setWindowIcon(app_icon())
        self.busy = False
        self.active_page: WorkflowPage | None = None
        self.active_source = ""
        self.active_output = ""
        self._thread: QThread | None = None
        self._worker: CompressionWorker | None = None

        backdrop = Wallpaper()
        self.setCentralWidget(backdrop)
        root = QHBoxLayout(backdrop)
        root.setContentsMargins(22, 21, 23, 21)
        root.setSpacing(21)

        sidebar = GlassCard(radius=27, tint=85)
        sidebar.setObjectName("sidePanel")
        sidebar.setFixedWidth(235)
        side = QVBoxLayout(sidebar)
        side.setContentsMargins(20, 24, 20, 22)
        side.setSpacing(7)

        brand = QHBoxLayout()
        brand.setSpacing(10)
        logo = QLabel()
        if icon.is_file():
            pixmap = QPixmap(str(icon)).scaled(42, 42, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
            logo.setPixmap(pixmap)
        logo.setFixedSize(44, 44)
        brand.addWidget(logo)
        brand_text = QVBoxLayout()
        brand_text.setSpacing(0)
        brand_text.addWidget(label("PPT 压缩工具", "appName"))
        brand_text.addWidget(label("清晰 · 轻巧 · 可控", "sidebarCaption"))
        brand.addLayout(brand_text)
        brand.addStretch(1)
        side.addLayout(brand)
        side.addSpacing(30)
        side.addWidget(label("工作台", "sidebarCaption"))

        self.nav_buttons: dict[str, NavButton] = {}
        for key, symbol, text in (
            ("home", "⌂", "概览"),
            ("native", "▣", "源文件压缩"),
            ("image", "▦", "图片 PPT"),
            ("result", "✓", "处理结果"),
        ):
            nav = NavButton(symbol, text)
            nav.clicked.connect(lambda checked=False, page=key: self.navigate(page))
            self.nav_buttons[key] = nav
            side.addWidget(nav)
        self.nav_buttons["result"].setEnabled(False)
        side.addStretch(1)
        side.addWidget(label("支持与说明", "sidebarCaption"))
        help_nav = NavButton("?", "使用说明")
        help_nav.clicked.connect(lambda: self.navigate("help"))
        self.nav_buttons["help"] = help_nav
        side.addWidget(help_nav)
        side.addSpacing(10)
        side.addWidget(label("●  本地处理 · 不上传文件", "sidebarFooter"))
        side.addWidget(label("玻璃风格版  ·  v2.0.4", "sidebarFooter"))
        root.addWidget(sidebar)

        main = QVBoxLayout()
        main.setContentsMargins(0, 3, 0, 0)
        main.setSpacing(18)
        header = QHBoxLayout()
        header.setSpacing(13)
        titles = QVBoxLayout()
        titles.setSpacing(3)
        self.header_title = label("概览", "headerTitle")
        self.header_subtitle = label("选择一种方式，开始处理演示文件", "headerSubtitle")
        titles.addWidget(self.header_title)
        titles.addWidget(self.header_subtitle)
        header.addLayout(titles)
        header.addStretch(1)
        self.status_pill = label("●  离线就绪", "statusPill")
        self.status_pill.setFixedHeight(32)
        header.addWidget(self.status_pill, alignment=Qt.AlignmentFlag.AlignVCenter)
        guide = button("使用说明", "secondary")
        guide.clicked.connect(lambda: self.navigate("help"))
        header.addWidget(guide)
        main.addLayout(header)

        self.stack = QStackedWidget()
        self.stack.setObjectName("mainStack")
        self.home_page = HomePage(lambda: self.navigate("native"), lambda: self.navigate("image"), lambda: self.navigate("help"))
        self.native_page = WorkflowPage("native", self)
        self.image_page = WorkflowPage("image", self)
        self.result_page = ResultPage(self)
        self.help_page = HelpPage(lambda: self.navigate("native"), lambda: self.navigate("image"))
        self.pages = {
            "home": self.home_page,
            "native": self.native_page,
            "image": self.image_page,
            "result": self.result_page,
            "help": self.help_page,
        }
        for page in self.pages.values():
            self.stack.addWidget(page)
        main.addWidget(self.stack, 1)
        root.addLayout(main, 1)
        self.navigate("home")

    def navigate(self, key: str) -> None:
        if key == "result" and not self.nav_buttons["result"].isEnabled():
            return
        page = self.pages[key]
        if self.stack.currentWidget() != page:
            self.stack.setCurrentWidget(page)
        for name, nav in self.nav_buttons.items():
            nav.set_selected(name == key)
        titles = {
            "home": ("概览", "选择一种方式，开始处理演示文件"),
            "native": ("源文件压缩", "保留可编辑内容，并按需压缩图片与视频"),
            "image": ("图片 PPT", "逐页转换成图片，可先转换再继续压缩"),
            "result": ("处理结果", "查看体积变化并打开输出文件"),
            "help": ("使用说明", "功能、档位与常见问题"),
        }
        self.header_title.setText(titles[key][0])
        self.header_subtitle.setText(titles[key][1])

    def start_job(self, page: WorkflowPage) -> None:
        if self.busy:
            message_box(self, "任务进行中", "请等待当前任务完成。")
            return
        source, output, mode, target, video = page.get_options()
        if not source or not Path(source).is_file():
            message_box(self, "请选择文件", "请先选择一个存在的 PowerPoint 文件。", QMessageBox.Icon.Warning)
            return
        if not output or Path(output).suffix.lower() != ".pptx":
            message_box(self, "输出位置无效", "请选择以 .pptx 结尾的输出文件。", QMessageBox.Icon.Warning)
            return
        if Path(source).resolve() == Path(output).resolve():
            message_box(self, "输出位置无效", "输出文件不能覆盖原文件。", QMessageBox.Icon.Warning)
            return
        if Path(output).exists():
            choice = message_box(self, "覆盖现有文件", "输出文件已经存在，是否覆盖？", question=True)
            if choice != QMessageBox.StandardButton.Yes:
                return

        self.busy = True
        self.active_page = page
        self.active_source = source
        self.active_output = output
        page.set_busy(True)
        self.status_pill.setText("●  正在处理")
        self._thread = QThread(self)
        self._worker = CompressionWorker(source, output, mode, target, video)
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._worker.progress.connect(page.set_progress)
        self._worker.finished.connect(self._job_done)
        self._worker.failed.connect(self._job_failed)
        self._worker.finished.connect(self._thread.quit)
        self._worker.failed.connect(self._thread.quit)
        self._thread.finished.connect(self._worker.deleteLater)
        self._thread.finished.connect(self._thread.deleteLater)
        self._thread.finished.connect(self._thread_finished)
        self._thread.start(QThread.Priority.LowPriority)

    def _thread_finished(self) -> None:
        self._thread = None
        self._worker = None

    def _job_done(self, result) -> None:
        self.busy = False
        self.status_pill.setText("●  处理完成")
        if self.active_page is not None:
            self.active_page.set_busy(False)
            self.active_page.set_progress(1.0, "处理完成")
        self.result_page.set_result(result, self.active_output)
        self.home_page.set_recent(self.active_source, self.active_output, result)
        self.nav_buttons["result"].setEnabled(True)
        self.navigate("result")

    def _job_failed(self, message: str) -> None:
        self.busy = False
        self.status_pill.setText("●  处理失败")
        if self.active_page is not None:
            self.active_page.set_busy(False)
            self.active_page.status_label.setText("处理失败：" + message)
        message_box(self, "处理失败", message, QMessageBox.Icon.Critical)

    def closeEvent(self, event) -> None:
        if self._thread is not None and self._thread.isRunning():
            event.ignore()
            message_box(self, "任务进行中", "文件仍在处理中，请等待任务完成后关闭窗口。")
        else:
            super().closeEvent(event)

    def showEvent(self, event) -> None:
        super().showEvent(event)
        if sys.platform == "win32":
            try:
                import ctypes
                dwm = ctypes.windll.dwmapi.DwmSetWindowAttribute
                dwm.argtypes = [ctypes.c_void_p, ctypes.c_ulong, ctypes.c_void_p, ctypes.c_ulong]
                for attribute, value in ((35,0x00F7ECE6),(36,0x004A331E),(34,0x00EFE6DD)):
                    color=ctypes.c_ulong(value)
                    dwm(int(self.winId()),attribute,ctypes.byref(color),ctypes.sizeof(color))
            except (OSError, AttributeError):
                pass


def configure_app(app: QApplication) -> None:
    if hasattr(app.styleHints(), "setColorScheme"):
        app.styleHints().setColorScheme(Qt.ColorScheme.Light)
    app.setStyle("Fusion")
    palette = QPalette()
    colors = {
        QPalette.ColorRole.Window: "#f4f7ff",
        QPalette.ColorRole.WindowText: "#213553",
        QPalette.ColorRole.Base: "#ffffff",
        QPalette.ColorRole.AlternateBase: "#eef3fd",
        QPalette.ColorRole.Text: "#213553",
        QPalette.ColorRole.Button: "#f7faff",
        QPalette.ColorRole.ButtonText: "#213553",
        QPalette.ColorRole.Highlight: "#7696ee",
        QPalette.ColorRole.HighlightedText: "#ffffff",
        QPalette.ColorRole.PlaceholderText: "#889bb4",
        QPalette.ColorRole.ToolTipBase: "#f1f7ff",
        QPalette.ColorRole.ToolTipText: "#243b61",
    }
    for group in (QPalette.ColorGroup.Active, QPalette.ColorGroup.Inactive, QPalette.ColorGroup.Disabled):
        for role, color in colors.items():
            palette.setColor(group, role, QColor(color))
    for role in (QPalette.ColorRole.Text, QPalette.ColorRole.ButtonText):
        palette.setColor(QPalette.ColorGroup.Disabled, role, QColor("#8d9bb4"))
    app.setPalette(palette)
    QToolTip.setPalette(palette)
    app.setStyleSheet(STYLE)


def main() -> int:
    parser = argparse.ArgumentParser(description="PPT 压缩工具桌面界面")
    parser.add_argument("--smoke-ui", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--screenshot", help=argparse.SUPPRESS)
    parser.add_argument("--page", choices=["home", "native", "image", "help"], default="home", help=argparse.SUPPRESS)
    args = parser.parse_args()

    app = QApplication(sys.argv)
    app.setApplicationName("PPT 压缩工具")
    app.setWindowIcon(app_icon())
    if sys.platform == "win32":
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("PPTCompressor.Glass.Desktop")
    configure_app(app)
    window = MainWindow()
    if args.page != "home":
        window.navigate(args.page)
    window.show()
    if args.screenshot:
        def save_screenshot() -> None:
            Path(args.screenshot).parent.mkdir(parents=True, exist_ok=True)
            window.grab().save(args.screenshot)
            app.quit()
        QTimer.singleShot(900, save_screenshot)
    elif args.smoke_ui:
        QTimer.singleShot(1000, app.quit)
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
