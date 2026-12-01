# -*- coding: utf-8 -*-
"""
入团志愿书模拟填写 —— 纯原生跨平台桌面软件（Python + PySide6）
无 HTML、无浏览器、无后端，支持 Windows / macOS，按原 填写模板.xlsx 字体与框线保真导出。
"""
import json
import os
import sys
from pathlib import Path

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QFont, QIcon, QTextBlockFormat, QTextCursor
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QComboBox,
    QCompleter,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QSizePolicy,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from exporter import export_to_excel, resource_path, sanitize_filename, strip_zero
from regions import CHINA_REGIONS

DRAFT_PATH = Path.home() / ".youth_league_filler_draft.json"

PAGE_META = [
    ("封面", "填写申请人姓名后，后续页面将自动同步"),
    ("第一页", "单位、职业及本人经历末行固定不可改动；月份仅填数字不补0"),
    ("第二页", ""),
    ("第三页", ""),
    ("第四页", "抬头与末尾三行位置固定；此处年、月自动同步至第五、六页"),
    ("第五页", "年、月与第四页一致；介绍人签名与各自姓名自动同步"),
    ("第六页", "正文输出时自动另起一行空两格；填完学号与姓名后点击“输出”"),
]

ETHNICITIES = [
    "汉族", "回族", "满族", "蒙古族", "维吾尔族", "藏族", "苗族", "彝族",
    "壮族", "布依族", "朝鲜族", "侗族", "瑶族", "白族", "土家族", "哈尼族",
    "哈萨克族", "傣族", "黎族", "畲族",
]

APP_QSS = """
QMainWindow {
    background-color: #fcfafa;
}
#pageShell {
    background-color: #ffffff;
    border: 1.5px solid #c96b6b;
    border-radius: 5px;
}
QLabel {
    color: #1f1f1f;
    background: transparent;
}
QLabel#pageTitle {
    font-size: 18px;
    font-weight: bold;
    color: #1f1f1f;
}
QLabel#pageHint {
    font-size: 12px;
    color: #8f4c4c;
}
QLabel#noteLabel {
    font-size: 11px;
    color: #8f4c4c;
}
QLabel#statusLabel {
    font-size: 12px;
    color: #7a7a7a;
}
QLabel#voteWarn {
    font-size: 12px;
    color: #b54545;
}
QPushButton#stepBtn {
    border: none;
    background: transparent;
    color: #777777;
    padding: 4px 9px;
    border-radius: 3px;
    font-size: 12.5px;
}
QPushButton#stepBtn:hover {
    color: #b54545;
    background-color: #f9f2f2;
}
QPushButton#stepBtn[active="true"] {
    color: #b54545;
    font-weight: bold;
    background-color: #f9f2f2;
}
QPushButton#primaryBtn {
    background-color: #b54545;
    color: #ffffff;
    border: 1px solid #b54545;
    border-radius: 3px;
    padding: 6px 20px;
    font-size: 13.5px;
}
QPushButton#primaryBtn:hover {
    background-color: #9e3838;
    border-color: #9e3838;
}
QPushButton#ghostBtn {
    background-color: transparent;
    color: #b54545;
    border: 1px solid #c96b6b;
    border-radius: 3px;
    padding: 6px 18px;
    font-size: 13.5px;
}
QPushButton#ghostBtn:hover {
    background-color: #f9f2f2;
}
QPushButton#ghostBtn:disabled {
    color: #d2b2b2;
    border-color: #e6d1d1;
}
QPushButton#linkBtn {
    border: none;
    background: transparent;
    color: #b54545;
    padding: 2px 6px;
    font-size: 13px;
}
QPushButton#linkBtn:hover {
    background-color: #f9f2f2;
    border-radius: 3px;
}
QPushButton#subtleBtn {
    border: none;
    background: transparent;
    color: #888888;
    padding: 2px 6px;
    font-size: 12px;
}
QPushButton#subtleBtn:hover {
    color: #b54545;
}
QFrame#sheetTable {
    background-color: #333333;
}
QFrame#cellBox {
    background-color: #ffffff;
}
QFrame#cellLabelBox {
    background-color: #fafafa;
}
QFrame#cellFixedBox {
    background-color: #fcfcfc;
}
QFrame#cellSyncBox {
    background-color: #fdf9f9;
}
QLineEdit {
    border: none;
    border-bottom: 1px solid #d9b8b8;
    background-color: transparent;
    padding: 2px 4px;
    color: #111111;
    selection-background-color: #e8c5c5;
}
QLineEdit:focus {
    background-color: #f9f2f2;
    border-bottom: 1px solid #b54545;
}
QLineEdit#plainCellInput {
    border: none;
    background-color: transparent;
    padding: 3px 4px;
}
QLineEdit#plainCellInput:focus {
    background-color: #f9f2f2;
}
QPlainTextEdit {
    border: none;
    background-color: #fdfafa;
    padding: 6px 8px;
    color: #111111;
    selection-background-color: #e8c5c5;
}
QPlainTextEdit:focus {
    background-color: #f9f2f2;
}
QComboBox {
    border: none;
    border-bottom: 1px solid #d9b8b8;
    background-color: transparent;
    padding: 2px 6px;
    color: #111111;
}
QComboBox:focus {
    background-color: #f9f2f2;
    border-bottom: 1px solid #b54545;
}
QComboBox QAbstractItemView {
    background-color: #ffffff;
    border: 1px solid #c96b6b;
    selection-background-color: #f9f2f2;
    selection-color: #b54545;
}
QRadioButton {
    spacing: 5px;
    color: #1f1f1f;
}
QScrollArea {
    border: none;
    background: transparent;
}
"""




class IndentedPlainTextEdit(QPlainTextEdit):
    """正文输入框：每段首行自动缩进两个全角字符，与上下固定文书严格对齐。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._applying_indent = False
        self.textChanged.connect(self._ensure_indent)
        self._ensure_indent()

    def _ensure_indent(self):
        if self._applying_indent:
            return
        self._applying_indent = True
        try:
            indent_px = self.fontMetrics().horizontalAdvance("\u3000\u3000")
            doc = self.document()
            block = doc.begin()
            while block.isValid():
                if abs(block.blockFormat().textIndent() - indent_px) > 0.5:
                    cur = QTextCursor(block)
                    fmt = block.blockFormat()
                    fmt.setTextIndent(indent_px)
                    cur.setBlockFormat(fmt)
                block = block.next()
        finally:
            self._applying_indent = False


class NoZeroLineEdit(QLineEdit):
    """失焦时自动去除前导 0，仅保留合法范围数字（用于月份/日期）。"""

    def __init__(self, max_val: int, width: int = 36, placeholder: str = "", parent=None):
        super().__init__(parent)
        self.max_val = max_val
        self.setFixedWidth(width)
        self.setMaxLength(2)
        self.setAlignment(Qt.AlignCenter)
        self.setPlaceholderText(placeholder)

    def focusOutEvent(self, event):
        cleaned = strip_zero(self.text())
        if cleaned.isdigit():
            n = int(cleaned)
            if n > self.max_val:
                n = self.max_val
            cleaned = str(n)
        self.setText(cleaned)
        super().focusOutEvent(event)


def make_cell(widget_or_layout, kind: str = "normal", padding=(8, 6, 8, 6)) -> QFrame:
    """将控件包装成带 1px 原表框线视觉的单元格容器。"""
    frame = QFrame()
    name_map = {
        "normal": "cellBox",
        "label": "cellLabelBox",
        "fixed": "cellFixedBox",
        "sync": "cellSyncBox",
    }
    frame.setObjectName(name_map.get(kind, "cellBox"))
    if isinstance(widget_or_layout, (QHBoxLayout, QVBoxLayout, QGridLayout)):
        widget_or_layout.setContentsMargins(*padding)
        frame.setLayout(widget_or_layout)
    else:
        lay = QVBoxLayout(frame)
        lay.setContentsMargins(*padding)
        lay.setSpacing(2)
        lay.addWidget(widget_or_layout)
    return frame


def make_table_frame() -> tuple[QFrame, QGridLayout]:
    """创建 1px 黑色内框线的仿真表格容器（通过 1px spacing + #333333 底色实现无重影细线）。"""
    tbl = QFrame()
    tbl.setObjectName("sheetTable")
    grid = QGridLayout(tbl)
    grid.setContentsMargins(1, 1, 1, 1)
    grid.setSpacing(1)
    return tbl, grid


def make_label(text: str, align=Qt.AlignLeft | Qt.AlignVCenter, bold: bool = False) -> QLabel:
    lbl = QLabel(text)
    lbl.setAlignment(align)
    lbl.setWordWrap(True)
    if bold:
        f = lbl.font()
        f.setBold(True)
        lbl.setFont(f)
    return lbl


def make_note(text: str, align=Qt.AlignLeft) -> QLabel:
    lbl = QLabel(text)
    lbl.setObjectName("noteLabel")
    lbl.setAlignment(align)
    lbl.setWordWrap(True)
    return lbl


class AwardRowWidget(QWidget):
    """第三页单条奖励行：xx年xx月，获得xxxx"""

    def __init__(self, on_change, on_remove, data=None, parent=None):
        super().__init__(parent)
        self.on_change = on_change
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 2, 0, 2)
        lay.setSpacing(5)

        self.year_edit = QLineEdit()
        self.year_edit.setFixedWidth(54)
        self.year_edit.setMaxLength(4)
        self.year_edit.setAlignment(Qt.AlignCenter)
        self.year_edit.setPlaceholderText("年份")

        self.month_edit = NoZeroLineEdit(12, width=36, placeholder="月")

        self.content_edit = QLineEdit()
        self.content_edit.setPlaceholderText("请输入所获奖励名称")

        del_btn = QPushButton("删除")
        del_btn.setObjectName("subtleBtn")
        del_btn.setCursor(Qt.PointingHandCursor)
        del_btn.clicked.connect(lambda: on_remove(self))

        lay.addWidget(self.year_edit)
        lay.addWidget(QLabel("年"))
        lay.addWidget(self.month_edit)
        lay.addWidget(QLabel("月，获得"))
        lay.addWidget(self.content_edit, 1)
        lay.addWidget(del_btn)

        if data:
            self.year_edit.setText(str(data.get("year", "")))
            self.month_edit.setText(str(data.get("month", "")))
            self.content_edit.setText(str(data.get("content", "")))

        self.year_edit.textChanged.connect(on_change)
        self.month_edit.textChanged.connect(on_change)
        self.content_edit.textChanged.connect(on_change)

    def get_data(self) -> dict:
        return {
            "year": self.year_edit.text().strip(),
            "month": strip_zero(self.month_edit.text()),
            "content": self.content_edit.text().strip(),
        }


class YouthLeagueWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("入团志愿书模拟填写")
        self.resize(1000, 760)
        self.setMinimumSize(860, 660)

        icon_file = resource_path(os.path.join("assets", "app_icon.png"))
        if os.path.exists(icon_file):
            self.setWindowIcon(QIcon(icon_file))

        self._loading = True
        self._export_name_manual = False
        self._award_rows: list[AwardRowWidget] = []
        self._p1_exp_rows: list[dict] = []
        self._p2_course_rows: list[dict] = []

        self._save_timer = QTimer(self)
        self._save_timer.setSingleShot(True)
        self._save_timer.setInterval(300)
        self._save_timer.timeout.connect(self.save_draft)

        self._build_ui()
        self._populate_provinces()
        self.load_draft()
        self._loading = False
        self._sync_all()
        self.go_to_page(0)

    # ==================== 主框架 ====================
    def _build_ui(self):
        root = QWidget()
        self.setCentralWidget(root)
        outer = QVBoxLayout(root)
        outer.setContentsMargins(16, 14, 16, 14)

        shell = QFrame()
        shell.setObjectName("pageShell")
        shell_lay = QVBoxLayout(shell)
        shell_lay.setContentsMargins(24, 18, 24, 14)
        shell_lay.setSpacing(10)
        outer.addWidget(shell)

        # 极简页眉：无彩色条带
        header = QHBoxLayout()
        title_box = QHBoxLayout()
        title_box.setSpacing(10)
        self.lbl_title = QLabel("封面")
        self.lbl_title.setObjectName("pageTitle")
        self.lbl_hint = QLabel("")
        self.lbl_hint.setObjectName("pageHint")
        title_box.addWidget(self.lbl_title)
        title_box.addWidget(self.lbl_hint)
        title_box.addStretch()
        header.addLayout(title_box)

        self.step_btns: list[QPushButton] = []
        nav_dots = QHBoxLayout()
        nav_dots.setSpacing(4)
        for idx, (name, _) in enumerate(PAGE_META):
            btn = QPushButton(name)
            btn.setObjectName("stepBtn")
            btn.setCursor(Qt.PointingHandCursor)
            btn.clicked.connect(lambda _=False, i=idx: self.go_to_page(i))
            nav_dots.addWidget(btn)
            self.step_btns.append(btn)
        header.addLayout(nav_dots)
        shell_lay.addLayout(header)

        # 单页翻页堆叠视图（每次仅显示 1 页，不一口气滚动全部）
        self.stack = QStackedWidget()
        self.stack.addWidget(self._wrap_scroll(self._build_page0_cover()))
        self.stack.addWidget(self._wrap_scroll(self._build_page1()))
        self.stack.addWidget(self._wrap_scroll(self._build_page2()))
        self.stack.addWidget(self._wrap_scroll(self._build_page3()))
        self.stack.addWidget(self._wrap_scroll(self._build_page4()))
        self.stack.addWidget(self._wrap_scroll(self._build_page5()))
        self.stack.addWidget(self._wrap_scroll(self._build_page6()))
        shell_lay.addWidget(self.stack, 1)

        # 极简底部翻页栏
        footer = QHBoxLayout()
        self.lbl_status = QLabel("已自动暂存到本地")
        self.lbl_status.setObjectName("statusLabel")
        btn_reset = QPushButton("清空重填")
        btn_reset.setObjectName("subtleBtn")
        btn_reset.setCursor(Qt.PointingHandCursor)
        btn_reset.clicked.connect(self.reset_all)

        self.btn_prev = QPushButton("上一页")
        self.btn_prev.setObjectName("ghostBtn")
        self.btn_prev.setCursor(Qt.PointingHandCursor)
        self.btn_prev.clicked.connect(lambda: self.go_to_page(self.stack.currentIndex() - 1))

        self.lbl_counter = QLabel("1 / 7")
        self.lbl_counter.setObjectName("statusLabel")

        self.btn_next = QPushButton("下一页")
        self.btn_next.setObjectName("primaryBtn")
        self.btn_next.setCursor(Qt.PointingHandCursor)
        self.btn_next.clicked.connect(lambda: self.go_to_page(self.stack.currentIndex() + 1))

        footer.addWidget(self.lbl_status)
        footer.addWidget(btn_reset)
        footer.addStretch()
        footer.addWidget(self.btn_prev)
        footer.addWidget(self.lbl_counter)
        footer.addWidget(self.btn_next)
        shell_lay.addLayout(footer)

    def _wrap_scroll(self, content: QWidget) -> QScrollArea:
        sa = QScrollArea()
        sa.setWidgetResizable(True)
        sa.setFrameShape(QFrame.NoFrame)
        sa.setWidget(content)
        return sa

    # ==================== 封面 ====================
    def _build_page0_cover(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(0, 48, 0, 20)
        lay.setAlignment(Qt.AlignTop | Qt.AlignHCenter)

        tbl, grid = make_table_frame()
        tbl.setFixedWidth(560)

        self.cover_member_id = QLineEdit()
        self.cover_member_id.setObjectName("plainCellInput")
        self.cover_member_id.setAlignment(Qt.AlignCenter)
        self.cover_member_id.setFont(QFont("Times New Roman", 11))
        self.cover_member_id.setPlaceholderText("请输入发展团员编号")
        self.cover_member_id.textChanged.connect(self._schedule_save)

        id_box = QVBoxLayout()
        id_box.setSpacing(2)
        id_box.addWidget(self.cover_member_id)
        id_box.addWidget(make_note("请根据团委信息自行填入", Qt.AlignCenter))

        self.cover_name = QLineEdit()
        self.cover_name.setObjectName("plainCellInput")
        self.cover_name.setAlignment(Qt.AlignCenter)
        self.cover_name.setPlaceholderText("请输入申请人姓名")
        self.cover_name.textChanged.connect(self._on_applicant_name_changed)

        name_box = QVBoxLayout()
        name_box.setSpacing(2)
        name_box.addWidget(self.cover_name)

        grid.addWidget(make_cell(make_label("发展团员编号："), "label"), 0, 0)
        grid.addWidget(make_cell(id_box), 0, 1)
        grid.addWidget(make_cell(make_label("申请人姓名："), "label"), 1, 0)
        grid.addWidget(make_cell(name_box), 1, 1)
        grid.setColumnStretch(0, 35)
        grid.setColumnStretch(1, 65)

        lay.addWidget(tbl)
        lay.addStretch()
        return page

    # ==================== 第一页 ====================
    def _build_page1(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(0, 4, 4, 12)

        tbl, grid = make_table_frame()

        # Row 0: 姓名 / 性别
        self.p1_name_sync = make_label("（由封面自动填入）", Qt.AlignCenter)
        gender_box = QHBoxLayout()
        gender_box.setAlignment(Qt.AlignCenter)
        gender_box.setSpacing(18)
        self.rb_male = QRadioButton("男")
        self.rb_female = QRadioButton("女")
        self.gender_group = QButtonGroup(self)
        self.gender_group.addButton(self.rb_male)
        self.gender_group.addButton(self.rb_female)
        self.rb_male.toggled.connect(self._schedule_save)
        self.rb_female.toggled.connect(self._schedule_save)
        gender_box.addWidget(self.rb_male)
        gender_box.addWidget(self.rb_female)

        grid.addWidget(make_cell(make_label("姓名："), "label"), 0, 0)
        grid.addWidget(make_cell(self.p1_name_sync, "sync"), 0, 1)
        grid.addWidget(make_cell(make_label("性别："), "label"), 0, 2)
        grid.addWidget(make_cell(gender_box), 0, 3)

        # Row 1: 民族 / 出生年月
        self.p1_ethnicity = QLineEdit()
        self.p1_ethnicity.setObjectName("plainCellInput")
        self.p1_ethnicity.setAlignment(Qt.AlignCenter)
        self.p1_ethnicity.setPlaceholderText("如：汉族")
        self.p1_ethnicity.setCompleter(QCompleter(ETHNICITIES, self))
        self.p1_ethnicity.textChanged.connect(self._schedule_save)

        birth_wrap = QVBoxLayout()
        birth_wrap.setSpacing(2)
        birth_row = QHBoxLayout()
        birth_row.setAlignment(Qt.AlignCenter)
        birth_row.setSpacing(4)
        self.p1_birth_y = QLineEdit()
        self.p1_birth_y.setFixedWidth(54)
        self.p1_birth_y.setMaxLength(4)
        self.p1_birth_y.setAlignment(Qt.AlignCenter)
        self.p1_birth_y.setPlaceholderText("年份")
        self.p1_birth_m = NoZeroLineEdit(12, width=36, placeholder="月")
        self.p1_birth_y.textChanged.connect(self._schedule_save)
        self.p1_birth_m.textChanged.connect(self._schedule_save)
        birth_row.addWidget(self.p1_birth_y)
        birth_row.addWidget(QLabel("年"))
        birth_row.addWidget(self.p1_birth_m)
        birth_row.addWidget(QLabel("月"))
        birth_wrap.addLayout(birth_row)
        birth_wrap.addWidget(make_note("月份仅填数字，不补0（如 5）", Qt.AlignCenter))

        grid.addWidget(make_cell(make_label("民族："), "label"), 1, 0)
        grid.addWidget(make_cell(self.p1_ethnicity), 1, 1)
        grid.addWidget(make_cell(make_label("出生年月："), "label"), 1, 2)
        grid.addWidget(make_cell(birth_wrap), 1, 3)

        # Row 2: 籍贯（三级联动） / 职业（固定）
        reg_wrap = QVBoxLayout()
        reg_wrap.setSpacing(4)
        reg_row = QHBoxLayout()
        reg_row.setSpacing(4)
        self.p1_prov = QComboBox()
        self.p1_city = QComboBox()
        self.p1_dist = QComboBox()
        self.p1_dist_custom = QLineEdit()
        self.p1_dist_custom.setPlaceholderText("手动输入区/县")
        self.p1_dist_custom.setVisible(False)
        self.p1_prov.currentIndexChanged.connect(self._on_prov_changed)
        self.p1_city.currentIndexChanged.connect(self._on_city_changed)
        self.p1_dist.currentIndexChanged.connect(self._on_dist_changed)
        self.p1_dist_custom.textChanged.connect(self._schedule_save)
        reg_row.addWidget(self.p1_prov, 1)
        reg_row.addWidget(self.p1_city, 1)
        reg_row.addWidget(self.p1_dist, 1)
        reg_wrap.addLayout(reg_row)
        reg_wrap.addWidget(self.p1_dist_custom)

        grid.addWidget(make_cell(make_label("籍贯："), "label"), 2, 0)
        grid.addWidget(make_cell(reg_wrap), 2, 1)
        grid.addWidget(make_cell(make_label("职业："), "label"), 2, 2)
        grid.addWidget(make_cell(make_label("大学生", Qt.AlignCenter), "fixed"), 2, 3)

        # Row 3: 联系电话 / 电子邮箱
        self.p1_phone = QLineEdit()
        self.p1_phone.setObjectName("plainCellInput")
        self.p1_phone.setAlignment(Qt.AlignCenter)
        self.p1_phone.setPlaceholderText("请输入联系电话")
        self.p1_phone.textChanged.connect(self._schedule_save)

        self.p1_email = QLineEdit()
        self.p1_email.setObjectName("plainCellInput")
        self.p1_email.setAlignment(Qt.AlignCenter)
        self.p1_email.setPlaceholderText("请输入电子邮箱")
        self.p1_email.textChanged.connect(self._schedule_save)

        grid.addWidget(make_cell(make_label("联系电话："), "label"), 3, 0)
        grid.addWidget(make_cell(self.p1_phone), 3, 1)
        grid.addWidget(make_cell(make_label("电子邮箱："), "label"), 3, 2)
        grid.addWidget(make_cell(self.p1_email), 3, 3)

        # Row 4: 居民身份证号码
        self.p1_id = QLineEdit()
        self.p1_id.setObjectName("plainCellInput")
        self.p1_id.setAlignment(Qt.AlignCenter)
        self.p1_id.setMaxLength(18)
        self.p1_id.setPlaceholderText("请输入18位居民身份证号码")
        self.p1_id.textChanged.connect(self._schedule_save)
        grid.addWidget(make_cell(make_label("居民身份证号码："), "label"), 4, 0)
        grid.addWidget(make_cell(self.p1_id), 4, 1, 1, 3)

        # Row 5: 单位（固定）
        grid.addWidget(make_cell(make_label("单位："), "label"), 5, 0)
        grid.addWidget(make_cell(make_label("南京医科大学", Qt.AlignCenter), "fixed"), 5, 1, 1, 3)

        # Row 6: 现居住地
        addr_box = QVBoxLayout()
        addr_box.setSpacing(2)
        self.p1_address = QLineEdit()
        self.p1_address.setObjectName("plainCellInput")
        self.p1_address.setAlignment(Qt.AlignCenter)
        self.p1_address.setPlaceholderText("请输入现居住地")
        self.p1_address.textChanged.connect(self._schedule_save)
        addr_box.addWidget(self.p1_address)
        addr_box.addWidget(make_note("可以填写宿舍/家庭住址", Qt.AlignCenter))
        grid.addWidget(make_cell(make_label("现居住地："), "label"), 6, 0)
        grid.addWidget(make_cell(addr_box), 6, 1, 1, 3)

        # Row 7–8: 本人经历表头
        grid.addWidget(make_cell(make_label("本人经历", Qt.AlignCenter), "label"), 7, 0, 1, 4)
        grid.addWidget(make_cell(make_label("何年何月至何年何月", Qt.AlignCenter), "label"), 8, 0)
        grid.addWidget(make_cell(make_label("在何地、何单位、任何职", Qt.AlignCenter), "label"), 8, 1, 1, 2)
        grid.addWidget(make_cell(make_label("证明人", Qt.AlignCenter), "label"), 8, 3)

        # Row 9–11: 本人经历前 3 行
        placeholders = ["如：XX省 XX市 XX小学 学生", "如：XX省 XX市 XX中学 学生", "如：XX省 XX市 XX高级中学 学生"]
        for i in range(3):
            row_idx = 9 + i
            t_lay = QHBoxLayout()
            t_lay.setAlignment(Qt.AlignCenter)
            t_lay.setSpacing(2)
            sy = QLineEdit()
            sy.setFixedWidth(44)
            sy.setMaxLength(4)
            sy.setAlignment(Qt.AlignCenter)
            sy.setPlaceholderText("年")
            sm = NoZeroLineEdit(12, width=28, placeholder="月")
            ey = QLineEdit()
            ey.setFixedWidth(44)
            ey.setMaxLength(4)
            ey.setAlignment(Qt.AlignCenter)
            ey.setPlaceholderText("年")
            em = NoZeroLineEdit(12, width=28, placeholder="月")
            for w in (sy, sm, ey, em):
                w.textChanged.connect(self._schedule_save)
            t_lay.addWidget(sy)
            t_lay.addWidget(QLabel("年"))
            t_lay.addWidget(sm)
            t_lay.addWidget(QLabel("月至"))
            t_lay.addWidget(ey)
            t_lay.addWidget(QLabel("年"))
            t_lay.addWidget(em)
            t_lay.addWidget(QLabel("月"))

            detail = QLineEdit()
            detail.setObjectName("plainCellInput")
            detail.setAlignment(Qt.AlignCenter)
            detail.setPlaceholderText(placeholders[i])
            detail.textChanged.connect(self._schedule_save)

            witness = QLineEdit()
            witness.setObjectName("plainCellInput")
            witness.setAlignment(Qt.AlignCenter)
            witness.setPlaceholderText("老师姓名")
            witness.textChanged.connect(self._schedule_save)

            self._p1_exp_rows.append({
                "sy": sy, "sm": sm, "ey": ey, "em": em,
                "detail": detail, "witness": witness,
            })

            grid.addWidget(make_cell(t_lay, padding=(4, 5, 4, 5)), row_idx, 0)
            grid.addWidget(make_cell(detail), row_idx, 1, 1, 2)
            grid.addWidget(make_cell(witness), row_idx, 3)

        # Row 12: 本人经历最后一行（中间列固定不可改动）
        last_t = QHBoxLayout()
        last_t.setAlignment(Qt.AlignCenter)
        last_t.setSpacing(3)
        self.p1_last_sy = QLineEdit()
        self.p1_last_sy.setFixedWidth(48)
        self.p1_last_sy.setMaxLength(4)
        self.p1_last_sy.setAlignment(Qt.AlignCenter)
        self.p1_last_sy.setPlaceholderText("年")
        self.p1_last_sm = NoZeroLineEdit(12, width=30, placeholder="月")
        self.p1_last_sy.textChanged.connect(self._schedule_save)
        self.p1_last_sm.textChanged.connect(self._schedule_save)
        last_t.addWidget(self.p1_last_sy)
        last_t.addWidget(QLabel("年"))
        last_t.addWidget(self.p1_last_sm)
        last_t.addWidget(QLabel("月至今"))

        self.p1_last_witness = QLineEdit()
        self.p1_last_witness.setObjectName("plainCellInput")
        self.p1_last_witness.setAlignment(Qt.AlignCenter)
        self.p1_last_witness.setPlaceholderText("老师姓名")
        self.p1_last_witness.textChanged.connect(self._schedule_save)

        grid.addWidget(make_cell(last_t), 12, 0)
        grid.addWidget(
            make_cell(
                make_label("江苏省南京市南京医科大学\n第二临床医学院五年制临床医学专业学生", Qt.AlignCenter),
                "fixed",
            ),
            12, 1, 1, 2,
        )
        grid.addWidget(make_cell(self.p1_last_witness), 12, 3)

        grid.setColumnStretch(0, 26)
        grid.setColumnStretch(1, 28)
        grid.setColumnStretch(2, 20)
        grid.setColumnStretch(3, 26)

        lay.addWidget(tbl)
        lay.addStretch()
        return page

    # ==================== 第二页 ====================
    def _build_page2(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(0, 4, 4, 12)
        lay.setSpacing(8)

        tbl, grid = make_table_frame()
        headers = ["时间", "地点", "内容", "学时", "证明人"]
        for col, text in enumerate(headers):
            grid.addWidget(make_cell(make_label(text, Qt.AlignCenter), "label"), 0, col)

        for i in range(8):
            r = i + 1
            t_lay = QHBoxLayout()
            t_lay.setAlignment(Qt.AlignCenter)
            t_lay.setSpacing(2)
            cy = QLineEdit()
            cy.setFixedWidth(46)
            cy.setMaxLength(4)
            cy.setAlignment(Qt.AlignCenter)
            cy.setPlaceholderText("年")
            cm = NoZeroLineEdit(12, width=28, placeholder="月")
            cd = NoZeroLineEdit(31, width=28, placeholder="日")
            for w in (cy, cm, cd):
                w.textChanged.connect(self._schedule_save)
            t_lay.addWidget(cy)
            t_lay.addWidget(QLabel("年"))
            t_lay.addWidget(cm)
            t_lay.addWidget(QLabel("月"))
            t_lay.addWidget(cd)
            t_lay.addWidget(QLabel("日"))

            c_lay = QHBoxLayout()
            c_lay.setSpacing(2)
            c_lay.addWidget(QLabel(f"第{i + 1}讲：《"))
            content = QLineEdit()
            content.setPlaceholderText("请输入讲课主题")
            content.textChanged.connect(self._schedule_save)
            c_lay.addWidget(content, 1)
            c_lay.addWidget(QLabel("》"))

            hours = QComboBox()
            hours.addItems(["1", "2", "3", "4"])
            hours.currentIndexChanged.connect(self._schedule_save)

            witness = QComboBox()
            witness.setEditable(True)
            witness.setInsertPolicy(QComboBox.NoInsert)
            witness.lineEdit().setPlaceholderText("填写或选择")
            witness.lineEdit().setAlignment(Qt.AlignCenter)
            witness.editTextChanged.connect(self._on_p2_witness_changed)

            self._p2_course_rows.append({
                "y": cy, "m": cm, "d": cd,
                "content": content, "hours": hours, "witness": witness,
            })

            grid.addWidget(make_cell(t_lay, padding=(4, 5, 4, 5)), r, 0)
            grid.addWidget(make_cell(make_label("南京医科大学", Qt.AlignCenter), "fixed"), r, 1)
            grid.addWidget(make_cell(c_lay, padding=(6, 5, 6, 5)), r, 2)
            grid.addWidget(make_cell(hours, padding=(6, 5, 6, 5)), r, 3)
            grid.addWidget(make_cell(witness, padding=(6, 5, 6, 5)), r, 4)

        grid.setColumnStretch(0, 24)
        grid.setColumnStretch(1, 15)
        grid.setColumnStretch(2, 37)
        grid.setColumnStretch(3, 8)
        grid.setColumnStretch(4, 16)

        lay.addWidget(tbl)
        lay.addWidget(make_note("提示：月份与日期仅填数字不补0；填入任意证明人后，其余行下拉框会自动出现历史记录，可直接点选或手动输入新姓名。"))
        lay.addStretch()
        return page

    # ==================== 第三页 ====================
    def _build_page3(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(0, 4, 4, 12)

        tbl, grid = make_table_frame()

        # Row 0: 奖励（添加模式）
        award_container = QVBoxLayout()
        award_container.setSpacing(6)
        self.award_list_lay = QVBoxLayout()
        self.award_list_lay.setSpacing(4)
        award_container.addLayout(self.award_list_lay)

        add_bar = QHBoxLayout()
        btn_add = QPushButton("+ 添加一条奖励")
        btn_add.setObjectName("linkBtn")
        btn_add.setCursor(Qt.PointingHandCursor)
        btn_add.clicked.connect(lambda: self._add_award_row())
        add_bar.addWidget(btn_add)
        add_bar.addWidget(make_note("若不填写任何奖励，输出时将自动默认为“无”"))
        add_bar.addStretch()
        award_container.addLayout(add_bar)
        award_container.addStretch()

        grid.addWidget(make_cell(make_label("何时何地何原因\n受过何种奖励", Qt.AlignCenter), "label"), 0, 0)
        grid.addWidget(make_cell(award_container, padding=(12, 10, 12, 10)), 0, 1)

        # Row 1: 处分
        pun_lay = QVBoxLayout()
        pun_lay.setSpacing(4)
        self.p3_punishment = QPlainTextEdit()
        self.p3_punishment.setFixedHeight(105)
        self.p3_punishment.setPlaceholderText("如无处分可不填（不填写时默认输出为“无”）")
        self.p3_punishment.textChanged.connect(self._schedule_save)
        pun_lay.addWidget(self.p3_punishment)
        pun_lay.addWidget(make_note("不填写时默认输出为“无”"))
        grid.addWidget(make_cell(make_label("何时何地何原因\n受过何种处分", Qt.AlignCenter), "label"), 1, 0)
        grid.addWidget(make_cell(pun_lay, padding=(10, 8, 10, 8)), 1, 1)

        # Row 2: 需要向团组织说明的问题
        rem_lay = QVBoxLayout()
        rem_lay.setSpacing(4)
        self.p3_remarks = QPlainTextEdit()
        self.p3_remarks.setFixedHeight(105)
        self.p3_remarks.setPlaceholderText("如无需要说明的问题可不填（不填写时默认输出为“无”）")
        self.p3_remarks.textChanged.connect(self._schedule_save)
        rem_lay.addWidget(self.p3_remarks)
        rem_lay.addWidget(make_note("不填写时默认输出为“无”"))
        grid.addWidget(make_cell(make_label("需要向团组织\n说明的问题", Qt.AlignCenter), "label"), 2, 0)
        grid.addWidget(make_cell(rem_lay, padding=(10, 8, 10, 8)), 2, 1)

        grid.setColumnStretch(0, 24)
        grid.setColumnStretch(1, 76)
        grid.setRowMinimumHeight(0, 175)

        lay.addWidget(tbl)
        lay.addStretch()
        return page

    # ==================== 第四页 ====================
    def _build_page4(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(0, 4, 4, 12)

        tbl, grid = make_table_frame()
        grid.addWidget(make_cell(make_label("入团志愿"), "label"), 0, 0)

        body_lay = QVBoxLayout()
        body_lay.setSpacing(6)

        def make_doc_line(txt: str) -> QLabel:
            lbl = make_label(txt)
            lbl.setContentsMargins(10, 0, 10, 0)
            return lbl

        body_lay.addWidget(make_doc_line("\u3000\u3000我志愿加入中国共产主义青年团。"))

        self.p4_body = IndentedPlainTextEdit()
        self.p4_body.setMinimumHeight(210)
        self.p4_body.setPlaceholderText("请在此填写正文内容（字数不限，每段首行自动空两格，抬头与落款位置固定不变）")
        self.p4_body.textChanged.connect(self._schedule_save)
        body_lay.addWidget(self.p4_body)

        body_lay.addWidget(make_doc_line("\u3000\u3000请团组织考验、监督。"))
        body_lay.addWidget(make_doc_line("\u3000\u3000此致"))
        body_lay.addWidget(make_doc_line("敬礼!"))
        grid.addWidget(make_cell(body_lay, padding=(16, 12, 16, 12)), 1, 0)

        sign_wrap = QVBoxLayout()
        sign_wrap.setSpacing(6)
        r1 = QHBoxLayout()
        r1.addStretch()
        r1.addWidget(QLabel("本人签名："))
        self.p4_name_sync = QLabel("（由封面自动同步）")
        r1.addWidget(self.p4_name_sync)

        r2 = QHBoxLayout()
        r2.addStretch()
        self.p4_y = QLineEdit()
        self.p4_y.setFixedWidth(54)
        self.p4_y.setMaxLength(4)
        self.p4_y.setAlignment(Qt.AlignCenter)
        self.p4_y.setPlaceholderText("年份")
        self.p4_m = NoZeroLineEdit(12, width=36, placeholder="月")
        self.p4_d = NoZeroLineEdit(31, width=36, placeholder="日")
        self.p4_y.textChanged.connect(self._on_shared_ym_changed)
        self.p4_m.textChanged.connect(self._on_shared_ym_changed)
        self.p4_d.textChanged.connect(self._schedule_save)
        r2.addWidget(self.p4_y)
        r2.addWidget(QLabel("年"))
        r2.addWidget(self.p4_m)
        r2.addWidget(QLabel("月"))
        r2.addWidget(self.p4_d)
        r2.addWidget(QLabel("日"))

        sign_wrap.addLayout(r1)
        sign_wrap.addLayout(r2)
        sign_wrap.addWidget(make_note("此处的年、月将自动同步至第五页及第六页右下角日期", Qt.AlignRight))
        grid.addWidget(make_cell(sign_wrap, padding=(16, 10, 16, 10)), 2, 0)

        lay.addWidget(tbl)
        lay.addStretch()
        return page

    # ==================== 第五页 ====================
    def _build_page5(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(0, 4, 4, 12)

        tbl, grid = make_table_frame()

        # ---------- 第一介绍人 ----------
        self.p5_i1_name = QLineEdit()
        self.p5_i1_name.setObjectName("plainCellInput")
        self.p5_i1_name.setPlaceholderText("第一介绍人姓名")
        self.p5_i1_name.textChanged.connect(self._on_p5_changed)

        self.p5_i1_phone = QLineEdit()
        self.p5_i1_phone.setObjectName("plainCellInput")
        self.p5_i1_phone.setPlaceholderText("第一介绍人联系电话")
        self.p5_i1_phone.textChanged.connect(self._schedule_save)

        grid.addWidget(make_cell(make_label("姓名"), "label"), 0, 0)
        grid.addWidget(make_cell(self.p5_i1_name), 0, 1)
        grid.addWidget(make_cell(make_label("联系电话"), "label"), 0, 2)
        grid.addWidget(make_cell(self.p5_i1_phone), 0, 3)

        u1_lay = QHBoxLayout()
        u1_lay.setSpacing(6)
        u1_lay.addWidget(QLabel("江苏省南京市南京医科大学第二临床医学院"))
        self.p5_i1_type = QComboBox()
        self.p5_i1_type.addItem("辅导员", "counselor")
        self.p5_i1_type.addItem("团支部职务（自定义）", "branch")
        self.p5_i1_type.currentIndexChanged.connect(self._on_p5_changed)
        u1_lay.addWidget(self.p5_i1_type)

        self.p5_i1_branch_widget = QWidget()
        b1_lay = QHBoxLayout(self.p5_i1_branch_widget)
        b1_lay.setContentsMargins(0, 0, 0, 0)
        b1_lay.setSpacing(3)
        self.p5_i1_grade = QLineEdit()
        self.p5_i1_grade.setFixedWidth(46)
        self.p5_i1_grade.setPlaceholderText("年级")
        self.p5_i1_cls = QLineEdit()
        self.p5_i1_cls.setFixedWidth(36)
        self.p5_i1_cls.setPlaceholderText("班")
        self.p5_i1_role = QLineEdit()
        self.p5_i1_role.setFixedWidth(74)
        self.p5_i1_role.setPlaceholderText("职务")
        for w in (self.p5_i1_grade, self.p5_i1_cls, self.p5_i1_role):
            w.textChanged.connect(self._schedule_save)
        b1_lay.addWidget(self.p5_i1_grade)
        b1_lay.addWidget(QLabel("级五年制临床医学专业"))
        b1_lay.addWidget(self.p5_i1_cls)
        b1_lay.addWidget(QLabel("班团支部"))
        b1_lay.addWidget(self.p5_i1_role)
        u1_lay.addWidget(self.p5_i1_branch_widget)
        u1_lay.addStretch()

        grid.addWidget(make_cell(make_label("单位"), "label"), 1, 0)
        grid.addWidget(make_cell(u1_lay), 1, 1, 1, 3)

        body1_lay = QVBoxLayout()
        body1_lay.setSpacing(4)
        self.p5_i1_prefix = make_label("作为任课老师和培养联系人，", bold=False)
        self.p5_i1_body = QPlainTextEdit()
        self.p5_i1_body.setFixedHeight(86)
        self.p5_i1_body.setPlaceholderText("请接续填写第一介绍人意见正文")
        self.p5_i1_body.textChanged.connect(self._schedule_save)
        body1_lay.addWidget(self.p5_i1_prefix)
        body1_lay.addWidget(self.p5_i1_body)
        grid.addWidget(make_cell(body1_lay, padding=(12, 8, 12, 8)), 2, 0, 1, 4)

        s1_lay = QHBoxLayout()
        s1_lay.addStretch()
        s1_lay.addWidget(QLabel("介绍人签名："))
        self.p5_i1_sign = QLabel("（自动同步姓名）")
        s1_lay.addWidget(self.p5_i1_sign)
        s1_lay.addSpacing(28)
        self.p5_i1_ym = QLabel("____年__月")
        self.p5_i1_d = NoZeroLineEdit(31, width=36, placeholder="日")
        self.p5_i1_d.textChanged.connect(self._schedule_save)
        s1_lay.addWidget(self.p5_i1_ym)
        s1_lay.addWidget(self.p5_i1_d)
        s1_lay.addWidget(QLabel("日"))
        grid.addWidget(make_cell(s1_lay), 3, 0, 1, 4)

        # ---------- 第二介绍人 ----------
        self.p5_i2_name = QLineEdit()
        self.p5_i2_name.setObjectName("plainCellInput")
        self.p5_i2_name.setPlaceholderText("第二介绍人姓名")
        self.p5_i2_name.textChanged.connect(self._on_p5_changed)

        self.p5_i2_phone = QLineEdit()
        self.p5_i2_phone.setObjectName("plainCellInput")
        self.p5_i2_phone.setPlaceholderText("第二介绍人联系电话")
        self.p5_i2_phone.textChanged.connect(self._schedule_save)

        grid.addWidget(make_cell(make_label("姓名"), "label"), 4, 0)
        grid.addWidget(make_cell(self.p5_i2_name), 4, 1)
        grid.addWidget(make_cell(make_label("联系电话"), "label"), 4, 2)
        grid.addWidget(make_cell(self.p5_i2_phone), 4, 3)

        u2_lay = QHBoxLayout()
        u2_lay.setSpacing(6)
        u2_lay.addWidget(QLabel("江苏省南京市南京医科大学第二临床医学院"))
        self.p5_i2_type = QComboBox()
        self.p5_i2_type.addItem("团支部职务（自定义）", "branch")
        self.p5_i2_type.addItem("辅导员", "counselor")
        self.p5_i2_type.currentIndexChanged.connect(self._on_p5_changed)
        u2_lay.addWidget(self.p5_i2_type)

        self.p5_i2_branch_widget = QWidget()
        b2_lay = QHBoxLayout(self.p5_i2_branch_widget)
        b2_lay.setContentsMargins(0, 0, 0, 0)
        b2_lay.setSpacing(3)
        self.p5_i2_grade = QLineEdit()
        self.p5_i2_grade.setFixedWidth(46)
        self.p5_i2_grade.setPlaceholderText("年级")
        self.p5_i2_cls = QLineEdit()
        self.p5_i2_cls.setFixedWidth(36)
        self.p5_i2_cls.setPlaceholderText("班")
        self.p5_i2_role = QLineEdit()
        self.p5_i2_role.setFixedWidth(74)
        self.p5_i2_role.setPlaceholderText("职务")
        for w in (self.p5_i2_grade, self.p5_i2_cls, self.p5_i2_role):
            w.textChanged.connect(self._schedule_save)
        b2_lay.addWidget(self.p5_i2_grade)
        b2_lay.addWidget(QLabel("级五年制临床医学专业"))
        b2_lay.addWidget(self.p5_i2_cls)
        b2_lay.addWidget(QLabel("班团支部"))
        b2_lay.addWidget(self.p5_i2_role)
        u2_lay.addWidget(self.p5_i2_branch_widget)
        u2_lay.addStretch()

        grid.addWidget(make_cell(make_label("单位"), "label"), 5, 0)
        grid.addWidget(make_cell(u2_lay), 5, 1, 1, 3)

        body2_lay = QVBoxLayout()
        body2_lay.setSpacing(4)
        self.p5_i2_prefix = make_label("我同意第一介绍人（待填）的意见，", bold=False)
        self.p5_i2_body = QPlainTextEdit()
        self.p5_i2_body.setFixedHeight(86)
        self.p5_i2_body.setPlaceholderText("请接续填写第二介绍人意见正文")
        self.p5_i2_body.textChanged.connect(self._schedule_save)
        body2_lay.addWidget(self.p5_i2_prefix)
        body2_lay.addWidget(self.p5_i2_body)
        grid.addWidget(make_cell(body2_lay, padding=(12, 8, 12, 8)), 6, 0, 1, 4)

        s2_lay = QHBoxLayout()
        s2_lay.addStretch()
        s2_lay.addWidget(QLabel("介绍人签名："))
        self.p5_i2_sign = QLabel("（自动同步姓名）")
        s2_lay.addWidget(self.p5_i2_sign)
        s2_lay.addSpacing(28)
        self.p5_i2_ym = QLabel("____年__月")
        self.p5_i2_d = NoZeroLineEdit(31, width=36, placeholder="日")
        self.p5_i2_d.textChanged.connect(self._schedule_save)
        s2_lay.addWidget(self.p5_i2_ym)
        s2_lay.addWidget(self.p5_i2_d)
        s2_lay.addWidget(QLabel("日"))
        grid.addWidget(make_cell(s2_lay), 7, 0, 1, 4)

        grid.setColumnStretch(0, 13)
        grid.setColumnStretch(1, 35)
        grid.setColumnStretch(2, 13)
        grid.setColumnStretch(3, 39)

        lay.addWidget(tbl)
        lay.addStretch()
        return page

    # ==================== 第六页（含输出按键） ====================
    def _build_page6(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(0, 4, 4, 12)
        lay.setSpacing(14)

        tbl, grid = make_table_frame()
        grid.addWidget(make_cell(make_label("第六页（支部大会决议）"), "label"), 0, 0)

        doc_lay = QVBoxLayout()
        doc_lay.setSpacing(8)

        # 第一句
        line1 = QHBoxLayout()
        line1.setSpacing(4)
        line1.addWidget(QLabel("        我支部于"))
        self.p6_my = QLineEdit()
        self.p6_my.setFixedWidth(50)
        self.p6_my.setMaxLength(4)
        self.p6_my.setAlignment(Qt.AlignCenter)
        self.p6_my.setPlaceholderText("年份")
        self.p6_mm = NoZeroLineEdit(12, width=34, placeholder="月")
        self.p6_md = NoZeroLineEdit(31, width=34, placeholder="日")
        for w in (self.p6_my, self.p6_mm, self.p6_md):
            w.textChanged.connect(self._schedule_save)
        line1.addWidget(self.p6_my)
        line1.addWidget(QLabel("年"))
        line1.addWidget(self.p6_mm)
        line1.addWidget(QLabel("月"))
        line1.addWidget(self.p6_md)
        line1.addWidget(QLabel("日召开支部大会，讨论"))
        self.p6_name_sync1 = QLabel("（申请人姓名）")
        line1.addWidget(self.p6_name_sync1)
        line1.addWidget(QLabel("的入团问题。会议认为（发展对象的主要表现）："))
        line1.addStretch()
        doc_lay.addLayout(line1)

        # 正文（自动另起一行空两格）
        self.p6_perf = IndentedPlainTextEdit()
        self.p6_perf.setFixedHeight(115)
        self.p6_perf.setPlaceholderText("请按规范填写发展对象的主要表现（输出时自动在冒号后另起一行并空两格）")
        self.p6_perf.textChanged.connect(self._schedule_save)
        doc_lay.addWidget(self.p6_perf)

        # 人数与票数（拆成两行防止小屏挤出）
        vote1 = QHBoxLayout()
        vote1.setSpacing(4)
        vote1.addWidget(QLabel("        本支部应到团员"))
        self.p6_should = QLineEdit()
        self.p6_actual = QLineEdit()
        self.p6_voting = QLineEdit()
        self.p6_approve = QLineEdit()
        self.p6_oppose = QLineEdit()
        self.p6_abstain = QLineEdit()
        for w in (self.p6_should, self.p6_actual, self.p6_voting, self.p6_approve, self.p6_oppose, self.p6_abstain):
            w.setFixedWidth(44)
            w.setAlignment(Qt.AlignCenter)
            w.setPlaceholderText("数")
            w.textChanged.connect(self._on_vote_changed)
        vote1.addWidget(self.p6_should)
        vote1.addWidget(QLabel("名，实到团员"))
        vote1.addWidget(self.p6_actual)
        vote1.addWidget(QLabel("名，有表决权的团员"))
        vote1.addWidget(self.p6_voting)
        vote1.addWidget(QLabel("名。"))
        vote1.addStretch()
        doc_lay.addLayout(vote1)

        vote2 = QHBoxLayout()
        vote2.setSpacing(4)
        vote2.addWidget(QLabel("        经无记名投票表决，赞成票"))
        vote2.addWidget(self.p6_approve)
        vote2.addWidget(QLabel("张，反对票"))
        vote2.addWidget(self.p6_oppose)
        vote2.addWidget(QLabel("张，弃权票"))
        vote2.addWidget(self.p6_abstain)
        vote2.addWidget(QLabel("张，大会同意吸收"))
        self.p6_name_sync2 = QLabel("（申请人姓名）")
        vote2.addWidget(self.p6_name_sync2)
        vote2.addWidget(QLabel("为共青团员。"))
        vote2.addStretch()
        doc_lay.addLayout(vote2)

        self.lbl_vote_warn = QLabel("")
        self.lbl_vote_warn.setObjectName("voteWarn")
        self.lbl_vote_warn.setVisible(False)
        doc_lay.addWidget(self.lbl_vote_warn)

        # 支部名称
        branch_row = QHBoxLayout()
        branch_row.setSpacing(4)
        branch_row.addWidget(QLabel("        支部名称：第二临床医学院"))
        self.p6_b_grade = QLineEdit()
        self.p6_b_grade.setFixedWidth(52)
        self.p6_b_grade.setAlignment(Qt.AlignCenter)
        self.p6_b_grade.setPlaceholderText("年级")
        self.p6_b_cls = QLineEdit()
        self.p6_b_cls.setFixedWidth(42)
        self.p6_b_cls.setAlignment(Qt.AlignCenter)
        self.p6_b_cls.setPlaceholderText("班")
        self.p6_b_grade.textChanged.connect(self._schedule_save)
        self.p6_b_cls.textChanged.connect(self._schedule_save)
        branch_row.addWidget(self.p6_b_grade)
        branch_row.addWidget(QLabel("级五年制临床医学专业"))
        branch_row.addWidget(self.p6_b_cls)
        branch_row.addWidget(QLabel("班团支部"))
        branch_row.addStretch()
        doc_lay.addLayout(branch_row)

        # 支部书记签名与右下角日期
        sig_row = QHBoxLayout()
        sig_row.setSpacing(4)
        sig_row.addWidget(QLabel("        支部书记签名："))
        self.p6_sec = QLineEdit()
        self.p6_sec.setFixedWidth(120)
        self.p6_sec.setPlaceholderText("支部书记姓名")
        self.p6_sec.textChanged.connect(self._schedule_save)
        sig_row.addWidget(self.p6_sec)
        sig_row.addStretch()
        self.p6_sign_ym = QLabel("____年__月")
        self.p6_sign_d = NoZeroLineEdit(31, width=36, placeholder="日")
        self.p6_sign_d.textChanged.connect(self._schedule_save)
        sig_row.addWidget(self.p6_sign_ym)
        sig_row.addWidget(self.p6_sign_d)
        sig_row.addWidget(QLabel("日"))
        doc_lay.addLayout(sig_row)

        grid.addWidget(make_cell(doc_lay, padding=(14, 12, 14, 12)), 1, 0)
        lay.addWidget(tbl)

        # 第六页专属输出区
        exp_bar = QHBoxLayout()
        exp_bar.setSpacing(10)
        exp_bar.addWidget(QLabel("学号："))
        self.exp_sid = QLineEdit()
        self.exp_sid.setFixedWidth(130)
        self.exp_sid.setPlaceholderText("请输入学号")
        self.exp_sid.textChanged.connect(self._on_export_meta_changed)
        exp_bar.addWidget(self.exp_sid)

        exp_bar.addWidget(QLabel("姓名："))
        self.exp_sname = QLineEdit()
        self.exp_sname.setFixedWidth(96)
        self.exp_sname.setPlaceholderText("姓名")
        self.exp_sname.textEdited.connect(self._on_export_name_manual)
        self.exp_sname.textChanged.connect(self._on_export_meta_changed)
        exp_bar.addWidget(self.exp_sname)

        self.lbl_exp_preview = QLabel("输出文件名：学号姓名.xlsx")
        self.lbl_exp_preview.setObjectName("statusLabel")
        exp_bar.addWidget(self.lbl_exp_preview)
        exp_bar.addStretch()

        btn_export = QPushButton("输出")
        btn_export.setObjectName("primaryBtn")
        btn_export.setCursor(Qt.PointingHandCursor)
        btn_export.clicked.connect(self.handle_export)
        exp_bar.addWidget(btn_export)

        lay.addLayout(exp_bar)
        lay.addStretch()
        return page

    # ==================== 翻页与联动 ====================
    def go_to_page(self, idx: int):
        idx = max(0, min(len(PAGE_META) - 1, idx))
        self.stack.setCurrentIndex(idx)
        title, hint = PAGE_META[idx]
        self.lbl_title.setText(title)
        self.lbl_hint.setText(hint)
        self.lbl_counter.setText(f"{idx + 1} / {len(PAGE_META)}")
        self.btn_prev.setEnabled(idx > 0)
        self.btn_next.setVisible(idx < len(PAGE_META) - 1)
        for i, btn in enumerate(self.step_btns):
            btn.setProperty("active", i == idx)
            btn.style().unpolish(btn)
            btn.style().polish(btn)

    def _populate_provinces(self):
        self.p1_prov.blockSignals(True)
        self.p1_prov.clear()
        self.p1_prov.addItem("选择省/直辖市", "")
        for p in CHINA_REGIONS.keys():
            self.p1_prov.addItem(p, p)
        self.p1_prov.blockSignals(False)
        self._on_prov_changed()

    def _on_prov_changed(self):
        prov = self.p1_prov.currentData() or ""
        self.p1_city.blockSignals(True)
        self.p1_city.clear()
        self.p1_city.addItem("选择市", "")
        cities = list(CHINA_REGIONS.get(prov, {}).keys())
        for c in cities:
            self.p1_city.addItem(c, c)
        if len(cities) == 1:
            self.p1_city.setCurrentIndex(1)
        self.p1_city.blockSignals(False)
        self._on_city_changed()
        self._schedule_save()

    def _on_city_changed(self):
        prov = self.p1_prov.currentData() or ""
        city = self.p1_city.currentData() or ""
        self.p1_dist.blockSignals(True)
        self.p1_dist.clear()
        self.p1_dist.addItem("选择区/县", "")
        for d in CHINA_REGIONS.get(prov, {}).get(city, []):
            self.p1_dist.addItem(d, d)
        self.p1_dist.addItem("其他（手动输入）", "__OTHER__")
        self.p1_dist.blockSignals(False)
        self._on_dist_changed()
        self._schedule_save()

    def _on_dist_changed(self):
        is_other = self.p1_dist.currentData() == "__OTHER__"
        self.p1_dist_custom.setVisible(is_other)
        if not is_other:
            self.p1_dist_custom.clear()
        self._schedule_save()

    def _get_native_place(self) -> str:
        p = self.p1_prov.currentData() or ""
        c = self.p1_city.currentData() or ""
        d = self.p1_dist_custom.text().strip() if self.p1_dist.currentData() == "__OTHER__" else (self.p1_dist.currentData() or "")
        if not (p or c or d):
            return ""
        if p == c:
            return " ".join(x for x in (p, d) if x)
        return " ".join(x for x in (p, c, d) if x)

    def _on_p2_witness_changed(self):
        if self._loading:
            return
        history = []
        for row in self._p2_course_rows:
            t = row["witness"].currentText().strip()
            if t and t not in history:
                history.append(t)
        for row in self._p2_course_rows:
            cb: QComboBox = row["witness"]
            cur = cb.currentText()
            cb.blockSignals(True)
            cb.clear()
            for h in history:
                cb.addItem(h)
            cb.setEditText(cur)
            cb.blockSignals(False)
        self._schedule_save()

    def _add_award_row(self, data=None):
        row = AwardRowWidget(self._schedule_save, self._remove_award_row, data=data)
        self._award_rows.append(row)
        self.award_list_lay.addWidget(row)
        self._schedule_save()

    def _remove_award_row(self, row: AwardRowWidget):
        if row in self._award_rows:
            self._award_rows.remove(row)
            self.award_list_lay.removeWidget(row)
            row.deleteLater()
            self._schedule_save()

    def _on_applicant_name_changed(self):
        name = self.cover_name.text().strip()
        self.p1_name_sync.setText(name or "（由封面自动填入）")
        self.p4_name_sync.setText(name or "（由封面自动同步）")
        self.p6_name_sync1.setText(name or "（申请人姓名）")
        self.p6_name_sync2.setText(name or "（申请人姓名）")
        if not self._export_name_manual:
            self.exp_sname.setText(name)
        self._on_export_meta_changed()
        self._schedule_save()

    def _on_shared_ym_changed(self):
        y = self.p4_y.text().strip() or "____"
        m = strip_zero(self.p4_m.text()) or "__"
        txt = f"{y}年{m}月"
        self.p5_i1_ym.setText(txt)
        self.p5_i2_ym.setText(txt)
        self.p6_sign_ym.setText(txt)
        self._schedule_save()

    def _on_p5_changed(self):
        t1 = self.p5_i1_type.currentData()
        self.p5_i1_branch_widget.setVisible(t1 == "branch")
        self.p5_i1_prefix.setText(
            "作为任课老师和培养联系人，" if t1 == "counselor" else "作为培养联系人，"
        )
        t2 = self.p5_i2_type.currentData()
        self.p5_i2_branch_widget.setVisible(t2 == "branch")

        n1 = self.p5_i1_name.text().strip()
        n2 = self.p5_i2_name.text().strip()
        self.p5_i1_sign.setText(n1 or "（自动同步姓名）")
        self.p5_i2_sign.setText(n2 or "（自动同步姓名）")
        self.p5_i2_prefix.setText(f"我同意第一介绍人{n1 or '（待填第一介绍人姓名）'}的意见，")
        self._schedule_save()

    def _on_vote_changed(self):
        def to_int(ed: QLineEdit):
            s = ed.text().strip()
            return int(s) if s.isdigit() else None

        should, actual, voting = to_int(self.p6_should), to_int(self.p6_actual), to_int(self.p6_voting)
        app, opp, abst = to_int(self.p6_approve), to_int(self.p6_oppose), to_int(self.p6_abstain)
        msgs = []
        if should is not None and actual is not None and actual > should:
            msgs.append("提示：实到团员数大于应到团员数，请核对。")
        if None not in (voting, app, opp, abst) and (app + opp + abst != voting):
            msgs.append(f"提示：赞成+反对+弃权（{app + opp + abst}）与有表决权人数（{voting}）不一致，请核对。")
        self.lbl_vote_warn.setText(" ".join(msgs))
        self.lbl_vote_warn.setVisible(bool(msgs))
        self._schedule_save()

    def _on_export_name_manual(self):
        self._export_name_manual = True

    def _on_export_meta_changed(self):
        sid = self.exp_sid.text().strip()
        sname = self.exp_sname.text().strip()
        base = f"{sid}{sname}" or "学号姓名"
        self.lbl_exp_preview.setText(f"输出文件名：{base}.xlsx")
        self._schedule_save()

    def _sync_all(self):
        self._on_applicant_name_changed()
        self._on_shared_ym_changed()
        self._on_p5_changed()
        self._on_vote_changed()
        self._on_export_meta_changed()

    # ==================== 数据采集与草稿暂存 ====================
    def collect_data(self) -> dict:
        gender = "男" if self.rb_male.isChecked() else ("女" if self.rb_female.isChecked() else "")
        return {
            "cover": {
                "memberId": self.cover_member_id.text().strip(),
                "applicantName": self.cover_name.text().strip(),
            },
            "page1": {
                "gender": gender,
                "ethnicity": self.p1_ethnicity.text().strip(),
                "birthYear": self.p1_birth_y.text().strip(),
                "birthMonth": strip_zero(self.p1_birth_m.text()),
                "regionProv": self.p1_prov.currentData() or "",
                "regionCity": self.p1_city.currentData() or "",
                "regionDist": self.p1_dist_custom.text().strip() if self.p1_dist.currentData() == "__OTHER__" else (self.p1_dist.currentData() or ""),
                "nativePlace": self._get_native_place(),
                "phone": self.p1_phone.text().strip(),
                "email": self.p1_email.text().strip(),
                "idNumber": self.p1_id.text().strip(),
                "address": self.p1_address.text().strip(),
                "experiences": [
                    {
                        "startYear": r["sy"].text().strip(),
                        "startMonth": strip_zero(r["sm"].text()),
                        "endYear": r["ey"].text().strip(),
                        "endMonth": strip_zero(r["em"].text()),
                        "detail": r["detail"].text().strip(),
                        "witness": r["witness"].text().strip(),
                    }
                    for r in self._p1_exp_rows
                ],
                "experienceLast": {
                    "startYear": self.p1_last_sy.text().strip(),
                    "startMonth": strip_zero(self.p1_last_sm.text()),
                    "witness": self.p1_last_witness.text().strip(),
                },
            },
            "page2": {
                "courses": [
                    {
                        "year": r["y"].text().strip(),
                        "month": strip_zero(r["m"].text()),
                        "day": strip_zero(r["d"].text()),
                        "content": r["content"].text().strip(),
                        "hours": int(r["hours"].currentText() or "1"),
                        "witness": r["witness"].currentText().strip(),
                    }
                    for r in self._p2_course_rows
                ]
            },
            "page3": {
                "awards": [row.get_data() for row in self._award_rows],
                "punishment": self.p3_punishment.toPlainText().strip(),
                "remarks": self.p3_remarks.toPlainText().strip(),
            },
            "page4": {
                "body": self.p4_body.toPlainText(),
                "year": self.p4_y.text().strip(),
                "month": strip_zero(self.p4_m.text()),
                "day": strip_zero(self.p4_d.text()),
            },
            "page5": {
                "intro1": {
                    "name": self.p5_i1_name.text().strip(),
                    "phone": self.p5_i1_phone.text().strip(),
                    "unitType": self.p5_i1_type.currentData(),
                    "grade": self.p5_i1_grade.text().strip(),
                    "classNum": self.p5_i1_cls.text().strip(),
                    "role": self.p5_i1_role.text().strip(),
                    "body": self.p5_i1_body.toPlainText(),
                    "day": strip_zero(self.p5_i1_d.text()),
                },
                "intro2": {
                    "name": self.p5_i2_name.text().strip(),
                    "phone": self.p5_i2_phone.text().strip(),
                    "unitType": self.p5_i2_type.currentData(),
                    "grade": self.p5_i2_grade.text().strip(),
                    "classNum": self.p5_i2_cls.text().strip(),
                    "role": self.p5_i2_role.text().strip(),
                    "body": self.p5_i2_body.toPlainText(),
                    "day": strip_zero(self.p5_i2_d.text()),
                },
            },
            "page6": {
                "meetYear": self.p6_my.text().strip(),
                "meetMonth": strip_zero(self.p6_mm.text()),
                "meetDay": strip_zero(self.p6_md.text()),
                "performance": self.p6_perf.toPlainText(),
                "shouldAttend": self.p6_should.text().strip(),
                "actualAttend": self.p6_actual.text().strip(),
                "votingCount": self.p6_voting.text().strip(),
                "approveCount": self.p6_approve.text().strip(),
                "opposeCount": self.p6_oppose.text().strip(),
                "abstainCount": self.p6_abstain.text().strip(),
                "branchGrade": self.p6_b_grade.text().strip(),
                "branchClass": self.p6_b_cls.text().strip(),
                "secretaryName": self.p6_sec.text().strip(),
                "signDay": strip_zero(self.p6_sign_d.text()),
                "exportStudentId": self.exp_sid.text().strip(),
                "exportStudentName": self.exp_sname.text().strip(),
            },
        }

    def _schedule_save(self):
        if not self._loading:
            self._save_timer.start()

    def save_draft(self):
        try:
            DRAFT_PATH.write_text(json.dumps(self.collect_data(), ensure_ascii=False, indent=2), encoding="utf-8")
            self.lbl_status.setText("已自动暂存到本地")
        except Exception:
            pass

    def load_draft(self):
        if not DRAFT_PATH.exists():
            return
        try:
            d = json.loads(DRAFT_PATH.read_text(encoding="utf-8"))
        except Exception:
            return

        cov = d.get("cover", {})
        self.cover_member_id.setText(cov.get("memberId", ""))
        self.cover_name.setText(cov.get("applicantName", ""))

        p1 = d.get("page1", {})
        if p1.get("gender") == "男":
            self.rb_male.setChecked(True)
        elif p1.get("gender") == "女":
            self.rb_female.setChecked(True)
        self.p1_ethnicity.setText(p1.get("ethnicity", ""))
        self.p1_birth_y.setText(p1.get("birthYear", ""))
        self.p1_birth_m.setText(p1.get("birthMonth", ""))

        prov = p1.get("regionProv", "")
        if prov:
            idx = self.p1_prov.findData(prov)
            if idx >= 0:
                self.p1_prov.setCurrentIndex(idx)
                self._on_prov_changed()
                cidx = self.p1_city.findData(p1.get("regionCity", ""))
                if cidx >= 0:
                    self.p1_city.setCurrentIndex(cidx)
                    self._on_city_changed()
                dist = p1.get("regionDist", "")
                if dist:
                    didx = self.p1_dist.findData(dist)
                    if didx >= 0:
                        self.p1_dist.setCurrentIndex(didx)
                    else:
                        self.p1_dist.setCurrentIndex(self.p1_dist.findData("__OTHER__"))
                        self.p1_dist_custom.setVisible(True)
                        self.p1_dist_custom.setText(dist)

        self.p1_phone.setText(p1.get("phone", ""))
        self.p1_email.setText(p1.get("email", ""))
        self.p1_id.setText(p1.get("idNumber", ""))
        self.p1_address.setText(p1.get("address", ""))

        for row, item in zip(self._p1_exp_rows, p1.get("experiences", [])):
            row["sy"].setText(item.get("startYear", ""))
            row["sm"].setText(item.get("startMonth", ""))
            row["ey"].setText(item.get("endYear", ""))
            row["em"].setText(item.get("endMonth", ""))
            row["detail"].setText(item.get("detail", ""))
            row["witness"].setText(item.get("witness", ""))

        last = p1.get("experienceLast", {})
        self.p1_last_sy.setText(last.get("startYear", ""))
        self.p1_last_sm.setText(last.get("startMonth", ""))
        self.p1_last_witness.setText(last.get("witness", ""))

        for row, item in zip(self._p2_course_rows, d.get("page2", {}).get("courses", [])):
            row["y"].setText(item.get("year", ""))
            row["m"].setText(item.get("month", ""))
            row["d"].setText(item.get("day", ""))
            row["content"].setText(item.get("content", ""))
            hidx = row["hours"].findText(str(item.get("hours", 1)))
            if hidx >= 0:
                row["hours"].setCurrentIndex(hidx)
            row["witness"].setEditText(item.get("witness", ""))
        self._loading = False
        self._on_p2_witness_changed()
        self._loading = True

        p3 = d.get("page3", {})
        for a in p3.get("awards", []):
            self._add_award_row(a)
        self.p3_punishment.setPlainText(p3.get("punishment", ""))
        self.p3_remarks.setPlainText(p3.get("remarks", ""))

        p4 = d.get("page4", {})
        self.p4_body.setPlainText(p4.get("body", ""))
        self.p4_y.setText(p4.get("year", ""))
        self.p4_m.setText(p4.get("month", ""))
        self.p4_d.setText(p4.get("day", ""))

        p5 = d.get("page5", {})
        i1 = p5.get("intro1", {})
        self.p5_i1_name.setText(i1.get("name", ""))
        self.p5_i1_phone.setText(i1.get("phone", ""))
        idx1 = self.p5_i1_type.findData(i1.get("unitType", "counselor"))
        if idx1 >= 0:
            self.p5_i1_type.setCurrentIndex(idx1)
        self.p5_i1_grade.setText(i1.get("grade", ""))
        self.p5_i1_cls.setText(i1.get("classNum", ""))
        self.p5_i1_role.setText(i1.get("role", ""))
        self.p5_i1_body.setPlainText(i1.get("body", ""))
        self.p5_i1_d.setText(i1.get("day", ""))

        i2 = p5.get("intro2", {})
        self.p5_i2_name.setText(i2.get("name", ""))
        self.p5_i2_phone.setText(i2.get("phone", ""))
        idx2 = self.p5_i2_type.findData(i2.get("unitType", "branch"))
        if idx2 >= 0:
            self.p5_i2_type.setCurrentIndex(idx2)
        self.p5_i2_grade.setText(i2.get("grade", ""))
        self.p5_i2_cls.setText(i2.get("classNum", ""))
        self.p5_i2_role.setText(i2.get("role", ""))
        self.p5_i2_body.setPlainText(i2.get("body", ""))
        self.p5_i2_d.setText(i2.get("day", ""))

        p6 = d.get("page6", {})
        self.p6_my.setText(p6.get("meetYear", ""))
        self.p6_mm.setText(p6.get("meetMonth", ""))
        self.p6_md.setText(p6.get("meetDay", ""))
        self.p6_perf.setPlainText(p6.get("performance", ""))
        self.p6_should.setText(p6.get("shouldAttend", ""))
        self.p6_actual.setText(p6.get("actualAttend", ""))
        self.p6_voting.setText(p6.get("votingCount", ""))
        self.p6_approve.setText(p6.get("approveCount", ""))
        self.p6_oppose.setText(p6.get("opposeCount", ""))
        self.p6_abstain.setText(p6.get("abstainCount", ""))
        self.p6_b_grade.setText(p6.get("branchGrade", ""))
        self.p6_b_cls.setText(p6.get("branchClass", ""))
        self.p6_sec.setText(p6.get("secretaryName", ""))
        self.p6_sign_d.setText(p6.get("signDay", ""))
        self.exp_sid.setText(p6.get("exportStudentId", ""))
        if p6.get("exportStudentName"):
            self.exp_sname.setText(p6.get("exportStudentName"))
            self._export_name_manual = p6.get("exportStudentName") != cov.get("applicantName", "")

    def reset_all(self):
        reply = QMessageBox.question(
            self, "确认清空", "确定清空当前所有已填内容并重新开始吗？",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No
        )
        if reply != QMessageBox.Yes:
            return
        if DRAFT_PATH.exists():
            try:
                DRAFT_PATH.unlink()
            except Exception:
                pass
        # 重建窗口状态
        new_win = YouthLeagueWindow()
        new_win.show()
        self.close()

    # ==================== 输出 Excel ====================
    def handle_export(self):
        sid = self.exp_sid.text().strip()
        sname = self.exp_sname.text().strip()
        if not sid or not sname:
            QMessageBox.information(self, "提示", "请先填写“学号”和“姓名”，用于生成输出文件名。")
            if not sid:
                self.exp_sid.setFocus()
            else:
                self.exp_sname.setFocus()
            return

        default_name = sanitize_filename(f"{sid}{sname}") + ".xlsx"
        desktop_dir = Path.home() / "Desktop"
        init_dir = str(desktop_dir if desktop_dir.exists() else Path.home())
        default_path = os.path.join(init_dir, default_name)

        save_path, _ = QFileDialog.getSaveFileName(
            self, "输出入团志愿书 Excel", default_path, "Excel 工作簿 (*.xlsx)"
        )
        if not save_path:
            return
        if not save_path.lower().endswith(".xlsx"):
            save_path += ".xlsx"

        try:
            export_to_excel(self.collect_data(), save_path)
            QMessageBox.information(self, "输出成功", f"已按原表格字体和框线成功输出：\n{save_path}")
        except Exception as e:
            QMessageBox.critical(self, "输出失败", f"导出 Excel 时发生错误：\n{e}")


def main():
    app = QApplication(sys.argv)
    # 设置与原表格一致的等线字体（macOS 自动回退苹方）
    base_font = QFont("DengXian", 10)
    base_font.setFamilies(["DengXian", "等线", "Microsoft YaHei", "PingFang SC", "Hiragino Sans GB"])
    app.setFont(base_font)
    app.setStyleSheet(APP_QSS)

    icon_file = resource_path(os.path.join("assets", "app_icon.png"))
    if os.path.exists(icon_file):
        app.setWindowIcon(QIcon(icon_file))

    win = YouthLeagueWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
