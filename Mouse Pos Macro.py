import ctypes
import json
import os
import sys
import threading
import time
from string import Template

import keyboard
import win32api
import win32con
import win32gui
from PySide6.QtCore import Qt, QObject, Signal, QRectF, QPointF, QSize, QPoint, QPropertyAnimation, QEasingCurve
from PySide6.QtGui import QColor, QFont, QIcon, QLinearGradient, QPixmap, QPainter, QPen
from PySide6.QtWidgets import (
    QInputDialog, QApplication, QCheckBox, QComboBox, QDialog, QFileDialog, QFrame, QHBoxLayout,
    QLabel, QMessageBox, QPushButton, QScrollArea, QSpinBox, QVBoxLayout, QWidget,
)

PUL = ctypes.POINTER(ctypes.c_ulong)

class MouseInput(ctypes.Structure):
    _fields_ = [("dx", ctypes.c_long), ("dy", ctypes.c_long), ("mouseData", ctypes.c_ulong), 
                ("dwFlags", ctypes.c_ulong), ("time", ctypes.c_ulong), ("dwExtraInfo", PUL)]

class Input_I(ctypes.Union):
    _fields_ = [("mi", MouseInput)]

class Input(ctypes.Structure):
    _fields_ = [("type", ctypes.c_ulong), ("ii", Input_I)]

def send_hardware_click(button="left", down=True):
    flags = 0
    if button == "left": 
        flags = 0x0002 if down else 0x0004
    elif button == "right": 
        flags = 0x0008 if down else 0x0010
    elif button == "middle":
        flags = 0x0020 if down else 0x0040
    
    mi = MouseInput(0, 0, 0, flags, 0, None)
    ii = Input_I(mi=mi)
    x = Input(type=0, ii=ii)
    ctypes.windll.user32.SendInput(1, ctypes.pointer(x), ctypes.sizeof(x))

def _send_move(dx, dy, flags):
    mi = MouseInput(dx, dy, 0, flags, 0, None)
    inp = Input(type=0, ii=Input_I(mi=mi))
    ctypes.windll.user32.SendInput(1, ctypes.pointer(inp), ctypes.sizeof(inp))

def send_hardware_move(x, y):
    """Move the mouse to absolute screen coordinates using SendInput (hardware-level)."""
    metrics = ctypes.windll.user32.GetSystemMetrics
    left, top = metrics(76), metrics(77)
    width, height = metrics(78), metrics(79)
    norm_x = round((x - left) * 65535 / (width - 1))
    norm_y = round((y - top) * 65535 / (height - 1))
    _send_move(norm_x, norm_y, 0x0001 | 0x8000 | 0x4000)

def nudge_mouse():
    """Wiggle by one step so games notice the cursor has arrived."""
    _send_move(1, 0, 0x0001)
    time.sleep(0.01)
    _send_move(-1, 0, 0x0001)

def send_legacy_click(button="left", down=True):
    """Older mouse_event API, which some older games respond to."""
    flags = {"left": (0x0002, 0x0004), "right": (0x0008, 0x0010), "middle": (0x0020, 0x0040)}
    win32api.mouse_event(flags[button][0 if down else 1], 0, 0, 0, 0)


def send_message_click(button="left", down=True):
    """Post the click straight to the window under the cursor."""
    point = win32api.GetCursorPos()
    hwnd = win32gui.WindowFromPoint(point)
    lparam = win32api.MAKELONG(*win32gui.ScreenToClient(hwnd, point))
    name = {"left": "L", "right": "R", "middle": "M"}[button]
    message = getattr(win32con, f"WM_{name}BUTTON{'DOWN' if down else 'UP'}")
    held = getattr(win32con, f"MK_{name}BUTTON") if down else 0
    win32gui.PostMessage(hwnd, message, held, lparam)


CLICK_METHODS = {
    "sendinput": ("SendInput (default)", send_hardware_click),
    "mouse_event": ("mouse_event (older games)", send_legacy_click),
    "message": ("Window message (desktop apps)", send_message_click),
}


CONFIG_DIR = os.path.join(os.path.expanduser("~"), "Documents", "MousePosMacro")
SETTINGS_PATH = os.path.join(CONFIG_DIR, "settings.json")

class Position:
    def __init__(self, x=0, y=0, delay=100, click="left"):
        self.x, self.y, self.delay, self.click = x, y, delay, click

    def to_dict(self):
        return {"x": self.x, "y": self.y, "delay": self.delay, "click": self.click}

    @staticmethod
    def from_dict(d):
        return Position(d["x"], d["y"], int(d.get("delay", 100)), d.get("click", "left"))


# ---------- Look and feel ----------

KEYS = "bg card field line text muted accent accent2 on ok hero serif".split()
THEMES = {name: dict(zip(KEYS, values.split())) for name, values in {
    "Slate": "#1B1E25 #242934 #1B1E25 #3D4454 #E8EBF0 #929BAB #FFB547 #FFB547 #1B1E25 #5FD39A #242934 0",
    "Sunset Vinyl": "#1C1B29 #272636 #1F1E2D #3A3850 #F7F3F5 #A29FB5 #F6A86B #D9468F #FFFFFF #F6A86B #6E4A3A 0",
    "Houseplant": "#FDF8F8 #F5EFEC #FFFFFF #DDD0CB #1F1A19 #6F625E #7A5448 #8E6355 #FFFFFF #3F7A46 #EAE3CB 1",
    "Night Garden": "#1F1A19 #2B2120 #231B1A #4A3B38 #F1E5E2 #B7A5A0 #EBBCB0 #EBBCB0 #3B2621 #8FC191 #474430 1",
    "Violet Home": "#120D24 #221A40 #1A1433 #3A2E66 #F3F0FF #A197C7 #9D5CFF #6A2BE0 #FFFFFF #B794FF #40208C 0",
    "Void (OLED)": "#000000 #08080A #000000 #26262E #F5F5F7 #8A8A96 #22E4FF #B14CFF #000000 #39FF9F #1A0533 0",
    "Deep Sea": "#08181F #102832 #0B1E26 #1F4450 #E6F6F4 #8FB0B4 #5EEAD4 #FF8A65 #06231F #5EEAD4 #14434A 0",
}.items()}
T = dict(THEMES["Slate"])

STYLE = Template("""
QWidget { color: $text; font-family: "Segoe UI Variable Text", "Segoe UI"; font-size: 13px; }
QWidget#root, QDialog, QMessageBox { background: $bg; }
QFrame#card, QFrame#row { background: $card; border: 1px solid $card; border-radius: 14px; }
QFrame#hero { border: 1px solid $line; border-radius: 16px;
  background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 $hero, stop:1 $card); }
QLabel { background: transparent; }
QLabel#muted { color: $muted; }
QLabel#title { font-family: $head; font-size: 17px; font-weight: 600; }
QLabel#status { font-family: $head; font-size: 26px; font-weight: 600; }
QLabel#coords { font-size: 15px; font-weight: 600; }
QLabel#number { background: $field; color: $accent; border-radius: 13px; font-weight: 700; }
QPushButton, QSpinBox { background: $field; border: 1px solid $line; border-radius: 9px; padding: 7px 14px; }
QPushButton:hover, QPushButton:focus, QSpinBox:focus { border-color: $accent; }
CogButton { padding: 0; }
QPushButton#link { background: transparent; border-color: transparent; color: $muted; padding: 5px 10px; }
QPushButton#link:hover { color: $accent; border-color: $accent; }
QFrame#row QPushButton#link, QFrame#row QPushButton#flat { padding: 4px 4px; }
QPushButton#link:disabled { color: $line; }
QToolTip { background: $card; color: $text; border: 1px solid $line; padding: 6px 8px; }
QPushButton#key { font-weight: 700; color: $accent; min-width: 44px; padding: 9px 14px; }
QPushButton#drop { text-align: left; padding: 7px 30px 7px 12px; }
QPushButton#flat { background: transparent; border-color: transparent; color: $muted; padding: 5px 10px; }
QPushButton#flat:hover { color: #E5636A; border-color: #E5636A; }
QFrame#menu { background: $card; border: 1px solid $line; border-radius: 12px; }
QPushButton#item { text-align: left; background: transparent; border: none; border-radius: 8px; padding: 7px 12px; }
QPushButton#item:hover, QPushButton#item:focus { background: $line; }
QPushButton#item:checked { color: $on; background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 $accent, stop:1 $accent2); }
QSpinBox:disabled { color: $muted; background: transparent; }
QScrollArea, QWidget#list { background: transparent; border: none; }
QScrollBar:vertical { background: transparent; width: 8px; }
QScrollBar::handle:vertical { background: $line; border-radius: 4px; min-height: 30px; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical { background: none; }
""")


def theme_icon():
    """Draw the app icon in the current theme's colours."""
    pix = QPixmap(256, 256)
    pix.fill(Qt.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.Antialiasing)
    fill = QLinearGradient(0, 0, 256, 256)
    fill.setColorAt(0, QColor(T["accent"]))
    fill.setColorAt(1, QColor(T["accent2"]))
    p.setPen(Qt.NoPen)
    p.setBrush(fill)
    p.drawRoundedRect(QRectF(4, 4, 248, 248), 58, 58)
    p.setBrush(QColor(T["on"]))
    p.drawRoundedRect(QRectF(72, 46, 112, 166), 56, 56)
    p.setPen(QPen(QColor(T["accent"]), 10))
    p.drawLine(72, 116, 184, 116)
    p.drawLine(128, 46, 128, 116)
    p.setPen(QPen(QColor(T["accent"]), 20, Qt.SolidLine, Qt.RoundCap))
    p.drawLine(128, 72, 128, 92)
    p.end()
    return QIcon(pix)


class Marker(QWidget):
    """A click-through numbered dot shown where a position will click."""

    def __init__(self, number, x, y):
        super().__init__(None, Qt.Tool | Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint
                         | Qt.WindowTransparentForInput | Qt.WindowDoesNotAcceptFocus)
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setAttribute(Qt.WA_ShowWithoutActivating)
        self.number = str(number)
        self.show()
        win32gui.SetWindowPos(int(self.winId()), win32con.HWND_TOPMOST,
                              x - 16, y - 16, 32, 32, win32con.SWP_NOACTIVATE)

    def paintEvent(self, _):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(QPen(QColor(T["on"]), 2))
        p.setBrush(QColor(T["accent"]))
        p.drawEllipse(QRectF(self.rect()).adjusted(2, 2, -2, -2))
        font = p.font()
        font.setPixelSize(max(9, self.height() * 2 // 5))
        font.setBold(True)
        p.setFont(font)
        p.setPen(QColor(T["on"]))
        p.drawText(self.rect(), Qt.AlignCenter, self.number)


class CogButton(QPushButton):
    def __init__(self, slot):
        super().__init__()
        self.setFixedSize(36, 36)
        self.setCursor(Qt.PointingHandCursor)
        self.setAutoDefault(False)
        self.setToolTip("Settings")
        self.setAccessibleName("Settings")
        self.clicked.connect(lambda _=False: slot())

    def paintEvent(self, event):
        super().paintEvent(event)
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.translate(self.width() / 2, self.height() / 2)
        p.setPen(QPen(QColor(T["accent"]), 2))
        p.drawEllipse(QPointF(0, 0), 6, 6)
        p.drawEllipse(QPointF(0, 0), 2, 2)
        p.setPen(QPen(QColor(T["accent"]), 3, Qt.SolidLine, Qt.RoundCap))
        for _ in range(8):
            p.drawLine(QPointF(0, -7), QPointF(0, -9))
            p.rotate(45)


def apply_theme(name):
    T.clear()
    T.update(THEMES.get(name, THEMES["Slate"]))
    head = 'Garamond, Georgia' if T["serif"] == "1" else '"Segoe UI Variable Display", "Segoe UI"'
    QApplication.instance().setStyleSheet(STYLE.substitute(T, head=head))
    QApplication.instance().setWindowIcon(theme_icon())


class Toggle(QCheckBox):
    """A checkbox drawn as an on/off switch."""

    def __init__(self, text):
        super().__init__(text)
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(26)

    def sizeHint(self):
        return super().sizeHint() + QSize(30, 0)

    def hitButton(self, pos):
        return self.rect().contains(pos)

    def paintEvent(self, _):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        top = (self.height() - 20) / 2
        p.setPen(QPen(QColor(T["text"]), 1) if self.hasFocus() else Qt.NoPen)
        fill = QLinearGradient(0, 0, 36, 0)
        fill.setColorAt(0, QColor(T["accent"]))
        fill.setColorAt(1, QColor(T["accent2"]))
        p.setBrush(fill if self.isChecked() else QColor(T["line"]))
        p.drawRoundedRect(QRectF(1, top, 36, 20), 10, 10)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(T["on" if self.isChecked() else "muted"]))
        p.drawEllipse(QRectF(20 if self.isChecked() else 4, top + 3, 14, 14))
        p.setPen(QColor(T["text"]))
        p.drawText(self.rect().adjusted(48, 0, 0, 0), Qt.AlignVCenter | Qt.AlignLeft, self.text())


METHOD_NOTES = {
    "sendinput": "A normal mouse press sent through Windows. Try this first.",
    "mouse_event": "The older Windows way of clicking, for games that ignore SendInput.",
    "message": "Sends the click to the window under the mouse. Most games ignore it.",
}


class MenuItem(QPushButton):
    """A menu entry with a title and a line explaining it."""

    def __init__(self, title, note):
        super().__init__()
        self.title, self.note = title, note
        self.setObjectName("item")
        self.setAccessibleName(f"{title}. {note}")
        self.setCursor(Qt.PointingHandCursor)
        self.setAutoDefault(False)

    def sizeHint(self):
        metrics = self.fontMetrics()
        width = max(metrics.horizontalAdvance(self.title), metrics.horizontalAdvance(self.note))
        return QSize(width + 32, metrics.height() * 2 + 16)

    def paintEvent(self, event):
        super().paintEvent(event)
        p = QPainter(self)
        area = self.rect().adjusted(12, 7, -12, -7)
        p.setPen(QColor(T["on" if self.isChecked() else "text"]))
        font = p.font()
        font.setBold(True)
        p.setFont(font)
        p.drawText(area, Qt.AlignTop | Qt.AlignLeft, self.title)
        font.setBold(False)
        p.setFont(font)
        p.setPen(QColor(T["on" if self.isChecked() else "muted"]))
        p.drawText(area, Qt.AlignBottom | Qt.AlignLeft, self.note)


class Dropdown(QPushButton):
    """A combo box replacement with a rounded, animated menu."""
    currentIndexChanged = Signal(int)
    currentTextChanged = Signal(str)

    def __init__(self):
        super().__init__()
        self.setObjectName("drop")
        self.setCursor(Qt.PointingHandCursor)
        self.setAutoDefault(False)
        self.items, self.index = [], -1
        self.notes = {}
        self.clicked.connect(self.open_menu)

    def addItem(self, text, data=None):
        self.items.append((text, data))
        if self.index < 0:
            self.setCurrentIndex(0)

    def addItems(self, texts):
        for text in texts:
            self.addItem(text)

    def setCurrentIndex(self, index):
        if index == self.index or not -1 <= index < len(self.items):
            return
        self.index = index
        self.setText(self.currentText())
        self.currentIndexChanged.emit(index)
        self.currentTextChanged.emit(self.currentText())

    def currentText(self):
        return self.items[self.index][0] if self.index >= 0 else ""

    def currentData(self):
        return self.items[self.index][1] if self.index >= 0 else None

    def findData(self, data):
        return next((i for i, item in enumerate(self.items) if item[1] == data), -1)

    def setCurrentText(self, text):
        self.setCurrentIndex(next((i for i, item in enumerate(self.items) if item[0] == text), self.index))

    def open_menu(self):
        menu = QFrame(self, Qt.Popup | Qt.FramelessWindowHint | Qt.NoDropShadowWindowHint)
        menu.setAttribute(Qt.WA_TranslucentBackground)
        menu.setAttribute(Qt.WA_DeleteOnClose)
        outer = QVBoxLayout(menu)
        outer.setContentsMargins(0, 0, 0, 0)
        panel = QFrame()
        panel.setObjectName("menu")
        outer.addWidget(panel)
        inner = QVBoxLayout(panel)
        inner.setContentsMargins(5, 5, 5, 5)
        inner.setSpacing(2)
        for i, (text, _) in enumerate(self.items):
            pick = lambda _=False, i=i: (self.setCurrentIndex(i), menu.close())
            if text in self.notes:
                item = MenuItem(text, self.notes[text])
                item.clicked.connect(pick)
            else:
                item = button(text, pick, "item")
            item.setCheckable(True)
            item.setAutoExclusive(True)
            item.setChecked(i == self.index)
            inner.addWidget(item)
        menu.setFixedWidth(max(self.width(), menu.sizeHint().width()))
        height = menu.sizeHint().height()
        end = self.mapToGlobal(QPoint(0, self.height() + 4))
        if end.y() + height > self.screen().availableGeometry().bottom():
            end = self.mapToGlobal(QPoint(0, -height - 4))
        menu.move(end)
        menu.setWindowOpacity(0)
        menu.show()
        for prop, start, stop in ((b"windowOpacity", 0.0, 1.0), (b"pos", end - QPoint(0, 10), end)):
            anim = QPropertyAnimation(menu, prop, menu)
            anim.setDuration(170)
            anim.setEasingCurve(QEasingCurve.OutCubic)
            anim.setStartValue(start)
            anim.setEndValue(stop)
            anim.start()

    def paintEvent(self, event):
        super().paintEvent(event)
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(QPen(QColor(T["muted"]), 1.6))
        x, y = self.width() - 15, self.height() / 2
        p.drawPolyline([QPointF(x - 4, y - 2), QPointF(x, y + 2), QPointF(x + 4, y - 2)])


def button(text, slot, name=None):
    b = QPushButton(text)
    b.setCursor(Qt.PointingHandCursor)
    b.setAutoDefault(False)
    if name:
        b.setObjectName(name)
    b.clicked.connect(lambda _=False: slot())
    return b


def label(text, name=None):
    lab = QLabel(text)
    if name:
        lab.setObjectName(name)
    return lab


def spin(value, minimum, maximum, on_change, suffix=""):
    s = QSpinBox()
    s.setRange(minimum, maximum)
    s.setValue(value)
    s.setSuffix(suffix)
    s.setButtonSymbols(QSpinBox.NoButtons)
    s.valueChanged.connect(on_change)
    return s


def dark_title_bar(window):
    """Match the Windows title bar to the theme (colour needs Windows 11)."""
    try:
        bg = QColor(T["bg"])
        for attr, value in ((20, int(bg.lightness() < 128)),
                            (35, bg.red() | bg.green() << 8 | bg.blue() << 16)):
            data = ctypes.c_int(value)
            ctypes.windll.dwmapi.DwmSetWindowAttribute(
                int(window.winId()), attr, ctypes.byref(data), ctypes.sizeof(data))
    except (AttributeError, OSError):
        pass


class Bridge(QObject):
    """Carries events from background threads to the UI thread."""
    capture = Signal(int, int)
    toggle = Signal()
    finished = Signal(object)
    key_pressed = Signal(str)


# ---------- App ----------

class MouseMacroApp(QWidget):
    def __init__(self):
        super().__init__()
        self.setObjectName("root")
        self.setWindowTitle("Mouse Pos Macro")
        self.positions = []
        self.setpos_key = "f5"
        self.toggle_key = "f6"
        self.stop_event = None
        self.hotkeys = []
        self.autoload_path = ""
        self.last_config = ""
        self.startup = "none"
        self.theme = "Slate"
        self.on_top = False
        self.corner_stop = True
        self.show_markers = False
        self.markers = []
        self.recapture = None
        self.repeat_count = 0
        self.cps_delay = 100
        self.click_hold = 30
        self.click_method = "sendinput"
        self.click_at_cursor = False
        self.simulate_movement = False

        self.bridge = Bridge()
        self.bridge.capture.connect(self.set_next_position)
        self.bridge.toggle.connect(self.toggle_macro)
        self.bridge.finished.connect(self.on_finished)

        self.load_settings()
        apply_theme(self.theme)
        self.setWindowFlag(Qt.WindowStaysOnTopHint, self.on_top)
        self.build_ui()
        self.setFocusPolicy(Qt.ClickFocus)
        self.setFocus()
        self.bind_hotkeys()
        path = {"chosen": self.autoload_path, "last": self.last_config}.get(self.startup)
        if path and os.path.exists(path):
            self.load_config(path)

    # ----- Layout -----

    def build_ui(self):
        self.resize(620, 740)
        self.setMinimumSize(560, 640)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 12)
        layout.setSpacing(12)

        card, box = self.card()
        card.setObjectName("hero")
        top = QHBoxLayout()
        status_col = QVBoxLayout()
        status_col.setSpacing(2)
        self.status = label("", "status")
        self.hint = label("", "muted")
        status_col.addWidget(self.status)
        status_col.addWidget(self.hint)
        top.addLayout(status_col, 1)
        self.setpos_button = button("", lambda: self.rebind_popup("setpos"), "key")
        self.toggle_button = button("", lambda: self.rebind_popup("toggle"), "key")
        for key_button, caption in ((self.setpos_button, "Set position"), (self.toggle_button, "Start / stop")):
            col = QVBoxLayout()
            col.addWidget(key_button, 0, Qt.AlignHCenter)
            col.addWidget(label(caption, "muted"), 0, Qt.AlignHCenter)
            top.addSpacing(12)
            top.addLayout(col)
        box.addLayout(top)
        layout.addWidget(card)

        card, box = self.card()
        fields = QHBoxLayout()
        self.repeat_spin = spin(0, 0, 1_000_000_000, lambda v: setattr(self, "repeat_count", v))
        self.repeat_spin.setSpecialValueText("Forever")
        self.interval_spin = spin(100, 0, 3_600_000, lambda v: setattr(self, "cps_delay", v), " ms")
        self.hold_spin = spin(30, 0, 5000, lambda v: setattr(self, "click_hold", v), " ms")
        self.hold_spin.setToolTip("How long the button stays down. Raise it if a game misses clicks.")
        for caption, widget in (("Click hold", self.hold_spin),
                                ("Repeat (0 = forever)", self.repeat_spin),
                                ("Cursor click interval", self.interval_spin)):
            col = QVBoxLayout()
            col.addWidget(label(caption, "muted"))
            col.addWidget(widget)
            fields.addLayout(col)
        box.addLayout(fields)
        self.cursor_toggle = Toggle("Click at cursor")
        self.cursor_toggle.toggled.connect(self.on_cursor_toggled)
        self.simulate_toggle = Toggle("Simulate mouse movement")
        self.simulate_toggle.toggled.connect(lambda v: setattr(self, "simulate_movement", v))
        toggles = QHBoxLayout()
        toggles.addWidget(self.cursor_toggle)
        toggles.addSpacing(16)
        toggles.addWidget(self.simulate_toggle)
        toggles.addStretch()
        box.addLayout(toggles)
        self.method_combo = Dropdown()
        for key, (title, _) in CLICK_METHODS.items():
            self.method_combo.notes[title] = METHOD_NOTES[key]
            self.method_combo.addItem(title, key)
        self.method_combo.currentIndexChanged.connect(
            lambda _: setattr(self, "click_method", self.method_combo.currentData()))
        box.addWidget(label("Click method", "muted"))
        box.addWidget(self.method_combo)
        layout.addWidget(card)

        header = QHBoxLayout()
        self.count_label = label("", "title")
        header.addWidget(self.count_label)
        header.addStretch()
        self.delays_button = button("Set all delays", self.set_all_delays, "link")
        header.addWidget(self.delays_button)
        self.clear_button = button("Clear all", self.clear_positions, "flat")
        header.addWidget(self.clear_button)
        layout.addLayout(header)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.scroll.viewport().setAutoFillBackground(False)
        layout.addWidget(self.scroll, 1)

        configs = QHBoxLayout()
        configs.addWidget(CogButton(self.open_settings))
        configs.addStretch()
        configs.addWidget(button("Load…", self.load_config_dialog))
        configs.addWidget(button("Save as…", self.save_as))
        layout.addLayout(configs)

        self.credit = label("", "muted")
        layout.addWidget(self.credit, 0, Qt.AlignRight)

        tips = {
            self.hold_spin: "How long the mouse button stays down. Raise it if a game misses clicks.",
            self.repeat_spin: "How many times to run through the whole list. 0 means until you stop it.",
            self.interval_spin: "Wait between clicks when Click at cursor is on.",
            self.cursor_toggle: "Left-click wherever the mouse is instead of visiting your saved positions.",
            self.simulate_toggle: "Move the mouse as input events, which some games need to notice it.",
            self.setpos_button: "Saves where the mouse is as a position. Click here to change the key.",
            self.toggle_button: "Starts or stops the macro. Click here to change the key.",
            self.delays_button: "Give every position the same delay.",
            self.clear_button: "Remove every position from the list.",
        }
        for widget, tip in tips.items():
            widget.setToolTip(f"<p>{tip}</p>")
        captions = {"Click hold": self.hold_spin, "Repeat (0 = forever)": self.repeat_spin,
                    "Cursor click interval": self.interval_spin}
        for lab in self.findChildren(QLabel):
            if lab.text() in captions:
                lab.setToolTip(captions[lab.text()].toolTip())
        self.cursor_toggle.setChecked(False)
        self.interval_spin.setEnabled(False)
        self.update_keys_ui()
        self.update_positions_ui()

    def card(self):
        frame = QFrame()
        frame.setObjectName("card")
        box = QVBoxLayout(frame)
        box.setContentsMargins(16, 14, 16, 14)
        box.setSpacing(14)
        return frame, box

    def refresh_markers(self):
        for marker in self.markers:
            marker.close()
            marker.deleteLater()
        self.markers = []
        if self.show_markers and not self.stop_event:
            self.markers = [Marker(i + 1, p.x, p.y) for i, p in enumerate(self.positions)]

    def closeEvent(self, event):
        self.stop_macro()
        self.show_markers = False
        self.refresh_markers()
        super().closeEvent(event)

    def update_status(self):
        self.refresh_markers()
        running = self.stop_event is not None
        key = self.toggle_key.upper()
        self.status.setText("Running" if running else "Stopped")
        self.status.setStyleSheet(f"color: {T['ok' if running else 'text']};")
        self.credit.setText(f'Made by <span style="color:{T["accent"]}">rega</span>'
                            f'&nbsp;&nbsp;&nbsp;Discord: <span style="color:{T["accent2"]}; font-weight:700">j7f</span>')
        self.hint.setText(f"Press {key} to {'stop' if running else 'start'}")

    def update_keys_ui(self):
        self.setpos_button.setText(self.setpos_key.upper())
        self.toggle_button.setText(self.toggle_key.upper())
        self.update_status()

    def update_positions_ui(self):
        holder = QWidget()
        holder.setObjectName("list")
        rows = QVBoxLayout(holder)
        rows.setContentsMargins(0, 0, 0, 0)
        rows.setSpacing(6)

        if not self.positions:
            empty = label(f"No positions yet.\nPoint at a spot on screen and press {self.setpos_key.upper()}.", "muted")
            empty.setAlignment(Qt.AlignCenter)
            rows.addWidget(empty, 1)

        for idx, p in enumerate(self.positions):
            row = QFrame()
            row.setObjectName("row")
            line = QHBoxLayout(row)
            line.setContentsMargins(12, 8, 8, 8)
            line.setSpacing(10)
            number = label(str(idx + 1), "number")
            number.setFixedSize(26, 26)
            number.setAlignment(Qt.AlignCenter)
            line.addWidget(number)
            waiting = idx == self.recapture
            text = f"Press {self.setpos_key.upper()}" if waiting else f"{p.x}, {p.y}"
            line.addWidget(label(text, "coords"), 1)
            delay = spin(p.delay, 0, 3_600_000, lambda v, p=p: setattr(p, "delay", v), " ms")
            delay.setFixedWidth(100)
            delay.setToolTip("Delay after this click")
            line.addWidget(delay)
            click = Dropdown()
            click.addItems(["Left", "Right", "Middle"])
            click.setCurrentText(p.click.title())
            click.setFixedWidth(100)
            click.currentTextChanged.connect(lambda t, p=p: setattr(p, "click", t.lower()))
            line.addWidget(click)
            for symbol, tip, slot, enabled in (
                    ("◎", "Re-capture this position", lambda i=idx: self.arm_recapture(i), True),
                    ("↑", "Move up", lambda i=idx: self.move_position(i, -1), idx > 0),
                    ("↓", "Move down", lambda i=idx: self.move_position(i, 1), idx < len(self.positions) - 1)):
                small = button(symbol, slot, "link")
                small.setToolTip(tip)
                small.setEnabled(enabled)
                small.setFixedWidth(30)
                line.addWidget(small)
            remove = button("✕", lambda i=idx: self.remove_position(i), "flat")
            remove.setToolTip("Remove this position")
            line.addWidget(remove)
            rows.addWidget(row)

        if self.positions:
            rows.addStretch()
        self.scroll.setWidget(holder)
        self.refresh_markers()
        self.count_label.setText(f"Positions ({len(self.positions)})")
        self.clear_button.setEnabled(bool(self.positions))
        self.delays_button.setEnabled(bool(self.positions))

    def set_all_delays(self):
        dialog = QInputDialog(self)
        dialog.setWindowTitle("Set all delays")
        dialog.setLabelText("Delay for every position (ms)")
        dialog.setInputMode(QInputDialog.IntInput)
        dialog.setIntRange(0, 3_600_000)
        dialog.setIntValue(self.positions[0].delay if self.positions else 100)
        dark_title_bar(dialog)
        if dialog.exec():
            for p in self.positions:
                p.delay = dialog.intValue()
            self.update_positions_ui()

    def on_cursor_toggled(self, checked):
        self.click_at_cursor = checked
        self.interval_spin.setEnabled(checked)

    # ----- Settings and configs -----

    def load_settings(self):
        os.makedirs(CONFIG_DIR, exist_ok=True)
        try:
            with open(SETTINGS_PATH, "r") as f:
                data = json.load(f)
        except (OSError, ValueError):
            return
        self.autoload_path = data.get("autoload", "")
        self.last_config = data.get("last_config", "")
        self.startup = data.get("startup", "chosen" if self.autoload_path else "none")
        self.theme = data.get("theme", "Slate")
        self.on_top = data.get("on_top", False)
        self.corner_stop = data.get("corner_stop", True)
        self.show_markers = data.get("show_markers", False)

    def save_settings(self):
        with open(SETTINGS_PATH, "w") as f:
            json.dump({"autoload": self.autoload_path, "last_config": self.last_config,
                       "startup": self.startup, "theme": self.theme, "on_top": self.on_top,
                       "corner_stop": self.corner_stop, "show_markers": self.show_markers}, f)

    def get_config_files(self):
        return [f for f in os.listdir(CONFIG_DIR) if f.lower().endswith(".json") and f != "settings.json"]

    def open_settings(self):
        dialog = QDialog(self)
        dialog.setWindowTitle("Settings")
        dialog.setMinimumWidth(400)
        dark_title_bar(dialog)
        box = QVBoxLayout(dialog)
        box.setContentsMargins(20, 18, 20, 18)
        box.setSpacing(8)

        theme = Dropdown()
        theme.addItems(list(THEMES))
        theme.setCurrentText(self.theme)

        def pick_theme(name):
            self.theme = name
            apply_theme(name)
            self.update_status()
            dark_title_bar(self)
            dark_title_bar(dialog)

        theme.currentTextChanged.connect(pick_theme)
        startup = Dropdown()
        for title, key in (("Load nothing", "none"), ("Load the last used config", "last"),
                           ("Load a chosen config", "chosen")):
            startup.addItem(title, key)
        startup.setCurrentIndex(max(0, startup.findData(self.startup)))
        chosen = Dropdown()
        chosen.setText("Choose a config")
        chosen.addItems(self.get_config_files())
        chosen.setCurrentText(os.path.basename(self.autoload_path))
        chosen.setEnabled(self.startup == "chosen")
        startup.currentIndexChanged.connect(lambda _: chosen.setEnabled(startup.currentData() == "chosen"))
        on_top = Toggle("Keep window on top")
        on_top.setChecked(self.on_top)

        for caption, widget in (("Theme", theme), ("On startup", startup), ("Config to load", chosen)):
            box.addWidget(label(caption, "muted"))
            box.addWidget(widget)
        box.addWidget(on_top)
        corner = Toggle("Emergency stop: mouse to a screen corner")
        corner.setChecked(self.corner_stop)
        dots = Toggle("Show position dots on screen")
        dots.setChecked(self.show_markers)
        box.addWidget(corner)
        box.addWidget(dots)
        box.addWidget(button("Done", dialog.accept))
        for widget, tip in (
                (theme, "Changes the colours of the app and its icon."),
                (startup, "What the app loads when you open it."),
                (chosen, "Used when On startup is set to a chosen config."),
                (on_top, "Stops other windows from covering the app."),
                (corner, "Throw the mouse into a screen corner to stop a running macro."),
                (dots, "Numbered dots showing where each position will click. Hidden while running.")):
            widget.setToolTip(f"<p>{tip}</p>")
        dialog.exec()

        self.corner_stop = corner.isChecked()
        self.show_markers = dots.isChecked()
        self.refresh_markers()
        self.startup = startup.currentData()
        if chosen.currentText():
            self.autoload_path = os.path.join(CONFIG_DIR, chosen.currentText())
        if on_top.isChecked() != self.on_top:
            self.on_top = on_top.isChecked()
            self.setWindowFlag(Qt.WindowStaysOnTopHint, self.on_top)
            self.show()
            dark_title_bar(self)
        self.save_settings()

    def save_as(self):
        path, _ = QFileDialog.getSaveFileName(self, "Save config", CONFIG_DIR, "JSON files (*.json)")
        if not path:
            return
        if not path.lower().endswith(".json"):
            path += ".json"
        data = {
            "positions": [p.to_dict() for p in self.positions],
            "setpos_key": self.setpos_key,
            "toggle_key": self.toggle_key,
            "repeat_count": self.repeat_count,
            "click_at_cursor": self.click_at_cursor,
            "simulate_movement": self.simulate_movement,
            "cps_delay": self.cps_delay,
            "click_hold": self.click_hold,
            "click_method": self.click_method,
        }
        with open(path, "w") as f:
            json.dump(data, f)
        self.last_config = path
        self.save_settings()
        QMessageBox.information(self, "Saved", f"Config saved to:\n{path}")

    def load_config_dialog(self):
        path, _ = QFileDialog.getOpenFileName(self, "Load config", CONFIG_DIR, "JSON files (*.json)")
        if path:
            self.load_config(path)

    def load_config(self, path):
        try:
            with open(path, "r") as f:
                data = json.load(f)
            positions = [Position.from_dict(d) for d in data.get("positions", [])]
            repeat = int(data.get("repeat_count", 0))
            interval = int(data.get("cps_delay", 100))
            hold = int(data.get("click_hold", 30))
        except (OSError, ValueError, KeyError, TypeError) as e:
            QMessageBox.warning(self, "Couldn't load config", f"{path}\n\n{e}")
            return
        self.positions = positions
        self.recapture = None
        self.last_config = path
        self.save_settings()
        self.setpos_key = data.get("setpos_key", self.setpos_key)
        self.toggle_key = data.get("toggle_key", self.toggle_key)
        self.repeat_spin.setValue(repeat)
        self.interval_spin.setValue(interval)
        self.hold_spin.setValue(hold)
        method = self.method_combo.findData(data.get("click_method", "sendinput"))
        self.method_combo.setCurrentIndex(max(0, method))
        self.cursor_toggle.setChecked(data.get("click_at_cursor", False))
        self.simulate_toggle.setChecked(data.get("simulate_movement", False))
        self.bind_hotkeys()
        self.update_keys_ui()
        self.update_positions_ui()

    # ----- Hotkeys -----

    def unbind_hotkeys(self):
        for hook in self.hotkeys:
            keyboard.remove_hotkey(hook)
        self.hotkeys = []

    def bind_hotkeys(self):
        self.unbind_hotkeys()
        for attr, default, callback in (
            ("setpos_key", "f5", lambda: self.bridge.capture.emit(*win32api.GetCursorPos())),
            ("toggle_key", "f6", self.bridge.toggle.emit),
        ):
            try:
                self.hotkeys.append(keyboard.add_hotkey(getattr(self, attr), callback))
            except ValueError:
                setattr(self, attr, default)
                self.hotkeys.append(keyboard.add_hotkey(default, callback))

    def rebind_popup(self, which):
        self.stop_macro()
        self.unbind_hotkeys()
        dialog = QDialog(self)
        dialog.setWindowTitle("Change hotkey")
        dark_title_bar(dialog)
        box = QVBoxLayout(dialog)
        box.setContentsMargins(32, 24, 32, 24)
        box.addWidget(label("Press the new key, or Esc to cancel", "title"))
        other = self.toggle_key if which == "setpos" else self.setpos_key

        def on_key(key):
            if key == "esc":
                dialog.reject()
            elif key != other:
                setattr(self, f"{which}_key", key)
                dialog.accept()

        self.bridge.key_pressed.connect(on_key)
        hook = keyboard.hook(
            lambda e: self.bridge.key_pressed.emit(e.name.lower())
            if e.event_type == keyboard.KEY_DOWN and e.name else None)
        dialog.exec()
        keyboard.unhook(hook)
        self.bridge.key_pressed.disconnect(on_key)
        self.bind_hotkeys()
        self.update_keys_ui()
        self.update_positions_ui()

    # ----- Positions -----

    def arm_recapture(self, index):
        self.recapture = None if self.recapture == index else index
        self.update_positions_ui()

    def move_position(self, index, step):
        other = index + step
        self.positions[index], self.positions[other] = self.positions[other], self.positions[index]
        self.recapture = None
        self.update_positions_ui()

    def set_next_position(self, x, y):
        if self.recapture is not None and self.recapture < len(self.positions):
            p = self.positions[self.recapture]
            p.x, p.y, self.recapture = x, y, None
            self.update_positions_ui()
            return
        for p in self.positions:
            if p.x == 0 and p.y == 0:
                p.x, p.y = x, y
                break
        else:
            self.positions.append(Position(x, y))
        self.update_positions_ui()

    def remove_position(self, index):
        if 0 <= index < len(self.positions):
            del self.positions[index]
            self.recapture = None
            self.update_positions_ui()

    def clear_positions(self):
        self.positions.clear()
        self.recapture = None
        self.update_positions_ui()

    # ----- Macro -----

    def toggle_macro(self):
        if self.stop_event:
            self.stop_macro()
        elif self.positions or self.click_at_cursor:
            self.stop_event = threading.Event()
            threading.Thread(target=self.run_macro, args=(self.stop_event,), daemon=True).start()
            if self.corner_stop:
                threading.Thread(target=self.watch_corners, args=(self.stop_event,), daemon=True).start()
            self.update_status()

    def stop_macro(self):
        if self.stop_event:
            self.stop_event.set()
            self.stop_event = None
            self.update_status()

    def on_finished(self, event):
        if event is self.stop_event:
            self.stop_macro()

    def watch_corners(self, stop):
        """Stop the macro when the mouse is thrown into a corner of any monitor."""
        monitors = [m[2] for m in win32api.EnumDisplayMonitors()]
        while not stop.wait(0.005):
            x, y = win32api.GetCursorPos()
            cornered = any(min(abs(x - left), abs(x - right + 1)) <= 4
                           and min(abs(y - top), abs(y - bottom + 1)) <= 4
                           for left, top, right, bottom in monitors)
            if cornered and not any(abs(x - p.x) <= 8 and abs(y - p.y) <= 8 for p in list(self.positions)):
                stop.set()
                self.bridge.finished.emit(stop)

    def run_macro(self, stop):
        repeat = self.repeat_count or float("inf")

        def move_to(x, y):
            """Move mouse to (x, y); uses SendInput if simulate movement is on, else SetCursorPos."""
            if self.simulate_movement:
                send_hardware_move(x, y)
                nudge_mouse()
                time.sleep(0.02)
            else:
                win32api.SetCursorPos((x, y))

        def perform_click(btn):
            send = CLICK_METHODS[self.click_method][1]
            try:
                send(btn, True)
                try:
                    stop.wait(self.click_hold / 1000.0)
                finally:
                    send(btn, False)
            except win32gui.error as e:
                print(f"[WARN] Click failed: {e}")
                stop.set()

        def wait(ms):
            return stop.wait(max(0.0001, ms / 1000.0))

        count = 0
        while not stop.is_set() and count < repeat:
            if self.click_at_cursor:
                for _ in range(max(1, len(self.positions))):
                    if stop.is_set():
                        break
                    perform_click("left")
                    wait(self.cps_delay)
            else:
                positions = list(self.positions)
                if not positions:
                    break
                for p in positions:
                    if stop.is_set():
                        break
                    move_to(p.x, p.y)
                    perform_click(p.click)
                    wait(p.delay)
            count += 1
        self.bridge.finished.emit(stop)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    font = QFont("Segoe UI")
    font.setStyleStrategy(QFont.NoSubpixelAntialias)
    app.setFont(font)
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Regas.MousePosMacro")
    except (AttributeError, OSError):
        pass

    window = MouseMacroApp()
    dark_title_bar(window)
    window.show()
    sys.exit(app.exec())
