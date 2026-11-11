# -*- coding: utf-8 -*-
"""
БТОТиС Assets — система учёта IT-оборудования
Автор и правообладатель: Хохлов Сергей Владимирович
© 2026 Хохлов Сергей Владимирович. Все права защищены.

Программа создана по личной инициативе автора для организации
учёта IT-оборудования в образовательном учреждении.
"""

import os
import shutil
import csv
import sqlite3
import traceback
import tempfile
import webbrowser
from datetime import datetime

import customtkinter as ctk
from tkinter import messagebox, filedialog
import tkinter as tk
from tkinter import ttk
# ... остальные импорты
import matplotlib
matplotlib.use("TkAgg")
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

import openpyxl
import qrcode
from PIL import Image
from openpyxl.styles import Font, PatternFill, Alignment
from reportlab.lib.pagesizes import landscape, A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# --------------------------------------------------------------------------- #
#                            ГЛОБАЛЬНЫЕ КОНСТАНТЫ                              #
# --------------------------------------------------------------------------- #

import sys

APP_NAME = "БТОТиС Assets"
APP_VERSION = "1.5.0"
APP_AUTHOR = "Хохлов Сергей Владимирович"
APP_COPYRIGHT = "© 2026 Хохлов Сергей Владимирович. Все права защищены."

if getattr(sys, 'frozen', False):
    DB_PATH = os.path.join(os.path.dirname(sys.executable), "btotis_assets.db")
else:
    DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "btotis_assets.db")
# --------------------------------------------------------------------------- #
#                        РЕЗЕРВНОЕ КОПИРОВАНИЕ БД                             #
# --------------------------------------------------------------------------- #

def backup_database(db_path, keep_days=30):
    """
    Создаёт резервную копию базы данных.
    db_path: путь к файлу базы
    keep_days: сколько дней хранить копии (по умолчанию 30)
    """
    if not os.path.exists(db_path):
        print(f"⚠️ База данных не найдена: {db_path}")
        return None
    
    # Создаём папку для бэкапов
    backup_dir = os.path.join(os.path.dirname(db_path), "backups")

    # Имя файла с датой и временем
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"btotis_assets_{timestamp}.db"
    backup_path = os.path.join(backup_dir, filename)

    # Создаём папку и копируем файл в одном защищённом блоке
    try:
        os.makedirs(backup_dir, exist_ok=True)
        shutil.copy2(db_path, backup_path)
        print(f"✅ Бэкап создан: {backup_path}")
    except Exception as e:
        print(f"❌ Ошибка создания бэкапа: {e}")
        return None
    
    # Удаляем старые копии (старше keep_days дней)
    try:
        now = datetime.now()
        for file in os.listdir(backup_dir):
            file_path = os.path.join(backup_dir, file)
            if os.path.isfile(file_path):
                file_time = datetime.fromtimestamp(os.path.getctime(file_path))
                days_old = (now - file_time).days
                if days_old > keep_days:
                    os.remove(file_path)
                    print(f"🗑️ Удалён старый бэкап: {file}")
    except Exception as e:
        print(f"⚠️ Ошибка удаления старых бэкапов: {e}")
    
    return backup_path


# --------------------------------------------------------------------------- #
#              РЕСУРСЫ И ШРИФТЫ ДЛЯ PDF-ЭКСПОРТА                              #
# --------------------------------------------------------------------------- #

def _resource_path(relative):
    """Возвращает абсолютный путь к файлу ресурса (шрифт и т. п.).
    В собранном EXE ресурсы распаковываются PyInstaller в sys._MEIPASS,
    при обычном запуске — рядом с main.py."""
    base = getattr(sys, '_MEIPASS', None) or os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, relative)


PDF_FONT_REGULAR = "LiberationSerif"
PDF_FONT_BOLD = "LiberationSerif-Bold"
_pdf_fonts_registered = False


def _register_pdf_fonts():
    """Регистрирует встроенные шрифты Liberation Serif для PDF-экспорта.
    Идемпотентна: повторные вызовы не выполняют лишнюю работу."""
    global _pdf_fonts_registered
    if _pdf_fonts_registered:
        return
    regular_path = _resource_path(os.path.join("fonts", "LiberationSerif-Regular.ttf"))
    bold_path = _resource_path(os.path.join("fonts", "LiberationSerif-Bold.ttf"))
    pdfmetrics.registerFont(TTFont(PDF_FONT_REGULAR, regular_path))
    pdfmetrics.registerFont(TTFont(PDF_FONT_BOLD, bold_path))
    pdfmetrics.registerFontFamily(
        PDF_FONT_REGULAR,
        normal=PDF_FONT_REGULAR,
        bold=PDF_FONT_BOLD,
        italic=PDF_FONT_REGULAR,
        boldItalic=PDF_FONT_BOLD,
    )
    _pdf_fonts_registered = True


def _get_pdf_styles():
    """Возвращает стандартные стили ReportLab с заменой шрифтов на
    Liberation Serif, чтобы корректно отображалась кириллица."""
    _register_pdf_fonts()
    styles = getSampleStyleSheet()
    styles["Heading1"].fontName = PDF_FONT_BOLD
    styles["Heading2"].fontName = PDF_FONT_BOLD
    return styles


DEVICE_TYPES = [
    "Ноутбук", "Компьютер", "Монитор", "Принтер", "Сканер",
    "МФУ", "Сервер", "Сетевое оборудование", "Телефон",
    "Планшет", "Проектор", "Интерактивная панель", "Телевизор", "ИБП", "Другое",
]

STATUSES = ["В эксплуатации", "В резерве", "На ремонте", "Списан"]

COLOR_PRIMARY = "#1f6aa5"
COLOR_SUCCESS = "#2fa572"
COLOR_WARNING = "#d68910"
COLOR_DANGER = "#c0392b"

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


def enable_clipboard_actions(widget):
    """Добавляет копирование, вставку и контекстное меню в поле ввода."""
    # CustomTkinter хранит настоящий виджет Tk внутри своей оболочки.
    target = getattr(widget, "_entry", None) or getattr(widget, "_textbox", None) or widget
    is_text = isinstance(target, tk.Text)

    def has_selection():
        try:
            if is_text:
                target.index("sel.first")
            else:
                target.index("sel.first")
            return True
        except tk.TclError:
            return False

    def select_all(event=None):
        target.focus_set()
        if is_text:
            target.tag_add("sel", "1.0", "end-1c")
            target.mark_set("insert", "1.0")
            target.see("insert")
        else:
            target.selection_range(0, "end")
            target.icursor("end")
        return "break"

    def copy_text(event=None):
        if not has_selection():
            return "break"
        try:
            selected = target.get("sel.first", "sel.last") if is_text else target.selection_get()
            target.clipboard_clear()
            target.clipboard_append(selected)
            target.update_idletasks()
        except tk.TclError:
            pass
        return "break"

    def cut_text(event=None):
        if not has_selection():
            return "break"
        copy_text()
        if is_text:
            target.delete("sel.first", "sel.last")
        else:
            target.delete("sel.first", "sel.last")
        return "break"

    def paste_text(event=None):
        try:
            text = target.clipboard_get()
        except tk.TclError:
            return "break"
        if has_selection():
            if is_text:
                target.delete("sel.first", "sel.last")
            else:
                target.delete("sel.first", "sel.last")
        target.insert("insert", text)
        return "break"

    def keyboard_shortcut(event):
        # keycode работает и при русской раскладке клавиатуры Windows.
        actions = {65: select_all, 67: copy_text, 86: paste_text, 88: cut_text}
        action = actions.get(event.keycode)
        if action:
            return action(event)

    menu = tk.Menu(target, tearoff=0)
    menu.add_command(label="Вырезать", command=cut_text)
    menu.add_command(label="Копировать", command=copy_text)
    menu.add_command(label="Вставить", command=paste_text)
    menu.add_separator()
    menu.add_command(label="Выделить всё", command=select_all)

    def show_menu(event):
        target.focus_set()
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
        return "break"

    target.bind("<Control-KeyPress>", keyboard_shortcut, add="+")
    target.bind("<Shift-Insert>", paste_text, add="+")
    target.bind("<Button-3>", show_menu, add="+")


# --------------------------------------------------------------------------- #
#                            РАБОТА С БАЗОЙ ДАННЫХ                             #
# --------------------------------------------------------------------------- #
class Database:
    def __init__(self, db_path=DB_PATH):
        self.db_path = db_path
        
        # ===== СОЗДАЁМ РЕЗЕРВНУЮ КОПИЮ ПРИ ЗАПУСКЕ =====
        if os.path.exists(db_path):
            backup_database(db_path)
        # ===============================================
        
        need_seed = not os.path.exists(db_path)
        self.conn = sqlite3.connect(db_path)
        try:
            # Включаем контроль внешних ключей сразу после открытия соединения,
            # до любых DML-транзакций, и убеждаемся, что PRAGMA реально применился.
            self.conn.execute("PRAGMA foreign_keys=ON")
            foreign_keys_enabled = self.conn.execute(
                "PRAGMA foreign_keys"
            ).fetchone()[0]

            if foreign_keys_enabled != 1:
                raise RuntimeError(
                    "Не удалось включить контроль внешних ключей SQLite."
                )

            self.conn.row_factory = sqlite3.Row
            self._create_tables()
            if need_seed:
                self._seed_data()
        except Exception:
            # При частичной ошибке инициализации закрываем уже открытое
            # соединение и пробрасываем исходное исключение наверх.
            self.conn.close()
            raise

    def _create_tables(self):
        cur = self.conn.cursor()
        cur.execute("""
            CREATE TABLE IF NOT EXISTS equipment (
                id                INTEGER PRIMARY KEY AUTOINCREMENT,
                name              TEXT    NOT NULL,
                type              TEXT    NOT NULL,
                inventory_number  TEXT    NOT NULL UNIQUE,
                specifications    TEXT,
                purchase_date     TEXT,
                cabinet           TEXT,
                responsible_person TEXT,
                status            TEXT,
                notes             TEXT,
                created_at        TEXT,
                updated_at        TEXT
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS movements (
                id            INTEGER PRIMARY KEY AUTOINCREMENT,
                equipment_id  INTEGER NOT NULL,
                old_cabinet   TEXT,
                new_cabinet   TEXT,
                reason        TEXT,
                movement_date TEXT,
                FOREIGN KEY (equipment_id) REFERENCES equipment (id) ON DELETE CASCADE
            )
        """)
        self.conn.commit()

    def add_equipment(self, data):
        now = datetime.now().strftime("%d.%m.%Y %H:%M")
        cur = self.conn.cursor()
        try:
            cur.execute("""
                INSERT INTO equipment
                    (name, type, inventory_number, specifications, purchase_date,
                     cabinet, responsible_person, status, notes, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (data["name"], data["type"], data["inventory_number"],
                  data["specifications"], data["purchase_date"], data["cabinet"],
                  data["responsible_person"], data["status"], data["notes"], now, now))
            self.conn.commit()
            return cur.lastrowid
        except Exception:
            self.conn.rollback()
            raise

    def update_equipment(self, eq_id, data):
        old = self.get_equipment(eq_id)
        now = datetime.now().strftime("%d.%m.%Y %H:%M")
        cur = self.conn.cursor()
        try:
            cur.execute("""
                UPDATE equipment SET
                    name=?, type=?, inventory_number=?, specifications=?,
                    purchase_date=?, cabinet=?, responsible_person=?, status=?,
                    notes=?, updated_at=?
                WHERE id=?
            """, (data["name"], data["type"], data["inventory_number"],
                  data["specifications"], data["purchase_date"], data["cabinet"],
                  data["responsible_person"], data["status"], data["notes"], now, eq_id))
            if cur.rowcount != 1:
                self.conn.rollback()
                raise ValueError("Карточка техники не найдена или была удалена.")

            old_cabinet = old["cabinet"] if old else ""
            new_cabinet = data["cabinet"]
            # Перемещение создаётся только при редактировании уже существующей
            # карточки и только если кабинет действительно изменился.
            if old and self._normalize_cabinet(old_cabinet) != self._normalize_cabinet(new_cabinet):
                cur.execute("""
                    INSERT INTO movements (equipment_id, old_cabinet, new_cabinet, reason, movement_date)
                    VALUES (?, ?, ?, ?, ?)
                """, (eq_id, old_cabinet, new_cabinet,
                      "Автоматически: изменение кабинета при редактировании", now))
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise

    @staticmethod
    def _normalize_cabinet(value):
        """Нормализует кабинет для защиты от ложных перемещений."""
        value = " ".join((value or "").strip().split())
        # Частая незаметная ошибка: английская C вместо русской С.
        value = value.replace("Cерверная", "Серверная")
        return value.casefold()

    def delete_equipment(self, eq_id):
        cur = self.conn.cursor()
        try:
            cur.execute("DELETE FROM movements WHERE equipment_id=?", (eq_id,))
            cur.execute("DELETE FROM equipment WHERE id=?", (eq_id,))
            if cur.rowcount != 1:
                self.conn.rollback()
                raise ValueError("Техника не найдена или уже удалена.")
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise

    def get_equipment(self, eq_id):
        cur = self.conn.cursor()
        cur.execute("SELECT * FROM equipment WHERE id=?", (eq_id,))
        return cur.fetchone()

    def update_equipment_status(self, eq_id, status):
        """Изменяет только состояние техники, сохраняя остальные данные."""
        now = datetime.now().strftime("%d.%m.%Y %H:%M")
        cur = self.conn.cursor()
        cur.execute(
            "UPDATE equipment SET status=?, updated_at=? WHERE id=?",
            (status, now, eq_id),
        )
        self.conn.commit()
        return cur.rowcount > 0

    def get_all_equipment(self, search=None, type_filter=None, status_filter=None):
        query = "SELECT * FROM equipment WHERE 1=1"
        params = []
        if search:
            if search.get("name"):
                query += " AND name LIKE ?"
                params.append(f"%{search['name']}%")
            if search.get("inventory_number"):
                query += " AND inventory_number LIKE ?"
                params.append(f"%{search['inventory_number']}%")
            if search.get("cabinet"):
                cabinet_search = search["cabinet"].strip()
                # В записях вида «10 (694)» число в скобках обозначает номер
                # компьютера, а кабинетом является только часть до скобок.
                cabinet_value = """
                    TRIM(
                        CASE
                            WHEN INSTR(cabinet, '(') > 0
                            THEN SUBSTR(cabinet, 1, INSTR(cabinet, '(') - 1)
                            ELSE cabinet
                        END
                    )
                """
                if cabinet_search.isdigit():
                    # Числовой кабинет ищем точно: «9» не должен находить
                    # кабинеты «10 (694)», «19» и другие похожие значения.
                    query += f" AND {cabinet_value} = ?"
                    params.append(cabinet_search)
                else:
                    # Для названий сохраняем удобный частичный поиск:
                    # например, «Бух» найдёт кабинет «Бухгалтерия».
                    query += f" AND {cabinet_value} LIKE ?"
                    params.append(f"%{cabinet_search}%")
        if type_filter and type_filter != "Все типы":
            query += " AND type=?"
            params.append(type_filter)
        if status_filter and status_filter != "Все состояния":
            query += " AND status=?"
            params.append(status_filter)
        query += " ORDER BY id"
        cur = self.conn.cursor()
        cur.execute(query, params)
        return cur.fetchall()

    def inventory_number_exists(self, inv_number, exclude_id=None):
        cur = self.conn.cursor()
        if exclude_id:
            cur.execute("SELECT id FROM equipment WHERE inventory_number=? AND id<>?", (inv_number, exclude_id))
        else:
            cur.execute("SELECT id FROM equipment WHERE inventory_number=?", (inv_number,))
        return cur.fetchone() is not None

    def add_movement(self, eq_id, old_cabinet, new_cabinet, reason):
        now = datetime.now().strftime("%d.%m.%Y %H:%M")
        cur = self.conn.cursor()
        cur.execute("""
            INSERT INTO movements (equipment_id, old_cabinet, new_cabinet, reason, movement_date)
            VALUES (?, ?, ?, ?, ?)
        """, (eq_id, old_cabinet, new_cabinet, reason, now))
        self.conn.commit()
        return cur.lastrowid

    def record_manual_movement(self, equipment_id, old_cabinet, new_cabinet, reason):
        """Атомарно записывает ручное перемещение и обновляет кабинет техники.

        Возвращает False, если техника не найдена или запись не удалась,
        иначе True. Любое исключение откатывает транзакцию и пробрасывается.
        """
        cur = self.conn.cursor()
        cur.execute("SELECT id FROM equipment WHERE id=?", (equipment_id,))
        if cur.fetchone() is None:
            return False

        now = datetime.now().strftime("%d.%m.%Y %H:%M")
        try:
            cur.execute("""
                INSERT INTO movements (equipment_id, old_cabinet, new_cabinet, reason, movement_date)
                VALUES (?, ?, ?, ?, ?)
            """, (equipment_id, old_cabinet, new_cabinet, reason, now))
            cur.execute(
                "UPDATE equipment SET cabinet=?, updated_at=? WHERE id=?",
                (new_cabinet, now, equipment_id),
            )
            if cur.rowcount != 1:
                self.conn.rollback()
                return False
            self.conn.commit()
            return True
        except Exception:
            self.conn.rollback()
            raise

    def delete_movement(self, movement_id):
        """Удаляет только запись истории, не затрагивая карточку техники."""
        try:
            cur = self.conn.cursor()
            cur.execute("DELETE FROM movements WHERE id=?", (movement_id,))
            self.conn.commit()
            return cur.rowcount > 0
        except Exception:
            self.conn.rollback()
            raise

    def get_all_movements(self):
        cur = self.conn.cursor()
        cur.execute("""
            SELECT m.*, e.name AS eq_name, e.inventory_number AS inv
            FROM movements m
            LEFT JOIN equipment e ON e.id = m.equipment_id
            ORDER BY m.id DESC
        """)
        return cur.fetchall()

    def get_movements_for_equipment(self, eq_id):
        cur = self.conn.cursor()
        cur.execute("SELECT * FROM movements WHERE equipment_id=? ORDER BY id DESC", (eq_id,))
        return cur.fetchall()

    def count_by_type(self):
        cur = self.conn.cursor()
        cur.execute("SELECT type, COUNT(*) AS cnt FROM equipment GROUP BY type ORDER BY cnt DESC")
        return cur.fetchall()

    def count_by_status(self):
        cur = self.conn.cursor()
        cur.execute("SELECT status, COUNT(*) AS cnt FROM equipment GROUP BY status")
        return cur.fetchall()

    def count_by_cabinet(self):
        cur = self.conn.cursor()
        cur.execute("SELECT cabinet, COUNT(*) AS cnt FROM equipment GROUP BY cabinet ORDER BY cnt DESC")
        return cur.fetchall()

    def count_by_responsible(self):
        cur = self.conn.cursor()
        cur.execute("SELECT responsible_person, COUNT(*) AS cnt FROM equipment GROUP BY responsible_person ORDER BY cnt DESC")
        return cur.fetchall()

    def total_count(self):
        cur = self.conn.cursor()
        cur.execute("SELECT COUNT(*) AS cnt FROM equipment")
        return cur.fetchone()["cnt"]

    def count_status(self, status):
        cur = self.conn.cursor()
        cur.execute("SELECT COUNT(*) AS cnt FROM equipment WHERE status=?", (status,))
        return cur.fetchone()["cnt"]

    def total_movements(self):
        cur = self.conn.cursor()
        cur.execute("SELECT COUNT(*) AS cnt FROM movements")
        return cur.fetchone()["cnt"]

    def _seed_data(self):
        sample = [
            ("Ноутбук Lenovo ThinkPad", "Ноутбук", "INV-0001",
             "Intel i5, 16 ГБ ОЗУ, 512 ГБ SSD", "15.01.2023", "101",
             "Иванов И.И.", "В эксплуатации", "Гарантия до 2026 г."),
            ("Компьютер HP ProDesk", "Компьютер", "INV-0002",
             "Intel i7, 32 ГБ ОЗУ, 1 ТБ SSD", "20.03.2022", "102",
             "Петров П.П.", "В эксплуатации", ""),
            ("Монитор Dell 24\"", "Монитор", "INV-0003",
             "24 дюйма, Full HD, IPS", "10.05.2023", "101",
             "Иванов И.И.", "В эксплуатации", ""),
            ("Принтер HP LaserJet", "Принтер", "INV-0004",
             "Лазерный, ч/б, A4", "05.07.2021", "Бухгалтерия",
             "Сидорова А.Н.", "На ремонте", "Замена картриджа"),
            ("МФУ Canon i-SENSYS", "МФУ", "INV-0005",
             "Печать/скан/копир, A4", "12.09.2022", "201",
             "Петров П.П.", "В эксплуатации", ""),
            ("Сервер Dell PowerEdge", "Сервер", "INV-0006",
             "Xeon, 64 ГБ ОЗУ, RAID 10", "01.02.2021", "202",
             "Иванов И.И.", "В эксплуатации", "Основной сервер БД"),
            ("Сетевой коммутатор Cisco", "Сетевое оборудование", "INV-0007",
             "24 порта, Gigabit", "18.04.2022", "202",
             "Иванов И.И.", "В эксплуатации", ""),
            ("Проектор Epson EB", "Проектор", "INV-0008",
             "Full HD, 3500 лм", "22.11.2020", "Директор",
             "Сидорова А.Н.", "Списан", "Перегорела лампа"),
            ("Планшет Samsung Galaxy Tab", "Планшет", "INV-0009",
             "10.5\", 128 ГБ", "30.06.2023", "Директор",
             "Сидорова А.Н.", "В эксплуатации", ""),
            ("ИБП APC Smart-UPS", "ИБП", "INV-0010",
             "1500 ВА, линейно-интерактивный", "14.08.2022", "202",
             "Петров П.П.", "В эксплуатации", ""),
            ("Телефон Cisco IP Phone", "Телефон", "INV-0011",
             "VoIP, ЖК-дисплей", "09.10.2021", "Бухгалтерия",
             "Сидорова А.Н.", "В эксплуатации", ""),
            ("Сканер Epson Perfection", "Сканер", "INV-0012",
             "Планшетный, 4800 dpi", "25.12.2022", "102",
             "Петров П.П.", "На ремонте", "Не распознаётся ПК"),
        ]
        for row in sample:
            self.add_equipment({
                "name": row[0], "type": row[1], "inventory_number": row[2],
                "specifications": row[3], "purchase_date": row[4], "cabinet": row[5],
                "responsible_person": row[6], "status": row[7], "notes": row[8],
            })

        movements = [
            (1, "Склад", "201", "Первичное размещение"),
            (1, "201", "101", "Передача сотруднику Иванову И.И."),
            (2, "Склад", "102", "Первичное размещение"),
            (4, "101", "Бухгалтерия", "Перемещение в бухгалтерию"),
            (6, "Склад", "202", "Установка в серверной"),
            (8, "201", "Директор", "Перемещение в кабинет директора"),
            (8, "Директор", "Склад", "Списание оборудования"),
            (12, "Склад", "102", "Первичное размещение"),
        ]
        for eq_id, old_c, new_c, reason in movements:
            self.add_movement(eq_id, old_c, new_c, reason)

    def close(self):
        self.conn.close()


class EquipmentDocuments:
    """Хранилище вложений в отдельной БД, не меняющее базу учёта техники."""

    MAX_FILE_SIZE = 25 * 1024 * 1024

    def __init__(self, db_path):
        self.db_path = db_path
        if os.path.exists(db_path):
            backup_database(db_path)
        self.conn = sqlite3.connect(db_path)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA foreign_keys=ON")
        self.conn.execute("""
            CREATE TABLE IF NOT EXISTS equipment_documents (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                equipment_id INTEGER NOT NULL,
                inventory_number TEXT NOT NULL,
                file_name TEXT NOT NULL,
                file_data BLOB NOT NULL,
                added_at TEXT NOT NULL
            )
        """)
        self.conn.execute("""
            CREATE INDEX IF NOT EXISTS idx_equipment_documents_equipment
            ON equipment_documents(equipment_id)
        """)
        self.conn.commit()

    def list_for_equipment(self, equipment_id):
        return self.conn.execute(
            """SELECT id, file_name, added_at FROM equipment_documents
               WHERE equipment_id=? ORDER BY id""",
            (equipment_id,),
        ).fetchall()

    def add(self, equipment_id, inventory_number, file_name, file_data):
        if len(file_data) > self.MAX_FILE_SIZE:
            raise ValueError("Размер одного файла не должен превышать 25 МБ.")
        cur = self.conn.execute(
            """INSERT INTO equipment_documents
               (equipment_id, inventory_number, file_name, file_data, added_at)
               VALUES (?, ?, ?, ?, ?)""",
            (equipment_id, inventory_number, file_name, sqlite3.Binary(file_data),
             datetime.now().strftime("%d.%m.%Y %H:%M")),
        )
        self.conn.commit()
        return cur.lastrowid

    def get(self, document_id):
        return self.conn.execute(
            "SELECT id, file_name, file_data FROM equipment_documents WHERE id=?",
            (document_id,),
        ).fetchone()

    def delete(self, document_id):
        cur = self.conn.execute(
            "DELETE FROM equipment_documents WHERE id=?", (document_id,)
        )
        self.conn.commit()
        return cur.rowcount > 0

    def delete_for_equipment(self, equipment_id):
        self.conn.execute(
            "DELETE FROM equipment_documents WHERE equipment_id=?", (equipment_id,)
        )
        self.conn.commit()

    def close(self):
        self.conn.close()


class EquipmentDocumentsDialog(ctk.CTkToplevel):
    """Просмотр, добавление, открытие и удаление файлов техники."""

    ALLOWED_EXTENSIONS = {
        ".pdf", ".doc", ".docx", ".odt", ".rtf", ".txt", ".xls", ".xlsx",
        ".png", ".jpg", ".jpeg",
    }
    FILE_TYPES = [
        ("Документы и изображения", "*.pdf *.doc *.docx *.odt *.rtf *.txt *.xls *.xlsx *.png *.jpg *.jpeg"),
        ("Все файлы", "*.*"),
    ]

    def __init__(self, master, documents_db, equipment):
        super().__init__(master)
        self.documents_db = documents_db
        self.equipment = equipment
        self.title("Документы техники")
        self.geometry("760x470")
        self.minsize(620, 380)
        self.transient(master)
        self.grab_set()

        ctk.CTkLabel(
            self,
            text=f"Документы: {equipment['name']}  •  инв. № {equipment['inventory_number']}",
            font=("Arial", 16, "bold"), text_color="#13293d", wraplength=700,
        ).pack(anchor="w", padx=18, pady=(18, 10))

        table_frame = ctk.CTkFrame(self, fg_color="white", corner_radius=10)
        table_frame.pack(fill="both", expand=True, padx=18, pady=4)
        self.tree = ttk.Treeview(
            table_frame, columns=("name", "added"), show="headings", selectmode="browse"
        )
        self.tree.heading("name", text="Файл")
        self.tree.heading("added", text="Добавлен")
        self.tree.column("name", width=500, anchor="w")
        self.tree.column("added", width=150, anchor="center")
        scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=8)
        scrollbar.pack(side="right", fill="y", padx=(0, 8), pady=8)
        self.tree.bind("<Double-1>", lambda _event: self._open_selected())

        buttons = ctk.CTkFrame(self, fg_color="transparent")
        buttons.pack(fill="x", padx=18, pady=(8, 16))
        ctk.CTkButton(buttons, text="➕ Добавить файл", command=self._add).pack(side="left", padx=4)
        ctk.CTkButton(buttons, text="Открыть", command=self._open_selected).pack(side="left", padx=4)
        ctk.CTkButton(
            buttons, text="Удалить файл", fg_color=COLOR_DANGER,
            hover_color="#a93226", command=self._delete_selected,
        ).pack(side="left", padx=4)
        ctk.CTkButton(buttons, text="Закрыть", fg_color="gray", command=self.destroy).pack(side="right", padx=4)
        self._refresh()

    def _refresh(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for row in self.documents_db.list_for_equipment(self.equipment["id"]):
            self.tree.insert("", "end", iid=str(row["id"]), values=(row["file_name"], row["added_at"]))

    def _selected_id(self):
        selected = self.tree.selection()
        return int(selected[0]) if selected else None

    def _add(self):
        path = filedialog.askopenfilename(
            parent=self, title="Выберите инструкцию или документ", filetypes=self.FILE_TYPES
        )
        if not path:
            return
        try:
            extension = os.path.splitext(path)[1].lower()
            if extension not in self.ALLOWED_EXTENSIONS:
                raise ValueError("Поддерживаются PDF, Word, Excel, TXT и изображения JPG/PNG.")
            size = os.path.getsize(path)
            if size > self.documents_db.MAX_FILE_SIZE:
                raise ValueError("Размер одного файла не должен превышать 25 МБ.")
            with open(path, "rb") as source:
                file_data = source.read(self.documents_db.MAX_FILE_SIZE + 1)
            self.documents_db.add(
                self.equipment["id"], self.equipment["inventory_number"],
                os.path.basename(path), file_data,
            )
            self._refresh()
        except Exception as exc:
            messagebox.showerror("Ошибка", f"Не удалось добавить документ:\n{exc}", parent=self)

    def _open_selected(self):
        document_id = self._selected_id()
        if document_id is None:
            messagebox.showwarning("Внимание", "Выберите документ для открытия.", parent=self)
            return
        try:
            document = self.documents_db.get(document_id)
            if not document:
                raise FileNotFoundError("Документ не найден в хранилище.")
            temp_dir = os.path.join(tempfile.gettempdir(), "BTOTiS_Assets_Documents")
            os.makedirs(temp_dir, exist_ok=True)
            extension = os.path.splitext(os.path.basename(document["file_name"]))[1]
            path = os.path.join(temp_dir, f"document_{document_id}{extension}")
            with open(path, "wb") as target:
                target.write(document["file_data"])
            if hasattr(os, "startfile"):
                os.startfile(path)
            else:
                webbrowser.open("file://" + os.path.abspath(path))
        except Exception as exc:
            messagebox.showerror("Ошибка", f"Не удалось открыть документ:\n{exc}", parent=self)

    def _delete_selected(self):
        document_id = self._selected_id()
        if document_id is None:
            messagebox.showwarning("Внимание", "Выберите документ для удаления.", parent=self)
            return
        row = self.documents_db.get(document_id)
        if not row:
            self._refresh()
            return
        if messagebox.askyesno(
            "Подтверждение", f"Удалить документ «{row['file_name']}»?", parent=self
        ):
            self.documents_db.delete(document_id)
            self._refresh()


# --------------------------------------------------------------------------- #
#                    ДИАЛОГ ДОБАВЛЕНИЯ / РЕДАКТИРОВАНИЯ ТЕХНИКИ                #
# --------------------------------------------------------------------------- #
class EquipmentDialog(ctk.CTkToplevel):
    def __init__(self, master, db, on_save, equipment=None):
        super().__init__(master)
        self.db = db
        self.on_save = on_save
        self.equipment = equipment

        title = "Редактирование техники" if equipment else "Добавление техники"
        self.title(title)
        self.geometry("520x640")
        self.resizable(False, False)
        self.grab_set()

        self._build_form(title)
        if equipment:
            self._fill_form()

    def _build_form(self, title):
        ctk.CTkLabel(self, text=title, font=("Arial", 18, "bold")).pack(pady=12)

        form = ctk.CTkScrollableFrame(self, width=480, height=520)
        form.pack(padx=10, pady=5, fill="both", expand=True)

        self.entries = {}

        self._add_label(form, "Наименование *")
        self.entries["name"] = ctk.CTkEntry(form, width=440)
        self.entries["name"].pack(pady=(0, 8))

        self._add_label(form, "Тип устройства *")
        self.entries["type"] = ctk.CTkComboBox(form, width=440, values=DEVICE_TYPES)
        self.entries["type"].set(DEVICE_TYPES[0])
        self.entries["type"].pack(pady=(0, 8))

        self._add_label(form, "Инвентарный номер * (уникальный)")
        self.entries["inventory_number"] = ctk.CTkEntry(form, width=440)
        self.entries["inventory_number"].pack(pady=(0, 8))

        self._add_label(form, "Характеристики")
        self.entries["specifications"] = ctk.CTkTextbox(form, width=440, height=60)
        self.entries["specifications"].pack(pady=(0, 8))

        self._add_label(form, "Дата приобретения (ДД.ММ.ГГГГ)")
        self.entries["purchase_date"] = ctk.CTkEntry(form, width=440, placeholder_text="01.01.2024")
        self.entries["purchase_date"].pack(pady=(0, 8))

        self._add_label(form, "Кабинет")
        self.entries["cabinet"] = ctk.CTkEntry(form, width=440)
        self.entries["cabinet"].pack(pady=(0, 8))

        self._add_label(form, "Ответственное лицо")
        self.entries["responsible_person"] = ctk.CTkEntry(form, width=440)
        self.entries["responsible_person"].pack(pady=(0, 8))

        self._add_label(form, "Состояние")
        self.entries["status"] = ctk.CTkComboBox(form, width=440, values=STATUSES)
        self.entries["status"].set(STATUSES[0])
        self.entries["status"].pack(pady=(0, 8))

        self._add_label(form, "Примечания")
        self.entries["notes"] = ctk.CTkTextbox(form, width=440, height=60)
        self.entries["notes"].pack(pady=(0, 8))

        # Буфер обмена для всех текстовых полей карточки, включая работу
        # сочетаний Ctrl+C/V/X/A при русской раскладке клавиатуры.
        for field_name in (
            "name", "inventory_number", "specifications", "purchase_date",
            "cabinet", "responsible_person", "notes"
        ):
            enable_clipboard_actions(self.entries[field_name])

        btns = ctk.CTkFrame(self, fg_color="transparent")
        btns.pack(pady=10)
        ctk.CTkButton(btns, text="💾 Сохранить", width=160, command=self._save).pack(side="left", padx=6)
        ctk.CTkButton(btns, text="Отмена", width=160, fg_color="gray", command=self.destroy).pack(side="left", padx=6)

    def _add_label(self, parent, text):
        ctk.CTkLabel(parent, text=text, anchor="w", font=("Arial", 12)).pack(fill="x", padx=4, pady=(6, 2))

    def _fill_form(self):
        e = self.equipment
        self.entries["name"].insert(0, e["name"])
        self.entries["type"].set(e["type"])
        self.entries["inventory_number"].insert(0, e["inventory_number"])
        self.entries["specifications"].insert("1.0", e["specifications"] or "")
        self.entries["purchase_date"].insert(0, e["purchase_date"] or "")
        self.entries["cabinet"].insert(0, e["cabinet"] or "")
        self.entries["responsible_person"].insert(0, e["responsible_person"] or "")
        self.entries["status"].set(e["status"])
        self.entries["notes"].insert("1.0", e["notes"] or "")

    def _collect_data(self):
        return {
            "name": self.entries["name"].get().strip(),
            "type": self.entries["type"].get(),
            "inventory_number": self.entries["inventory_number"].get().strip(),
            "specifications": self.entries["specifications"].get("1.0", "end").strip(),
            "purchase_date": self.entries["purchase_date"].get().strip(),
            "cabinet": self.entries["cabinet"].get().strip(),
            "responsible_person": self.entries["responsible_person"].get().strip(),
            "status": self.entries["status"].get(),
            "notes": self.entries["notes"].get("1.0", "end").strip(),
        }

    def _save(self):
        data = self._collect_data()

        if not data["name"]:
            messagebox.showwarning("Внимание", "Введите наименование техники.", parent=self)
            return
        if not data["inventory_number"]:
            messagebox.showwarning("Внимание", "Введите инвентарный номер.", parent=self)
            return

        exclude = self.equipment["id"] if self.equipment else None
        if self.db.inventory_number_exists(data["inventory_number"], exclude):
            messagebox.showerror("Ошибка", f"Инвентарный номер «{data['inventory_number']}» уже существует.", parent=self)
            return

        if data["purchase_date"]:
            try:
                datetime.strptime(data["purchase_date"], "%d.%m.%Y")
            except ValueError:
                messagebox.showwarning("Внимание", "Дата должна быть в формате ДД.ММ.ГГГГ (например 01.01.2024).", parent=self)
                return

        if self.equipment:
            try:
                self.db.update_equipment(self.equipment["id"], data)
            except Exception as exc:
                messagebox.showerror(
                    "Ошибка",
                    "Не удалось сохранить изменения техники.\n\n"
                    f"Подробности: {exc}",
                    parent=self,
                )
                return
            messagebox.showinfo("Успех", "Данные техники обновлены.", parent=self)
        else:
            try:
                self.db.add_equipment(data)
            except Exception as exc:
                messagebox.showerror(
                    "Ошибка",
                    "Не удалось добавить технику.\n\n"
                    f"Подробности: {exc}",
                    parent=self,
                )
                return
            messagebox.showinfo("Успех", "Техника добавлена.", parent=self)

        self.on_save()
        self.destroy()


# --------------------------------------------------------------------------- #
#                       ДИАЛОГ ДОБАВЛЕНИЯ ПЕРЕМЕЩЕНИЯ                          #
# --------------------------------------------------------------------------- #
class MovementDialog(ctk.CTkToplevel):
    def __init__(self, master, db, on_save):
        super().__init__(master)
        self.db = db
        self.on_save = on_save
        self.title("Добавление перемещения")
        self.geometry("460x420")
        self.resizable(False, False)
        self.grab_set()

        self.equipment_list = self.db.get_all_equipment()
        self.eq_map = {f"{e['inventory_number']} — {e['name']}": e for e in self.equipment_list}
        self._build_form()

    def _build_form(self):
        ctk.CTkLabel(self, text="Новое перемещение", font=("Arial", 18, "bold")).pack(pady=12)

        frame = ctk.CTkFrame(self, fg_color="transparent")
        frame.pack(padx=20, fill="both", expand=True)

        ctk.CTkLabel(frame, text="Техника *", anchor="w").pack(fill="x", pady=(6, 2))
        values = list(self.eq_map.keys()) or ["Нет техники"]
        self.eq_combo = ctk.CTkComboBox(frame, width=400, values=values, command=self._on_select)
        self.eq_combo.set(values[0])
        self.eq_combo.pack(pady=(0, 8))

        ctk.CTkLabel(frame, text="Старый кабинет", anchor="w").pack(fill="x", pady=(6, 2))
        self.old_entry = ctk.CTkEntry(frame, width=400)
        self.old_entry.pack(pady=(0, 8))

        ctk.CTkLabel(frame, text="Новый кабинет *", anchor="w").pack(fill="x", pady=(6, 2))
        self.new_entry = ctk.CTkEntry(frame, width=400)
        self.new_entry.pack(pady=(0, 8))

        ctk.CTkLabel(frame, text="Причина перемещения", anchor="w").pack(fill="x", pady=(6, 2))
        self.reason_entry = ctk.CTkEntry(frame, width=400)
        self.reason_entry.pack(pady=(0, 8))

        for entry in (self.old_entry, self.new_entry, self.reason_entry):
            enable_clipboard_actions(entry)

        self._on_select(self.eq_combo.get())

        btns = ctk.CTkFrame(self, fg_color="transparent")
        btns.pack(pady=12)
        ctk.CTkButton(btns, text="💾 Сохранить", width=150, command=self._save).pack(side="left", padx=6)
        ctk.CTkButton(btns, text="Отмена", width=150, fg_color="gray", command=self.destroy).pack(side="left", padx=6)

    def _on_select(self, choice):
        eq = self.eq_map.get(choice)
        if eq:
            self.old_entry.delete(0, "end")
            self.old_entry.insert(0, eq["cabinet"] or "")

    def _save(self):
        choice = self.eq_combo.get()
        eq = self.eq_map.get(choice)
        if not eq:
            messagebox.showwarning("Внимание", "Выберите технику.", parent=self)
            return
        new_cabinet = self.new_entry.get().strip()
        if not new_cabinet:
            messagebox.showwarning("Внимание", "Укажите новый кабинет.", parent=self)
            return

        old_cabinet = self.old_entry.get().strip()
        reason = self.reason_entry.get().strip() or "Ручное перемещение"

        if self.db._normalize_cabinet(old_cabinet) == self.db._normalize_cabinet(new_cabinet):
            messagebox.showwarning("Внимание", "Новый кабинет совпадает со старым.", parent=self)
            return

        try:
            ok = self.db.record_manual_movement(eq["id"], old_cabinet, new_cabinet, reason)
        except Exception as e:
            messagebox.showerror(
                "Ошибка",
                f"Не удалось сохранить перемещение.\n\n{e}",
                parent=self,
            )
            return

        if not ok:
            messagebox.showwarning(
                "Внимание",
                "Техника удалена или недоступна. Перемещение не сохранено.",
                parent=self,
            )
            return

        messagebox.showinfo("Успех", "Перемещение добавлено.", parent=self)
        self.on_save()
        self.destroy()

# --------------------------------------------------------------------------- #
#                            ГЛАВНОЕ ОКНО ПРИЛОЖЕНИЯ                           #
# --------------------------------------------------------------------------- #
class MainApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.db = Database()
        # Вложения хранятся отдельно: база учёта техники и её схема не меняются.
        documents_db_path = os.path.join(
            os.path.dirname(os.path.abspath(self.db.db_path)), "btotis_documents.db"
        )
        self.documents_db = EquipmentDocuments(documents_db_path)

        self.title(f"{APP_NAME} {APP_VERSION} - Материально-техническая база")
        self.geometry("1200x700")
        self.minsize(1100, 650)

        self._init_treeview_style()

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._build_sidebar()
        self._build_main_area()

        self.sections = {
            "dashboard": self.show_dashboard,
            "equipment": self.show_equipment,
            "reserve": self.show_reserve,
            "movements": self.show_movements,
            "reports": self.show_reports,
            "export": self.show_export,
            "about": self.show_about,
        }

        self.show_dashboard()

    def _init_treeview_style(self):
        style = ttk.Style()
        style.theme_use("default")
        style.configure("Treeview", background="#ffffff", foreground="#000000", rowheight=26, fieldbackground="#ffffff", font=("Arial", 10))
        style.configure("Treeview.Heading", font=("Arial", 10, "bold"), background="#1f6aa5", foreground="white")
        style.map("Treeview", background=[("selected", "#1f6aa5")], foreground=[("selected", "white")])

    def _build_sidebar(self):
        self.sidebar = ctk.CTkFrame(self, width=230, corner_radius=0, fg_color="#13293d")
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_propagate(False)

        ctk.CTkLabel(self.sidebar, text="БТОТиС", font=("Arial", 26, "bold"), text_color="white").pack(pady=(24, 0))
        ctk.CTkLabel(self.sidebar, text="Материально-техническая база", font=("Arial", 13), text_color="#9bbcd6").pack(pady=(0, 24))

        menu_items = [
            ("📊  Панель управления", "dashboard"),
            ("📦  Управление техникой", "equipment"),
            ("📥  В резерве", "reserve"),
            ("🚚  Перемещения", "movements"),
            ("📈  Отчёты", "reports"),
            ("📎  Экспорт", "export"),
            ("ℹ️  О программе", "about"),
        ]
        self.menu_buttons = {}
        for text, key in menu_items:
            btn = ctk.CTkButton(self.sidebar, text=text, anchor="w", height=44, font=("Arial", 14), corner_radius=8, fg_color="transparent", hover_color="#1f6aa5", command=lambda k=key: self.sections[k]())
            btn.pack(fill="x", padx=14, pady=4)
            self.menu_buttons[key] = btn

        ctk.CTkLabel(
            self.sidebar,
            text="© 2026 Хохлов С. В.\nВсе права защищены",
            font=("Arial", 10),
            text_color="#5d7891",
            justify="center",
        ).pack(side="bottom", pady=16)

    def _highlight_menu(self, active_key):
        for key, btn in self.menu_buttons.items():
            if key == active_key:
                btn.configure(fg_color="#1f6aa5")
            else:
                btn.configure(fg_color="transparent")

    def _build_main_area(self):
        self.main_area = ctk.CTkFrame(self, corner_radius=0, fg_color="#eef2f5")
        self.main_area.grid(row=0, column=1, sticky="nsew")
        self.main_area.grid_rowconfigure(0, weight=1)
        self.main_area.grid_columnconfigure(0, weight=1)

    def _clear_main_area(self):
        for widget in self.main_area.winfo_children():
            widget.destroy()

    def _section_header(self, parent, title):
        ctk.CTkLabel(parent, text=title, font=("Arial", 24, "bold"), text_color="#13293d").pack(anchor="w", padx=24, pady=(20, 10))

    def show_about(self):
        self._highlight_menu("about")
        self._clear_main_area()

        container = ctk.CTkFrame(self.main_area, fg_color="transparent")
        container.grid(row=0, column=0, sticky="nsew")

        self._section_header(container, "ℹ️  О программе")

        card = ctk.CTkFrame(container, fg_color="white", corner_radius=14)
        # Внутри container используется только pack: смешивание pack и grid
        # приводит к тому, что карточка «О программе» не отображается.
        card.pack(anchor="n", padx=80, pady=24)

        ctk.CTkLabel(card, text="БТОТиС", font=("Arial", 34, "bold"), text_color="#13293d").pack(padx=70, pady=(34, 2))
        ctk.CTkLabel(card, text="ASSETS", font=("Arial", 16, "bold"), text_color=COLOR_PRIMARY).pack(pady=(0, 12))
        ctk.CTkLabel(
            card,
            text="Система учёта IT-оборудования\nобразовательной организации",
            font=("Arial", 16),
            text_color="#444444",
            justify="center",
        ).pack(pady=(0, 20))

        info = ctk.CTkFrame(card, fg_color="#eef2f5", corner_radius=10)
        info.pack(fill="x", padx=36, pady=4)
        ctk.CTkLabel(info, text=f"Версия: {APP_VERSION}", font=("Arial", 13, "bold"), text_color="#13293d").pack(pady=(14, 4))
        ctk.CTkLabel(info, text="Автор и правообладатель", font=("Arial", 12), text_color="gray").pack(pady=(8, 2))
        ctk.CTkLabel(info, text=APP_AUTHOR, font=("Arial", 16, "bold"), text_color=COLOR_PRIMARY).pack(pady=(0, 14))

        ctk.CTkLabel(
            card,
            text="Программа создана по личной инициативе автора\nдля организации учёта IT-оборудования.",
            font=("Arial", 12),
            text_color="#555555",
            justify="center",
        ).pack(pady=(18, 12))
        ctk.CTkLabel(card, text=APP_COPYRIGHT, font=("Arial", 11), text_color="gray").pack(padx=30, pady=(0, 26))

    def show_dashboard(self):
        self._highlight_menu("dashboard")
        self._clear_main_area()

        container = ctk.CTkScrollableFrame(self.main_area, fg_color="transparent")
        container.grid(row=0, column=0, sticky="nsew")

        self._section_header(container, "📊  Панель управления")

        cards_frame = ctk.CTkFrame(container, fg_color="transparent")
        cards_frame.pack(fill="x", padx=24, pady=8)

        total = self.db.total_count()
        in_use = self.db.count_status("В эксплуатации")
        reserve = self.db.count_status("В резерве")
        repair = self.db.count_status("На ремонте")
        decommissioned = self.db.count_status("Списан")
        moves = self.db.total_movements()

        cards = [
            ("Всего техники", total, COLOR_PRIMARY, "📦", "all"),
            ("В эксплуатации", in_use, COLOR_SUCCESS, "✅", "В эксплуатации"),
            ("В резерве", reserve, "#607d8b", "📥", "reserve"),
            ("На ремонте", repair, COLOR_WARNING, "🔧", "На ремонте"),
            ("Списано", decommissioned, COLOR_DANGER, "🗑️", "Списан"),
            ("Перемещений", moves, "#6c5ce7", "🚚", "movements"),
        ]
        
        for i, (label, value, color, icon, action) in enumerate(cards):
            card = ctk.CTkFrame(cards_frame, fg_color=color, corner_radius=12, width=125, height=110)
            card.grid(row=0, column=i, padx=4, pady=8, sticky="nsew")
            card.grid_propagate(False)
            cards_frame.grid_columnconfigure(i, weight=1)
            
            def make_command(a=action):
                return lambda event=None: self._on_card_click(a)
            
            card.bind("<Button-1>", make_command())
            
            icon_widget = ctk.CTkLabel(card, text=icon, font=("Arial", 26), text_color="white")
            icon_widget.pack(pady=(14, 0))
            value_widget = ctk.CTkLabel(card, text=str(value), font=("Arial", 30, "bold"), text_color="white")
            value_widget.pack()
            label_widget = ctk.CTkLabel(card, text=label, font=("Arial", 12), text_color="white")
            label_widget.pack(pady=(0, 10))
            for widget in (icon_widget, value_widget, label_widget):
                widget.bind("<Button-1>", make_command())

        ctk.CTkLabel(container, text="Распределение по типам устройств", font=("Arial", 17, "bold"), text_color="#13293d").pack(anchor="w", padx=24, pady=(20, 6))

        types_frame = ctk.CTkFrame(container, fg_color="white", corner_radius=10)
        types_frame.pack(fill="x", padx=24, pady=4)
        type_rows = self.db.count_by_type()
        if not type_rows:
            ctk.CTkLabel(types_frame, text="Нет данных", font=("Arial", 13)).pack(pady=12)
        for r in type_rows:
            row = ctk.CTkFrame(types_frame, fg_color="transparent")
            row.pack(fill="x", padx=16, pady=3)
            ctk.CTkLabel(row, text=r["type"], font=("Arial", 13), anchor="w").pack(side="left")
            ctk.CTkLabel(row, text=f"{r['cnt']} шт.", font=("Arial", 13, "bold"), text_color=COLOR_PRIMARY, anchor="e").pack(side="right")

        ctk.CTkLabel(container, text="Последние перемещения", font=("Arial", 17, "bold"), text_color="#13293d").pack(anchor="w", padx=24, pady=(20, 6))
        recent_frame = ctk.CTkFrame(container, fg_color="white", corner_radius=10)
        recent_frame.pack(fill="x", padx=24, pady=(4, 20))
        recent = self.db.get_all_movements()[:5]
        if not recent:
            ctk.CTkLabel(recent_frame, text="Нет перемещений", font=("Arial", 13)).pack(pady=12)
        for m in recent:
            text = f"{m['movement_date']}  •  {m['eq_name'] or '—'}:  {m['old_cabinet'] or '—'} → {m['new_cabinet'] or '—'}"
            ctk.CTkLabel(recent_frame, text=text, font=("Arial", 12), anchor="w").pack(fill="x", padx=16, pady=3)

    def _on_card_click(self, action):
        """Обработчик клика по карточке на панели управления"""
        if action == "movements":
            self.show_movements()
        elif action == "reserve":
            self.show_reserve()
        elif action == "all":
            self.show_equipment()
            self.filter_status.set("Все состояния")
            self._refresh_equipment_table()
        else:
            self.show_equipment()
            self.filter_status.set(action)
            self._refresh_equipment_table()

    def show_equipment(self):
        self._highlight_menu("equipment")
        self._clear_main_area()

        container = ctk.CTkFrame(self.main_area, fg_color="transparent")
        container.grid(row=0, column=0, sticky="nsew")
        container.grid_rowconfigure(3, weight=1)
        container.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(container, text="📦  Управление техникой", font=("Arial", 24, "bold"), text_color="#13293d").grid(row=0, column=0, sticky="w", padx=24, pady=(20, 10))

        search_frame = ctk.CTkFrame(container, fg_color="white", corner_radius=10)
        search_frame.grid(row=1, column=0, sticky="ew", padx=24, pady=4)

        ctk.CTkLabel(search_frame, text="🔍 Поиск:", font=("Arial", 13, "bold")).grid(row=0, column=0, padx=(12, 6), pady=10)
        self.search_name = ctk.CTkEntry(search_frame, placeholder_text="Наименование", width=180)
        self.search_name.grid(row=0, column=1, padx=4, pady=10)
        self.search_inv = ctk.CTkEntry(search_frame, placeholder_text="Инв. номер", width=150)
        self.search_inv.grid(row=0, column=2, padx=4, pady=10)
        self.search_cabinet = ctk.CTkEntry(search_frame, placeholder_text="Кабинет", width=120)
        self.search_cabinet.grid(row=0, column=3, padx=4, pady=10)

        ctk.CTkButton(search_frame, text="Найти", width=80, command=self._refresh_equipment_table).grid(row=0, column=4, padx=4)
        ctk.CTkButton(search_frame, text="Сброс", width=80, fg_color="gray", command=self._reset_equipment_search).grid(row=0, column=5, padx=(4, 12))
        ctk.CTkButton(search_frame, text="▣ QR-код", width=100, fg_color="#6c5ce7", hover_color="#5948d8", command=self._show_qr_code).grid(row=0, column=6, padx=(0, 12))

        filter_frame = ctk.CTkFrame(container, fg_color="white", corner_radius=10)
        filter_frame.grid(row=2, column=0, sticky="ew", padx=24, pady=4)

        ctk.CTkLabel(filter_frame, text="Фильтры:", font=("Arial", 13, "bold")).grid(row=0, column=0, padx=(12, 6), pady=10)
        ctk.CTkLabel(filter_frame, text="Тип:").grid(row=0, column=1, padx=(8, 4))
        self.filter_type = ctk.CTkComboBox(filter_frame, width=200, values=["Все типы"] + DEVICE_TYPES, command=lambda _: self._refresh_equipment_table())
        self.filter_type.set("Все типы")
        self.filter_type.grid(row=0, column=2, padx=4)

        ctk.CTkLabel(filter_frame, text="Состояние:").grid(row=0, column=3, padx=(12, 4))
        self.filter_status = ctk.CTkComboBox(filter_frame, width=180, values=["Все состояния"] + STATUSES, command=lambda _: self._refresh_equipment_table())
        self.filter_status.set("Все состояния")
        self.filter_status.grid(row=0, column=4, padx=4)

        ctk.CTkButton(filter_frame, text="➕ Добавить", width=120, fg_color=COLOR_SUCCESS, hover_color="#27ae60", command=self._add_equipment).grid(row=0, column=5, padx=(20, 4))
        ctk.CTkButton(filter_frame, text="✏️ Редактировать", width=140, command=self._edit_equipment).grid(row=0, column=6, padx=4)
        ctk.CTkButton(filter_frame, text="🗑️ Удалить", width=110, fg_color=COLOR_DANGER, hover_color="#a93226", command=self._delete_equipment).grid(row=0, column=7, padx=(4, 12))

        documents_frame = ctk.CTkFrame(container, fg_color="transparent")
        documents_frame.grid(row=4, column=0, sticky="ew", padx=24, pady=(0, 6))
        ctk.CTkButton(
            documents_frame, text="📄 Инструкции и документы", width=210,
            command=self._manage_equipment_documents,
        ).pack(side="left")
        ctk.CTkLabel(
            documents_frame,
            text="Файлы сохраняются отдельно от базы учёта техники.",
            font=("Arial", 11), text_color="#607080",
        ).pack(side="left", padx=12)

        table_frame = ctk.CTkFrame(container, fg_color="white", corner_radius=10)
        table_frame.grid(row=3, column=0, sticky="nsew", padx=24, pady=(4, 20))
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        columns = ("id", "name", "type", "inv", "cabinet", "responsible", "status", "date")
        headers = {"id": "ID", "name": "Наименование", "type": "Тип", "inv": "Инв. номер", "cabinet": "Кабинет", "responsible": "Ответственный", "status": "Состояние", "date": "Дата приобр."}
        widths = {"id": 40, "name": 220, "type": 130, "inv": 100, "cabinet": 100, "responsible": 130, "status": 130, "date": 110}
        self.eq_tree = ttk.Treeview(table_frame, columns=columns, show="headings")
        for c in columns:
            self.eq_tree.heading(c, text=headers[c])
            self.eq_tree.column(c, width=widths[c], anchor="w")

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.eq_tree.yview)
        self.eq_tree.configure(yscrollcommand=vsb.set)
        self.eq_tree.grid(row=0, column=0, sticky="nsew", padx=(8, 0), pady=8)
        vsb.grid(row=0, column=1, sticky="ns", pady=8, padx=(0, 8))

        self.eq_tree.bind("<Double-1>", lambda e: self._edit_equipment())
        self._refresh_equipment_table()

    def _refresh_equipment_table(self):
        for item in self.eq_tree.get_children():
            self.eq_tree.delete(item)

        search = {"name": self.search_name.get().strip(), "inventory_number": self.search_inv.get().strip(), "cabinet": self.search_cabinet.get().strip()}
        rows = self.db.get_all_equipment(search=search, type_filter=self.filter_type.get(), status_filter=self.filter_status.get())
        for r in rows:
            self.eq_tree.insert("", "end", values=(r["id"], r["name"], r["type"], r["inventory_number"], r["cabinet"], r["responsible_person"], r["status"], r["purchase_date"]))

    def _reset_equipment_search(self):
        self.search_name.delete(0, "end")
        self.search_inv.delete(0, "end")
        self.search_cabinet.delete(0, "end")
        self.filter_type.set("Все типы")
        self.filter_status.set("Все состояния")
        self._refresh_equipment_table()

    def _get_selected_equipment_id(self):
        sel = self.eq_tree.selection()
        if not sel:
            return None
        return self.eq_tree.item(sel[0])["values"][0]

    def _add_equipment(self):
        EquipmentDialog(self, self.db, on_save=self._refresh_equipment_table)

    def _edit_equipment(self):
        eq_id = self._get_selected_equipment_id()
        if eq_id is None:
            messagebox.showwarning("Внимание", "Выберите технику для редактирования.")
            return
        equipment = self.db.get_equipment(eq_id)
        if not equipment:
            messagebox.showerror("Ошибка", "Карточка выбранной техники не найдена.")
            self._refresh_equipment_table()
            return
        EquipmentDialog(self, self.db, on_save=self._refresh_equipment_table, equipment=equipment)

    def _manage_equipment_documents(self):
        eq_id = self._get_selected_equipment_id()
        if eq_id is None:
            messagebox.showwarning("Внимание", "Выберите технику, к которой нужно прикрепить документ.")
            return
        equipment = self.db.get_equipment(eq_id)
        if not equipment:
            messagebox.showerror("Ошибка", "Карточка выбранной техники не найдена.")
            self._refresh_equipment_table()
            return
        EquipmentDocumentsDialog(self, self.documents_db, equipment)

    def _show_qr_code(self):
        eq_id = self._get_selected_equipment_id()
        if eq_id is None:
            messagebox.showwarning("Внимание", "Выберите технику для создания QR-кода.")
            return

        equipment = self.db.get_equipment(eq_id)
        if not equipment:
            messagebox.showerror("Ошибка", "Карточка выбранной техники не найдена.")
            return

        qr_text = (
            "БТОТиС — карточка техники\n"
            f"Наименование: {equipment['name'] or '—'}\n"
            f"Тип: {equipment['type'] or '—'}\n"
            f"Инвентарный номер: {equipment['inventory_number'] or '—'}\n"
            f"Кабинет: {equipment['cabinet'] or '—'}\n"
            f"Ответственный: {equipment['responsible_person'] or '—'}\n"
            f"Состояние: {equipment['status'] or '—'}\n"
            f"Характеристики: {equipment['specifications'] or '—'}"
        )

        qr = qrcode.QRCode(
            version=None,
            error_correction=qrcode.constants.ERROR_CORRECT_M,
            box_size=10,
            border=4,
        )
        qr.add_data(qr_text)
        qr.make(fit=True)
        qr_image = qr.make_image(fill_color="black", back_color="white")
        if hasattr(qr_image, "get_image"):
            qr_image = qr_image.get_image()
        qr_image = qr_image.convert("RGB")

        win = ctk.CTkToplevel(self)
        win.title("QR-код техники")
        win.geometry("470x590")
        win.resizable(False, False)
        win.grab_set()

        ctk.CTkLabel(win, text="QR-код техники", font=("Arial", 20, "bold")).pack(pady=(18, 4))
        ctk.CTkLabel(
            win,
            text=f"{equipment['name']}\nИнв. номер: {equipment['inventory_number']}",
            font=("Arial", 13),
            justify="center",
        ).pack(pady=(0, 10))

        qr_ctk_image = ctk.CTkImage(light_image=qr_image, dark_image=qr_image, size=(330, 330))
        qr_label = ctk.CTkLabel(win, text="", image=qr_ctk_image)
        qr_label.pack(pady=6)
        # Сохраняем ссылки, чтобы Tkinter не удалил изображение из памяти.
        win.qr_pil_image = qr_image
        win.qr_ctk_image = qr_ctk_image

        ctk.CTkLabel(
            win,
            text="QR-код содержит характеристики, кабинет,\nответственного и состояние техники.",
            font=("Arial", 12),
            text_color="gray",
            justify="center",
        ).pack(pady=6)

        def save_qr():
            safe_inv = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in str(equipment["inventory_number"]))
            path = filedialog.asksaveasfilename(
                parent=win,
                title="Сохранить QR-код",
                defaultextension=".png",
                filetypes=[("PNG изображение", "*.png")],
                initialfile=f"QR_{safe_inv or equipment['id']}.png",
            )
            if not path:
                return
            try:
                qr_image.save(path, format="PNG")
                messagebox.showinfo("Готово", f"QR-код сохранён:\n{path}", parent=win)
            except Exception as exc:
                messagebox.showerror("Ошибка", f"Не удалось сохранить QR-код:\n{exc}", parent=win)

        buttons = ctk.CTkFrame(win, fg_color="transparent")
        buttons.pack(pady=10)
        ctk.CTkButton(buttons, text="💾 Сохранить PNG", width=170, command=save_qr).pack(side="left", padx=6)
        ctk.CTkButton(buttons, text="Закрыть", width=120, fg_color="gray", command=win.destroy).pack(side="left", padx=6)

    def _delete_equipment(self):
        eq_id = self._get_selected_equipment_id()
        if eq_id is None:
            messagebox.showwarning("Внимание", "Выберите технику для удаления.")
            return
        equipment = self.db.get_equipment(eq_id)
        if not equipment:
            messagebox.showerror("Ошибка", "Карточка выбранной техники не найдена.")
            self._refresh_equipment_table()
            return
        if messagebox.askyesno("Подтверждение", f"Удалить технику «{equipment['name']}» (инв. {equipment['inventory_number']})?\nБудут удалены история перемещений и прикреплённые документы. Перед удалением создаются резервные копии."):
            try:
                backup_path = backup_database(self.db.db_path)
                documents_backup_path = backup_database(self.documents_db.db_path)
            except Exception:
                backup_path = None
                documents_backup_path = None
            if backup_path is None or documents_backup_path is None:
                messagebox.showerror(
                    "Ошибка",
                    "Не удалось создать резервные копии базы или документов. Удаление отменено.",
                )
                return
            try:
                self.db.delete_equipment(eq_id)
                self.documents_db.delete_for_equipment(eq_id)
            except Exception as exc:
                messagebox.showerror(
                    "Ошибка",
                    "Не удалось удалить технику.\n\n"
                    f"Подробности: {exc}",
                )
                return
            self._refresh_equipment_table()
            messagebox.showinfo("Успех", "Техника удалена.")

    def show_reserve(self):
        """Показывает отдельный список техники со статусом «В резерве»."""
        self._highlight_menu("reserve")
        self._clear_main_area()

        container = ctk.CTkFrame(self.main_area, fg_color="transparent")
        container.grid(row=0, column=0, sticky="nsew")
        container.grid_rowconfigure(2, weight=1)
        container.grid_columnconfigure(0, weight=1)

        header_frame = ctk.CTkFrame(container, fg_color="transparent")
        header_frame.grid(row=0, column=0, sticky="ew", padx=24, pady=(20, 10))
        ctk.CTkLabel(
            header_frame,
            text="📥  Техника в резерве",
            font=("Arial", 24, "bold"),
            text_color="#13293d",
        ).pack(side="left")
        self.reserve_count_label = ctk.CTkLabel(
            header_frame,
            text="",
            font=("Arial", 13, "bold"),
            text_color=COLOR_PRIMARY,
        )
        self.reserve_count_label.pack(side="right", padx=8)

        action_frame = ctk.CTkFrame(container, fg_color="white", corner_radius=10)
        action_frame.grid(row=1, column=0, sticky="ew", padx=24, pady=4)

        ctk.CTkLabel(action_frame, text="🔍 Поиск:", font=("Arial", 13, "bold")).grid(row=0, column=0, padx=(12, 6), pady=10)
        self.reserve_search_name = ctk.CTkEntry(action_frame, placeholder_text="Наименование", width=170)
        self.reserve_search_name.grid(row=0, column=1, padx=4, pady=10)
        self.reserve_search_inv = ctk.CTkEntry(action_frame, placeholder_text="Инв. номер", width=140)
        self.reserve_search_inv.grid(row=0, column=2, padx=4, pady=10)
        self.reserve_search_cabinet = ctk.CTkEntry(action_frame, placeholder_text="Кабинет", width=110)
        self.reserve_search_cabinet.grid(row=0, column=3, padx=4, pady=10)

        ctk.CTkButton(action_frame, text="Найти", width=75, command=self._refresh_reserve_table).grid(row=0, column=4, padx=4)
        ctk.CTkButton(action_frame, text="Сброс", width=75, fg_color="gray", command=self._reset_reserve_search).grid(row=0, column=5, padx=4)
        ctk.CTkButton(action_frame, text="✏️ Редактировать", width=140, command=self._edit_reserve_equipment).grid(row=1, column=1, padx=4, pady=(0, 10))
        ctk.CTkButton(
            action_frame,
            text="✅ В эксплуатацию",
            width=155,
            fg_color=COLOR_SUCCESS,
            hover_color="#278c61",
            command=self._return_reserve_to_operation,
        ).grid(row=1, column=2, padx=4, pady=(0, 10))
        ctk.CTkLabel(
            action_frame,
            text="Двойной щелчок по строке — открыть карточку техники",
            font=("Arial", 12),
            text_color="gray",
        ).grid(row=1, column=3, columnspan=3, sticky="w", padx=12, pady=(0, 10))

        for entry in (self.reserve_search_name, self.reserve_search_inv, self.reserve_search_cabinet):
            enable_clipboard_actions(entry)
            entry.bind("<Return>", lambda _event: self._refresh_reserve_table())

        table_frame = ctk.CTkFrame(container, fg_color="white", corner_radius=10)
        table_frame.grid(row=2, column=0, sticky="nsew", padx=24, pady=(4, 20))
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        columns = ("id", "name", "type", "inv", "cabinet", "responsible", "status", "date")
        headers = {
            "id": "ID", "name": "Наименование", "type": "Тип",
            "inv": "Инв. номер", "cabinet": "Кабинет",
            "responsible": "Ответственный", "status": "Состояние",
            "date": "Дата приобр.",
        }
        widths = {
            "id": 40, "name": 220, "type": 130, "inv": 100,
            "cabinet": 100, "responsible": 130, "status": 110, "date": 110,
        }
        self.reserve_tree = ttk.Treeview(table_frame, columns=columns, show="headings")
        for column in columns:
            self.reserve_tree.heading(column, text=headers[column])
            self.reserve_tree.column(column, width=widths[column], anchor="w")

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.reserve_tree.yview)
        self.reserve_tree.configure(yscrollcommand=vsb.set)
        self.reserve_tree.grid(row=0, column=0, sticky="nsew", padx=(8, 0), pady=8)
        vsb.grid(row=0, column=1, sticky="ns", pady=8, padx=(0, 8))
        self.reserve_tree.bind("<Double-1>", lambda _event: self._edit_reserve_equipment())

        self._refresh_reserve_table()

    def _refresh_reserve_table(self):
        if not hasattr(self, "reserve_tree") or not self.reserve_tree.winfo_exists():
            return
        for item in self.reserve_tree.get_children():
            self.reserve_tree.delete(item)

        search = {
            "name": self.reserve_search_name.get().strip(),
            "inventory_number": self.reserve_search_inv.get().strip(),
            "cabinet": self.reserve_search_cabinet.get().strip(),
        }
        rows = self.db.get_all_equipment(search=search, status_filter="В резерве")
        for row in rows:
            self.reserve_tree.insert(
                "", "end",
                values=(
                    row["id"], row["name"], row["type"],
                    row["inventory_number"], row["cabinet"],
                    row["responsible_person"], row["status"],
                    row["purchase_date"],
                ),
            )
        self.reserve_count_label.configure(text=f"Найдено: {len(rows)} шт.")

    def _reset_reserve_search(self):
        self.reserve_search_name.delete(0, "end")
        self.reserve_search_inv.delete(0, "end")
        self.reserve_search_cabinet.delete(0, "end")
        self._refresh_reserve_table()

    def _get_selected_reserve_id(self):
        selected = self.reserve_tree.selection()
        if not selected:
            return None
        return self.reserve_tree.item(selected[0])["values"][0]

    def _edit_reserve_equipment(self):
        eq_id = self._get_selected_reserve_id()
        if eq_id is None:
            messagebox.showwarning("Внимание", "Выберите технику в резерве для редактирования.")
            return
        equipment = self.db.get_equipment(eq_id)
        if not equipment:
            messagebox.showerror("Ошибка", "Карточка выбранной техники не найдена.")
            self._refresh_reserve_table()
            return
        EquipmentDialog(
            self,
            self.db,
            on_save=self._refresh_reserve_table,
            equipment=equipment,
        )

    def _return_reserve_to_operation(self):
        eq_id = self._get_selected_reserve_id()
        if eq_id is None:
            messagebox.showwarning("Внимание", "Выберите технику, которую нужно вернуть в эксплуатацию.")
            return

        equipment = self.db.get_equipment(eq_id)
        if not equipment:
            messagebox.showerror("Ошибка", "Карточка выбранной техники не найдена.")
            self._refresh_reserve_table()
            return

        confirmed = messagebox.askyesno(
            "Возврат в эксплуатацию",
            f"Вернуть технику «{equipment['name']}»\n"
            f"(инв. № {equipment['inventory_number']}) в эксплуатацию?",
        )
        if not confirmed:
            return

        try:
            backup_path = backup_database(self.db.db_path)
        except Exception:
            backup_path = None

        if backup_path is None:
            messagebox.showerror(
                "Ошибка",
                "Не удалось создать резервную копию. Операция отменена.",
            )
            return

        try:
            result = self.db.update_equipment_status(eq_id, "В эксплуатации")
        except Exception as exc:
            messagebox.showerror(
                "Ошибка",
                "Не удалось вернуть технику в эксплуатацию.\n\n"
                f"Подробности: {exc}",
            )
            return

        if result:
            self._refresh_reserve_table()
            messagebox.showinfo("Готово", "Техника переведена в состояние «В эксплуатации».")
        else:
            messagebox.showerror("Ошибка", "Не удалось изменить состояние техники.")

    def show_movements(self):
        self._highlight_menu("movements")
        self._clear_main_area()

        container = ctk.CTkFrame(self.main_area, fg_color="transparent")
        container.grid(row=0, column=0, sticky="nsew")
        container.grid_rowconfigure(2, weight=1)
        container.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(container, text="🚚  Перемещения техники", font=("Arial", 24, "bold"), text_color="#13293d").grid(row=0, column=0, sticky="w", padx=24, pady=(20, 10))

        action_frame = ctk.CTkFrame(container, fg_color="white", corner_radius=10)
        action_frame.grid(row=1, column=0, sticky="ew", padx=24, pady=4)
        ctk.CTkButton(action_frame, text="➕ Добавить перемещение", width=200, fg_color=COLOR_SUCCESS, hover_color="#27ae60", command=self._add_movement).pack(side="left", padx=12, pady=10)
        ctk.CTkButton(action_frame, text="🗑️ Удалить запись", width=170, fg_color=COLOR_DANGER, hover_color="#a93226", command=self._delete_movement).pack(side="left", padx=(0, 12), pady=10)
        ctk.CTkLabel(action_frame, text="💡 Двойной клик по строке — полная история перемещений техники", font=("Arial", 12), text_color="gray").pack(side="left", padx=12)

        table_frame = ctk.CTkFrame(container, fg_color="white", corner_radius=10)
        table_frame.grid(row=2, column=0, sticky="nsew", padx=24, pady=(4, 20))
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        columns = ("date", "equipment", "old", "new", "reason")
        headers = {"date": "Дата", "equipment": "Техника", "old": "Старый кабинет", "new": "Новый кабинет", "reason": "Причина"}
        widths = {"date": 130, "equipment": 250, "old": 130, "new": 130, "reason": 300}
        self.mv_tree = ttk.Treeview(table_frame, columns=columns, show="headings")
        for c in columns:
            self.mv_tree.heading(c, text=headers[c])
            self.mv_tree.column(c, width=widths[c], anchor="w")

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.mv_tree.yview)
        self.mv_tree.configure(yscrollcommand=vsb.set)
        self.mv_tree.grid(row=0, column=0, sticky="nsew", padx=(8, 0), pady=8)
        vsb.grid(row=0, column=1, sticky="ns", pady=8, padx=(0, 8))

        self.mv_row_to_eq = {}
        self.mv_row_to_movement = {}
        self.mv_tree.bind("<Double-1>", self._show_equipment_history)
        self._refresh_movements_table()

    def _refresh_movements_table(self):
        for item in self.mv_tree.get_children():
            self.mv_tree.delete(item)
        self.mv_row_to_eq = {}
        self.mv_row_to_movement = {}
        for m in self.db.get_all_movements():
            eq_label = f"{m['inv'] or '—'} — {m['eq_name'] or '(удалена)'}"
            iid = self.mv_tree.insert("", "end", values=(m["movement_date"], eq_label, m["old_cabinet"] or "—", m["new_cabinet"] or "—", m["reason"] or ""))
            self.mv_row_to_eq[iid] = m["equipment_id"]
            self.mv_row_to_movement[iid] = m["id"]

    def _add_movement(self):
        def _after():
            self._refresh_movements_table()
        MovementDialog(self, self.db, on_save=_after)

    def _delete_movement(self):
        selected = self.mv_tree.selection()
        if not selected:
            messagebox.showwarning("Внимание", "Выберите запись о перемещении, которую нужно удалить.")
            return

        row_id = selected[0]
        movement_id = self.mv_row_to_movement.get(row_id)
        if not movement_id:
            messagebox.showerror("Ошибка", "Не удалось определить выбранную запись.")
            return

        values = self.mv_tree.item(row_id, "values")
        details = f"{values[0]}\n{values[1]}\n{values[2]} → {values[3]}"
        confirmed = messagebox.askyesno(
            "Удаление перемещения",
            "Удалить выбранную запись из истории?\n\n"
            f"{details}\n\n"
            "Карточка техники и её текущий кабинет останутся без изменений."
        )
        if not confirmed:
            return

        # Перед удалением создаём резервную копию действующей базы.
        try:
            backup_path = backup_database(self.db.db_path)
        except Exception:
            backup_path = None
        if backup_path is None:
            messagebox.showerror(
                "Ошибка",
                "Не удалось создать резервную копию. Удаление отменено.",
            )
            return
        try:
            deleted = self.db.delete_movement(movement_id)
        except Exception as exc:
            messagebox.showerror(
                "Ошибка",
                "Не удалось удалить запись о перемещении.\n\n"
                f"Подробности: {exc}",
            )
            return
        if deleted:
            self._refresh_movements_table()
            messagebox.showinfo("Готово", "Запись о перемещении удалена. Техника сохранена.")
        else:
            messagebox.showerror("Ошибка", "Запись уже отсутствует или не может быть удалена.")

    def _show_equipment_history(self, event):
        sel = self.mv_tree.selection()
        if not sel:
            return
        eq_id = self.mv_row_to_eq.get(sel[0])
        if not eq_id:
            messagebox.showinfo("История", "Техника была удалена, история недоступна.")
            return
        equipment = self.db.get_equipment(eq_id)
        if not equipment:
            messagebox.showinfo("История", "Техника была удалена или недоступна, история перемещений отсутствует.")
            return
        history = self.db.get_movements_for_equipment(eq_id)

        win = ctk.CTkToplevel(self)
        win.title("История перемещений")
        win.geometry("600x450")
        win.grab_set()

        ctk.CTkLabel(win, text=f"История: {equipment['name']}", font=("Arial", 18, "bold")).pack(pady=(14, 2))
        ctk.CTkLabel(win, text=f"Инв. номер: {equipment['inventory_number']}  •  Текущий кабинет: {equipment['cabinet']}", font=("Arial", 12), text_color="gray").pack(pady=(0, 10))

        hist_frame = ctk.CTkScrollableFrame(win, fg_color="#f5f5f5")
        hist_frame.pack(fill="both", expand=True, padx=16, pady=(0, 16))

        if not history:
            ctk.CTkLabel(hist_frame, text="Перемещений не зафиксировано.", font=("Arial", 13)).pack(pady=20)
        else:
            for m in history:
                card = ctk.CTkFrame(hist_frame, fg_color="white", corner_radius=8)
                card.pack(fill="x", padx=6, pady=5)
                ctk.CTkLabel(card, text=f"🕐 {m['movement_date']}", font=("Arial", 12, "bold"), text_color=COLOR_PRIMARY).pack(anchor="w", padx=12, pady=(8, 0))
                ctk.CTkLabel(card, text=f"{m['old_cabinet'] or '—'}  →  {m['new_cabinet'] or '—'}", font=("Arial", 14)).pack(anchor="w", padx=12)
                ctk.CTkLabel(card, text=f"Причина: {m['reason'] or '—'}", font=("Arial", 12), text_color="gray").pack(anchor="w", padx=12, pady=(0, 8))

    def show_reports(self):
        self._highlight_menu("reports")
        self._clear_main_area()

        container = ctk.CTkScrollableFrame(self.main_area, fg_color="transparent")
        container.grid(row=0, column=0, sticky="nsew")

        header_frame = ctk.CTkFrame(container, fg_color="transparent")
        header_frame.pack(fill="x")
        ctk.CTkLabel(header_frame, text="📈  Отчёты", font=("Arial", 24, "bold"), text_color="#13293d").pack(side="left", padx=24, pady=(20, 10))
        ctk.CTkButton(header_frame, text="🔄 Обновить", width=120, command=self.show_reports).pack(side="right", padx=24, pady=(20, 10))

        charts_frame = ctk.CTkFrame(container, fg_color="white", corner_radius=10)
        charts_frame.pack(fill="x", padx=24, pady=8)

        type_data = self.db.count_by_type()
        chart_height = max(4.5, min(6.2, 2.0 + len(type_data) * 0.3))
        fig = Figure(figsize=(11, chart_height), dpi=90)
        fig.subplots_adjust(left=0.18, right=0.96, top=0.90, bottom=0.12, wspace=0.38)

        ax1 = fig.add_subplot(1, 2, 1)
        if type_data:
            types = [r["type"] for r in type_data]
            counts = [r["cnt"] for r in type_data]
            bars = ax1.barh(types, counts, color="#2878b5", height=0.65)
            ax1.invert_yaxis()
            ax1.set_title("Количество техники по типам", fontsize=11, fontweight="bold")
            ax1.set_xlabel("Количество, шт.")
            ax1.tick_params(axis="y", labelsize=9, length=0)
            ax1.tick_params(axis="x", labelsize=8)
            ax1.grid(axis="x", linestyle="--", alpha=0.25)
            ax1.set_axisbelow(True)
            ax1.spines["top"].set_visible(False)
            ax1.spines["right"].set_visible(False)

            max_count = max(counts)
            label_offset = max(max_count * 0.02, 0.15)
            ax1.set_xlim(0, max_count + max(max_count * 0.16, 1.5))
            for bar, value in zip(bars, counts):
                ax1.text(
                    value + label_offset,
                    bar.get_y() + bar.get_height() / 2,
                    f"{value} шт.",
                    va="center",
                    ha="left",
                    fontsize=8,
                    fontweight="bold",
                    color="#1f4f73",
                )
        else:
            ax1.text(0.5, 0.5, "Нет данных", ha="center", va="center")
            ax1.set_title("Количество техники по типам")

        ax2 = fig.add_subplot(1, 2, 2)
        status_data = self.db.count_by_status()
        if status_data:
            labels = [r["status"] for r in status_data]
            sizes = [r["cnt"] for r in status_data]
            color_map = {"В эксплуатации": "#2fa572", "На ремонте": "#d68910", "Списан": "#c0392b"}
            colors = [color_map.get(l, "#888888") for l in labels]
            ax2.pie(sizes, labels=labels, autopct="%1.0f%%", colors=colors, startangle=90, textprops={"fontsize": 9})
            ax2.set_title("Распределение по состояниям", fontsize=11, fontweight="bold")
        else:
            ax2.text(0.5, 0.5, "Нет данных", ha="center", va="center")
            ax2.set_title("Распределение по состояниям")

        canvas = FigureCanvasTkAgg(fig, master=charts_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=8, pady=8)

        tables_frame = ctk.CTkFrame(container, fg_color="transparent")
        tables_frame.pack(fill="x", padx=24, pady=8)
        tables_frame.grid_columnconfigure(0, weight=1)
        tables_frame.grid_columnconfigure(1, weight=1)

        self._build_summary_table(tables_frame, 0, "Сводка по кабинетам", ("Кабинет", "Кол-во"), [(r["cabinet"] or "—", r["cnt"]) for r in self.db.count_by_cabinet()])
        self._build_summary_table(tables_frame, 1, "Сводка по ответственным лицам", ("Ответственный", "Кол-во"), [(r["responsible_person"] or "—", r["cnt"]) for r in self.db.count_by_responsible()])

    def _build_summary_table(self, parent, col, title, headers, data):
        card = ctk.CTkFrame(parent, fg_color="white", corner_radius=10)
        card.grid(row=0, column=col, sticky="nsew", padx=8, pady=8)
        ctk.CTkLabel(card, text=title, font=("Arial", 15, "bold"), text_color="#13293d").pack(anchor="w", padx=14, pady=(12, 6))

        head = ctk.CTkFrame(card, fg_color="#1f6aa5", corner_radius=6)
        head.pack(fill="x", padx=12, pady=(0, 2))
        ctk.CTkLabel(head, text=headers[0], font=("Arial", 12, "bold"), text_color="white", anchor="w").pack(side="left", padx=12, pady=4)
        ctk.CTkLabel(head, text=headers[1], font=("Arial", 12, "bold"), text_color="white", anchor="e").pack(side="right", padx=12, pady=4)

        if not data:
            ctk.CTkLabel(card, text="Нет данных", font=("Arial", 12)).pack(pady=10)
        for name, cnt in data:
            row = ctk.CTkFrame(card, fg_color="#f5f5f5", corner_radius=4)
            row.pack(fill="x", padx=12, pady=1)
            ctk.CTkLabel(row, text=str(name), font=("Arial", 12), anchor="w").pack(side="left", padx=12, pady=3)
            ctk.CTkLabel(row, text=f"{cnt} шт.", font=("Arial", 12, "bold"), text_color=COLOR_PRIMARY, anchor="e").pack(side="right", padx=12, pady=3)
        ctk.CTkLabel(card, text="").pack(pady=2)

    def show_export(self):
        self._highlight_menu("export")
        self._clear_main_area()

        container = ctk.CTkScrollableFrame(self.main_area, fg_color="transparent")
        container.grid(row=0, column=0, sticky="nsew")

        self._section_header(container, "📎  Экспорт данных")

        info = ctk.CTkLabel(container, text="Экспорт данных в различных форматах.\nВыберите нужный формат и нажмите кнопку.", font=("Arial", 14), justify="left", text_color="#444444")
        info.pack(anchor="w", padx=24, pady=(4, 20))

        card1 = ctk.CTkFrame(container, fg_color="white", corner_radius=12)
        card1.pack(fill="x", padx=24, pady=8)
        ctk.CTkLabel(card1, text="📦  Таблица техники", font=("Arial", 17, "bold"), text_color="#13293d").pack(anchor="w", padx=20, pady=(16, 2))
        ctk.CTkLabel(card1, text=f"Все единицы техники со всеми полями. Записей: {self.db.total_count()}", font=("Arial", 13), text_color="gray").pack(anchor="w", padx=20)

        btn_frame1 = ctk.CTkFrame(card1, fg_color="transparent")
        btn_frame1.pack(anchor="w", padx=20, pady=16)

        ctk.CTkButton(btn_frame1, text="📥 CSV", width=100, height=35, fg_color="#1f6aa5", command=self._export_equipment_csv).pack(side="left", padx=5)
        ctk.CTkButton(btn_frame1, text="📊 Excel", width=100, height=35, fg_color="#27ae60", command=self._export_equipment_excel).pack(side="left", padx=5)
        ctk.CTkButton(btn_frame1, text="📄 PDF", width=100, height=35, fg_color="#e67e22", command=self._export_equipment_pdf).pack(side="left", padx=5)

        card2 = ctk.CTkFrame(container, fg_color="white", corner_radius=12)
        card2.pack(fill="x", padx=24, pady=8)
        ctk.CTkLabel(card2, text="🚚  История перемещений", font=("Arial", 17, "bold"), text_color="#13293d").pack(anchor="w", padx=20, pady=(16, 2))
        ctk.CTkLabel(card2, text=f"Полная история перемещений техники. Записей: {self.db.total_movements()}", font=("Arial", 13), text_color="gray").pack(anchor="w", padx=20)

        btn_frame2 = ctk.CTkFrame(card2, fg_color="transparent")
        btn_frame2.pack(anchor="w", padx=20, pady=16)

        ctk.CTkButton(btn_frame2, text="📥 CSV", width=100, height=35, fg_color="#1f6aa5", command=self._export_movements_csv).pack(side="left", padx=5)
        ctk.CTkButton(btn_frame2, text="📊 Excel", width=100, height=35, fg_color="#27ae60", command=self._export_movements_excel).pack(side="left", padx=5)
        ctk.CTkButton(btn_frame2, text="📄 PDF", width=100, height=35, fg_color="#e67e22", command=self._export_movements_pdf).pack(side="left", padx=5)

        card3 = ctk.CTkFrame(container, fg_color="white", corner_radius=12)
        card3.pack(fill="x", padx=24, pady=8)
        ctk.CTkLabel(card3, text="📈  Сводные отчёты", font=("Arial", 17, "bold"), text_color="#13293d").pack(anchor="w", padx=20, pady=(16, 2))
        ctk.CTkLabel(card3, text="Экспорт сводных данных: распределение по типам и состояниям", font=("Arial", 13), text_color="gray").pack(anchor="w", padx=20)

        btn_frame3 = ctk.CTkFrame(card3, fg_color="transparent")
        btn_frame3.pack(anchor="w", padx=20, pady=16)

        ctk.CTkButton(btn_frame3, text="📊 Excel (сводка)", width=130, height=35, fg_color="#9b59b6", command=self._export_summary_excel).pack(side="left", padx=5)
        ctk.CTkButton(btn_frame3, text="📄 PDF (сводка)", width=130, height=35, fg_color="#e84393", command=self._export_summary_pdf).pack(side="left", padx=5)

    def _export_equipment_csv(self):
        path = filedialog.asksaveasfilename(title="Сохранить технику в CSV", defaultextension=".csv", filetypes=[("CSV файлы", "*.csv")], initialfile="technika.csv")
        if not path:
            return
        headers = ["ID", "Наименование", "Тип", "Инвентарный номер", "Характеристики", "Дата приобретения", "Кабинет", "Ответственное лицо", "Состояние", "Примечания", "Создано", "Обновлено"]
        try:
            rows = self.db.get_all_equipment()
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerow(headers)
                for r in rows:
                    writer.writerow([r["id"], r["name"], r["type"], r["inventory_number"], r["specifications"], r["purchase_date"], r["cabinet"], r["responsible_person"], r["status"], r["notes"], r["created_at"], r["updated_at"]])
            messagebox.showinfo("Успех", f"CSV файл сохранён:\n{path}")
        except Exception as exc:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{exc}")

    def _export_movements_csv(self):
        path = filedialog.asksaveasfilename(title="Сохранить перемещения в CSV", defaultextension=".csv", filetypes=[("CSV файлы", "*.csv")], initialfile="peremescheniya.csv")
        if not path:
            return
        headers = ["ID", "Дата", "Техника", "Инв. номер", "Старый кабинет", "Новый кабинет", "Причина"]
        try:
            rows = self.db.get_all_movements()
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerow(headers)
                for m in rows:
                    writer.writerow([m["id"], m["movement_date"], m["eq_name"] or "", m["inv"] or "", m["old_cabinet"] or "", m["new_cabinet"] or "", m["reason"] or ""])
            messagebox.showinfo("Успех", f"CSV файл сохранён:\n{path}")
        except Exception as exc:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{exc}")

    def _export_equipment_excel(self):
        path = filedialog.asksaveasfilename(title="Сохранить технику в Excel", defaultextension=".xlsx", filetypes=[("Excel файлы", "*.xlsx")], initialfile="technika.xlsx")
        if not path:
            return

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Техника"

            headers = ["ID", "Наименование", "Тип", "Инвентарный номер", "Характеристики", "Дата приобретения", "Кабинет", "Ответственное лицо", "Состояние", "Примечания"]
            header_font = Font(bold=True, color="FFFFFF", size=11)
            header_fill = PatternFill(start_color="1f6aa5", end_color="1f6aa5", fill_type="solid")
            header_alignment = Alignment(horizontal="center", vertical="center")

            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_alignment

            rows = self.db.get_all_equipment()
            for row_idx, r in enumerate(rows, 2):
                ws.cell(row=row_idx, column=1, value=r["id"])
                ws.cell(row=row_idx, column=2, value=r["name"])
                ws.cell(row=row_idx, column=3, value=r["type"])
                ws.cell(row=row_idx, column=4, value=r["inventory_number"])
                ws.cell(row=row_idx, column=5, value=r["specifications"] or "")
                ws.cell(row=row_idx, column=6, value=r["purchase_date"] or "")
                ws.cell(row=row_idx, column=7, value=r["cabinet"] or "")
                ws.cell(row=row_idx, column=8, value=r["responsible_person"] or "")
                ws.cell(row=row_idx, column=9, value=r["status"])
                ws.cell(row=row_idx, column=10, value=r["notes"] or "")

            for col in range(1, 11):
                max_length = 0
                for row in range(1, len(rows) + 2):
                    cell_value = ws.cell(row=row, column=col).value
                    if cell_value:
                        max_length = max(max_length, len(str(cell_value)))
                ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = min(max_length + 2, 50)

            wb.save(path)
            messagebox.showinfo("Успех", f"Excel файл сохранён:\n{path}")
        except Exception as exc:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{exc}")

    def _export_movements_excel(self):
        path = filedialog.asksaveasfilename(title="Сохранить перемещения в Excel", defaultextension=".xlsx", filetypes=[("Excel файлы", "*.xlsx")], initialfile="peremescheniya.xlsx")
        if not path:
            return

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Перемещения"

            headers = ["ID", "Дата", "Техника", "Инв. номер", "Старый кабинет", "Новый кабинет", "Причина"]
            header_font = Font(bold=True, color="FFFFFF", size=11)
            header_fill = PatternFill(start_color="1f6aa5", end_color="1f6aa5", fill_type="solid")

            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=header)
                cell.font = header_font
                cell.fill = header_fill

            rows = self.db.get_all_movements()
            for row_idx, m in enumerate(rows, 2):
                ws.cell(row=row_idx, column=1, value=m["id"])
                ws.cell(row=row_idx, column=2, value=m["movement_date"])
                ws.cell(row=row_idx, column=3, value=m["eq_name"] or "")
                ws.cell(row=row_idx, column=4, value=m["inv"] or "")
                ws.cell(row=row_idx, column=5, value=m["old_cabinet"] or "")
                ws.cell(row=row_idx, column=6, value=m["new_cabinet"] or "")
                ws.cell(row=row_idx, column=7, value=m["reason"] or "")

            for col in range(1, 8):
                max_length = 0
                for row in range(1, len(rows) + 2):
                    cell_value = ws.cell(row=row, column=col).value
                    if cell_value:
                        max_length = max(max_length, len(str(cell_value)))
                ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = min(max_length + 2, 40)

            wb.save(path)
            messagebox.showinfo("Успех", f"Excel файл сохранён:\n{path}")
        except Exception as exc:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{exc}")

    def _export_summary_excel(self):
        path = filedialog.asksaveasfilename(title="Сохранить сводный отчёт в Excel", defaultextension=".xlsx", filetypes=[("Excel файлы", "*.xlsx")], initialfile="svodnyj_otchet.xlsx")
        if not path:
            return

        try:
            wb = openpyxl.Workbook()

            ws1 = wb.active
            ws1.title = "По типам устройств"
            ws1.cell(row=1, column=1, value="Тип устройства")
            ws1.cell(row=1, column=2, value="Количество")
            header_font = Font(bold=True)
            for col in [1, 2]:
                ws1.cell(row=1, column=col).font = header_font

            type_data = self.db.count_by_type()
            for idx, r in enumerate(type_data, 2):
                ws1.cell(row=idx, column=1, value=r["type"])
                ws1.cell(row=idx, column=2, value=r["cnt"])
            ws1.column_dimensions["A"].width = 25
            ws1.column_dimensions["B"].width = 15

            ws2 = wb.create_sheet("По состояниям")
            ws2.cell(row=1, column=1, value="Состояние")
            ws2.cell(row=1, column=2, value="Количество")
            for col in [1, 2]:
                ws2.cell(row=1, column=col).font = header_font

            status_data = self.db.count_by_status()
            for idx, r in enumerate(status_data, 2):
                ws2.cell(row=idx, column=1, value=r["status"])
                ws2.cell(row=idx, column=2, value=r["cnt"])
            ws2.column_dimensions["A"].width = 20
            ws2.column_dimensions["B"].width = 15

            ws3 = wb.create_sheet("По кабинетам")
            ws3.cell(row=1, column=1, value="Кабинет")
            ws3.cell(row=1, column=2, value="Количество")
            for col in [1, 2]:
                ws3.cell(row=1, column=col).font = header_font

            cabinet_data = self.db.count_by_cabinet()
            for idx, r in enumerate(cabinet_data, 2):
                ws3.cell(row=idx, column=1, value=r["cabinet"] or "Не указан")
                ws3.cell(row=idx, column=2, value=r["cnt"])
            ws3.column_dimensions["A"].width = 20
            ws3.column_dimensions["B"].width = 15

            wb.save(path)
            messagebox.showinfo("Успех", f"Сводный отчёт Excel сохранён:\n{path}")
        except Exception as exc:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{exc}")

    def _export_equipment_pdf(self):
        path = filedialog.asksaveasfilename(title="Сохранить технику в PDF", defaultextension=".pdf", filetypes=[("PDF файлы", "*.pdf")], initialfile="technika.pdf")
        if not path:
            return

        try:
            rows = self.db.get_all_equipment()
            headers = ["ID", "Наименование", "Тип", "Инв. номер", "Кабинет", "Ответственный", "Состояние"]

            data = [headers]
            for r in rows:
                data.append([str(r["id"]), r["name"], r["type"], r["inventory_number"], r["cabinet"] or "", r["responsible_person"] or "", r["status"]])

            _register_pdf_fonts()

            doc = SimpleDocTemplate(path, pagesize=landscape(A4))
            styles = _get_pdf_styles()
            title_style = ParagraphStyle(name="TitleStyle", parent=styles["Heading1"], fontSize=16, alignment=1)
            title = Paragraph("БТОТиС - Материально-техническая база", title_style)

            table = Table(data, repeatRows=1)
            table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1f6aa5')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                ('FONTNAME', (0, 0), (-1, 0), PDF_FONT_BOLD),
                ('FONTNAME', (0, 1), (-1, -1), PDF_FONT_REGULAR),
                ('FONTSIZE', (0, 0), (-1, 0), 10),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
                ('FONTSIZE', (0, 1), (-1, -1), 9),
                ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ]))

            elements = [Spacer(1, 20), title, Spacer(1, 20), table]
            doc.build(elements)
            messagebox.showinfo("Успех", f"PDF файл сохранён:\n{path}")
        except Exception as exc:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{exc}")

    def _export_movements_pdf(self):
        path = filedialog.asksaveasfilename(title="Сохранить перемещения в PDF", defaultextension=".pdf", filetypes=[("PDF файлы", "*.pdf")], initialfile="peremescheniya.pdf")
        if not path:
            return

        try:
            rows = self.db.get_all_movements()
            headers = ["ID", "Дата", "Техника", "Инв. номер", "Старый кабинет", "Новый кабинет"]

            data = [headers]
            for m in rows:
                data.append([str(m["id"]), m["movement_date"], (m["eq_name"] or "")[:50], m["inv"] or "", m["old_cabinet"] or "", m["new_cabinet"] or ""])

            _register_pdf_fonts()

            doc = SimpleDocTemplate(path, pagesize=landscape(A4))
            styles = _get_pdf_styles()
            title_style = ParagraphStyle(name="TitleStyle", parent=styles["Heading1"], fontSize=16, alignment=1)
            title = Paragraph("История перемещений техники", title_style)

            table = Table(data, repeatRows=1)
            table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1f6aa5')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                ('FONTNAME', (0, 0), (-1, 0), PDF_FONT_BOLD),
                ('FONTNAME', (0, 1), (-1, -1), PDF_FONT_REGULAR),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
                ('FONTSIZE', (0, 0), (-1, -1), 8),
                ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
            ]))

            elements = [Spacer(1, 20), title, Spacer(1, 20), table]
            doc.build(elements)
            messagebox.showinfo("Успех", f"PDF файл сохранён:\n{path}")
        except Exception as exc:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{exc}")

    def _export_summary_pdf(self):
        path = filedialog.asksaveasfilename(title="Сохранить сводный отчёт в PDF", defaultextension=".pdf", filetypes=[("PDF файлы", "*.pdf")], initialfile="svodnyj_otchet.pdf")
        if not path:
            return

        try:
            _register_pdf_fonts()

            doc = SimpleDocTemplate(path, pagesize=A4)
            styles = _get_pdf_styles()
            title_style = ParagraphStyle(name="TitleStyle", parent=styles["Heading1"], fontSize=16, alignment=1)

            elements = []
            elements.append(Paragraph("БТОТиС - Материально-техническая база", title_style))
            elements.append(Spacer(1, 20))

            elements.append(Paragraph("Распределение по типам устройств", styles["Heading2"]))
            type_data = self.db.count_by_type()
            type_table_data = [["Тип устройства", "Количество"]]
            for r in type_data:
                type_table_data.append([r["type"], str(r["cnt"])])
            t1 = Table(type_table_data)
            t1.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1f6aa5')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                ('FONTNAME', (0, 0), (-1, 0), PDF_FONT_BOLD),
                ('FONTNAME', (0, 1), (-1, -1), PDF_FONT_REGULAR),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
            ]))
            elements.append(t1)
            elements.append(Spacer(1, 20))

            elements.append(Paragraph("Распределение по состояниям", styles["Heading2"]))
            status_data = self.db.count_by_status()
            status_table_data = [["Состояние", "Количество"]]
            for r in status_data:
                status_table_data.append([r["status"], str(r["cnt"])])
            t2 = Table(status_table_data)
            t2.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1f6aa5')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                ('FONTNAME', (0, 0), (-1, 0), PDF_FONT_BOLD),
                ('FONTNAME', (0, 1), (-1, -1), PDF_FONT_REGULAR),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
            ]))
            elements.append(t2)

            doc.build(elements)
            messagebox.showinfo("Успех", f"Сводный отчёт PDF сохранён:\n{path}")
        except Exception as exc:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{exc}")

    def on_closing(self):
        self.documents_db.close()
        self.db.close()
        self.destroy()


# --------------------------------------------------------------------------- #
#                               ТОЧКА ВХОДА                                    #
# --------------------------------------------------------------------------- #
def main():
    try:
        app = MainApp()
    except Exception as exc:
        traceback.print_exc()
        messagebox.showerror(
            "Ошибка запуска",
            "Не удалось запустить программу или открыть базу данных.\n\n"
            "Проверьте, что папка программы доступна для записи, "
            "а файл btotis_assets.db не повреждён и не используется "
            "другой программой.\n\n"
            f"Подробности: {exc}",
        )
        return
    app.protocol("WM_DELETE_WINDOW", app.on_closing)
    app.mainloop()


if __name__ == "__main__":
    main()
