# -*- coding: utf-8 -*-
"""
Ведомость KIT: №, KIT №, Дата активации, V, Тариф, Месторасположение,
Статус, Ответственный, Примечание.
"""
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import os
import json
import shutil
from datetime import datetime

try:
    import xlrd
    HAS_XLRD = True
except ImportError:
    HAS_XLRD = False

try:
    import matplotlib
    matplotlib.use('TkAgg')
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    HAS_MPL = True
except ImportError:
    HAS_MPL = False


# Единый источник правды по столбцам:
# (ключ, заголовок, ширина, выравнивание, ключ справочника или None)
COLUMNS = [
    ('num',             '№',                  55,  'center', None),
    ('kit',             'KIT №',              130, 'center', None),
    ('activation_date', 'Дата активации',     120, 'center', None),
    ('v',               'V',                   60, 'center', None),
    ('tariff',          'Тариф',              140, 'w',      'tariffs'),
    ('location',        'Месторасположение',  180, 'w',      'locations'),
    ('status',          'Статус',             120, 'center', 'statuses'),
    ('responsible',     'Ответственный',      180, 'w',      'responsible'),
    ('note',            'Примечание',         220, 'w',      None),
]

# Для диалога массового изменения (русское название -> ключ поля)
FIELD_LABELS = {
    'KIT №':             'kit',
    'Дата активации':    'activation_date',
    'V':                 'v',
    'Тариф':             'tariff',
    'Месторасположение': 'location',
    'Статус':            'status',
    'Ответственный':     'responsible',
    'Примечание':        'note',
}


class AssetManager:
    def __init__(self, root):
        self.root = root
        self.root.title("Ведомость KIT")

        desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
        self.app_dir = os.path.join(desktop, 'Учёт')
        self.backup_dir = os.path.join(self.app_dir, 'Резервные копии')
        self.reports_dir = os.path.join(self.app_dir, 'Отчёты')
        for d in (self.app_dir, self.backup_dir, self.reports_dir):
            os.makedirs(d, exist_ok=True)

        self.settings_path = os.path.join(self.app_dir, 'settings.json')
        self.dict_path = os.path.join(self.app_dir, 'dictionaries.json')
        self.journal_path = os.path.join(self.app_dir, 'journal.log')

        self.assets = []
        self.tree_items = {}
        self.filter_combos = {}
        self.current_file = None
        self.sort_field = None
        self.sort_reverse = False
        self.dark_mode = False
        self.window_geometry = '1500x820'
        self.autosave_minutes = 5

        self.load_settings()
        self.load_dictionaries()

        default_path = os.path.join(self.app_dir, 'assets.xlsx')
        if self.current_file and os.path.exists(self.current_file):
            self.load_file(self.current_file)
        else:
            if not os.path.exists(default_path):
                self.create_empty_file(default_path)
            self.load_file(default_path)

        self.setup_ui()
        self.apply_theme()
        self.refresh()

        self.root.geometry(self.window_geometry)
        self.schedule_autosave()
        self.root.after(1500, self.startup_checks)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    # ================= НАСТРОЙКИ =================
    def load_settings(self):
        try:
            with open(self.settings_path, 'r', encoding='utf-8') as f:
                s = json.load(f)
            self.current_file = s.get('last_file')
            self.dark_mode = s.get('dark_mode', False)
            self.window_geometry = s.get('window_geometry', '1500x820')
            self.autosave_minutes = s.get('autosave_minutes', 5)
        except Exception:
            pass

    def save_settings(self):
        try:
            with open(self.settings_path, 'w', encoding='utf-8') as f:
                json.dump({
                    'last_file': self.current_file,
                    'dark_mode': self.dark_mode,
                    'window_geometry': self.window_geometry,
                    'autosave_minutes': self.autosave_minutes,
                }, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    # ================= СПРАВОЧНИКИ =================
    def load_dictionaries(self):
        defaults = {
            'tariffs': [],
            'locations': [],
            'statuses': ['Активен', 'Заблокирован', 'Расторгнут'],
            'responsible': [],
        }
        try:
            with open(self.dict_path, 'r', encoding='utf-8') as f:
                d = json.load(f)
            for k, v in defaults.items():
                d.setdefault(k, v)
            self.dictionaries = d
        except Exception:
            self.dictionaries = defaults
            self.save_dictionaries()

    def save_dictionaries(self):
        try:
            with open(self.dict_path, 'w', encoding='utf-8') as f:
                json.dump(self.dictionaries, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def update_dict_from_assets(self):
        for a in self.assets:
            for dict_key, field in (('tariffs', 'tariff'),
                                    ('locations', 'location'),
                                    ('statuses', 'status'),
                                    ('responsible', 'responsible')):
                val = str(a.get(field, '')).strip()
                if val and val not in self.dictionaries[dict_key]:
                    self.dictionaries[dict_key].append(val)
        self.save_dictionaries()

    # ================= ЖУРНАЛ =================
    def log_action(self, action, details=''):
        try:
            with open(self.journal_path, 'a', encoding='utf-8') as f:
                ts = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                f.write(f"[{ts}] {action}: {details}\n")
        except Exception:
            pass

    # ================= РЕЗЕРВНОЕ КОПИРОВАНИЕ =================
    def create_backup(self):
        if not self.current_file or not os.path.exists(self.current_file):
            return
        ts = datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
        name = f"{os.path.splitext(os.path.basename(self.current_file))[0]}_{ts}.xlsx"
        try:
            shutil.copy2(self.current_file, os.path.join(self.backup_dir, name))
            backups = sorted(f for f in os.listdir(self.backup_dir)
                             if f.endswith('.xlsx'))
            while len(backups) > 30:
                os.remove(os.path.join(self.backup_dir, backups.pop(0)))
        except Exception as e:
            print(f"Backup failed: {e}")

    def restore_backup(self):
        backups = sorted(
            (f for f in os.listdir(self.backup_dir) if f.endswith('.xlsx')),
            reverse=True)
        if not backups:
            messagebox.showinfo("Резерв", "Резервных копий пока нет")
            return
        dlg = tk.Toplevel(self.root)
        dlg.title("Восстановить из резервной копии")
        dlg.geometry("500x400")
        dlg.grab_set()
        tk.Label(dlg, text="Выберите копию:", font=('Segoe UI', 11)).pack(pady=8)
        lb = tk.Listbox(dlg, width=70, height=15)
        lb.pack(padx=10, pady=5, fill=tk.BOTH, expand=True)
        for b in backups:
            lb.insert('end', b)

        def do_restore():
            sel = lb.curselection()
            if not sel:
                return
            src = os.path.join(self.backup_dir, lb.get(sel[0]))
            if messagebox.askyesno("Подтверждение",
                    f"Восстановить из {os.path.basename(src)}?"):
                if not self.current_file:
                    return
                shutil.copy2(src, self.current_file)
                self.load_file(self.current_file)
                self.refresh()
                self.log_action('RESTORE_BACKUP', src)
                dlg.destroy()
                messagebox.showinfo("Готово", "Восстановлено")

        ttk.Button(dlg, text="Восстановить", command=do_restore).pack(pady=10)

    # ================= ФАЙЛЫ =================
    def create_empty_file(self, path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Ведомость"
        for col, (_, header, width, _, _) in enumerate(COLUMNS, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill(start_color='2196F3', end_color='2196F3',
                                    fill_type='solid')
            cell.alignment = Alignment(horizontal='center', vertical='center')
            ws.column_dimensions[get_column_letter(col)].width = width / 7.0
        wb.save(path)

    def open_file(self):
        path = filedialog.askopenfilename(
            title="Открыть ведомость",
            initialdir=self.app_dir,
            filetypes=[("Excel", "*.xlsx *.xls"),
                       ("Современный Excel", "*.xlsx"),
                       ("Старый Excel", "*.xls"),
                       ("Все файлы", "*.*")])
        if not path:
            return
        self.load_file(path)
        self.refresh()

    def load_file(self, path, sheet_name=None):
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext == '.xls':
                self._load_xls(path, sheet_name)
            else:
                wb = openpyxl.load_workbook(path, data_only=True)
                if sheet_name is None and len(wb.sheetnames) > 1:
                    sheet_name = self._ask_sheet(wb.sheetnames)
                    if sheet_name is None:
                        return
                ws = wb[sheet_name] if sheet_name else wb.active
                self._load_flat(ws)
            self.current_file = path
            self.save_settings()
            self.update_title()
            self.log_action('LOAD_FILE', path)
            self.update_dict_from_assets()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть файл: {e}")

    def _ask_sheet(self, names):
        if not names:
            return None
        if len(names) == 1:
            return names[0]
        dlg = tk.Toplevel(self.root)
        dlg.title("Выбор листа")
        dlg.geometry("340x180")
        dlg.grab_set()
        tk.Label(dlg, text="В файле несколько листов.\nВыберите нужный:",
                 font=('Segoe UI', 10)).pack(pady=10)
        var = tk.StringVar(value=names[0])
        ttk.Combobox(dlg, textvariable=var, values=names,
                     state='readonly', width=35).pack(pady=5)
        result = {'ok': False, 'value': None}

        def ok():
            result['ok'] = True
            result['value'] = var.get()
            dlg.destroy()

        ttk.Button(dlg, text="Открыть", command=ok).pack(pady=10)
        dlg.bind('<Return>', lambda e: ok())
        self.root.wait_window(dlg)
        return result['value'] if result['ok'] else None

    def _load_xls(self, path, sheet_name=None):
        if not HAS_XLRD:
            messagebox.showerror("Ошибка",
                "Для чтения .xls установите:\npip install xlrd==2.0.1")
            return
        book = xlrd.open_workbook(path)
        names = book.sheet_names()
        if sheet_name is None:
            sheet_name = self._ask_sheet(names)
            if sheet_name is None:
                return
        sheet = book.sheet_by_name(sheet_name)
        self.assets = []
        for r in range(1, sheet.nrows):
            row = [sheet.cell_value(r, c) for c in range(sheet.ncols)]
            a = self._row_to_asset(row)
            if a:
                self.assets.append(a)
        self._auto_number()

    def _load_flat(self, ws):
        self.assets = []
        header_mismatch = False
        first = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
        if first:
            expected = [c[1] for c in COLUMNS]
            actual = [str(h).strip() if h is not None else ''
                      for h in first[:len(COLUMNS)]]
            if actual != expected:
                header_mismatch = True
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row:
                continue
            a = self._row_to_asset(row)
            if a:
                self.assets.append(a)
        self._auto_number()
        if header_mismatch and self.assets:
            self.root.after(300, lambda: messagebox.showwarning(
                "Формат файла",
                "Заголовки в файле отличаются от ожидаемых.\n"
                "Данные загружены по позициям столбцов.\n"
                "Проверьте, что значения попали в правильные колонки."))

    def _auto_number(self):
        max_num = max((a.get('num', 0) or 0 for a in self.assets), default=0)
        for a in self.assets:
            if not a.get('num'):
                max_num += 1
                a['num'] = max_num

    def _row_to_asset(self, row):
        def s(i):
            if i < len(row) and row[i] is not None:
                v = row[i]
                if hasattr(v, 'strftime'):
                    return v.strftime('%d.%m.%Y')
                return str(v).strip()
            return ''

        def n(i):
            if i < len(row) and row[i] not in (None, ''):
                try:
                    return int(float(row[i]))
                except (TypeError, ValueError):
                    pass
            return 0

        if all(s(i) == '' for i in range(len(COLUMNS))):
            return None

        return {
            'num': n(0),
            'kit': s(1),
            'activation_date': s(2),
            'v': s(3),
            'tariff': s(4),
            'location': s(5),
            'status': s(6),
            'responsible': s(7),
            'note': s(8),
        }

    def update_title(self):
        name = (os.path.basename(self.current_file)
                if self.current_file else 'без файла')
        self.root.title(f"Ведомость KIT — {name}")

    def save_file(self):
        if not self.current_file:
            return self.save_file_as()
        if self.current_file.lower().endswith('.xls'):
            messagebox.showwarning("Внимание",
                "Формат .xls не поддерживает запись.\n"
                "Нажмите «Сохранить как» и выберите .xlsx.")
            return self.save_file_as()
        try:
            self.create_backup()
            self._save_flat(self.current_file)
            self.log_action('SAVE', self.current_file)
            return True
        except PermissionError:
            messagebox.showwarning("Внимание",
                "Файл занят (возможно, открыт в Excel).\n"
                "Закройте Excel и повторите.")
            return False
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить: {e}")
            return False

    def save_file_as(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", initialdir=self.app_dir,
            filetypes=[("Excel 2007+", "*.xlsx"), ("Все файлы", "*.*")])
        if not path:
            return False
        self.current_file = path
        self.save_settings()
        self.update_title()
        return self.save_file()

    def _save_flat(self, path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Ведомость"
        for col, (_, header, width, _, _) in enumerate(COLUMNS, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill(start_color='2196F3', end_color='2196F3',
                                    fill_type='solid')
            cell.alignment = Alignment(horizontal='center', vertical='center')
            ws.column_dimensions[get_column_letter(col)].width = width / 7.0
        for r, a in enumerate(self.assets, 2):
            ws.cell(row=r, column=1, value=a.get('num', ''))
            ws.cell(row=r, column=2, value=a.get('kit', ''))
            ws.cell(row=r, column=3, value=a.get('activation_date', ''))
            ws.cell(row=r, column=4, value=a.get('v', ''))
            ws.cell(row=r, column=5, value=a.get('tariff', ''))
            ws.cell(row=r, column=6, value=a.get('location', ''))
            ws.cell(row=r, column=7, value=a.get('status', ''))
            ws.cell(row=r, column=8, value=a.get('responsible', ''))
            ws.cell(row=r, column=9, value=a.get('note', ''))
        ws.freeze_panes = 'A2'
        wb.save(path)

    # ================= UI =================
    def setup_ui(self):
        menubar = tk.Menu(self.root)

        m_file = tk.Menu(menubar, tearoff=0)
        m_file.add_command(label="Открыть...", command=self.open_file,
                           accelerator="Ctrl+O")
        m_file.add_command(label="Сохранить", command=self.save_file,
                           accelerator="Ctrl+S")
        m_file.add_command(label="Сохранить как...", command=self.save_file_as,
                           accelerator="Ctrl+Shift+S")
        m_file.add_separator()
        m_file.add_command(label="Восстановить из резервной копии",
                           command=self.restore_backup)
        m_file.add_separator()
        m_file.add_command(label="Выход", command=self.on_close)
        menubar.add_cascade(label="Файл", menu=m_file)

        m_edit = tk.Menu(menubar, tearoff=0)
        m_edit.add_command(label="Добавить", command=self.add_asset,
                           accelerator="Ctrl+N")
        m_edit.add_command(label="Изменить", command=self.edit_asset,
                           accelerator="Ctrl+E")
        m_edit.add_command(label="Удалить", command=self.delete_asset,
                           accelerator="Del")
        m_edit.add_separator()
        m_edit.add_command(label="Массовое изменение", command=self.mass_edit)
        m_edit.add_separator()
        m_edit.add_command(label="Справочники", command=self.show_dictionaries)
        menubar.add_cascade(label="Правка", menu=m_edit)

        m_rep = tk.Menu(menubar, tearoff=0)
        m_rep.add_command(label="Сводка по статусам", command=self.report_by_status)
        m_rep.add_command(label="Сводка по тарифам", command=self.report_by_tariff)
        m_rep.add_command(label="Сводка по местам", command=self.report_by_location)
        m_rep.add_separator()
        m_rep.add_command(label="Диаграммы", command=self.show_charts)
        menubar.add_cascade(label="Отчёты", menu=m_rep)

        m_srv = tk.Menu(menubar, tearoff=0)
        m_srv.add_command(label="Проверить целостность",
                          command=self.check_integrity)
        m_srv.add_command(label="Открыть журнал", command=self.open_journal)
        menubar.add_cascade(label="Сервис", menu=m_srv)

        m_help = tk.Menu(menubar, tearoff=0)
        m_help.add_command(label="Горячие клавиши", command=self.show_help)
        m_help.add_command(label="О программе", command=lambda: messagebox.showinfo(
            "О программе", "Ведомость KIT"))
        menubar.add_cascade(label="Справка", menu=m_help)
        self.root.config(menu=menubar)

        self.top = tk.Frame(self.root, bg='#f0f0f0')
        self.top.pack(fill=tk.X, padx=15, pady=(10, 5))
        tk.Label(self.top, text="📋 Ведомость KIT",
                 font=('Segoe UI', 16, 'bold'),
                 bg='#f0f0f0').pack(side=tk.LEFT)

        btns = tk.Frame(self.top, bg='#f0f0f0')
        btns.pack(side=tk.RIGHT)
        for text, cmd, color in [
            ("📂 Открыть", self.open_file, '#607D8B'),
            ("💾 Сохранить", self.save_file, '#009688'),
            ("➕", self.add_asset, '#4CAF50'),
            ("✏️", self.edit_asset, '#FF9800'),
            ("🗑", self.delete_asset, '#F44336'),
            ("Массово", self.mass_edit, '#795548'),
            ("🌓 Тема", self.toggle_theme, '#455A64'),
        ]:
            tk.Button(btns, text=text, command=cmd, bg=color, fg='white',
                      relief=tk.FLAT, padx=10, pady=6,
                      cursor='hand2').pack(side=tk.LEFT, padx=2)

        # ---- Фильтры ----
        self.flt = tk.Frame(self.root, bg='#ffffff', relief=tk.RAISED, bd=1)
        self.flt.pack(fill=tk.X, padx=15, pady=5)
        inner = tk.Frame(self.flt, bg='#ffffff')
        inner.pack(fill=tk.X, padx=10, pady=8)

        self.f_search = tk.StringVar()
        self.f_tariff = tk.StringVar()
        self.f_location = tk.StringVar()
        self.f_status = tk.StringVar()
        self.f_responsible = tk.StringVar()

        tk.Label(inner, text="🔍", bg='#ffffff').pack(side=tk.LEFT)
        e = tk.Entry(inner, textvariable=self.f_search, width=22)
        e.pack(side=tk.LEFT, padx=4)
        e.bind('<KeyRelease>', lambda ev: self.refresh())
        self.search_entry = e

        for label, var, key, width in [
            ("Тариф:",     self.f_tariff,     'tariff',      15),
            ("Место:",     self.f_location,   'location',    15),
            ("Статус:",    self.f_status,     'status',      12),
            ("Ответств.:", self.f_responsible, 'responsible', 15),
        ]:
            tk.Label(inner, text=label, bg='#ffffff').pack(side=tk.LEFT,
                                                           padx=(8, 2))
            cb = ttk.Combobox(inner, textvariable=var, width=width,
                              state='readonly')
            cb.pack(side=tk.LEFT)
            cb.bind('<<ComboboxSelected>>', lambda ev: self.refresh())
            self.filter_combos[key] = cb

        ttk.Button(inner, text="✖", width=3,
                   command=self.reset_filters).pack(side=tk.LEFT, padx=6)

        # ---- Таблица: ровно 9 столбцов, плоская ----
        table = tk.Frame(self.root, bg='#ffffff', relief=tk.SOLID, bd=1)
        table.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)

        cols = [c[0] for c in COLUMNS]
        self.tree = ttk.Treeview(table, columns=cols, show='headings',
                                  selectmode='extended')
        for key, header, width, anchor, _ in COLUMNS:
            self.tree.heading(key, text=header,
                              command=lambda cc=key: self.sort_by(cc))
            self.tree.column(key, width=width, anchor=anchor,
                             stretch=(key == 'note'))

        vs = ttk.Scrollbar(table, orient='vertical', command=self.tree.yview)
        hs = ttk.Scrollbar(table, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        vs.grid(row=0, column=1, sticky='ns')
        hs.grid(row=1, column=0, sticky='ew')
        table.grid_rowconfigure(0, weight=1)
        table.grid_columnconfigure(0, weight=1)

        self.tree.bind('<Double-Button-1>', self.on_double_click)
        self.tree.bind('<Button-3>', self.show_context_menu)

        bottom = tk.Frame(self.root, bg='#f0f0f0')
        bottom.pack(fill=tk.X, padx=15, pady=(0, 8))
        self.file_label = tk.Label(bottom, text='', font=('Segoe UI', 9),
                                    bg='#f0f0f0', fg='#555', anchor='w')
        self.file_label.pack(side=tk.LEFT)
        self.autosave_label = tk.Label(bottom, text='', font=('Segoe UI', 9),
                                        bg='#f0f0f0', fg='#2E7D32')
        self.autosave_label.pack(side=tk.LEFT, padx=10)
        self.totals = tk.Label(bottom, text='', font=('Segoe UI', 10, 'bold'),
                                bg='#f0f0f0', anchor='e', fg='#1a237e')
        self.totals.pack(side=tk.RIGHT)

        self.root.bind('<Control-o>', lambda e: self.open_file())
        self.root.bind('<Control-s>', lambda e: self.save_file())
        self.root.bind('<Control-S>', lambda e: self.save_file_as())
        self.root.bind('<Control-f>', lambda e: self.search_entry.focus_set())
        self.root.bind('<Control-n>', lambda e: self.add_asset())
        self.root.bind('<Control-e>', lambda e: self.edit_asset())
        self.root.bind('<Delete>', lambda e: self.delete_asset())
        self.root.bind('<F5>', lambda e: self.refresh())

    def apply_theme(self):
        if self.dark_mode:
            bg = '#2b2b2b'; panel = '#3c3c3c'
        else:
            bg = '#f0f0f0'; panel = '#ffffff'
        for w in [self.root, self.top, self.flt]:
            try:
                w.configure(bg=bg)
            except Exception:
                pass
        style = ttk.Style()
        style.theme_use('default')
        style.configure('Treeview', rowheight=28, font=('Segoe UI', 9),
                        background=panel)
        style.configure('Treeview.Heading', font=('Segoe UI', 9, 'bold'))

    def toggle_theme(self):
        self.dark_mode = not self.dark_mode
        self.apply_theme()
        self.save_settings()

    # ================= ФИЛЬТРЫ / СОРТИРОВКА =================
    def reset_filters(self):
        for v in (self.f_tariff, self.f_location, self.f_status,
                  self.f_responsible, self.f_search):
            v.set('')
        self.refresh()

    def filtered(self):
        tariff = self.f_tariff.get().strip()
        location = self.f_location.get().strip()
        status = self.f_status.get().strip()
        responsible = self.f_responsible.get().strip()
        search = self.f_search.get().strip().lower()

        out = []
        for a in self.assets:
            if tariff and a.get('tariff') != tariff:
                continue
            if location and a.get('location') != location:
                continue
            if status and a.get('status') != status:
                continue
            if responsible and a.get('responsible') != responsible:
                continue
            if search:
                hay = ' '.join(str(a.get(k, '')) for k in
                               ('kit', 'activation_date', 'v', 'tariff',
                                'location', 'status', 'responsible',
                                'note')).lower()
                if search not in hay:
                    continue
            out.append(a)

        if self.sort_field:
            out.sort(key=lambda x: self._sort_key(x, self.sort_field),
                     reverse=self.sort_reverse)
        return out

    def _sort_key(self, a, f):
        if f == 'num':
            try:
                return int(a.get('num') or 0)
            except (TypeError, ValueError):
                return 0
        return str(a.get(f, '')).lower()

    def sort_by(self, field):
        if self.sort_field == field:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_field = field
            self.sort_reverse = False
        self.refresh()

    def update_filter_values(self):
        for key, field in (('tariff', 'tariff'),
                           ('location', 'location'),
                           ('status', 'status'),
                           ('responsible', 'responsible')):
            values = sorted({str(a.get(field, '')) for a in self.assets
                             if a.get(field)})
            cb = self.filter_combos.get(key)
            if cb is not None:
                current = cb.get()
                cb['values'] = [''] + values
                if current not in values:
                    cb.set('')

    def refresh(self):
        self.update_filter_values()
        for i in self.tree.get_children():
            self.tree.delete(i)
        self.tree_items.clear()

        data = self.filtered()
        for a in data:
            iid = self.tree.insert(
                '', 'end',
                values=tuple(a.get(c[0], '') for c in COLUMNS))
            self.tree_items[iid] = a

        self.totals.config(text=f"Записей: {len(data)}")
        self.file_label.config(text=self.current_file or '')

    # ================= CRUD =================
    def on_double_click(self, event):
        iid = self.tree.identify_row(event.y)
        if iid in self.tree_items:
            self.edit_asset(self.tree_items[iid])

    def show_context_menu(self, event):
        iid = self.tree.identify_row(event.y)
        if iid not in self.tree_items:
            return
        self.tree.selection_set(iid)
        asset = self.tree_items[iid]
        m = tk.Menu(self.root, tearoff=0)
        m.add_command(label="Редактировать",
                      command=lambda: self.edit_asset(asset))
        m.add_command(label="Дублировать",
                      command=lambda: self.duplicate_asset(asset))
        m.add_separator()
        m.add_command(label="Удалить", command=lambda: self.delete_asset(asset))
        m.tk_popup(event.x_root, event.y_root)

    def add_asset(self):
        dlg = ItemDialog(self.root, "Добавить",
                         dictionaries=self.dictionaries,
                         last=self._last_values())
        self.root.wait_window(dlg.dialog)
        if dlg.result:
            dlg.result['num'] = max(
                [a.get('num', 0) or 0 for a in self.assets] + [0]) + 1
            self.assets.append(dlg.result)
            self.save_file()
            self.log_action('ADD', dlg.result.get('kit', ''))
            self.refresh()

    def _last_values(self):
        if not self.assets:
            return {}
        last = self.assets[-1]
        return {'tariff': last.get('tariff', ''),
                'location': last.get('location', ''),
                'status': last.get('status', ''),
                'responsible': last.get('responsible', '')}

    def duplicate_asset(self, asset):
        new = dict(asset)
        new['kit'] = ''
        new['note'] = (str(new.get('note', '')) + ' (копия)').strip()
        dlg = ItemDialog(self.root, "Дублировать", new,
                         dictionaries=self.dictionaries)
        self.root.wait_window(dlg.dialog)
        if dlg.result:
            dlg.result['num'] = max(
                [a.get('num', 0) or 0 for a in self.assets] + [0]) + 1
            self.assets.append(dlg.result)
            self.save_file()
            self.log_action('DUP', new.get('kit', ''))
            self.refresh()

    def edit_asset(self, asset=None):
        if asset is None:
            iid = self.tree.focus()
            asset = self.tree_items.get(iid)
        if not asset:
            messagebox.showwarning("Внимание", "Выберите запись")
            return
        dlg = ItemDialog(self.root, "Редактировать", asset,
                         dictionaries=self.dictionaries)
        self.root.wait_window(dlg.dialog)
        if dlg.result:
            dlg.result['num'] = asset.get('num', 0)
            idx = self.assets.index(asset)
            self.assets[idx] = dlg.result
            self.save_file()
            self.log_action('EDIT', asset.get('kit', ''))
            self.refresh()

    def delete_asset(self, asset=None):
        if asset is None:
            iid = self.tree.focus()
            asset = self.tree_items.get(iid)
        if not asset:
            messagebox.showwarning("Внимание", "Выберите запись")
            return
        if messagebox.askyesno("Подтверждение",
                f"Удалить KIT «{asset.get('kit', '')}»?"):
            self.assets.remove(asset)
            self.save_file()
            self.log_action('DELETE', asset.get('kit', ''))
            self.refresh()

    def mass_edit(self):
        selected = [self.tree_items[i] for i in self.tree.selection()
                    if i in self.tree_items]
        if not selected:
            messagebox.showwarning("Внимание", "Выберите строки")
            return
        dlg = tk.Toplevel(self.root)
        dlg.title("Массовое изменение")
        dlg.geometry("440x260")
        dlg.grab_set()
        tk.Label(dlg, text=f"Выбрано записей: {len(selected)}",
                 font=('Segoe UI', 11, 'bold')).pack(pady=8)
        tk.Label(dlg, text="Что изменить:", bg='#f0f0f0',
                 font=('Segoe UI', 10)).pack(anchor='w', padx=20)
        field_var = tk.StringVar(value='Статус')
        ttk.Combobox(dlg, textvariable=field_var, state='readonly', width=30,
                     values=list(FIELD_LABELS.keys())).pack(padx=20, pady=4)
        tk.Label(dlg, text="Новое значение:", bg='#f0f0f0',
                 font=('Segoe UI', 10)).pack(anchor='w', padx=20, pady=(8, 0))
        value_var = tk.StringVar()
        tk.Entry(dlg, textvariable=value_var, width=40,
                 font=('Segoe UI', 10)).pack(padx=20, pady=4)

        def do():
            if not value_var.get().strip():
                messagebox.showwarning("Внимание", "Введите новое значение")
                return
            ru_field = field_var.get()
            en_field = FIELD_LABELS.get(ru_field)
            if not en_field:
                return
            new_val = value_var.get().strip()
            for a in selected:
                a[en_field] = new_val
            self.save_file()
            self.log_action('MASS_EDIT',
                            f"{len(selected)} × {ru_field} = {new_val}")
            self.refresh()
            dlg.destroy()
            messagebox.showinfo("Готово",
                f"Изменено записей: {len(selected)}\n{ru_field} → {new_val}")

        ttk.Button(dlg, text="Применить", command=do).pack(pady=12)

    # ================= СПРАВОЧНИКИ =================
    def show_dictionaries(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("Справочники")
        dlg.geometry("500x500")
        dlg.grab_set()
        nb = ttk.Notebook(dlg)
        nb.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        for name, key in [('Тарифы', 'tariffs'),
                          ('Места', 'locations'),
                          ('Статусы', 'statuses'),
                          ('Ответственные', 'responsible')]:
            frame = tk.Frame(nb)
            nb.add(frame, text=name)
            lb = tk.Listbox(frame)
            lb.pack(fill=tk.BOTH, expand=True, side=tk.LEFT, padx=5, pady=5)
            for v in self.dictionaries.get(key, []):
                lb.insert('end', v)
            btns = tk.Frame(frame)
            btns.pack(side=tk.RIGHT, fill=tk.Y, padx=5, pady=5)

            def add_item(k=key, l=lb):
                v = simpledialog.askstring("Добавить", "Значение:")
                if v and v not in self.dictionaries[k]:
                    self.dictionaries[k].append(v)
                    l.insert('end', v)
                    self.save_dictionaries()

            def del_item(k=key, l=lb):
                sel = l.curselection()
                if not sel:
                    return
                v = l.get(sel[0])
                l.delete(sel[0])
                self.dictionaries[k].remove(v)
                self.save_dictionaries()

            ttk.Button(btns, text="➕", command=add_item).pack(pady=2, fill=tk.X)
            ttk.Button(btns, text="✖", command=del_item).pack(pady=2, fill=tk.X)

    # ================= ОТЧЁТЫ =================
    def _summary_report(self, title, group_field, group_label):
        data = self.filtered()
        groups = {}
        for a in data:
            key = a.get(group_field) or '—'
            groups.setdefault(key, []).append(a)
        lines = [title,
                 f"Сформировано: {datetime.now().strftime('%d.%m.%Y %H:%M')}",
                 f"Всего записей: {len(data)}", ""]
        for key in sorted(groups.keys()):
            lines.append(f"{group_label}: {key}  ({len(groups[key])})")
            lines.append("-" * 100)
            lines.append(f"{'№':>4} | {'KIT №':15} | {'Дата акт.':12} | "
                         f"{'V':6} | {'Тариф':15} | {'Статус':15} | "
                         f"{'Ответств.':20}")
            lines.append("-" * 100)
            for a in sorted(groups[key], key=lambda x: (x.get('num') or 0)):
                lines.append(
                    f"{a.get('num', ''):>4} | "
                    f"{str(a.get('kit', ''))[:15]:15} | "
                    f"{str(a.get('activation_date', ''))[:12]:12} | "
                    f"{str(a.get('v', ''))[:6]:6} | "
                    f"{str(a.get('tariff', ''))[:15]:15} | "
                    f"{str(a.get('status', ''))[:15]:15} | "
                    f"{str(a.get('responsible', ''))[:20]:20}")
            lines.append("")
        self._show_report_window(title, "\n".join(lines))

    def _show_report_window(self, title, text):
        dlg = tk.Toplevel(self.root)
        dlg.title(title)
        dlg.geometry("1000x650")
        dlg.grab_set()
        txt = tk.Text(dlg, font=('Consolas', 9), wrap=tk.NONE)
        txt.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        txt.insert(tk.END, text)
        txt.config(state=tk.DISABLED)

        def save_as_txt():
            p = filedialog.asksaveasfilename(
                defaultextension=".txt", initialdir=self.reports_dir,
                initialfile=title.replace(' ', '_') + '.txt')
            if p:
                with open(p, 'w', encoding='utf-8') as f:
                    f.write(txt.get('1.0', tk.END))

        ttk.Button(dlg, text="💾 Сохранить",
                   command=save_as_txt).pack(pady=5)

    def report_by_status(self):
        self._summary_report("Сводка по статусам", 'status', 'Статус')

    def report_by_tariff(self):
        self._summary_report("Сводка по тарифам", 'tariff', 'Тариф')

    def report_by_location(self):
        self._summary_report("Сводка по местам", 'location', 'Место')

    def show_charts(self):
        if not HAS_MPL:
            messagebox.showinfo("Диаграммы",
                "Установите matplotlib:\npip install matplotlib")
            return
        dlg = tk.Toplevel(self.root)
        dlg.title("Диаграммы")
        dlg.geometry("900x700")
        dlg.grab_set()
        fig, axes = plt.subplots(2, 2, figsize=(10, 8))
        data = self.filtered()

        st = {}
        for a in data:
            k = a.get('status') or '—'
            st[k] = st.get(k, 0) + 1
        if st:
            axes[0, 0].pie(list(st.values()),
                           labels=[str(x)[:20] for x in st.keys()],
                           autopct='%1.1f%%', textprops={'fontsize': 7})
        axes[0, 0].set_title('По статусам')

        tf = {}
        for a in data:
            k = a.get('tariff') or '—'
            tf[k] = tf.get(k, 0) + 1
        if tf:
            top = dict(sorted(tf.items(), key=lambda x: -x[1])[:8])
            axes[0, 1].barh(list(top.keys()), list(top.values()))
        axes[0, 1].set_title('По тарифам (топ-8)')
        axes[0, 1].tick_params(axis='y', labelsize=7)

        lc = {}
        for a in data:
            k = a.get('location') or '—'
            lc[k] = lc.get(k, 0) + 1
        if lc:
            top = dict(sorted(lc.items(), key=lambda x: -x[1])[:8])
            axes[1, 0].barh(list(top.keys()), list(top.values()))
        axes[1, 0].set_title('По местам (топ-8)')
        axes[1, 0].tick_params(axis='y', labelsize=7)

        acts = {}
        for a in data:
            d = str(a.get('activation_date', '')).strip()
            if not d:
                continue
            parts = d.replace('-', '.').replace('/', '.').split('.')
            for p in parts:
                if len(p) == 4 and p.isdigit():
                    acts[p] = acts.get(p, 0) + 1
                    break
        if acts:
            axes[1, 1].bar(list(acts.keys()), list(acts.values()))
            axes[1, 1].tick_params(axis='x', labelsize=8)
        axes[1, 1].set_title('Активации по годам')

        plt.tight_layout()
        canvas = FigureCanvasTkAgg(fig, master=dlg)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        plt.close(fig)

    # ================= СЕРВИС =================
    def check_integrity(self):
        problems = []
        kits = {}
        for a in self.assets:
            kit = str(a.get('kit', '')).strip()
            if kit:
                if kit in kits:
                    problems.append(f"Дубликат KIT №: {kit}")
                else:
                    kits[kit] = a
            if not a.get('status'):
                problems.append(
                    f"Пустой статус у KIT «{kit or a.get('num', '')}»")
        if not problems:
            messagebox.showinfo("Проверка", "Ошибок не найдено ✓")
            return
        dlg = tk.Toplevel(self.root)
        dlg.title("Проблемы")
        dlg.geometry("700x400")
        dlg.grab_set()
        txt = tk.Text(dlg, font=('Segoe UI', 10))
        txt.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        for p in problems:
            txt.insert(tk.END, "• " + p + "\n")
        txt.config(state=tk.DISABLED)

    def startup_checks(self):
        self.update_dict_from_assets()
        self.autosave_label.config(
            text=f"Автосохранение каждые {self.autosave_minutes} мин")

    def open_journal(self):
        if not os.path.exists(self.journal_path):
            messagebox.showinfo("Журнал", "Журнал пуст")
            return
        try:
            os.startfile(self.journal_path)
        except Exception:
            messagebox.showinfo("Журнал", self.journal_path)

    def show_help(self):
        messagebox.showinfo("Горячие клавиши",
            "Ctrl+O — открыть\n"
            "Ctrl+S — сохранить\n"
            "Ctrl+Shift+S — сохранить как\n"
            "Ctrl+N — добавить\n"
            "Ctrl+E — редактировать\n"
            "Delete — удалить\n"
            "Ctrl+F — поиск\n"
            "F5 — обновить\n"
            "Двойной клик — редактировать\n"
            "Правый клик — контекстное меню")

    # ================= АВТОСОХРАНЕНИЕ =================
    def schedule_autosave(self):
        ms = max(1, self.autosave_minutes) * 60 * 1000
        self.root.after(ms, self.do_autosave)

    def do_autosave(self):
        if self.current_file and not self.current_file.lower().endswith('.xls'):
            self.save_file()
            self.autosave_label.config(
                text=f"✓ Сохранено в {datetime.now().strftime('%H:%M:%S')}")
        self.schedule_autosave()

    def on_close(self):
        self.window_geometry = self.root.geometry()
        self.save_settings()
        if messagebox.askyesno("Выход",
                "Сохранить изменения перед выходом?"):
            self.save_file()
        self.root.destroy()


# ================= ДИАЛОГ ЗАПИСИ =================
class ItemDialog:
    """Диалог редактирования одной записи (8 полей; № присваивается автоматически)."""

    def __init__(self, parent, title, item=None, dictionaries=None, last=None):
        self.dialog = tk.Toplevel(parent)
        self.dialog.title(title)
        self.dialog.geometry("560x560")
        self.dialog.configure(bg='#f0f0f0')
        self.dialog.resizable(False, False)
        self.dialog.grab_set()

        self.result = None
        self.item = item or {}
        self.dicts = dictionaries or {
            'tariffs': [], 'locations': [], 'statuses': [],
            'responsible': [],
        }
        last = last or {}

        tk.Label(self.dialog, text=title, font=('Segoe UI', 14, 'bold'),
                 bg='#f0f0f0').pack(pady=10)

        form = tk.Frame(self.dialog, bg='#f0f0f0')
        form.pack(padx=20, fill=tk.X)

        self.entries = {}
        fields = [
            ('KIT №:',            'kit',              True,  None),
            ('Дата активации:',   'activation_date',  False, None),
            ('V:',                'v',                False, None),
            ('Тариф:',            'tariff',           False, 'tariffs'),
            ('Месторасположение:', 'location',        True,  'locations'),
            ('Статус:',           'status',           True,  'statuses'),
            ('Ответственный:',    'responsible',      True,  'responsible'),
            ('Примечание:',       'note',             False, None),
        ]

        for i, (label, key, req, dict_key) in enumerate(fields):
            tk.Label(form, text=label + (' *' if req else ''),
                     bg='#f0f0f0', font=('Segoe UI', 10)
                     ).grid(row=i, column=0, sticky='w', pady=4)
            val = self.item.get(key)
            default = '' if val is None else str(val)
            if not default and key in last:
                default = str(last.get(key, ''))
            var = tk.StringVar(value=default)
            if dict_key and self.dicts.get(dict_key):
                ttk.Combobox(form, textvariable=var, width=32,
                             values=self.dicts[dict_key]
                             ).grid(row=i, column=1, sticky='w', padx=8)
            else:
                tk.Entry(form, textvariable=var, width=34,
                         font=('Segoe UI', 10)
                         ).grid(row=i, column=1, sticky='w', padx=8)
            self.entries[key] = var

        btns = tk.Frame(self.dialog, bg='#f0f0f0')
        btns.pack(pady=15)
        ttk.Button(btns, text="💾 Сохранить",
                   command=self.save).pack(side=tk.LEFT, padx=8)
        ttk.Button(btns, text="Отмена",
                   command=self.dialog.destroy).pack(side=tk.LEFT, padx=8)

    def save(self):
        for key in ('kit', 'location', 'status', 'responsible'):
            if not self.entries[key].get().strip():
                messagebox.showwarning("Внимание",
                    "Заполните обязательные поля (*)")
                return
        self.result = {
            'num': 0,
            'kit':             self.entries['kit'].get().strip(),
            'activation_date': self.entries['activation_date'].get().strip(),
            'v':               self.entries['v'].get().strip(),
            'tariff':          self.entries['tariff'].get().strip(),
            'location':        self.entries['location'].get().strip(),
            'status':          self.entries['status'].get().strip(),
            'responsible':     self.entries['responsible'].get().strip(),
            'note':            self.entries['note'].get().strip(),
        }
        self.dialog.destroy()


def main():
    root = tk.Tk()
    AssetManager(root)
    root.mainloop()


if __name__ == "__main__":
    main()
