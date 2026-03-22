import sqlite3
import datetime
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
from tkcalendar import Calendar
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side

# === КОНФИГУРАЦИЯ ===
DB_PATH = 'teacher_schedule_pro_v3.db'
THEME_COLOR = "#4a7a8c"

# === ПРАЗДНИКИ (МЕСЯЦ-ДЕНЬ, без года) ===
RECURRENT_HOLIDAYS = [
    ('01-01', 'Новый год'), ('01-02', 'Новый год'), ('01-03', 'Новый год'),
    ('01-04', 'Каникулы'), ('01-05', 'Каникулы'), ('01-06', 'Каникулы'),
    ('01-07', 'Рождество'), ('01-08', 'Каникулы'), 
    ('02-23', '23 Февраля'),
    ('03-08', '8 Марта'), 
    ('05-01', '1 Мая'), ('05-09', 'День Победы'),
    ('06-12', 'День России'), 
    ('11-04', 'День народного единства'),
]

# === РАБОТА С БАЗОЙ ДАННЫХ ===
class Database:
    def __init__(self, path):
        self.path = path
        self.init_db()

    def get_connection(self):
        conn = sqlite3.connect(self.path)
        conn.execute("PRAGMA foreign_keys = 1")
        return conn

    def init_db(self):
        with self.get_connection() as conn:
            conn.execute('CREATE TABLE IF NOT EXISTS student_groups (id INTEGER PRIMARY KEY, name TEXT UNIQUE)')
            conn.execute('CREATE TABLE IF NOT EXISTS subjects (id INTEGER PRIMARY KEY, name TEXT UNIQUE)')
            conn.execute('''CREATE TABLE IF NOT EXISTS semesters (
                id INTEGER PRIMARY KEY, name TEXT, start_date TEXT, end_date TEXT, weeks INTEGER)''')
            conn.execute('''CREATE TABLE IF NOT EXISTS lessons (
                id INTEGER PRIMARY KEY, group_id INTEGER, subject_id INTEGER, semester_id INTEGER,
                type TEXT, hours INTEGER,
                FOREIGN KEY(group_id) REFERENCES student_groups(id) ON DELETE CASCADE,
                FOREIGN KEY(subject_id) REFERENCES subjects(id) ON DELETE CASCADE,
                FOREIGN KEY(semester_id) REFERENCES semesters(id) ON DELETE CASCADE)''')
            conn.execute('''CREATE TABLE IF NOT EXISTS schedule (
                id INTEGER PRIMARY KEY, lesson_id INTEGER, day INTEGER, week_type TEXT, pair INTEGER,
                FOREIGN KEY(lesson_id) REFERENCES lessons(id) ON DELETE CASCADE)''')
            
            # Таблица праздников (храним MM-DD)
            conn.execute('CREATE TABLE IF NOT EXISTS holidays (day_month TEXT PRIMARY KEY, desc TEXT)')
            
            # Обновляем праздники (удаляем старые, если были, и пишем актуальные)
            conn.execute("DELETE FROM holidays") 
            for d, desc in RECURRENT_HOLIDAYS:
                conn.execute("INSERT OR IGNORE INTO holidays (day_month, desc) VALUES (?, ?)", (d, desc))

    def fetch_all(self, query, params=()):
        with self.get_connection() as conn:
            return conn.execute(query, params).fetchall()

    def execute(self, query, params=()):
        with self.get_connection() as conn:
            conn.execute(query, params)
            conn.commit()

db = Database(DB_PATH)

# === ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ===
def get_week_type(target_date, semester_start):
    """
    Определяет тип текущей недели относительно начала семестра.

    Args:
        target_date (date): Проверяемая дата.
        semester_start (date): Дата начала семестра.

    Returns:
        str: 'числитель', 'знаменатель' или 'до начала семестра'.
    """
    days_diff = (target_date - semester_start).days
    if days_diff < 0:
        return "до начала семестра"
    week_number = days_diff // 7 + 1
    return 'числитель' if week_number % 2 == 1 else 'знаменатель'

def is_holiday(date_obj):
    """Проверяет, является ли дата праздником (по дню и месяцу)"""
    day_month = date_obj.strftime("%m-%d")
    res = db.fetch_all("SELECT 1 FROM holidays WHERE day_month = ?", (day_month,))
    return bool(res)

# === ИНТЕРФЕЙС (GUI) ===
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Планировщик Нагрузки Преподавателя v3.0")
        self.geometry("950x700")
        self.configure_styles()
        
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill='both', expand=True, padx=5, pady=5)

        self.tab_dashboard = DashboardTab(self.notebook, self)
        self.tab_dirs = DirectoriesTab(self.notebook, self)
        self.tab_workload = WorkloadTab(self.notebook, self)
        self.tab_schedule = ScheduleTab(self.notebook, self)
        self.tab_reports = ReportsTab(self.notebook, self)

        self.notebook.add(self.tab_dashboard, text="📊 Дашборд")
        self.notebook.add(self.tab_dirs, text="📚 Справочники")
        self.notebook.add(self.tab_workload, text="💼 Нагрузка")
        self.notebook.add(self.tab_schedule, text="📅 Расписание")
        self.notebook.add(self.tab_reports, text="📑 Расчеты и Excel")

        self.notebook.bind("<<NotebookTabChanged>>", self.on_tab_change)

    def configure_styles(self):
        style = ttk.Style()
        style.theme_use('clam')
        bg_color = "#f0f0f0"
        self.configure(bg=bg_color)
        style.configure("TFrame", background=bg_color)
        style.configure("TLabel", background=bg_color, font=("Segoe UI", 10))
        style.configure("Header.TLabel", font=("Segoe UI", 14, "bold"), foreground="#333")
        style.configure("TButton", font=("Segoe UI", 10), padding=5)
        style.map("TButton", background=[('active', '#d0e0e3')])
        style.configure("Treeview", rowheight=25, font=("Segoe UI", 10))
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))

    def on_tab_change(self, event):
        current_tab = self.notebook.nametowidget(self.notebook.select())
        if hasattr(current_tab, 'refresh'):
            current_tab.refresh()

# --- ВКЛАДКА 1: ДАШБОРД ---
class DashboardTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        ttk.Label(self, text="Статистика базы данных", style="Header.TLabel").pack(pady=20)
        
        self.stats_frame = ttk.Frame(self)
        self.stats_frame.pack(fill='x', padx=20)
        
        self.lbl_groups = ttk.Label(self.stats_frame, text="Групп: 0", font=("Segoe UI", 12))
        self.lbl_groups.pack(pady=5)
        self.lbl_subjects = ttk.Label(self.stats_frame, text="Дисциплин: 0", font=("Segoe UI", 12))
        self.lbl_subjects.pack(pady=5)
        self.lbl_load = ttk.Label(self.stats_frame, text="Строк нагрузки: 0", font=("Segoe UI", 12))
        self.lbl_load.pack(pady=5)
        
        ttk.Separator(self, orient='horizontal').pack(fill='x', padx=20, pady=20)
        ttk.Button(self, text="🗑️ Очистить расписание (только сетку)", command=self.clear_schedule).pack(pady=5)
        ttk.Button(self, text="⚠️ Полный сброс базы", command=self.clear_db).pack(pady=5)

    def refresh(self):
        groups = db.fetch_all("SELECT COUNT(*) FROM student_groups")[0][0]
        subjects = db.fetch_all("SELECT COUNT(*) FROM subjects")[0][0]
        lessons = db.fetch_all("SELECT COUNT(*) FROM lessons")[0][0]
        self.lbl_groups.config(text=f"👥 Групп в базе: {groups}")
        self.lbl_subjects.config(text=f"📚 Дисциплин: {subjects}")
        self.lbl_load.config(text=f"💼 Записей нагрузки: {lessons}")

    def clear_schedule(self):
        if messagebox.askyesno("Подтверждение", "Удалить все записи из сетки расписания?"):
            db.execute("DELETE FROM schedule")
            self.refresh()
            messagebox.showinfo("Готово", "Расписание очищено.")

    def clear_db(self):
        if messagebox.askyesno("Опасно", "Удалить ВСЕ данные (группы, предметы, семестры)?"):
            db.execute("DELETE FROM schedule")
            db.execute("DELETE FROM lessons")
            db.execute("DELETE FROM semesters")
            db.execute("DELETE FROM subjects")
            db.execute("DELETE FROM student_groups")
            messagebox.showinfo("Готово", "База данных полностью очищена.")
            self.refresh()

# --- ВКЛАДКА 2: СПРАВОЧНИКИ ---
class DirectoriesTab(ttk.Frame):
    # Допустимые имена таблиц — белый список для защиты от инъекции
    _ALLOWED_TABLES = {"student_groups", "subjects", "semesters"}

    def __init__(self, parent, app):
        super().__init__(parent)
        self.grid_columnconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)
        self.grid_columnconfigure(2, weight=1)
        self.grid_rowconfigure(1, weight=1)
        
        self.create_section(0, "Группы", self.add_group, "student_groups")
        self.create_section(1, "Дисциплины", self.add_subject, "subjects")
        self.create_section(2, "Семестры", self.add_semester, "semesters", wide=True)

    def create_section(self, col, title, add_cmd, table, wide=False):
        frame = ttk.Frame(self, padding=5)
        frame.grid(row=0, column=col, sticky='nsew', rowspan=2)
        ttk.Label(frame, text=title, font=("Segoe UI", 11, "bold")).pack(pady=5)
        ttk.Button(frame, text="+ Добавить", command=add_cmd).pack(fill='x', pady=5)
        
        cols = ("id", "val") if not wide else ("id", "name", "start", "end")
        tree = ttk.Treeview(frame, columns=cols, show="headings", selectmode="browse")
        
        if not wide:
            tree.heading("val", text="Название")
            tree.column("id", width=0, stretch=False)
        else:
            tree.heading("name", text="Название")
            tree.heading("start", text="Начало")
            tree.heading("end", text="Конец")
            tree.column("id", width=0, stretch=False)
            tree.column("start", width=80)
            tree.column("end", width=80)

        tree.pack(fill='both', expand=True)
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Удалить", command=lambda: self.delete_item(tree, table))
        tree.bind("<Button-3>", lambda event: menu.post(event.x_root, event.y_root))
        setattr(self, f"tree_{table}", tree)

    def refresh(self):
        self.fill_tree(self.tree_student_groups, "SELECT id, name FROM student_groups")
        self.fill_tree(self.tree_subjects, "SELECT id, name FROM subjects")
        self.fill_tree(self.tree_semesters, "SELECT id, name, start_date, end_date FROM semesters")

    def fill_tree(self, tree, query):
        for i in tree.get_children(): tree.delete(i)
        for row in db.fetch_all(query):
            tree.insert("", "end", values=row)

    def delete_item(self, tree, table):
        """Удаление записи из справочника с проверкой имени таблицы."""
        if table not in self._ALLOWED_TABLES:
            messagebox.showerror("Ошибка", "Недопустимое имя таблицы.")
            return

        sel = tree.selection()
        if not sel:
            return

        item_values = tree.item(sel[0])['values']
        item_id = item_values[0]
        item_name = item_values[1] if len(item_values) > 1 else str(item_id)

        if messagebox.askyesno(
            "Подтверждение",
            f"Удалить запись «{item_name}»?\n"
            "Все связанные данные (нагрузка, расписание) будут удалены автоматически."
        ):
            # Имя таблицы проверено через белый список — подстановка безопасна
            db.execute(f"DELETE FROM {table} WHERE id = ?", (item_id,))
            self.refresh()

    def add_group(self):
        name = simpledialog.askstring("Новая группа", "Название группы:")
        if name:
            try:
                db.execute("INSERT INTO student_groups (name) VALUES (?)", (name,))
                self.refresh()
            except: messagebox.showerror("Ошибка", "Такая группа уже есть!")

    def add_subject(self):
        name = simpledialog.askstring("Новый предмет", "Название дисциплины:")
        if name:
            try:
                db.execute("INSERT INTO subjects (name) VALUES (?)", (name,))
                self.refresh()
            except: messagebox.showerror("Ошибка", "Такой предмет уже есть!")

    def add_semester(self):
        # Простой диалог для добавления семестра
        name = simpledialog.askstring("Семестр", "Название семестра (напр. Весна 2025):")
        if not name: return
        
        def pick_date(prompt):
            top = tk.Toplevel(self)
            top.title(prompt)
            cal = Calendar(top, date_pattern='yyyy-mm-dd')
            cal.pack(padx=10, pady=10)
            res = []
            def on_sel():
                res.append(cal.get_date())
                top.destroy()
            ttk.Button(top, text="Выбрать", command=on_sel).pack(pady=5)
            self.wait_window(top)
            return res[0] if res else None

        messagebox.showinfo("Дата", "Выберите дату НАЧАЛА семестра")
        start = pick_date("Начало")
        if not start: return
        
        messagebox.showinfo("Дата", "Выберите дату ОКОНЧАНИЯ семестра")
        end = pick_date("Конец")
        if not end: return
        
        s_date = datetime.datetime.strptime(start, "%Y-%m-%d")
        e_date = datetime.datetime.strptime(end, "%Y-%m-%d")
        weeks = (e_date - s_date).days // 7
        
        db.execute("INSERT INTO semesters (name, start_date, end_date, weeks) VALUES (?,?,?,?)",
                   (name, start, end, weeks))
        self.refresh()

# --- ВКЛАДКА 3: НАГРУЗКА ---
class WorkloadTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        
        control_frame = ttk.Frame(self, padding=10)
        control_frame.pack(fill='x')
        
        # Комбобоксы
        self.create_combo(control_frame, "Семестр:", "cb_sem", 15)
        self.create_combo(control_frame, "Группа:", "cb_group", 10)
        self.create_combo(control_frame, "Предмет:", "cb_subj", 15)
        
        # Тип занятия
        ttk.Label(control_frame, text="Тип:").pack(side='left')
        # ДОБАВЛЕНО "КСР" В СПИСОК
        self.cb_type = ttk.Combobox(control_frame, values=['Лекция', 'Практика', 'Лаб.', 'Семинар', 'КСР'], width=10, state="readonly")
        self.cb_type.current(0)
        self.cb_type.pack(side='left', padx=5)
        
        ttk.Label(control_frame, text="Часов (план):").pack(side='left')
        self.e_hours = ttk.Spinbox(control_frame, from_=1, to=200, width=5)
        self.e_hours.set(36)
        self.e_hours.pack(side='left', padx=5)
        
        ttk.Button(control_frame, text="➕ Добавить", command=self.add_load).pack(side='left', padx=15)

        self.tree = ttk.Treeview(self, columns=("id", "sem", "group", "subj", "type", "hours"), show="headings")
        self.tree.heading("sem", text="Семестр")
        self.tree.heading("group", text="Группа")
        self.tree.heading("subj", text="Дисциплина")
        self.tree.heading("type", text="Тип")
        self.tree.heading("hours", text="Часы")
        self.tree.column("id", width=0, stretch=False)
        self.tree.pack(fill='both', expand=True, padx=10, pady=10)
        
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Удалить нагрузку", command=self.delete_load)
        self.tree.bind("<Button-3>", lambda e: menu.post(e.x_root, e.y_root))

    def create_combo(self, parent, label, attr, width):
        ttk.Label(parent, text=label).pack(side='left')
        cb = ttk.Combobox(parent, state="readonly", width=width)
        cb.pack(side='left', padx=5)
        setattr(self, attr, cb)

    def refresh(self):
        # Загрузка списков
        sems = db.fetch_all("SELECT id, name FROM semesters")
        self.cb_sem['values'] = [f"{x[0]}: {x[1]}" for x in sems]
        if sems and not self.cb_sem.get(): self.cb_sem.current(0)
        
        grps = db.fetch_all("SELECT id, name FROM student_groups")
        self.cb_group['values'] = [f"{x[0]}: {x[1]}" for x in grps]
        if grps and not self.cb_group.get(): self.cb_group.current(0)
        
        subjs = db.fetch_all("SELECT id, name FROM subjects")
        self.cb_subj['values'] = [f"{x[0]}: {x[1]}" for x in subjs]
        if subjs and not self.cb_subj.get(): self.cb_subj.current(0)

        # Обновление таблицы
        for i in self.tree.get_children(): self.tree.delete(i)
        rows = db.fetch_all("""
            SELECT l.id, sem.name, g.name, s.name, l.type, l.hours 
            FROM lessons l
            JOIN semesters sem ON l.semester_id = sem.id
            JOIN student_groups g ON l.group_id = g.id
            JOIN subjects s ON l.subject_id = s.id
        """)
        for r in rows:
            self.tree.insert("", "end", values=r)

    def add_load(self):
        """Добавление записи нагрузки с проверкой на дублирование."""
        try:
            sem_id = int(self.cb_sem.get().split(":")[0])
            grp_id = int(self.cb_group.get().split(":")[0])
            sbj_id = int(self.cb_subj.get().split(":")[0])
            l_type = self.cb_type.get()
            hours  = int(self.e_hours.get())

            # --- ДОБАВЛЕНО: проверка уникальности перед вставкой ---
            existing = db.fetch_all(
                """SELECT id FROM lessons
                   WHERE semester_id=? AND group_id=? AND subject_id=? AND type=?""",
                (sem_id, grp_id, sbj_id, l_type)
            )
            if existing:
                messagebox.showwarning(
                    "Дублирование",
                    "Такая запись нагрузки (группа + дисциплина + семестр + тип) уже существует!"
                )
                return
            # -------------------------------------------------------

            db.execute(
                "INSERT INTO lessons (semester_id, group_id, subject_id, type, hours) VALUES (?,?,?,?,?)",
                (sem_id, grp_id, sbj_id, l_type, hours)
            )
            self.refresh()
        except sqlite3.IntegrityError:
            messagebox.showerror("Ошибка БД", "Нарушение целостности данных.")
        except Exception:
            messagebox.showerror("Ошибка", "Проверьте, что все поля выбраны!")

    def delete_load(self):
        sel = self.tree.selection()
        if sel:
            lid = self.tree.item(sel[0])['values'][0]
            if messagebox.askyesno("Удаление", "Удалить нагрузку и все связанные занятия из расписания?"):
                db.execute("DELETE FROM lessons WHERE id=?", (lid,))
                self.refresh()

# --- ВКЛАДКА 4: РАСПИСАНИЕ ---
class ScheduleTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        
        top_frame = ttk.LabelFrame(self, text="1. Выберите нагрузку", padding=10)
        top_frame.pack(fill='x', padx=10, pady=5)
        
        self.cb_lesson = ttk.Combobox(top_frame, state="readonly", width=80)
        self.cb_lesson.pack(side='left', fill='x', expand=True)
        
        mid_frame = ttk.LabelFrame(self, text="2. Настройка времени", padding=10)
        mid_frame.pack(fill='x', padx=10, pady=5)
        
        ttk.Label(mid_frame, text="День:").pack(side='left')
        self.cb_day = ttk.Combobox(mid_frame, values=["Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота"], state="readonly", width=12)
        self.cb_day.current(0)
        self.cb_day.pack(side='left', padx=5)
        
        ttk.Label(mid_frame, text="Периодичность:").pack(side='left', padx=(10,0))
        self.week_var = tk.StringVar(value="всегда")
        
        # ДОБАВЛЕН ПУНКТ "ВСЕГДА"
        ttk.Radiobutton(mid_frame, text="Всегда", variable=self.week_var, value="всегда").pack(side='left', padx=2)
        ttk.Radiobutton(mid_frame, text="Числитель", variable=self.week_var, value="числитель").pack(side='left', padx=2)
        ttk.Radiobutton(mid_frame, text="Знаменатель", variable=self.week_var, value="знаменатель").pack(side='left', padx=2)
        
        ttk.Label(mid_frame, text="Пара №:").pack(side='left', padx=(10,0))
        self.cb_pair = ttk.Combobox(mid_frame, values=[1, 2, 3, 4, 5, 6, 7], width=3, state="readonly")
        self.cb_pair.current(0)
        self.cb_pair.pack(side='left', padx=5)
        
        ttk.Button(mid_frame, text="⬇️ Записать", command=self.add_entry).pack(side='left', padx=20)
        
        self.tree = ttk.Treeview(self, columns=("id", "day", "pair", "week", "info"), show="headings")
        self.tree.heading("day", text="День")
        self.tree.heading("pair", text="Пара")
        self.tree.heading("week", text="Частота")
        self.tree.heading("info", text="Занятие")
        self.tree.column("id", width=0, stretch=False)
        self.tree.column("day", width=100)
        self.tree.column("pair", width=50)
        self.tree.column("week", width=100)
        self.tree.pack(fill='both', expand=True, padx=10, pady=10)
        
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Удалить из расписания", command=self.delete_entry)
        self.tree.bind("<Button-3>", lambda e: menu.post(e.x_root, e.y_root))

    def refresh(self):
        rows = db.fetch_all("""
            SELECT l.id, g.name, s.name, l.type, sem.name, l.hours
            FROM lessons l
            JOIN student_groups g ON l.group_id = g.id
            JOIN subjects s ON l.subject_id = s.id
            JOIN semesters sem ON l.semester_id = sem.id
        """)
        self.cb_lesson['values'] = [f"ID:{r[0]} | {r[1]} | {r[2]} ({r[3]}) | План: {r[5]}ч | {r[4]}" for r in rows]
        if rows and not self.cb_lesson.get(): self.cb_lesson.current(0)

        for i in self.tree.get_children(): self.tree.delete(i)
        sch_rows = db.fetch_all("""
            SELECT sch.id, sch.day, sch.pair, sch.week_type, g.name, s.name, l.type
            FROM schedule sch
            JOIN lessons l ON sch.lesson_id = l.id
            JOIN student_groups g ON l.group_id = g.id
            JOIN subjects s ON l.subject_id = s.id
            ORDER BY sch.day, sch.pair
        """)
        days = ["", "Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота"]
        for r in sch_rows:
            day_name = days[r[1]]
            info = f"{r[4]} - {r[5]} ({r[6]})"
            self.tree.insert("", "end", values=(r[0], day_name, r[2], r[3], info))

    def add_entry(self):
        try:
            lesson_str = self.cb_lesson.get()
            if not lesson_str: return
            lesson_id = int(lesson_str.split(" | ")[0].replace("ID:", ""))
            
            day_idx = self.cb_day.current() + 1
            pair = int(self.cb_pair.get())
            week = self.week_var.get()
            
            db.execute("INSERT INTO schedule (lesson_id, day, week_type, pair) VALUES (?,?,?,?)",
                       (lesson_id, day_idx, week, pair))
            self.refresh()
        except Exception as e:
            messagebox.showerror("Ошибка", str(e))

    def delete_entry(self):
        sel = self.tree.selection()
        if sel:
            eid = self.tree.item(sel[0])['values'][0]
            db.execute("DELETE FROM schedule WHERE id=?", (eid,))
            self.refresh()

# --- ВКЛАДКА 5: ОТЧЕТЫ ---
class ReportsTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        
        frame = ttk.Frame(self, padding=20)
        frame.pack(fill='both', expand=True)
        
        ttk.Label(frame, text="1. Проверка выполнения плана", style="Header.TLabel").pack(pady=10)
        ttk.Button(frame, text="🔍 Рассчитать нагрузку (учитывая праздники)", command=self.check_workload).pack(pady=5)
        
        ttk.Separator(frame, orient='horizontal').pack(fill='x', pady=20)
        
        ttk.Label(frame, text="2. Экспорт расписания в Excel", style="Header.TLabel").pack(pady=10)
        ttk.Label(frame, text="Выберите дату для определения недели (числитель/знаменатель):").pack()
        self.cal = Calendar(frame, selectmode='day', date_pattern='yyyy-mm-dd')
        self.cal.pack(pady=10)
        
        ttk.Button(frame, text="📥 Скачать расписание на эту неделю", command=self.generate_excel).pack(pady=10)

    def check_workload(self):
        # Алгоритм расчета нагрузки с учетом "всегда" и праздников
        sems = db.fetch_all("SELECT id, name, start_date, end_date FROM semesters")
        if not sems:
            messagebox.showinfo("Инфо", "Нет семестров")
            return
            
        sem = sems[-1] # Берем последний семестр
        sem_id = sem[0]
        try:
            s_date = datetime.datetime.strptime(sem[2], "%Y-%m-%d").date()
            e_date = datetime.datetime.strptime(sem[3], "%Y-%m-%d").date()
        except:
            messagebox.showerror("Ошибка", "Некорректные даты семестра")
            return

        # Получаем всю нагрузку этого семестра
        lessons = db.fetch_all("""
            SELECT l.id, s.name, l.type, l.hours, g.name
            FROM lessons l
            JOIN subjects s ON l.subject_id = s.id
            JOIN student_groups g ON l.group_id = g.id
            WHERE l.semester_id = ?
        """, (sem_id,))
        
        report_text = f"ОТЧЕТ ({sem[1]})\nПериод: {s_date} - {e_date}\n"
        report_text += "="*60 + "\n"
        
        for lid, sname, ltype, plan_hours, gname in lessons:
            # Получаем расписание для этой дисциплины
            sch_entries = db.fetch_all("SELECT day, week_type FROM schedule WHERE lesson_id=?", (lid,))

            # --- ДОБАВЛЕНО: предупреждение о незаполненном расписании ---
            if not sch_entries:
                report_text += (
                    f"⚠️ {sname} ({ltype}) [{gname}]\n"
                    f"    Расписание не заполнено — факт рассчитать невозможно.\n"
                    + "-" * 40 + "\n"
                )
                continue
            # -------------------------------------------------------------

            fact_hours = 0
            curr = s_date
            
            # Проходим по каждому дню семестра
            while curr <= e_date:
                # Если праздник - пропускаем день (пара пропадает)
                if is_holiday(curr):
                    curr += datetime.timedelta(days=1)
                    continue
                
                day_of_week = curr.weekday() + 1 # 1=Пн, 6=Сб
                curr_week_type = get_week_type(curr, s_date)
                
                # Проверяем, есть ли занятия в этот день
                for sch_day, sch_type in sch_entries:
                    if sch_day == day_of_week:
                        # Условие совпадения:
                        # 1. Расписание говорит "Всегда"
                        # 2. ИЛИ Тип недели совпадает (Числ/Знам)
                        if sch_type == 'всегда' or sch_type == curr_week_type:
                            fact_hours += 2 # Стандартная пара 2 часа
                            
                curr += datetime.timedelta(days=1)
            
            diff = plan_hours - fact_hours
            if fact_hours >= plan_hours:
                icon = "✅"
            elif diff <= 4:
                icon = "⚠️" # Почти выполнено
            else:
                icon = "❌" # Недобор
                
            report_text += f"{icon} {sname} ({ltype}) [{gname}]\n    План: {plan_hours} | Факт: {fact_hours} | Разница: {diff}\n"
            report_text += "-"*40 + "\n"

        # Показываем результат в новом окне
        top = tk.Toplevel(self)
        top.title("Отчет о нагрузке")
        text_area = tk.Text(top, width=80, height=30, font=("Consolas", 10))
        text_area.pack(padx=10, pady=10)
        text_area.insert("1.0", report_text)

    def generate_excel(self):
        date_str = self.cal.get_date()
        target_date = datetime.datetime.strptime(date_str, "%Y-%m-%d").date()
        
        sem = db.fetch_all("SELECT id, start_date FROM semesters WHERE ? BETWEEN start_date AND end_date LIMIT 1", 
                           (date_str,))
        
        if not sem:
            messagebox.showerror("Ошибка", "Выбранная дата не попадает ни в один семестр!")
            return

        sem_id = sem[0][0]
        sem_start = datetime.datetime.strptime(sem[0][1], "%Y-%m-%d").date()
        
        week_type = get_week_type(target_date, sem_start)
        
        # Получаем расписание: берем записи, которые совпадают с типом недели ИЛИ стоят "всегда"
        entries = db.fetch_all("""
            SELECT sch.day, sch.pair, g.name, s.name, l.type, sch.week_type
            FROM schedule sch
            JOIN lessons l ON sch.lesson_id = l.id
            JOIN student_groups g ON l.group_id = g.id
            JOIN subjects s ON l.subject_id = s.id
            WHERE l.semester_id = ? AND (sch.week_type = ? OR sch.week_type = 'всегда')
        """, (sem_id, week_type))
        
        wb = Workbook()
        ws = wb.active
        ws.title = f"Неделя {week_type}"
        
        # Стили
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                             top=Side(style='thin'), bottom=Side(style='thin'))
        header_fill = PatternFill("solid", fgColor="4a7a8c")
        font_head = Font(bold=True, color="FFFFFF")
        
        # Заголовки
        days = ["Время", "Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота"]
        for col, day in enumerate(days, 1):
            c = ws.cell(row=1, column=col, value=day)
            c.font = font_head
            c.fill = header_fill
            c.border = thin_border
            c.alignment = Alignment(horizontal='center')
            ws.column_dimensions[chr(64+col)].width = 25 if col > 1 else 15

        # Сетка времени
        pairs = ["08:30-10:00", "10:10-11:40", "12:00-13:30", "13:40-15:10", "15:20-16:50", "17:00-18:30", "18:40-20:10"]
        for i, p_time in enumerate(pairs, 1):
            c = ws.cell(row=i+1, column=1, value=f"{i} пара\n{p_time}")
            c.alignment = Alignment(wrap_text=True, horizontal='center', vertical='center')
            c.border = thin_border
            ws.row_dimensions[i+1].height = 40

        # Цвета типов
        colors = {
            'Лекция': "FFCCCB", # Красный
            'Практика': "ADD8E6", # Синий
            'Лаб.': "90EE90", # Зеленый
            'КСР': "E0FFFF", # Светло-голубой
            'Семинар': "FFFFE0" # Желтый
        }

        for item in entries:
            day, pair, group, subj, l_type, w_freq = item
            
            row = pair + 1
            col = day + 1
            
            # Если пара "Всегда", можно добавить пометку
            freq_mark = "" if w_freq == week_type else " (Еженед.)"
            
            cell_val = f"{subj}\n{l_type}\n{group}{freq_mark}"
            cell = ws.cell(row=row, column=col, value=cell_val)
            cell.alignment = Alignment(wrap_text=True, horizontal='center', vertical='center')
            cell.border = thin_border
            
            if l_type in colors:
                cell.fill = PatternFill("solid", fgColor=colors[l_type])

        fname = f"Расписание_{target_date}_{week_type}.xlsx"
        try:
            wb.save(fname)
            messagebox.showinfo("Успех", f"Файл сохранен:\n{fname}")
        except PermissionError:
            messagebox.showerror("Ошибка", "Закройте файл Excel, если он открыт!")

if __name__ == "__main__":
    app = App()
    app.mainloop()