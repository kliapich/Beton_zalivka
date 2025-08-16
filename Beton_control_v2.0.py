import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import sqlite3
from datetime import datetime
import os
from docxtpl import DocxTemplate
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment


class ConcreteDatabase:
    """Класс для работы с базой данных SQLite"""
    def __init__(self):
        # Инициализация соединения с базой данных
        self.conn = sqlite3.connect('concrete.db')
        self.create_tables()
    
    def create_tables(self):
        """Создание таблиц в базе данных, если они не существуют"""
        scripts = [
            # Таблица организаций
            """CREATE TABLE IF NOT EXISTS organizations (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE,  # Название организации (уникальное)
                contact TEXT,               # Контактное лицо
                phone TEXT)""",            # Телефон
            
            # Таблица объектов (принадлежат организациям)
            """CREATE TABLE IF NOT EXISTS objects (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                org_id INTEGER NOT NULL,   # ID организации-владельца
                name TEXT NOT NULL,         # Название объекта
                address TEXT,              # Адрес объекта
                FOREIGN KEY (org_id) REFERENCES organizations(id))""",
            
            # Таблица данных контроля бетона
            """CREATE TABLE IF NOT EXISTS constructions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                object_id INTEGER NOT NULL,    # ID объекта
                pour_date TEXT NOT NULL,        # Дата бетонирования
                element TEXT,                  # Конструктивный элемент
                concrete_class TEXT,            # Класс бетона
                frost_resistance TEXT,          # Морозостойкость
                water_resistance TEXT,          # Водонепроницаемость
                supplier TEXT,                  # Поставщик бетона
                concrete_passport TEXT,        # Номер паспорта бетона
                volume_concrete REAL,          # Объем бетона (м3)
                cubes_count INTEGER,           # Количество кубиков
                cones_count INTEGER,           # Количество конусов
                slump TEXT,                    # Осадка конуса
                temperature TEXT,              # Температура бетона
                temp_measurements INTEGER,     # Количество замеров температуры
                executor TEXT,                 # Исполнитель
                act_number TEXT,               # Номер акта
                request_number TEXT,           # Номер заявки
                FOREIGN KEY (object_id) REFERENCES objects(id))"""
        ]
        cursor = self.conn.cursor()
        for script in scripts:
            cursor.execute(script)
        self.conn.commit()


class ConcreteApp(tk.Tk):
    """Главный класс приложения"""
    def __init__(self):
        super().__init__()
        
        # Инициализация базы данных
        self.db = ConcreteDatabase()
        
        # Текущие выбранные ID (для отслеживания выбора в интерфейсе)
        self.current_org_id = None
        self.current_object_id = None
        
        # Словарь для хранения ссылок на кнопки
        self.buttons_dict = {}
        
        # Настройки размеров панелей
        self.left_panel_width = 180
        self.min_left_panel_width = 150
        self.max_left_panel_width = 350
        
        # Настройки панели объектов
        self.object_panel_height = 200
        self.object_panel_min_height = 100
        self.object_panel_max_height = 400
        
        # Флаги для изменения размеров панелей
        self.resizing_panel = False
        self.resizing_object_panel = False
        
        # Настройка основного окна
        self.title("Учет бетонных работ (prototipe by Kliapich v2.0)")
        self.geometry("1500x600")
        
        # Создание элементов интерфейса
        self.create_widgets()
        
        # Загрузка начальных данных
        self.load_organizations()
        self.update_buttons_state()

    def create_widgets(self):
        """Создание всех элементов интерфейса"""
        # Главные фреймы приложения
        self.create_main_frames()
        
        # Панель кнопок управления
        self.create_buttons_panel()
        
        # Таблица организаций
        self.create_organizations_table()
        
        # Таблица объектов
        self.create_objects_table()
        
        # Таблица контроля бетона с фильтрами
        self.create_constructions_table()
        
        # Настройка обработчиков событий
        self.bind_events()

    def create_main_frames(self):
        """Создание основных разделов интерфейса"""
        # Левая панель (для организаций и кнопок)
        self.left_panel = ttk.Frame(self, width=self.left_panel_width)
        self.left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=0, pady=5)
        self.left_panel.pack_propagate(False)
        
        # Разделитель для изменения ширины левой панели
        self.panel_splitter = ttk.Separator(self, orient=tk.VERTICAL)
        self.panel_splitter.pack(side=tk.LEFT, fill=tk.Y, padx=2)
        
        # Правая панель (основное содержимое)
        right_panel = ttk.Frame(self)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Контейнер для панели объектов
        object_frame_container = ttk.Frame(right_panel)
        object_frame_container.pack(fill=tk.X, pady=(0, 5))
        
        # Панель объектов с возможностью изменения высоты
        self.object_frame = ttk.LabelFrame(object_frame_container, text="Объекты", padding=10)
        self.object_frame.pack(fill=tk.X)
        
        # Разделитель для изменения высоты панели объектов
        self.object_panel_splitter = ttk.Separator(object_frame_container, orient=tk.HORIZONTAL)
        self.object_panel_splitter.pack(fill=tk.X, pady=2)
        
        # Панель контроля бетона
        construction_frame = ttk.LabelFrame(right_panel, text="Контроль", padding=10)
        construction_frame.pack(fill=tk.BOTH, expand=True)

    def create_buttons_panel(self):
        """Создание панели с кнопками управления"""
        btn_frame = ttk.LabelFrame(self.left_panel, text="Действия", padding=5)
        btn_frame.pack(fill=tk.X, pady=5)

        # Список кнопок с привязкой команд
        buttons = [
            ("+ Организацию", self.add_organization),
            ("- Организацию", self.delete_organization),
            ("Ред. Организацию", self.edit_organization),
            ("+ Объект", self.add_object),
            ("- Объект", self.delete_object),
            ("Ред. Объект", self.edit_object),
            ("+ Контроль", self.add_construction),
            ("- Контроль", self.delete_construction),
            ("Ред. Контроль", self.edit_construction),
            ("Обновить", self.refresh_data),
            ("Создать заявку", self.create_request),
            ("Создать акт", self.create_act),
            ("Шаблон для импорта", self.generate_import_template),
            ("Импорт из Excel", self.import_from_excel),
            ("Экспорт в Excel", self.export_to_excel)
        ]

        # Создание и упаковка кнопок
        for text, cmd in buttons:
            btn = ttk.Button(btn_frame, text=text, command=cmd)
            btn.pack(fill=tk.X, pady=2)
            self.buttons_dict[text] = btn  # Сохраняем ссылки на кнопки

    # ... (остальные методы класса с аналогичными комментариями)

    def load_organizations(self):
        """Загрузка списка организаций из базы данных"""
        cursor = self.db.conn.cursor()
        cursor.execute("SELECT id, name FROM organizations")
        self.org_tree.delete(*self.org_tree.get_children())  # Очистка текущего списка
        
        # Заполнение Treeview данными из БД
        for row in cursor.fetchall():
            self.org_tree.insert("", tk.END, values=(row[1],), iid=row[0]

    def on_org_select(self, event=None):
        """Обработчик выбора организации"""
        selected = self.org_tree.selection()
        if selected:
            self.current_org_id = int(selected[0])
            self.load_objects()  # Загружаем объекты выбранной организации
        else:
            self.current_org_id = None
        
        self.current_object_id = None
        self.update_buttons_state()  # Обновляем состояние кнопок

    def add_organization(self):
        """Добавление новой организации"""
        dialog = tk.Toplevel(self)
        dialog.title("Добавить организацию")
        
        # Поля для ввода данных
        fields = [
            ("Название:", "name"),
            ("Контакт:", "contact"),
            ("Телефон:", "phone")
        ]
        
        entries = {}
        for i, (label, name) in enumerate(fields):
            ttk.Label(dialog, text=label).grid(row=i, column=0, padx=5, pady=5, sticky='e')
            entry = ttk.Entry(dialog, width=30)
            entry.grid(row=i, column=1, padx=5, pady=5, sticky='w')
            entries[name] = entry
        
        def save():
            """Сохранение данных в БД"""
            try:
                self.db.conn.execute(
                    "INSERT INTO organizations (name, contact, phone) VALUES (?, ?, ?)",
                    (entries['name'].get(), entries['contact'].get(), entries['phone'].get())
                )
                self.db.conn.commit()
                self.refresh_data()  # Обновляем данные в интерфейсе
                dialog.destroy()
            except sqlite3.IntegrityError:
                messagebox.showerror("Ошибка", "Организация с таким названием уже существует")
        
        ttk.Button(dialog, text="Сохранить", command=save).grid(row=len(fields), columnspan=2, pady=10)

    # ... (аналогичные комментарии для остальных методов)

    def generate_document(self, constr_id, template_name, doc_type):
        """Генерация документа (акта или заявки) на основе шаблона"""
        try:
            # Проверка существования шаблона
            if not os.path.exists(template_name):
                messagebox.showerror("Ошибка", f"Шаблон {template_name} не найден")
                return
            
            # Получение данных из БД
            cursor = self.db.conn.cursor()
            cursor.execute("""
                SELECT 
                    c.pour_date, c.element, c.concrete_class, c.frost_resistance, c.water_resistance,  
                    c.supplier, c.concrete_passport, c.volume_concrete, c.cubes_count, c.act_number, c.request_number,
                    o.name as object_name, o.address,
                    org.name as org_name, org.contact, org.phone
                FROM constructions c
                JOIN objects o ON c.object_id = o.id
                JOIN organizations org ON o.org_id = org.id
                WHERE c.id = ?
            """, (constr_id,))

            # Подготовка данных для шаблона
            columns = [col[0] for col in cursor.description]
            row = cursor.fetchone()
            if not row:
                messagebox.showerror("Ошибка", "Контроль не найден")
                return
            
            # Формирование контекста для заполнения шаблона
            construction_data = dict(zip(columns, row))
            context = {
                'doc_type': doc_type,
                'current_date': datetime.now().strftime("%d.%m.%Y"),
                'construction': {
                    'object': construction_data.get('object_name', '') or '',
                    # ... другие поля
                },
                'organization': {
                    'name': construction_data.get('org_name', '') or '',
                    # ... другие поля
                }
            }
            
            # Генерация имени файла
            object_name = construction_data.get('object_name', 'объект').replace(' ', '_')
            safe_filename = f"{doc_type}_{object_name[:30]}_{file_date}.docx"

            # Диалог сохранения файла
            filepath = filedialog.asksaveasfilename(
                defaultextension=".docx",
                filetypes=[("Документ Word", "*.docx")],
                initialfile=safe_filename,
                title=f"Сохранить {doc_type.lower()}"
            )
        
            if filepath:
                # Заполнение и сохранение шаблона
                doc = DocxTemplate(template_name)
                doc.render(context)
                doc.save(filepath)
                messagebox.showinfo("Готово", f"{doc_type} сохранен:\n{os.path.basename(filepath)}")
        
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при создании документа:\n{str(e)}")

    def update_buttons_state(self):
        """Обновление состояния кнопок в зависимости от текущего выбора"""
        # Кнопки объектов доступны только при выбранной организации
        states = {
            "+ Объект": 'normal' if self.current_org_id else 'disabled',
            "- Объект": 'normal' if self.current_org_id else 'disabled',
            "Ред. Объект": 'normal' if self.current_org_id else 'disabled',
            # Кнопки контроля доступны только при выбранном объекте
            "+ Контроль": 'normal' if self.current_object_id else 'disabled',
            "- Контроль": 'normal' if self.current_object_id else 'disabled',
            "Ред. Контроль": 'normal' if self.current_object_id else 'disabled'
        }
        
        # Кнопки организаций доступны при выбранной организации
        org_selected = bool(self.org_tree.selection())
        self.buttons_dict["- Организацию"]['state'] = 'normal' if org_selected else 'disabled'
        self.buttons_dict["Ред. Организацию"]['state'] = 'normal' if org_selected else 'disabled'
        
        # Применение состояний к кнопкам
        for btn_text, state in states.items():
            if btn_text in self.buttons_dict:
                self.buttons_dict[btn_text]['state'] = state


if __name__ == "__main__":
    app = ConcreteApp()
    app.mainloop()