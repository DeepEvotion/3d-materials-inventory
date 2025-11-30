"""
Система учёта расходных материалов на складе для 3D принтеров
Code Crusaders
Дата: 2025
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os


class Material:
    """Класс для представления расходного материала"""
    
    def __init__(self, material_type, coil_size, section, color, storage_conditions, status, remaining):
        self.date = datetime.now().strftime('%d.%m.%Y')
        self.material_type = material_type
        self.coil_size = coil_size
        self.section = section
        self.color = color
        self.storage_conditions = storage_conditions
        self.status = status
        self.remaining = remaining
    
    def to_dict(self):
        """Преобразование объекта в словарь"""
        return {
            'Дата': self.date,
            'Вид материала': self.material_type,
            'Размер катушки, вес кг': self.coil_size,
            'Сечение': self.section,
            'Цвет': self.color,
            'Условия хранения': self.storage_conditions,
            'Статус': self.status,
            'Остаток': self.remaining
        }


class MaterialInventoryApp:
    """Главное приложение для учёта материалов"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("Code Crusaders - Система учёта материалов для 3D принтеров")
        
        # Цветовая схема Code Crusaders - единый синий тон
        self.colors = {
            'primary': '#2E3192',      # Глубокий синий
            'primary_light': '#4A4FB8', # Светлый синий
            'primary_dark': '#1F2266',  # Тёмный синий
            'accent': '#5865F2',       # Акцентный синий
            'bg_dark': '#1A1A2E',      # Тёмный фон
            'bg_light': '#F0F2F5',     # Светлый фон
            'text_dark': '#2D3436',    # Тёмный текст
            'text_light': '#FFFFFF',   # Белый текст
            'card_bg': '#FFFFFF',      # Фон карточек
            'border': '#D1D5DB',       # Границы
            'hover': '#3D42A8'         # Цвет при наведении
        }
        
        # Настройка фона окна
        self.root.configure(bg=self.colors['bg_light'])
        
        # Минимальный размер окна
        self.root.minsize(1200, 700)
        
        # Центрирование окна
        self.root.update_idletasks()
        width = 1500
        height = 850
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
        
        # Путь к файлу Excel
        self.excel_file = "materials_inventory.xlsx"
        
        # Настройка стилей
        self.setup_styles()
        
        # Инициализация Excel файла
        self.init_excel()
        
        # Создание интерфейса
        self.create_widgets()
        
        # Загрузка данных
        self.load_data()
    
    def setup_styles(self):
        """Настройка стилей ttk"""
        style = ttk.Style()
        style.theme_use('clam')
        
        # Стиль для фреймов
        style.configure('Card.TFrame', background=self.colors['card_bg'], relief='flat')
        style.configure('Header.TFrame', background=self.colors['primary'])
        style.configure('Main.TFrame', background=self.colors['bg_light'])
        
        # Стиль для меток
        style.configure('Title.TLabel', 
                       background=self.colors['primary'],
                       foreground=self.colors['text_light'],
                       font=('Segoe UI', 24, 'bold'))
        style.configure('Subtitle.TLabel',
                       background=self.colors['primary'],
                       foreground=self.colors['text_light'],
                       font=('Segoe UI', 11))
        style.configure('CardTitle.TLabel',
                       background=self.colors['card_bg'],
                       foreground=self.colors['primary'],
                       font=('Segoe UI', 12, 'bold'))
        style.configure('Label.TLabel',
                       background=self.colors['card_bg'],
                       foreground=self.colors['text_dark'],
                       font=('Segoe UI', 10))
        
        # Стиль для кнопок - все в синем тоне
        style.configure('Primary.TButton',
                       background=self.colors['primary'],
                       foreground=self.colors['text_light'],
                       font=('Segoe UI', 10, 'bold'),
                       borderwidth=0,
                       focuscolor='none',
                       padding=(20, 10))
        style.map('Primary.TButton',
                 background=[('active', self.colors['hover'])])
        
        style.configure('Secondary.TButton',
                       background=self.colors['primary_light'],
                       foreground=self.colors['text_light'],
                       font=('Segoe UI', 10, 'bold'),
                       borderwidth=0,
                       focuscolor='none',
                       padding=(15, 8))
        style.map('Secondary.TButton',
                 background=[('active', self.colors['hover'])])
        
        style.configure('Light.TButton',
                       background=self.colors['accent'],
                       foreground=self.colors['text_light'],
                       font=('Segoe UI', 10, 'bold'),
                       borderwidth=0,
                       focuscolor='none',
                       padding=(15, 8))
        style.map('Light.TButton',
                 background=[('active', self.colors['primary_light'])])
        
        # Стиль для Combobox
        style.configure('TCombobox',
                       fieldbackground=self.colors['card_bg'],
                       background=self.colors['card_bg'],
                       foreground=self.colors['text_dark'],
                       arrowcolor=self.colors['primary'],
                       borderwidth=1,
                       relief='solid')
        
        # Стиль для Entry
        style.configure('TEntry',
                       fieldbackground=self.colors['card_bg'],
                       foreground=self.colors['text_dark'],
                       borderwidth=1,
                       relief='solid')
        
        # Стиль для Treeview
        style.configure('Treeview',
                       background=self.colors['card_bg'],
                       foreground=self.colors['text_dark'],
                       fieldbackground=self.colors['card_bg'],
                       font=('Segoe UI', 9),
                       rowheight=30)
        style.configure('Treeview.Heading',
                       background=self.colors['primary'],
                       foreground=self.colors['text_light'],
                       font=('Segoe UI', 10, 'bold'),
                       relief='flat')
        style.map('Treeview.Heading',
                 background=[('active', self.colors['hover'])])
        style.map('Treeview',
                 background=[('selected', self.colors['primary_light'])],
                 foreground=[('selected', self.colors['text_light'])])
    
    def init_excel(self):
        """Инициализация Excel файла"""
        if not os.path.exists(self.excel_file):
            wb = Workbook()
            ws = wb.active
            ws.title = "Материалы"
            
            # Заголовки
            headers = ['Дата', 'Вид материала', 'Размер катушки, вес кг', 'Сечение', 
                      'Цвет', 'Условия хранения', 'Статус', 'Остаток']
            
            # Стилизация заголовков в стиле Code Crusaders
            header_font = Font(bold=True, size=12, color="FFFFFF")
            header_fill = PatternFill(start_color="2E3192", end_color="2E3192", fill_type="solid")
            border = Border(
                left=Side(style='thin', color='E0E0E0'),
                right=Side(style='thin', color='E0E0E0'),
                top=Side(style='thin', color='E0E0E0'),
                bottom=Side(style='thin', color='E0E0E0')
            )
            
            for col_num, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col_num)
                cell.value = header
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.border = border
            
            # Установка высоты строки заголовка
            ws.row_dimensions[1].height = 30
            
            # Установка ширины колонок
            ws.column_dimensions['A'].width = 13
            ws.column_dimensions['B'].width = 16
            ws.column_dimensions['C'].width = 24
            ws.column_dimensions['D'].width = 13
            ws.column_dimensions['E'].width = 16
            ws.column_dimensions['F'].width = 38
            ws.column_dimensions['G'].width = 16
            ws.column_dimensions['H'].width = 13
            
            wb.save(self.excel_file)
            wb.close()
    
    def create_widgets(self):
        """Создание элементов интерфейса"""
        
        # Основной контейнер
        main_frame = ttk.Frame(self.root, style='Main.TFrame', padding="0")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Шапка с брендингом Code Crusaders
        header_frame = ttk.Frame(main_frame, style='Header.TFrame', padding="20")
        header_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 20))
        
        # Логотип и название
        title_label = ttk.Label(header_frame, 
                               text="⚡ CODE CRUSADERS", 
                               style='Title.TLabel')
        title_label.pack(side=tk.TOP)
        
        subtitle_label = ttk.Label(header_frame,
                                   text="Система учёта расходных материалов для 3D принтеров",
                                   style='Subtitle.TLabel')
        subtitle_label.pack(side=tk.TOP, pady=(5, 0))
        
        # Фрейм для добавления материала (карточка)
        add_card = tk.Frame(main_frame, bg=self.colors['card_bg'], relief='flat', bd=0)
        add_card.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=15, pady=10)
        
        # Заголовок карточки
        add_title_frame = tk.Frame(add_card, bg=self.colors['primary'], height=50)
        add_title_frame.pack(fill=tk.X, pady=(0, 15))
        add_title_label = tk.Label(add_title_frame, 
                                   text="➕ Добавить материал",
                                   bg=self.colors['primary'],
                                   fg=self.colors['text_light'],
                                   font=('Segoe UI', 13, 'bold'),
                                   pady=12)
        add_title_label.pack()
        
        # Контейнер для полей
        add_content = tk.Frame(add_card, bg=self.colors['card_bg'], padx=20, pady=10)
        add_content.pack(fill=tk.BOTH, expand=True)
        
        # Поля ввода с улучшенным дизайном
        fields = [
            ("Вид материала:", 'material_type_var', 'combo', ['ABS', 'PLA', 'PETG', 'NYLON', 'TPU', 'PC']),
            ("Размер катушки:", 'coil_size_var', 'combo', ['750 г (1 кг), катушка Ø 100 мм', '1 кг', '2 кг', '5 кг']),
            ("Сечение:", 'section_var', 'combo', ['1.75 мм', '1.75-3 мм', '2.85 мм', '3 мм']),
            ("Цвет:", 'color_var', 'combo', ['чёрный', 'белый', 'прозрачный', 'красный', 'синий', 'зелёный', 'жёлтый', 'оранжевый', 'серый']),
            ("Условия хранения:", 'storage_var', 'entry', None),
            ("Статус:", 'status_var', 'combo', ['Добавлен', 'Используется', 'Израсходован']),
            ("Остаток (кг):", 'remaining_var', 'entry', None)
        ]
        
        for idx, (label_text, var_name, field_type, values) in enumerate(fields):
            # Метка
            label = tk.Label(add_content, 
                           text=label_text,
                           bg=self.colors['card_bg'],
                           fg=self.colors['text_dark'],
                           font=('Segoe UI', 10, 'bold'),
                           anchor='w')
            label.grid(row=idx, column=0, sticky=tk.W, pady=8, padx=(0, 10))
            
            # Поле ввода
            setattr(self, var_name, tk.StringVar())
            var = getattr(self, var_name)
            
            if field_type == 'combo':
                widget = ttk.Combobox(add_content, textvariable=var, values=values, 
                                     width=28, font=('Segoe UI', 10))
                setattr(self, var_name.replace('_var', '_combo'), widget)
            else:
                widget = ttk.Entry(add_content, textvariable=var, width=30, 
                                  font=('Segoe UI', 10))
                setattr(self, var_name.replace('_var', '_entry'), widget)
            
            widget.grid(row=idx, column=1, sticky=(tk.W, tk.E), pady=8)
        
        # Кнопки
        button_frame = tk.Frame(add_content, bg=self.colors['card_bg'])
        button_frame.grid(row=len(fields), column=0, columnspan=2, pady=20)
        
        add_btn = ttk.Button(button_frame, text="✓ Добавить материал", 
                            command=self.add_material, style='Primary.TButton')
        add_btn.pack(side=tk.LEFT, padx=5)
        
        clear_btn = ttk.Button(button_frame, text="✗ Очистить поля", 
                              command=self.clear_fields, style='Light.TButton')
        clear_btn.pack(side=tk.LEFT, padx=5)
        
        # Правая панель (карточка)
        right_card = tk.Frame(main_frame, bg=self.colors['card_bg'], relief='flat', bd=0)
        right_card.grid(row=1, column=1, sticky=(tk.W, tk.E, tk.N, tk.S), padx=15, pady=10)
        
        # Фрейм фильтров
        filter_card = tk.Frame(right_card, bg=self.colors['card_bg'])
        filter_card.pack(fill=tk.X, pady=(0, 15))
        
        # Заголовок фильтров
        filter_title_frame = tk.Frame(filter_card, bg=self.colors['primary_light'], height=45)
        filter_title_frame.pack(fill=tk.X)
        filter_title_label = tk.Label(filter_title_frame,
                                      text="🔍 Фильтры",
                                      bg=self.colors['primary_light'],
                                      fg=self.colors['text_light'],
                                      font=('Segoe UI', 12, 'bold'),
                                      pady=10)
        filter_title_label.pack()
        
        # Контейнер фильтров
        filter_content = tk.Frame(filter_card, bg=self.colors['card_bg'], padx=15, pady=15)
        filter_content.pack(fill=tk.X)
        
        # Фильтры в две строки
        filter_row1 = tk.Frame(filter_content, bg=self.colors['card_bg'])
        filter_row1.pack(fill=tk.X, pady=5)
        
        tk.Label(filter_row1, text="Вид материала:", bg=self.colors['card_bg'],
                fg=self.colors['text_dark'], font=('Segoe UI', 9, 'bold')).pack(side=tk.LEFT, padx=(0, 5))
        self.filter_material_var = tk.StringVar(value="Все")
        ttk.Combobox(filter_row1, textvariable=self.filter_material_var,
                    values=['Все', 'ABS', 'PLA', 'PETG', 'NYLON', 'TPU', 'PC'], 
                    width=13, font=('Segoe UI', 9)).pack(side=tk.LEFT, padx=5)
        
        tk.Label(filter_row1, text="Цвет:", bg=self.colors['card_bg'],
                fg=self.colors['text_dark'], font=('Segoe UI', 9, 'bold')).pack(side=tk.LEFT, padx=(15, 5))
        self.filter_color_var = tk.StringVar(value="Все")
        ttk.Combobox(filter_row1, textvariable=self.filter_color_var,
                    values=['Все', 'чёрный', 'белый', 'прозрачный', 'красный', 'синий', 
                           'зелёный', 'жёлтый', 'оранжевый', 'серый'], 
                    width=13, font=('Segoe UI', 9)).pack(side=tk.LEFT, padx=5)
        
        filter_row2 = tk.Frame(filter_content, bg=self.colors['card_bg'])
        filter_row2.pack(fill=tk.X, pady=5)
        
        tk.Label(filter_row2, text="Статус:", bg=self.colors['card_bg'],
                fg=self.colors['text_dark'], font=('Segoe UI', 9, 'bold')).pack(side=tk.LEFT, padx=(0, 5))
        self.filter_status_var = tk.StringVar(value="Все")
        ttk.Combobox(filter_row2, textvariable=self.filter_status_var,
                    values=['Все', 'Добавлен', 'Используется', 'Израсходован'], 
                    width=13, font=('Segoe UI', 9)).pack(side=tk.LEFT, padx=5)
        
        tk.Label(filter_row2, text="Сечение:", bg=self.colors['card_bg'],
                fg=self.colors['text_dark'], font=('Segoe UI', 9, 'bold')).pack(side=tk.LEFT, padx=(15, 5))
        self.filter_section_var = tk.StringVar(value="Все")
        ttk.Combobox(filter_row2, textvariable=self.filter_section_var,
                    values=['Все', '1.75 мм', '1.75-3 мм', '2.85 мм', '3 мм'], 
                    width=13, font=('Segoe UI', 9)).pack(side=tk.LEFT, padx=5)
        
        # Кнопки фильтров
        filter_buttons = tk.Frame(filter_content, bg=self.colors['card_bg'])
        filter_buttons.pack(fill=tk.X, pady=(10, 0))
        
        ttk.Button(filter_buttons, text="🔍 Применить", 
                  command=self.apply_filter, style='Primary.TButton').pack(side=tk.LEFT, padx=5)
        ttk.Button(filter_buttons, text="↻ Сбросить", 
                  command=self.reset_filter, style='Secondary.TButton').pack(side=tk.LEFT, padx=5)
        
        # Таблица материалов
        table_card = tk.Frame(right_card, bg=self.colors['card_bg'])
        table_card.pack(fill=tk.BOTH, expand=True)
        
        # Заголовок таблицы
        table_title_frame = tk.Frame(table_card, bg=self.colors['primary'], height=45)
        table_title_frame.pack(fill=tk.X, side=tk.TOP)
        table_title_label = tk.Label(table_title_frame,
                                     text="📋 Список материалов",
                                     bg=self.colors['primary'],
                                     fg=self.colors['text_light'],
                                     font=('Segoe UI', 12, 'bold'),
                                     pady=10)
        table_title_label.pack()
        
        # Подсказка о множественном выделении
        hint_frame = tk.Frame(table_card, bg=self.colors['bg_light'], padx=15, pady=8)
        hint_frame.pack(fill=tk.X, side=tk.TOP)
        hint_label = tk.Label(hint_frame,
                             text="💡 Совет: Ctrl+Click для выбора нескольких | Shift+Click для диапазона",
                             bg=self.colors['bg_light'],
                             fg=self.colors['primary'],
                             font=('Segoe UI', 9, 'italic'))
        hint_label.pack(side=tk.LEFT)
        
        # Кнопки управления ВНИЗУ (чтобы были всегда видны)
        control_frame = tk.Frame(table_card, bg=self.colors['card_bg'], padx=15, pady=10)
        control_frame.pack(fill=tk.X, side=tk.BOTTOM)
        
        ttk.Button(control_frame, text="↻ Обновить", 
                  command=self.load_data, style='Secondary.TButton').pack(side=tk.LEFT, padx=5)
        ttk.Button(control_frame, text="✏️ Редактировать", 
                  command=self.edit_selected, style='Primary.TButton').pack(side=tk.LEFT, padx=5)
        ttk.Button(control_frame, text="✎ Изменить остаток", 
                  command=self.update_remaining, style='Primary.TButton').pack(side=tk.LEFT, padx=5)
        ttk.Button(control_frame, text="🗑 Удалить", 
                  command=self.delete_selected, style='Light.TButton').pack(side=tk.LEFT, padx=5)
        ttk.Button(control_frame, text="📊 Открыть Excel", 
                  command=self.open_excel, style='Secondary.TButton').pack(side=tk.LEFT, padx=5)
        
        # Контейнер таблицы (между заголовком и кнопками)
        table_content = tk.Frame(table_card, bg=self.colors['card_bg'])
        table_content.pack(fill=tk.BOTH, expand=True, side=tk.TOP, padx=15, pady=10)
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(table_content)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Treeview с множественным выделением
        columns = ('Дата', 'Вид материала', 'Размер катушки', 'Сечение', 'Цвет', 
                  'Условия хранения', 'Статус', 'Остаток')
        
        self.tree = ttk.Treeview(table_content, columns=columns, show='headings', 
                                yscrollcommand=scrollbar.set, height=15,
                                selectmode='extended')  # Множественное выделение
        
        scrollbar.config(command=self.tree.yview)
        
        # Настройка колонок
        self.tree.heading('Дата', text='Дата')
        self.tree.heading('Вид материала', text='Вид материала')
        self.tree.heading('Размер катушки', text='Размер катушки')
        self.tree.heading('Сечение', text='Сечение')
        self.tree.heading('Цвет', text='Цвет')
        self.tree.heading('Условия хранения', text='Условия хранения')
        self.tree.heading('Статус', text='Статус')
        self.tree.heading('Остаток', text='Остаток')
        
        self.tree.column('Дата', width=85)
        self.tree.column('Вид материала', width=110)
        self.tree.column('Размер катушки', width=160)
        self.tree.column('Сечение', width=85)
        self.tree.column('Цвет', width=100)
        self.tree.column('Условия хранения', width=260)
        self.tree.column('Статус', width=110)
        self.tree.column('Остаток', width=85)
        
        self.tree.pack(fill=tk.BOTH, expand=True)
        
        # Настройка весов для адаптивности
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        
        # Главный фрейм
        main_frame.columnconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=3)
        main_frame.rowconfigure(0, weight=0)  # Заголовок фиксированный
        main_frame.rowconfigure(1, weight=1)  # Контент растягивается
        
        # Левая карточка (добавление)
        add_content.columnconfigure(1, weight=1)
        
        # Правая карточка (таблица)
        table_content.columnconfigure(0, weight=1)
        table_content.rowconfigure(0, weight=1)

    def add_material(self):
        """Добавление нового материала"""
        # Валидация
        if not self.material_type_var.get():
            messagebox.showerror("Ошибка", "Выберите вид материала!")
            return
        
        if not self.coil_size_var.get():
            messagebox.showerror("Ошибка", "Укажите размер катушки!")
            return
        
        if not self.section_var.get():
            messagebox.showerror("Ошибка", "Укажите сечение!")
            return
        
        if not self.color_var.get():
            messagebox.showerror("Ошибка", "Укажите цвет!")
            return
        
        if not self.status_var.get():
            messagebox.showerror("Ошибка", "Укажите статус!")
            return
        
        try:
            remaining = float(self.remaining_var.get().replace(',', '.'))
            if remaining < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Ошибка", "Остаток должен быть положительным числом!")
            return
        
        # Создание объекта материала
        material = Material(
            self.material_type_var.get(),
            self.coil_size_var.get(),
            self.section_var.get(),
            self.color_var.get(),
            self.storage_var.get(),
            self.status_var.get(),
            self.remaining_var.get()
        )
        
        # Сохранение в Excel
        try:
            wb = openpyxl.load_workbook(self.excel_file)
            ws = wb.active
            
            data = material.to_dict()
            row_data = [data['Дата'], data['Вид материала'], data['Размер катушки, вес кг'],
                       data['Сечение'], data['Цвет'], data['Условия хранения'], 
                       data['Статус'], data['Остаток']]
            
            ws.append(row_data)
            
            # Стилизация новой строки
            row_num = ws.max_row
            for col_num in range(1, 9):
                cell = ws.cell(row=row_num, column=col_num)
                cell.alignment = Alignment(horizontal='left', vertical='center')
            
            wb.save(self.excel_file)
            wb.close()
            
            messagebox.showinfo("Успех", "Материал успешно добавлен!")
            self.clear_fields()
            self.load_data()
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить данные: {str(e)}")
    
    def clear_fields(self):
        """Очистка полей ввода"""
        self.material_type_var.set('')
        self.coil_size_var.set('')
        self.section_var.set('')
        self.color_var.set('')
        self.storage_var.set('')
        self.status_var.set('')
        self.remaining_var.set('')
    
    def load_data(self):
        """Загрузка данных из Excel"""
        # Очистка таблицы
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        try:
            wb = openpyxl.load_workbook(self.excel_file)
            ws = wb.active
            
            # Загрузка данных (пропускаем заголовок)
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0]:  # Проверка что строка не пустая
                    self.tree.insert('', tk.END, values=row)
            
            wb.close()
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось загрузить данные: {str(e)}")
    
    def apply_filter(self):
        """Применение фильтров"""
        # Очистка таблицы
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        try:
            wb = openpyxl.load_workbook(self.excel_file)
            ws = wb.active
            
            # Получение значений фильтров
            filter_material = self.filter_material_var.get()
            filter_color = self.filter_color_var.get()
            filter_status = self.filter_status_var.get()
            filter_section = self.filter_section_var.get()
            
            # Загрузка и фильтрация данных
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row[0]:  # Пропуск пустых строк
                    continue
                
                # Применение фильтров
                if filter_material != "Все" and row[1] != filter_material:
                    continue
                if filter_color != "Все" and row[4] != filter_color:
                    continue
                if filter_status != "Все" and row[6] != filter_status:
                    continue
                if filter_section != "Все" and row[3] != filter_section:
                    continue
                
                self.tree.insert('', tk.END, values=row)
            
            wb.close()
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось применить фильтр: {str(e)}")
    
    def reset_filter(self):
        """Сброс фильтров"""
        self.filter_material_var.set("Все")
        self.filter_color_var.set("Все")
        self.filter_status_var.set("Все")
        self.filter_section_var.set("Все")
        self.load_data()
    
    def delete_selected(self):
        """Удаление выбранной записи"""
        selected_item = self.tree.selection()
        
        if not selected_item:
            messagebox.showwarning("Предупреждение", "Выберите запись для удаления!")
            return
        
        # Подтверждение удаления
        if not messagebox.askyesno("Подтверждение", "Вы уверены, что хотите удалить выбранную запись?"):
            return
        
        try:
            # Получение данных выбранной строки
            item_values = self.tree.item(selected_item[0])['values']
            
            wb = openpyxl.load_workbook(self.excel_file)
            ws = wb.active
            
            # Поиск и удаление строки - используем первые 3 колонки для идентификации
            date_to_find = str(item_values[0])
            material_to_find = str(item_values[1])
            size_to_find = str(item_values[2])
            
            row_to_delete = None
            for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
                if (str(row[0]) == date_to_find and 
                    str(row[1]) == material_to_find and 
                    str(row[2]) == size_to_find):
                    row_to_delete = row_num
                    break
            
            # Удаляем найденные строки
            rows_to_delete = []
            for item in selected_item:
                item_values = self.tree.item(item)['values']
                date_to_find = str(item_values[0])
                material_to_find = str(item_values[1])
                size_to_find = str(item_values[2])
                
                for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
                    if (str(row[0]) == date_to_find and 
                        str(row[1]) == material_to_find and 
                        str(row[2]) == size_to_find):
                        if row_num not in rows_to_delete:
                            rows_to_delete.append(row_num)
                        break
            
            # Удаляем с конца
            for row_num in sorted(rows_to_delete, reverse=True):
                ws.delete_rows(row_num)
            
            wb.save(self.excel_file)
            wb.close()
            messagebox.showinfo("Успех", f"Удалено записей: {len(rows_to_delete)}")
            self.load_data()
            
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось удалить записи: {str(e)}")
    
    def edit_selected(self):
        """Редактирование выбранной записи"""
        selected_items = self.tree.selection()
        
        if not selected_items:
            messagebox.showwarning("Предупреждение", "Выберите запись для редактирования!")
            return
        
        if len(selected_items) > 1:
            messagebox.showwarning("Предупреждение", "Выберите только одну запись для редактирования!")
            return
        
        # Получаем данные выбранной записи
        item_values = self.tree.item(selected_items[0])['values']
        
        # Диалоговое окно редактирования
        dialog = tk.Toplevel(self.root)
        dialog.title("Code Crusaders - Редактировать запись")
        dialog.geometry("500x650")
        dialog.configure(bg=self.colors['bg_light'])
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Заголовок
        header = tk.Frame(dialog, bg=self.colors['primary'], height=60)
        header.pack(fill=tk.X)
        tk.Label(header, text="✏️ Редактировать материал",
                bg=self.colors['primary'], fg=self.colors['text_light'],
                font=('Segoe UI', 14, 'bold')).pack(pady=15)
        
        # Контент
        content = tk.Frame(dialog, bg=self.colors['card_bg'], padx=30, pady=20)
        content.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # Поля редактирования
        fields_data = [
            ("Вид материала:", item_values[1], 'combo', ['ABS', 'PLA', 'PETG', 'NYLON', 'TPU', 'PC']),
            ("Размер катушки:", item_values[2], 'combo', ['750 г (1 кг), катушка Ø 100 мм', '1 кг', '2 кг', '5 кг']),
            ("Сечение:", item_values[3], 'combo', ['1.75 мм', '1.75-3 мм', '2.85 мм', '3 мм']),
            ("Цвет:", item_values[4], 'combo', ['чёрный', 'белый', 'прозрачный', 'красный', 'синий', 'зелёный', 'жёлтый', 'оранжевый', 'серый']),
            ("Условия хранения:", item_values[5], 'entry', None),
            ("Статус:", item_values[6], 'combo', ['Добавлен', 'Используется', 'Израсходован']),
            ("Остаток (кг):", item_values[7], 'entry', None)
        ]
        
        edit_vars = []
        
        for idx, (label_text, current_value, field_type, values) in enumerate(fields_data):
            tk.Label(content, text=label_text,
                    bg=self.colors['card_bg'], fg=self.colors['text_dark'],
                    font=('Segoe UI', 10, 'bold'), anchor='w').grid(row=idx, column=0, sticky=tk.W, pady=8, padx=(0, 10))
            
            var = tk.StringVar(value=str(current_value))
            edit_vars.append(var)
            
            if field_type == 'combo':
                widget = ttk.Combobox(content, textvariable=var, values=values, width=28, font=('Segoe UI', 10))
            else:
                widget = ttk.Entry(content, textvariable=var, width=30, font=('Segoe UI', 10))
            
            widget.grid(row=idx, column=1, sticky=(tk.W, tk.E), pady=8)
        
        def save_edit():
            try:
                # Валидация
                if not all([var.get() for var in edit_vars[:6]]):  # Первые 6 полей обязательны
                    messagebox.showerror("Ошибка", "Заполните все обязательные поля!")
                    return
                
                try:
                    remaining = float(edit_vars[6].get().replace(',', '.'))
                    if remaining < 0:
                        raise ValueError
                except ValueError:
                    messagebox.showerror("Ошибка", "Остаток должен быть положительным числом!")
                    return
                
                wb = openpyxl.load_workbook(self.excel_file)
                ws = wb.active
                
                # Находим строку для обновления
                date_to_find = str(item_values[0])
                material_to_find = str(item_values[1])
                size_to_find = str(item_values[2])
                
                for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
                    if (str(row[0]) == date_to_find and 
                        str(row[1]) == material_to_find and 
                        str(row[2]) == size_to_find):
                        
                        # Обновляем все поля (кроме даты)
                        ws.cell(row=row_num, column=2, value=edit_vars[0].get())  # Вид материала
                        ws.cell(row=row_num, column=3, value=edit_vars[1].get())  # Размер
                        ws.cell(row=row_num, column=4, value=edit_vars[2].get())  # Сечение
                        ws.cell(row=row_num, column=5, value=edit_vars[3].get())  # Цвет
                        ws.cell(row=row_num, column=6, value=edit_vars[4].get())  # Условия
                        ws.cell(row=row_num, column=7, value=edit_vars[5].get())  # Статус
                        ws.cell(row=row_num, column=8, value=edit_vars[6].get())  # Остаток
                        break
                
                wb.save(self.excel_file)
                wb.close()
                
                messagebox.showinfo("Успех", "Запись успешно обновлена!")
                dialog.destroy()
                self.load_data()
                
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось обновить запись: {str(e)}")
        
        # Кнопки
        button_frame = tk.Frame(content, bg=self.colors['card_bg'])
        button_frame.grid(row=len(fields_data), column=0, columnspan=2, pady=20)
        
        ttk.Button(button_frame, text="✓ Сохранить", 
                  command=save_edit, style='Primary.TButton').pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="✗ Отмена", 
                  command=dialog.destroy, style='Light.TButton').pack(side=tk.LEFT, padx=5)
    
    def update_remaining(self):
        """Изменение остатка материала (поддержка множественного выделения)"""
        selected_items = self.tree.selection()
        
        if not selected_items:
            messagebox.showwarning("Предупреждение", "Выберите записи для изменения!")
            return
        
        count = len(selected_items)
        
        # Диалоговое окно для ввода нового остатка
        dialog = tk.Toplevel(self.root)
        dialog.title("Code Crusaders - Изменить остаток")
        dialog.geometry("450x300")
        dialog.configure(bg=self.colors['bg_light'])
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Заголовок диалога
        header = tk.Frame(dialog, bg=self.colors['primary'], height=60)
        header.pack(fill=tk.X)
        title_text = f"✎ Изменить остаток ({count} записей)" if count > 1 else "✎ Изменить остаток материала"
        tk.Label(header, text=title_text,
                bg=self.colors['primary'], fg=self.colors['text_light'],
                font=('Segoe UI', 14, 'bold')).pack(pady=15)
        
        # Контент
        content = tk.Frame(dialog, bg=self.colors['card_bg'], padx=30, pady=20)
        content.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # Информация о выбранных записях
        if count == 1:
            current_remaining = self.tree.item(selected_items[0])['values'][7]
            tk.Label(content, text=f"Текущий остаток: {current_remaining} кг",
                    bg=self.colors['card_bg'], fg=self.colors['primary_light'],
                    font=('Segoe UI', 11, 'bold')).pack(pady=(0, 15))
        else:
            tk.Label(content, text=f"Выбрано записей: {count}",
                    bg=self.colors['card_bg'], fg=self.colors['primary_light'],
                    font=('Segoe UI', 11, 'bold')).pack(pady=(0, 15))
        
        tk.Label(content, text="Введите новый остаток (кг):",
                bg=self.colors['card_bg'], fg=self.colors['text_dark'],
                font=('Segoe UI', 10, 'bold')).pack(pady=(0, 10))
        
        new_remaining_var = tk.StringVar()
        entry = ttk.Entry(content, textvariable=new_remaining_var, width=25, 
                         font=('Segoe UI', 11))
        entry.pack(pady=10)
        entry.focus()
        
        def save_remaining():
            try:
                new_remaining = float(new_remaining_var.get().replace(',', '.'))
                if new_remaining < 0:
                    raise ValueError
                
                wb = openpyxl.load_workbook(self.excel_file)
                ws = wb.active
                
                updated_count = 0
                
                # Обновляем все выбранные записи
                for item in selected_items:
                    item_values = self.tree.item(item)['values']
                    date_to_find = str(item_values[0])
                    material_to_find = str(item_values[1])
                    size_to_find = str(item_values[2])
                    old_remaining = float(str(item_values[7]).replace(',', '.'))
                    
                    # Поиск и обновление строки
                    for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
                        if (str(row[0]) == date_to_find and 
                            str(row[1]) == material_to_find and 
                            str(row[2]) == size_to_find):
                            
                            # Обновляем остаток
                            ws.cell(row=row_num, column=8, value=str(new_remaining))
                            
                            # Автоматическое обновление статуса
                            if new_remaining == 0:
                                ws.cell(row=row_num, column=7, value='Израсходован')
                            elif new_remaining < old_remaining:
                                ws.cell(row=row_num, column=7, value='Используется')
                            
                            updated_count += 1
                            break
                
                wb.save(self.excel_file)
                wb.close()
                
                messagebox.showinfo("Успех", f"Обновлено записей: {updated_count}")
                dialog.destroy()
                self.load_data()
                
            except ValueError:
                messagebox.showerror("Ошибка", "Введите корректное положительное число!")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Произошла ошибка: {str(e)}")
        
        button_frame = tk.Frame(content, bg=self.colors['card_bg'])
        button_frame.pack(pady=(15, 0))
        
        save_btn = ttk.Button(button_frame, text="✓ Сохранить", 
                             command=save_remaining, style='Primary.TButton')
        save_btn.pack(side=tk.LEFT, padx=5)
        
        cancel_btn = ttk.Button(button_frame, text="✗ Отмена", 
                               command=dialog.destroy, style='Light.TButton')
        cancel_btn.pack(side=tk.LEFT, padx=5)
        
        # Обработка Enter
        entry.bind('<Return>', lambda e: save_remaining())
    
    def open_excel(self):
        """Открытие Excel файла"""
        try:
            os.startfile(self.excel_file)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть файл: {str(e)}")


def main():
    """Главная функция запуска приложения"""
    root = tk.Tk()
    app = MaterialInventoryApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
