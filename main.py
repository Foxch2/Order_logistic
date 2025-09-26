import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import configparser
import pyodbc
from datetime import datetime, timedelta
import calendar as cal
from tkcalendar import Calendar, DateEntry
import pandas as pd
import locale
import os
import logging
from logging.handlers import RotatingFileHandler
import warnings

# Настройка pandas для предотвращения FutureWarning [web:448]
pd.set_option('future.no_silent_downcasting', True)

# Подавление DeprecationWarning для openpyxl
warnings.filterwarnings('ignore', category=DeprecationWarning, module='openpyxl')


class DatabaseApp:
    def __init__(self, root):
        self.root = root
        self.config = configparser.ConfigParser()
        self.load_config()
        
        # Настройка логирования
        self.setup_logging()
        self.logger.info("Запуск приложения")
        
        # Улучшенная настройка русской локали для дат
        try:
            locale.setlocale(locale.LC_ALL, 'ru_RU.UTF-8')
            self.logger.info("Установлена полная русская локаль ru_RU.UTF-8")
        except:
            try:
                locale.setlocale(locale.LC_ALL, 'Russian_Russia.1251')
                self.logger.info("Установлена русская локаль Russian_Russia.1251")
            except:
                try:
                    locale.setlocale(locale.LC_TIME, 'ru_RU.UTF-8')
                    self.logger.info("Установлена временная русская локаль ru_RU.UTF-8")
                except:
                    try:
                        locale.setlocale(locale.LC_TIME, 'Russian_Russia.1251')
                        self.logger.info("Установлена временная русская локаль Russian_Russia.1251")
                    except:
                        self.logger.warning("Не удалось установить русскую локаль, используется системная")
        
        # Настройка главного окна
        self.root.title(self.config.get('SETTINGS', 'app_title', fallback='Система управления логистикой'))
        self.root.geometry(f"{self.config.get('SETTINGS', 'window_width', fallback='1300')}x{self.config.get('SETTINGS', 'window_height', fallback='800')}")
        
        # Переменная для подключения к БД
        self.db_connection = None
        
        # Русские названия месяцев
        self.russian_months = [
            "Января", "Февраля", "Марта", "Апреля", "Мая", "Июня",
            "Июля", "Августа", "Сентября", "Октября", "Ноября", "Декабря"
        ]
        
        # Создание интерфейса
        self.create_widgets()
        
        
        # Проверка подключения при запуске
        self.check_database_connection()
        
        self.logger.info("Приложение успешно инициализировано")
        
    def setup_logging(self):
        """Настройка системы логирования"""
        # Создание папки для логов если не существует
        log_dir = "logs"
        if not os.path.exists(log_dir):
            os.makedirs(log_dir)
            
        # Создание логгера
        self.logger = logging.getLogger('DatabaseApp')
        self.logger.setLevel(logging.INFO)
        
        # Очистка существующих обработчиков
        self.logger.handlers.clear()
        
        # Создание форматтера
        formatter = logging.Formatter(
            '%(asctime)s - %(name)s - %(levelname)s - %(message)s',
            datefmt='%Y-%m-%d %H:%M:%S'
        )
        
        # Файловый обработчик с ротацией (максимум 5MB, 5 файлов)
        file_handler = RotatingFileHandler(
            os.path.join(log_dir, 'app.log'),
            maxBytes=5*1024*1024,  # 5MB
            backupCount=5,
            encoding='utf-8'
        )
        file_handler.setLevel(logging.INFO)
        file_handler.setFormatter(formatter)
        self.logger.addHandler(file_handler)
        
        # Консольный обработчик для отладки
        console_handler = logging.StreamHandler()
        console_handler.setLevel(logging.WARNING)
        console_handler.setFormatter(formatter)
        self.logger.addHandler(console_handler)
    

    def create_reports_tab(self):
        """Создание вкладки отчетов с улучшенным функционалом"""
        self.reports_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.reports_tab, text="Параметры и отчеты")
        
        # Основной контейнер с прокруткой
        canvas = tk.Canvas(self.reports_tab)
        scrollbar = ttk.Scrollbar(self.reports_tab, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Состояние системы
        status_frame = ttk.LabelFrame(scrollable_frame, text="Состояние системы", padding=10)
        status_frame.pack(fill='x', padx=10, pady=5)
        
        # Информация о подключении к БД
        self.db_status_label = ttk.Label(status_frame, text="База данных: Проверка...")
        self.db_status_label.pack(anchor='w', pady=2)
        
        # Текущая дата и неделя
        current_date = datetime.now()
        current_week = current_date.isocalendar()[1]
        current_year = current_date.isocalendar()[0]
        
        ttk.Label(status_frame, text=f"Текущая дата: {current_date.strftime('%d.%m.%Y')}").pack(anchor='w', pady=2)
        ttk.Label(status_frame, text=f"Текущая неделя: {current_week} ({current_year} год)").pack(anchor='w', pady=2)
        
        # Отчеты
        reports_frame = ttk.LabelFrame(scrollable_frame, text="Формирование отчетов", padding=10)
        reports_frame.pack(fill='x', padx=10, pady=5)
        
        # Кнопка для свода данных на неделю
        weekly_report_btn = ttk.Button(reports_frame, 
                                      text="Получить свод данных на неделю",
                                      command=self.generate_weekly_report,
                                      width=40)
        weekly_report_btn.pack(pady=5, anchor='w')
        
        ttk.Label(reports_frame, 
                 text="Формирует Excel отчет с двумя вкладками:\n• Общий свод заказов по товарам и подразделениям\n• Детализация по датам недели",
                 font=('Arial', 9, 'italic')).pack(anchor='w', pady=(0, 10))
        
        # Статистика
        stats_frame = ttk.LabelFrame(scrollable_frame, text="Статистика системы", padding=10)
        stats_frame.pack(fill='x', padx=10, pady=5)
        
        self.update_system_stats(stats_frame)
        
        # Размещение canvas и scrollbar
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
    def generate_weekly_report(self):
        """Генерация отчета по неделе [web:294][web:302]"""
        try:
            # Диалог выбора недели
            week_dialog = tk.Toplevel(self.root)
            week_dialog.title("Выбор недели для отчета")
            week_dialog.geometry("400x250")
            week_dialog.transient(self.root)
            week_dialog.grab_set()
            
            # Центрирование окна
            week_dialog.update_idletasks()
            x = (week_dialog.winfo_screenwidth() // 2) - 200
            y = (week_dialog.winfo_screenheight() // 2) - 125
            week_dialog.geometry(f"400x250+{x}+{y}")
            
            # Текущая неделя для подсказки
            current_date = datetime.now()
            current_week = current_date.isocalendar()[1]
            current_year = current_date.isocalendar()[0]
            
            ttk.Label(week_dialog, text="Выберите неделю для формирования отчета", 
                     font=('Arial', 11, 'bold')).pack(pady=10)
            
            ttk.Label(week_dialog, text=f"Текущая неделя: {current_week} ({current_year} год)", 
                     font=('Arial', 9, 'italic')).pack(pady=5)
            
            # Поля ввода
            year_frame = ttk.Frame(week_dialog)
            year_frame.pack(pady=10)
            
            ttk.Label(year_frame, text="Год:").pack(side='left', padx=(0, 5))
            year_var = tk.IntVar(value=current_year)
            year_spinbox = tk.Spinbox(year_frame, from_=2020, to=2030, textvariable=year_var, width=10)
            year_spinbox.pack(side='left', padx=5)
            
            week_frame = ttk.Frame(week_dialog)
            week_frame.pack(pady=10)
            
            ttk.Label(week_frame, text="Номер недели:").pack(side='left', padx=(0, 5))
            week_var = tk.IntVar(value=current_week)
            week_spinbox = tk.Spinbox(week_frame, from_=1, to=53, textvariable=week_var, width=10)
            week_spinbox.pack(side='left', padx=5)
            
            # Информация о выбранной неделе
            info_label = ttk.Label(week_dialog, text="", font=('Arial', 9))
            info_label.pack(pady=10)
            
            def update_week_info():
                """Обновление информации о выбранной неделе"""
                try:
                    year = year_var.get()
                    week = week_var.get()
                    
                    # Получение первого дня недели [web:302]
                    jan_1 = datetime(year, 1, 1)
                    week_1_start = jan_1 - timedelta(days=jan_1.weekday())
                    week_start = week_1_start + timedelta(weeks=week-1)
                    week_end = week_start + timedelta(days=6)
                    
                    info_text = f"Неделя {week} ({year}):\n{week_start.strftime('%d.%m.%Y')} - {week_end.strftime('%d.%m.%Y')}"
                    info_label.config(text=info_text)
                    
                except:
                    info_label.config(text="Проверьте корректность данных")
            
            # Обновление при изменении значений
            year_var.trace('w', lambda *args: update_week_info())
            week_var.trace('w', lambda *args: update_week_info())
            update_week_info()
            
            # Кнопки
            buttons_frame = ttk.Frame(week_dialog)
            buttons_frame.pack(pady=20)
            
            def generate_report():
                """Генерация отчета"""
                try:
                    year = year_var.get()
                    week = week_var.get()
                    
                    if week < 1 or week > 53:
                        messagebox.showerror("Ошибка", "Номер недели должен быть от 1 до 53")
                        return
                    
                    week_dialog.destroy()
                    self.create_weekly_excel_report(year, week)
                    
                except Exception as e:
                    messagebox.showerror("Ошибка", f"Ошибка при генерации отчета: {e}")
            
            ttk.Button(buttons_frame, text="Сформировать отчет", command=generate_report).pack(side='left', padx=5)
            ttk.Button(buttons_frame, text="Отмена", command=week_dialog.destroy).pack(side='left', padx=5)
            
        except Exception as e:
            self.logger.error(f"Ошибка диалога выбора недели: {e}")
            messagebox.showerror("Ошибка", f"Не удалось открыть диалог: {e}")


    def create_summary_sheet(self, df, writer, week, year, week_start, week_end):
        """Создание первой вкладки - общий свод с исправлением deprecated функций [web:449]"""
        # Получение уникальных товаров и подразделений
        products = df[['product_code', 'product_name']].drop_duplicates().sort_values('product_code')
        points = df[['point_id', 'point_name']].drop_duplicates().sort_values('point_id')
        
        # Агрегация данных по товарам и подразделениям
        summary_data = df.groupby(['product_code', 'product_name', 'point_id', 'point_name'])['quantity'].sum().reset_index()
        
        # ИСПРАВЛЕНИЕ: Создание сводной таблицы без deprecated fillna [web:448] 
        pivot_table = summary_data.pivot_table(
            index=['product_code', 'product_name'], 
            columns='point_name', 
            values='quantity', 
            fill_value=0,
            aggfunc='sum'
        )
        
        # Подготовка данных для записи в Excel
        summary_df = pivot_table.reset_index()
        
        # Добавление заголовка
        header_info = pd.DataFrame([
            [f"СВОД ЗАКАЗОВ ЗА {week} НЕДЕЛЮ {year} ГОДА"],
            [f"Период: {week_start.strftime('%d.%m.%Y')} - {week_end.strftime('%d.%m.%Y')}"],
            [""],  # Пустая строка
        ])
        
        # Запись в Excel
        header_info.to_excel(writer, sheet_name='Общий свод', index=False, header=False, startrow=0)
        summary_df.to_excel(writer, sheet_name='Общий свод', index=False, startrow=4)
        
        # ИСПРАВЛЕНИЕ: Форматирование без deprecated .copy() [web:443][web:449]
        worksheet = writer.sheets['Общий свод']
        
        # Импортируем нужные стили
        from openpyxl.styles import Font
        
        # Заголовки - создаем новые объекты Font вместо copy() [web:449]
        worksheet['A1'].font = Font(bold=True, size=14)
        worksheet['A2'].font = Font(italic=True)
        
        # Автоширина столбцов
        for column in worksheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if cell.value and len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            worksheet.column_dimensions[column_letter].width = adjusted_width


    def create_detailed_sheet(self, df, writer, week, year, week_start, week_end):
        """Создание второй вкладки с подразделениями в отдельных столбцах и объединенными датами [web:464]"""
        from openpyxl.styles import Font, Alignment, Border, Side
        
        # Получение уникальных товаров
        products = df[['product_code', 'product_name']].drop_duplicates().sort_values('product_code')
        
        # Получение всех дат недели
        week_dates = []
        current_date = week_start
        while current_date <= week_end:
            week_dates.append(current_date)
            current_date += timedelta(days=1)
        
        # НОВАЯ ЛОГИКА: Создаем структуру столбцов
        # Для каждой даты определяем, какие подразделения делали заказы
        date_point_structure = []  # [(дата, [список подразделений]), ...]
        
        for date in week_dates:
            date_orders = df[df['order_date'].dt.date == date.date()]
            if not date_orders.empty:
                # Получаем уникальные подразделения для этой даты, отсортированные
                points_for_date = sorted(date_orders['point_name'].unique())
                date_point_structure.append((date, points_for_date))
            else:
                # Даже если заказов нет, можем добавить пустую структуру
                date_point_structure.append((date, []))
        
        self.logger.info(f"Структура дат и подразделений: {date_point_structure}")
        
        # Подсчитываем общее количество столбцов
        total_columns = 2  # Код товара + Название товара
        for date, points in date_point_structure:
            total_columns += max(len(points), 1)  # Минимум 1 столбец на дату
        
        # Создаем пустую структуру данных
        detail_data = []
        
        # Первая строка - заголовок
        header_row = [f"ДЕТАЛИЗАЦИЯ ЗАКАЗОВ ЗА {week} НЕДЕЛЮ {year} ГОДА"] + [''] * (total_columns - 1)
        detail_data.append(header_row)
        
        # Вторая строка - период
        period_row = [f"Период: {week_start.strftime('%d.%m.%Y')} - {week_end.strftime('%d.%m.%Y')}"] + [''] * (total_columns - 1)
        detail_data.append(period_row)
        
        # Пустая строка
        empty_row = [''] * total_columns
        detail_data.append(empty_row)
        
        # СТРОКА С ДАТАМИ (объединенные ячейки)
        date_row = ['', '']  # Пустые ячейки для кода и названия товара
        merge_ranges = []  # Для хранения диапазонов объединения
        current_col = 3  # Начинаем с колонки C (индекс 3)
        
        for date, points in date_point_structure:
            if points:  # Если есть подразделения для этой даты
                date_row.append(date.strftime('%d.%m'))
                cols_for_this_date = len(points)
                
                # Добавляем пустые ячейки для остальных столбцов этой даты
                for _ in range(cols_for_this_date - 1):
                    date_row.append('')
                
                # Запоминаем диапазон для объединения (строка 4, столбцы current_col до current_col + cols_for_this_date - 1)
                if cols_for_this_date > 1:
                    merge_ranges.append((4, current_col, 4, current_col + cols_for_this_date - 1))
                
                current_col += cols_for_this_date
            else:
                # Если нет подразделений, все равно добавляем дату
                date_row.append(date.strftime('%d.%m'))
                current_col += 1
        
        detail_data.append(date_row)
        
        # СТРОКА С ПОДРАЗДЕЛЕНИЯМИ
        point_row = ['Код товара', 'Название товара']
        
        for date, points in date_point_structure:
            if points:
                for point in points:
                    point_row.append(point)
            else:
                point_row.append('-')  # Если нет подразделений
        
        detail_data.append(point_row)
        
        # СТРОКИ С ТОВАРАМИ И КОЛИЧЕСТВАМИ
        for _, product in products.iterrows():
            product_row = [str(product['product_code']), str(product['product_name'])]
            
            for date, points in date_point_structure:
                if points:
                    # Для каждого подразделения в этой дате
                    for point in points:
                        # Найти заказ этого товара этим подразделением в эту дату
                        specific_order = df[
                            (df['product_code'] == product['product_code']) & 
                            (df['order_date'].dt.date == date.date()) &
                            (df['point_name'] == point)
                        ]
                        
                        if not specific_order.empty:
                            total_quantity = specific_order['quantity'].sum()
                            product_row.append(f"{total_quantity:.1f}")
                        else:
                            product_row.append('')  # Пустая ячейка, если нет заказа
                else:
                    # Если нет подразделений для этой даты
                    product_row.append('')
            
            detail_data.append(product_row)
        
        # Создание DataFrame и запись в Excel
        detail_df = pd.DataFrame(detail_data)
        detail_df.to_excel(writer, sheet_name='Детализация по датам', index=False, header=False)
        
        # ФОРМАТИРОВАНИЕ И ОБЪЕДИНЕНИЕ ЯЧЕЕК [web:464]
        worksheet = writer.sheets['Детализация по датам']
        
        # Заголовки
        worksheet['A1'].font = Font(bold=True, size=14)
        worksheet['A2'].font = Font(italic=True)
        
        # ОБЪЕДИНЕНИЕ ЯЧЕЕК ДЛЯ ДАТ [web:463][web:464]
        for row, start_col, end_row, end_col in merge_ranges:
            try:
                worksheet.merge_cells(start_row=row, start_column=start_col, end_row=end_row, end_column=end_col)
                # Центрируем текст в объединенной ячейке
                merged_cell = worksheet.cell(row=row, column=start_col)
                merged_cell.alignment = Alignment(horizontal='center', vertical='center')
                merged_cell.font = Font(bold=True, size=10)
                
                self.logger.info(f"Объединены ячейки: строка {row}, столбцы {start_col}-{end_col}")
            except Exception as merge_error:
                self.logger.error(f"Ошибка объединения ячеек: {merge_error}")
        
        # Форматирование заголовков таблицы
        # Строка с датами (строка 4)
        for col in range(1, total_columns + 1):
            try:
                cell = worksheet.cell(row=4, column=col)
                if col > 2:  # Только для колонок с датами
                    cell.font = Font(bold=True, size=10)
                    if cell.coordinate not in [merged_cell.coordinate for merged_cell in worksheet.merged_cells.ranges]:
                        cell.alignment = Alignment(horizontal='center')
            except Exception as format_error:
                self.logger.debug(f"Ошибка форматирования даты: {format_error}")
        
        # Строка с подразделениями (строка 5)
        for col in range(1, total_columns + 1):
            try:
                cell = worksheet.cell(row=5, column=col)
                cell.font = Font(bold=True, size=9)
                if col > 2:
                    cell.alignment = Alignment(horizontal='center', wrap_text=True)
            except Exception as format_error:
                self.logger.debug(f"Ошибка форматирования подразделения: {format_error}")
        
        # Границы для лучшего визуального восприятия
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Применяем границы к области данных
        for row in range(4, len(detail_data) + 1):
            for col in range(1, total_columns + 1):
                try:
                    cell = worksheet.cell(row=row, column=col)
                    cell.border = thin_border
                except:
                    pass
        
        # Автоширина столбцов
        for column in worksheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            
            for cell in column:
                try:
                    if cell.value and len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            
            if column_letter == 'A':  # Код товара
                adjusted_width = min(max(max_length + 2, 10), 15)
            elif column_letter == 'B':  # Название товара
                adjusted_width = min(max(max_length + 2, 30), 60)
            else:  # Колонки с подразделениями
                adjusted_width = min(max(max_length + 2, 12), 25)
                
            worksheet.column_dimensions[column_letter].width = adjusted_width
            
        self.logger.info(f"Детализированная таблица создана: {len(products)} товаров, {len(date_point_structure)} дат, {total_columns} столбцов")


        
    def load_config(self):
        """Загрузка конфигурации из файла conf.ini"""
        try:
            self.config.read('conf.ini', encoding='utf-8')
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось загрузить конфигурацию: {e}")
    
    def create_widgets(self):
        """Создание основного интерфейса с вкладками"""
        self.logger.info("Создание интерфейса")
        
        # Создание notebook для вкладок
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Создание вкладок
        self.create_parameters_tab()
        self.create_calendar_tab()
        self.create_data_tab()
        



    def create_calendar_tab(self):
        """Вторая вкладка - календарь с двумя компактными календарями и подсветкой"""
        self.tab2 = ttk.Frame(self.notebook)
        self.notebook.add(self.tab2, text="Календарь")
        
        # Настройка сетки для правильного размещения элементов
        self.tab2.columnconfigure(0, weight=1)
        self.tab2.rowconfigure(0, weight=1)   # Два календаря - 15% высоты  
        self.tab2.rowconfigure(1, weight=0)   # Информационная панель - фиксированная
        self.tab2.rowconfigure(2, weight=0)   # Кнопки управления - фиксированная
        self.tab2.rowconfigure(3, weight=6)   # Область товаров - 85% высоты
        
        # Фрейм для двух календарей (компактных - 15% высоты)
        calendars_frame = ttk.LabelFrame(self.tab2, text="Календари", padding=5)
        calendars_frame.grid(row=0, column=0, sticky='ew', padx=10, pady=5)
        calendars_frame.columnconfigure(0, weight=1)
        calendars_frame.columnconfigure(1, weight=1)
        
        # Текущий месяц
        current_date = datetime.now()
        try:
            self.main_current_cal = Calendar(calendars_frame,
                                            selectmode='day',
                                            year=current_date.year,
                                            month=current_date.month,
                                            date_pattern='dd-mm-yyyy',
                                            font=('Arial', 8),
                                            locale='ru_RU')
        except:
            self.main_current_cal = Calendar(calendars_frame,
                                            selectmode='day',
                                            year=current_date.year,
                                            month=current_date.month,
                                            date_pattern='dd-mm-yyyy',
                                            font=('Arial', 8))
        
        self.main_current_cal.grid(row=0, column=0, padx=5, pady=5, sticky='nsew')
        
        # Следующий месяц
        next_month = current_date.month + 1 if current_date.month < 12 else 1
        next_year = current_date.year if current_date.month < 12 else current_date.year + 1
        
        try:
            self.main_next_cal = Calendar(calendars_frame,
                                         selectmode='day',
                                         year=next_year,
                                         month=next_month,
                                         date_pattern='dd-mm-yyyy',
                                         font=('Arial', 8),
                                         locale='ru_RU')
        except:
            self.main_next_cal = Calendar(calendars_frame,
                                         selectmode='day',
                                         year=next_year,
                                         month=next_month,
                                         date_pattern='dd-mm-yyyy',
                                         font=('Arial', 8))
        
        self.main_next_cal.grid(row=0, column=1, padx=5, pady=5, sticky='nsew')
        
        # Привязка событий к обоим календарям
        self.main_current_cal.bind('<<CalendarSelected>>', self.on_main_calendar_selected)
        self.main_next_cal.bind('<<CalendarSelected>>', self.on_main_calendar_selected)
        
        self.last_click_time = 0
        self.main_current_cal.bind('<Button-1>', self.on_main_calendar_click)
        self.main_next_cal.bind('<Button-1>', self.on_main_calendar_click)
        
        # Информационная панель
        info_frame = ttk.Frame(self.tab2)
        info_frame.grid(row=1, column=0, sticky='ew', padx=10, pady=2)
        
        self.selected_date_label = ttk.Label(info_frame, text="Выберите дату в календаре")
        self.selected_date_label.pack()
        
        # Кнопки управления
        buttons_frame = ttk.Frame(self.tab2)
        buttons_frame.grid(row=2, column=0, sticky='ew', padx=10, pady=5)
        
        self.manage_day_btn = ttk.Button(buttons_frame, text="Управление выбранным днем", 
                                        command=self.open_selected_day_management, 
                                        state='disabled')
        self.manage_day_btn.pack(side='left', padx=5)
        
        self.quick_add_btn = ttk.Button(buttons_frame, text="Добавить товары", 
                                       command=self.quick_add_products_bulk, 
                                       state='disabled')
        self.quick_add_btn.pack(side='left', padx=5)
        
        # Область товаров для выбранной даты (85% высоты)
        items_frame = ttk.LabelFrame(self.tab2, text="Товары на выбранную дату", padding=10)
        items_frame.grid(row=3, column=0, sticky='nsew', padx=10, pady=5)
        items_frame.columnconfigure(0, weight=1)
        items_frame.rowconfigure(0, weight=1)
        
        # Список товаров для выбранной даты
        self.main_calendar_listbox = tk.Listbox(items_frame, font=('Arial', 10))
        main_scrollbar = ttk.Scrollbar(items_frame, orient='vertical', command=self.main_calendar_listbox.yview)
        self.main_calendar_listbox.configure(yscrollcommand=main_scrollbar.set)
        
        # Размещение списка и скроллбара
        self.main_calendar_listbox.grid(row=0, column=0, sticky='nsew')
        main_scrollbar.grid(row=0, column=1, sticky='ns')
        
        # Привязка событий для подсветки и удаления
        self.main_calendar_listbox.bind('<<ListboxSelect>>', self.on_main_listbox_select)
        self.main_calendar_listbox.bind('<Double-Button-1>', self.remove_main_calendar_item)
        
        self.current_selected_date = None

    def quick_add_products_bulk(self):
        """Массовое добавление товаров на выбранную дату"""
        if not self.current_selected_date:
            messagebox.showwarning("Предупреждение", "Сначала выберите дату в календаре")
            return
        
        # Создание диалога для массового ввода
        dialog = tk.Toplevel(self.root)
        dialog.title("Массовое добавление товаров")
        dialog.geometry("500x400")
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Центрирование окна
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() // 2) - (250)
        y = (dialog.winfo_screenheight() // 2) - (200)
        dialog.geometry(f"500x400+{x}+{y}")
        
        # Заголовок
        title_label = ttk.Label(dialog, 
                               text=f"Добавление товаров на {self.current_selected_date.strftime('%d.%m.%Y')}",
                               font=('Arial', 12, 'bold'))
        title_label.pack(pady=10)
        
        # Инструкция
        instruction = ttk.Label(dialog, 
                               text="Введите коды товаров:\n• Через запятую: 123, 456, 789\n• Каждый с новой строки\n• Скопируйте из Excel",
                               justify='center')
        instruction.pack(pady=5)
        
        # Текстовое поле для массового ввода [web:116]
        text_frame = ttk.Frame(dialog)
        text_frame.pack(fill='both', expand=True, padx=20, pady=10)
        
        codes_text = tk.Text(text_frame, height=12, width=50, font=('Arial', 10))
        text_scrollbar = ttk.Scrollbar(text_frame, orient='vertical', command=codes_text.yview)
        codes_text.configure(yscrollcommand=text_scrollbar.set)
        
        codes_text.pack(side='left', fill='both', expand=True)
        text_scrollbar.pack(side='right', fill='y')
        
        def process_bulk_codes():
            """Обработка массового ввода кодов [web:200]"""
            # Получение текста из виджета
            input_text = codes_text.get("1.0", tk.END).strip()
            
            if not input_text:
                messagebox.showerror("Ошибка", "Введите коды товаров")
                return
            
            # Парсинг кодов - поддержка запятых и новых строк [web:200]
            codes = []
            
            # Разделение по строкам
            lines = input_text.split('\n')
            
            for line in lines:
                line = line.strip()
                if not line:
                    continue
                    
                # Разделение по запятым в каждой строке
                if ',' in line:
                    comma_codes = [code.strip() for code in line.split(',')]
                    codes.extend(comma_codes)
                else:
                    codes.append(line)
            
            # Очистка и валидация кодов
            valid_codes = []
            invalid_codes = []
            
            for code in codes:
                code = code.strip()
                if not code:
                    continue
                    
                try:
                    product_code = int(code)
                    valid_codes.append(product_code)
                except ValueError:
                    invalid_codes.append(code)
            
            if not valid_codes:
                messagebox.showerror("Ошибка", "Не найдено валидных кодов товаров")
                return
            
            # Информация о невалидных кодах
            if invalid_codes:
                messagebox.showwarning("Предупреждение", 
                    f"Пропущены невалидные коды: {', '.join(invalid_codes[:10])}" + 
                    (f" и еще {len(invalid_codes)-10}" if len(invalid_codes) > 10 else ""))
            
            # Добавление товаров
            added_count = 0
            errors = []
            
            for product_code in valid_codes:
                try:
                    if self.validate_product_for_calendar(product_code, self.current_selected_date):
                        result = self.add_product_to_calendar_db(product_code, [self.current_selected_date])
                        if result > 0:
                            added_count += 1
                        else:
                            errors.append(f"{product_code}: уже существует")
                    else:
                        errors.append(f"{product_code}: не прошел валидацию")
                except Exception as e:
                    errors.append(f"{product_code}: {str(e)}")
            
            # Результат
            result_msg = f"Добавлено товаров: {added_count} из {len(valid_codes)}"
            if errors and len(errors) <= 10:
                result_msg += f"\n\nОшибки:\n" + "\n".join(errors)
            elif errors:
                result_msg += f"\n\nОшибок: {len(errors)} (показаны первые 10):\n" + "\n".join(errors[:10])
            
            messagebox.showinfo("Результат", result_msg)
            
            if added_count > 0:
                # Обновление списка товаров
                self.load_main_calendar_items(self.current_selected_date)
                dialog.destroy()
        
        # Кнопки
        buttons_frame = ttk.Frame(dialog)
        buttons_frame.pack(pady=15)
        
        ttk.Button(buttons_frame, text="Добавить все", command=process_bulk_codes).pack(side='left', padx=5)
        ttk.Button(buttons_frame, text="Отмена", command=dialog.destroy).pack(side='left', padx=5)
        
        # Фокус на текстовое поле
        codes_text.focus()



    def on_main_calendar_selected(self, event):
        """Обработчик выбора даты в основных календарях"""
        try:
            # Определяем из какого календаря пришло событие
            widget = event.widget
            selected_date = widget.selection_get()
            
            if selected_date:
                self.current_selected_date = selected_date
                russian_date = f"{selected_date.day}-{self.russian_months[selected_date.month-1]}-{selected_date.year}"
                self.selected_date_label.config(text=f"Выбрана дата: {russian_date}")
                
                # Активируем кнопки управления
                self.manage_day_btn.config(state='normal')
                self.quick_add_btn.config(state='normal')
                
                # Загрузка товаров для выбранной даты
                self.load_main_calendar_items(selected_date)
            
        except Exception as e:
            self.logger.error(f"Ошибка при выборе даты в основном календаре: {e}")

    def on_main_calendar_click(self, event):
        """Обработчик клика по основным календарям для двойного клика"""
        import time
        current_time = time.time()
        
        if hasattr(self, 'last_click_time') and current_time - self.last_click_time < 0.5:
            try:
                widget = event.widget
                selected_date = widget.selection_get()
                if selected_date:
                    self.current_selected_date = selected_date
                    self.open_calendar_management_window(selected_date)
            except Exception as e:
                self.logger.error(f"Ошибка двойного клика в основном календаре: {e}")
                
        self.last_click_time = current_time

    def on_main_listbox_select(self, event):
        """Обработчик выбора товара в основном списке для подсветки"""
        if not self.current_selected_date:
            return
            
        selection = self.main_calendar_listbox.curselection()
        if not selection:
            self.clear_main_calendar_highlights()
            return
        
        selected_item = self.main_calendar_listbox.get(selection[0])
        
        if "Нет товаров" in selected_item:
            return
            
        try:
            product_code = int(selected_item.split(' - ')[0])
            self.highlight_main_calendar_dates(product_code, self.current_selected_date)
        except Exception as e:
            self.logger.error(f"Ошибка подсветки в основном календаре: {e}")

    def highlight_main_calendar_dates(self, product_code, selected_date):
        """Подсветка дат в основных календарях для выбранного товара"""
        try:
            # Очистка предыдущих подсветок
            self.clear_main_calendar_highlights()
            
            # Получение всех дат для этого товара
            highlight_dates = self.get_product_dates_for_months(product_code, selected_date)
            
            # Подсветка дат в календарях
            for date_to_highlight in highlight_dates:
                if date_to_highlight.month == selected_date.month and date_to_highlight.year == selected_date.year:
                    try:
                        self.main_current_cal.calevent_create(date_to_highlight, f'Товар {product_code}', 'main_highlight')
                        self.main_current_cal.tag_config('main_highlight', background='yellow', foreground='black')
                    except Exception as e:
                        self.logger.debug(f"Не удалось подсветить дату {date_to_highlight} в текущем календаре: {e}")
                else:
                    try:
                        self.main_next_cal.calevent_create(date_to_highlight, f'Товар {product_code}', 'main_highlight')
                        self.main_next_cal.tag_config('main_highlight', background='yellow', foreground='black')
                    except Exception as e:
                        self.logger.debug(f"Не удалось подсветить дату {date_to_highlight} в следующем календаре: {e}")
            
            self.logger.info(f"Подсвечено {len(highlight_dates)} дат для товара {product_code} в основных календарях")
            
        except Exception as e:
            self.logger.error(f"Ошибка подсветки дат в основных календарях: {e}")

    def clear_main_calendar_highlights(self):
        """Очистка всех подсветок в основных календарях"""
        try:
            for cal in [self.main_current_cal, self.main_next_cal]:
                events = cal.get_calevents(tag='main_highlight')
                for event in events:
                    cal.calevent_remove(event)
        except Exception as e:
            self.logger.debug(f"Ошибка очистки подсветок в основных календарях: {e}")



    def on_calendar_date_selected(self, event):
        """Обработчик выбора даты в календаре - обновляет список товаров"""
        try:
            selected_date = self.calendar.selection_get()
            if selected_date:
                self.current_selected_date = selected_date  # Сохраняем выбранную дату
                russian_date = f"{selected_date.day}-{self.russian_months[selected_date.month-1]}-{selected_date.year}"
                self.selected_date_label.config(text=f"Выбрана дата: {russian_date}")
                
                # Активируем кнопки управления
                self.manage_day_btn.config(state='normal')
                self.quick_add_btn.config(state='normal')
                
                # Загрузка товаров для выбранной даты
                self.load_main_calendar_items(selected_date)
            
        except Exception as e:
            self.logger.error(f"Ошибка при выборе даты: {e}")

    def open_selected_day_management(self):
        """Открытие окна управления выбранным днем"""
        if self.current_selected_date:
            self.open_calendar_management_window(self.current_selected_date)
        else:
            messagebox.showwarning("Предупреждение", "Сначала выберите дату в календаре")

    def quick_add_product(self):
        """Быстрое добавление товара на выбранную дату"""
        if not self.current_selected_date:
            messagebox.showwarning("Предупреждение", "Сначала выберите дату в календаре")
            return
        
        # Создание простого диалога ввода кода товара
        dialog = tk.Toplevel(self.root)
        dialog.title("Быстрое добавление товара")
        dialog.geometry("300x150")
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Центрирование окна
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() // 2) - (150)
        y = (dialog.winfo_screenheight() // 2) - (75)
        dialog.geometry(f"300x150+{x}+{y}")
        
        ttk.Label(dialog, text="Введите код товара:").pack(pady=10)
        
        code_entry = ttk.Entry(dialog, font=('Arial', 12))
        code_entry.pack(pady=5, padx=20, fill='x')
        code_entry.focus()
        
        def add_product():
            code = code_entry.get().strip()
            if not code:
                messagebox.showerror("Ошибка", "Введите код товара")
                return
            
            try:
                product_code = int(code)
                
                # Проверка товара
                if self.validate_product_for_calendar(product_code, self.current_selected_date):
                    # Добавление товара на выбранную дату
                    added_count = self.add_product_to_calendar_db(product_code, [self.current_selected_date])
                    
                    if added_count > 0:
                        messagebox.showinfo("Успех", "Товар добавлен в календарь")
                        # Обновление списка товаров
                        self.load_main_calendar_items(self.current_selected_date)
                        dialog.destroy()
                    else:
                        messagebox.showwarning("Предупреждение", "Товар уже существует на эту дату")
                
            except ValueError:
                messagebox.showerror("Ошибка", "Код товара должен быть числом")
        
        # Кнопки
        buttons_frame = ttk.Frame(dialog)
        buttons_frame.pack(pady=15)
        
        ttk.Button(buttons_frame, text="Добавить", command=add_product).pack(side='left', padx=5)
        ttk.Button(buttons_frame, text="Отмена", command=dialog.destroy).pack(side='left', padx=5)
        
        # Обработка Enter
        code_entry.bind('<Return>', lambda e: add_product())

    def remove_main_calendar_item(self, event):
        """Удаление товара из календаря через двойной клик в основном списке"""
        if not self.current_selected_date:
            return
            
        selection = self.main_calendar_listbox.curselection()
        if not selection:
            return
        
        selected_item = self.main_calendar_listbox.get(selection[0])
        
        # Проверяем, что это не сообщение об отсутствии товаров
        if "Нет товаров" in selected_item:
            return
            
        try:
            product_code = int(selected_item.split(' - ')[0])
            
            # Подтверждение удаления
            result = messagebox.askyesno("Подтверждение", 
                f"Удалить товар {selected_item} из календаря на {self.current_selected_date.strftime('%d.%m.%Y')}?")
            
            if result:
                cursor = self.db_connection.cursor()
                
                # Преобразование даты в строку для SQL Server
                date_string = self.current_selected_date.strftime('%Y-%m-%d')
                    
                cursor.execute("""
                    DELETE FROM CalendarItems 
                    WHERE calendar_date = ? AND product_code = ?
                """, (date_string, product_code))
                
                self.db_connection.commit()
                
                # Обновление списка
                self.load_main_calendar_items(self.current_selected_date)
                
                messagebox.showinfo("Успех", "Товар удален из календаря")
                
        except Exception as e:
            self.logger.error(f"Ошибка удаления товара из основного календаря: {e}")
            messagebox.showerror("Ошибка", f"Не удалось удалить товар: {e}")



    def on_calendar_click(self, event):
        """Обработчик клика по календарю для определения двойного клика"""
        import time
        current_time = time.time()
        
        # Проверяем, прошло ли меньше 0.5 секунды с последнего клика (двойной клик)
        if hasattr(self, 'last_click_time') and current_time - self.last_click_time < 0.5:
            # Это двойной клик
            try:
                selected_date = self.calendar.selection_get()
                if selected_date:
                    russian_date = f"{selected_date.day}-{self.russian_months[selected_date.month-1]}-{selected_date.year}"
                    self.logger.info(f"Двойной клик по дате: {selected_date}")
                    
                    # Открытие окна управления днем
                    self.open_calendar_management_window(selected_date)
                    
            except Exception as e:
                self.logger.error(f"Ошибка обработки двойного клика: {e}")
                messagebox.showerror("Ошибка", f"Ошибка при открытии управления днем: {e}")
                
        self.last_click_time = current_time



    def load_main_calendar_items(self, selected_date):
        """Загрузка товаров для выбранной даты в основном календаре"""
        if not self.db_connection:
            self.main_calendar_listbox.delete(0, tk.END)
            self.main_calendar_listbox.insert(tk.END, "Нет подключения к БД")
            return
        
        try:
            # Очистка списка
            self.main_calendar_listbox.delete(0, tk.END)
            
            cursor = self.db_connection.cursor()
            
            # Преобразование даты в строку для SQL Server
            if hasattr(selected_date, 'strftime'):
                date_string = selected_date.strftime('%Y-%m-%d')
            else:
                date_string = str(selected_date)
            
            cursor.execute("""
                SELECT ci.product_code, p.product_name 
                FROM CalendarItems ci
                JOIN Products p ON ci.product_code = p.product_code
                WHERE ci.calendar_date = ?
                ORDER BY ci.product_code
            """, (date_string,))
            
            count = 0
            for row in cursor.fetchall():
                item_text = f"{row.product_code} - {row.product_name}"
                self.main_calendar_listbox.insert(tk.END, item_text)
                count += 1
                
            if count == 0:
                self.main_calendar_listbox.insert(tk.END, "Нет товаров на эту дату")
                
            self.logger.info(f"Загружено {count} товаров для даты {selected_date}")
                
        except Exception as e:
            self.logger.error(f"Ошибка загрузки товаров для основного календаря: {e}")
            self.main_calendar_listbox.delete(0, tk.END)
            self.main_calendar_listbox.insert(tk.END, f"Ошибка: {e}")



     
    def create_data_tab(self):
        """Третья вкладка - работа с массивом данных Products с добавленным столбцом 'ДО'"""
        self.tab3 = ttk.Frame(self.notebook)
        self.notebook.add(self.tab3, text="Массив данных")
        
        # Фрейм для поиска и загрузки
        search_frame = ttk.LabelFrame(self.tab3, text="Поиск и загрузка данных", padding=10)
        search_frame.pack(fill='x', padx=10, pady=5)
        
        # Поле поиска
        search_label = ttk.Label(search_frame, text="Поиск по коду или названию товара:")
        search_label.pack(anchor='w')
        
        search_entry_frame = ttk.Frame(search_frame)
        search_entry_frame.pack(fill='x', pady=(5, 10))
        
        self.search_entry = ttk.Entry(search_entry_frame)
        self.search_entry.pack(side='left', fill='x', expand=True)
        self.search_entry.bind('<KeyRelease>', self.on_search)
        
        search_btn = ttk.Button(search_entry_frame, text="Найти", command=self.search_products)
        search_btn.pack(side='right', padx=(5, 0))
        
        # Кнопка загрузки CSV
        load_btn = ttk.Button(search_frame, text="ЗАГРУЗИТЬ ДАННЫЕ", command=self.load_csv_data)
        load_btn.pack(anchor='w')
        
        # Фрейм для таблицы данных
        table_frame = ttk.LabelFrame(self.tab3, text="Товары", padding=10)
        table_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        # Создание Treeview для отображения данных с добавленным столбцом 'ДО'
        columns = ('Код товара', 'Название товара', 'Выход', 'ДО', 'Архив')
        self.products_tree = ttk.Treeview(table_frame, columns=columns, show='headings', height=15)
        
        # Настройка заголовков
        self.products_tree.heading('Код товара', text='Код товара')
        self.products_tree.heading('Название товара', text='Название товара')  
        self.products_tree.heading('Выход', text='Выход')
        self.products_tree.heading('ДО', text='ДО')
        self.products_tree.heading('Архив', text='Архив')
        
        # Настройка ширины колонок
        self.products_tree.column('Код товара', width=100)
        self.products_tree.column('Название товара', width=300)
        self.products_tree.column('Выход', width=80)
        self.products_tree.column('ДО', width=100)
        self.products_tree.column('Архив', width=80)
        
        # Скроллбар для таблицы
        scrollbar = ttk.Scrollbar(table_frame, orient='vertical', command=self.products_tree.yview)
        self.products_tree.configure(yscrollcommand=scrollbar.set)
        
        # Размещение таблицы и скроллбара
        self.products_tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        
        # Привязка событий - обработка кликов по колонкам
        self.products_tree.bind('<Double-Button-1>', self.on_treeview_double_click)
        
        # Загрузка данных при открытии вкладки
        self.load_products_data()
        

    def create_weekly_excel_report(self, year, week):
        """Создание Excel отчета по неделе с правильной обработкой типов данных [web:427]"""
        try:
            # Вычисление дат недели
            jan_1 = datetime(year, 1, 1)
            week_1_start = jan_1 - timedelta(days=jan_1.weekday())
            week_start = week_1_start + timedelta(weeks=week-1)
            week_end = week_start + timedelta(days=6)
            
            self.logger.info(f"Формирование отчета за {week} неделю {year} года ({week_start.date()} - {week_end.date()})")
            
            # Проверка подключения к БД
            if not self.db_connection:
                messagebox.showerror("Ошибка", "Нет подключения к базе данных")
                return
            
            # Создаем отдельный курсор для этого запроса
            cursor = self.db_connection.cursor()
            
            try:
                # Преобразуем даты в строки
                week_start_str = week_start.strftime('%Y-%m-%d')
                week_end_str = week_end.strftime('%Y-%m-%d')
                
                # Проверяем существование таблицы Points
                points_cursor = self.db_connection.cursor()
                points_exist = False
                try:
                    points_cursor.execute("SELECT COUNT(*) FROM Points")
                    result = points_cursor.fetchone()
                    points_exist = True
                    self.logger.info("Таблица Points найдена")
                except:
                    self.logger.info("Таблица Points не найдена")
                finally:
                    points_cursor.close()
                
                # Основной запрос
                if points_exist:
                    query = """
                        SELECT o.order_date, o.point_id, 
                               ISNULL(p.point_name, 'Подразделение ' + CAST(o.point_id AS NVARCHAR(10))) as point_name,
                               o.product_code, o.product_name, o.quantity
                        FROM Orders o
                        LEFT JOIN Points p ON o.point_id = p.point_id
                        WHERE o.order_date >= ? AND o.order_date <= ? AND o.quantity > 0
                        ORDER BY o.product_code, o.point_id, o.order_date
                    """
                else:
                    query = """
                        SELECT order_date, point_id, 
                               'Подразделение ' + CAST(point_id AS NVARCHAR(10)) as point_name,
                               product_code, product_name, quantity
                        FROM Orders
                        WHERE order_date >= ? AND order_date <= ? AND quantity > 0
                        ORDER BY product_code, point_id, order_date
                    """
                
                self.logger.info(f"Выполняем запрос с параметрами: {week_start_str} - {week_end_str}")
                
                cursor.execute(query, (week_start_str, week_end_str))
                raw_data = cursor.fetchall()
                
                self.logger.info(f"Получено записей: {len(raw_data)}")
                
                if not raw_data:
                    messagebox.showwarning("Нет данных", f"За {week} неделю {year} года заказов не найдено")
                    return
                
                # Конвертируем pyodbc.Row в обычные tuples
                converted_data = []
                for row in raw_data:
                    row_tuple = tuple(row)
                    converted_data.append(row_tuple)
                
                # Создание DataFrame с конвертированными данными
                df = pd.DataFrame(converted_data, columns=['order_date', 'point_id', 'point_name', 'product_code', 'product_name', 'quantity'])
                
                # ИСПРАВЛЕНИЕ: Преобразуем колонку order_date в datetime тип [web:427][web:428]
                df['order_date'] = pd.to_datetime(df['order_date'])
                
                self.logger.info(f"DataFrame создан успешно: {df.shape}")
                self.logger.info(f"Типы данных: {df.dtypes}")
                
                # ДИАГНОСТИКА: Покажем образцы данных
                self.logger.info("Образцы данных в DataFrame:")
                self.logger.info(f"Уникальные даты: {sorted(df['order_date'].dt.strftime('%Y-%m-%d').unique())}")
                self.logger.info(f"Уникальные подразделения: {sorted(df['point_name'].unique())}")
                self.logger.info(f"Уникальные товары: {sorted(df['product_code'].unique())}")
                
                # Покажем первые записи
                self.logger.info("Первые 5 записей:")
                for i, row in df.head().iterrows():
                    self.logger.info(f"  {row['order_date'].strftime('%Y-%m-%d')} | {row['point_name']} | {row['product_code']} | {row['quantity']}")
                
            finally:
                # Закрываем основной курсор
                cursor.close()
            
            # Выбор файла для сохранения
            filename = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
                title="Сохранить отчет как...",
                initialfile=f"Свод_неделя_{week}_{year}.xlsx"
            )
            
            if not filename:
                return
            
            # Создание Excel файла
            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                
                # ПЕРВАЯ ВКЛАДКА: Общий свод
                self.create_summary_sheet(df, writer, week, year, week_start, week_end)
                
                # ВТОРАЯ ВКЛАДКА: Детализация по датам
                self.create_detailed_sheet(df, writer, week, year, week_start, week_end)
            
            messagebox.showinfo("Готово", f"Отчет сохранен в файл:\n{filename}")
            self.logger.info(f"Отчет успешно сохранен: {filename}")
            
        except Exception as e:
            self.logger.error(f"Ошибка создания отчета: {e}")
            messagebox.showerror("Ошибка", f"Не удалось создать отчет: {e}")
            import traceback
            self.logger.error(f"Детали ошибки: {traceback.format_exc()}")



    def create_weekly_excel_report_v2(self, year, week):
        """Создание Excel отчета по неделе с использованием pandas.read_sql [web:366]"""
        try:
            # Вычисление дат недели
            jan_1 = datetime(year, 1, 1)
            week_1_start = jan_1 - timedelta(days=jan_1.weekday())
            week_start = week_1_start + timedelta(weeks=week-1)
            week_end = week_start + timedelta(days=6)
            
            self.logger.info(f"Формирование отчета за {week} неделю {year} года ({week_start.date()} - {week_end.date()})")
            
            # Проверка подключения к БД
            if not self.db_connection:
                messagebox.showerror("Ошибка", "Нет подключения к базе данных")
                return
            
            # Преобразуем даты в строки
            week_start_str = week_start.strftime('%Y-%m-%d')
            week_end_str = week_end.strftime('%Y-%m-%d')
            
            # Проверяем существование таблицы Points
            cursor = self.db_connection.cursor()
            points_exist = False
            try:
                cursor.execute("SELECT COUNT(*) FROM Points")
                points_exist = True
                self.logger.info("Таблица Points найдена")
            except:
                self.logger.info("Таблица Points не найдена")
            
            # Основной запрос
            if points_exist:
                query = """
                    SELECT o.order_date, o.point_id, 
                           ISNULL(p.point_name, 'Подразделение ' + CAST(o.point_id AS NVARCHAR(10))) as point_name,
                           o.product_code, o.product_name, o.quantity
                    FROM Orders o
                    LEFT JOIN Points p ON o.point_id = p.point_id
                    WHERE o.order_date >= ? AND o.order_date <= ? AND o.quantity > 0
                    ORDER BY o.product_code, o.point_id, o.order_date
                """
            else:
                query = """
                    SELECT order_date, point_id, 
                           'Подразделение ' + CAST(point_id AS NVARCHAR(10)) as point_name,
                           product_code, product_name, quantity
                    FROM Orders
                    WHERE order_date >= ? AND order_date <= ? AND quantity > 0
                    ORDER BY product_code, point_id, order_date
                """
            
            self.logger.info(f"Используем pandas.read_sql для выполнения запроса")
            
            # ЛУЧШЕЕ РЕШЕНИЕ: Используем pandas.read_sql [web:366][web:398]
            df = pd.read_sql(query, self.db_connection, params=(week_start_str, week_end_str))
            
            self.logger.info(f"DataFrame создан через pandas.read_sql: {df.shape}")
            self.logger.info(f"Колонки: {list(df.columns)}")
            
            if df.empty:
                messagebox.showwarning("Нет данных", f"За {week} неделю {year} года заказов не найдено")
                return
            
            # Выбор файла для сохранения
            filename = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
                title="Сохранить отчет как...",
                initialfile=f"Свод_неделя_{week}_{year}.xlsx"
            )
            
            if not filename:
                return
            
            # Создание Excel файла
            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                
                # ПЕРВАЯ ВКЛАДКА: Общий свод
                self.create_summary_sheet(df, writer, week, year, week_start, week_end)
                
                # ВТОРАЯ ВКЛАДКА: Детализация по датам
                self.create_detailed_sheet(df, writer, week, year, week_start, week_end)
            
            messagebox.showinfo("Готово", f"Отчет сохранен в файл:\n{filename}")
            self.logger.info(f"Отчет успешно сохранен: {filename}")
            
        except Exception as e:
            self.logger.error(f"Ошибка создания отчета: {e}")
            messagebox.showerror("Ошибка", f"Не удалось создать отчет: {e}")
            import traceback
            self.logger.error(f"Детали ошибки: {traceback.format_exc()}")

    def update_system_stats(self, stats_frame):
        """Обновление статистики системы с правильным управлением курсорами [web:409]"""
        # Очищаем предыдущие виджеты
        for widget in stats_frame.winfo_children():
            widget.destroy()
        
        try:
            # Проверка подключения к БД
            if not self.db_connection:
                ttk.Label(stats_frame, text="Нет подключения к базе данных", 
                         font=('Arial', 9), foreground='red').pack(anchor='w')
                return
            
            # ИСПРАВЛЕНИЕ: Используем отдельные курсоры для каждого запроса [web:409]
            stats_data = {}
            
            # Проверяем, что подключение активно
            test_cursor = self.db_connection.cursor()
            try:
                test_cursor.execute("SELECT 1")
                test_cursor.fetchone()
            except:
                ttk.Label(stats_frame, text="Подключение к БД неактивно", 
                         font=('Arial', 9), foreground='red').pack(anchor='w')
                return
            finally:
                test_cursor.close()  # ВАЖНО: закрываем курсор
            
            # Статистика товаров (если есть таблица Products)
            try:
                products_cursor = self.db_connection.cursor()
                try:
                    products_cursor.execute("SELECT COUNT(*) FROM Products WHERE archive_flag = 0")
                    stats_data['active_products'] = products_cursor.fetchone()[0]
                    
                    products_cursor.execute("SELECT COUNT(*) FROM Products WHERE archive_flag = 1")  
                    stats_data['archived_products'] = products_cursor.fetchone()[0]
                except:
                    stats_data['active_products'] = "Таблица не найдена"
                    stats_data['archived_products'] = "Таблица не найдена"
                finally:
                    products_cursor.close()
            except:
                stats_data['active_products'] = "Ошибка"
                stats_data['archived_products'] = "Ошибка"
            
            # Статистика подразделений (если есть таблица Points)
            try:
                points_cursor = self.db_connection.cursor()
                try:
                    points_cursor.execute("SELECT COUNT(*) FROM Points")
                    stats_data['total_points'] = points_cursor.fetchone()[0]
                except:
                    # Считаем уникальные point_id из Orders
                    points_cursor.execute("SELECT COUNT(DISTINCT point_id) FROM Orders")
                    stats_data['total_points'] = points_cursor.fetchone()[0]
                finally:
                    points_cursor.close()
            except:
                stats_data['total_points'] = "Ошибка"
            
            # Статистика заказов
            try:
                orders_cursor = self.db_connection.cursor()
                try:
                    # Заказы за последнюю неделю
                    week_ago = datetime.now() - timedelta(days=7)
                    week_ago_str = week_ago.strftime('%Y-%m-%d')
                    
                    orders_cursor.execute("SELECT COUNT(*) FROM Orders WHERE order_date >= ?", (week_ago_str,))
                    stats_data['recent_orders'] = orders_cursor.fetchone()[0]
                    
                    # Общее количество заказов
                    orders_cursor.execute("SELECT COUNT(*) FROM Orders")
                    stats_data['total_orders'] = orders_cursor.fetchone()[0]
                finally:
                    orders_cursor.close()
            except:
                stats_data['recent_orders'] = "Ошибка"
                stats_data['total_orders'] = "Ошибка"
            
            # Отображение статистики
            stats_text = f"""Активных товаров: {stats_data.get('active_products', 'N/A')}
Архивных товаров: {stats_data.get('archived_products', 'N/A')}
Подразделений: {stats_data.get('total_points', 'N/A')}
Всего заказов: {stats_data.get('total_orders', 'N/A')}
Заказов за неделю: {stats_data.get('recent_orders', 'N/A')}"""
            
            stats_label = ttk.Label(stats_frame, text=stats_text, font=('Arial', 9), foreground='green')
            stats_label.pack(anchor='w')
            
        except Exception as e:
            self.logger.error(f"Ошибка получения статистики: {e}")
            ttk.Label(stats_frame, text=f"Ошибка получения статистики: {str(e)[:50]}", 
                     font=('Arial', 9), foreground='red').pack(anchor='w')




                
    def create_parameters_tab(self):
        """Создание вкладки параметров и отчетов с правильным порядком инициализации"""
        # Создание вкладки
        self.tab1 = ttk.Frame(self.notebook)
        self.notebook.add(self.tab1, text="Параметры и отчеты")
        
        # Основной контейнер с прокруткой
        canvas = tk.Canvas(self.tab1)
        scrollbar = ttk.Scrollbar(self.tab1, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Состояние системы
        status_frame = ttk.LabelFrame(scrollable_frame, text="Состояние системы", padding=10)
        status_frame.pack(fill='x', padx=10, pady=5)
        
        # Информация о подключении к БД
        self.db_status_label = ttk.Label(status_frame, text="База данных: Проверка...")
        self.db_status_label.pack(anchor='w')
        
        # Текущая дата и время
        current_date = datetime.now()
        russian_date = f"{current_date.day}-{self.russian_months[current_date.month-1]}-{current_date.year}"
        self.date_label = ttk.Label(status_frame, text=f"Текущая дата: {russian_date}")
        self.date_label.pack(anchor='w')
        
        # Текущая неделя
        current_week = current_date.isocalendar()[1]
        current_year = current_date.year
        self.week_label = ttk.Label(status_frame, text=f"Текущая неделя: {current_week} ({current_year} год)")
        self.week_label.pack(anchor='w')
        
        # Кнопка обновления статуса
        refresh_btn = ttk.Button(status_frame, text="Обновить статус", command=self.refresh_status)
        refresh_btn.pack(anchor='w', pady=(10, 0))
        
        # Отчеты
        reports_frame = ttk.LabelFrame(scrollable_frame, text="Формирование отчетов", padding=10)
        reports_frame.pack(fill='x', padx=10, pady=5)
        
        # Кнопка для свода данных на неделю
        weekly_report_btn = ttk.Button(reports_frame, 
                                      text="Получить свод данных на неделю",
                                      command=self.generate_weekly_report,
                                      width=40)
        weekly_report_btn.pack(pady=5, anchor='w')
        
        ttk.Label(reports_frame, 
                 text="Формирует Excel отчет с двумя вкладками:\n• Общий свод заказов по товарам и подразделениям\n• Детализация по датам недели",
                 font=('Arial', 9, 'italic')).pack(anchor='w', pady=(0, 10))
        
        # Статистика системы (создаем фрейм, но заполним позже)
        self.stats_frame = ttk.LabelFrame(scrollable_frame, text="Статистика системы", padding=10)
        self.stats_frame.pack(fill='x', padx=10, pady=5)
        
        # ИСПРАВЛЕНИЕ: Статистику обновим после установления подключения к БД
        ttk.Label(self.stats_frame, text="Ожидание подключения к БД...", 
                 font=('Arial', 9), foreground='orange').pack(anchor='w')
        
        # Размещение canvas и scrollbar
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
                   
                    
    def check_database_connection(self):
        """Проверка подключения к базе данных с созданием нужных таблиц"""
        try:
            server = self.config.get('DATABASE', 'server', fallback='localhost')
            database = self.config.get('DATABASE', 'database', fallback='TestDB')
            username = self.config.get('DATABASE', 'username', fallback='')
            password = self.config.get('DATABASE', 'password', fallback='')
            driver = self.config.get('DATABASE', 'driver', fallback='ODBC Driver 17 for SQL Server')
            
            conn_str = f'DRIVER={{{driver}}};SERVER={server};DATABASE={database};UID={username};PWD={password}'
            
            if self.db_connection:
                self.db_connection.close()
            self.db_connection = pyodbc.connect(conn_str, timeout=5)
            
            # Создаем нужные таблицы если их нет
            #self.create_orders_table_if_not_exists()
            
            # Обновление статуса в первой вкладке
            if hasattr(self, 'db_status_label'):
                self.db_status_label.config(text="База данных: ✓ Подключена", foreground='green')
            
            # Обновляем статистику ПОСЛЕ установления подключения
            if hasattr(self, 'stats_frame'):
                self.update_system_stats(self.stats_frame)
            
            self.logger.info("Подключение к базе данных установлено")
            
        except Exception as e:
            if hasattr(self, 'db_status_label'):
                self.db_status_label.config(text="База данных: ✗ Ошибка подключения", foreground='red')
            
            if hasattr(self, 'stats_frame'):
                self.update_system_stats(self.stats_frame)
            
            self.logger.error(f"Ошибка подключения к базе данных: {e}")
            messagebox.showerror("Ошибка БД", f"Не удалось подключиться к базе данных:\n{e}")

     
    
    def refresh_status(self):
        """Обновление статуса системы"""
        try:
            # Перепроверка подключения к БД
            self.check_database_connection()
            
            # Обновление текущей даты и недели
            current_date = datetime.now()
            russian_date = f"{current_date.day}-{self.russian_months[current_date.month-1]}-{current_date.year}"
            self.date_label.config(text=f"Текущая дата: {russian_date}")
            
            current_week = current_date.isocalendar()[1]
            current_year = current_date.year
            self.week_label.config(text=f"Текущая неделя: {current_week} ({current_year} год)")
            
            self.logger.info("Статус системы обновлен")
            
        except Exception as e:
            self.logger.error(f"Ошибка обновления статуса: {e}")
            messagebox.showerror("Ошибка", f"Ошибка обновления статуса: {e}")


  
    def open_calendar_management_window(self, selected_date):
        """Открытие окна управления календарным днем с компактным календарем и подсветкой"""
        # Создание модального окна
        calendar_window = tk.Toplevel(self.root)
        russian_date = f"{selected_date.day}-{self.russian_months[selected_date.month-1]}-{selected_date.year}"
        calendar_window.title(f"Управление днем - {russian_date}")
        calendar_window.geometry("900x700")
        calendar_window.transient(self.root)
        calendar_window.grab_set()
        
        # Центрирование окна
        calendar_window.update_idletasks()
        x = (calendar_window.winfo_screenwidth() // 2) - (450)
        y = (calendar_window.winfo_screenheight() // 2) - (350)
        calendar_window.geometry(f"900x700+{x}+{y}")
        
        # Настройка весов для правильного изменения размеров
        calendar_window.columnconfigure(0, weight=1)
        calendar_window.rowconfigure(2, weight=1)  # Основная область с товарами будет растягиваться
        
        # Заголовок
        title_label = ttk.Label(calendar_window, 
                               text=f"Управление календарным днем - {russian_date}",
                               font=('Arial', 14, 'bold'),
                               justify='center')
        title_label.grid(row=0, column=0, pady=5, sticky='ew')
        
        # Фрейм для компактного календаря (10% высоты)
        calendar_frame = ttk.LabelFrame(calendar_window, text="Календарь", padding=5)
        calendar_frame.grid(row=1, column=0, sticky='ew', padx=10, pady=5)
        calendar_frame.columnconfigure(0, weight=1)
        calendar_frame.columnconfigure(1, weight=1)
        
        # Создание двух компактных календарей - текущий и следующий месяц
        try:
            # Текущий месяц
            current_cal = Calendar(calendar_frame,
                                  selectmode='day',
                                  year=selected_date.year,
                                  month=selected_date.month,
                                  day=selected_date.day,
                                  date_pattern='dd.mm.yyyy',
                                  background='white',
                                  foreground='black',
                                  selectbackground='blue',
                                  selectforeground='white',
                                  font=('Arial', 8),  # Маленький шрифт для компактности
                                  locale='ru_RU')
            current_cal.grid(row=0, column=0, padx=5, pady=5, sticky='nsew')
            
            # Следующий месяц
            next_month = selected_date.month + 1 if selected_date.month < 12 else 1
            next_year = selected_date.year if selected_date.month < 12 else selected_date.year + 1
            
            next_cal = Calendar(calendar_frame,
                               selectmode='day',
                               year=next_year,
                               month=next_month,
                               day=1,
                               date_pattern='dd.mm.yyyy',
                               background='white',
                               foreground='black',
                               selectbackground='blue',
                               selectforeground='white',
                               font=('Arial', 8),  # Маленький шрифт для компактности
                               locale='ru_RU')
            next_cal.grid(row=0, column=1, padx=5, pady=5, sticky='nsew')
            
        except:
            # Fallback без локализации
            current_cal = Calendar(calendar_frame,
                                  selectmode='day',
                                  year=selected_date.year,
                                  month=selected_date.month,
                                  day=selected_date.day,
                                  date_pattern='dd.mm.yyyy',
                                  background='white',
                                  foreground='black',
                                  selectbackground='blue',
                                  selectforeground='white',
                                  font=('Arial', 8))
            current_cal.grid(row=0, column=0, padx=5, pady=5, sticky='nsew')
            
            next_month = selected_date.month + 1 if selected_date.month < 12 else 1
            next_year = selected_date.year if selected_date.month < 12 else selected_date.year + 1
            
            next_cal = Calendar(calendar_frame,
                               selectmode='day',
                               year=next_year,
                               month=next_month,
                               day=1,
                               date_pattern='dd.mm.yyyy',
                               background='white',
                               foreground='black',
                               selectbackground='blue',
                               selectforeground='white',
                               font=('Arial', 8))
            next_cal.grid(row=0, column=1, padx=5, pady=5, sticky='nsew')
        
        # Сохранение ссылок на календари для подсветки
        self.current_cal = current_cal
        self.next_cal = next_cal
        
        # Фрейм для управления товарами
        management_frame = ttk.Frame(calendar_window)
        management_frame.grid(row=2, column=0, sticky='nsew', padx=10, pady=5)
        management_frame.columnconfigure(0, weight=1)
        management_frame.rowconfigure(1, weight=1)
        
        # Кнопка добавления товара
        add_button = ttk.Button(management_frame, text="Добавить товар", 
                               command=lambda: self.open_add_product_dialog(selected_date, calendar_window))
        add_button.grid(row=0, column=0, sticky='w', pady=5)
        
        # Фрейм для списка товаров на этот день
        items_frame = ttk.LabelFrame(management_frame, text=f"Товары на {russian_date}", padding=10)
        items_frame.grid(row=1, column=0, sticky='nsew', pady=5)
        items_frame.columnconfigure(0, weight=1)
        items_frame.rowconfigure(0, weight=1)
        
        # Список товаров с обработкой выбора для подсветки
        self.calendar_listbox = tk.Listbox(items_frame, height=20, font=('Arial', 11))
        scrollbar_list = ttk.Scrollbar(items_frame, orient='vertical', command=self.calendar_listbox.yview)
        self.calendar_listbox.configure(yscrollcommand=scrollbar_list.set)
        
        # Размещение списка и скроллбара
        self.calendar_listbox.grid(row=0, column=0, sticky='nsew')
        scrollbar_list.grid(row=0, column=1, sticky='ns')
        
        # Привязка событий
        self.calendar_listbox.bind('<Double-Button-1>', 
                                 lambda event: self.remove_calendar_item(selected_date, calendar_window))
        
        # Обработка выбора товара для подсветки дат
        self.calendar_listbox.bind('<<ListboxSelect>>', 
                                 lambda event: self.highlight_product_dates(selected_date))
        
        # Загрузка товаров для этого дня
        self.load_calendar_items(selected_date)
        
        # Информационная надпись
        info_label = ttk.Label(calendar_window, 
                              text="Выберите товар из списка для подсветки дней • Двойной клик по товару для удаления",
                              font=('Arial', 9, 'italic'))
        info_label.grid(row=3, column=0, pady=5)
        
        # Кнопка закрытия
        ttk.Button(calendar_window, text="Закрыть", 
                  command=calendar_window.destroy).grid(row=4, column=0, pady=10)

    def highlight_product_dates(self, selected_date):
        """Подсветка дат в календаре для выбранного товара"""
        selection = self.calendar_listbox.curselection()
        if not selection:
            # Очистить все подсветки если ничего не выбрано
            self.clear_calendar_highlights()
            return
        
        selected_item = self.calendar_listbox.get(selection[0])
        try:
            # Извлечение кода товара из строки
            product_code = int(selected_item.split(' - ')[0])
            
            # Получение всех дат для этого товара в текущем и следующем месяце
            highlight_dates = self.get_product_dates_for_months(product_code, selected_date)
            
            # Очистка предыдущих подсветок
            self.clear_calendar_highlights()
            
            # Подсветка дат в календарях
            for date_to_highlight in highlight_dates:
                # Определение в какой календарь добавлять подсветку
                if date_to_highlight.month == selected_date.month and date_to_highlight.year == selected_date.year:
                    # Текущий месяц
                    try:
                        self.current_cal.calevent_create(date_to_highlight, f'Товар {product_code}', 'highlight')
                        self.current_cal.tag_config('highlight', background='yellow', foreground='black')
                    except Exception as e:
                        self.logger.debug(f"Не удалось подсветить дату {date_to_highlight}: {e}")
                else:
                    # Следующий месяц
                    try:
                        self.next_cal.calevent_create(date_to_highlight, f'Товар {product_code}', 'highlight')
                        self.next_cal.tag_config('highlight', background='yellow', foreground='black')
                    except Exception as e:
                        self.logger.debug(f"Не удалось подсветить дату {date_to_highlight}: {e}")
            
            self.logger.info(f"Подсвечено {len(highlight_dates)} дат для товара {product_code}")
            
        except Exception as e:
            self.logger.error(f"Ошибка подсветки дат: {e}")

    def clear_calendar_highlights(self):
        """Очистка всех подсветок в календарях"""
        try:
            # Удаление всех событий с тегом 'highlight' из обоих календарей
            if hasattr(self, 'current_cal'):
                events = self.current_cal.get_calevents(tag='highlight')
                for event in events:
                    self.current_cal.calevent_remove(event)
                    
            if hasattr(self, 'next_cal'):
                events = self.next_cal.get_calevents(tag='highlight')  
                for event in events:
                    self.next_cal.calevent_remove(event)
                    
        except Exception as e:
            self.logger.debug(f"Ошибка очистки подсветок: {e}")


    def open_add_product_dialog(self, selected_date, parent_window):
        """Открытие диалога добавления товара в календарь с поддержкой массового ввода"""
        # Создание модального окна
        add_window = tk.Toplevel(parent_window)
        add_window.title("Добавление товаров в календарь")
        add_window.geometry("600x600")
        add_window.transient(parent_window)
        add_window.grab_set()
        
        # Центрирование окна
        add_window.update_idletasks()
        x = (add_window.winfo_screenwidth() // 2) - (300)
        y = (add_window.winfo_screenheight() // 2) - (300)
        add_window.geometry(f"600x600+{x}+{y}")
        
        # Заголовок
        title_label = ttk.Label(add_window, 
                               text="Добавление товаров в календарь",
                               font=('Arial', 12, 'bold'))
        title_label.pack(pady=10)
        
        # Notebook для выбора режима ввода
        input_notebook = ttk.Notebook(add_window)
        input_notebook.pack(fill='both', expand=True, padx=20, pady=5)
        
        # Вкладка 1: Один товар
        single_frame = ttk.Frame(input_notebook)
        input_notebook.add(single_frame, text="Один товар")
        
        ttk.Label(single_frame, text="Код товара:").pack(pady=5)
        code_entry = ttk.Entry(single_frame, font=('Arial', 11))
        code_entry.pack(fill='x', padx=20)
        
        # Вкладка 2: Массовый ввод [web:116]
        bulk_frame = ttk.Frame(input_notebook)
        input_notebook.add(bulk_frame, text="Массовый ввод")
        
        ttk.Label(bulk_frame, text="Коды товаров (через запятую или с новой строки):").pack(pady=5)
        
        bulk_text_frame = ttk.Frame(bulk_frame)
        bulk_text_frame.pack(fill='both', expand=True, padx=20, pady=5)
        
        bulk_codes_text = tk.Text(bulk_text_frame, height=8, font=('Arial', 10))
        bulk_scrollbar = ttk.Scrollbar(bulk_text_frame, orient='vertical', command=bulk_codes_text.yview)
        bulk_codes_text.configure(yscrollcommand=bulk_scrollbar.set)
        
        bulk_codes_text.pack(side='left', fill='both', expand=True)
        bulk_scrollbar.pack(side='right', fill='y')
        
        # Режимы добавления
        mode_frame = ttk.LabelFrame(add_window, text="Режим добавления", padding=10)
        mode_frame.pack(fill='x', padx=20, pady=5)
        
        mode_var = tk.StringVar(value="single")
        ttk.Radiobutton(mode_frame, text="Только текущий день", 
                       variable=mode_var, value="single").pack(anchor='w')
        ttk.Radiobutton(mode_frame, text="Еженедельно", 
                       variable=mode_var, value="weekly").pack(anchor='w')
        ttk.Radiobutton(mode_frame, text="Период", 
                       variable=mode_var, value="period").pack(anchor='w')
        
        # Дни недели для еженедельного режима
        days_frame = ttk.LabelFrame(add_window, text="Дни недели (для еженедельного режима)", padding=10)
        days_frame.pack(fill='x', padx=20, pady=5)
        
        days_vars = {}
        day_names = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
        days_row = ttk.Frame(days_frame)
        days_row.pack()
        
        for i, day in enumerate(day_names):
            var = tk.BooleanVar()
            ttk.Checkbutton(days_row, text=day, variable=var).pack(side='left', padx=5)
            days_vars[i] = var
        
        # Период - выбор дат
        period_frame = ttk.LabelFrame(add_window, text="Период (для режима 'Период')", padding=10)
        period_frame.pack(fill='x', padx=20, pady=5)
        
        period_row = ttk.Frame(period_frame)
        period_row.pack()
        
        ttk.Label(period_row, text="От:").pack(side='left', padx=5)
        try:
            date_from = DateEntry(period_row, locale='ru_RU', date_pattern='dd.mm.yyyy')
        except:
            date_from = DateEntry(period_row, date_pattern='dd.mm.yyyy')
        date_from.pack(side='left', padx=5)
        date_from.set_date(selected_date)
        
        ttk.Label(period_row, text="  До:").pack(side='left', padx=5)
        try:
            date_to = DateEntry(period_row, locale='ru_RU', date_pattern='dd.mm.yyyy')
        except:
            date_to = DateEntry(period_row, date_pattern='dd.mm.yyyy')
        date_to.pack(side='left', padx=5)
        
        # Установка последнего дня месяца по умолчанию
        last_day_of_month = datetime(selected_date.year, selected_date.month, 
                                    cal.monthrange(selected_date.year, selected_date.month)[1])
        date_to.set_date(last_day_of_month)
        
        def get_product_codes():
            """Получение списка кодов товаров в зависимости от выбранной вкладки"""
            current_tab = input_notebook.tab(input_notebook.select(), "text")
            
            if current_tab == "Один товар":
                code = code_entry.get().strip()
                if not code:
                    return []
                try:
                    return [int(code)]
                except ValueError:
                    messagebox.showerror("Ошибка", "Код товара должен быть числом")
                    return []
            else:  # Массовый ввод
                input_text = bulk_codes_text.get("1.0", tk.END).strip()
                if not input_text:
                    return []
                
                # Парсинг кодов [web:200]
                codes = []
                lines = input_text.split('\n')
                
                for line in lines:
                    line = line.strip()
                    if not line:
                        continue
                        
                    if ',' in line:
                        comma_codes = [code.strip() for code in line.split(',')]
                        codes.extend(comma_codes)
                    else:
                        codes.append(line)
                
                # Валидация кодов
                valid_codes = []
                for code in codes:
                    code = code.strip()
                    if not code:
                        continue
                    try:
                        valid_codes.append(int(code))
                    except ValueError:
                        continue
                
                return valid_codes
        
        def add_products_to_calendar():
            """Функция добавления товаров в календарь"""
            product_codes = get_product_codes()
            
            if not product_codes:
                messagebox.showerror("Ошибка", "Введите коды товаров")
                return
            
            mode = mode_var.get()
            total_added = 0
            errors = []
            
            for product_code in product_codes:
                try:
                    # Проверка существования товара и его параметров
                    if not self.validate_product_for_calendar(product_code, selected_date):
                        errors.append(f"{product_code}: не прошел валидацию")
                        continue
                    
                    dates_to_add = []
                    
                    if mode == "single":
                        dates_to_add = [selected_date]
                        
                    elif mode == "weekly":
                        # Получение выбранных дней недели
                        selected_weekdays = []
                        for weekday, var in days_vars.items():
                            if var.get():
                                selected_weekdays.append(weekday)
                        
                        if not selected_weekdays:
                            errors.append(f"{product_code}: не выбраны дни недели")
                            continue
                        
                        # Генерация дат для выбранных дней недели в текущем месяце
                        dates_to_add = self.generate_weekly_dates(selected_date, selected_weekdays, product_code)
                        
                    elif mode == "period":
                        start_date = date_from.get_date()
                        end_date = date_to.get_date()
                        
                        if start_date > end_date:
                            errors.append(f"{product_code}: дата 'от' больше даты 'до'")
                            continue
                        
                        # Генерация дат для периода
                        dates_to_add = self.generate_period_dates(start_date, end_date, product_code)
                    
                    # Добавление товара в базу данных
                    added_count = self.add_product_to_calendar_db(product_code, dates_to_add)
                    total_added += added_count
                    
                    if added_count == 0:
                        errors.append(f"{product_code}: уже существует на выбранные даты")
                        
                except Exception as e:
                    errors.append(f"{product_code}: {str(e)}")
            
            # Результат
            result_msg = f"Добавлено записей: {total_added}"
            if errors:
                result_msg += f"\n\nОшибки ({len(errors)}):\n" + "\n".join(errors[:10])
                if len(errors) > 10:
                    result_msg += f"\n... и еще {len(errors)-10}"
            
            messagebox.showinfo("Результат", result_msg)
            
            if total_added > 0:
                # Обновление списка товаров
                self.load_calendar_items(selected_date)
                add_window.destroy()
        
        # Кнопки
        buttons_frame = ttk.Frame(add_window)
        buttons_frame.pack(pady=20)
        
        ttk.Button(buttons_frame, text="Добавить", command=add_products_to_calendar).pack(side='left', padx=5)
        ttk.Button(buttons_frame, text="Отмена", command=add_window.destroy).pack(side='left', padx=5)



    def generate_weekly_dates(self, selected_date, selected_weekdays, product_code):
        """Генерация дат для еженедельного режима"""
        dates = []
        
        # Получение крайней даты товара
        due_date = self.get_product_due_date(product_code)
        
        # Правильная обработка типа selected_date
        if hasattr(selected_date, 'date'):
            # Если это datetime объект
            date_obj = selected_date.date()
        else:
            # Если это уже date объект
            date_obj = selected_date
        
        # Начало и конец месяца
        start_of_month = datetime(date_obj.year, date_obj.month, 1).date()
        end_of_month = datetime(date_obj.year, date_obj.month, 
                               cal.monthrange(date_obj.year, date_obj.month)[1]).date()
        
        # Определение текущей недели
        current_week_start = date_obj - timedelta(days=date_obj.weekday())
        
        # Генерация дат начиная с текущей недели
        current_date = max(current_week_start, start_of_month)
        
        while current_date <= end_of_month:
            weekday = current_date.weekday()  # 0=Пн, 1=Вт, ..., 6=Вс
            
            if weekday in selected_weekdays:
                # Проверка крайней даты
                if due_date is None or current_date <= due_date.date():
                    dates.append(current_date)
            
            current_date += timedelta(days=1)
        
        return dates

    def generate_period_dates(self, start_date, end_date, product_code):
        """Генерация дат для периода"""
        dates = []
        
        # Получение крайней даты товара
        due_date = self.get_product_due_date(product_code)
        
        # Правильная обработка типов дат
        if hasattr(start_date, 'date'):
            start_date_obj = start_date.date()
        else:
            start_date_obj = start_date
            
        if hasattr(end_date, 'date'):
            end_date_obj = end_date.date()
        else:
            end_date_obj = end_date
        
        current_date = start_date_obj
        while current_date <= end_date_obj:
            # Проверка крайней даты
            if due_date is None or current_date <= due_date.date():
                dates.append(current_date)
            current_date += timedelta(days=1)
        
        return dates


    def get_product_due_date(self, product_code):
        """Получение крайней даты товара"""
        try:
            cursor = self.db_connection.cursor()
            cursor.execute("SELECT due_date FROM Products WHERE product_code = ?", (product_code,))
            result = cursor.fetchone()
            if result and result[0]:
                # Возвращаем объект datetime из базы данных
                return result[0]
            else:
                return None
        except Exception as e:
            self.logger.error(f"Ошибка получения крайней даты для товара {product_code}: {e}")
            return None



    def add_product_to_calendar_db(self, product_code, dates):
        """Добавление товара в базу данных календаря"""
        if not self.db_connection:
            return 0
        
        added_count = 0
        try:
            cursor = self.db_connection.cursor()
            
            for date in dates:
                try:
                    # Преобразование даты в строку для SQL Server
                    if hasattr(date, 'strftime'):
                        date_string = date.strftime('%Y-%m-%d')
                    else:
                        date_string = str(date)
                    
                    # Проверка существования записи
                    cursor.execute("""
                        SELECT COUNT(*) FROM CalendarItems 
                        WHERE calendar_date = ? AND product_code = ?
                    """, (date_string, product_code))
                    
                    if cursor.fetchone()[0] == 0:
                        # Добавление новой записи
                        cursor.execute("""
                            INSERT INTO CalendarItems (calendar_date, product_code) 
                            VALUES (?, ?)
                        """, (date_string, product_code))
                        added_count += 1
                        
                except Exception as e:
                    self.logger.error(f"Ошибка добавления товара {product_code} на дату {date}: {e}")
                    continue
            
            self.db_connection.commit()
            self.logger.info(f"Добавлено {added_count} записей в календарь для товара {product_code}")
            
        except Exception as e:
            self.logger.error(f"Ошибка добавления товара в календарь: {e}")
            
        return added_count

    def load_calendar_items(self, selected_date):
        """Загрузка товаров для выбранной даты"""
        if not self.db_connection:
            return
        
        try:
            # Очистка списка
            self.calendar_listbox.delete(0, tk.END)
            
            cursor = self.db_connection.cursor()
            
            # Преобразование даты в строку для SQL Server
            if hasattr(selected_date, 'strftime'):
                date_string = selected_date.strftime('%Y-%m-%d')
            else:
                date_string = str(selected_date)
                
            cursor.execute("""
                SELECT ci.product_code, p.product_name 
                FROM CalendarItems ci
                JOIN Products p ON ci.product_code = p.product_code
                WHERE ci.calendar_date = ?
                ORDER BY ci.product_code
            """, (date_string,))
            
            for row in cursor.fetchall():
                item_text = f"{row.product_code} - {row.product_name}"
                self.calendar_listbox.insert(tk.END, item_text)
                
        except Exception as e:
            self.logger.error(f"Ошибка загрузки товаров календаря: {e}")

    def remove_calendar_item(self, selected_date, parent_window):
        """Удаление товара из календаря"""
        selection = self.calendar_listbox.curselection()
        if not selection:
            return
        
        selected_item = self.calendar_listbox.get(selection[0])
        # Извлечение кода товара из строки
        try:
            product_code = int(selected_item.split(' - ')[0])
        except:
            messagebox.showerror("Ошибка", "Не удалось определить код товара")
            return
        
        # Подтверждение удаления
        result = messagebox.askyesno("Подтверждение", 
            f"Удалить товар {selected_item} из календаря на {selected_date.strftime('%d.%m.%Y')}?")
        
        if result:
            try:
                cursor = self.db_connection.cursor()
                
                # Преобразование даты в строку для SQL Server
                if hasattr(selected_date, 'strftime'):
                    date_string = selected_date.strftime('%Y-%m-%d')
                else:
                    date_string = str(selected_date)
                    
                cursor.execute("""
                    DELETE FROM CalendarItems 
                    WHERE calendar_date = ? AND product_code = ?
                """, (date_string, product_code))
                
                self.db_connection.commit()
                
                # Обновление списка
                self.load_calendar_items(selected_date)
                
                messagebox.showinfo("Успех", "Товар удален из календаря")
                
            except Exception as e:
                self.logger.error(f"Ошибка удаления товара из календаря: {e}")
                messagebox.showerror("Ошибка", f"Не удалось удалить товар: {e}")

    def get_product_dates_for_months(self, product_code, selected_date):
        """Получение всех дат товара для текущего и следующего месяца"""
        if not self.db_connection:
            return []
        
        try:
            cursor = self.db_connection.cursor()
            
            # Определение границ для двух месяцев
            current_month_start = datetime(selected_date.year, selected_date.month, 1).date()
            
            # Следующий месяц
            if selected_date.month == 12:
                next_month_start = datetime(selected_date.year + 1, 1, 1).date()
                next_month_end = datetime(selected_date.year + 1, 1, 31).date()
            else:
                next_month_start = datetime(selected_date.year, selected_date.month + 1, 1).date()
                try:
                    next_month_end = datetime(selected_date.year, selected_date.month + 1, 31).date()
                except:
                    next_month_end = datetime(selected_date.year, selected_date.month + 1, 30).date()
            
            # Преобразование дат в строки для SQL Server
            start_string = current_month_start.strftime('%Y-%m-%d')
            end_string = next_month_end.strftime('%Y-%m-%d')
            
            # Запрос всех дат товара в диапазоне двух месяцев
            query = """
                SELECT calendar_date 
                FROM CalendarItems 
                WHERE product_code = ? 
                AND calendar_date >= ? 
                AND calendar_date <= ?
                ORDER BY calendar_date
            """
            
            cursor.execute(query, (product_code, start_string, end_string))
            
            dates = []
            for row in cursor.fetchall():
                if isinstance(row[0], str):
                    # Если дата пришла как строка
                    date_obj = datetime.strptime(row[0], "%Y-%m-%d").date()
                else:
                    # Если дата пришла как объект date
                    date_obj = row[0]
                dates.append(date_obj)
            
            return dates
            
        except Exception as e:
            self.logger.error(f"Ошибка получения дат товара {product_code}: {e}")
            return []

    def validate_product_for_calendar(self, product_code, selected_date):
        """Проверка возможности добавления товара в календарь"""
        if not self.db_connection:
            messagebox.showerror("Ошибка", "Нет подключения к базе данных")
            return False
        
        try:
            cursor = self.db_connection.cursor()
            cursor.execute("""
                SELECT product_name, archive_flag, due_date 
                FROM Products 
                WHERE product_code = ?
            """, (product_code,))
            
            result = cursor.fetchone()
            if not result:
                messagebox.showerror("Ошибка", f"Товар с кодом {product_code} не найден")
                return False
            
            product_name, archive_flag, due_date = result
            
            # Проверка архивности
            if archive_flag:
                messagebox.showerror("Ошибка", f"Товар '{product_name}' помечен как архивный и не может быть добавлен в календарь")
                return False
            
            # Проверка крайней даты
            if due_date:
                # Правильная обработка типа selected_date
                if hasattr(selected_date, 'date'):
                    selected_date_obj = selected_date.date()
                else:
                    selected_date_obj = selected_date
                    
                if selected_date_obj > due_date.date():
                    messagebox.showerror("Ошибка", 
                        f"Товар '{product_name}' имеет крайний срок {due_date.strftime('%d.%m.%Y')}, "
                        f"который меньше выбранной даты {selected_date_obj.strftime('%d.%m.%Y')}")
                    return False
            
            return True
            
        except Exception as e:
            self.logger.error(f"Ошибка проверки товара {product_code}: {e}")
            messagebox.showerror("Ошибка", f"Ошибка при проверке товара: {e}")
            return False


  
    def load_products_data(self):
        """Загрузка данных о товарах из базы данных с добавленным столбцом 'ДО'"""
        if not self.db_connection:
            self.logger.warning("Попытка загрузки данных без подключения к БД")
            return
            
        try:
            self.logger.info("Загрузка данных товаров из БД")
            cursor = self.db_connection.cursor()
            cursor.execute("SELECT product_code, product_name, output_value, due_date, archive_flag FROM Products ORDER BY product_code")
            
            # Очистка текущих данных
            for item in self.products_tree.get_children():
                self.products_tree.delete(item)
            
            # Загрузка данных в таблицу
            count = 0
            for row in cursor.fetchall():
                archive_text = "Да" if row.archive_flag else "Нет"
                output_value = f"{row.output_value:.2f}" if row.output_value is not None else "0.00"
                # Безопасная обработка даты
                due_date = ""
                if row.due_date is not None:
                    try:
                        if isinstance(row.due_date, str):
                            # Если дата пришла как строка
                            parsed_date = datetime.strptime(row.due_date, "%Y-%m-%d")
                            due_date = parsed_date.strftime("%d.%m.%Y")
                        else:
                            # Если дата пришла как datetime объект
                            due_date = row.due_date.strftime("%d.%m.%Y")
                    except Exception as date_error:
                        self.logger.warning(f"Ошибка форматирования даты для товара {row.product_code}: {date_error}")
                        due_date = ""
                
                self.products_tree.insert('', 'end', values=(row.product_code, row.product_name, output_value, due_date, archive_text))
                count += 1
                
            self.logger.info(f"Загружено {count} записей товаров")
                
        except Exception as e:
            self.logger.error(f"Ошибка загрузки данных: {e}")
            messagebox.showerror("Ошибка", f"Не удалось загрузить данные: {e}")
    
    def search_products(self):
        """Улучшенный поиск товаров по частичному совпадению"""
        search_text = self.search_entry.get().strip()
        if not search_text:
            self.logger.info("Поиск с пустым запросом - загружаются все данные")
            self.load_products_data()  # Загрузить все данные если поиск пустой
            return
            
        if not self.db_connection:
            return
            
        try:
            self.logger.info(f"Поиск товаров по запросу: '{search_text}'")
            cursor = self.db_connection.cursor()
            
            # Улучшенный поиск по частичному совпадению
            if search_text.isdigit():
                # Поиск по коду товара (частичное совпадение)
                query = """SELECT product_code, product_name, output_value, due_date, archive_flag 
                          FROM Products 
                          WHERE CAST(product_code AS NVARCHAR) LIKE ? 
                          ORDER BY product_code"""
                cursor.execute(query, (f'%{search_text}%',))
                self.logger.info("Поиск по частичному совпадению кода товара")
            else:
                # Поиск по названию товара (частичное совпадение)
                query = """SELECT product_code, product_name, output_value, due_date, archive_flag 
                          FROM Products 
                          WHERE product_name LIKE ? 
                          ORDER BY product_code"""
                cursor.execute(query, (f'%{search_text}%',))
                self.logger.info("Поиск по частичному совпадению названия товара")
            
            # Очистка текущих данных
            for item in self.products_tree.get_children():
                self.products_tree.delete(item)
            
            # Загрузка найденных данных
            count = 0
            for row in cursor.fetchall():
                archive_text = "Да" if row.archive_flag else "Нет"
                output_value = f"{row.output_value:.2f}" if row.output_value is not None else "0.00"
                # Безопасная обработка даты
                due_date = ""
                if row.due_date is not None:
                    try:
                        if isinstance(row.due_date, str):
                            # Если дата пришла как строка
                            parsed_date = datetime.strptime(row.due_date, "%Y-%m-%d")
                            due_date = parsed_date.strftime("%d.%m.%Y")
                        else:
                            # Если дата пришла как datetime объект
                            due_date = row.due_date.strftime("%d.%m.%Y")
                    except Exception as date_error:
                        self.logger.warning(f"Ошибка форматирования даты для товара {row.product_code}: {date_error}")
                        due_date = ""
                        
                self.products_tree.insert('', 'end', values=(row.product_code, row.product_name, output_value, due_date, archive_text))
                count += 1
                
            self.logger.info(f"Найдено {count} товаров")
                
        except Exception as e:
            self.logger.error(f"Ошибка поиска: {e}")
            messagebox.showerror("Ошибка", f"Ошибка поиска: {e}")
    
    def on_search(self, event):
        """Поиск при вводе текста"""
        # Добавляем небольшую задержку для избежания слишком частых запросов
        self.root.after(300, self.search_products)
    
    def on_treeview_double_click(self, event):
        """Обработчик двойного клика по treeview с определением колонки"""
        # Определяем элемент и колонку
        item_id = self.products_tree.identify('item', event.x, event.y)
        column = self.products_tree.identify('column', event.x, event.y)
        
        if not item_id:
            return
            
        # Проверяем, что клик произошел по нужной колонке
        if column == '#4':  # Колонка 'ДО' (крайний срок)
            self.logger.info(f"Клик по колонке 'ДО' для товара с ID: {item_id}")
            self.open_due_date_picker(item_id)
        elif column == '#5':  # Колонка 'Архив'
            self.logger.info(f"Клик по колонке 'Архив' для товара с ID: {item_id}")
            self.toggle_archive_status_with_confirmation(item_id)
        else:
            # Клик по другим колонкам - показываем информацию
            item_values = self.products_tree.item(item_id, 'values')
            clicked_column = self.get_column_name_by_number(column)
            self.logger.info(f"Клик по колонке '{clicked_column}' для товара: {item_values[0]} - {item_values[1]}")
    
    def get_column_name_by_number(self, column):
        """Получение имени колонки по номеру"""
        column_names = {
            '#1': 'Код товара',
            '#2': 'Название товара', 
            '#3': 'Выход',
            '#4': 'ДО',
            '#5': 'Архив'
        }
        return column_names.get(column, 'Неизвестная колонка')
    
    def open_due_date_picker(self, item_id):
        """Открытие календаря для выбора крайнего срока с русской локализацией"""
        if not self.db_connection:
            return
            
        try:
            item_values = self.products_tree.item(item_id, 'values')
            product_code = item_values[0]
            product_name = item_values[1]
            current_due_date = item_values[3]  # Текущая дата ДО
            
            # Создание модального окна для выбора даты
            date_window = tk.Toplevel(self.root)
            date_window.title(f"Установка крайнего срока для товара {product_code}")
            date_window.geometry("400x350")
            date_window.transient(self.root)
            date_window.grab_set()
            
            # Центрирование окна
            date_window.update_idletasks()
            x = (date_window.winfo_screenwidth() // 2) - (200)
            y = (date_window.winfo_screenheight() // 2) - (175)
            date_window.geometry(f"400x350+{x}+{y}")
            
            # Заголовок
            title_label = ttk.Label(date_window, 
                                   text=f"Товар: {product_code}\n{product_name}",
                                   font=('Arial', 10, 'bold'),
                                   justify='center')
            title_label.pack(pady=10)
            
            # Текущая дата ДО
            if current_due_date:
                current_label = ttk.Label(date_window, text=f"Текущий крайний срок: {current_due_date}")
                current_label.pack(pady=5)
            else:
                current_label = ttk.Label(date_window, text="Крайний срок не установлен")
                current_label.pack(pady=5)
            
            # Календарь для выбора новой даты с русской локализацией
            calendar_frame = ttk.Frame(date_window)
            calendar_frame.pack(pady=10)
            
            # Определение начальной даты
            initial_date = datetime.now()
            if current_due_date:
                try:
                    initial_date = datetime.strptime(current_due_date, "%d.%m.%Y")
                except:
                    pass
            
            # Создание календаря с русскими названиями
            try:
                # Попытка использовать русскую локаль
                date_calendar = Calendar(calendar_frame,
                                       selectmode='day',
                                       year=initial_date.year,
                                       month=initial_date.month,
                                       day=initial_date.day,
                                       date_pattern='dd.mm.yyyy',
                                       background='lightblue',
                                       foreground='black',
                                       selectbackground='darkblue',
                                       selectforeground='white',
                                       locale='ru_RU')
                self.logger.info("Календарь создан с русской локалью ru_RU")
            except:
                try:
                    # Альтернативная русская локаль
                    date_calendar = Calendar(calendar_frame,
                                           selectmode='day',
                                           year=initial_date.year,
                                           month=initial_date.month,
                                           day=initial_date.day,
                                           date_pattern='dd.mm.yyyy',
                                           background='lightblue',
                                           foreground='black',
                                           selectbackground='darkblue',
                                           selectforeground='white',
                                           locale='Russian_Russia')
                    self.logger.info("Календарь создан с локалью Russian_Russia")
                except:
                    # Создание календаря без локали, но с ручной настройкой русских названий
                    date_calendar = Calendar(calendar_frame,
                                           selectmode='day',
                                           year=initial_date.year,
                                           month=initial_date.month,
                                           day=initial_date.day,
                                           date_pattern='dd.mm.yyyy',
                                           background='lightblue',
                                           foreground='black',
                                           selectbackground='darkblue',
                                           selectforeground='white')
                    
                    # Ручная установка русских названий месяцев и дней недели
                    russian_months_full = [
                        'Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь',
                        'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь'
                    ]
                    
                    russian_days = ['Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб', 'Вс']
                    
                    # Установка русских названий через внутренние атрибуты календаря
                    if hasattr(date_calendar, '_cal'):
                        # Месяцы
                        date_calendar._cal.formatmonthname = lambda year, month, withyear=True: \
                            russian_months_full[month-1] + (f' {year}' if withyear else '')
                        
                        # Дни недели  
                        date_calendar._cal.formatweekday = lambda day: russian_days[day]
                    
                    self.logger.info("Календарь создан с ручными русскими названиями")
            
            date_calendar.pack(pady=10)
            
            # Кнопки управления
            buttons_frame = ttk.Frame(date_window)
            buttons_frame.pack(pady=15)
            
            def save_due_date():
                """Сохранение выбранной даты с правильным форматированием для SQL Server"""
                selected_date = date_calendar.selection_get()
                
                # Подтверждение
                result = messagebox.askyesno(
                    "Подтверждение", 
                    f"Установить крайний срок {selected_date.strftime('%d.%m.%Y')} для товара {product_code}?"
                )
                
                if result:
                    try:
                        cursor = self.db_connection.cursor()
                        
                        # Преобразование datetime в строку для корректной передачи в SQL Server
                        date_string = selected_date.strftime('%Y-%m-%d')
                        
                        cursor.execute("UPDATE Products SET due_date = ? WHERE product_code = ?", 
                                      (date_string, product_code))
                        self.db_connection.commit()
                        
                        # Обновление отображения в таблице
                        new_due_date = selected_date.strftime("%d.%m.%Y")
                        self.products_tree.item(item_id, values=(
                            item_values[0], item_values[1], item_values[2], 
                            new_due_date, item_values[4]
                        ))
                        
                        self.logger.info(f"Крайний срок установлен для товара {product_code}: {new_due_date}")
                        messagebox.showinfo("Успех", f"Крайний срок установлен: {new_due_date}")
                        date_window.destroy()
                        
                    except Exception as e:
                        self.logger.error(f"Ошибка сохранения крайнего срока: {e}")
                        messagebox.showerror("Ошибка", f"Не удалось сохранить крайний срок: {e}")
            
            def clear_due_date():
                """Очистка крайнего срока"""
                result = messagebox.askyesno(
                    "Подтверждение", 
                    f"Очистить крайний срок для товара {product_code}?"
                )
                
                if result:
                    try:
                        cursor = self.db_connection.cursor()
                        cursor.execute("UPDATE Products SET due_date = NULL WHERE product_code = ?", 
                                      (product_code,))
                        self.db_connection.commit()
                        
                        # Обновление отображения в таблице
                        self.products_tree.item(item_id, values=(
                            item_values[0], item_values[1], item_values[2], 
                            "", item_values[4]
                        ))
                        
                        self.logger.info(f"Крайний срок очищен для товара {product_code}")
                        messagebox.showinfo("Успех", "Крайний срок очищен")
                        date_window.destroy()
                        
                    except Exception as e:
                        self.logger.error(f"Ошибка очистки крайнего срока: {e}")
                        messagebox.showerror("Ошибка", f"Не удалось очистить крайний срок: {e}")
            
            # Кнопки
            ttk.Button(buttons_frame, text="Сохранить", command=save_due_date).pack(side='left', padx=5)
            ttk.Button(buttons_frame, text="Очистить", command=clear_due_date).pack(side='left', padx=5)
            ttk.Button(buttons_frame, text="Отмена", command=date_window.destroy).pack(side='left', padx=5)
            
        except Exception as e:
            self.logger.error(f"Ошибка открытия календаря: {e}")
            messagebox.showerror("Ошибка", f"Не удалось открыть календарь: {e}")
    
    def toggle_archive_status_with_confirmation(self, item_id):
        """Изменение статуса архива с подтверждением"""
        if not self.db_connection:
            return
            
        try:
            item_values = self.products_tree.item(item_id, 'values')
            product_code = item_values[0]
            product_name = item_values[1]
            current_archive = item_values[4] == "Да"  # Теперь архив в 5-й колонке (индекс 4)
            
            # Формирование сообщения для подтверждения
            if current_archive:
                message = f"Вы уверены что хотите убрать отметку 'архивное' с блюда?\n\n{product_code} - {product_name}"
                title = "Снятие архивной отметки"
            else:
                message = f"Вы уверены что хотите пометить блюдо как архивное?\n\n{product_code} - {product_name}"
                title = "Архивирование блюда"
            
            # Показ диалога подтверждения
            result = messagebox.askyesno(title, message)
            
            if result:  # Пользователь нажал "Да"
                self.logger.info(f"Подтверждено изменение статуса архива для товара {product_code}")
                
                cursor = self.db_connection.cursor()
                new_archive_flag = not current_archive
                cursor.execute("UPDATE Products SET archive_flag = ? WHERE product_code = ?", 
                              (new_archive_flag, product_code))
                self.db_connection.commit()
                
                # Обновление отображения
                new_archive_text = "Да" if new_archive_flag else "Нет"
                self.products_tree.item(item_id, values=(item_values[0], item_values[1], item_values[2], item_values[3], new_archive_text))
                
                self.logger.info(f"Статус архива успешно изменен для товара {product_code}: {current_archive} -> {new_archive_flag}")
                
                # Показ сообщения об успехе
                action = "помечено как архивное" if new_archive_flag else "снята архивная отметка"
                messagebox.showinfo("Успех", f"Блюдо успешно {action}!")
                
            else:  # Пользователь нажал "Нет"
                self.logger.info(f"Отменено изменение статуса архива для товара {product_code}")
                
        except Exception as e:
            self.logger.error(f"Ошибка изменения статуса архива: {e}")
            messagebox.showerror("Ошибка", f"Не удалось обновить статус архива: {e}")
    
    def load_csv_data(self):
        """Загрузка данных из CSV файла с правильной структурой включая столбец 'Выход'"""
        self.logger.info("Начата загрузка данных из CSV файла")
        
        # Диалог выбора файла
        file_path = filedialog.askopenfilename(
            title="Выберите CSV файл",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        
        if not file_path:
            self.logger.info("Загрузка CSV отменена пользователем")
            return
            
        if not self.db_connection:
            self.logger.error("Попытка загрузки CSV без подключения к БД")
            messagebox.showerror("Ошибка", "Нет подключения к базе данных")
            return
        
        try:
            self.logger.info(f"Загрузка файла: {file_path}")
            
            # Чтение CSV файла с правильными параметрами
            # Структура: Код товара, Название товара, Выход, Архив (без столбца ДО в CSV)
            df = pd.read_csv(file_path, 
                           encoding='utf-8',
                           sep=';',
                           header=None,
                           names=['product_code_raw', 'product_name', 'output_value', 'archive_flag'])
            
            self.logger.info(f"Прочитано {len(df)} строк из CSV файла")
            
            cursor = self.db_connection.cursor()
            added_count = 0
            updated_count = 0
            error_count = 0
            
            for index, row in df.iterrows():
                try:
                    # Обработка кода товара - удаление пробелов и преобразование в int
                    product_code_str = str(row['product_code_raw']).replace(' ', '')
                    product_code = int(product_code_str)
                    
                    product_name = str(row['product_name'])
                    
                    # Обработка значения выхода - замена запятой на точку для десятичных чисел
                    output_value_str = str(row['output_value']).replace(',', '.')
                    output_value = float(output_value_str)
                    
                    archive_flag = bool(int(row['archive_flag']))
                    
                    self.logger.debug(f"Обработка товара: код={product_code}, название='{product_name}', выход={output_value}, архив={archive_flag}")
                    
                    # Проверка существования товара
                    cursor.execute("SELECT COUNT(*) FROM Products WHERE product_code = ?", (product_code,))
                    exists = cursor.fetchone()[0] > 0
                    
                    if exists:
                        # Обновление существующего товара (без изменения due_date)
                        cursor.execute("""
                            UPDATE Products 
                            SET product_name = ?, output_value = ?, archive_flag = ? 
                            WHERE product_code = ?
                        """, (product_name, output_value, archive_flag, product_code))
                        updated_count += 1
                        self.logger.debug(f"Обновлен товар с кодом {product_code}")
                    else:
                        # Добавление нового товара (due_date = NULL)
                        cursor.execute("""
                            INSERT INTO Products (product_code, product_name, output_value, due_date, archive_flag) 
                            VALUES (?, ?, ?, NULL, ?)
                        """, (product_code, product_name, output_value, archive_flag))
                        added_count += 1
                        self.logger.debug(f"Добавлен новый товар с кодом {product_code}")
                        
                except Exception as row_error:
                    error_count += 1
                    self.logger.error(f"Ошибка обработки строки {index + 1}: {row_error}")
                    continue
            
            self.db_connection.commit()
            
            # Обновление отображения
            self.load_products_data()
            
            # Сообщение о результатах
            result_message = (f"Загрузка завершена:\n"
                            f"Добавлено новых товаров: {added_count}\n"
                            f"Обновлено существующих: {updated_count}")
            
            if error_count > 0:
                result_message += f"\nОшибок при обработке: {error_count}"
                
            self.logger.info(f"Загрузка CSV завершена: добавлено={added_count}, обновлено={updated_count}, ошибок={error_count}")
            messagebox.showinfo("Успех", result_message)
            
        except Exception as e:
            self.logger.error(f"Критическая ошибка загрузки CSV: {e}")
            messagebox.showerror("Ошибка", f"Не удалось загрузить данные из CSV: {e}")

def main():
    root = tk.Tk()
    app = DatabaseApp(root)
    
    # Обработка закрытия приложения
    def on_closing():
        app.logger.info("Закрытие приложения")
        if app.db_connection:
            app.db_connection.close()
            app.logger.info("Подключение к БД закрыто")
        root.destroy()
    
    root.protocol("WM_DELETE_WINDOW", on_closing)
    root.mainloop()

if __name__ == "__main__":
    main()
