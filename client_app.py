import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import configparser
import pyodbc
from datetime import datetime, timedelta
import calendar as cal
from tkcalendar import Calendar
import locale
import os
import logging
from logging.handlers import RotatingFileHandler

class ClientApp:
    def __init__(self, root):
        self.root = root
        self.config = configparser.ConfigParser()
        self.load_config()
        
        # Получение ID подразделения и параметров ПЕРЕД настройкой логирования
        self.point_id = self.config.getint('OPTIONS', 'point_id', fallback=1)
        self.exp_days = self.config.getint('OPTIONS', 'exp_days', fallback=3)  # Новый параметр
        
        # Настройка логирования ПОСЛЕ получения point_id
        self.setup_logging()
        self.logger.info("Запуск клиентского приложения")
        self.logger.info(f"Параметр exp_days: {self.exp_days}")
        
        # Подключение к БД
        self.db_connection = None
        self.check_database_connection()
        
        # Получение названия подразделения
        self.point_name = self.get_point_name()
        self.logger.info(f"Подразделение: {self.point_name} (ID: {self.point_id})")
        
        # Настройка русской локали
        try:
            locale.setlocale(locale.LC_ALL, 'ru_RU.UTF-8')
        except:
            try:
                locale.setlocale(locale.LC_ALL, 'Russian_Russia.1251')
            except:
                pass
        
        # Настройка главного окна
        app_title = self.config.get('SETTINGS', 'app_title', fallback='Клиент логистической системы')
        self.root.title(f"{app_title} - {self.point_name}")
        
        w = self.config.getint('SETTINGS', 'window_width', fallback=1200)
        h = self.config.getint('SETTINGS', 'window_height', fallback=800)
        self.root.geometry(f'{w}x{h}')
        
        # Русские названия месяцев
        self.russian_months = [
            "Января", "Февраля", "Марта", "Апреля", "Мая", "Июня",
            "Июля", "Августа", "Сентября", "Октября", "Ноября", "Декабря"
        ]
        
        # Переменные для текущей выбранной даты и заказов
        self.current_selected_date = None
        self.orders_data = {}  # Кеш заказов для быстрого доступа
        
        # Создание интерфейса
        self.create_client_interface()
        # Загрузка данных заказов
        self.load_orders_data()

        
        # ИСПРАВЛЕНИЕ: Обновление календаря с цветовой схемой ПОСЛЕ загрузки данных
        self.root.after(200, self.update_calendar_colors)

        
        self.logger.info("Клиентское приложение успешно инициализировано")
        
    def setup_logging(self):
        """Настройка системы логирования для клиента"""
        log_dir = "logs"
        if not os.path.exists(log_dir):
            os.makedirs(log_dir)
            
        self.logger = logging.getLogger('ClientApp')
        self.logger.setLevel(logging.INFO)
        self.logger.handlers.clear()
        
        formatter = logging.Formatter(
            '%(asctime)s - %(name)s - %(levelname)s - %(message)s',
            datefmt='%Y-%m-%d %H:%M:%S'
        )
        
        file_handler = RotatingFileHandler(
            os.path.join(log_dir, f'client_point_{self.point_id}.log'),
            maxBytes=5*1024*1024,
            backupCount=3,
            encoding='utf-8'
        )
        file_handler.setLevel(logging.INFO)
        file_handler.setFormatter(formatter)
        self.logger.addHandler(file_handler)
        
    def load_config(self):
        """Загрузка конфигурации"""
        try:
            self.config.read('conf.ini', encoding='utf-8')
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось загрузить конфигурацию: {e}")
    
    def check_database_connection(self):
        """Проверка подключения к базе данных"""
        try:
            server = self.config.get('DATABASE', 'server', fallback='localhost')
            database = self.config.get('DATABASE', 'database', fallback='Order_Logistic')
            username = self.config.get('DATABASE', 'username', fallback='')
            password = self.config.get('DATABASE', 'password', fallback='')
            driver = self.config.get('DATABASE', 'driver', fallback='ODBC Driver 17 for SQL Server')
            
            conn_str = f'DRIVER={{{driver}}};SERVER={server};DATABASE={database};UID={username};PWD={password}'
            
            if self.db_connection:
                self.db_connection.close()
            self.db_connection = pyodbc.connect(conn_str, timeout=5)
            
            self.logger.info("Подключение к базе данных успешно")
            
        except Exception as e:
            self.logger.error(f"Ошибка подключения к базе данных: {e}")
            messagebox.showerror("Ошибка БД", f"Не удалось подключиться к базе данных:\n{e}")
    
    def get_point_name(self):
        """Получение названия подразделения"""
        if not self.db_connection:
            return f"Подразделение {self.point_id}"
            
        try:
            cursor = self.db_connection.cursor()
            cursor.execute("SELECT point_name FROM Points WHERE point_id = ?", (self.point_id,))
            result = cursor.fetchone()
            
            if result:
                return result[0]
            else:
                return f"Подразделение {self.point_id}"
                
        except Exception as e:
            self.logger.error(f"Ошибка получения названия подразделения: {e}")
            return f"Подразделение {self.point_id}"
    
    def is_date_editable(self, date_to_check):
        """Проверка возможности редактирования заказа на определенную дату"""
        current_date = datetime.now().date()
        min_editable_date = current_date + timedelta(days=self.exp_days + 1)
        
        # Преобразуем дату в объект date если нужно
        if hasattr(date_to_check, 'date'):
            check_date = date_to_check.date()
        else:
            check_date = date_to_check
            
        return check_date >= min_editable_date
    


      
    def safe_on_date_selected(self, event):
        """Безопасный обработчик выбора даты в календаре"""
        try:
            self.on_date_selected(event)
        except Exception as e:
            self.logger.error(f"Ошибка в обработчике выбора даты: {e}")
            # Альтернативный способ получения даты
            try:
                selected_date = self.client_calendar.selection_get()
                if selected_date:
                    self.current_selected_date = selected_date
                    russian_date = f"{selected_date.day}-{self.russian_months[selected_date.month-1]}-{selected_date.year}"
                    
                    if self.is_date_editable(selected_date):
                        status_text = f"Товары на {russian_date} (редактирование разрешено)"
                    else:
                        status_text = f"Товары на {russian_date} (редактирование заблокировано)"
                    
                    self.selected_date_label.config(text=status_text)
                    self.load_products_for_date(selected_date)
            except Exception as inner_e:
                self.logger.error(f"Критическая ошибка обработки даты: {inner_e}")

    def safe_on_month_changed(self, event):
        """Безопасный обработчик изменения месяца в календаре"""
        try:
            self.on_month_changed(event)
        except Exception as e:
            self.logger.error(f"Ошибка в обработчике смены месяца: {e}")
            # Альтернативное обновление цветов
            self.root.after(200, self.safe_update_calendar_colors)

    def safe_update_calendar_colors(self):
        """Безопасное обновление цветов календаря"""
        try:
            self.update_calendar_colors()
        except Exception as e:
            self.logger.error(f"Ошибка обновления цветов календаря: {e}")

    def on_calendar_click(self, event):
        """Альтернативный обработчик клика по календарю (без tooltip)"""
        try:
            # Небольшая задержка для обновления выбранной даты
            self.root.after(100, self.handle_calendar_selection)
        except Exception as e:
            self.logger.error(f"Ошибка обработки клика по календарю: {e}")

    def handle_calendar_selection(self):
        """Обработка выбора даты без событий tooltip"""
        try:
            selected_date = self.client_calendar.selection_get()
            if selected_date and selected_date != self.current_selected_date:
                self.current_selected_date = selected_date
                russian_date = f"{selected_date.day}-{self.russian_months[selected_date.month-1]}-{selected_date.year}"
                
                if self.is_date_editable(selected_date):
                    status_text = f"Товары на {russian_date} (редактирование разрешено)"
                else:
                    status_text = f"Товары на {russian_date} (редактирование заблокировано)"
                
                self.selected_date_label.config(text=status_text)
                self.load_products_for_date(selected_date)
        except Exception as e:
            self.logger.error(f"Ошибка обработки выбора календаря: {e}")
        
    def on_month_changed(self, event):
        """Обработчик изменения месяца в календаре"""
        self.root.after(100, self.update_calendar_colors)
        




    def force_calendar_update(self):
        """Принудительное обновление календаря с диагностикой"""
        try:
            self.logger.info("Принудительное обновление цветов календаря")
            
            # Проверим что календарь существует
            if not hasattr(self, 'client_calendar'):
                self.logger.error("Календарь не существует!")
                return
                
            # Получим текущий месяц календаря
            try:
                month, year = self.client_calendar.get_displayed_month()
                self.logger.info(f"Отображаемый месяц календаря: {month}/{year}")
            except Exception as e:
                self.logger.error(f"Ошибка получения месяца календаря: {e}")
                return
                
            # Проверим данные заказов для этого месяца
            month_key = f"{year:04d}-{month:02d}"
            orders_in_month = [d for d in self.orders_data.keys() if d.startswith(month_key)]
            self.logger.info(f"Заказы в отображаемом месяце {month_key}: {orders_in_month}")
            
            # Попробуем обновить цвета
            self.update_calendar_colors()
            
        except Exception as e:
            self.logger.error(f"Ошибка принудительного обновления календаря: {e}")




    def refresh_orders_data(self):
        """Принудительное обновление данных заказов и календаря с диагностикой"""
        self.logger.info("=== НАЧАЛО ПРИНУДИТЕЛЬНОГО ОБНОВЛЕНИЯ ДАННЫХ ===")
        
        # Очищаем старые данные
        old_data_count = len(self.orders_data)
        self.orders_data = {}
        self.logger.info(f"Очищен старый кеш: было {old_data_count} дат")
        
        # Загружаем данные заново
        self.load_orders_data()
        
        # Принудительно обновляем календарь
        self.force_calendar_update()
        
        # Обновляем отображение если есть выбранная дата
        if self.current_selected_date:
            self.load_products_for_date(self.current_selected_date)
            
        self.logger.info("=== КОНЕЦ ПРИНУДИТЕЛЬНОГО ОБНОВЛЕНИЯ ДАННЫХ ===")

    def create_client_interface(self):
        """Создание клиентского интерфейса с измененной компоновкой"""
        # Основной контейнер
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Верхняя часть - календарь и информация (измененные пропорции)
        top_frame = ttk.Frame(main_frame)
        top_frame.pack(fill='x', pady=(0, 10))
        
        # Левая часть - календарь (расширенный горизонтально)
        calendar_frame = ttk.LabelFrame(top_frame, text="Календарь заказов", padding=10)
        calendar_frame.pack(side='left', fill='both', expand=True, padx=(0, 10))
        
        # Создание календаря без tooltip
        current_date = datetime.now()
        
        self.client_calendar = Calendar(calendar_frame,
                                      selectmode='day',
                                      year=current_date.year,
                                      month=current_date.month,
                                      date_pattern='dd-mm-yyyy',
                                      font=('Arial', 11),
                                      background='white',
                                      foreground='black',
                                      selectbackground='blue',
                                      selectforeground='white',
                                      showothermonthdays=False)
        
        # Отключаем tooltip систему
        try:
            self.client_calendar._tooltip = None
            
            def remove_tooltips_recursively(widget):
                try:
                    widget.unbind('<Enter>')
                    widget.unbind('<Leave>')
                    widget.unbind('<Motion>')
                    
                    for child in widget.winfo_children():
                        remove_tooltips_recursively(child)
                except:
                    pass
            
            self.root.after(100, lambda: remove_tooltips_recursively(self.client_calendar))
            
        except Exception as tooltip_error:
            self.logger.debug(f"Ошибка отключения tooltip: {tooltip_error}")
        
        self.client_calendar.pack(pady=10, fill='both', expand=True)
        
        # Привязка событий
        self.client_calendar.bind('<<CalendarSelected>>', self.on_date_selected)
        
        # Мониторинг смены месяца
        def check_month_change():
            try:
                current_month = self.client_calendar.get_displayed_month()
                if not hasattr(self, '_last_displayed_month') or self._last_displayed_month != current_month:
                    self._last_displayed_month = current_month
                    self.update_calendar_colors()
            except:
                pass
            self.root.after(500, check_month_change)
        
        self.root.after(1000, check_month_change)
        
        # Правая часть - информация (расширенная в 2 раза)
        info_frame = ttk.LabelFrame(top_frame, text="Информация", padding=15)
        info_frame.pack(side='right', fill='y', ipadx=20)
        
        # Текущая дата
        current_date_str = current_date.strftime("%d.%m.%Y")
        self.current_date_label = ttk.Label(info_frame, 
                                           text=f"Текущая дата:\n{current_date_str}",
                                           font=('Arial', 11, 'bold'))
        self.current_date_label.pack(pady=8)
        
        # Текущая неделя
        current_week = current_date.isocalendar()[1]
        self.current_week_label = ttk.Label(info_frame, 
                                           text=f"Текущая неделя:\n{current_week}",
                                           font=('Arial', 11))
        self.current_week_label.pack(pady=8)
        
        # Название подразделения
        self.point_name_label = ttk.Label(info_frame, 
                                         text=f"Подразделение:\n{self.point_name}",
                                         font=('Arial', 11))
        self.point_name_label.pack(pady=8)
        
        # Параметр exp_days
        min_edit_date = datetime.now().date() + timedelta(days=self.exp_days + 1)
        self.exp_days_label = ttk.Label(info_frame, 
                                       text=f"Редактирование с:\n{min_edit_date.strftime('%d.%m.%Y')}",
                                       font=('Arial', 10, 'italic'))
        self.exp_days_label.pack(pady=8)
        
        # Легенда цветов
        legend_frame = ttk.LabelFrame(info_frame, text="Обозначения", padding=8)
        legend_frame.pack(pady=15, fill='x')
        
        # Создаем цветные квадратики с кодами цветов
        today_frame = ttk.Frame(legend_frame)
        today_frame.pack(fill='x', pady=2)
        today_color = tk.Label(today_frame, text="■", fg="#87CEEB", font=('Arial', 12, 'bold'))
        today_color.pack(side='left')
        ttk.Label(today_frame, text=" Текущий день", font=('Arial', 9)).pack(side='left')
        
        past_frame = ttk.Frame(legend_frame)
        past_frame.pack(fill='x', pady=2)
        past_color = tk.Label(past_frame, text="■", fg="#D3D3D3", font=('Arial', 12, 'bold'))
        past_color.pack(side='left')
        ttk.Label(past_frame, text=" Прошедшие дни", font=('Arial', 9)).pack(side='left')
        
        orders_frame = ttk.Frame(legend_frame)
        orders_frame.pack(fill='x', pady=2)
        orders_color = tk.Label(orders_frame, text="■", fg="#90EE90", font=('Arial', 12, 'bold'))
        orders_color.pack(side='left')
        ttk.Label(orders_frame, text=" Есть заказы", font=('Arial', 9)).pack(side='left')
        
        highlight_frame = ttk.Frame(legend_frame)
        highlight_frame.pack(fill='x', pady=2)
        highlight_color = tk.Label(highlight_frame, text="■", fg="#FFFF00", font=('Arial', 12, 'bold'))
        highlight_color.pack(side='left')
        ttk.Label(highlight_frame, text=" Выбранный товар", font=('Arial', 9)).pack(side='left')
        
        blocked_frame = ttk.Frame(legend_frame)
        blocked_frame.pack(fill='x', pady=2)
        blocked_color = tk.Label(blocked_frame, text="■", fg="#FFB6C1", font=('Arial', 12, 'bold'))
        blocked_color.pack(side='left')
        ttk.Label(blocked_frame, text=" Заблокированы", font=('Arial', 9)).pack(side='left')
        
        # Информация о выбранной дате
        self.selected_date_label = ttk.Label(main_frame, 
                                           text="Выберите дату для просмотра товаров",
                                           font=('Arial', 12))
        self.selected_date_label.pack(pady=8)
        
        # Нижняя часть - список товаров
        products_frame = ttk.LabelFrame(main_frame, text="Товары на выбранную дату", padding=10)
        products_frame.pack(fill='both', expand=True)
        
        # Создание Treeview для отображения товаров
        columns = ('Код', 'Название', 'Выход', 'Количество', 'Крайний срок')
        self.products_tree = ttk.Treeview(products_frame, columns=columns, show='headings', height=15)
        
        # Настройка заголовков
        for col in columns:
            self.products_tree.heading(col, text=col)
            
        # Настройка ширины колонок
        self.products_tree.column('Код', width=80)
        self.products_tree.column('Название', width=350)
        self.products_tree.column('Выход', width=80)
        self.products_tree.column('Количество', width=100)
        self.products_tree.column('Крайний срок', width=120)
        
        # Скроллбар
        products_scrollbar = ttk.Scrollbar(products_frame, orient='vertical', command=self.products_tree.yview)
        self.products_tree.configure(yscrollcommand=products_scrollbar.set)
        
        # Размещение
        self.products_tree.pack(side='left', fill='both', expand=True)
        products_scrollbar.pack(side='right', fill='y')
        
        # Привязка событий
        self.products_tree.bind('<Double-Button-1>', self.on_quantity_double_click)
        self.products_tree.bind('<<TreeviewSelect>>', self.on_product_selected)





    def load_orders_data(self):
        """Загрузка данных заказов для кеширования"""
        if not self.db_connection:
            self.logger.error("Нет подключения к БД при загрузке заказов")
            return
            
        try:
            cursor = self.db_connection.cursor()
            
            cursor.execute("""
                SELECT order_date, product_code, quantity 
                FROM Orders 
                WHERE point_id = ? AND quantity > 0
                ORDER BY order_date
            """, (self.point_id,))
            
            # Очищаем старый кеш
            self.orders_data = {}
            total_orders = 0
            dates_with_orders = set()
            
            # Обрабатываем каждую запись
            for order_date, product_code, quantity in cursor.fetchall():
                # Преобразование даты в строку
                if hasattr(order_date, 'strftime'):
                    date_key = order_date.strftime('%Y-%m-%d')
                else:
                    # Если дата пришла как строка, обрабатываем
                    try:
                        parsed_date = datetime.strptime(str(order_date), '%Y-%m-%d %H:%M:%S')
                        date_key = parsed_date.strftime('%Y-%m-%d')
                    except:
                        try:
                            parsed_date = datetime.strptime(str(order_date), '%Y-%m-%d')
                            date_key = parsed_date.strftime('%Y-%m-%d')
                        except:
                            date_key = str(order_date)[:10]
                
                dates_with_orders.add(date_key)
                
                if date_key not in self.orders_data:
                    self.orders_data[date_key] = {}
                
                self.orders_data[date_key][product_code] = quantity
                total_orders += 1
                    
            self.logger.info(f"Загружено данных заказов для {len(self.orders_data)} дат, всего {total_orders} заказов")
            
            # Обновление календаря после загрузки кеша
            if hasattr(self, 'client_calendar'):
                self.root.after(100, self.update_calendar_colors)
                    
        except Exception as e:
            self.logger.error(f"Ошибка загрузки данных заказов: {e}")



    def update_calendar_colors(self):
        """Обновление цветов календаря"""
        try:
            # Проверяем наличие данных
            if not self.orders_data:
                self.logger.warning("Кеш заказов пуст, перезагружаем данные")
                self.load_orders_data()
                if not self.orders_data:
                    return
            
            # Очистка всех событий
            try:
                all_events = self.client_calendar.get_calevents()
                for event_id in all_events:
                    self.client_calendar.calevent_remove(event_id)
            except Exception as clear_error:
                self.logger.debug(f"Ошибка очистки событий: {clear_error}")
            
            current_date = datetime.now().date()
            min_editable_date = current_date + timedelta(days=self.exp_days + 1)
            
            # Получение отображаемого месяца
            try:
                month, year = self.client_calendar.get_displayed_month()
            except Exception as e:
                self.logger.error(f"Ошибка получения месяца: {e}")
                return
            
            # Получение всех дат месяца
            month_start = datetime(year, month, 1).date()
            month_end = datetime(year, month, cal.monthrange(year, month)[1]).date()
            
            # Счетчики
            events_created = 0
            green_days_created = 0
            
            # Проходим по всем дням месяца
            current_day = month_start
            while current_day <= month_end:
                date_str = current_day.strftime('%Y-%m-%d')
                has_orders = date_str in self.orders_data and bool(self.orders_data[date_str])
                
                try:
                    if current_day == current_date:
                        # Сегодня - синий
                        self.client_calendar.calevent_create(current_day, 'Сегодня', 'today')
                        self.client_calendar.tag_config('today', background='lightblue', foreground='black')
                        events_created += 1
                        
                    elif current_day < current_date:
                        # Прошедшие дни - серый
                        self.client_calendar.calevent_create(current_day, 'Прошло', 'past')
                        self.client_calendar.tag_config('past', background='lightgray', foreground='darkgray')
                        events_created += 1
                        
                    elif current_day < min_editable_date:
                        # Заблокированные дни
                        if has_orders:
                            self.client_calendar.calevent_create(current_day, 'Заблокировано с заказами', 'blocked_orders')
                            self.client_calendar.tag_config('blocked_orders', background='lightpink', foreground='black')
                            events_created += 1
                        else:
                            self.client_calendar.calevent_create(current_day, 'Заблокировано', 'blocked')
                            self.client_calendar.tag_config('blocked', background='#FFE4E1', foreground='darkgray')
                            events_created += 1
                            
                    elif has_orders:
                        # Дни с заказами - зеленые
                        self.client_calendar.calevent_create(current_day, 'Есть заказы', 'orders')
                        self.client_calendar.tag_config('orders', background='lightgreen', foreground='black')
                        events_created += 1
                        green_days_created += 1
                    
                except Exception as day_error:
                    self.logger.debug(f"Ошибка создания события для дня {current_day}: {day_error}")
                
                current_day += timedelta(days=1)
            
            self.logger.debug(f"Обновление календаря: создано {events_created} событий, из них {green_days_created} зеленых")
                    
        except Exception as e:
            self.logger.error(f"Ошибка обновления цветов календаря: {e}")


    def on_date_selected(self, event):
        """Упрощенный обработчик выбора даты БЕЗ tooltip конфликтов"""
        try:
            selected_date = self.client_calendar.selection_get()
            if selected_date:
                self.current_selected_date = selected_date
                russian_date = f"{selected_date.day}-{self.russian_months[selected_date.month-1]}-{selected_date.year}"
                
                # Проверка возможности редактирования
                if self.is_date_editable(selected_date):
                    status_text = f"Товары на {russian_date} (редактирование разрешено)"
                else:
                    status_text = f"Товары на {russian_date} (редактирование заблокировано)"
                
                self.selected_date_label.config(text=status_text)
                self.load_products_for_date(selected_date)
                
        except Exception as e:
            self.logger.error(f"Ошибка при выборе даты: {e}")



    def load_products_for_date(self, selected_date):
        """Загрузка товаров для выбранной даты"""
        if not self.db_connection:
            return
            
        try:
            # Очистка таблицы
            for item in self.products_tree.get_children():
                self.products_tree.delete(item)
            
            cursor = self.db_connection.cursor()
            date_string = selected_date.strftime('%Y-%m-%d')
            
            # SQL запрос для получения товаров на дату с данными о заказах
            query = """
                SELECT p.product_code, p.product_name, p.output_value, p.due_date,
                       CASE 
                           WHEN p.archive_flag = 1 THEN 'Архивный'
                           WHEN p.due_date IS NOT NULL AND p.due_date < ? THEN 'Просрочен'
                           ELSE 'Активный'
                       END as status,
                       ISNULL(o.quantity, 0) as ordered_quantity
                FROM CalendarItems ci
                JOIN Products p ON ci.product_code = p.product_code
                LEFT JOIN Orders o ON o.product_code = p.product_code 
                                   AND o.order_date = ? 
                                   AND o.point_id = ?
                WHERE ci.calendar_date = ?
                ORDER BY p.product_code
            """
            
            cursor.execute(query, (date_string, date_string, self.point_id, date_string))
            
            is_editable = self.is_date_editable(selected_date)
            
            for row in cursor.fetchall():
                code, name, output, due_date, status, quantity = row
                output_str = f"{output:.2f}" if output else "0.00"
                quantity_str = f"{quantity:.2f}" if quantity > 0 else "0"
                due_str = due_date.strftime("%d.%m.%Y") if due_date else ""
                
                # ИСПРАВЛЕНИЕ: Правильная логика определения тегов
                tags = ()
                if status == 'Просрочен':
                    tags = ('expired',)
                elif status == 'Архивный':
                    tags = ('archived',)
                elif not is_editable:
                    # Проверяем есть ли заказы для заблокированных дней
                    if quantity > 0:
                        tags = ('blocked_ordered',)
                    else:
                        tags = ('blocked',)
                elif quantity > 0:  # ИСПРАВЛЕНИЕ: проверяем количество > 0
                    tags = ('ordered',)
                
                # Вставляем данные БЕЗ столбца статус
                self.products_tree.insert('', 'end', 
                                        values=(code, name, output_str, quantity_str, due_str),
                                        tags=tags)
            
            # ИСПРАВЛЕНИЕ: Настройка тегов для цветового выделения
            self.products_tree.tag_configure('expired', background='#ffcccc')
            self.products_tree.tag_configure('archived', background='#cccccc')
            self.products_tree.tag_configure('ordered', background='#ccffcc')  # Зеленый для заказанных
            self.products_tree.tag_configure('blocked', background='#ffe4e1')  # Розовый для заблокированных
            self.products_tree.tag_configure('blocked_ordered', background='#ffd4e1')  # Розовый для заблокированных с заказами
                
        except Exception as e:
            self.logger.error(f"Ошибка загрузки товаров: {e}")
    
    def on_product_selected(self, event):
        """Обработчик выбора товара в списке для подсветки дат"""
        try:
            selection = self.products_tree.selection()
            if not selection:
                self.clear_product_highlights()
                return
            
            item_values = self.products_tree.item(selection[0], 'values')
            if not item_values:
                return
                
            product_code = int(item_values[0])
            self.logger.info(f"Выбран товар для подсветки: {product_code}")
            
            self.highlight_product_dates(product_code)
            
        except Exception as e:
            self.logger.error(f"Ошибка обработки выбора товара: {e}")
    
    def highlight_product_dates(self, product_code):
        """Подсветка дат в календаре для выбранного товара"""
        try:
            self.clear_product_highlights()
            
            month, year = self.client_calendar.get_displayed_month()
            
            if not self.db_connection:
                return
                
            cursor = self.db_connection.cursor()
            
            month_start = datetime(year, month, 1).date()
            month_end = datetime(year, month, cal.monthrange(year, month)[1]).date()
            
            query = """
                SELECT DISTINCT order_date 
                FROM Orders 
                WHERE point_id = ? AND product_code = ?
                AND order_date >= ? AND order_date <= ?
                ORDER BY order_date
            """
            
            cursor.execute(query, (self.point_id, product_code, 
                                 month_start.strftime('%Y-%m-%d'), 
                                 month_end.strftime('%Y-%m-%d')))
            
            highlighted_count = 0
            for (order_date,) in cursor.fetchall():
                try:
                    if isinstance(order_date, str):
                        date_obj = datetime.strptime(order_date, '%Y-%m-%d').date()
                    else:
                        date_obj = order_date
                    
                    self.client_calendar.calevent_create(date_obj, f'Товар {product_code}', 'product_highlight')
                    highlighted_count += 1
                    
                except Exception as date_error:
                    self.logger.debug(f"Ошибка подсветки даты {order_date}: {date_error}")
            
            # Настройка стиля подсветки товара
            self.client_calendar.tag_config('product_highlight', background='yellow', foreground='black')
            
            self.logger.info(f"Подсвечено {highlighted_count} дат для товара {product_code}")
            
        except Exception as e:
            self.logger.error(f"Ошибка подсветки дат товара: {e}")
    
    def clear_product_highlights(self):
        """Очистка подсветок товаров в календаре"""
        try:
            events = self.client_calendar.get_calevents(tag='product_highlight')
            for event in events:
                self.client_calendar.calevent_remove(event)
        except Exception as e:
            self.logger.debug(f"Ошибка очистки подсветок товаров: {e}")
    
    def on_quantity_double_click(self, event):
        """Обработчик двойного клика по колонке количества с проверкой возможности редактирования"""
        # Определение элемента и колонки
        item_id = self.products_tree.identify('item', event.x, event.y)
        column = self.products_tree.identify('column', event.x, event.y)
        
        if not item_id or column != '#4':  # Колонка 'Количество'
            return
            
        if not self.current_selected_date:
            messagebox.showwarning("Предупреждение", "Выберите дату")
            return
        
        # Проверка возможности редактирования даты
        if not self.is_date_editable(self.current_selected_date):
            min_edit_date = datetime.now().date() + timedelta(days=self.exp_days + 1)
            messagebox.showwarning("Редактирование заблокировано", 
                f"Изменение заказов возможно только начиная с {min_edit_date.strftime('%d.%m.%Y')}\n"
                f"Параметр exp_days = {self.exp_days}")
            return
        
        # Получение данных товара
        item_values = self.products_tree.item(item_id, 'values')
        product_code = int(item_values[0])
        product_name = item_values[1]
        current_quantity = float(item_values[3]) if item_values[3] != "0" else 0.0
        
        # Проверка статуса товара по тегам (так как столбца статус больше нет)
        item_tags = self.products_tree.item(item_id, 'tags')
        if 'expired' in item_tags or 'archived' in item_tags:
            messagebox.showwarning("Предупреждение", 
                                 "Нельзя заказать просроченный или архивный товар")
            return
        
        # Диалог ввода количества
        new_quantity = self.show_quantity_dialog(product_name, current_quantity)
        
        if new_quantity is not None and new_quantity != current_quantity:
            # Подтверждение изменения
            if new_quantity == 0:
                confirm_msg = f"Убрать товар '{product_name}' из заказа?"
            else:
                confirm_msg = f"Изменить количество товара '{product_name}' с {current_quantity} на {new_quantity}?"
            
            if messagebox.askyesno("Подтверждение", confirm_msg):
                # Обновление данных в базе
                if self.update_order_quantity(product_code, product_name, new_quantity):
                    # Обновление отображения (БЕЗ столбца статус)
                    self.products_tree.item(item_id, values=(
                        item_values[0], item_values[1], item_values[2], 
                        f"{new_quantity:.2f}" if new_quantity > 0 else "0",
                        item_values[4]  # Крайний срок (теперь индекс 4)
                    ))
                    
                    # Обновление цветов календаря
                    self.update_calendar_colors()
                    
                    # Обновление тегов строки
                    if new_quantity > 0:
                        self.products_tree.item(item_id, tags=('ordered',))
                    else:
                        # Убираем все теги кроме системных (expired, archived, blocked)
                        current_tags = list(item_tags)
                        if 'ordered' in current_tags:
                            current_tags.remove('ordered')
                        self.products_tree.item(item_id, tags=tuple(current_tags))
    
    def show_quantity_dialog(self, product_name, current_quantity):
        """Диалог ввода количества товара"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Изменение количества")
        dialog.geometry("350x200")
        dialog.transient(self.root)
        dialog.grab_set()
        
        # Центрирование
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() // 2) - 175
        y = (dialog.winfo_screenheight() // 2) - 100
        dialog.geometry(f"350x200+{x}+{y}")
        
        result = [None]
        
        # Заголовок
        ttk.Label(dialog, text=f"Товар: {product_name}", 
                 font=('Arial', 10, 'bold')).pack(pady=10)
        
        ttk.Label(dialog, text=f"Текущее количество: {current_quantity}").pack(pady=5)
        
        # Поле ввода количества
        ttk.Label(dialog, text="Новое количество:").pack(pady=(10, 5))
        
        quantity_var = tk.DoubleVar(value=current_quantity)
        quantity_entry = ttk.Entry(dialog, textvariable=quantity_var, width=15, font=('Arial', 12))
        quantity_entry.pack(pady=5)
        quantity_entry.select_range(0, tk.END)
        quantity_entry.focus()
        
        def on_ok():
            try:
                value = quantity_var.get()
                if value < 0:
                    messagebox.showerror("Ошибка", "Количество не может быть отрицательным")
                    return
                result[0] = value
                dialog.destroy()
            except tk.TclError:
                messagebox.showerror("Ошибка", "Введите корректное число")
        
        def on_cancel():
            result[0] = None
            dialog.destroy()
        
        # Кнопки
        buttons_frame = ttk.Frame(dialog)
        buttons_frame.pack(pady=20)
        
        ttk.Button(buttons_frame, text="OK", command=on_ok).pack(side='left', padx=5)
        ttk.Button(buttons_frame, text="Отмена", command=on_cancel).pack(side='left', padx=5)
        
        # Обработка Enter и Escape
        quantity_entry.bind('<Return>', lambda e: on_ok())
        dialog.bind('<Escape>', lambda e: on_cancel())
        
        dialog.wait_window()
        return result[0]
    
    def update_order_quantity(self, product_code, product_name, quantity):
        """Обновление количества товара в заказе"""
        if not self.db_connection:
            return False
            
        try:
            cursor = self.db_connection.cursor()
            date_string = self.current_selected_date.strftime('%Y-%m-%d')
            
            if quantity > 0:
                # Вставка или обновление заказа
                cursor.execute("""
                    IF EXISTS (SELECT 1 FROM Orders WHERE point_id = ? AND order_date = ? AND product_code = ?)
                        UPDATE Orders 
                        SET quantity = ?, product_name = ?, updated_date = GETDATE()
                        WHERE point_id = ? AND order_date = ? AND product_code = ?
                    ELSE
                        INSERT INTO Orders (point_id, order_date, product_code, product_name, quantity)
                        VALUES (?, ?, ?, ?, ?)
                """, (self.point_id, date_string, product_code, 
                     quantity, product_name, self.point_id, date_string, product_code,
                     self.point_id, date_string, product_code, product_name, quantity))
            else:
                # Удаление заказа
                cursor.execute("""
                    DELETE FROM Orders 
                    WHERE point_id = ? AND order_date = ? AND product_code = ?
                """, (self.point_id, date_string, product_code))
            
            self.db_connection.commit()
            
            # ИСПРАВЛЕНИЕ: Немедленное обновление кеша заказов
            if date_string not in self.orders_data:
                self.orders_data[date_string] = {}
            
            if quantity > 0:
                self.orders_data[date_string][product_code] = quantity
            else:
                if product_code in self.orders_data[date_string]:
                    del self.orders_data[date_string][product_code]
                    # Если в дне больше нет заказов, удаляем дату из кеша
                    if not self.orders_data[date_string]:
                        del self.orders_data[date_string]
            
            self.logger.info(f"Обновлено количество товара {product_code}: {quantity}")
            return True
            
        except Exception as e:
            self.logger.error(f"Ошибка обновления заказа: {e}")
            messagebox.showerror("Ошибка", f"Не удалось обновить заказ: {e}")
            return False

def main():
    root = tk.Tk()
    app = ClientApp(root)
    
    def on_closing():
        app.logger.info("Закрытие клиентского приложения")
        if app.db_connection:
            app.db_connection.close()
            app.logger.info("Подключение к БД закрыто")
        root.destroy()
    
    root.protocol("WM_DELETE_WINDOW", on_closing)
    root.mainloop()

if __name__ == "__main__":
    main()
