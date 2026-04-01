# import tkinter as tk
# from tkinter import ttk, scrolledtext
# import re


# class ValidatingEntry(tk.Entry):
#     """
#     Entry с валидацией ввода
#     """
#     def __init__(self, parent, validate_func=None, *args, **kwargs):
#         super().__init__(parent, *args, **kwargs)
#         self.validate_func = validate_func
#         self.var = tk.StringVar()
#         self.config(textvariable=self.var)
#         self.var.trace('w', self._validate)
    
#     def _validate(self, *args):
#         """
#         Валидация ввода
#         """
#         value = self.var.get()
#         if self.validate_func and not self.validate_func(value):
#             # Если валидация не проходит, можно изменить цвет фона
#             self.config(bg="#ffcccc")  # Светло-красный цвет
#         else:
#             self.config(bg="white")  # Стандартный белый цвет
    
#     def set_validation(self, validate_func):
#         """
#         Установка функции валидации
#         """
#         self.validate_func = validate_func


# class FormulaInputFrame(tk.Frame):
#     """
#     Фрейм для ввода формулы и ячейки
#     """
#     def __init__(self, parent, execute_callback=None, *args, **kwargs):
#         super().__init__(parent, *args, **kwargs)
#         self.execute_callback = execute_callback
#         self.setup_ui()
    
#     def setup_ui(self):
#         """
#         Создание интерфейса для ввода формулы
#         """
#         # Метка для формулы
#         tk.Label(self, text="Formula:", font=("Arial", 10, "bold")).pack(anchor=tk.W)
        
#         # Текстовое поле для формулы
#         self.formula_text = tk.Text(self, height=4, width=50, font=("Arial", 10))
#         self.formula_text.pack(fill=tk.X, pady=5)
        
#         # Метка для ячейки
#         tk.Label(self, text="Target Cell (e.g., A1):", font=("Arial", 10, "bold")).pack(anchor=tk.W, pady=(10, 0))
        
#         # Поле ввода для ячейки с валидацией
#         self.cell_var = tk.StringVar()
#         self.cell_entry = ValidatingEntry(
#             self, 
#             textvariable=self.cell_var,
#             validate_func=self.validate_cell_reference,
#             font=("Arial", 10)
#         )
#         self.cell_entry.pack(fill=tk.X, pady=5)
        
#         # Кнопка выполнения
#         self.execute_btn = tk.Button(
#             self,
#             text="Execute Formula",
#             command=self.execute_formula,
#             bg="#4CAF50",
#             fg="white",
#             font=("Arial", 10, "bold"),
#             height=2
#         )
#         self.execute_btn.pack(fill=tk.X, pady=10)
    
#     def validate_cell_reference(self, cell_ref):
#         """
#         Проверка формата ссылки на ячейку
#         """
#         if not cell_ref:
#             return True  # Позволяем пустое значение
#         pattern = r'^[A-Z]{1,3}[1-9][0-9]{0,6}$'  # Формат ячейки (например, A1, Z100)
#         return bool(re.match(pattern, cell_ref.upper()))
    
#     def execute_formula(self):
#         """
#         Вызов callback для выполнения формулы
#         """
#         formula = self.formula_text.get("1.0", tk.END).strip()
#         target_cell = self.cell_var.get().strip().upper()
        
#         if not formula:
#             self.show_error("Please enter a formula")
#             return
        
#         if not target_cell:
#             self.show_error("Please enter a target cell")
#             return
        
#         if not self.validate_cell_reference(target_cell):
#             self.show_error(f"Invalid cell reference: {target_cell}")
#             return
        
#         if self.execute_callback:
#             self.execute_callback(formula, target_cell)
    
#     def show_error(self, message):
#         """
#         Отображение сообщения об ошибке
#         """
#         # Можно добавить более красивое отображение ошибок
#         print(f"Error: {message}")
    
#     def get_values(self):
#         """
#         Получение значений формулы и ячейки
#         """
#         formula = self.formula_text.get("1.0", tk.END).strip()
#         target_cell = self.cell_var.get().strip().upper()
#         return formula, target_cell
    
#     def set_values(self, formula="", target_cell=""):
#         """
#         Установка значений формулы и ячейки
#         """
#         self.formula_text.delete("1.0", tk.END)
#         self.formula_text.insert(tk.END, formula)
#         self.cell_var.set(target_cell)


# class ResultsDisplay(scrolledtext.ScrolledText):
#     """
#     Компонент для отображения результатов
#     """
#     def __init__(self, parent, *args, **kwargs):
#         super().__init__(parent, state=tk.DISABLED, *args, **kwargs)
#         self.config(font=("Arial", 10))
        
#         # Настройка тегов для форматирования текста
#         self.tag_configure("success", foreground="green", font=("Arial", 10, "bold"))
#         self.tag_configure("error", foreground="red", font=("Arial", 10, "bold"))
#         self.tag_configure("info", foreground="blue", font=("Arial", 10))
#         self.tag_configure("timestamp", foreground="gray", font=("Arial", 9))
    
#     def add_result(self, message, tag="info"):
#         """
#         Добавление результата с возможностью форматирования
#         """
#         self.config(state=tk.NORMAL)
        
#         # Добавляем временную метку
#         import datetime
#         timestamp = datetime.datetime.now().strftime("%H:%M:%S")
#         self.insert(tk.END, f"[{timestamp}] ", "timestamp")
        
#         # Добавляем сообщение
#         self.insert(tk.END, f"{message}\n\n", tag)
        
#         # Прокручиваем к последнему сообщению
#         self.see(tk.END)
        
#         # Блокируем редактирование
#         self.config(state=tk.DISABLED)
    
#     def clear_results(self):
#         """
#         Очистка области результатов
#         """
#         self.config(state=tk.NORMAL)
#         self.delete(1.0, tk.END)
#         self.config(state=tk.DISABLED)


# class StatusBar(tk.Frame):
#     """
#     Статусная строка
#     """
#     def __init__(self, parent, *args, **kwargs):
#         super().__init__(parent, *args, **kwargs)
#         self.setup_ui()
    
#     def setup_ui(self):
#         """
#         Создание элементов статусной строки
#         """
#         self.status_var = tk.StringVar(value="Ready")
#         self.status_label = tk.Label(
#             self, 
#             textvariable=self.status_var,
#             relief=tk.SUNKEN,
#             anchor=tk.W,
#             font=("Arial", 9),
#             bg="#f0f0f0"
#         )
#         self.status_label.pack(fill=tk.X, padx=2, pady=2)
    
#     def set_status(self, message):
#         """
#         Установка сообщения в статусной строке
#         """
#         self.status_var.set(message)
    
#     def clear_status(self):
#         """
#         Очистка статуса
#         """
#         self.status_var.set("Ready")


# class AssistantWindow(tk.Toplevel):
#     """
#     Вспомогательное окно ассистента
#     """
#     def __init__(self, parent, title="Excel AI Assistant", *args, **kwargs):
#         super().__init__(parent, *args, **kwargs)
#         self.title(title)
#         self.geometry("500x600")
#         self.setup_ui()
        
#         # Центрируем окно на экране
#         self.center_window()
    
#     def setup_ui(self):
#         """
#         Создание пользовательского интерфейса окна
#         """
#         # Основной контейнер
#         main_frame = tk.Frame(self)
#         main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
#         # Заголовок
#         title_label = tk.Label(main_frame, text="Excel AI Assistant", font=("Arial", 16, "bold"))
#         title_label.pack(pady=10)
        
#         # Фрейм для ввода
#         self.input_frame = FormulaInputFrame(main_frame)
#         self.input_frame.pack(fill=tk.X, pady=10)
        
#         # Метка для результатов
#         tk.Label(main_frame, text="Results:", font=("Arial", 10, "bold")).pack(anchor=tk.W, pady=(10, 0))
        
#         # Область результатов
#         self.results_display = ResultsDisplay(main_frame, height=15)
#         self.results_display.pack(fill=tk.BOTH, expand=True, pady=5)
        
#         # Статусная строка
#         self.status_bar = StatusBar(self)
#         self.status_bar.pack(fill=tk.X, side=tk.BOTTOM)
    
#     def center_window(self):
#         """
#         Центрирование окна на экране
#         """
#         self.update_idletasks()
#         width = self.winfo_width()
#         height = self.winfo_height()
#         x = (self.winfo_screenwidth() // 2) - (width // 2)
#         y = (self.winfo_screenheight() // 2) - (height // 2)
#         self.geometry(f'{width}x{height}+{x}+{y}')
    
#     def show_result(self, message, tag="info"):
#         """
#         Отображение результата
#         """
#         self.results_display.add_result(message, tag)
        
#     def set_status(self, message):
#         """
#         Установка статуса
#         """
#         self.status_bar.set_status(message)


# class LoadingIndicator(tk.Canvas):
#     """
#     Индикатор загрузки
#     """
#     def __init__(self, parent, size=20, color="blue", *args, **kwargs):
#         super().__init__(parent, width=size, height=size, highlightthickness=0, *args, **kwargs)
#         self.size = size
#         self.color = color
#         self.is_spinning = False
#         self.angle = 0
        
#     def start_animation(self):
#         """
#         Запуск анимации
#         """
#         if not self.is_spinning:
#             self.is_spinning = True
#             self.animate()
    
#     def stop_animation(self):
#         """
#         Остановка анимации
#         """
#         self.is_spinning = False
#         self.delete("all")
    
#     def animate(self):
#         """
#         Анимация вращения
#         """
#         if not self.is_spinning:
#             return
            
#         self.delete("all")
        
#         # Рисуем часть круга для создания эффекта вращения
#         self.create_arc(
#             2, 2, self.size-2, self.size-2,
#             start=self.angle, extent=45, style=tk.PIESLICE,
#             fill=self.color, outline=self.color
#         )
        
#         self.angle = (self.angle + 10) % 360
#         self.after(50, self.animate)