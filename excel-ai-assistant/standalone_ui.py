#!/usr/bin/env python3
"""
Standalone UI for Excel AI Assistant - полноценное окно интерфейса с подключением к нейросети
"""

import tkinter as tk
from tkinter import scrolledtext, ttk, messagebox
import sys
import os
import threading
import json
import requests
import logging
from typing import Dict, Any
import re
import uuid

# Добавляем путь к src для импорта модулей
project_root = os.path.dirname(os.path.abspath(__file__))
src_path = os.path.join(project_root, 'src')
if src_path not in sys.path:
    sys.path.insert(0, src_path)

from src.services.ai_engine import AIEngine
from src.excel_integration.excel_client import ExcelClient

# ПОСТОЯННЫЙ КОД: Установленный API ключ
def get_api_key():
    """ПОСТОЯННО: Возвращаем установленный API ключ"""
    return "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"

def extract_cell_from_text(text):
    """
    Извлекает ячейку Excel из текста запроса пользователя
    """
    # Регулярное выражение для поиска ячеек Excel (например, A1, G2, Z100 и т.д.)
    pattern = r'\b[A-Z]{1,3}[1-9][0-9]{0,6}\b'
    matches = re.findall(pattern, text.upper())

    # Возвращаем последнюю найденную ячейку (предполагаем, что целевая ячейка упоминается позже в тексте)
    if matches:
        return matches[-1]  # Возвращаем последнюю найденную ячейку
    return None

# ПОСТОЯННЫЙ КОД: Заглушка для AI-движка
class AIEngineStub:
    """Заглушка для AI-движка (временная реализация)"""
    def __init__(self, api_key=None):
        self.api_key = api_key
        if api_key:
            # Используем реальный AIEngine если есть API ключ
            try:
                from src.services.ai_engine import AIEngine
                self.real_engine = AIEngine()
                self.using_real_engine = True
            except Exception as e:
                self.using_real_engine = False
                print(f"⚠️ Не удалось инициализировать реальный AIEngine, используем заглушку: {str(e)}")
        else:
            self.using_real_engine = False

    def generate_excel_formula(self, user_query: str, excel_context: Dict[str, Any], model_name: str = None, clarification: str = None) -> Dict[str, Any]:
        """Генерирует Excel формулу по запросу пользователя"""
        if self.using_real_engine and hasattr(self, 'real_engine') and self.real_engine:
            # Используем реальный движок
            return self.real_engine.generate_excel_formula(user_query, excel_context, model_name, clarification)
        else:
            # Возвращаем пример формулы для тестирования
            examples = {
                "sum": "=SUM(A1:A10)",
                "average": "=AVERAGE(B1:B10)",
                "count": "=COUNT(C1:C10)",
                "max": "=MAX(D1:D10)",
                "min": "=MIN(E1:E10)",
                "if": "=IF(F1>100,\"Да\",\"Нет\")",
                "vlookup": "=VLOOKUP(G1,H1:I10,2,FALSE)"
            }

            query_lower = user_query.lower()
            for key, formula in examples.items():
                if key in query_lower:
                    return {
                        'success': True,
                        'formula': formula,
                        'model_used': model_name or 'demo_model',
                        'timestamp': '2024-01-01T00:00:00'
                    }

            # Если не найдено подходящего примера, возвращаем простую сумму
            return {
                'success': True,
                'formula': '=SUM(A1:A10)',
                'model_used': model_name or 'demo_model',
                'timestamp': '2024-01-01T00:00:00'
            }

# ПОСТОЯННЫЙ КОД: Основной класс интерфейса
class ExcelAIAssistantUI(tk.Frame):
    """
    Постоянный интерфейс Excel AI Assistant (будет использоваться в Excel макросе)
    """

    def __init__(self, parent, api_key=None, worksheet_name=None, workbook_name=None):
        super().__init__(parent)
        self.parent = parent
        self.worksheet_name = worksheet_name
        self.workbook_name = workbook_name

        # Сначала создаем интерфейс, чтобы элементы были доступны
        self.setup_ui()

        # Инициализация AI и Excel сервисов (как в chat_interface.py)
        try:
            # Используем постоянный API ключ
            api_key = get_api_key()
            from src.services.ai_engine import AIEngine
            self.ai_engine = AIEngine()

            self.excel_client = ExcelClient()
            self.excel_client.connect()  # Подключаемся к Excel при запуске
            self.add_result("✅ Подключено к Excel и AI сервису")
        except Exception as e:
            self.add_result(f"⚠️ Ошибка подключения: {str(e)}")
            # Используем заглушку для AI-движка
            self.ai_engine = AIEngineStub(api_key)
            self.excel_client = None

        # Инициализация истории формул
        self.formula_history = {}  # Словарь для хранения истории формул: {request_id: [formula1, formula2, ...]}
        self.current_request_id = None  # ID текущего запроса
        
        # Индекс текущей модели для повторной генерации
        self.current_model_index = 0
        self.available_models = [
            "deepseek/deepseek-chat",
            "google/gemini-flash-1.5", 
            "meta-llama/llama-3-8b-instruct"
        ]


    def initialize_ai_engine(self):
        """Инициализация AI-движка с постоянным API ключом"""
        api_key = get_api_key()
        from src.services.ai_engine import AIEngine
        self.ai_engine = AIEngine()

    def setup_ui(self):
        """
        ПОСТОЯННАЯ ФУНКЦИЯ: Создание пользовательского интерфейса
        """
        # Заголовок
        title_frame = tk.Frame(self)
        title_frame.pack(fill=tk.X, padx=10, pady=(10, 5))
        
        title_label = tk.Label(
            title_frame, 
            text="Excel AI Assistant", 
            font=("Arial", 14, "bold"),
            fg="#1E3A8A"
        )
        title_label.pack(side=tk.LEFT)

        # Основной фрейм для элементов управления
        input_frame = tk.Frame(self)
        input_frame.pack(fill=tk.X, padx=10, pady=5)

        # Фрейм для запроса и кнопки очистки
        request_frame = tk.Frame(input_frame)
        request_frame.pack(fill=tk.X, pady=5)

        # Поле для ввода запроса пользователя на естественном языке
        tk.Label(request_frame, text="Ваш запрос (на русском или английском):", font=("Arial", 10, "bold")).pack(anchor=tk.W)

        # Фрейм для текстового поля и кнопки очистки
        request_text_frame = tk.Frame(request_frame)
        request_text_frame.pack(fill=tk.X, pady=2)

        self.request_entry = tk.Text(request_text_frame, height=3, width=50, font=("Arial", 10), relief=tk.SUNKEN, bd=1)
        self.request_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # Кнопка очистки запроса
        self.clear_request_btn = tk.Button(
            request_text_frame,
            text="🗑️",
            command=self.clear_request,
            bg="#f44336",
            fg="white",
            font=("Arial", 9, "bold"),
            width=3,
            cursor="hand2"
        )
        self.clear_request_btn.pack(side=tk.RIGHT, padx=(5, 0))

        # Фрейм для кнопок генерации
        buttons_frame = tk.Frame(input_frame)
        buttons_frame.pack(fill=tk.X, pady=5)

        # Фрейм для уточнений
        clarification_frame = tk.Frame(input_frame)
        clarification_frame.pack(fill=tk.X, pady=5)

        # Поле для ввода уточнений к формуле
        tk.Label(clarification_frame, text="Уточнения к формуле:", font=("Arial", 10, "bold")).pack(anchor=tk.W)

        self.clarification_entry = tk.Text(clarification_frame, height=2, width=50, font=("Arial", 10), relief=tk.SUNKEN, bd=1)
        self.clarification_entry.pack(fill=tk.X, pady=2)

        # Кнопка генерации формулы из запроса
        self.generate_btn = tk.Button(
            buttons_frame,
            text="🤖 Сгенерировать формулу",
            command=self.generate_formula_from_request,
            bg="#2196F3",
            fg="white",
            font=("Arial", 10, "bold"),
            height=2,
            cursor="hand2"
        )
        self.generate_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))

        # Кнопка повторной генерации формулы
        self.regenerate_btn = tk.Button(
            buttons_frame,
            text="🔄 Повторно сгенерировать",
            command=self.regenerate_formula,
            bg="#FF9800",
            fg="white",
            font=("Arial", 10, "bold"),
            height=2,
            cursor="hand2",
            state=tk.DISABLED  # Изначально отключена
        )
        self.regenerate_btn.pack(side=tk.RIGHT, fill=tk.X, expand=True, padx=(5, 0))

        # Разделитель
        separator = ttk.Separator(input_frame, orient='horizontal')
        separator.pack(fill=tk.X, pady=10)

        # Фрейм для формулы и кнопки очистки
        formula_frame = tk.Frame(input_frame)
        formula_frame.pack(fill=tk.X, pady=5)

        # Поле для отображения/ввода сгенерированной формулы
        tk.Label(formula_frame, text="Сгенерированная формула:", font=("Arial", 10, "bold")).pack(anchor=tk.W, pady=(10, 0))

        # Фрейм для текстового поля формулы и кнопки очистки
        formula_text_frame = tk.Frame(formula_frame)
        formula_text_frame.pack(fill=tk.X, pady=2)

        self.formula_entry = tk.Text(formula_text_frame, height=4, width=50, font=("Arial", 11), relief=tk.SUNKEN, bd=1)
        self.formula_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, pady=(0, 5))

        # Кнопка очистки формулы
        self.clear_formula_btn = tk.Button(
            formula_text_frame,
            text="🗑️",
            command=self.clear_formula,
            bg="#f44336",
            fg="white",
            font=("Arial", 9, "bold"),
            width=3,
            cursor="hand2"
        )
        self.clear_formula_btn.pack(side=tk.RIGHT, padx=(5, 0), pady=(0, 5))

        # Фрейм для ячейки и кнопки выполнения
        execution_frame = tk.Frame(input_frame)
        execution_frame.pack(fill=tk.X, pady=5)
        
        # Поле для ввода ячейки
        cell_frame = tk.Frame(execution_frame)
        cell_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        tk.Label(cell_frame, text="Ячейка или диапазон для вставки:", font=("Arial", 10)).pack(anchor=tk.W)
        self.cell_entry = tk.Entry(cell_frame, font=("Arial", 10), relief=tk.SUNKEN, bd=1)
        self.cell_entry.pack(fill=tk.X, pady=2)
        self.cell_entry.insert(0, "A1")  # Значение по умолчанию

        # Привязка стандартных сочетаний клавиш для работы с буфером обмена
        self.cell_entry.bind('<Control-c>', self.copy_text)
        self.cell_entry.bind('<Control-v>', self.paste_text)
        self.cell_entry.bind('<Button-2>', self.paste_text)

        # Кнопка выполнения
        self.execute_btn = tk.Button(
            execution_frame,
            text="✅ Вставить в Excel",
            command=self.execute_formula,
            bg="#4CAF50",
            fg="white",
            font=("Arial", 10, "bold"),
            height=2,
            cursor="hand2"
        )
        self.execute_btn.pack(side=tk.RIGHT, padx=(10, 0))

        # Фрейм для результатов и кнопки очистки
        results_frame = tk.Frame(self)
        results_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # Заголовок и кнопка очистки результатов
        results_header_frame = tk.Frame(results_frame)
        results_header_frame.pack(fill=tk.X, pady=(10, 0))

        tk.Label(results_header_frame, text="Результаты:", font=("Arial", 10, "bold")).pack(side=tk.LEFT)

        # Кнопка очистки результатов
        self.clear_results_new_btn = tk.Button(
            results_header_frame,
            text="🗑️",
            command=self.clear_results,
            bg="#f44336",
            fg="white",
            font=("Arial", 9, "bold"),
            width=3,
            cursor="hand2"
        )
        self.clear_results_new_btn.pack(side=tk.RIGHT)

        # Область для отображения результатов
        self.results_area = scrolledtext.ScrolledText(
            results_frame,
            height=12,
            width=60,
            font=("Arial", 10),
            state=tk.DISABLED,
            relief=tk.SUNKEN,
            bd=1
        )
        self.results_area.pack(fill=tk.BOTH, expand=True, pady=5)

        # Кнопки управления
        button_frame = tk.Frame(self)
        button_frame.pack(fill=tk.X, padx=10, pady=5)

        self.clear_btn = tk.Button(
            button_frame,
            text="🗑️ Очистить результаты",
            command=self.clear_results,
            bg="#f44336",
            fg="white",
            font=("Arial", 10),
            cursor="hand2"
        )
        self.clear_btn.pack(side=tk.LEFT)

        # Фрейм для истории формул
        history_frame = tk.LabelFrame(self, text="История сгенерированных формул", font=("Arial", 10, "bold"), padx=5, pady=5)
        history_frame.pack(fill=tk.X, padx=10, pady=5)

        # Canvas и Scrollbar для истории формул (на случай большого количества формул)
        canvas_frame = tk.Frame(history_frame)
        canvas_frame.pack(fill=tk.BOTH, expand=True)

        self.history_canvas = tk.Canvas(canvas_frame, height=100)
        scrollbar = ttk.Scrollbar(canvas_frame, orient="vertical", command=self.history_canvas.yview)
        self.history_scrollable_frame = tk.Frame(self.history_canvas)

        self.history_scrollable_frame.bind(
            "<Configure>",
            lambda e: self.history_canvas.configure(scrollregion=self.history_canvas.bbox("all"))
        )

        self.history_canvas.create_window((0, 0), window=self.history_scrollable_frame, anchor="nw")
        self.history_canvas.configure(yscrollcommand=scrollbar.set)

        self.history_canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # Привязка прокрутки к колесу мыши
        def _on_mousewheel(event):
            self.history_canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        
        self.history_canvas.bind("<MouseWheel>", _on_mousewheel)

    def update_formula_history_display(self):
        """
        Обновление отображения истории формул в интерфейсе
        """
        # Очищаем предыдущие элементы
        for widget in self.history_scrollable_frame.winfo_children():
            widget.destroy()

        # Проверяем, есть ли история для текущего запроса
        if self.current_request_id and self.current_request_id in self.formula_history:
            formulas = self.formula_history[self.current_request_id]
            
            # Создаем переменную для хранения выбранной формулы
            self.selected_formula_var = tk.StringVar(value=formulas[0] if formulas else "")
            
            # Отображаем все сгенерированные формулы как радиокнопки
            for i, formula in enumerate(formulas):
                rb = tk.Radiobutton(
                    self.history_scrollable_frame,
                    text=f"Формула {i+1}: {formula}",
                    variable=self.selected_formula_var,
                    value=formula,
                    anchor="w",
                    justify=tk.LEFT,
                    wraplength=500
                )
                rb.pack(fill=tk.X, pady=2, padx=5)
                
                # Привязываем событие изменения выбора
                rb.bind("<ButtonRelease-1>", self.on_formula_select)
    
    def on_formula_select(self, event=None):
        """
        Обработка выбора формулы из истории
        """
        selected_formula = self.selected_formula_var.get()
        if selected_formula:
            # Обновляем поле формулы с выбранной формулой
            self.formula_entry.delete(1.0, tk.END)
            self.formula_entry.insert(tk.END, selected_formula)
    
    def regenerate_formula(self):
        """
        Повторная генерация формулы с использованием другой нейросети
        """
        try:
            # Проверяем, есть ли текущий запрос
            if not self.current_request_id or self.current_request_id not in self.formula_history:
                self.add_result("❌ Нет активного запроса для повторной генерации")
                return
            
            # Получаем исходный запрос пользователя
            user_request = self.request_entry.get("1.0", tk.END).strip()
            if not user_request:
                self.add_result("❌ Нет доступного запроса для повторной генерации")
                return
            
            # Переключаемся на следующую модель
            self.current_model_index = (self.current_model_index + 1) % len(self.available_models)
            selected_model = self.available_models[self.current_model_index]
            
            # Показываем индикатор загрузки
            self.regenerate_btn.config(state=tk.DISABLED, text="⏳ Повторная генерация...")
            
            # Запускаем повторную генерацию в отдельном потоке
            threading.Thread(
                target=self._regenerate_formula_thread,
                args=(user_request, selected_model),
                daemon=True
            ).start()
            
        except Exception as e:
            self.add_result(f"❌ Ошибка в повторной генерации формулы: {str(e)}")
    
    def _regenerate_formula_thread(self, user_request, model_name):
        """
        ВНУТРЕННЯЯ ФУНКЦИЯ: Повторная генерация формулы в отдельном потоке
        """
        try:
            # Получаем контекст из Excel
            excel_context = self.get_excel_context()
            
            # Получаем уточнения из поля ввода
            clarification = self.clarification_entry.get("1.0", tk.END).strip()

            # Генерируем формулу с помощью нейросети, используя выбранную модель
            self.add_result(f"⏳ Повторная генерация формулы с использованием {model_name}...")
            
            result = self.ai_engine.generate_excel_formula(user_request, excel_context, model_name, clarification)
            
            if result['success']:
                generated_formula = result['formula']
                model_used = result['model_used']

                # Сохраняем сгенерированную формулу в историю
                if self.current_request_id and self.current_request_id in self.formula_history:
                    # Проверяем, не дублируется ли формула
                    if generated_formula not in self.formula_history[self.current_request_id]:
                        self.formula_history[self.current_request_id].append(generated_formula)
                    else:
                        self.add_result(f"⚠️ Сгенерированная формула уже существует в истории: {generated_formula}")
                        return
                
                # Обновляем поле формулы, если оно пусто или содержит предыдущую формулу
                current_formula = self.formula_entry.get("1.0", tk.END).strip()
                if not current_formula or current_formula in self.formula_history[self.current_request_id][:-1]:
                    self.formula_entry.delete(1.0, tk.END)
                    self.formula_entry.insert(tk.END, generated_formula)

                self.add_result(f"✅ Формула успешно сгенерирована с помощью {model_used}")
                self.add_result(f"   Сгенерированная формула: {generated_formula}")
                
                # Обновляем интерфейс истории формул
                self.update_formula_history_display()
            else:
                error_msg = result.get('error', 'Неизвестная ошибка')
                self.add_result(f"❌ Ошибка генерации формулы: {error_msg}")

        except Exception as e:
            self.add_result(f"❌ Ошибка в работе нейросети: {str(e)}")
        finally:
            # Возвращаем кнопку в нормальное состояние
            self.regenerate_btn.config(state=tk.NORMAL, text="🔄 Повторно сгенерировать")


    def copy_text(self, event):
        """Копирование текста в буфер обмена"""
        try:
            # Получаем выделенный текст
            selected_text = event.widget.selection_get()
            # Копируем в буфер обмена
            event.widget.clipboard_clear()
            event.widget.clipboard_append(selected_text)
        except tk.TclError:
            # Если ничего не выделено
            pass
        return "break"


    def paste_text(self, event):
        """Вставка текста из буфера обмена"""
        try:
            # Вставляем текст из буфера обмена
            clipboard_text = event.widget.clipboard_get()
            # Вставляем в текущую позицию курсора
            event.widget.insert(tk.INSERT, clipboard_text)
        except tk.TclError:
            # Если буфер обмена пуст
            pass
        return "break"


    def generate_formula_from_request(self):
        """
        ПОСТОЯННАЯ ФУНКЦИЯ: Генерация формулы из текстового запроса
        """
        try:
            # Получаем запрос пользователя
            user_request = self.request_entry.get("1.0", tk.END).strip()

            if not user_request:
                self.add_result("❌ Ошибка: Пожалуйста, введите ваш запрос на естественном языке")
                return

            # Генерируем новый request_id для этого запроса
            self.current_request_id = str(uuid.uuid4())
            self.formula_history[self.current_request_id] = []  # Инициализируем пустой список для формул

            # Показываем индикатор загрузки
            self.generate_btn.config(state=tk.DISABLED, text="⏳ Генерация...")

            # Запускаем генерацию в отдельном потоке, чтобы интерфейс не зависал
            threading.Thread(
                target=self._generate_formula_thread,
                args=(user_request,),
                daemon=True
            ).start()

        except Exception as e:
            self.add_result(f"❌ Ошибка в генерации формулы: {str(e)}")

    def _generate_formula_thread(self, user_request):
        """
        ВНУТРЕННЯЯ ФУНКЦИЯ: Генерация формулы в отдельном потоке
        """
        try:
            # Получаем контекст из Excel (в тестовом режиме - пустой)
            excel_context = self.get_excel_context()

            # Извлекаем ячейку из текста запроса
            target_cell = extract_cell_from_text(user_request)
            if target_cell:
                # Устанавливаем найденную ячейку в поле ввода ячейки
                self.cell_entry.delete(0, tk.END)
                self.cell_entry.insert(0, target_cell)
                # Делаем текст жирным для выделения
                self.cell_entry.config(font=("Arial", 10, "bold"))
                self.add_result(f"ℹ️ Найдена целевая ячейка в запросе: {target_cell}")
            else:
                # Если ячейка не найдена, восстанавливаем обычный шрифт
                self.cell_entry.config(font=("Arial", 10))

            # Получаем уточнения из поля ввода
            clarification = self.clarification_entry.get("1.0", tk.END).strip()

            # Генерируем формулу с помощью нейросети
            self.add_result("⏳ Генерация формулы на основе вашего запроса...")

            result = self.ai_engine.generate_excel_formula(user_request, excel_context, None, clarification)

            if result['success']:
                generated_formula = result['formula']
                model_used = result['model_used']

                # Сохраняем сгенерированную формулу в историю
                if self.current_request_id and self.current_request_id in self.formula_history:
                    self.formula_history[self.current_request_id].append(generated_formula)
                
                # Очищаем поле формулы и вставляем сгенерированную формулу
                self.formula_entry.delete(1.0, tk.END)
                self.formula_entry.insert(tk.END, generated_formula)

                self.add_result(f"✅ Формула успешно сгенерирована с помощью {model_used}")
                self.add_result(f"   Сгенерированная формула: {generated_formula}")
                
                # Обновляем интерфейс истории формул
                self.update_formula_history_display()
            else:
                error_msg = result.get('error', 'Неизвестная ошибка')
                self.add_result(f"❌ Ошибка генерации формулы: {error_msg}")

        except Exception as e:
            self.add_result(f"❌ Ошибка в работе нейросети: {str(e)}")
        finally:
            # Возвращаем кнопку в нормальное состояние
            self.generate_btn.config(state=tk.NORMAL, text="🤖 Сгенерировать формулу")
            
            # Активируем кнопку повторной генерации после первой генерации
            if self.current_request_id and self.current_request_id in self.formula_history and len(self.formula_history[self.current_request_id]) > 0:
                self.regenerate_btn.config(state=tk.NORMAL)

    def execute_formula(self):
        """
        ПОСТОЯННАЯ ФУНКЦИЯ: Выполнение формулы в Excel (реальная интеграция)
        """
        try:
            # Получаем формулу и ячейку из полей ввода
            formula = self.formula_entry.get("1.0", tk.END).strip()
            target_cell = self.cell_entry.get().strip().upper()

            if not formula:
                self.add_result("❌ Ошибка: Пожалуйста, введите формулу")
                return

            if not target_cell:
                self.add_result("❌ Ошибка: Пожалуйста, введите ячейку для вставки")
                return

            # Проверяем формат ячейки - теперь поддерживаем как одиночные ячейки, так и диапазоны
            if not self.is_valid_cell_reference(target_cell) and not self.is_valid_range_reference(target_cell):
                self.add_result(f"❌ Ошибка: Неверный формат ячейки или диапазона '{target_cell}'")
                return

            # Проверяем, что Excel-клиент инициализирован
            if not self.excel_client or not self.excel_client.is_connected():
                # Пытаемся подключиться к Excel если клиент не инициализирован
                if not self.excel_client:
                    self.excel_client = ExcelClient()
                self.excel_client.connect()

            # Выполняем запись формулы через ExcelClient
            if self.excel_client and self.excel_client.is_connected():
                # ExcelClient теперь всегда использует активный лист,
                # поэтому нам не нужно вручную переключаться между листами

                # Если это диапазон (например, A:A или A1:A100), обрабатываем по-другому
                if ':' in target_cell:
                    success = self.excel_client.write_formula_to_range(target_cell, formula)
                else:
                    success = self.excel_client.write_formula(target_cell, formula)

                if success:
                    # Показываем результат
                    result_msg = f"✅ Формула '{formula}' вставлена в {target_cell}"
                    self.add_result(result_msg)
                else:
                    self.add_result(f"❌ Не удалось записать формулу в {target_cell}")
            else:
                # Эмулируем выполнение (в реальной версии будет подключение к Excel)
                self.add_result(f"✅ Формула '{formula}' будет вставлена в {target_cell}")
                self.add_result("   (В реальной версии это выполнится в Excel)")

        except Exception as e:
            error_msg = f"❌ Ошибка выполнения формулы: {str(e)}"
            self.add_result(error_msg)

    def is_valid_range_reference(self, range_ref):
        """
        ПРОВЕРКА: Проверяет, является ли ссылка на диапазон допустимой
        Поддерживает форматы: A:A, A1:A100, $A:$Z, $A$1:$B$100 и т.д.
        """
        import re
        # Паттерн для проверки диапазона Excel (например, A1:B5, A:A, $A$1:$B$10)
        pattern = r'^\$?[A-Z]{1,3}\$?[0-9]*:\$?[A-Z]{1,3}\$?[0-9]*$|^([A-Z]{1,3}):([A-Z]{1,3})$'
        return bool(re.match(pattern, range_ref))

    def get_excel_context(self) -> dict:
        """
        ПОСТОЯННАЯ ФУНКЦИЯ: Получаем контекст из Excel для передачи в AI
        """
        context = {
            'selected_range': 'unknown',
            'active_cell': 'unknown',
            'sample_data': [],
            'data_types': 'unknown'
        }

        try:
            if self.excel_client and self.excel_client.is_connected():
                # Получаем выделенный диапазон
                selected_range = self.excel_client.get_selected_range()
                if selected_range:
                    context['selected_range'] = selected_range

                # Получаем информацию о структуре данных
                structure = self.excel_client.detect_data_structure()
                if structure:
                    context['sample_data'] = structure.get('columns', [])[:5]  # Берем первые 5 колонок
                    context['data_types'] = [col.get('type', 'unknown') for col in context['sample_data']]

                # Получаем имя активного листа
                workbook_info = self.excel_client.get_workbook_info()
                if workbook_info:
                    context['active_cell'] = f"{workbook_info.get('active_sheet', 'Sheet1')}!A1"
        except Exception as e:
            # Если не удалось получить контекст, используем значения по умолчанию
            self.add_result(f"⚠️ Не удалось получить контекст Excel: {str(e)}")

        return context

    def is_valid_cell_reference(self, cell_ref):
        """
        ПОСТОЯННАЯ ФУНКЦИЯ: Проверяет, является ли ссылка на ячейку допустимой
        """
        pattern = r'^[A-Z]{1,3}[1-9][0-9]{0,6}$'  # Простая проверка формата ячейки (например, A1, Z100, ABC999999)
        return bool(re.match(pattern, cell_ref))

    def add_result(self, message):
        """
        ПОСТОЯННАЯ ФУНКЦИЯ: Добавляет сообщение в область результатов
        """
        self.results_area.config(state=tk.NORMAL)
        self.results_area.insert(tk.END, f"{message}\n\n")
        self.results_area.see(tk.END)  # Прокручиваем к последнему сообщению
        self.results_area.config(state=tk.DISABLED)

    def clear_request(self):
        """
        НОВАЯ ФУНКЦИЯ: Очищает поле ввода запроса
        """
        self.request_entry.delete(1.0, tk.END)

    def clear_formula(self):
        """
        НОВАЯ ФУНКЦИЯ: Очищает поле сгенерированной формулы
        """
        self.formula_entry.delete(1.0, tk.END)

    def clear_results(self):
        """
        ПОСТОЯННАЯ ФУНКЦИЯ: Очищает область результатов
        """
        self.results_area.config(state=tk.NORMAL)
        self.results_area.delete(1.0, tk.END)
        self.results_area.config(state=tk.DISABLED)

    def process_message(self, message):
        """
        ПОСТОЯННАЯ ФУНКЦИЯ: Обработка входящего сообщения (например, из COM)
        """
        self.add_result(f"Получено сообщение: {message}")
        return "Сообщение обработано успешно"


class MainApp:
    """
    ПОСТОЯННЫЙ КЛАСС: Приложение для запуска UI
    """
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Excel AI Assistant - Рабочий режим")
        self.root.geometry("700x800")
        self.root.minsize(600, 600)
        
        # Добавляем иконку приложения (если есть)
        try:
            # ВРЕМЕННЫЙ КОД: добавляем иконку если файл есть
            icon_path = os.path.join(os.path.dirname(__file__), "icon.ico")
            if os.path.exists(icon_path):
                self.root.iconbitmap(icon_path)
        except:
            pass  # Игнорируем ошибки с иконкой
        
        # Центрируем окно на экране
        self.center_window()

        # ВРЕМЕННЫЙ КОД: Добавляем горячие клавиши для тестирования
        # (клавиши будут добавлены после создания assistant_ui в main())

    def center_window(self):
        """
        ВСПОМОГАТЕЛЬНАЯ ФУНКЦИЯ: Центрирование окна на экране
        """
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')

    def run(self):
        self.root.mainloop()


def main(worksheet_name=None, workbook_name=None):
    """
    Запуск основного приложения
    """
    print("Запуск Excel AI Assistant...")
    print("Интерфейс готов к использованию")

    # Запрашиваем API ключ до создания основного окна
    api_key = get_api_key()

    app = MainApp()
    # Создаем интерфейс с API ключом и информацией о листе/книге
    app.assistant_ui = ExcelAIAssistantUI(app.root, api_key, worksheet_name, workbook_name)
    app.assistant_ui.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
    # Добавляем горячие клавиши
    app.root.bind('<Control-Return>', lambda e: app.assistant_ui.generate_formula_from_request())
    app.root.bind('<F5>', lambda e: app.assistant_ui.execute_formula())

    app.run()


if __name__ == "__main__":
    main()