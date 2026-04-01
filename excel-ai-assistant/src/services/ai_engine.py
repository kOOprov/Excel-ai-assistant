import os
import json
import logging
import requests
from typing import Dict, List, Optional, Any, Tuple
from datetime import datetime
import re
import time


# Используем постоянный API ключ
OPENROUTER_API_KEY = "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"

if not OPENROUTER_API_KEY:
    raise ValueError("OpenRouter API ключ не предоставлен. Установите переменную окружения OPENROUTER_API_KEY или введите ключ при запуске.")

class AIEngine:
    """
    AI Engine для генерации Excel формул через OpenRouter API.
    Обеспечивает ротацию между моделями и безопасную генерацию формул.
    """

    def __init__(self):
        self.api_key = OPENROUTER_API_KEY
        # Настройки API
        self.base_url = "https://openrouter.ai/api/v1/chat/completions"
        self.request_timeout = 30  # Таймаут запроса в секундах
        self.max_tokens = 200      # Максимальное количество токенов
        self.temperature = 0.1     # Температура для детерминированного результата

        # Модели OpenRouter - в порядке приоритета
        self.models = [
            "deepseek/deepseek-chat",      # Основная модель для сложных формул
            "google/gemini-flash-1.5",     # Быстрая альтернатива для простых запросов
            "meta-llama/llama-3-8b-instruct"  # Резервная модель
        ]

        self.current_model_index = 0
        self.headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Content-Type": "application/json"
        }

        # Настройка логирования
        self.logger = logging.getLogger(__name__)
        if not self.logger.handlers:
            handler = logging.StreamHandler()
            formatter = logging.Formatter(
                '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
            )
            handler.setFormatter(formatter)
            self.logger.addHandler(handler)
            self.logger.setLevel(logging.INFO)

    def get_current_model(self) -> str:
        """Возвращает текущую модель для запроса"""
        return self.models[self.current_model_index]

    def rotate_model(self) -> str:
        """Переключается на следующую модель в списке и возвращает её"""
        self.current_model_index = (self.current_model_index + 1) % len(self.models)
        model = self.get_current_model()
        self.logger.info(f"Переключение на модель: {model}")
        return model

    def reset_to_primary_model(self):
        """Сбрасывает на основную (первую) модель"""
        self.current_model_index = 0
        self.logger.info(f"Сброс на основную модель: {self.models[0]}")

    def _construct_prompt(self, user_query: str, excel_context: Dict[str, Any], clarification: str = None) -> str:
        """
        Создает промпт с инструкцией для генерации Excel формулы
        """
        # Извлекаем контекст из Excel
        selected_range = excel_context.get('selected_range', 'неизвестно')
        active_cell = excel_context.get('active_cell', 'неизвестно')
        sample_data = excel_context.get('sample_data', [])
        data_types = excel_context.get('data_types', 'неизвестно')

        # Формируем промпт
        prompt = f"""
Ты - специализированный AI ассистент для генерации Excel формул.
Твоя задача - преобразовать текстовый запрос пользователя в корректную Excel формулу.
ВАЖНО: Возвращай ТОЛЬКО формулу, без каких-либо пояснений, комментариев или дополнительного текста.
Формула должна начинаться со знака "=". Используй только безопасные стандартные функции Excel.

Контекст данных из Excel:
- Выделенный диапазон: {selected_range}
- Активная ячейка: {active_cell}
- Примеры данных: {sample_data}
- Типы данных: {data_types}

Примеры корректных преобразований:
- "сложи числа в столбце A" → =SUM(A:A)
- "найди среднее в B1:B10" → =AVERAGE(B1:B10)
- "если C1 больше 100 то 'Да' иначе 'Нет'" → =IF(C1>100,"Да","Нет")
- "посчитай сумму выделенных ячеек" → =SUM({selected_range})
"""

        # Добавляем уточнения, если они есть
        if clarification:
            prompt += f"\n\nУточнение к запросу: {clarification}"

        prompt += f"\n\nЗапрос пользователя: {user_query}\n\nФормула:"
        return prompt

    def _call_openrouter_api(self, prompt: str, max_retries: int = 1) -> Tuple[Optional[str], bool]:
        """
        Вызывает OpenRouter API с текущей моделью
        Возвращает (ответ, успешно ли)
        """
        current_model = self.get_current_model()

        payload = {
            "model": current_model,
            "messages": [
                {"role": "user", "content": prompt}
            ],
            "temperature": self.temperature,  # Используем настройку из класса
            "max_tokens": self.max_tokens,   # Используем настройку из класса
        }

        try:
            response = requests.post(
                self.base_url,
                headers=self.headers,
                json=payload,
                timeout=self.request_timeout  # Используем настройку из класса
            )

            if response.status_code == 200:
                result = response.json()
                formula = result['choices'][0]['message']['content'].strip()
                return formula, True
            elif response.status_code == 429:
                self.logger.warning(f"Лимит запросов (429) для модели {current_model}")
                return None, False
            elif response.status_code >= 500:
                self.logger.warning(f"Серверная ошибка ({response.status_code}) для модели {current_model}")
                return None, False
            else:
                self.logger.warning(f"Ошибка API ({response.status_code}): {response.text}")
                return None, False

        except requests.exceptions.Timeout:
            self.logger.warning(f"Таймаут запроса для модели {current_model}")
            return None, False
        except requests.exceptions.ConnectionError:
            self.logger.warning(f"Ошибка подключения для модели {current_model}")
            return None, False
        except Exception as e:
            self.logger.error(f"Неизвестная ошибка при вызове API: {str(e)}")
            return None, False

    def generate_excel_formula(self, user_query: str, excel_context: Dict[str, Any], model_name: str = None, clarification: str = None) -> Dict[str, Any]:
        """
        Генерирует Excel формулу по запросу пользователя с учетом контекста из Excel
        """
        self.logger.info(f"Генерация формулы для запроса: '{user_query}'")

        # Создаем промпт с контекстом
        prompt = self._construct_prompt(user_query, excel_context, clarification)

        # Если указана конкретная модель, используем её
        if model_name:
            original_model = self.get_current_model()
            # Устанавливаем указанную модель
            if model_name in self.models:
                self.current_model_index = self.models.index(model_name)
            else:
                self.logger.warning(f"Модель {model_name} не найдена в списке доступных моделей, используется текущая")
            
            # Вызываем API с указанной моделью
            formula, success = self._call_openrouter_api(prompt)
            
            # Восстанавливаем оригинальную модель
            if model_name in self.models:
                self.current_model_index = self.models.index(original_model)
            
            if success and formula:
                # Проверяем, что получен ответ с формулой
                validated_formula = self._validate_and_clean_formula(formula)
                if validated_formula:
                    return {
                        'success': True,
                        'formula': validated_formula,
                        'model_used': model_name if model_name in self.models else original_model,
                        'timestamp': datetime.now().isoformat()
                    }
                else:
                    self.logger.warning(f"Сгенерированная формула не прошла валидацию: {formula}")
                    return {
                        'success': False,
                        'error': 'Сгенерированная формула не прошла валидацию',
                        'model_used': model_name if model_name in self.models else original_model,
                        'timestamp': datetime.now().isoformat()
                    }
            else:
                return {
                    'success': False,
                    'error': 'Не удалось получить корректную формулу с указанной моделью',
                    'model_used': model_name if model_name in self.models else original_model,
                    'timestamp': datetime.now().isoformat()
                }
        else:
            # Логика по умолчанию - перебор моделей
            original_model_index = self.current_model_index

            for attempt in range(len(self.models)):  # Максимум попыток = количество моделей
                self.logger.info(f"Попытка {attempt + 1} с моделью {self.get_current_model()}")

                formula, success = self._call_openrouter_api(prompt)

                if success and formula:
                    # Проверяем, что получен ответ с формулой
                    validated_formula = self._validate_and_clean_formula(formula)
                    if validated_formula:
                        # Успешно - сбрасываем на основную модель
                        self.reset_to_primary_model()
                        return {
                            'success': True,
                            'formula': validated_formula,
                            'model_used': self.get_current_model(),
                            'timestamp': datetime.now().isoformat()
                        }
                    else:
                        self.logger.warning(f"Сгенерированная формула не прошла валидацию: {formula}")

                # Если неудача, переходим к следующей модели
                if attempt < len(self.models) - 1:  # Не переключаться после последней попытки
                    self.rotate_model()

            # Если все попытки неудачны, возвращаем ошибку
            self.reset_to_primary_model()  # Возвращаемся к основной модели

            return {
                'success': False,
                'error': 'Не удалось получить корректную формулу ни от одной из моделей. Проверьте подключение к интернету и API ключ.',
                'model_used': self.models[original_model_index],
                'timestamp': datetime.now().isoformat()
            }

    def _validate_and_clean_formula(self, raw_formula: str) -> Optional[str]:
        """
        Валидирует и очищает сгенерированную формулу Excel
        """
        if not raw_formula:
            return None

        # Очищаем формулу от лишних символов и пробелов
        cleaned_formula = raw_formula.strip()

        # Убираем обрамляющие кавычки, если есть
        if (cleaned_formula.startswith('"') and cleaned_formula.endswith('"')) or \
           (cleaned_formula.startswith("'") and cleaned_formula.endswith("'")):
            cleaned_formula = cleaned_formula[1:-1].strip()

        # Убираем потенциальные обертки кода
        if cleaned_formula.startswith('```'):
            # Находим первую строку с формулой
            lines = cleaned_formula.split('\n')
            for line in lines:
                line = line.strip()
                if line.startswith('```'):
                    continue
                elif line.startswith('='):
                    cleaned_formula = line
                    break

        # Проверяем, начинается ли формула с "="
        if not cleaned_formula.startswith('='):
            # Пытаемся найти формулу в строке
            formula_match = re.search(r'=[A-Z][A-Z0-9]*\s*\(', cleaned_formula, re.IGNORECASE)
            if formula_match:
                # Извлекаем формулу начиная с найденного совпадения
                start_pos = formula_match.start()
                cleaned_formula = cleaned_formula[start_pos:]
                # Убираем лишнее после формулы, если нужно
                formula_end = cleaned_formula.find('\n')
                if formula_end != -1:
                    cleaned_formula = cleaned_formula[:formula_end].strip()
            else:
                # Если не начинается с = и не содержит формулу, возвращаем None
                self.logger.warning(f"Формула не начинается со знака '=': {cleaned_formula}")
                return None

        # Проверяем синтаксис формулы
        if not self._is_valid_excel_formula(cleaned_formula):
            self.logger.warning(f"Формула не прошла синтаксическую проверку: {cleaned_formula}")
            return None

        # Проверяем на безопасность (запрещаем потенциально опасные функции)
        if self._contains_unsafe_functions(cleaned_formula):
            self.logger.warning(f"Формула содержит потенциально опасные функции: {cleaned_formula}")
            return None

        return cleaned_formula

    def _is_valid_excel_formula(self, formula: str) -> bool:
        """
        Проверяет синтаксическую корректность формулы Excel
        """
        try:
            # Проверяем, что скобки сбалансированы
            open_brackets = formula.count('(')
            close_brackets = formula.count(')')

            if open_brackets != close_brackets:
                return False

            # Проверяем базовое регулярное выражение для Excel формулы
            # Разрешаем только безопасные символы: =, A-Z, а-я, 0-9, (), ., :, -, _, пробелы, кавычки для текста
            # и распространенные операторы (+, -, *, /, =, >, <, <>)
            # Включаем кириллические символы для поддержки русских названий листов
            pattern = r'^=[A-ZА-ЯЁ0-9._:() \-+*/=<>,"&{}%$!]+$'
            if not re.match(pattern, formula, re.IGNORECASE):
                return False

            return True
        except Exception:
            return False

    def _contains_unsafe_functions(self, formula: str) -> bool:
        """
        Проверяет, содержит ли формула потенциально опасные функции
        """
        unsafe_functions = [
            'EXEC', 'EVAL', 'CALL', 'REGISTER', 'GET.CELL', 'GET.FORMULA',
            'GET.NAME', 'SET.NAME', 'IF.ERROR', 'INDIRECT', 'CALL', 'EXECUTE',
            'RUN', 'SHEET', 'SHEETS', 'CELL', 'INFO', 'ISERROR', 'ISREF',
            'FORMULATEXT', 'WEBSERVICE', 'FILTERXML', 'ENCODEURL', 'ISBLANK',
            'ISLOGICAL', 'ISNA', 'ISNONTEXT', 'ISNUMBER', 'ISTEXT',
            'DB', 'DSUM', 'DAVERAGE', 'DMIN', 'DMAX', 'DCOUNT', 'DCOUNTA',
            'DGET', 'DPRODUCT', 'DSTDEV', 'DSTDEVP', 'DVAR', 'DVARP'
        ]

        upper_formula = formula.upper()

        for func in unsafe_functions:
            # Проверяем, содержится ли функция как отдельное слово
            if re.search(rf'\b{func}\b', upper_formula):
                return True

        return False