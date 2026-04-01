"""
Главный координатор приложения Excel AI Assistant.

Этот модуль содержит основной класс ExcelAIAssistant, который координирует
работу всех компонентов системы.
"""

from datetime import datetime
from typing import List


class ExcelAIAssistant:
    """
    Главный класс-координатор приложения Excel AI Assistant.
    
    Отвечает за обработку пользовательских команд и координацию работы
    различных сервисов приложения.
    """
    
    def __init__(self):
        """
        Инициализирует экземпляр Excel AI Assistant.
        
        Устанавливает базовые атрибуты и статус приложения.
        """
        # Базовые атрибуты состояния
        self.initialized = True
        self.request_count = 0
        self.mode = "development"
        
        # Статус инициализации
        self._status_message = "Инициализирован"
        
        # История команд (последние 20 команд)
        self.command_history: List[str] = []
        self._max_history_size = 20
        
        # Временная метка инициализации
        self._init_timestamp = datetime.now()
    
    def process_command(self, command: str) -> str:
        """
        Обрабатывает текстовую команду от пользователя.
        
        Args:
            command: Текстовая команда пользователя
            
        Returns:
            Текстовый ответ на команду
            
        Raises:
            ValueError: Если команда пустая или None
            TypeError: Если команда не является строкой
        """
        # Валидация входных данных
        if command is None:
            raise ValueError("Команда не может быть None")
        
        if not isinstance(command, str):
            raise TypeError(f"Команда должна быть строкой, получен {type(command).__name__}")
        
        if not command.strip():
            raise ValueError("Команда не может быть пустой")
        
        try:
            # Увеличиваем счетчик запросов
            self.request_count += 1
            
            # Приводим к нижнему регистру для проверки
            command_lower = command.lower().strip()
            
            # Обработка специальных команд управления
            if "история" in command_lower or "history" in command_lower:
                # Сохраняем команду в историю перед обработкой
                self._add_to_history(command)
                # Показываем последние 5 команд
                last_commands = self.command_history[-5:] if len(self.command_history) > 0 else []
                if not last_commands:
                    return "История команд пуста."
                
                history_text = "Последние 5 команд:\n"
                for idx, cmd in enumerate(last_commands, start=1):
                    history_text += f"{idx}. {cmd}\n"
                return history_text.strip()
            
            elif "очистить историю" in command_lower or "clear history" in command_lower:
                # Сохраняем команду в историю перед очисткой
                self._add_to_history(command)
                count = len(self.command_history) - 1  # Минус текущая команда
                self.clear_history()
                return f"История команд очищена. Удалено {count} команд."
            
            elif "сброс" in command_lower or "reset" in command_lower:
                # Сохраняем команду в историю перед сбросом
                self._add_to_history(command)
                self.reset()
                return "Счетчики сброшены. История команд сохранена."
            
            # Простая логика ответов (заглушка для Фазы 1)
            elif "привет" in command_lower or "hello" in command_lower:
                response = "Привет! Я Excel AI Assistant (режим разработки)"
            
            elif "статус" in command_lower or "status" in command_lower:
                response = "Приложение работает в тестовом режиме"
            
            elif "помощь" in command_lower or "help" in command_lower:
                response = (
                    "Доступные команды:\n"
                    "- Привет / Hello - приветствие\n"
                    "- Статус / Status - текущий статус приложения\n"
                    "- История / History - показать последние 5 команд\n"
                    "- Очистить историю / Clear history - очистить историю\n"
                    "- Сброс / Reset - сбросить счетчики (кроме истории)\n"
                    "- Помощь / Help - эта справка"
                )
            
            else:
                response = f"Команда '{command}' получена. Функциональность в разработке."
            
            # Сохраняем команду в историю (после обработки, чтобы не сохранять служебные команды в историю дважды)
            self._add_to_history(command)
            
            return response
        
        except (ValueError, TypeError) as e:
            # Конкретные исключения валидации
            return f"Ошибка валидации: {str(e)}"
        
        except Exception as e:
            # Общая обработка ошибок
            error_type = type(e).__name__
            return f"Ошибка при обработке команды ({error_type}): {str(e)}"
    
    def get_status(self) -> dict:
        """
        Возвращает текущий статус приложения.
        
        Returns:
            Словарь с информацией о состоянии приложения, включая:
            - initialized: флаг инициализации
            - request_count: количество обработанных запросов
            - mode: режим работы приложения
            - status_message: текстовое сообщение о статусе
            - history_size: размер истории команд
            - init_timestamp: временная метка инициализации
        """
        return {
            "initialized": self.initialized,
            "request_count": self.request_count,
            "mode": self.mode,
            "status_message": self._status_message,
            "history_size": len(self.command_history),
            "init_timestamp": self._init_timestamp.isoformat()
        }
    
    def get_command_history(self) -> List[str]:
        """
        Возвращает список всех команд из истории.
        
        Returns:
            Список команд в порядке их выполнения (от старых к новым).
            Максимальный размер списка - 20 команд.
        """
        return self.command_history.copy()
    
    def clear_history(self):
        """
        Очищает историю выполненных команд.
        
        Удаляет все сохраненные команды из истории.
        """
        self.command_history.clear()
    
    def _add_to_history(self, command: str):
        """
        Добавляет команду в историю, ограничивая размер до максимума.
        
        Args:
            command: Команда для добавления в историю
        """
        self.command_history.append(command)
        # Ограничиваем размер истории
        if len(self.command_history) > self._max_history_size:
            self.command_history = self.command_history[-self._max_history_size:]
    
    def reset(self):
        """
        Сбрасывает состояние приложения (для тестирования).
        
        Восстанавливает начальные значения счетчиков, сохраняя
        статус инициализации и историю команд.
        """
        self.request_count = 0
        self._status_message = "Сброшен"


