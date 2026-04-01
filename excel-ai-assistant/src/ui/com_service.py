import win32com.client
import pythoncom
import threading
import time
from win32com.server import register
import tkinter as tk
import sys
import os

# Добавляем путь к корню проекта для импорта standalone_ui
project_root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if project_root not in sys.path:
    sys.path.insert(0, project_root)

# Отложенная загрузка ExcelAIAssistantUI для предотвращения выполнения кода при импорте
ExcelAIAssistantUI = None

class ExcelAIAssistantCOM:
    """
    COM-объект для взаимодействия с Excel через VBA
    """
    _public_methods_ = ['ShowAssistant', 'ExecuteFormula', 'SendMessage', 'CloseAssistant']
    _reg_progid_ = "ExcelAIAssistant.Application"
    _reg_clsid_ = "{F1C2E807-7D1C-4E8D-8F9E-7912C8D8A8E3}"  # Уникальный CLSID
    _reg_desc_ = "Excel AI Assistant COM Service"

    def __init__(self):
        self.assistant_ui = None
        self.root = None
        self.is_running = False

    def _get_api_key(self):
        """Получение API ключа через отдельное окно"""
        # Импортируем функцию получения ключа из standalone_ui
        from standalone_ui import get_api_key
        return get_api_key()

    def ShowAssistant(self, worksheet_name=None, workbook_name=None):
        """
        Метод для отображения окна помощника из Excel
        Вызывается из VBA: Application.Run("ExcelAIAssistant.Application.ShowAssistant")
        """
        try:
            if not self.is_running:
                # Запуск в отдельном потоке, чтобы не блокировать Excel
                thread = threading.Thread(target=self._start_ui, args=(worksheet_name, workbook_name))
                thread.daemon = True
                thread.start()

                # Краткая задержка для инициализации UI
                time.sleep(0.5)
                self.is_running = True
                return "Assistant window opened successfully"
            else:
                # Если окно уже открыто, просто фокусируем его
                if self.assistant_ui and self.root:
                    self.root.deiconify()
                    self.root.lift()
                    self.root.focus_force()
                return "Assistant window is already open"
        except Exception as e:
            return f"Error showing assistant: {str(e)}"

    def _start_ui(self, worksheet_name=None, workbook_name=None):
        """
        Запуск пользовательского интерфейса в отдельном потоке
        """
        try:
            # Ленивая загрузка ExcelAIAssistantUI при необходимости
            global ExcelAIAssistantUI
            if ExcelAIAssistantUI is None:
                from standalone_ui import ExcelAIAssistantUI

            self.root = tk.Tk()
            self.root.title("Excel AI Assistant")
            self.root.geometry("700x800")
            self.root.minsize(600, 600)
            self.root.protocol("WM_DELETE_WINDOW", self._on_closing)

            # Создание нового интерфейса помощника из standalone_ui
            # Запрашиваем API ключ перед созданием интерфейса
            api_key = self._get_api_key()
            self.assistant_ui = ExcelAIAssistantUI(self.root, api_key, worksheet_name, workbook_name)
            self.assistant_ui.pack(fill=tk.BOTH, expand=True)

            # Запуск главного цикла Tkinter
            self.root.mainloop()
        except Exception as e:
            print(f"Error starting UI: {str(e)}")

    def _on_closing(self):
        """
        Обработка закрытия окна
        """
        try:
            if self.root:
                self.root.destroy()
        except:
            pass
        self.is_running = False

    def ExecuteFormula(self, formula, target_cell):
        """
        Выполнение формулы в Excel
        """
        try:
            # Получаем активный Excel приложение через COM
            excel_app = win32com.client.GetActiveObject("Excel.Application")
            active_sheet = excel_app.ActiveSheet

            # Вставляем формулу в указанную ячейку
            cell = active_sheet.Range(target_cell)
            cell.Formula = formula

            return f"Formula '{formula}' inserted into cell {target_cell}"
        except Exception as e:
            return f"Error executing formula: {str(e)}"

    def SendMessage(self, message):
        """
        Отправка сообщения в чат (например, из VBA)
        """
        try:
            if self.assistant_ui:
                # Отправляем сообщение в чат
                result = self.assistant_ui.process_message(message)
                return result
            else:
                return "Assistant window not initialized"
        except Exception as e:
            return f"Error sending message: {str(e)}"

    def CloseAssistant(self):
        """
        Закрытие окна помощника
        """
        try:
            if self.root:
                self.root.destroy()
            self.is_running = False
            return "Assistant window closed"
        except Exception as e:
            return f"Error closing assistant: {str(e)}"


def register_com_server():
    """
    Регистрация COM-сервера в системе
    """
    register.UseCommandLine(ExcelAIAssistantCOM)


def unregister_com_server():
    """
    Удаление регистрации COM-сервера из системы
    """
    register.UnregisterServer(ExcelAIAssistantCOM._reg_clsid_)


if __name__ == "__main__":
    # При запуске файла регистрируем COM-объект
    register.UseCommandLine(ExcelAIAssistantCOM)