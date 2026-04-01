import win32com.client
import threading
import queue


class MessageHandler:
    """
    Обработчик сообщений между COM-объектом и UI
    """
    
    def __init__(self, ui_component=None):
        self.ui_component = ui_component
        self.message_queue = queue.Queue()
        self.running = False
        
    def set_ui_component(self, ui_component):
        """
        Устанавливает компонент UI для обработки сообщений
        """
        self.ui_component = ui_component
        
    def handle_excel_message(self, excel_request):
        """
        Обработка запроса от Excel через COM
        """
        try:
            # Добавляем сообщение в очередь для обработки
            self.message_queue.put({
                'type': 'excel_request',
                'data': excel_request,
                'timestamp': threading.current_thread()
            })
            
            # Обрабатываем сообщение
            return self._process_excel_request(excel_request)
        except Exception as e:
            return f"Error processing Excel request: {str(e)}"
    
    def _process_excel_request(self, request):
        """
        Обработка конкретного запроса от Excel
        """
        if isinstance(request, dict):
            req_type = request.get('type', '')
            if req_type == 'execute_formula':
                return self._execute_formula_from_excel(
                    request.get('formula', ''),
                    request.get('target_cell', '')
                )
            elif req_type == 'get_assistant_status':
                return self._get_assistant_status()
        else:
            # Простой текстовый запрос
            return self._handle_text_request(request)
    
    def _execute_formula_from_excel(self, formula, target_cell):
        """
        Выполнение формулы по запросу из Excel
        """
        try:
            # Получаем активный Excel приложение через COM
            excel_app = win32com.client.GetActiveObject("Excel.Application")
            active_sheet = excel_app.ActiveSheet
            
            # Валидация формулы и ячейки
            if not formula or not target_cell:
                return "Error: Formula or target cell not specified"
            
            # Проверяем формат ячейки
            if not self._is_valid_cell_reference(target_cell.upper()):
                return f"Error: Invalid cell reference '{target_cell}'"
            
            # Вставляем формулу в указанную ячейку
            cell = active_sheet.Range(target_cell.upper())
            cell.Formula = formula
            
            # Если у нас есть UI компонент, обновляем его
            if self.ui_component:
                result_msg = f"✅ Formula '{formula}' has been inserted into cell {target_cell}\n"
                result_msg += f"   Value in {target_cell} is now: {cell.Value}"
                self.ui_component.add_result(result_msg)
            
            return f"Formula '{formula}' inserted into {target_cell}, current value: {cell.Value}"
            
        except Exception as e:
            error_msg = f"Error executing formula: {str(e)}"
            if self.ui_component:
                self.ui_component.add_result(f"❌ {error_msg}")
            return error_msg
    
    def _is_valid_cell_reference(self, cell_ref):
        """
        Проверяет, является ли ссылка на ячейку допустимой
        """
        import re
        pattern = r'^[A-Z]{1,3}[1-9][0-9]{0,6}$'  # Простая проверка формата ячейки
        return bool(re.match(pattern, cell_ref))
    
    def _get_assistant_status(self):
        """
        Возвращает статус ассистента
        """
        return {
            'status': 'running',
            'message': 'Excel AI Assistant is ready to receive commands'
        }
    
    def _handle_text_request(self, text):
        """
        Обработка текстового запроса
        """
        if self.ui_component:
            self.ui_component.add_result(f"Received: {text}")
        return f"Processed text: {text}"
    
    def process_user_input(self, formula, target_cell):
        """
        Обработка ввода от пользователя через UI
        """
        try:
            # Формируем запрос для выполнения
            request = {
                'type': 'execute_formula',
                'formula': formula,
                'target_cell': target_cell
            }
            
            # Обрабатываем запрос
            result = self._process_excel_request(request)
            
            # Если у нас есть UI компонент, обновляем его
            if self.ui_component:
                self.ui_component.add_result(result)
            
            return result
        except Exception as e:
            error_msg = f"Error processing user input: {str(e)}"
            if self.ui_component:
                self.ui_component.add_result(f"❌ {error_msg}")
            return error_msg
    
    def start_message_loop(self):
        """
        Запуск цикла обработки сообщений (в отдельном потоке)
        """
        self.running = True
        thread = threading.Thread(target=self._message_loop)
        thread.daemon = True
        thread.start()
        
    def _message_loop(self):
        """
        Цикл обработки сообщений из очереди
        """
        while self.running:
            try:
                message = self.message_queue.get(timeout=1)
                if message:
                    # Обрабатываем сообщение
                    self._process_message(message)
            except queue.Empty:
                continue
            except Exception as e:
                print(f"Error in message loop: {str(e)}")
        
    def stop_message_loop(self):
        """
        Остановка цикла обработки сообщений
        """
        self.running = False


class ExcelIntegrationHandler:
    """
    Класс для интеграции с Excel через VBA
    Предоставляет методы, которые можно вызывать из VBA
    """
    
    def __init__(self, message_handler):
        self.message_handler = message_handler
        
    def ExecuteFormulaFromVBA(self, formula, target_cell):
        """
        Метод для вызова из VBA для выполнения формулы
        Использование в VBA: Application.Run("ExcelIntegrationHandler.ExecuteFormulaFromVBA", formula, target_cell)
        """
        try:
            result = self.message_handler._execute_formula_from_excel(formula, target_cell)
            return result
        except Exception as e:
            return f"Error from VBA: {str(e)}"
    
    def SendMessageToAssistant(self, message):
        """
        Метод для отправки сообщения в ассистент из VBA
        """
        try:
            result = self.message_handler._handle_text_request(message)
            return result
        except Exception as e:
            return f"Error sending message from VBA: {str(e)}"
    
    def GetAssistantStatus(self):
        """
        Метод для получения статуса ассистента из VBA
        """
        try:
            return self.message_handler._get_assistant_status()
        except Exception as e:
            return f"Error getting status from VBA: {str(e)}"