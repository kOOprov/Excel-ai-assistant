"""
Точка входа в приложение Excel AI Assistant.

Этот модуль предоставляет консольный интерфейс для тестирования
базового функционала Excel AI Assistant с поддержкой горячих клавиш.
Также может запускать COM-объект для интеграции с Excel.
"""

import sys
import argparse
from src.core.app import ExcelAIAssistant
from src.utils.keyboard import KeyReader, is_ctrl_key


def print_welcome():
    """Выводит приветственное сообщение при запуске."""
    import platform
    is_windows = platform.system() == 'Windows'
    
    print("=" * 60)
    print("  Excel AI Assistant - Консольный интерфейс")
    print("  Режим разработки (Фаза 1) - Режим реального времени")
    print("=" * 60)
    print("\nГорячие клавиши:")
    print("  Ctrl+Q - выход")
    if is_windows:
        print("  Ctrl+H - показать историю (может конфликтовать с Backspace на Windows)")
    else:
        print("  Ctrl+H - показать историю")
    print("  Ctrl+R - сброс счетчиков")
    print("  Ctrl+S - показать статус")
    print("  Ctrl+C - отмена текущего ввода")
    print("\nОбычные команды: 'выход', 'exit', 'quit', 'помощь', 'help'")
    print("Ввод обрабатывается мгновенно - не нужно нажимать Enter!")
    if is_windows:
        print("Примечание: На Windows Ctrl+H может не работать из-за конфликта с Backspace.\n")
    else:
        print()


def print_response(response: str):
    """
    Выводит ответ приложения в понятном формате.
    
    Args:
        response: Текст ответа для вывода
    """
    print("\nОтвет:")
    print("-" * 60)
    print(response)
    print("-" * 60)
    print()


def is_exit_command(command: str) -> bool:
    """
    Проверяет, является ли команда командой выхода.
    
    Args:
        command: Команда для проверки
        
    Returns:
        True если команда является командой выхода, иначе False
    """
    exit_commands = ['выход', 'exit', 'quit']
    return command.lower().strip() in exit_commands


def read_command_with_hotkeys(key_reader: KeyReader) -> tuple:
    """
    Читает команду с поддержкой горячих клавиш в реальном времени.
    
    Args:
        key_reader: Экземпляр KeyReader для чтения клавиш
        
    Returns:
        Кортеж (command, action) где:
        - command: введенная команда (или None для горячих клавиш)
        - action: действие ('exit', 'history', 'reset', 'status', 'cancel', 'normal')
    """
    command_buffer = []
    cursor_pos = 0
    
    # Вывод индикатора ввода
    sys.stdout.write("> ")
    sys.stdout.flush()
    
    while True:
        key = key_reader.get_key(timeout=0.01)
        
        if key is None:
            continue
        
        # Обработка горячих клавиш
        if is_ctrl_key(key, 'q'):
            sys.stdout.write("\r" + " " * (len(command_buffer) + 2) + "\r")
            sys.stdout.flush()
            print("\n[Ctrl+Q] Выход из приложения...")
            return (None, 'exit')
        
        if is_ctrl_key(key, 'h'):
            # Показываем визуальную обратную связь
            sys.stdout.write("\r" + " " * (len(command_buffer) + 2) + "\r")
            sys.stdout.write("[Ctrl+H] История\n")
            sys.stdout.flush()
            return (None, 'history')
        
        if is_ctrl_key(key, 'r'):
            sys.stdout.write("\r" + " " * (len(command_buffer) + 2) + "\r")
            sys.stdout.write("[Ctrl+R] Сброс\n")
            sys.stdout.flush()
            return (None, 'reset')
        
        if is_ctrl_key(key, 's'):
            sys.stdout.write("\r" + " " * (len(command_buffer) + 2) + "\r")
            sys.stdout.write("[Ctrl+S] Статус\n")
            sys.stdout.flush()
            return (None, 'status')
        
        if is_ctrl_key(key, 'c'):
            # Отмена текущего ввода
            sys.stdout.write("\r" + " " * (len(command_buffer) + 2) + "\r")
            sys.stdout.write("> [Отменено]\n")
            sys.stdout.flush()
            return (None, 'cancel')
        
        # Обработка Enter
        if key == '\r' or key == '\n':
            sys.stdout.write("\n")
            sys.stdout.flush()
            command = ''.join(command_buffer).strip()
            if command:
                return (command, 'normal')
            else:
                # Пустая команда - возвращаемся к вводу
                sys.stdout.write("> ")
                sys.stdout.flush()
                command_buffer = []
                cursor_pos = 0
                continue
        
        # Обработка Backspace
        if key == '\x7f' or key == '\x08':
            if command_buffer and cursor_pos > 0:
                # Удаляем символ перед курсором
                cursor_pos -= 1
                command_buffer.pop(cursor_pos)
                # Перерисовываем строку
                sys.stdout.write("\r" + " " * (len(command_buffer) + 3) + "\r")
                sys.stdout.write("> " + ''.join(command_buffer))
                sys.stdout.flush()
            continue
        
        # Обработка стрелок (пока просто игнорируем)
        if key.startswith('\x1b['):
            continue
        
        # Обычные печатные символы (включая русские и другие Unicode)
        # Проверяем, что это печатный символ (не управляющий)
        if key and len(key) > 0:
            # Получаем первый символ (для multi-char строк)
            char = key[0] if len(key) > 0 else key
            char_ord = ord(char) if char else 0
            
            # Проверяем, что это печатный символ (Unicode >= 32, не управляющий)
            if char_ord >= 32:
                # Вставляем символ в позицию курсора
                command_buffer.insert(cursor_pos, char)
                cursor_pos += 1
                # Перерисовываем строку
                sys.stdout.write("\r" + " " * (len(command_buffer) + 3) + "\r")
                sys.stdout.write("> " + ''.join(command_buffer))
                sys.stdout.flush()


def main():
    """
    Главная функция - точка входа в приложение.
    
    Запускает интерактивный цикл командной строки для взаимодействия
    с пользователем через Excel AI Assistant с поддержкой горячих клавиш.
    """
    # Инициализация приложения
    try:
        assistant = ExcelAIAssistant()
        print_welcome()
    except Exception as e:
        print(f"Ошибка при инициализации приложения: {e}", file=sys.stderr)
        sys.exit(1)
    
    # Инициализация KeyReader
    try:
        key_reader = KeyReader()
    except Exception as e:
        print(f"Предупреждение: не удалось инициализировать режим реального времени: {e}", file=sys.stderr)
        print("Переключение в режим совместимости (требуется Enter)...\n", file=sys.stderr)
        # Fallback на обычный режим
        key_reader = None
    
    # Интерактивный цикл обработки команд
    try:
        while True:
            try:
                if key_reader:
                    # Режим реального времени с горячими клавишами
                    command, action = read_command_with_hotkeys(key_reader)
                    
                    # Обработка действий горячих клавиш
                    if action == 'exit':
                        print("\nДо свидания! Работа приложения завершена.\n")
                        break
                    
                    elif action == 'history':
                        # Показываем последние 5 команд
                        history = assistant.get_command_history()[-5:]
                        if history:
                            print("\nПоследние 5 команд:")
                            print("-" * 60)
                            for idx, cmd in enumerate(history, start=1):
                                print(f"{idx}. {cmd}")
                            print("-" * 60)
                        else:
                            print("\nИстория команд пуста.")
                        print()
                        continue
                    
                    elif action == 'reset':
                        assistant.reset()
                        print("\nСчетчики сброшены. История команд сохранена.\n")
                        continue
                    
                    elif action == 'status':
                        status = assistant.get_status()
                        print("\nСтатус приложения:")
                        print("-" * 60)
                        for key, value in status.items():
                            print(f"{key}: {value}")
                        print("-" * 60)
                        print()
                        continue
                    
                    elif action == 'cancel':
                        # Команда отменена, продолжаем
                        continue
                    
                    elif action == 'normal' and command:
                        # Обычная команда
                        if is_exit_command(command):
                            print("\nДо свидания! Работа приложения завершена.\n")
                            break
                        
                        try:
                            response = assistant.process_command(command)
                            print_response(response)
                        except ValueError as e:
                            print(f"\nОшибка: {e}\n")
                        except TypeError as e:
                            print(f"\nОшибка типа: {e}\n")
                        except Exception as e:
                            print(f"\nНеожиданная ошибка при обработке команды: {e}\n", file=sys.stderr)
                        continue
                    
                    else:
                        # Пустая команда или неизвестное действие
                        continue
                
                else:
                    # Fallback: режим совместимости (обычный input)
                    command = input("> ").strip()
                    
                    if is_exit_command(command):
                        print("\nДо свидания! Работа приложения завершена.\n")
                        break
                    
                    if not command:
                        continue
                    
                    try:
                        response = assistant.process_command(command)
                        print_response(response)
                    except ValueError as e:
                        print(f"\nОшибка: {e}\n")
                    except TypeError as e:
                        print(f"\nОшибка типа: {e}\n")
                    except Exception as e:
                        print(f"\nНеожиданная ошибка при обработке команды: {e}\n", file=sys.stderr)
            
            except KeyboardInterrupt:
                # Обработка прерывания через Ctrl+C (если не обработано в KeyReader)
                if key_reader:
                    print("\n\n[Ctrl+C] Для отмены ввода используйте Ctrl+C в начале строки")
                    print("Для выхода используйте Ctrl+Q\n")
                else:
                    print("\n\nПрерывание выполнения (Ctrl+C)")
                    print("Для выхода используйте команду: 'выход', 'exit' или 'quit'\n")
                continue
            
            except EOFError:
                # Обработка конца файла (Ctrl+Z на Windows или Ctrl+D на Unix)
                print("\n\nКонец ввода. Завершение работы приложения.\n")
                break
            
            except Exception as e:
                print(f"\nКритическая ошибка: {e}\n", file=sys.stderr)
                print("Попытка продолжить работу...\n")
    
    finally:
        # Восстанавливаем настройки терминала
        if key_reader:
            key_reader.restore_terminal()


def run_com_server():
    """Запуск COM-сервера для интеграции с Excel"""
    from src.ui.com_service import ExcelAIAssistantCOM
    import pythoncom
    print("Запуск COM-сервера Excel AI Assistant...")
    print("COM-объект зарегистрирован как: ExcelAIAssistant.Application")
    print("Сервер готов к приему запросов от Excel...")

    # Запуск COM-сервера
    pythoncom.CoInitialize()
    try:
        # Создаем экземпляр COM-объекта
        server = ExcelAIAssistantCOM()
        # Для простого теста просто держим процесс активным
        import time
        while True:
            time.sleep(10)  # Периодическая проверка
    except KeyboardInterrupt:
        print("\nОстановка COM-сервера...")
    finally:
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description='Excel AI Assistant')
    parser.add_argument('--mode', choices=['console', 'com'], default='console',
                        help='Режим запуска: console для консольного интерфейса, com для COM-сервера')

    args = parser.parse_args()

    if args.mode == 'com':
        run_com_server()
    else:
        main()

