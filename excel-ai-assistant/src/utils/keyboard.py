"""
Модуль для кроссплатформенного чтения нажатий клавиш.

Предоставляет функции для обработки одиночных нажатий клавиш
без необходимости нажимать Enter. Поддерживает Unicode символы
включая русскую раскладку.
"""

import sys
import platform
import locale

# Импорт для Windows
if sys.platform == 'win32':
    import msvcrt
    
# Импорт для Unix-подобных систем (Linux, macOS)
else:
    import termios
    import tty
    import select


class KeyReader:
    """
    Класс для кроссплатформенного чтения нажатий клавиш.
    
    Обрабатывает одиночные нажатия клавиш и специальные комбинации
    (Ctrl+C, Ctrl+Q, стрелки и т.д.) без необходимости нажимать Enter.
    """
    
    def __init__(self):
        """Инициализирует KeyReader в зависимости от платформы."""
        self.is_windows = sys.platform == 'win32'
        
        # Определение кодировки для Windows
        if self.is_windows:
            try:
                # Получаем кодировку консоли Windows
                self.console_encoding = locale.getpreferredencoding() or 'cp1251'
                # Для русских символов часто используется cp866 или cp1251
                # Попробуем определить активную кодовую страницу
                import ctypes
                kernel32 = ctypes.windll.kernel32
                cp = kernel32.GetConsoleCP()
                if cp == 866:
                    self.console_encoding = 'cp866'
                elif cp == 1251:
                    self.console_encoding = 'cp1251'
                else:
                    self.console_encoding = locale.getpreferredencoding() or 'utf-8'
            except Exception:
                self.console_encoding = 'utf-8'
        else:
            self.console_encoding = 'utf-8'
        
        # Сохранение настроек терминала для Unix
        if not self.is_windows:
            self.fd = sys.stdin.fileno()
            self.old_settings = termios.tcgetattr(self.fd)
            try:
                # Переключение в raw режим с поддержкой UTF-8
                tty.setraw(sys.stdin.fileno())
            except Exception:
                # Если не удалось, работаем в обычном режиме
                self.old_settings = None
    
    def get_key(self, timeout=0.01):
        """
        Читает одну нажатую клавишу.
        
        Args:
            timeout: Таймаут ожидания клавиши в секундах (только для Unix)
            
        Returns:
            Строка с символом клавиши или специальным кодом:
            - '\\x03' для Ctrl+C (но не завершает программу)
            - '\\x11' для Ctrl+Q
            - '\\x12' для Ctrl+R
            - '\\x13' для Ctrl+S
            - '\\x08' для Ctrl+H
            - '\\x1b[A' для стрелка вверх
            - '\\x1b[B' для стрелка вниз
            - '\\x1b[C' для стрелка вправо
            - '\\x1b[D' для стрелка влево
            - '\\r' для Enter
            - '\\x7f' для Backspace
            - Обычные символы для печатных клавиш
            - None если клавиша не нажата (только для Unix с таймаутом)
        """
        if self.is_windows:
            return self._get_key_windows()
        else:
            return self._get_key_unix(timeout)
    
    def _get_key_windows(self):
        """Чтение клавиши на Windows с поддержкой русской раскладки."""
        if not msvcrt.kbhit():
            return None
        
        ch = msvcrt.getch()
        
        # Обработка специальных клавиш Windows
        if ch == b'\xe0':  # Специальная клавиша (стрелки и т.д.)
            if msvcrt.kbhit():
                ch2 = msvcrt.getch()
                arrow_map = {
                    b'H': '\x1b[A',  # Вверх
                    b'P': '\x1b[B',  # Вниз
                    b'K': '\x1b[D',  # Влево
                    b'M': '\x1b[C',  # Вправо
                }
                return arrow_map.get(ch2, None)
            return None
        
        # Обработка Enter
        if ch == b'\r':
            return '\r'
        
        # Обработка Ctrl+клавиши (должно быть до Backspace)
        if ch[0] < 32:
            # Ctrl+C (3), Ctrl+Q (17), Ctrl+R (18), Ctrl+S (19)
            # Ctrl+H (8) - совпадает с Backspace на Windows
            # На Windows невозможно различить Ctrl+H и Backspace программно
            # Будем считать код 8 как Backspace, Ctrl+H не будет работать на Windows
            if ch[0] == 3:  # Ctrl+C
                return '\x03'
            elif ch[0] == 17:  # Ctrl+Q
                return '\x11'
            elif ch[0] == 18:  # Ctrl+R
                return '\x12'
            elif ch[0] == 19:  # Ctrl+S
                return '\x13'
            elif ch[0] == 8:  # Backspace или Ctrl+H (не различаются на Windows)
                # По умолчанию возвращаем Backspace
                # Для Ctrl+H на Windows используйте альтернативную комбинацию
                return '\x7f'
        
        # Обработка русских и других multi-byte символов
        # На Windows русские символы могут приходить в несколько байт
        byte_buffer = bytearray(ch)
        
        # Если первый байт выглядит как начало multi-byte последовательности
        # (например, кириллица в cp866 или cp1251), читаем дополнительные байты
        if ch[0] >= 0x80 and msvcrt.kbhit():
            # Для Windows консоли, русские символы обычно однобайтовые в cp866/cp1251
            # но иногда могут быть в UTF-8
            try:
                # Пробуем декодировать как системную кодировку консоли
                decoded = byte_buffer.decode(self.console_encoding, errors='ignore')
                if decoded and len(decoded) > 0:
                    # Проверяем, что это печатный символ
                    if ord(decoded[0]) >= 32:
                        return decoded[0]
            except Exception:
                pass
        
        # Обычные символы
        try:
            # Сначала пробуем системную кодировку консоли
            decoded = byte_buffer.decode(self.console_encoding, errors='ignore')
            if decoded and len(decoded) > 0:
                char = decoded[0]
                # Проверяем, что это печатный символ (Unicode)
                if ord(char) >= 32:
                    return char
        except Exception:
            pass
        
        # Fallback на UTF-8
        try:
            decoded = byte_buffer.decode('utf-8', errors='ignore')
            if decoded and len(decoded) > 0:
                char = decoded[0]
                if ord(char) >= 32:
                    return char
        except Exception:
            pass
        
        return None
    
    def _get_key_unix(self, timeout):
        """Чтение клавиши на Unix-подобных системах с поддержкой Unicode."""
        if not select.select([sys.stdin], [], [], timeout)[0]:
            return None
        
        # Читаем первый байт
        first_byte = sys.stdin.read(1)
        if not first_byte:
            return None
        
        # Обработка escape-последовательностей (стрелки и т.д.)
        if first_byte == '\x1b':
            if select.select([sys.stdin], [], [], 0.01)[0]:
                ch2 = sys.stdin.read(1)
                if ch2 == '[':
                    if select.select([sys.stdin], [], [], 0.01)[0]:
                        ch3 = sys.stdin.read(1)
                        arrow_map = {
                            'A': '\x1b[A',  # Вверх
                            'B': '\x1b[B',  # Вниз
                            'C': '\x1b[C',  # Вправо
                            'D': '\x1b[D',  # Влево
                        }
                        return arrow_map.get(ch3, first_byte + ch2 + ch3)
                return first_byte + ch2
        
        # Обработка Ctrl+клавиши
        first_ord = ord(first_byte)
        if first_ord < 32:
            # Ctrl+C (3), Ctrl+Q (17), Ctrl+R (18), Ctrl+S (19), Ctrl+H (8)
            return first_byte
        
        # Обработка Backspace
        if first_byte == '\x7f':
            return '\x7f'
        
        # Обработка UTF-8 multi-byte символов (включая русские)
        # В raw режиме read(1) читает байт, преобразуем его в число
        first_byte_val = ord(first_byte) if isinstance(first_byte, str) else first_byte
        
        # Определяем длину UTF-8 последовательности по первому байту
        if (first_byte_val & 0xE0) == 0xC0:  # 2-байтовый символ (110xxxxx)
            byte_count = 2
        elif (first_byte_val & 0xF0) == 0xE0:  # 3-байтовый символ (1110xxxx)
            byte_count = 3
        elif (first_byte_val & 0xF8) == 0xF0:  # 4-байтовый символ (11110xxx)
            byte_count = 4
        else:
            # ASCII или однобайтовый символ (< 0x80)
            byte_count = 1
        
        # Создаем байтовый буфер
        if isinstance(first_byte, str):
            byte_buffer = bytearray([first_byte_val])
        else:
            byte_buffer = bytearray([first_byte_val])
        
        # Читаем оставшиеся байты для multi-byte символов
        if byte_count > 1:
            for _ in range(byte_count - 1):
                if select.select([sys.stdin], [], [], 0.01)[0]:
                    next_byte = sys.stdin.read(1)
                    if next_byte:
                        # Преобразуем в байт
                        if isinstance(next_byte, str):
                            byte_buffer.append(ord(next_byte))
                        else:
                            byte_buffer.append(next_byte)
                    else:
                        break
                else:
                    break
        
        # Декодируем UTF-8 последовательность
        try:
            decoded = byte_buffer.decode('utf-8', errors='ignore')
            if decoded and len(decoded) > 0:
                return decoded[0]
        except Exception:
            pass
        
        # Fallback - возвращаем первый символ как есть
        return first_byte
    
    def restore_terminal(self):
        """Восстанавливает настройки терминала (для Unix)."""
        if not self.is_windows and self.old_settings:
            try:
                termios.tcsetattr(self.fd, termios.TCSADRAIN, self.old_settings)
            except Exception:
                pass
    
    def __enter__(self):
        """Поддержка контекстного менеджера."""
        return self
    
    def __exit__(self, exc_type, exc_val, exc_tb):
        """Восстановление терминала при выходе из контекста."""
        self.restore_terminal()


def is_ctrl_key(key, target):
    """
    Проверяет, является ли клавиша указанной Ctrl-комбинацией.
    
    Args:
        key: Строка с кодом клавиши
        target: Символ целевой клавиши (например, 'q', 'h', 'r', 's')
        
    Returns:
        True если это указанная Ctrl-комбинация
        
    Примечание: Ctrl+H на Windows конфликтует с Backspace (оба имеют код 8).
    На Windows Ctrl+H не будет работать надежно.
    """
    if not key:
        return False
    
    ctrl_codes = {
        'c': '\x03',
        'q': '\x11',
        'r': '\x12',
        's': '\x13',
        'h': '\x08',  # На Windows конфликтует с Backspace
    }
    
    expected_code = ctrl_codes.get(target.lower())
    if expected_code is None:
        return False
    
    # Специальная обработка для Ctrl+H: проверяем только если это не Backspace
    if target.lower() == 'h':
        # На Windows невозможно различить, но попробуем
        # Если это точно код 8, может быть это Ctrl+H (но может быть и Backspace)
        return key == expected_code
    else:
        return key == expected_code


