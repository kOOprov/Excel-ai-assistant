# Руководство по работе с ExcelClient

## 📌 Как подключить Excel к программе

### Важно понимать:

**ExcelClient подключается к АКТИВНОМУ приложению Excel**, а не к файлу напрямую. Это означает:

✅ **Что нужно сделать:**
1. Запустить Microsoft Excel
2. Открыть нужный файл в Excel (или создать новый)
3. Запустить программу Python
4. Программа автоматически подключится к активной книге Excel

❌ **Что НЕ нужно делать:**
- Указывать путь к файлу в программе
- Закрывать Excel после запуска программы

### Автоматическое подключение

Да, **открытый файл автоматически подключается**! Вот как это работает:

```
┌─────────────────────────────────────────────────┐
│  Excel открыт с файлом "data.xlsx"              │
│  ↓                                               │
│  Запускаете программу Python                    │
│  ↓                                               │
│  ExcelClient.connect() находит активное Excel   │
│  ↓                                               │
│  Автоматически подключается к активной книге    │
└─────────────────────────────────────────────────┘
```

## 🚀 Быстрый старт

### 1. Подготовка

Убедитесь, что установлены необходимые библиотеки:
```bash
pip install xlwings
# или для Windows (альтернатива):
pip install pywin32
```

### 2. Запуск тестового скрипта

1. **Откройте Excel** и создайте файл с данными:
   - Например, в ячейках A1:B5 добавьте данные
   - Сохраните файл (можно не обязательно)

2. **Запустите тестовый скрипт:**
   ```bash
   python test_excel_client.py
   ```

3. **Следуйте инструкциям** на экране

## 🔧 Что программа может делать с Excel

### 1. ✅ Подключение к Excel
```python
from src.excel_integration.excel_client import ExcelClient

client = ExcelClient()
client.connect()  # Подключается к активному Excel
```

### 2. ✅ Получение информации о книге
```python
info = client.get_workbook_info()
# Возвращает:
# - имя книги
# - путь к файлу
# - список листов
# - активный лист
```

### 3. ✅ Чтение данных
```python
# Читать данные из диапазона
data = client.read_range_data("A1:B10")
# Возвращает: [[значение1, значение2], [значение3, значение4], ...]
```

### 4. ✅ Получение выделенного диапазона
```python
# Получить адрес того, что выделено в Excel
range_address = client.get_selected_range()
# Например: "A1:C5"
```

### 5. ✅ Запись формул
```python
# Записать формулу в ячейку
client.write_formula("C1", "SUM(A1:B1)")
# Формула будет: =SUM(A1:B1)
```

### 6. ✅ Анализ структуры данных
```python
# Автоматически определить заголовки, типы данных, структуру
structure = client.detect_data_structure()
# Возвращает:
# - заголовки столбцов
# - тип данных каждого столбца
# - используемый диапазон
# - номер строки с заголовками
```

## 📋 Полный список возможностей

| Функция | Описание | Пример использования |
|---------|----------|---------------------|
| `connect()` | Подключиться к активному Excel | `client.connect()` |
| `disconnect()` | Отключиться от Excel | `client.disconnect()` |
| `is_connected()` | Проверить подключение | `if client.is_connected():` |
| `get_backend()` | Узнать используемый backend | `client.get_backend()` → "xlwings" или "com" |
| `get_workbook_info()` | Информация о книге | `info = client.get_workbook_info()` |
| `get_selected_range()` | Адрес выделенного диапазона | `range = client.get_selected_range()` |
| `read_range_data()` | Читать данные | `data = client.read_range_data("A1:B10")` |
| `write_formula()` | Записать формулу | `client.write_formula("C1", "SUM(A1:B1)")` |
| `detect_data_structure()` | Анализ структуры | `struct = client.detect_data_structure()` |

## 💡 Примеры использования

### Пример 1: Простое чтение данных

```python
from src.excel_integration.excel_client import ExcelClient

# Подключение
client = ExcelClient()
client.connect()

# Чтение данных
data = client.read_range_data("A1:B5")
for row in data:
    print(row)

# Отключение
client.disconnect()
```

### Пример 2: Запись формулы

```python
from src.excel_integration.excel_client import ExcelClient

client = ExcelClient()
client.connect()

# Записать формулу суммы в C1
client.write_formula("C1", "SUM(A1:B1)")

client.disconnect()
```

### Пример 3: Полный анализ таблицы

```python
from src.excel_integration.excel_client import ExcelClient

client = ExcelClient()
client.connect()

# Получить информацию о книге
info = client.get_workbook_info()
print(f"Работаем с книгой: {info['name']}")

# Проанализировать структуру данных
structure = client.detect_data_structure()

print("Заголовки:")
for header in structure['headers']:
    print(f"  - {header}")

print("\nСтолбцы:")
for col in structure['columns']:
    print(f"  {col['column']}: {col['name']} ({col['type']})")

client.disconnect()
```

## ⚠️ Важные замечания

### Подключение работает только к активному Excel

- ✅ Excel должен быть **запущен**
- ✅ Должна быть **открыта хотя бы одна книга**
- ✅ Программа подключится к **активной книге** (той, что сейчас открыта)

### Ограничения

- Максимальный размер диапазона: 10,000 ячеек (настраивается в `config/settings.py`)
- Нужны библиотеки: `xlwings` или `pywin32` (для Windows)
- Поддержка COM API только на Windows

### Обработка ошибок

Программа автоматически обрабатывает ошибки:
- `ExcelConnectionError` - не удалось подключиться
- `ExcelRangeError` - неверный адрес диапазона
- `ExcelOperationError` - ошибка выполнения операции

## 🔍 Диагностика проблем

### Проблема: "Не удалось подключиться к Excel"

**Решения:**
1. Убедитесь, что Excel запущен
2. Убедитесь, что открыта хотя бы одна книга
3. Установите библиотеку: `pip install xlwings`
4. На Windows можно также установить: `pip install pywin32`

### Проблема: "Нет активной книги Excel"

**Решение:**
- Откройте файл в Excel или создайте новую книгу

### Проблема: "Диапазон слишком большой"

**Решение:**
- Уменьшите размер диапазона
- Или измените `MAX_RANGE_SIZE` в `config/settings.py`

## 📝 Интеграция с основной программой

В будущем ExcelClient будет интегрирован в основное приложение через `ExcelAIAssistant`:

```python
# В app.py (планируется)
class ExcelAIAssistant:
    def __init__(self):
        self.excel_client = ExcelClient()
        # ...
    
    def process_command(self, command):
        # Команды будут работать с Excel
        if "прочитай данные" in command:
            data = self.excel_client.read_range_data(...)
            # ...
```

## 🎯 Следующие шаги

1. ✅ Запустите `test_excel_client.py` для тестирования
2. ✅ Попробуйте все доступные функции
3. ✅ Изучите примеры выше
4. 🔄 Дождитесь интеграции в основное приложение

