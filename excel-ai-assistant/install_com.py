"""
Скрипт для регистрации COM-объекта Excel AI Assistant в системе Windows
"""

import sys
import os
import subprocess

# Добавляем директорию src в путь Python, чтобы можно было импортировать модули
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..'))

from src.ui.com_service import register_com_server, unregister_com_server


def register_com_object():
    """
    Регистрация COM-объекта в системе
    """
    print("Registering COM object...")
    try:
        register_com_server()
        print("+ COM object registered successfully!")
        print("Excel AI Assistant is now available as a COM service.")
        print("\nTo use in VBA, you can call:")
        print('  Dim assistant As Object')
        print('  Set assistant = CreateObject("ExcelAIAssistant.Application")')
        print('  assistant.ShowAssistant')
    except Exception as e:
        print(f"- Error registering COM object: {str(e)}")
        return False
    return True


def unregister_com_object():
    """
    Удаление регистрации COM-объекта из системы
    """
    print("Unregistering COM object...")
    try:
        unregister_com_server()
        print("+ COM object unregistered successfully!")
    except Exception as e:
        print(f"- Error unregistering COM object: {str(e)}")
        return False
    return True


def main():
    """
    Основная функция для регистрации/удаления регистрации COM-объекта
    """
    if len(sys.argv) < 2:
        print("Usage:")
        print("  python install_com.py register    - Register the COM object")
        print("  python install_com.py unregister  - Unregister the COM object")
        sys.exit(1)
    
    action = sys.argv[1].lower()
    
    if action == "register":
        success = register_com_object()
        if not success:
            sys.exit(1)
    elif action == "unregister":
        success = unregister_com_object()
        if not success:
            sys.exit(1)
    else:
        print(f"Unknown action: {action}")
        print("Usage:")
        print("  python install_com.py register    - Register the COM object")
        print("  python install_com.py unregister  - Unregister the COM object")
        sys.exit(1)


if __name__ == "__main__":
    main()