"""
UI модули для Excel AI Assistant
"""
from .com_service import ExcelAIAssistantCOM, register_com_server, unregister_com_server
from .message_handler import MessageHandler, ExcelIntegrationHandler

__all__ = [
    'ExcelAIAssistantCOM',
    'register_com_server',
    'unregister_com_server',
    'MessageHandler',
    'ExcelIntegrationHandler'
]