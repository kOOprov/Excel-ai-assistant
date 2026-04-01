"""
Модуль excel_integration - интеграция с Excel через xlwings и COM API.
"""

from .excel_client import (
    ExcelClient,
    ExcelBackend,
    ExcelClientError,
    ExcelConnectionError,
    ExcelOperationError,
    ExcelRangeError,
)

__all__ = [
    'ExcelClient',
    'ExcelBackend',
    'ExcelClientError',
    'ExcelConnectionError',
    'ExcelOperationError',
    'ExcelRangeError',
]








