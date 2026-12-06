# tests/test_processor.py
import sys
import os
sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from core.excel_processor import ExcelProcessor

def test_init():
    """Тест инициализации класса"""
    processor = ExcelProcessor("dummy_path.xlsx")
    assert processor.file_path == "dummy_path.xlsx"
    assert processor.df is None

def test_load_missing_file():
    """Тест обработки ошибки при отсутствии файла"""
    processor = ExcelProcessor("non_existent_file.xlsx")
    try:
        processor.load_data()
        assert False, "Должно было выброситься исключение"
    except ValueError:
        assert True