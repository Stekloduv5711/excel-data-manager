# core/database.py
import sqlite3
import os
from datetime import datetime

# Путь к файлу базы данных (будет создан автоматически)
DB_PATH = os.path.join("data", "history.db")

def init_db():
    """Создает таблицу истории, если её еще нет"""
    os.makedirs("data", exist_ok=True) # Создаем папку data, если нет
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            timestamp TEXT,
            action_type TEXT,
            details TEXT
        )
    """)
    conn.commit()
    conn.close()

def log_action(action_type: str, details: str):
    """Записывает действие в историю"""
    init_db() # Убеждаемся, что таблица есть
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    cursor.execute("""
        INSERT INTO history (timestamp, action_type, details)
        VALUES (?, ?, ?)
    """, (timestamp, action_type, details))
    conn.commit()
    conn.close()

def get_history():
    """Возвращает всю историю в виде списка кортежей"""
    init_db()
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    # Получаем последние 100 записей (свежие сверху)
    cursor.execute("SELECT timestamp, action_type, details FROM history ORDER BY id DESC LIMIT 100")
    rows = cursor.fetchall()
    conn.close()
    return rows

def clear_history():
    """Очищает историю (для тестов)"""
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    cursor.execute("DELETE FROM history")
    conn.commit()
    conn.close()