import os
from dotenv import load_dotenv
from sqlalchemy import create_engine, text
import pandas as pd

load_dotenv()

# Параметры подключения к базе данных
DB_USER = os.getenv('DB_USER')
DB_PASSWORD = os.getenv('DB_PASSWORD')
DB_HOST = os.getenv('DB_HOST')
DB_PORT = os.getenv('DB_PORT')
DB_NAME = os.getenv('DB_NAME')

# Формируем строку подключения
DATABASE_URL = f'postgresql://{DB_USER}:{DB_PASSWORD}@{DB_HOST}:{DB_PORT}/{DB_NAME}'

# Создаем движок SQLAlchemy
engine = create_engine(DATABASE_URL)

# def execute_query():
"""Выполнение SQL запроса и вывод результатов"""
query = text("""
    SELECT fgismdm_id, "name", office_type 
    FROM dbt_public.dim_mfc_offices
    WHERE fgismdm_id IS NOT NULL
    AND office_type = 'МФЦ'
""")

try:
    with engine.connect() as conn:
        result = conn.execute(query)
        rows = result.fetchall()
        
        print(f"✅ Найдено записей: {len(rows)}\n")

        office_id_list = []
        
        # Выводим результаты
        for row in rows:
            # print(f"ID: {row[0]}, Название: {row[1]}, Тип: {row[2]}")
            office_id_list.append(row[0])

        print(office_id_list)
        
except Exception as e:
    print(f"❌ Ошибка при выполнении запроса: {e}")
finally:
    engine.dispose()
    print("\n🔌 Соединения закрыты")
    