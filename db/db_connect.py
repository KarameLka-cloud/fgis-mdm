import os
from dotenv import load_dotenv
from sqlalchemy import create_engine, text
import pandas as pd
from sql_queries import queries_office_type_dict

load_dotenv()

DB_USER = os.getenv('DB_USER')
DB_PASSWORD = os.getenv('DB_PASSWORD')
DB_HOST = os.getenv('DB_HOST')
DB_PORT = os.getenv('DB_PORT')
DB_NAME = os.getenv('DB_NAME')

DATABASE_URL = f'postgresql://{DB_USER}:{DB_PASSWORD}@{DB_HOST}:{DB_PORT}/{DB_NAME}'

engine = create_engine(DATABASE_URL)

def get_user_choice_type_office():
    print("\nВыберите тип офиса:")
    print("1 - МФЦ")
    print("2 - ТОСП")
    
    while True:
        try:
            choice = int(input("Введите номер (1 или 2): "))
            if choice in [1, 2]:
                return choice
            else:
                print("Пожалуйста, введите 1 или 2")
        except ValueError:
            print("Пожалуйста, введите число")


try:
    user_choice = get_user_choice_type_office()
    
    if user_choice == 1:
        query = queries_office_type_dict['mfc']
    elif user_choice == 2:
        query = queries_office_type_dict['urm']

    with engine.connect() as conn:
        result = conn.execute(query)
        rows = result.fetchall()
        
        print(f"✅ Найдено записей: {len(rows)}\n")

        office_id_list = []
        
        for row in rows:
            print(f"ID: {row[0]}, Название: {row[1]}, Тип: {row[2]}")
            # office_id_list.append(row[0])

        print(office_id_list)
        
except Exception as e:
    print(f"❌ Ошибка при выполнении запроса: {e}")
finally:
    engine.dispose()
    print("\n🔌 Соединения закрыты")
    