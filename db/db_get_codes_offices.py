from sqlalchemy import text
from sqlalchemy.sql.elements import TextClause

# Получение кодов и наименований отделов по его типу
def db_get_codes_offices(type_office: str) -> TextClause | None:
    dict_type_office = {
        'mfc': 'МФЦ',
        'urm': 'ТОСП'
    }
    
    office_type_value = dict_type_office.get(type_office)
    
    # Прямая подстановка (осторожно: риск SQL-инъекций!)
    query = text(f"""
        SELECT fgismdm_id, "name", office_type 
        FROM dbt_public.dim_mfc_offices
        WHERE fgismdm_id IS NOT NULL
        AND office_type = '{office_type_value}'
    """)
    
    return query
