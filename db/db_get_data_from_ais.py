from sqlalchemy import text
from sqlalchemy.sql.elements import TextClause

def db_get_data_from_ais(template_type: str, office_type: str) -> tuple[TextClause, dict]:
    code_template = {
        'municipal': 1,
        'federal': 2,
        'regional': 3,
        'otherServices': 4
    }

    code_office = {
        'mfc': 'МФЦ',
        'urm': 'ТОСП',
    }

    query = text('SELECT * FROM "mes"."mdm_appeals"(:type_template, :type_office)')
    params = {'type_template': code_template[template_type], 'type_office': code_office[office_type]}
    
    return query, params
