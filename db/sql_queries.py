from sqlalchemy import text

# Получение кодов и наименований отделов по его типу
query_office_type_mfc = text("""
    SELECT fgismdm_id, "name", office_type 
    FROM dbt_public.dim_mfc_offices
    WHERE fgismdm_id IS NOT NULL
    AND office_type = 'МФЦ'
""")

query_office_type_urm = text("""
    SELECT fgismdm_id, "name", office_type 
    FROM dbt_public.dim_mfc_offices
    WHERE fgismdm_id IS NOT NULL
    AND office_type = 'ТОСП'
""")

queries_office_type_dict = {
    'mfc': query_office_type_mfc,
    'urm': query_office_type_urm
}

# Получение данных для заполнения для по наименованию шаблона и типу отдела
# query_municipal_subject_mfc = text("""
#     SELECT *
#     FROM mes.mdm_appeals_municipal
# """)

query_data = text(
    'SELECT * FROM "mes"."mdm_appeals"(:param1, :param2)'), {'param1': 2, 'param2': 'ТОСП'}


# queries_template_type_dict = {
#     'query_data': query_municipal_subject_mfc
# }
