from sqlalchemy import text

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
