
GDEC Google Lab

Esta versión laboratorio usa Google Sheets + Apps Script.

Web App configurada en el front:
https://script.google.com/macros/s/AKfycbz2hCsOxWYAjZsP-Ucy0n96aYWWHOsRTVF5QeUBwc-F495Wgbn19XPLhclKH0WlHKtSyw/exec

Qué hace:
- Nuevo proyecto: guarda/actualiza en Google Sheets
- Review: lista proyectos por mail, guarda y abre por project_id
- Admin: lista todos los proyectos y permite borrar

Hoja esperada:
- Nombre de pestaña: gdc_projects
- Encabezados en fila 1:
project_id	project_title	owner_name	owner_email	answers	review_answers	completion_percent	completed_questions	last_completed_question	gdc_nps_value_v1	gdc_nps_label_v1	gdc_nps_group_v1	created_at	updated_at

Apps Script:
- El archivo apps-script-template.gs ya viene con el SHEET_ID cargado.
- Si volvés a desplegar, asegurate de hacerlo como Aplicación web y con acceso: Cualquier persona con el enlace.

Nota:
- Esta es una prueba controlada para comparar Google contra Supabase.
- No se tocaron funciones visuales del sistema; solo el backend de guardado/carga/admin.


OPTIMIZACIÓN APP SCRIPT
- getProjectById y upsert ahora buscan por TextFinder en la columna project_id
- getProjectsByEmail busca solo coincidencias de owner_email, sin leer toda la hoja
- getAllProjects sigue leyendo toda la hoja porque admin necesita el listado completo
- después de pegar el script, volvé a Implementar > Gestionar implementaciones > Editar > Nueva versión
