# Inventario App (Flask) - Versión mejorada

Mejoras realizadas:
- Ahora la app crea y usa una base de datos SQLite (`inventario.db`) para evitar corrupciones por accesos simultáneos.
- Al iniciar por primera vez, importa los datos desde `Inventario_Unificado.xlsx` a la tabla `inventory` en SQLite.
- Cada movimiento (salida de stock) se registra en la tabla `movements` y también se anexa a la hoja `Movimientos` en el Excel.
- Cuando se realiza un `sacar`, la app actualiza **ambos**: la DB y el archivo Excel.

Archivos importantes:
- `app.py` -> servidor Flask mejorado
- `Inventario_Unificado.xlsx` -> tu archivo original (se añade hoja "Movimientos" cuando sea necesario)
- `inventario.db` -> base de datos SQLite generada
- `templates/index.html` -> interfaz web
- `requirements.txt` -> dependencias

Endpoints principales:
- GET `/buscar?codigo=RP0001` -> devuelve {codigo,nombre,stock}
- POST `/sacar` -> JSON {codigo, cantidad, usuario?} -> actualiza stock en DB y Excel
- GET `/movimientos` -> devuelve últimos movimientos (hasta 200)
- GET `/download_excel` -> descarga el Excel actualizado
- GET `/download_db` -> descarga la DB SQLite

Notas:
- Asegúrate de tener permisos de escritura en la carpeta para que la app pueda actualizar el Excel.
- Para producción y múltiples usuarios concurrentes se recomienda migrar a una base de datos más robusta (MySQL/Postgres).
