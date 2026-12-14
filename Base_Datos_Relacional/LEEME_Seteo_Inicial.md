# Guía de Instalación y Uso — Mi Alquiler

## Enlace en vivo (GitHub Pages)
- La aplicación compilada se encuentra en `index.html` en la raíz del repositorio y se publica automáticamente en:
  https://jrami169.github.io/mi-alquiler/

## Cómo compilar cambios de código
1. Edita los archivos dentro de `src/` (`styles.css`, `app.js`, `schema_and_excel.js`).
2. Ejecuta `npm run build` para regenerar `index.html`, `Base_Datos_Mi_Alquiler.xlsx` y los respaldos `.csv`.
3. Haz `git commit` y `git push` a `main` para actualizar el enlace público.

## Base de datos relacional (`Base_Datos_Mi_Alquiler.xlsx` y `Base_Datos_Relacional/`)
- `Base_Datos_Mi_Alquiler.xlsx`: Libro Excel relacional con todas las hojas (`Resumen`, `Clientes`, `Inventario`, `Prestamos`, `Detalle_Prestamos`, `Pagos_Abonos`, `Movimientos_Inventario`, `Configuracion`) y fórmulas dinámicas.
- `Base_Datos_Relacional/`: Respaldo en CSV de cada tabla, diagrama de relaciones (`ESQUEMA_BASE_DATOS.md`) y servidor local silencioso opcional (`servidor_excel_opcional.py`) que actualiza los CSV y JSON en disco automáticamente si se ejecuta con Python en `http://localhost:8080`.
