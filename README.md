# Mi Alquiler

Aplicativo web sencillo, limpio y diseñado con estética Apple para la gestión de alquiler de sillas, mesas, manteles y dispensadores.

- **Enlace público (GitHub Pages):** https://jrami169.github.io/mi-alquiler/

## Estructura del proyecto
- `index.html` — Aplicativo web autocontenido publicado por GitHub Pages.
- `src/` — Código fuente modular:
  - `src/styles.css` — Hoja de estilos visual.
  - `src/app.js` — Lógica de clientes, préstamos, inventario y cobros.
  - `src/schema_and_excel.js` — Datos iniciales y generador/lector de Excel relacional.
  - `src/build_all.js` — Script de compilación que genera `index.html`, `Base_Datos_Mi_Alquiler.xlsx` y los respaldos `.csv`.
- `Base_Datos_Mi_Alquiler.xlsx` — Libro Excel relacional con fórmulas dinámicas.
- `Base_Datos_Relacional/` — Esquema relacional, tablas `.csv` iniciales y servidor local opcional.

## Cómo compilar cambios
```bash
npm install
npm run build
```
Luego haz `git add`, `git commit` y `git push` a `main` para actualizar la versión en línea.
