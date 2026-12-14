# Mi Alquiler

Aplicativo web sencillo, limpio y diseñado con estética Apple para la gestión de alquiler de sillas, mesas, manteles y dispensadores.

- **Aplicación web (GitHub Pages):** https://jrami169.github.io/mi-alquiler/
- **Base de datos privada en vivo:** repositorio privado `jrami169/mi-alquiler-datos`

## Arquitectura de sincronización segura ($0)
- **`jrami169/mi-alquiler` (público):** sirve únicamente el aplicativo web (`index.html`). No almacena datos de clientes ni tokens.
- **`jrami169/mi-alquiler-datos` (privado):** almacena los registros reales en `datos.json` y regenera automáticamente `Base_Datos_Mi_Alquiler.xlsx` y los archivos `.csv` mediante GitHub Actions.
- **Offline-first:** cada acción se guarda al instante en el navegador y se sincroniza en segundo plano con el repositorio privado. Si el equipo está sin señal, queda en cola y se sincroniza al recuperar conexión.

## Activar sincronización en el dispositivo de tu tía (una sola vez)
1. En GitHub: **Settings → Developer settings → Personal access tokens → Fine-grained tokens → Generate new token**.
2. En **Repository access**, elige **Only select repositories** → `mi-alquiler-datos`.
3. En **Repository permissions**, activa **Contents: Read and write** y genera el token.
4. En el celular o computador de tu tía, abre una sola vez el enlace:
   `https://jrami169.github.io/mi-alquiler/#activar=TU_TOKEN_AQUI`
   La aplicación guarda la llave internamente, borra el parámetro de la barra de direcciones al instante y queda sincronizada sin mostrar opciones técnicas.

## Cómo compilar cambios de código
```bash
npm install
npm run build
```
Luego haz `git add`, `git commit` y `git push` a `main` para actualizar `https://jrami169.github.io/mi-alquiler/`.
