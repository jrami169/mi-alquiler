# Mi Alquiler

Aplicativo web sencillo, limpio y diseñado con estética Apple para la gestión de alquiler de sillas, mesas, manteles y dispensadores, con ingreso seguro por **cédula + PIN** y sincronización automática en cualquier dispositivo.

- **Repositorio de la app y API (Vercel):** `jrami169/mi-alquiler`
- **Base de datos privada en vivo:** repositorio privado `jrami169/mi-alquiler-datos`

## Arquitectura segura (`$0`)
- **`jrami169/mi-alquiler`:** contiene la interfaz (`public/index.html`) y las funciones serverless de Vercel (`api/auth.mjs` y `api/datos.mjs`) que validan cédula + PIN en el servidor, entregan cookie segura `HttpOnly` (recordada 90 días) y sincronizan los datos contra `jrami169/mi-alquiler-datos`.
- **`jrami169/mi-alquiler-datos` (privado):** almacena los registros reales (`datos.json`), la lista privada de personas autorizadas (`autorizados.json`) y regenera automáticamente `Base_Datos_Mi_Alquiler.xlsx` y los `.csv` vía GitHub Actions.

## Cómo publicar en Vercel (una sola vez)
1. Entra a **vercel.com** con tu cuenta de GitHub (`jrami169`), plan **Hobby** (`$0`).
2. Importa el repositorio `jrami169/mi-alquiler` (`vercel.json` ya configura `npm run build` y `public/`).
3. En **Environment Variables**, agrega:
   - `GITHUB_TOKEN`: tu Fine-grained token (`Contents: Read and write` sobre `jrami169/mi-alquiler-datos`).
   - `USUARIOS_AUTORIZADOS` *(opcional si prefieres configurarlos aquí o directo en `autorizados.json`)*: por ejemplo `1020304050:4829:Tía,987654321:1950:Juan`.
4. Pulsa **Deploy**. Obtendrás un enlace único que funciona de inmediato en cualquier celular o computador ingresando solo la cédula y el PIN de 4 dígitos autorizados.

## Cómo compilar cambios de código
```bash
npm install
npm run build
```
