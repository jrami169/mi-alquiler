const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const { getInitialDatabase, buildExcelWorkbook, parseExcelBuffer } = require('./schema_and_excel');

async function main() {
  const buildDir = __dirname;
  const outDir = path.resolve(buildDir, '..');
  const dbSubdir = path.join(outDir, 'Base_Datos_Relacional');
  fs.mkdirSync(outDir, { recursive: true });
  fs.mkdirSync(dbSubdir, { recursive: true });

  // 1. Read assets for self-contained index.html (pure end-user app, zero backend UI)
  const css = fs.readFileSync(path.join(buildDir, 'styles.css'), 'utf8');
  const schemaJs = fs.readFileSync(path.join(buildDir, 'schema_and_excel.js'), 'utf8');
  const syncJs = fs.readFileSync(path.join(buildDir, 'sync.js'), 'utf8');
  const appJs = fs.readFileSync(path.join(buildDir, 'app.js'), 'utf8');

  const safeScript = (code) => code.replace(/<\/script>/gi, '<\\/script>');

  const navSvg = {
    inicio: '<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 10.5 12 3l9 7.5"/><path d="M5 9.5V19a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V9.5"/><path d="M9.5 21v-6h5v6"/></svg>',
    prestamos: '<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="5" y="4" width="14" height="17" rx="2.5"/><path d="M9 4.5h6"/><path d="M9 10h6"/><path d="M9 14h6"/><path d="M9 18h4"/></svg>',
    agenda: '<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4.5" width="18" height="16.5" rx="2.5"/><path d="M8 2.5v4"/><path d="M16 2.5v4"/><path d="M3 9.5h18"/><path d="M8 14h3"/><path d="M13 14h3"/><path d="M8 17.5h3"/></svg>',
    clientes: '<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="9" cy="8" r="3.5"/><path d="M2.5 19.5c0-3 2.9-5 6.5-5s6.5 2 6.5 5"/><circle cx="17" cy="9" r="2.5"/><path d="M16.5 14.5c2.6.3 4.8 1.9 4.8 4.5"/></svg>',
    inventario: '<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M7 4v9h10V4"/><path d="M5 13h14"/><path d="M6 13v7"/><path d="M18 13v7"/><path d="M7 8.5h10"/></svg>'
  };

  const navButtons = (idPrefix) => `
      <button type="button" class="nav-tab active" data-tab="inicio" id="${idPrefix}-inicio">
        ${navSvg.inicio}
        <span>Inicio</span>
      </button>
      <button type="button" class="nav-tab" data-tab="prestamos" id="${idPrefix}-prestamos">
        ${navSvg.prestamos}
        <span>Préstamos</span>
        <span class="nav-badge" data-badge="prestamos" style="display:none;">0</span>
      </button>
      <button type="button" class="nav-tab" data-tab="agenda" id="${idPrefix}-agenda">
        ${navSvg.agenda}
        <span>Agenda</span>
      </button>
      <button type="button" class="nav-tab" data-tab="clientes" id="${idPrefix}-clientes">
        ${navSvg.clientes}
        <span>Clientes</span>
        <span class="nav-badge" data-badge="clientes" style="display:none;">0</span>
      </button>
      <button type="button" class="nav-tab" data-tab="inventario" id="${idPrefix}-inventario">
        ${navSvg.inventario}
        <span>Inventario</span>
      </button>`;

  const html = `<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Mi Alquiler — Gestión de Sillas, Mesas y Manteles</title>
  <meta name="description" content="Aplicativo sencillo y elegante para administrar clientes, inventario, préstamos, cobros y transporte de alquiler de sillas, mesas, manteles y dispensadores.">
  <meta name="robots" content="noindex, nofollow">
  <link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Crect width='64' height='64' rx='16' fill='%230071E3'/%3E%3Cpath d='M20 14v22h24V14M16 36h32M18 36v14M46 36v14M20 24h24' fill='none' stroke='%23ffffff' stroke-width='4.5' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E">
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
  <style>
${css}
  </style>
</head>
<body>
  <section id="auth-gate" class="auth-gate hidden" aria-label="Ingreso seguro">
    <div class="auth-card">
      <div class="auth-header">
        <div class="auth-badge" aria-hidden="true">
          <svg width="30" height="30" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
            <path d="M7 4v9h10V4"/>
            <path d="M5 13h14"/>
            <path d="M6 13v7"/>
            <path d="M18 13v7"/>
            <path d="M7 8.5h10"/>
          </svg>
        </div>
        <h1 class="auth-title">Mi Alquiler</h1>
        <p class="auth-subtitle">Ingresa con tu cédula y PIN</p>
      </div>

      <form id="auth-form" class="auth-form" novalidate>
        <div class="field-group">
          <label class="field-label" for="auth-cedula">Número de cédula</label>
          <input type="text" id="auth-cedula" class="input" inputmode="numeric" autocomplete="username" placeholder="Ej: 1020304050" required>
        </div>

        <div class="field-group">
          <label class="field-label" for="auth-pin">PIN de 4 dígitos</label>
          <div class="pin-wrap">
            <input type="password" id="auth-pin" class="input" inputmode="numeric" maxlength="4" autocomplete="current-password" placeholder="••••" required>
            <button type="button" class="pin-toggle-btn" id="auth-pin-toggle" aria-label="Mostrar u ocultar PIN">
              <svg class="icon icon-sm" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M2 12s3.5-6.5 10-6.5S22 12 22 12s-3.5 6.5-10 6.5S2 12 2 12Z"/><circle cx="12" cy="12" r="2.5"/></svg>
            </button>
          </div>
        </div>

        <div id="auth-error" class="auth-error hidden" role="alert"></div>

        <button type="submit" class="btn btn-lg btn-primary" id="auth-submit" style="width:100%;">Ingresar</button>
      </form>

      <p class="auth-note">Acceso exclusivo para personas autorizadas. Tu sesión quedará recordada en este dispositivo.</p>
    </div>
  </section>

  <div id="app-shell" class="hidden">
    <header class="app-topbar">
      <div class="topbar-inner">
        <div class="brand-box">
          <div class="brand-icon" aria-hidden="true">
            <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
              <path d="M7 4v9h10V4"/>
              <path d="M5 13h14"/>
              <path d="M6 13v7"/>
              <path d="M18 13v7"/>
              <path d="M7 8.5h10"/>
            </svg>
          </div>
          <div>
            <div class="brand-title">Mi Alquiler</div>
            <p class="brand-subtitle">Sillas, mesas y manteles</p>
          </div>
        </div>

        <nav class="segmented-nav desktop-nav" aria-label="Menú principal">
          ${navButtons('tab')}
        </nav>

        <div class="topbar-actions hidden" id="topbar-user-actions">
          <button type="button" class="logout-pill" id="btn-change-pin" title="Cambiar mi PIN">
            <svg class="icon icon-sm" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="11" width="18" height="10" rx="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/></svg>
            <span class="pin-label-long">Cambiar PIN</span><span class="pin-label-short">PIN</span>
          </button>
          <button type="button" class="logout-pill" id="btn-logout" title="Cerrar sesión en este dispositivo">
            <svg class="icon icon-sm" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" y1="12" x2="9" y2="12"/></svg>
            <span class="logout-user-name" id="logout-user-name"></span>
            <span>Salir</span>
          </button>
        </div>
      </div>
    </header>

    <main class="main-container">
      <div id="app-view"></div>
    </main>

    <nav class="mobile-tabbar" aria-label="Menú móvil">
      ${navButtons('mtab')}
    </nav>
  </div>

  <div class="modal-backdrop hidden" id="modal-backdrop" role="dialog" aria-modal="true" aria-labelledby="modal-title">
    <div class="modal-dialog">
      <div class="modal-header">
        <h2 class="modal-title" id="modal-title">Ventana</h2>
        <button type="button" class="btn btn-sm btn-outline" id="modal-close-x" aria-label="Cerrar ventana">Cerrar</button>
      </div>
      <div class="modal-body" id="modal-body"></div>
      <div class="modal-footer" id="modal-footer"></div>
    </div>
  </div>

  <div class="toast-container" id="toast-container" aria-live="polite"></div>

  <script>
${safeScript(schemaJs)}
  </script>
  <script>
${safeScript(syncJs)}
  </script>
  <script>
${safeScript(appJs)}
  </script>
</body>
</html>
`;

  const publicDir = path.join(outDir, 'public');
  fs.mkdirSync(publicDir, { recursive: true });
  const htmlOutPath = path.join(outDir, 'index.html');
  const publicHtmlOutPath = path.join(publicDir, 'index.html');
  fs.writeFileSync(htmlOutPath, html, 'utf8');
  fs.writeFileSync(publicHtmlOutPath, html, 'utf8');
  console.log('Generated HTML:', htmlOutPath, 'and', publicHtmlOutPath, 'Size KB:', Math.round(fs.statSync(htmlOutPath).size / 1024));

  // 2. Generate clean initial relational Excel database
  const initDb = getInitialDatabase();
  const wb = await buildExcelWorkbook(ExcelJS, initDb);
  const xlsxOutPath = path.join(outDir, 'Base_Datos_Mi_Alquiler.xlsx');
  await wb.xlsx.writeFile(xlsxOutPath);
  console.log('Generated Excel:', xlsxOutPath);

  // Verify round-trip parsing of generated Excel
  const buf = fs.readFileSync(xlsxOutPath);
  const parsed = await parseExcelBuffer(ExcelJS, buf);
  if (parsed.inventario.length !== 6) {
    throw new Error('Round-trip verification failed: expected 6 inventory items, got ' + parsed.inventario.length);
  }
  console.log('Round-trip Excel check OK! Items:', parsed.inventario.map(i => `${i.nombre_articulo}=${i.cantidad_total}@${i.valor_unitario}`).join(', '));

  // 3. Export relational CSV mirrors inside Base_Datos_Relacional/
  const toCsv = (headers, rows) => {
    const esc = (v) => {
      const s = String(v ?? '');
      return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
    };
    return [headers.join(','), ...rows.map(r => headers.map(h => esc(r[h])).join(','))].join('\n') + '\n';
  };

  fs.writeFileSync(path.join(dbSubdir, 'clientes.csv'), toCsv(
    ['id_cliente', 'nombre_completo', 'telefono', 'direccion', 'tipo_vivienda', 'torre', 'numero_apartamento', 'numero_casa', 'notas', 'fecha_registro', 'activo'],
    initDb.clientes
  ));
  fs.writeFileSync(path.join(dbSubdir, 'inventario.csv'), toCsv(
    ['id_articulo', 'nombre_articulo', 'categoria', 'cantidad_total', 'valor_unitario', 'activo', 'ultima_actualizacion', 'notas'],
    initDb.inventario
  ));
  fs.writeFileSync(path.join(dbSubdir, 'prestamos.csv'), toCsv(
    ['id_prestamo', 'id_cliente', 'fecha_prestamo', 'fecha_devolucion', 'dias_fechas', 'dias_cobrados', 'devuelto', 'fecha_devolucion_real', 'tuvo_transporte', 'costo_transporte', 'total_manual', 'estado_pago', 'monto_pagado', 'observaciones'],
    initDb.prestamos
  ));
  fs.writeFileSync(path.join(dbSubdir, 'detalle_prestamos.csv'), toCsv(
    ['id_detalle', 'id_prestamo', 'id_articulo', 'cantidad', 'valor_unitario_aplicado'],
    initDb.detalle_prestamos
  ));
  fs.writeFileSync(path.join(dbSubdir, 'pagos_abonos.csv'), toCsv(
    ['id_pago', 'id_prestamo', 'id_cliente', 'fecha_pago', 'monto', 'tipo_pago', 'metodo_pago', 'nota'],
    initDb.pagos_abonos
  ));
  fs.writeFileSync(path.join(dbSubdir, 'movimientos_inventario.csv'), toCsv(
    ['id_movimiento', 'id_articulo', 'fecha', 'tipo_movimiento', 'cantidad_anterior', 'cantidad_nueva', 'precio_anterior', 'precio_nuevo', 'motivo'],
    initDb.movimientos_inventario
  ));

  // 4. Schema documentation
  const schemaDoc = `# Esquema Relacional de Base de Datos — Mi Alquiler

Este documento describe todas las tablas (hojas), llaves primarias (PK), llaves foráneas (FK) y fórmulas que conforman \`Base_Datos_Mi_Alquiler.xlsx\` y alimentan el aplicativo \`Mi_Alquiler.html\`.

## Diagrama de Relaciones

- **\`Clientes\` (1) ──< (N) \`Prestamos\`** mediante \`id_cliente\`
- **\`Prestamos\` (1) ──< (N) \`Detalle_Prestamos\`** mediante \`id_prestamo\`
- **\`Inventario\` (1) ──< (N) \`Detalle_Prestamos\`** mediante \`id_articulo\`
- **\`Prestamos\` (1) ──< (N) \`Pagos_Abonos\`** mediante \`id_prestamo\`
- **\`Clientes\` (1) ──< (N) \`Pagos_Abonos\`** mediante \`id_cliente\`
- **\`Inventario\` (1) ──< (N) \`Movimientos_Inventario\`** mediante \`id_articulo\`

---

## Descripción de Hojas en \`Base_Datos_Mi_Alquiler.xlsx\`

### 1. \`Resumen\`
Tablero ejecutivo con fórmulas dinámicas (\`COUNTA\`, \`SUM\`, \`COUNTIF\`) sobre clientes, inventario total, unidades prestadas, unidades disponibles, total facturado, recaudado y saldo por cobrar.

### 2. \`Clientes\`
| Columna | Tipo | Relación / Cálculo |
|---|---|---|
| \`id_cliente\` | Texto | **PK** (\`CLI-001\`, \`CLI-002\`, ...) |
| \`nombre_completo\` | Texto | Nombre de la persona |
| \`telefono\` | Texto | Teléfono / WhatsApp |
| \`direccion\` | Texto | Dirección física |
| \`tipo_vivienda\` | Texto | \`Unidad\` o \`Casa\` |
| \`torre\` | Texto | Torre o bloque (si es Unidad) |
| \`numero_apartamento\` | Texto | Apartamento (si es Unidad) |
| \`numero_casa\` | Texto | Número o referencia (si es Casa) |
| \`notas\` | Texto | Observaciones de entrega |
| \`fecha_registro\` | Fecha | \`YYYY-MM-DD\` |
| \`activo\` | Texto | \`Sí\` / \`No\` |
| \`total_prestamos\` | Fórmula | \`=COUNTIF(Prestamos!B:B, A{fila})\` |
| \`saldo_pendiente_total\` | Fórmula | \`=SUMIF(Prestamos!B:B, A{fila}, Prestamos!N:N)\` |

### 3. \`Inventario\`
| Columna | Tipo | Relación / Cálculo |
|---|---|---|
| \`id_articulo\` | Texto | **PK** (\`ART-001\` .. \`ART-006\`, ...) |
| \`nombre_articulo\` | Texto | Nombre del artículo |
| \`categoria\` | Texto | \`Sillas\`, \`Mesas\`, \`Mantelería\`, \`Dispensadores\`, etc. |
| \`cantidad_total\` | Entero | Cantidad total propia |
| \`valor_unitario\` | Moneda COP | Costo actual por unidad por día |
| \`unidades_prestadas\` | Fórmula | \`=SUMIFS(Detalle_Prestamos!E:E, Detalle_Prestamos!C:C, A{fila}, Detalle_Prestamos!H:H, "No")\` |
| \`unidades_disponibles\` | Fórmula | \`=D{fila}-F{fila}\` |
| \`activo\` | Texto | \`Sí\` / \`No\` |
| \`ultima_actualizacion\` | Fecha | \`YYYY-MM-DD\` |
| \`notas\` | Texto | Descripción |

**Inventario inicial cargado:**
- \`ART-001\`: Sillas blancas — \`37\` unidades a \`$1.000\` COP
- \`ART-002\`: Sillas duras — \`29\` unidades a \`$1.000\` COP
- \`ART-003\`: Mesas — \`3\` unidades a \`$18.000\` COP
- \`ART-004\`: Manteles blancos — \`2\` unidades a \`$18.000\` COP
- \`ART-005\`: Manteles de cuadros — \`2\` unidades a \`$10.000\` COP
- \`ART-006\`: Dispensadores — \`2\` unidades a \`$30.000\` COP

### 4. \`Prestamos\`
| Columna | Tipo | Relación / Cálculo |
|---|---|---|
| \`id_prestamo\` | Texto | **PK** (\`PRE-001\`, ...) |
| \`id_cliente\` | Texto | **FK -> Clientes.id_cliente** |
| \`nombre_cliente\` | Fórmula | \`=IFERROR(INDEX(Clientes!B:B, MATCH(B{fila}, Clientes!A:A, 0)), "")\` |
| \`fecha_prestamo\` | Fecha | \`YYYY-MM-DD\` |
| \`fecha_devolucion\` | Fecha | \`YYYY-MM-DD\` |
| \`devuelto\` | Texto | \`No\` o \`Sí\` |
| \`fecha_devolucion_real\` | Fecha | Fecha en que entregó |
| \`tuvo_transporte\` | Texto | \`No\` o \`Sí\` |
| \`costo_transporte\` | Moneda COP | Cargo editable de transporte |
| \`subtotal_articulos\` | Fórmula | \`=R{fila}*Q{fila}\` (subtotal por día × días cobrados) |
| \`total_alquiler\` | Fórmula | \`=IF(ISNUMBER(S{fila}), S{fila}, J{fila}+I{fila})\` |
| \`estado_pago\` | Texto | \`Pendiente\`, \`Abonado\` o \`Pagado\` |
| \`monto_pagado\` | Fórmula/Num | \`=SUMIF(Pagos_Abonos!B:B, A{fila}, Pagos_Abonos!E:E)\` |
| \`saldo_pendiente\` | Fórmula | \`=MAX(0, K{fila}-M{fila})\` |
| \`observaciones\` | Texto | Notas del evento |
| \`dias_fechas\` | Entero | Días calendario inclusive entre fecha préstamo y devolución |
| \`dias_cobrados\` | Entero | Cantidad de días seleccionados para cobrar |
| \`subtotal_por_dia\` | Fórmula | \`=SUMIF(Detalle_Prestamos!B:B, A{fila}, Detalle_Prestamos!G:G)\` |
| \`total_manual\` | Moneda COP | Valor total editado manualmente (opcional; vacío si usa cálculo automático) |

### 5. \`Detalle_Prestamos\`
| Columna | Tipo | Relación / Cálculo |
|---|---|---|
| \`id_detalle\` | Texto | **PK** (\`DET-001\`, ...) |
| \`id_prestamo\` | Texto | **FK -> Prestamos.id_prestamo** |
| \`id_articulo\` | Texto | **FK -> Inventario.id_articulo** |
| \`nombre_articulo\` | Fórmula | \`=IFERROR(INDEX(Inventario!B:B, MATCH(C{fila}, Inventario!A:A, 0)), "")\` |
| \`cantidad\` | Entero | Unidades prestadas |
| \`valor_unitario_aplicado\` | Moneda COP | Precio unitario por día al momento del préstamo |
| \`subtotal\` | Fórmula | \`=E{fila}*F{fila}\` |
| \`prestamo_devuelto\` | Fórmula | \`=IFERROR(INDEX(Prestamos!F:F, MATCH(B{fila}, Prestamos!A:A, 0)), "No")\` |

### 6. \`Pagos_Abonos\`
| Columna | Tipo | Relación / Cálculo |
|---|---|---|
| \`id_pago\` | Texto | **PK** (\`PAG-001\`, ...) |
| \`id_prestamo\` | Texto | **FK -> Prestamos.id_prestamo** |
| \`id_cliente\` | Texto | **FK -> Clientes.id_cliente** |
| \`fecha_pago\` | Fecha | \`YYYY-MM-DD\` |
| \`monto\` | Moneda COP | Valor pagado/abonado |
| \`tipo_pago\` | Texto | \`Abono\` o \`Pago completo\` |
| \`metodo_pago\` | Texto | \`Efectivo\`, \`Nequi / Daviplata\`, etc. |
| \`nota\` | Texto | Observación |

### 7. \`Movimientos_Inventario\`
Auditoría de inventario inicial, compras/bajas de cantidad y cambios de tarifas de alquiler.

### 8. \`Configuracion\`
Parámetros generales (\`nombre_negocio\`, \`moneda\`, \`tamano_letra\`, \`ultimo_respaldo_excel\`, \`version_esquema\`).
`;
  fs.writeFileSync(path.join(dbSubdir, 'ESQUEMA_BASE_DATOS.md'), schemaDoc, 'utf8');

  // 5. Guide for initial setup / architecture (kept inside Base_Datos_Relacional/)
  const guideDoc = `# Guía de Instalación y Uso — Mi Alquiler

## Enlace en vivo (GitHub Pages)
- La aplicación compilada se encuentra en \`index.html\` en la raíz del repositorio y se publica automáticamente en:
  https://jrami169.github.io/mi-alquiler/

## Cómo compilar cambios de código
1. Edita los archivos dentro de \`src/\` (\`styles.css\`, \`app.js\`, \`schema_and_excel.js\`).
2. Ejecuta \`npm run build\` para regenerar \`index.html\`, \`Base_Datos_Mi_Alquiler.xlsx\` y los respaldos \`.csv\`.
3. Haz \`git commit\` y \`git push\` a \`main\` para actualizar el enlace público.

## Base de datos relacional (\`Base_Datos_Mi_Alquiler.xlsx\` y \`Base_Datos_Relacional/\`)
- \`Base_Datos_Mi_Alquiler.xlsx\`: Libro Excel relacional con todas las hojas (\`Resumen\`, \`Clientes\`, \`Inventario\`, \`Prestamos\`, \`Detalle_Prestamos\`, \`Pagos_Abonos\`, \`Movimientos_Inventario\`, \`Configuracion\`) y fórmulas dinámicas.
- \`Base_Datos_Relacional/\`: Respaldo en CSV de cada tabla, diagrama de relaciones (\`ESQUEMA_BASE_DATOS.md\`) y servidor local silencioso opcional (\`servidor_excel_opcional.py\`) que actualiza los CSV y JSON en disco automáticamente si se ejecuta con Python en \`http://localhost:8080\`.
`;
  fs.writeFileSync(path.join(dbSubdir, 'LEEME_Seteo_Inicial.md'), guideDoc, 'utf8');

  // 6. Optional Python silent sync server (writes JSON + relational CSVs automatically)
  const pyServer = `#!/usr/bin/env python3
"""Servidor local silencioso opcional para Mi Alquiler.
Si se ejecuta en el repositorio, guarda automáticamente cada cambio
en respaldo_interno.json y actualiza los archivos CSV relacionales en Base_Datos_Relacional/.
"""
import csv
import json
import os
from http.server import SimpleHTTPRequestHandler, HTTPServer

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = BASE_DIR if os.path.exists(os.path.join(BASE_DIR, "index.html")) else os.path.dirname(BASE_DIR)
REL_DIR = os.path.join(ROOT_DIR, "Base_Datos_Relacional")
JSON_BACKUP = os.path.join(REL_DIR, "respaldo_interno.json")

TABLES = {
    "clientes": ["id_cliente", "nombre_completo", "telefono", "direccion", "tipo_vivienda", "torre", "numero_apartamento", "numero_casa", "notas", "fecha_registro", "activo"],
    "inventario": ["id_articulo", "nombre_articulo", "categoria", "cantidad_total", "valor_unitario", "activo", "ultima_actualizacion", "notas"],
    "prestamos": ["id_prestamo", "id_cliente", "fecha_prestamo", "fecha_devolucion", "dias_fechas", "dias_cobrados", "devuelto", "fecha_devolucion_real", "tuvo_transporte", "costo_transporte", "total_manual", "estado_pago", "monto_pagado", "observaciones"],
    "detalle_prestamos": ["id_detalle", "id_prestamo", "id_articulo", "cantidad", "valor_unitario_aplicado"],
    "pagos_abonos": ["id_pago", "id_prestamo", "id_cliente", "fecha_pago", "monto", "tipo_pago", "metodo_pago", "nota"],
    "movimientos_inventario": ["id_movimiento", "id_articulo", "fecha", "tipo_movimiento", "cantidad_anterior", "cantidad_nueva", "precio_anterior", "precio_nuevo", "motivo"]
}


def write_csv_mirrors(db):
    os.makedirs(REL_DIR, exist_ok=True)
    for table, cols in TABLES.items():
        path = os.path.join(REL_DIR, f"{table}.csv")
        with open(path, "w", encoding="utf-8", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
            writer.writeheader()
            for row in db.get(table, []):
                writer.writerow(row)


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=ROOT_DIR, **kwargs)

    def do_GET(self):
        if self.path in ("/", "/index.html", "/Mi_Alquiler.html"):
            html_path = os.path.join(ROOT_DIR, "index.html")
            if os.path.exists(html_path):
                with open(html_path, "r", encoding="utf-8") as f:
                    html = f.read().replace("</body>", "<script>window.__MI_ALQUILER_SERVER__=true;</script></body>")
                body = html.encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
                return
        if self.path == "/api/health":
            self._send_json(200, {"app": "mi-alquiler"})
            return
        if self.path == "/api/db":
            if os.path.exists(JSON_BACKUP):
                with open(JSON_BACKUP, "r", encoding="utf-8") as f:
                    self._send_json(200, json.load(f))
            else:
                self._send_json(404, {"error": "No json backup yet"})
            return
        return super().do_GET()

    def do_POST(self):
        if self.path == "/api/db":
            length = int(self.headers.get("Content-Length", "0"))
            raw = self.rfile.read(length)
            payload = json.loads(raw.decode("utf-8"))
            db_data = payload["db"]
            os.makedirs(REL_DIR, exist_ok=True)
            with open(JSON_BACKUP, "w", encoding="utf-8") as f:
                json.dump(db_data, f, ensure_ascii=False, indent=2)
            write_csv_mirrors(db_data)
            self._send_json(200, {"ok": True})
            return
        self._send_json(404, {"error": "Not found"})

    def _send_json(self, code, data):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8080"))
    print(f"Mi Alquiler abierto en http://localhost:{port}")
    HTTPServer(("127.0.0.1", port), Handler).serve_forever()
`;
  fs.writeFileSync(path.join(dbSubdir, 'servidor_excel_opcional.py'), pyServer, 'utf8');
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
