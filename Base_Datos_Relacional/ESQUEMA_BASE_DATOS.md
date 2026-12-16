# Esquema Relacional de Base de Datos — Mi Alquiler

Este documento describe todas las tablas (hojas), llaves primarias (PK), llaves foráneas (FK) y fórmulas que conforman `Base_Datos_Mi_Alquiler.xlsx` y alimentan el aplicativo `Mi_Alquiler.html`.

## Diagrama de Relaciones

- **`Clientes` (1) ──< (N) `Prestamos`** mediante `id_cliente`
- **`Prestamos` (1) ──< (N) `Detalle_Prestamos`** mediante `id_prestamo`
- **`Inventario` (1) ──< (N) `Detalle_Prestamos`** mediante `id_articulo`
- **`Prestamos` (1) ──< (N) `Pagos_Abonos`** mediante `id_prestamo`
- **`Clientes` (1) ──< (N) `Pagos_Abonos`** mediante `id_cliente`
- **`Inventario` (1) ──< (N) `Movimientos_Inventario`** mediante `id_articulo`

---

## Descripción de Hojas en `Base_Datos_Mi_Alquiler.xlsx`

### 1. `Resumen`
Tablero ejecutivo con fórmulas dinámicas (`COUNTA`, `SUM`, `COUNTIF`) sobre clientes, inventario total, unidades prestadas, unidades disponibles, total facturado, recaudado y saldo por cobrar.

### 2. `Clientes`
| Columna | Tipo | Relación / Cálculo |
|---|---|---|
| `id_cliente` | Texto | **PK** (`CLI-001`, `CLI-002`, ...) |
| `nombre_completo` | Texto | Nombre de la persona |
| `telefono` | Texto | Teléfono / WhatsApp |
| `direccion` | Texto | Dirección física |
| `tipo_vivienda` | Texto | `Unidad` o `Casa` |
| `torre` | Texto | Torre o bloque (si es Unidad) |
| `numero_apartamento` | Texto | Apartamento (si es Unidad) |
| `numero_casa` | Texto | Número o referencia (si es Casa) |
| `notas` | Texto | Observaciones de entrega |
| `fecha_registro` | Fecha | `YYYY-MM-DD` |
| `activo` | Texto | `Sí` / `No` |
| `total_prestamos` | Fórmula | `=COUNTIF(Prestamos!B:B, A{fila})` |
| `saldo_pendiente_total` | Fórmula | `=SUMIF(Prestamos!B:B, A{fila}, Prestamos!N:N)` |

### 3. `Inventario`
| Columna | Tipo | Relación / Cálculo |
|---|---|---|
| `id_articulo` | Texto | **PK** (`ART-001` .. `ART-006`, ...) |
| `nombre_articulo` | Texto | Nombre del artículo |
| `categoria` | Texto | `Sillas`, `Mesas`, `Mantelería`, `Dispensadores`, etc. |
| `cantidad_total` | Entero | Cantidad total propia |
| `valor_unitario` | Moneda COP | Costo actual por unidad por día |
| `unidades_prestadas` | Fórmula | `=SUMIFS(Detalle_Prestamos!E:E, Detalle_Prestamos!C:C, A{fila}, Detalle_Prestamos!H:H, "No")` |
| `unidades_disponibles` | Fórmula | `=D{fila}-F{fila}` |
| `activo` | Texto | `Sí` / `No` |
| `ultima_actualizacion` | Fecha | `YYYY-MM-DD` |
| `notas` | Texto | Descripción |

**Inventario inicial cargado:**
- `ART-001`: Sillas blancas — `37` unidades a `$1.000` COP
- `ART-002`: Sillas duras — `29` unidades a `$1.000` COP
- `ART-003`: Mesas — `3` unidades a `$18.000` COP
- `ART-004`: Manteles blancos — `2` unidades a `$18.000` COP
- `ART-005`: Manteles de cuadros — `2` unidades a `$10.000` COP
- `ART-006`: Dispensadores — `2` unidades a `$30.000` COP

### 4. `Prestamos`
| Columna | Tipo | Relación / Cálculo |
|---|---|---|
| `id_prestamo` | Texto | **PK** (`PRE-001`, ...) |
| `id_cliente` | Texto | **FK -> Clientes.id_cliente** |
| `nombre_cliente` | Fórmula | `=IFERROR(INDEX(Clientes!B:B, MATCH(B{fila}, Clientes!A:A, 0)), "")` |
| `fecha_prestamo` | Fecha | `YYYY-MM-DD` |
| `fecha_devolucion` | Fecha | `YYYY-MM-DD` |
| `devuelto` | Texto | `No` o `Sí` |
| `fecha_devolucion_real` | Fecha | Fecha en que entregó |
| `tuvo_transporte` | Texto | `No` o `Sí` |
| `costo_transporte` | Moneda COP | Cargo editable de transporte |
| `subtotal_articulos` | Fórmula | `=R{fila}*Q{fila}` (subtotal por día × días cobrados) |
| `total_alquiler` | Fórmula | `=IF(ISNUMBER(S{fila}), S{fila}, J{fila}+I{fila})` |
| `estado_pago` | Texto | `Pendiente`, `Abonado` o `Pagado` |
| `monto_pagado` | Fórmula/Num | `=SUMIF(Pagos_Abonos!B:B, A{fila}, Pagos_Abonos!E:E)` |
| `saldo_pendiente` | Fórmula | `=MAX(0, K{fila}-M{fila})` |
| `observaciones` | Texto | Notas del evento |
| `dias_fechas` | Entero | Días calendario inclusive entre fecha préstamo y devolución |
| `dias_cobrados` | Entero | Cantidad de días seleccionados para cobrar |
| `subtotal_por_dia` | Fórmula | `=SUMIF(Detalle_Prestamos!B:B, A{fila}, Detalle_Prestamos!G:G)` |
| `total_manual` | Moneda COP | Valor total editado manualmente (opcional; vacío si usa cálculo automático) |

### 5. `Detalle_Prestamos`
| Columna | Tipo | Relación / Cálculo |
|---|---|---|
| `id_detalle` | Texto | **PK** (`DET-001`, ...) |
| `id_prestamo` | Texto | **FK -> Prestamos.id_prestamo** |
| `id_articulo` | Texto | **FK -> Inventario.id_articulo** |
| `nombre_articulo` | Fórmula | `=IFERROR(INDEX(Inventario!B:B, MATCH(C{fila}, Inventario!A:A, 0)), "")` |
| `cantidad` | Entero | Unidades prestadas |
| `valor_unitario_aplicado` | Moneda COP | Precio unitario por día al momento del préstamo |
| `subtotal` | Fórmula | `=E{fila}*F{fila}` |
| `prestamo_devuelto` | Fórmula | `=IFERROR(INDEX(Prestamos!F:F, MATCH(B{fila}, Prestamos!A:A, 0)), "No")` |

### 6. `Pagos_Abonos`
| Columna | Tipo | Relación / Cálculo |
|---|---|---|
| `id_pago` | Texto | **PK** (`PAG-001`, ...) |
| `id_prestamo` | Texto | **FK -> Prestamos.id_prestamo** |
| `id_cliente` | Texto | **FK -> Clientes.id_cliente** |
| `fecha_pago` | Fecha | `YYYY-MM-DD` |
| `monto` | Moneda COP | Valor pagado/abonado |
| `tipo_pago` | Texto | `Abono` o `Pago completo` |
| `metodo_pago` | Texto | `Efectivo`, `Nequi / Daviplata`, etc. |
| `nota` | Texto | Observación |

### 7. `Movimientos_Inventario`
Auditoría de inventario inicial, compras/bajas de cantidad y cambios de tarifas de alquiler.

### 8. `Configuracion`
Parámetros generales (`nombre_negocio`, `moneda`, `tamano_letra`, `ultimo_respaldo_excel`, `version_esquema`).
