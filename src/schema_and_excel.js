// Shared ExcelJS workbook generator & parser for Mi Alquiler
// Works identically in Node.js (to build Base_Datos_Mi_Alquiler.xlsx)
// and inside Mi_Alquiler.html in the browser.

(function (globalScope) {
  function getLocalDateStr(d = new Date()) {
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function getInitialDatabase() {
    const today = getLocalDateStr();
    return {
      configuracion: {
        nombre_negocio: 'Mi Alquiler',
        moneda: 'COP',
        tamano_letra: 'normal',
        ultimo_respaldo_excel: '',
        version_esquema: '1.0'
      },
      clientes: [],
      inventario: [
        {
          id_articulo: 'ART-001',
          nombre_articulo: 'Sillas blancas',
          categoria: 'Sillas',
          cantidad_total: 37,
          valor_unitario: 1000,
          activo: 'Sí',
          ultima_actualizacion: today,
          notas: 'Silla plástica blanca estándar'
        },
        {
          id_articulo: 'ART-002',
          nombre_articulo: 'Sillas duras',
          categoria: 'Sillas',
          cantidad_total: 29,
          valor_unitario: 1000,
          activo: 'Sí',
          ultima_actualizacion: today,
          notas: 'Silla rígida / dura'
        },
        {
          id_articulo: 'ART-003',
          nombre_articulo: 'Mesas',
          categoria: 'Mesas',
          cantidad_total: 3,
          valor_unitario: 18000,
          activo: 'Sí',
          ultima_actualizacion: today,
          notas: 'Mesa para eventos'
        },
        {
          id_articulo: 'ART-004',
          nombre_articulo: 'Manteles blancos',
          categoria: 'Mantelería',
          cantidad_total: 2,
          valor_unitario: 18000,
          activo: 'Sí',
          ultima_actualizacion: today,
          notas: 'Mantel blanco para mesa'
        },
        {
          id_articulo: 'ART-005',
          nombre_articulo: 'Manteles de cuadros',
          categoria: 'Mantelería',
          cantidad_total: 2,
          valor_unitario: 10000,
          activo: 'Sí',
          ultima_actualizacion: today,
          notas: 'Mantel estampado de cuadros'
        },
        {
          id_articulo: 'ART-006',
          nombre_articulo: 'Dispensadores',
          categoria: 'Dispensadores',
          cantidad_total: 2,
          valor_unitario: 30000,
          activo: 'Sí',
          ultima_actualizacion: today,
          notas: 'Dispensador de bebidas'
        }
      ],
      prestamos: [],
      detalle_prestamos: [],
      pagos_abonos: [],
      movimientos_inventario: [
        {
          id_movimiento: 'MOV-001',
          id_articulo: 'ART-001',
          fecha: today,
          tipo_movimiento: 'Inventario inicial',
          cantidad_anterior: 0,
          cantidad_nueva: 37,
          precio_anterior: 0,
          precio_nuevo: 1000,
          motivo: 'Carga inicial de inventario'
        },
        {
          id_movimiento: 'MOV-002',
          id_articulo: 'ART-002',
          fecha: today,
          tipo_movimiento: 'Inventario inicial',
          cantidad_anterior: 0,
          cantidad_nueva: 29,
          precio_anterior: 0,
          precio_nuevo: 1000,
          motivo: 'Carga inicial de inventario'
        },
        {
          id_movimiento: 'MOV-003',
          id_articulo: 'ART-003',
          fecha: today,
          tipo_movimiento: 'Inventario inicial',
          cantidad_anterior: 0,
          cantidad_nueva: 3,
          precio_anterior: 0,
          precio_nuevo: 18000,
          motivo: 'Carga inicial de inventario'
        },
        {
          id_movimiento: 'MOV-004',
          id_articulo: 'ART-004',
          fecha: today,
          tipo_movimiento: 'Inventario inicial',
          cantidad_anterior: 0,
          cantidad_nueva: 2,
          precio_anterior: 0,
          precio_nuevo: 18000,
          motivo: 'Carga inicial de inventario'
        },
        {
          id_movimiento: 'MOV-005',
          id_articulo: 'ART-005',
          fecha: today,
          tipo_movimiento: 'Inventario inicial',
          cantidad_anterior: 0,
          cantidad_nueva: 2,
          precio_anterior: 0,
          precio_nuevo: 10000,
          motivo: 'Carga inicial de inventario'
        },
        {
          id_movimiento: 'MOV-006',
          id_articulo: 'ART-006',
          fecha: today,
          tipo_movimiento: 'Inventario inicial',
          cantidad_anterior: 0,
          cantidad_nueva: 2,
          precio_anterior: 0,
          precio_nuevo: 30000,
          motivo: 'Carga inicial de inventario'
        }
      ]
    };
  }

  function styleHeaderRow(row, fillArgb = 'FF146C43') {
    row.height = 28;
    row.eachCell((cell) => {
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fillArgb } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF0F5132' } },
        bottom: { style: 'medium', color: { argb: 'FF0F5132' } },
        left: { style: 'thin', color: { argb: 'FF0F5132' } },
        right: { style: 'thin', color: { argb: 'FF0F5132' } }
      };
    });
  }

  function styleDataRow(row, rowIdx, currencyCols = [], centerCols = [], numberCols = []) {
    row.height = 22;
    const bgArgb = rowIdx % 2 === 0 ? 'FFFAF8F4' : 'FFFFFFFF';
    row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      cell.font = { name: 'Calibri', size: 11, color: { argb: 'FF18201B' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bgArgb } };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFE2DDD3' } },
        bottom: { style: 'thin', color: { argb: 'FFE2DDD3' } },
        left: { style: 'thin', color: { argb: 'FFE2DDD3' } },
        right: { style: 'thin', color: { argb: 'FFE2DDD3' } }
      };
      if (currencyCols.includes(colNumber)) {
        cell.numFmt = '"$"#,##0';
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
      } else if (numberCols.includes(colNumber)) {
        cell.numFmt = '#,##0';
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
      } else if (centerCols.includes(colNumber)) {
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      } else {
        cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
      }
    });
  }

  function parseIsoDateUtcMs(dateStr) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(dateStr || '').trim());
    if (!m) return null;
    const y = Number(m[1]);
    const mo = Number(m[2]);
    const d = Number(m[3]);
    const dt = new Date(Date.UTC(y, mo - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
    return dt.getTime();
  }

  function countCalendarDaysInclusive(startStr, endStr) {
    const ms1 = parseIsoDateUtcMs(startStr);
    const ms2 = parseIsoDateUtcMs(endStr);
    if (ms1 === null || ms2 === null) return 1;
    const diff = Math.round((ms2 - ms1) / 86400000);
    return diff >= 0 ? diff + 1 : 1;
  }

  function getLoanPricingBreakdown(loan, dailySubtotal) {
    const diasFechas = Number(loan && loan.dias_fechas) > 0
      ? Math.round(Number(loan.dias_fechas))
      : countCalendarDaysInclusive(loan && loan.fecha_prestamo, loan && loan.fecha_devolucion);
    const hasExplicitDias = loan && loan.dias_cobrados !== undefined && loan.dias_cobrados !== null && loan.dias_cobrados !== '';
    const diasCobrados = hasExplicitDias ? Math.max(1, Math.round(Number(loan.dias_cobrados) || 1)) : 1;
    const subtotalDia = Number(dailySubtotal) || 0;
    const subtotal = subtotalDia * diasCobrados;
    const transporte = loan && loan.tuvo_transporte === 'Sí' ? (Number(loan.costo_transporte) || 0) : 0;
    const totalSugerido = subtotal + transporte;
    const hasTotalManual = loan
      && loan.total_manual !== undefined
      && loan.total_manual !== null
      && loan.total_manual !== ''
      && Number.isFinite(Number(loan.total_manual));
    const totalManual = hasTotalManual ? Math.max(0, Number(loan.total_manual)) : null;
    const total = totalManual !== null ? totalManual : totalSugerido;
    return {
      diasFechas,
      diasCobrados,
      subtotalDia,
      subtotal,
      transporte,
      totalSugerido,
      totalManual,
      total
    };
  }

  function classifyLoanStatus(loan, todayStr = getLocalDateStr()) {
    if (!loan || loan.devuelto === 'Sí') return 'devuelto';
    const start = loan.fecha_prestamo || todayStr;
    const end = loan.fecha_devolucion && loan.fecha_devolucion >= start ? loan.fecha_devolucion : start;
    if (end < todayStr) return 'atrasado';
    if (start > todayStr) return 'reservado';
    return 'en_prestamo';
  }

  function computeDerivedMaps(db, todayStr = getLocalDateStr()) {
    const clientMap = new Map(db.clientes.map(c => [c.id_cliente, c]));
    const itemMap = new Map(db.inventario.map(i => [i.id_articulo, i]));
    const loanMap = new Map(db.prestamos.map(p => [p.id_prestamo, p]));

    const itemLoaned = new Map();
    const itemOutNow = new Map();
    const itemReservedFuture = new Map();
    const loanDailySubtotal = new Map();
    for (const d of db.detalle_prestamos) {
      const qty = Number(d.cantidad) || 0;
      const unit = Number(d.valor_unitario_aplicado) || 0;
      loanDailySubtotal.set(d.id_prestamo, (loanDailySubtotal.get(d.id_prestamo) || 0) + qty * unit);
      const loan = loanMap.get(d.id_prestamo);
      if (loan && loan.devuelto !== 'Sí') {
        itemLoaned.set(d.id_articulo, (itemLoaned.get(d.id_articulo) || 0) + qty);
        const start = loan.fecha_prestamo || todayStr;
        if (start > todayStr) {
          itemReservedFuture.set(d.id_articulo, (itemReservedFuture.get(d.id_articulo) || 0) + qty);
        } else {
          itemOutNow.set(d.id_articulo, (itemOutNow.get(d.id_articulo) || 0) + qty);
        }
      }
    }

    const loanPricing = new Map();
    const loanSubtotal = new Map();
    const loanTotal = new Map();
    for (const p of db.prestamos) {
      const daily = loanDailySubtotal.get(p.id_prestamo) || 0;
      const pricing = getLoanPricingBreakdown(p, daily);
      loanPricing.set(p.id_prestamo, pricing);
      loanSubtotal.set(p.id_prestamo, pricing.subtotal);
      loanTotal.set(p.id_prestamo, pricing.total);
    }

    const loanPaid = new Map();
    for (const pag of db.pagos_abonos) {
      loanPaid.set(pag.id_prestamo, (loanPaid.get(pag.id_prestamo) || 0) + (Number(pag.monto) || 0));
    }

    return {
      clientMap,
      itemMap,
      loanMap,
      itemLoaned,
      itemOutNow,
      itemReservedFuture,
      loanDailySubtotal,
      loanSubtotal,
      loanTotal,
      loanPricing,
      loanPaid
    };
  }

  function getRangeAvailability(db, startStr, endStr, options = {}) {
    const todayStr = options.todayStr || getLocalDateStr();
    const excludeLoanId = options.excludeLoanId || null;
    const rangeStart = startStr || todayStr;
    const rangeEnd = endStr && endStr >= rangeStart ? endStr : rangeStart;

    const clientMap = new Map((db.clientes || []).map(c => [c.id_cliente, c]));
    const itemMap = new Map((db.inventario || []).map(i => [i.id_articulo, i]));
    const detailsByLoan = new Map();
    for (const d of (db.detalle_prestamos || [])) {
      if (!detailsByLoan.has(d.id_prestamo)) detailsByLoan.set(d.id_prestamo, []);
      detailsByLoan.get(d.id_prestamo).push(d);
    }

    const overlappingLoans = [];
    for (const p of (db.prestamos || [])) {
      if (p.devuelto === 'Sí') continue;
      if (excludeLoanId && p.id_prestamo === excludeLoanId) continue;
      const loanStart = p.fecha_prestamo || todayStr;
      const loanEnd = p.fecha_devolucion && p.fecha_devolucion >= loanStart ? p.fecha_devolucion : loanStart;
      const status = classifyLoanStatus(p, todayStr);

      let overlaps = false;
      let effStart = loanStart;
      let effEnd = loanEnd;
      if (status === 'atrasado') {
        if (rangeEnd >= todayStr) {
          overlaps = true;
          effStart = todayStr > rangeStart ? todayStr : rangeStart;
          effEnd = rangeEnd;
        } else {
          overlaps = loanStart <= rangeEnd && loanEnd >= rangeStart;
        }
      } else {
        overlaps = loanStart <= rangeEnd && loanEnd >= rangeStart;
      }

      if (!overlaps) continue;

      const lines = (detailsByLoan.get(p.id_prestamo) || []).map(d => {
        const item = itemMap.get(d.id_articulo);
        return {
          ...d,
          cantidad: Number(d.cantidad) || 0,
          categoria: item ? item.categoria : '',
          nombre_articulo: item ? item.nombre_articulo : d.id_articulo
        };
      });

      const isReturningOnStart = status !== 'atrasado' && loanEnd === rangeStart && loanEnd >= todayStr;
      overlappingLoans.push({
        loan: p,
        client: clientMap.get(p.id_cliente) || null,
        status,
        loanStart,
        loanEnd,
        effStart,
        effEnd,
        isReturningOnStart,
        lines
      });
    }

    const critDatesSet = new Set([rangeStart, rangeEnd]);
    for (const ol of overlappingLoans) {
      if (ol.effStart >= rangeStart && ol.effStart <= rangeEnd) critDatesSet.add(ol.effStart);
      if (ol.effEnd >= rangeStart && ol.effEnd <= rangeEnd) critDatesSet.add(ol.effEnd);
    }
    const critDates = Array.from(critDatesSet).sort();

    const byItem = new Map();
    const activeChairItems = (db.inventario || []).filter(i => i.categoria === 'Sillas' && i.activo !== 'No');
    const chairItems = activeChairItems.length > 0
      ? activeChairItems
      : (db.inventario || []).filter(i => i.categoria === 'Sillas');

    for (const item of (db.inventario || [])) {
      const total = Number(item.cantidad_total) || 0;
      let maxOccupied = 0;
      let maxOccupiedIfReturned = 0;
      let peakDate = rangeStart;
      let peakOutNow = 0;
      let peakReserved = 0;
      let peakOverdue = 0;

      for (const d of critDates) {
        let occ = 0;
        let occIfRet = 0;
        let outNow = 0;
        let reserved = 0;
        let overdue = 0;

        for (const ol of overlappingLoans) {
          if (ol.effStart > d || ol.effEnd < d) continue;
          const qty = ol.lines
            .filter(l => l.id_articulo === item.id_articulo)
            .reduce((s, l) => s + l.cantidad, 0);
          if (qty <= 0) continue;
          occ += qty;
          if (!(ol.isReturningOnStart && d === rangeStart)) {
            occIfRet += qty;
          }
          if (ol.status === 'atrasado') overdue += qty;
          else if (ol.status === 'reservado') reserved += qty;
          else outNow += qty;
        }

        if (occ > maxOccupied || (occ === maxOccupied && d === rangeStart)) {
          maxOccupied = occ;
          peakDate = d;
          peakOutNow = outNow;
          peakReserved = reserved;
          peakOverdue = overdue;
        }
        if (occIfRet > maxOccupiedIfReturned) {
          maxOccupiedIfReturned = occIfRet;
        }
      }

      const returningOnStart = overlappingLoans
        .filter(ol => ol.isReturningOnStart)
        .reduce((s, ol) => s + ol.lines.filter(l => l.id_articulo === item.id_articulo).reduce((ls, l) => ls + l.cantidad, 0), 0);

      const loansForItem = overlappingLoans.filter(ol =>
        ol.lines.some(l => l.id_articulo === item.id_articulo && l.cantidad > 0)
      );

      byItem.set(item.id_articulo, {
        item,
        total,
        occupied: maxOccupied,
        available: Math.max(0, total - maxOccupied),
        availableIfReturned: Math.max(0, total - maxOccupiedIfReturned),
        returningOnStart,
        peakDate,
        outNow: peakOutNow,
        reserved: peakReserved,
        overdue: peakOverdue,
        loans: loansForItem
      });
    }

    const chairsTotal = chairItems.reduce((s, it) => s + (Number(it.cantidad_total) || 0), 0);
    let chairsMaxOcc = 0;
    let chairsMaxOccIfRet = 0;
    let chairsPeakDate = rangeStart;
    let chairsOutNow = 0;
    let chairsReserved = 0;
    let chairsOverdue = 0;

    for (const d of critDates) {
      let occ = 0;
      let occIfRet = 0;
      let outNow = 0;
      let reserved = 0;
      let overdue = 0;

      for (const ol of overlappingLoans) {
        if (ol.effStart > d || ol.effEnd < d) continue;
        const qty = ol.lines
          .filter(l => l.categoria === 'Sillas')
          .reduce((s, l) => s + l.cantidad, 0);
        if (qty <= 0) continue;
        occ += qty;
        if (!(ol.isReturningOnStart && d === rangeStart)) {
          occIfRet += qty;
        }
        if (ol.status === 'atrasado') overdue += qty;
        else if (ol.status === 'reservado') reserved += qty;
        else outNow += qty;
      }

      if (occ > chairsMaxOcc || (occ === chairsMaxOcc && d === rangeStart)) {
        chairsMaxOcc = occ;
        chairsPeakDate = d;
        chairsOutNow = outNow;
        chairsReserved = reserved;
        chairsOverdue = overdue;
      }
      if (occIfRet > chairsMaxOccIfRet) {
        chairsMaxOccIfRet = occIfRet;
      }
    }

    const chairsReturningOnStart = overlappingLoans
      .filter(ol => ol.isReturningOnStart)
      .reduce((s, ol) => s + ol.lines.filter(l => l.categoria === 'Sillas').reduce((ls, l) => ls + l.cantidad, 0), 0);

    const chairLoans = overlappingLoans.filter(ol =>
      ol.lines.some(l => l.categoria === 'Sillas' && l.cantidad > 0)
    );

    const sillasSummary = {
      total: chairsTotal,
      occupied: chairsMaxOcc,
      available: Math.max(0, chairsTotal - chairsMaxOcc),
      availableIfReturned: Math.max(0, chairsTotal - chairsMaxOccIfRet),
      returningOnStart: chairsReturningOnStart,
      peakDate: chairsPeakDate,
      outNow: chairsOutNow,
      reserved: chairsReserved,
      overdue: chairsOverdue,
      loans: chairLoans
    };

    return {
      rangeStart,
      rangeEnd,
      todayStr,
      byItem,
      sillasSummary,
      overlappingLoans
    };
  }

  async function buildExcelWorkbook(ExcelJS, db) {
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Mi Alquiler';
    wb.created = new Date();
    wb.modified = new Date();
    wb.calcProperties.fullCalcOnLoad = true;

    const { clientMap, itemMap, loanMap, itemLoaned, loanTotal, loanPricing, loanPaid } = computeDerivedMaps(db);

    // 1. RESUMEN
    const wsResumen = wb.addWorksheet('Resumen', { views: [{ showGridLines: true }] });
    wsResumen.columns = [
      { width: 38 },
      { width: 22 },
      { width: 34 }
    ];
    wsResumen.mergeCells('A1:C1');
    const titleCell = wsResumen.getCell('A1');
    titleCell.value = `${db.configuracion?.nombre_negocio || 'Mi Alquiler'} — Base de Datos Relacional`;
    titleCell.font = { name: 'Calibri', size: 16, bold: true, color: { argb: 'FFFFFFFF' } };
    titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF146C43' } };
    titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
    wsResumen.getRow(1).height = 36;

    wsResumen.addRow(['Indicador del Negocio', 'Valor', 'Descripción']);
    styleHeaderRow(wsResumen.getRow(2), 'FF1E4E79');

    const totalClientes = db.clientes.length;
    const totalArticulos = db.inventario.length;
    const totalUnidades = db.inventario.reduce((s, i) => s + (Number(i.cantidad_total) || 0), 0);
    const totalPrestadas = db.inventario.reduce((s, i) => s + (itemLoaned.get(i.id_articulo) || 0), 0);
    const prestamosActivos = db.prestamos.filter(p => p.devuelto !== 'Sí').length;
    const totalFacturado = db.prestamos.reduce((s, p) => s + (loanTotal.get(p.id_prestamo) || 0), 0);
    const totalRecaudado = db.prestamos.reduce((s, p) => {
      const paid = loanPaid.has(p.id_prestamo) ? loanPaid.get(p.id_prestamo) : (Number(p.monto_pagado) || 0);
      return s + paid;
    }, 0);
    const totalPorCobrar = Math.max(0, totalFacturado - totalRecaudado);

    const kpis = [
      ['Clientes registrados', { formula: 'COUNTA(Clientes!A2:A10000)', result: totalClientes }, 'Total en hoja Clientes', false],
      ['Tipos de artículos en inventario', { formula: 'COUNTA(Inventario!A2:A1000)', result: totalArticulos }, 'Total en hoja Inventario', false],
      ['Unidades totales propias', { formula: 'SUM(Inventario!D2:D1000)', result: totalUnidades }, 'Suma de cantidad total', false],
      ['Unidades prestadas actualmente', { formula: 'SUM(Inventario!F2:F1000)', result: totalPrestadas }, 'En préstamos sin devolver', false],
      ['Unidades disponibles hoy', { formula: 'SUM(Inventario!G2:G1000)', result: totalUnidades - totalPrestadas }, 'Listas para alquilar', false],
      ['Préstamos sin devolver', { formula: 'COUNTIF(Prestamos!F2:F10000,"No")', result: prestamosActivos }, 'Alquileres activos afuera', false],
      ['Total facturado histórico', { formula: 'SUM(Prestamos!K2:K10000)', result: totalFacturado }, 'Artículos por días + transporte / ajustes', true],
      ['Total recaudado (pagos/abonos)', { formula: 'SUM(Prestamos!M2:M10000)', result: totalRecaudado }, 'Dinero recibido', true],
      ['Saldo pendiente por cobrar', { formula: 'SUM(Prestamos!N2:N10000)', result: totalPorCobrar }, 'Dinero pendiente de clientes', true]
    ];
    kpis.forEach((k, idx) => {
      const row = wsResumen.addRow([k[0], k[1], k[2]]);
      styleDataRow(row, idx + 1, k[3] ? [2] : [], [], k[3] ? [] : [2]);
    });

    // 2. CLIENTES
    const wsClientes = wb.addWorksheet('Clientes', { views: [{ state: 'frozen', ySplit: 1 }] });
    wsClientes.columns = [
      { header: 'id_cliente', key: 'id_cliente', width: 14 },
      { header: 'nombre_completo', key: 'nombre_completo', width: 28 },
      { header: 'telefono', key: 'telefono', width: 16 },
      { header: 'direccion', key: 'direccion', width: 32 },
      { header: 'tipo_vivienda', key: 'tipo_vivienda', width: 15 },
      { header: 'torre', key: 'torre', width: 14 },
      { header: 'numero_apartamento', key: 'numero_apartamento', width: 19 },
      { header: 'numero_casa', key: 'numero_casa', width: 15 },
      { header: 'notas', key: 'notas', width: 28 },
      { header: 'fecha_registro', key: 'fecha_registro', width: 15 },
      { header: 'activo', key: 'activo', width: 10 },
      { header: 'total_prestamos', key: 'total_prestamos', width: 16 },
      { header: 'saldo_pendiente_total', key: 'saldo_pendiente_total', width: 21 }
    ];
    styleHeaderRow(wsClientes.getRow(1));
    db.clientes.forEach((c, idx) => {
      const rNum = idx + 2;
      const cLoans = db.prestamos.filter(p => p.id_cliente === c.id_cliente);
      const cBalance = cLoans.reduce((s, p) => {
        const tot = loanTotal.get(p.id_prestamo) || 0;
        const paid = loanPaid.has(p.id_prestamo) ? loanPaid.get(p.id_prestamo) : (Number(p.monto_pagado) || 0);
        return s + Math.max(0, tot - paid);
      }, 0);
      const row = wsClientes.addRow([
        c.id_cliente,
        c.nombre_completo,
        c.telefono,
        c.direccion,
        c.tipo_vivienda,
        c.tipo_vivienda === 'Unidad' ? (c.torre || '') : '',
        c.tipo_vivienda === 'Unidad' ? (c.numero_apartamento || '') : '',
        c.tipo_vivienda === 'Casa' ? (c.numero_casa || '') : '',
        c.notas || '',
        c.fecha_registro || '',
        c.activo || 'Sí',
        { formula: `COUNTIF(Prestamos!B:B,A${rNum})`, result: cLoans.length },
        { formula: `SUMIF(Prestamos!B:B,A${rNum},Prestamos!N:N)`, result: cBalance }
      ]);
      styleDataRow(row, idx + 1, [13], [1, 5, 10, 11], [12]);
    });

    // 3. INVENTARIO
    const wsInv = wb.addWorksheet('Inventario', { views: [{ state: 'frozen', ySplit: 1 }] });
    wsInv.columns = [
      { header: 'id_articulo', key: 'id_articulo', width: 14 },
      { header: 'nombre_articulo', key: 'nombre_articulo', width: 24 },
      { header: 'categoria', key: 'categoria', width: 16 },
      { header: 'cantidad_total', key: 'cantidad_total', width: 16 },
      { header: 'valor_unitario', key: 'valor_unitario', width: 16 },
      { header: 'unidades_prestadas', key: 'unidades_prestadas', width: 19 },
      { header: 'unidades_disponibles', key: 'unidades_disponibles', width: 20 },
      { header: 'activo', key: 'activo', width: 10 },
      { header: 'ultima_actualizacion', key: 'ultima_actualizacion', width: 20 },
      { header: 'notas', key: 'notas', width: 28 }
    ];
    styleHeaderRow(wsInv.getRow(1));
    db.inventario.forEach((item, idx) => {
      const rNum = idx + 2;
      const loaned = itemLoaned.get(item.id_articulo) || 0;
      const total = Number(item.cantidad_total) || 0;
      const row = wsInv.addRow([
        item.id_articulo,
        item.nombre_articulo,
        item.categoria,
        total,
        Number(item.valor_unitario) || 0,
        { formula: `SUMIFS(Detalle_Prestamos!E:E,Detalle_Prestamos!C:C,A${rNum},Detalle_Prestamos!H:H,"No")`, result: loaned },
        { formula: `D${rNum}-F${rNum}`, result: total - loaned },
        item.activo || 'Sí',
        item.ultima_actualizacion || '',
        item.notas || ''
      ]);
      styleDataRow(row, idx + 1, [5], [1, 8, 9], [4, 6, 7]);
    });

    // 4. PRESTAMOS
    const wsPrestamos = wb.addWorksheet('Prestamos', { views: [{ state: 'frozen', ySplit: 1 }] });
    wsPrestamos.columns = [
      { header: 'id_prestamo', key: 'id_prestamo', width: 14 },
      { header: 'id_cliente', key: 'id_cliente', width: 14 },
      { header: 'nombre_cliente', key: 'nombre_cliente', width: 26 },
      { header: 'fecha_prestamo', key: 'fecha_prestamo', width: 15 },
      { header: 'fecha_devolucion', key: 'fecha_devolucion', width: 16 },
      { header: 'devuelto', key: 'devuelto', width: 11 },
      { header: 'fecha_devolucion_real', key: 'fecha_devolucion_real', width: 20 },
      { header: 'tuvo_transporte', key: 'tuvo_transporte', width: 16 },
      { header: 'costo_transporte', key: 'costo_transporte', width: 17 },
      { header: 'subtotal_articulos', key: 'subtotal_articulos', width: 18 },
      { header: 'total_alquiler', key: 'total_alquiler', width: 16 },
      { header: 'estado_pago', key: 'estado_pago', width: 14 },
      { header: 'monto_pagado', key: 'monto_pagado', width: 16 },
      { header: 'saldo_pendiente', key: 'saldo_pendiente', width: 16 },
      { header: 'observaciones', key: 'observaciones', width: 30 },
      { header: 'dias_fechas', key: 'dias_fechas', width: 13 },
      { header: 'dias_cobrados', key: 'dias_cobrados', width: 14 },
      { header: 'subtotal_por_dia', key: 'subtotal_por_dia', width: 17 },
      { header: 'total_manual', key: 'total_manual', width: 16 }
    ];
    styleHeaderRow(wsPrestamos.getRow(1));
    db.prestamos.forEach((p, idx) => {
      const rNum = idx + 2;
      const client = clientMap.get(p.id_cliente);
      const pricing = loanPricing.get(p.id_prestamo) || getLoanPricingBreakdown(p, 0);
      const paid = loanPaid.has(p.id_prestamo) ? loanPaid.get(p.id_prestamo) : (Number(p.monto_pagado) || 0);
      const bal = Math.max(0, pricing.total - paid);
      const hasPaymentsRows = db.pagos_abonos.some(pa => pa.id_prestamo === p.id_prestamo);
      const row = wsPrestamos.addRow([
        p.id_prestamo,
        p.id_cliente,
        { formula: `IFERROR(INDEX(Clientes!B:B,MATCH(B${rNum},Clientes!A:A,0)),"")`, result: client ? client.nombre_completo : '' },
        p.fecha_prestamo,
        p.fecha_devolucion,
        p.devuelto || 'No',
        p.fecha_devolucion_real || '',
        p.tuvo_transporte || 'No',
        pricing.transporte,
        { formula: `R${rNum}*Q${rNum}`, result: pricing.subtotal },
        { formula: `IF(ISNUMBER(S${rNum}),S${rNum},J${rNum}+I${rNum})`, result: pricing.total },
        p.estado_pago || (bal === 0 && (pricing.total > 0 || p.estado_pago === 'Pagado') ? 'Pagado' : (paid > 0 ? 'Abonado' : 'Pendiente')),
        hasPaymentsRows ? { formula: `SUMIF(Pagos_Abonos!B:B,A${rNum},Pagos_Abonos!E:E)`, result: paid } : paid,
        { formula: `MAX(0,K${rNum}-M${rNum})`, result: bal },
        p.observaciones || '',
        pricing.diasFechas,
        pricing.diasCobrados,
        { formula: `SUMIF(Detalle_Prestamos!B:B,A${rNum},Detalle_Prestamos!G:G)`, result: pricing.subtotalDia },
        pricing.totalManual !== null ? pricing.totalManual : null
      ]);
      styleDataRow(row, idx + 1, [9, 10, 11, 13, 14, 18, 19], [1, 2, 4, 5, 6, 7, 8, 12], [16, 17]);
    });

    // 5. DETALLE_PRESTAMOS
    const wsDet = wb.addWorksheet('Detalle_Prestamos', { views: [{ state: 'frozen', ySplit: 1 }] });
    wsDet.columns = [
      { header: 'id_detalle', key: 'id_detalle', width: 14 },
      { header: 'id_prestamo', key: 'id_prestamo', width: 14 },
      { header: 'id_articulo', key: 'id_articulo', width: 14 },
      { header: 'nombre_articulo', key: 'nombre_articulo', width: 24 },
      { header: 'cantidad', key: 'cantidad', width: 12 },
      { header: 'valor_unitario_aplicado', key: 'valor_unitario_aplicado', width: 22 },
      { header: 'subtotal', key: 'subtotal', width: 16 },
      { header: 'prestamo_devuelto', key: 'prestamo_devuelto', width: 18 }
    ];
    styleHeaderRow(wsDet.getRow(1));
    db.detalle_prestamos.forEach((d, idx) => {
      const rNum = idx + 2;
      const item = itemMap.get(d.id_articulo);
      const loan = loanMap.get(d.id_prestamo);
      const qty = Number(d.cantidad) || 0;
      const unit = Number(d.valor_unitario_aplicado) || 0;
      const row = wsDet.addRow([
        d.id_detalle,
        d.id_prestamo,
        d.id_articulo,
        { formula: `IFERROR(INDEX(Inventario!B:B,MATCH(C${rNum},Inventario!A:A,0)),"")`, result: item ? item.nombre_articulo : '' },
        qty,
        unit,
        { formula: `E${rNum}*F${rNum}`, result: qty * unit },
        { formula: `IFERROR(INDEX(Prestamos!F:F,MATCH(B${rNum},Prestamos!A:A,0)),"No")`, result: loan ? loan.devuelto : 'No' }
      ]);
      styleDataRow(row, idx + 1, [6, 7], [1, 2, 3, 8], [5]);
    });

    // 6. PAGOS_ABONOS
    const wsPagos = wb.addWorksheet('Pagos_Abonos', { views: [{ state: 'frozen', ySplit: 1 }] });
    wsPagos.columns = [
      { header: 'id_pago', key: 'id_pago', width: 14 },
      { header: 'id_prestamo', key: 'id_prestamo', width: 14 },
      { header: 'id_cliente', key: 'id_cliente', width: 14 },
      { header: 'fecha_pago', key: 'fecha_pago', width: 15 },
      { header: 'monto', key: 'monto', width: 16 },
      { header: 'tipo_pago', key: 'tipo_pago', width: 16 },
      { header: 'metodo_pago', key: 'metodo_pago', width: 24 },
      { header: 'nota', key: 'nota', width: 30 }
    ];
    styleHeaderRow(wsPagos.getRow(1));
    db.pagos_abonos.forEach((pag, idx) => {
      const row = wsPagos.addRow([
        pag.id_pago,
        pag.id_prestamo,
        pag.id_cliente,
        pag.fecha_pago,
        Number(pag.monto) || 0,
        pag.tipo_pago || 'Abono',
        pag.metodo_pago || 'Efectivo',
        pag.nota || ''
      ]);
      styleDataRow(row, idx + 1, [5], [1, 2, 3, 4, 6], []);
    });

    // 7. MOVIMIENTOS_INVENTARIO
    const wsMov = wb.addWorksheet('Movimientos_Inventario', { views: [{ state: 'frozen', ySplit: 1 }] });
    wsMov.columns = [
      { header: 'id_movimiento', key: 'id_movimiento', width: 15 },
      { header: 'id_articulo', key: 'id_articulo', width: 14 },
      { header: 'fecha', key: 'fecha', width: 15 },
      { header: 'tipo_movimiento', key: 'tipo_movimiento', width: 20 },
      { header: 'cantidad_anterior', key: 'cantidad_anterior', width: 18 },
      { header: 'cantidad_nueva', key: 'cantidad_nueva', width: 16 },
      { header: 'precio_anterior', key: 'precio_anterior', width: 16 },
      { header: 'precio_nuevo', key: 'precio_nuevo', width: 16 },
      { header: 'motivo', key: 'motivo', width: 32 }
    ];
    styleHeaderRow(wsMov.getRow(1));
    db.movimientos_inventario.forEach((m, idx) => {
      const row = wsMov.addRow([
        m.id_movimiento,
        m.id_articulo,
        m.fecha,
        m.tipo_movimiento,
        Number(m.cantidad_anterior) || 0,
        Number(m.cantidad_nueva) || 0,
        Number(m.precio_anterior) || 0,
        Number(m.precio_nuevo) || 0,
        m.motivo || ''
      ]);
      styleDataRow(row, idx + 1, [7, 8], [1, 2, 3], [5, 6]);
    });

    // 8. CONFIGURACION
    const wsConf = wb.addWorksheet('Configuracion', { views: [{ state: 'frozen', ySplit: 1 }] });
    wsConf.columns = [
      { header: 'clave', key: 'clave', width: 26 },
      { header: 'valor', key: 'valor', width: 36 }
    ];
    styleHeaderRow(wsConf.getRow(1));
    const cfg = db.configuracion || {};
    Object.entries(cfg).forEach(([k, v], idx) => {
      const row = wsConf.addRow([k, String(v ?? '')]);
      styleDataRow(row, idx + 1);
    });

    return wb;
  }

  function extractCellPrimitive(cellVal) {
    if (cellVal === null || cellVal === undefined) return '';
    if (cellVal instanceof Date) return cellVal.toISOString().slice(0, 10);
    if (typeof cellVal === 'object') {
      if ('result' in cellVal && cellVal.result !== undefined) return extractCellPrimitive(cellVal.result);
      if ('text' in cellVal) return String(cellVal.text);
      if ('richText' in cellVal && Array.isArray(cellVal.richText)) {
        return cellVal.richText.map(r => r.text).join('');
      }
      return '';
    }
    return cellVal;
  }

  function sheetToObjects(ws) {
    if (!ws || ws.rowCount < 2) return [];
    const headers = [];
    const headerRow = ws.getRow(1);
    headerRow.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      headers[colNumber] = String(extractCellPrimitive(cell.value)).trim();
    });
    const rows = [];
    for (let r = 2; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const obj = {};
      let hasData = false;
      headers.forEach((h, colNumber) => {
        if (!h) return;
        const val = extractCellPrimitive(row.getCell(colNumber).value);
        if (val !== '' && val !== null && val !== undefined) hasData = true;
        obj[h] = val;
      });
      if (hasData) rows.push(obj);
    }
    return rows;
  }

  async function parseExcelBuffer(ExcelJS, arrayBuffer) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(arrayBuffer);

    const getWs = (name) => wb.worksheets.find(w => w.name.toLowerCase() === name.toLowerCase());

    const wsClientes = getWs('Clientes');
    const wsInventario = getWs('Inventario');
    const wsPrestamos = getWs('Prestamos');
    const wsDetalle = getWs('Detalle_Prestamos');

    if (!wsInventario || !wsClientes || !wsPrestamos || !wsDetalle) {
      throw new Error('El archivo Excel no tiene las hojas esperadas (Clientes, Inventario, Prestamos, Detalle_Prestamos).');
    }

    const clientes = sheetToObjects(wsClientes).filter(r => r.id_cliente || r.nombre_completo).map((r, i) => ({
      id_cliente: String(r.id_cliente || `CLI-${String(i + 1).padStart(3, '0')}`),
      nombre_completo: String(r.nombre_completo || ''),
      telefono: String(r.telefono || ''),
      direccion: String(r.direccion || ''),
      tipo_vivienda: String(r.tipo_vivienda || 'Casa') === 'Unidad' ? 'Unidad' : 'Casa',
      torre: String(r.torre || ''),
      numero_apartamento: String(r.numero_apartamento || ''),
      numero_casa: String(r.numero_casa || ''),
      notas: String(r.notas || ''),
      fecha_registro: String(r.fecha_registro || getLocalDateStr()),
      activo: String(r.activo || 'Sí')
    }));

    const inventario = sheetToObjects(wsInventario).filter(r => r.id_articulo || r.nombre_articulo).map((r, i) => ({
      id_articulo: String(r.id_articulo || `ART-${String(i + 1).padStart(3, '0')}`),
      nombre_articulo: String(r.nombre_articulo || ''),
      categoria: String(r.categoria || 'Otros'),
      cantidad_total: Number(r.cantidad_total) || 0,
      valor_unitario: Number(r.valor_unitario) || 0,
      activo: String(r.activo || 'Sí'),
      ultima_actualizacion: String(r.ultima_actualizacion || getLocalDateStr()),
      notas: String(r.notas || '')
    }));

    const detalle_prestamos = sheetToObjects(wsDetalle).filter(r => r.id_prestamo && r.id_articulo).map((r, i) => ({
      id_detalle: String(r.id_detalle || `DET-${String(i + 1).padStart(3, '0')}`),
      id_prestamo: String(r.id_prestamo),
      id_articulo: String(r.id_articulo),
      cantidad: Number(r.cantidad) || 0,
      valor_unitario_aplicado: Number(r.valor_unitario_aplicado) || 0
    }));

    const wsPagos = getWs('Pagos_Abonos');
    const pagos_abonos = wsPagos
      ? sheetToObjects(wsPagos).filter(r => r.id_prestamo).map((r, i) => ({
          id_pago: String(r.id_pago || `PAG-${String(i + 1).padStart(3, '0')}`),
          id_prestamo: String(r.id_prestamo),
          id_cliente: String(r.id_cliente || ''),
          fecha_pago: String(r.fecha_pago || getLocalDateStr()),
          monto: Number(r.monto) || 0,
          tipo_pago: String(r.tipo_pago || 'Abono'),
          metodo_pago: String(r.metodo_pago || 'Efectivo'),
          nota: String(r.nota || '')
        }))
      : [];

    const prestamos = sheetToObjects(wsPrestamos).filter(r => r.id_prestamo).map((r, i) => {
      const fechaPrestamo = String(r.fecha_prestamo || getLocalDateStr());
      const fechaDevolucion = String(r.fecha_devolucion || '');
      const rawDiasFechas = Number(r.dias_fechas);
      const rawDiasCobrados = r.dias_cobrados !== '' && r.dias_cobrados !== undefined && r.dias_cobrados !== null
        ? Number(r.dias_cobrados)
        : NaN;
      const rawTotalManual = r.total_manual !== '' && r.total_manual !== undefined && r.total_manual !== null
        ? Number(r.total_manual)
        : NaN;
      return {
        id_prestamo: String(r.id_prestamo || `PRE-${String(i + 1).padStart(3, '0')}`),
        id_cliente: String(r.id_cliente || ''),
        fecha_prestamo: fechaPrestamo,
        fecha_devolucion: fechaDevolucion,
        dias_fechas: Number.isFinite(rawDiasFechas) && rawDiasFechas > 0
          ? Math.round(rawDiasFechas)
          : countCalendarDaysInclusive(fechaPrestamo, fechaDevolucion),
        dias_cobrados: Number.isFinite(rawDiasCobrados) && rawDiasCobrados > 0
          ? Math.round(rawDiasCobrados)
          : 1,
        devuelto: String(r.devuelto || 'No') === 'Sí' ? 'Sí' : 'No',
        fecha_devolucion_real: String(r.fecha_devolucion_real || ''),
        tuvo_transporte: String(r.tuvo_transporte || 'No') === 'Sí' ? 'Sí' : 'No',
        costo_transporte: Number(r.costo_transporte) || 0,
        total_manual: Number.isFinite(rawTotalManual) ? Math.max(0, rawTotalManual) : null,
        estado_pago: String(r.estado_pago || 'Pendiente'),
        monto_pagado: Number(r.monto_pagado) || 0,
        observaciones: String(r.observaciones || '')
      };
    });

    // Reconcile if Prestamos has monto_pagado without Pagos_Abonos rows
    for (const p of prestamos) {
      const hasPago = pagos_abonos.some(pa => pa.id_prestamo === p.id_prestamo);
      if (!hasPago && p.monto_pagado > 0) {
        pagos_abonos.push({
          id_pago: `PAG-${String(pagos_abonos.length + 1).padStart(3, '0')}`,
          id_prestamo: p.id_prestamo,
          id_cliente: p.id_cliente,
          fecha_pago: p.fecha_prestamo,
          monto: p.monto_pagado,
          tipo_pago: p.estado_pago === 'Pagado' ? 'Pago completo' : 'Abono',
          metodo_pago: 'Efectivo',
          nota: 'Importado desde Excel'
        });
      }
    }

    const wsMov = getWs('Movimientos_Inventario');
    const movimientos_inventario = wsMov
      ? sheetToObjects(wsMov).filter(r => r.id_articulo).map((r, i) => ({
          id_movimiento: String(r.id_movimiento || `MOV-${String(i + 1).padStart(3, '0')}`),
          id_articulo: String(r.id_articulo),
          fecha: String(r.fecha || getLocalDateStr()),
          tipo_movimiento: String(r.tipo_movimiento || 'Ajuste'),
          cantidad_anterior: Number(r.cantidad_anterior) || 0,
          cantidad_nueva: Number(r.cantidad_nueva) || 0,
          precio_anterior: Number(r.precio_anterior) || 0,
          precio_nuevo: Number(r.precio_nuevo) || 0,
          motivo: String(r.motivo || '')
        }))
      : [];

    const wsConf = getWs('Configuracion');
    const configuracion = {
      nombre_negocio: 'Mi Alquiler',
      moneda: 'COP',
      tamano_letra: 'normal',
      ultimo_respaldo_excel: getLocalDateStr(),
      version_esquema: '1.0'
    };
    if (wsConf) {
      sheetToObjects(wsConf).forEach(r => {
        if (r.clave) configuracion[String(r.clave)] = String(r.valor ?? '');
      });
    }

    return {
      configuracion,
      clientes,
      inventario,
      prestamos,
      detalle_prestamos,
      pagos_abonos,
      movimientos_inventario
    };
  }

  globalScope.MiAlquilerExcel = {
    getLocalDateStr,
    countCalendarDaysInclusive,
    getLoanPricingBreakdown,
    classifyLoanStatus,
    getRangeAvailability,
    getInitialDatabase,
    buildExcelWorkbook,
    parseExcelBuffer,
    computeDerivedMaps
  };
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = globalScope.MiAlquilerExcel;
  }
})(typeof window !== 'undefined' ? window : globalThis);
