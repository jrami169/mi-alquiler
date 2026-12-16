(function () {
  const STORAGE_KEY = 'mi_alquiler_db_v1';
  const {
    getLocalDateStr,
    countCalendarDaysInclusive,
    getLoanPricingBreakdown,
    classifyLoanStatus,
    getRangeAvailability,
    getInitialDatabase,
    computeDerivedMaps
  } = window.MiAlquilerExcel;
  const { normalizeDb, recordDeletion, createSyncManager } = window.MiAlquilerSync;

  let serverSyncAvailable = false;
  let idSeq = 0;
  let db = null;

  const syncManager = createSyncManager({
    storage: window.localStorage,
    fetchImpl: window.fetch.bind(window),
    getInitialDatabase,
    getLocalDb: () => db,
    applySyncedDb: (nextDb) => {
      db = normalizeDb(nextDb, getInitialDatabase);
      try {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(db));
      } catch (_) {}
      const shell = document.getElementById('app-shell');
      if (shell && !shell.classList.contains('hidden') && document.getElementById('app-view')) {
        renderAll();
      }
    },
    onActivatedToast: (msg, type) => showToast(msg, type),
    onAuthRequired: () => {
      try {
        localStorage.removeItem(STORAGE_KEY);
      } catch (_) {}
      db = normalizeDb(getInitialDatabase(), getInitialDatabase);
      showAuthGate('Tu sesión venció o fue desactivada. Ingresa nuevamente.');
    },
    onBackendUserSync: (user) => {
      updateTopbarUser(user);
    }
  });

  function updateTopbarUser(user) {
    const wrap = document.getElementById('topbar-user-actions');
    const nameEl = document.getElementById('logout-user-name');
    if (!wrap || !nameEl) return;
    if (user && user.nombre) {
      nameEl.textContent = user.nombre;
      wrap.classList.remove('hidden');
    } else {
      nameEl.textContent = '';
      wrap.classList.add('hidden');
    }
  }

  function showAuthGate(errorMsg = '') {
    closeModal();
    const shell = document.getElementById('app-shell');
    const gate = document.getElementById('auth-gate');
    const errEl = document.getElementById('auth-error');
    const cedulaInput = document.getElementById('auth-cedula');
    const submitBtn = document.getElementById('auth-submit');

    updateTopbarUser(null);
    if (shell) shell.classList.add('hidden');
    if (gate) gate.classList.remove('hidden');
    if (submitBtn) {
      submitBtn.disabled = false;
      submitBtn.textContent = 'Ingresar';
    }
    if (errEl) {
      if (errorMsg) {
        errEl.textContent = errorMsg;
        errEl.classList.remove('hidden');
      } else {
        errEl.textContent = '';
        errEl.classList.add('hidden');
      }
    }
    if (cedulaInput) {
      setTimeout(() => cedulaInput.focus(), 40);
    }
  }

  function unlockAppShell(user = null) {
    const gate = document.getElementById('auth-gate');
    const shell = document.getElementById('app-shell');
    if (gate) gate.classList.add('hidden');
    if (shell) shell.classList.remove('hidden');
    updateTopbarUser(user);
    renderAll();
  }

  db = loadDatabase();

  const uiState = {
    activeTab: 'inicio',
    loanFilter: 'todos',
    loanSearch: '',
    agendaStart: getLocalDateStr(),
    agendaEnd: getLocalDateStr(),
    clientFilter: 'todos',
    clientSearch: '',
    invSearch: '',
    invOnlyAvail: false
  };

  // ---------- SF-Symbols-Style Crisp Vector Icons ----------
  const SVG_PATHS = {
    home: '<path d="M3 10.5 12 3l9 7.5"/><path d="M5 9.5V19a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V9.5"/><path d="M9.5 21v-6h5v6"/>',
    clipboard: '<rect x="5" y="4" width="14" height="17" rx="2.5"/><path d="M9 4.5h6"/><path d="M9 10h6"/><path d="M9 14h6"/><path d="M9 18h4"/>',
    users: '<circle cx="9" cy="8" r="3.5"/><path d="M2.5 19.5c0-3 2.9-5 6.5-5s6.5 2 6.5 5"/><circle cx="17" cy="9" r="2.5"/><path d="M16.5 14.5c2.6.3 4.8 1.9 4.8 4.5"/>',
    chair: '<path d="M7 4v9h10V4"/><path d="M5 13h14"/><path d="M6 13v7"/><path d="M18 13v7"/><path d="M7 8.5h10"/>',
    plus: '<path d="M12 5v14"/><path d="M5 12h14"/>',
    search: '<circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/>',
    phone: '<path d="M5 4h4l2 5-2.5 1.5a11 11 0 0 0 5 5L15 13l5 2v4a2 2 0 0 1-2 2A16 16 0 0 1 3 6a2 2 0 0 1 2-2Z"/>',
    pin: '<path d="M12 21s-6.5-5.8-6.5-11a6.5 6.5 0 1 1 13 0c0 5.2-6.5 11-6.5 11Z"/><circle cx="12" cy="10" r="2.2"/>',
    truck: '<path d="M1 4h13v11H1z"/><path d="M14 8h4l3 3.5V15h-7z"/><circle cx="5.5" cy="17.5" r="2"/><circle cx="17.5" cy="17.5" r="2"/>',
    check: '<path d="m5 12.5 4.5 4.5L19 7.5"/>',
    checkCircle: '<circle cx="12" cy="12" r="9"/><path d="m8.5 12.5 2.5 2.5 4.5-5"/>',
    edit: '<path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/>',
    trash: '<path d="M4 7h16"/><path d="M10 11v6"/><path d="M14 11v6"/><path d="M6 7l1 12a2 2 0 0 0 2 2h6a2 2 0 0 0 2-2l1-12"/><path d="M9 7V4h6v3"/>',
    chat: '<path d="M21 11.5a8.5 8.5 0 0 1-12.4 7.6L3 21l1.9-5.4A8.5 8.5 0 1 1 21 11.5Z"/>',
    building: '<rect x="4" y="3" width="16" height="18" rx="2"/><path d="M9 7h1"/><path d="M14 7h1"/><path d="M9 11h1"/><path d="M14 11h1"/><path d="M9 15h1"/><path d="M14 15h1"/><path d="M10 21v-3h4v3"/>',
    house: '<path d="M3 10.5 12 3l9 7.5"/><path d="M5 10v10h14V10"/><path d="M10 20v-5h4v5"/>',
    clock: '<circle cx="12" cy="12" r="9"/><path d="M12 7.5V12l3 2"/>',
    wallet: '<rect x="2.5" y="5.5" width="19" height="13" rx="2.5"/><path d="M16 12h5.5"/><circle cx="16.5" cy="12" r="1"/>',
    box: '<path d="M12 3 3.5 7.5v9L12 21l8.5-4.5v-9L12 3Z"/><path d="M3.5 7.5 12 12l8.5-4.5"/><path d="M12 12v9"/>',
    eye: '<path d="M2 12s3.5-6.5 10-6.5S22 12 22 12s-3.5 6.5-10 6.5S2 12 2 12Z"/><circle cx="12" cy="12" r="2.5"/>',
    calendar: '<rect x="3" y="4.5" width="18" height="16.5" rx="2.5"/><path d="M8 2.5v4"/><path d="M16 2.5v4"/><path d="M3 9.5h18"/>',
    alert: '<circle cx="12" cy="12" r="9"/><path d="M12 8v5"/><circle cx="12" cy="16.5" r="0.6" fill="currentColor"/>',
    history: '<path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3.5V8h4.5"/><path d="M12 7.5V12l3 2"/>',
    userPlus: '<circle cx="9.5" cy="8" r="3.5"/><path d="M3 19.5c0-3 2.9-5 6.5-5 1.3 0 2.5.3 3.5.7"/><path d="M18 14v6"/><path d="M15 17h6"/>'
  };

  function icon(name, sizeClass = '') {
    const paths = SVG_PATHS[name] || '';
    return `<svg class="icon ${sizeClass}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${paths}</svg>`;
  }

  // ---------- Persistence ----------
  function loadDatabase() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.inventario) && Array.isArray(parsed.clientes)) {
          return normalizeDb(parsed, getInitialDatabase);
        }
      }
    } catch (e) {
      console.warn('Error leyendo localStorage:', e);
    }
    return normalizeDb(getInitialDatabase(), getInitialDatabase);
  }

  function saveDatabase(nextDb = db, skipRemoteSync = false) {
    db = normalizeDb(nextDb, getInitialDatabase);
    db.updated_at = new Date().toISOString();
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(db));
    } catch (e) {
      showToast('No se pudo guardar en este navegador: ' + e.message, 'error');
    }
    if (!skipRemoteSync) {
      syncManager.schedulePush();
    }
    if (serverSyncAvailable) {
      syncToLocalServer();
    }
  }

  async function checkLocalServer() {
    if (!window.__MI_ALQUILER_SERVER__ || !window.location.protocol.startsWith('http')) return;
    try {
      const res = await fetch('/api/health', { cache: 'no-store' });
      if (res.ok) {
        const data = await res.json();
        if (data && data.app === 'mi-alquiler') {
          serverSyncAvailable = true;
          const dbRes = await fetch('/api/db', { cache: 'no-store' });
          if (dbRes.ok) {
            const serverDb = await dbRes.json();
            if (serverDb && Array.isArray(serverDb.inventario)) {
              db = normalizeDb(serverDb, getInitialDatabase);
              localStorage.setItem(STORAGE_KEY, JSON.stringify(db));
              renderAll();
            }
          }
        }
      }
    } catch (_) {
      serverSyncAvailable = false;
    }
  }

  async function syncToLocalServer() {
    if (!serverSyncAvailable) return;
    try {
      await fetch('/api/db', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ db })
      });
    } catch (_) {
      // silent background sync
    }
  }

  // ---------- Helpers ----------
  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function formatCOP(val) {
    const num = Math.round(Number(val) || 0);
    const absStr = Math.abs(num).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
    return (num < 0 ? '-$ ' : '$ ') + absStr;
  }

  function formatDateEs(dateStr) {
    if (!dateStr) return 'Sin fecha';
    const parts = String(dateStr).split('-');
    if (parts.length !== 3) return dateStr;
    const months = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
    const y = Number(parts[0]);
    const m = Number(parts[1]);
    const d = Number(parts[2]);
    if (!y || !m || !d || m < 1 || m > 12) return dateStr;
    return `${d} ${months[m - 1]} ${y}`;
  }

  function addDaysStr(dateStr, days) {
    const parts = dateStr.split('-').map(Number);
    const dt = new Date(parts[0], parts[1] - 1, parts[2] + days);
    return getLocalDateStr(dt);
  }

  function getGreeting() {
    const h = new Date().getHours();
    if (h < 12) return 'Buenos días';
    if (h < 18) return 'Buenas tardes';
    return 'Buenas noches';
  }

  function getTodayFullEs() {
    const days = ['Domingo', 'Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado'];
    const months = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
    const now = new Date();
    return `${days[now.getDay()]}, ${now.getDate()} de ${months[now.getMonth()]} de ${now.getFullYear()}`;
  }

  function formatDayShortEs(dateStr, todayStr = getLocalDateStr()) {
    const parts = String(dateStr || '').split('-').map(Number);
    if (parts.length !== 3 || !parts[0] || !parts[1] || !parts[2]) return dateStr;
    const dt = new Date(parts[0], parts[1] - 1, parts[2]);
    const dayNames = ['Dom', 'Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb'];
    const months = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
    const base = `${dayNames[dt.getDay()]} ${parts[2]} ${months[parts[1] - 1]}`;
    if (dateStr === todayStr) return `Hoy · ${base}`;
    if (dateStr === addDaysStr(todayStr, 1)) return `Mañana · ${base}`;
    return base;
  }

  function getUpcomingWeekend(todayStr = getLocalDateStr()) {
    const parts = String(todayStr || '').split('-').map(Number);
    const dt = new Date(parts[0], parts[1] - 1, parts[2]);
    const dow = dt.getDay(); // 0 = Sun, 6 = Sat
    if (dow === 0) return { start: todayStr, end: todayStr };
    if (dow === 6) return { start: todayStr, end: addDaysStr(todayStr, 1) };
    const daysToSat = 6 - dow;
    const sat = addDaysStr(todayStr, daysToSat);
    return { start: sat, end: addDaysStr(sat, 1) };
  }

  function nextId(prefix) {
    idSeq = (idSeq + 1) % 100;
    const ts = Date.now().toString(36).slice(-4).toUpperCase();
    const seq = String(idSeq).padStart(2, '0');
    const rnd = Math.floor(10 + Math.random() * 89);
    return `${prefix}-${ts}${seq}${rnd}`;
  }

  function formatAddressPrefix(prefix, val, altPrefixes = []) {
    const clean = String(val || '').trim();
    if (!clean) return '';
    const lower = clean.toLowerCase();
    if ([prefix, ...altPrefixes].some(p => lower.startsWith(p.toLowerCase()))) {
      return clean;
    }
    return `${prefix} ${clean}`;
  }

  function formatAddressFull(client) {
    if (!client) return 'Dirección no registrada';
    const dir = client.direccion || '';
    if (client.tipo_vivienda === 'Unidad') {
      const parts = [];
      if (dir) parts.push(dir);
      const sub = [
        formatAddressPrefix('Torre', client.torre, ['Bloque', 'Interior', 'Int']),
        formatAddressPrefix('Apto', client.numero_apartamento, ['Apartamento', 'Ap'])
      ]
        .filter(Boolean)
        .join(' · ');
      if (sub) parts.push(sub);
      return parts.join(' — ');
    }
    const casa = formatAddressPrefix('Casa', client.numero_casa);
    return [dir, casa].filter(Boolean).join(' — ');
  }

  function formatWhatsAppPhone(phone) {
    const digits = String(phone || '').replace(/\D/g, '');
    if (!digits) return '';
    if (digits.length === 10 && digits.startsWith('3')) return '57' + digits;
    if (digits.length === 7) return '57' + digits;
    return digits;
  }

  function getLoanComputed(loan, derived) {
    const client = derived.clientMap.get(loan.id_cliente) || null;
    const lines = db.detalle_prestamos.filter(d => d.id_prestamo === loan.id_prestamo).map(d => {
      const item = derived.itemMap.get(d.id_articulo);
      const qty = Number(d.cantidad) || 0;
      const unit = Number(d.valor_unitario_aplicado) || 0;
      return {
        ...d,
        categoria: item ? item.categoria : '',
        nombre_articulo: item ? item.nombre_articulo : d.id_articulo,
        subtotal: qty * unit
      };
    });

    const displayLines = [];
    const chairBuckets = new Map();
    for (const l of lines) {
      if (l.categoria === 'Sillas') {
        const key = String(l.valor_unitario_aplicado);
        if (!chairBuckets.has(key)) {
          const bucket = {
            id_articulo: 'GRP-SILLAS',
            nombre_articulo: 'Sillas',
            categoria: 'Sillas',
            cantidad: 0,
            valor_unitario_aplicado: l.valor_unitario_aplicado,
            subtotal: 0
          };
          chairBuckets.set(key, bucket);
          displayLines.push(bucket);
        }
        const b = chairBuckets.get(key);
        b.cantidad += l.cantidad;
        b.subtotal += l.subtotal;
      } else {
        displayLines.push(l);
      }
    }

    const subtotalDia = lines.reduce((s, l) => s + l.subtotal, 0);
    const pricing = getLoanPricingBreakdown(loan, subtotalDia);
    const { diasFechas, diasCobrados, subtotal, transporte, totalSugerido, totalManual, total } = pricing;

    const payments = db.pagos_abonos.filter(p => p.id_prestamo === loan.id_prestamo);
    const pagado = payments.length > 0
      ? payments.reduce((s, p) => s + (Number(p.monto) || 0), 0)
      : (Number(loan.monto_pagado) || 0);
    const saldo = Math.max(0, total - pagado);
    let estadoPago = 'Pendiente';
    if (total === 0 && pagado === 0) {
      estadoPago = loan.estado_pago === 'Pagado' ? 'Pagado' : 'Pendiente';
    } else if (saldo === 0 && pagado >= total) {
      estadoPago = 'Pagado';
    } else if (pagado > 0) {
      estadoPago = 'Abonado';
    }
    return {
      loan,
      client,
      lines,
      displayLines,
      diasFechas,
      diasCobrados,
      subtotalDia,
      subtotal,
      transporte,
      totalSugerido,
      totalManual,
      total,
      payments,
      pagado,
      saldo,
      estadoPago
    };
  }

  function getItemLoanedQty(itemId, excludeLoanId = null) {
    const activeLoanIds = new Set(
      db.prestamos.filter(p => p.devuelto !== 'Sí' && p.id_prestamo !== excludeLoanId).map(p => p.id_prestamo)
    );
    return db.detalle_prestamos
      .filter(d => d.id_articulo === itemId && activeLoanIds.has(d.id_prestamo))
      .reduce((s, d) => s + (Number(d.cantidad) || 0), 0);
  }

  function showToast(msg, type = 'ok') {
    const container = document.getElementById('toast-container');
    const el = document.createElement('div');
    el.className = `toast ${type}`;
    el.textContent = msg;
    container.appendChild(el);
    setTimeout(() => el.remove(), 3800);
  }

  // ---------- Modals ----------
  function openModal(title, bodyHtml, footerHtml = '', options = {}) {
    const backdrop = document.getElementById('modal-backdrop');
    const bodyEl = document.getElementById('modal-body');
    const footerEl = document.getElementById('modal-footer');
    const preserveScroll = Boolean(options && options.preserveScroll) && !backdrop.classList.contains('hidden');
    const prevBodyScroll = preserveScroll ? bodyEl.scrollTop : 0;
    const prevBackdropScroll = preserveScroll ? backdrop.scrollTop : 0;

    document.getElementById('modal-title').textContent = title;
    bodyEl.innerHTML = bodyHtml;
    footerEl.innerHTML = footerHtml;
    backdrop.classList.remove('hidden');

    if (preserveScroll) {
      bodyEl.scrollTop = prevBodyScroll;
      backdrop.scrollTop = prevBackdropScroll;
    } else {
      bodyEl.scrollTop = 0;
      backdrop.scrollTop = 0;
    }
  }

  function closeModal() {
    document.getElementById('modal-backdrop').classList.add('hidden');
    document.getElementById('modal-body').innerHTML = '';
    document.getElementById('modal-footer').innerHTML = '';
  }

  // ---------- Navigation ----------
  function renderTabs() {
    const unreturnedCount = db.prestamos.filter(p => p.devuelto !== 'Sí').length;
    document.querySelectorAll('[data-badge="prestamos"]').forEach(el => {
      el.textContent = unreturnedCount;
      el.style.display = unreturnedCount > 0 ? 'inline-flex' : 'none';
    });
    document.querySelectorAll('[data-badge="clientes"]').forEach(el => {
      el.textContent = db.clientes.length;
      el.style.display = db.clientes.length > 0 ? 'inline-flex' : 'none';
    });
    document.querySelectorAll('.nav-tab').forEach(tab => {
      const isAct = tab.dataset.tab === uiState.activeTab;
      tab.classList.toggle('active', isAct);
      tab.setAttribute('aria-current', isAct ? 'page' : 'false');
    });
  }

  function switchTab(tabName) {
    uiState.activeTab = tabName;
    renderAll();
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function renderAll() {
    renderTabs();
    const container = document.getElementById('app-view');
    if (uiState.activeTab === 'inicio') renderInicio(container);
    else if (uiState.activeTab === 'prestamos') renderPrestamos(container);
    else if (uiState.activeTab === 'agenda') renderAgenda(container);
    else if (uiState.activeTab === 'clientes') renderClientes(container);
    else if (uiState.activeTab === 'inventario') renderInventario(container);
  }

  // ---------- VIEW 1: INICIO ----------
  function renderInicio(container) {
    const today = getLocalDateStr();
    const derived = computeDerivedMaps(db, today);
    const loansInfo = db.prestamos.map(p => getLoanComputed(p, derived));

    const porCobrarLoans = loansInfo.filter(l => l.saldo > 0);
    const totalPorCobrar = porCobrarLoans.reduce((s, l) => s + l.saldo, 0);
    const outNowLoans = loansInfo.filter(l => {
      const st = classifyLoanStatus(l.loan, today);
      return st === 'en_prestamo' || st === 'atrasado';
    });
    const reservedLoans = loansInfo.filter(l => classifyLoanStatus(l.loan, today) === 'reservado');
    const unidadesAfuera = db.inventario.reduce((s, i) => s + (derived.itemOutNow.get(i.id_articulo) || 0), 0);
    const unidadesReservadas = db.inventario.reduce((s, i) => s + (derived.itemReservedFuture.get(i.id_articulo) || 0), 0);
    const totalRecaudado = loansInfo.reduce((s, l) => s + l.pagado, 0);

    const pendingLoans = loansInfo
      .filter(l => l.loan.devuelto !== 'Sí' || l.saldo > 0)
      .sort((a, b) => {
        const rank = (info) => {
          const st = classifyLoanStatus(info.loan, today);
          if (st === 'atrasado') return 0;
          if (st === 'en_prestamo') return 1;
          if (st === 'reservado') return 2;
          return 3;
        };
        const ra = rank(a);
        const rb = rank(b);
        if (ra !== rb) return ra - rb;
        if (ra === 2) {
          return String(a.loan.fecha_prestamo || '9999').localeCompare(String(b.loan.fecha_prestamo || '9999'));
        }
        return String(a.loan.fecha_devolucion || '9999').localeCompare(String(b.loan.fecha_devolucion || '9999'));
      });

    const availHtml = db.inventario.filter(i => i.activo !== 'No').map(item => {
      const total = Number(item.cantidad_total) || 0;
      const outNow = derived.itemOutNow.get(item.id_articulo) || 0;
      const reserved = derived.itemReservedFuture.get(item.id_articulo) || 0;
      const avail = Math.max(0, total - outNow);
      const pctAvail = total > 0 ? Math.round((avail / total) * 100) : 0;
      const fillClass = avail === 0 ? 'empty' : (pctAvail <= 30 ? 'low' : '');

      return `
        <div class="avail-tile">
          <div class="avail-tile-head">
            <h3 class="avail-tile-name">${escapeHtml(item.nombre_articulo)}</h3>
            <span class="avail-tile-price tabular">${formatCOP(item.valor_unitario)}</span>
          </div>
          <div class="avail-tile-nums">
            <span class="avail-big tabular ${avail === 0 ? 'zero' : ''}">${avail}</span>
            <span class="avail-sub">disponibles hoy de ${total}</span>
          </div>
          <div class="progress-track" aria-hidden="true">
            <div class="progress-fill ${fillClass}" style="width:${pctAvail}%;"></div>
          </div>
          ${reserved > 0 ? `
            <span class="badge badge-reserved" style="margin-top:4px;justify-content:center;width:100%;">
              ${icon('calendar', 'icon-sm')} Reservadas próx.: ${reserved}
            </span>
          ` : ''}
          ${(outNow > 0 || reserved > 0) ? `
            <button type="button" class="btn btn-sm ${outNow > 0 ? 'btn-warn' : 'btn-outline'}" style="width:100%;" data-action="view-item-loans" data-id="${escapeHtml(item.id_articulo)}">
              ${icon('eye', 'icon-sm')} ${outNow > 0 ? `Prestadas: ${outNow} (ver quién)` : `Ver reservas (${reserved})`}
            </button>
          ` : ''}
        </div>
      `;
    }).join('');

    container.innerHTML = `
      <div class="page-header">
        <div>
          <h1 class="page-title">${getGreeting()}</h1>
          <p class="page-subtitle">${getTodayFullEs()}</p>
        </div>
        <div class="header-cta-row">
          <button type="button" class="btn btn-lg btn-primary" id="inicio-new-loan">${icon('plus')} Nuevo Préstamo</button>
          <button type="button" class="btn btn-lg btn-secondary" id="inicio-new-client">${icon('userPlus')} Nuevo Cliente</button>
        </div>
      </div>

      <section class="kpi-grid" aria-label="Resumen del negocio">
        <button type="button" class="kpi-card clickable" id="kpi-por-cobrar">
          <div class="kpi-top">
            <p class="kpi-label">Por Cobrar</p>
            <span class="kpi-icon-chip amber">${icon('wallet')}</span>
          </div>
          <p class="kpi-value tabular ${totalPorCobrar > 0 ? 'money-due' : 'money-ok'}">${formatCOP(totalPorCobrar)}</p>
          <p class="kpi-meta">${porCobrarLoans.length} ${porCobrarLoans.length === 1 ? 'préstamo con saldo' : 'préstamos con saldo'}</p>
        </button>

        <button type="button" class="kpi-card clickable" id="kpi-sin-devolver">
          <div class="kpi-top">
            <p class="kpi-label">En Préstamo Ahora</p>
            <span class="kpi-icon-chip blue">${icon('box')}</span>
          </div>
          <p class="kpi-value tabular">${outNowLoans.length} ${outNowLoans.length === 1 ? 'activo' : 'activos'}</p>
          <p class="kpi-meta">${unidadesAfuera} prestados ahora${reservedLoans.length > 0 ? ` · ${reservedLoans.length} reserva${reservedLoans.length === 1 ? '' : 's'} (${unidadesReservadas} uds.)` : ''}</p>
        </button>

        <div class="kpi-card">
          <div class="kpi-top">
            <p class="kpi-label">Total Recaudado</p>
            <span class="kpi-icon-chip green">${icon('checkCircle')}</span>
          </div>
          <p class="kpi-value tabular money-ok">${formatCOP(totalRecaudado)}</p>
          <p class="kpi-meta">${db.prestamos.length} ${db.prestamos.length === 1 ? 'préstamo registrado' : 'préstamos registrados'}</p>
        </div>
      </section>

      <section class="section-block">
        <div class="section-bar">
          <h2 class="section-heading">Disponibles Hoy en Inventario</h2>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <button type="button" class="btn btn-sm btn-primary" id="inicio-go-agenda">${icon('calendar', 'icon-sm')} Ver agenda por fechas</button>
            <button type="button" class="btn btn-sm btn-secondary" id="inicio-go-inv">Editar inventario o precios</button>
          </div>
        </div>
        <div class="avail-grid">${availHtml}</div>
      </section>

      <section class="section-block">
        <div class="section-bar">
          <h2 class="section-heading">Préstamos Pendientes</h2>
        </div>
        ${pendingLoans.length === 0 ? `
          <div class="empty-state">
            <div class="empty-icon-wrap">${icon('checkCircle', 'icon-lg')}</div>
            <h3 class="empty-title">Todo está al día</h3>
            <p class="empty-text">No tienes préstamos sin devolver ni saldos pendientes por cobrar.</p>
            <button type="button" class="btn btn-lg btn-primary" id="inicio-empty-loan">${icon('plus')} Registrar un préstamo</button>
          </div>
        ` : `
          <div class="cards-stack">
            ${pendingLoans.map(info => renderLoanCardHtml(info, today)).join('')}
          </div>
        `}
      </section>
    `;

    document.getElementById('inicio-new-loan').addEventListener('click', () => openLoanModal());
    document.getElementById('inicio-new-client').addEventListener('click', () => openClientModal());
    document.getElementById('kpi-por-cobrar').addEventListener('click', () => {
      uiState.loanFilter = 'por_cobrar';
      switchTab('prestamos');
    });
    document.getElementById('kpi-sin-devolver').addEventListener('click', () => {
      uiState.loanFilter = (outNowLoans.length === 0 && reservedLoans.length > 0) ? 'reservas' : 'sin_devolver';
      switchTab('prestamos');
    });
    document.getElementById('inicio-go-agenda').addEventListener('click', () => switchTab('agenda'));
    document.getElementById('inicio-go-inv').addEventListener('click', () => switchTab('inventario'));
    const emptyBtn = document.getElementById('inicio-empty-loan');
    if (emptyBtn) emptyBtn.addEventListener('click', () => openLoanModal());

    bindCardActions(container);
  }

  // ---------- LOAN CARD RENDERER ----------
  function renderLoanCardHtml(info, today) {
    const {
      loan,
      client,
      displayLines,
      diasFechas,
      diasCobrados,
      subtotal,
      transporte,
      totalSugerido,
      totalManual,
      total,
      pagado,
      saldo,
      estadoPago
    } = info;

    const loanStatus = classifyLoanStatus(loan, today);
    const isReturned = loanStatus === 'devuelto';
    const isOverdue = loanStatus === 'atrasado';
    const isReserved = loanStatus === 'reservado';
    const isDueToday = !isReturned && !isReserved && loan.fecha_devolucion === today;

    let returnBadge = '';
    if (isReturned) {
      returnBadge = `<span class="badge badge-ok">${icon('check', 'icon-sm')} Devuelto ${loan.fecha_devolucion_real ? '(' + formatDateEs(loan.fecha_devolucion_real) + ')' : ''}</span>`;
    } else if (isOverdue) {
      returnBadge = `<span class="badge badge-danger">${icon('alert', 'icon-sm')} Atrasado · Debía devolver: ${formatDateEs(loan.fecha_devolucion)}</span>`;
    } else if (isReserved) {
      returnBadge = `<span class="badge badge-reserved">${icon('calendar', 'icon-sm')} Reserva · Sale: ${formatDateEs(loan.fecha_prestamo)} · Devuelve: ${formatDateEs(loan.fecha_devolucion)}</span>`;
    } else if (isDueToday) {
      returnBadge = `<span class="badge badge-warn">${icon('clock', 'icon-sm')} Devuelve hoy (${formatDateEs(loan.fecha_devolucion)})</span>`;
    } else {
      returnBadge = `<span class="badge badge-info">${icon('box', 'icon-sm')} En préstamo · Devuelve: ${formatDateEs(loan.fecha_devolucion)}</span>`;
    }

    let payBadge = '';
    if (estadoPago === 'Pagado') {
      payBadge = `<span class="badge badge-ok">${icon('checkCircle', 'icon-sm')} Pagado completo</span>`;
    } else if (estadoPago === 'Abonado') {
      payBadge = `<span class="badge badge-warn">${icon('wallet', 'icon-sm')} Abonó ${formatCOP(pagado)} · Debe ${formatCOP(saldo)}</span>`;
    } else {
      payBadge = `<span class="badge badge-danger">${icon('clock', 'icon-sm')} Sin pagar · Debe ${formatCOP(saldo)}</span>`;
    }

    const clientName = client ? client.nombre_completo : 'Cliente eliminado';
    const phone = client ? client.telefono : '';
    const housingTag = client
      ? (client.tipo_vivienda === 'Unidad'
          ? `${icon('building', 'icon-sm')} Unidad`
          : `${icon('house', 'icon-sm')} Casa`)
      : '';
    const addrText = client ? formatAddressFull(client) : '';
    const showDaysBreakdown = diasCobrados > 1 || diasFechas > 1;

    return `
      <article class="entity-card ${isOverdue ? 'overdue' : ''}">
        <div class="entity-top">
          <div>
            <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;">
              <h3 class="entity-title">${escapeHtml(clientName)}</h3>
              ${housingTag ? `<span class="badge badge-neutral">${housingTag}</span>` : ''}
            </div>
            <p class="entity-meta">
              ${phone ? `<span class="meta-item">${icon('phone', 'icon-sm')} <strong>${escapeHtml(phone)}</strong></span>` : ''}
              <span class="meta-item">${icon('calendar', 'icon-sm')} ${isReserved ? 'Reservado para el' : 'Prestado el'} ${formatDateEs(loan.fecha_prestamo)}</span>
            </p>
          </div>
          <div class="badges-row">
            ${returnBadge}
            ${payBadge}
          </div>
        </div>

        <div class="grouped-well">
          <div class="address-line">
            ${icon('pin', 'icon-sm')}
            <span><strong>Dirección:</strong> ${escapeHtml(addrText)}</span>
          </div>
        </div>

        <div class="grouped-well">
          <ul class="items-list">
            ${displayLines.map(l => `
              <li>
                <span>${l.cantidad} × ${escapeHtml(l.nombre_articulo)} <span style="color:var(--ink-tertiary);font-size:14.5px;">(${formatCOP(l.valor_unitario_aplicado)} c/u${showDaysBreakdown ? ' · día' : ''})</span></span>
                <span class="tabular" style="font-weight:700;">${formatCOP(l.subtotal)}${showDaysBreakdown ? '<span style="color:var(--ink-tertiary);font-size:13.5px;font-weight:500;"> / día</span>' : ''}</span>
              </li>
            `).join('')}
            ${showDaysBreakdown ? `
              <li>
                <span class="meta-item">${icon('calendar', 'icon-sm')} Alquiler × ${diasCobrados} ${diasCobrados === 1 ? 'día' : 'días'}${diasCobrados !== diasFechas ? ` <span style="color:var(--ink-tertiary);font-size:14px;">(de ${diasFechas} días)</span>` : ''}</span>
                <span class="tabular" style="font-weight:700;">${formatCOP(subtotal)}</span>
              </li>
            ` : ''}
            ${loan.tuvo_transporte === 'Sí' ? `
              <li>
                <span class="meta-item">${icon('truck', 'icon-sm')} Transporte / domicilio</span>
                <span class="tabular" style="font-weight:700;">${formatCOP(transporte)}</span>
              </li>
            ` : ''}
            ${totalManual !== null && totalManual !== totalSugerido ? `
              <li>
                <span class="meta-item" style="color:var(--apple-blue);">${icon('edit', 'icon-sm')} Total ajustado manualmente <span style="color:var(--ink-tertiary);font-size:14px;">(sugerido ${formatCOP(totalSugerido)})</span></span>
                <span class="tabular" style="font-weight:700;color:var(--apple-blue);">${formatCOP(total)}</span>
              </li>
            ` : ''}
          </ul>
        </div>

        ${loan.observaciones ? `<p style="margin:0;color:var(--ink-secondary);font-size:15.5px;"><strong>Nota:</strong> ${escapeHtml(loan.observaciones)}</p>` : ''}

        <div class="money-strip">
          <div>
            <div class="money-cell-label">Total del alquiler</div>
            <div class="money-cell-val tabular">${formatCOP(total)}</div>
          </div>
          <div>
            <div class="money-cell-label">Pagado / Abonado</div>
            <div class="money-cell-val tabular" style="color:var(--apple-green);">${formatCOP(pagado)}</div>
          </div>
          <div>
            <div class="money-cell-label">Saldo pendiente</div>
            <div class="money-cell-val tabular" style="color:${saldo > 0 ? 'var(--apple-red)' : 'var(--apple-green)'};">${formatCOP(saldo)}</div>
          </div>
        </div>

        <div class="card-actions">
          ${saldo > 0 ? `<button type="button" class="btn btn-primary" data-action="pay-loan" data-id="${escapeHtml(loan.id_prestamo)}">${icon('wallet', 'icon-sm')} Anotar Abono / Cobro</button>` : `<button type="button" class="btn btn-outline" data-action="pay-loan" data-id="${escapeHtml(loan.id_prestamo)}">${icon('wallet', 'icon-sm')} Ver Cobros</button>`}
          ${!isReturned ? `<button type="button" class="btn btn-success-soft" data-action="return-loan" data-id="${escapeHtml(loan.id_prestamo)}">${icon('checkCircle', 'icon-sm')} Ya Devolvió</button>` : ''}
          ${phone ? `<button type="button" class="btn btn-whatsapp" data-action="whatsapp-loan" data-id="${escapeHtml(loan.id_prestamo)}">${icon('chat', 'icon-sm')} WhatsApp</button>` : ''}
          <button type="button" class="btn btn-outline" data-action="edit-loan" data-id="${escapeHtml(loan.id_prestamo)}">${icon('edit', 'icon-sm')} Editar</button>
          <button type="button" class="btn btn-danger-outline" data-action="delete-loan" data-id="${escapeHtml(loan.id_prestamo)}">${icon('trash', 'icon-sm')} Borrar</button>
        </div>
      </article>
    `;
  }

  // ---------- VIEW 2: PRESTAMOS ----------
  function renderPrestamos(container) {
    const today = getLocalDateStr();
    const derived = computeDerivedMaps(db, today);
    const allLoans = db.prestamos.map(p => getLoanComputed(p, derived));

    const counts = {
      todos: allLoans.length,
      sin_devolver: allLoans.filter(l => l.loan.devuelto !== 'Sí').length,
      reservas: allLoans.filter(l => classifyLoanStatus(l.loan, today) === 'reservado').length,
      por_cobrar: allLoans.filter(l => l.saldo > 0).length,
      completados: allLoans.filter(l => l.loan.devuelto === 'Sí' && l.saldo === 0).length
    };

    const q = uiState.loanSearch.trim().toLowerCase();
    const filtered = allLoans.filter(info => {
      if (uiState.loanFilter === 'sin_devolver' && info.loan.devuelto === 'Sí') return false;
      if (uiState.loanFilter === 'reservas' && classifyLoanStatus(info.loan, today) !== 'reservado') return false;
      if (uiState.loanFilter === 'por_cobrar' && info.saldo <= 0) return false;
      if (uiState.loanFilter === 'completados' && (info.loan.devuelto !== 'Sí' || info.saldo > 0)) return false;

      if (q) {
        const hay = [
          info.client?.nombre_completo,
          info.client?.telefono,
          info.client?.direccion,
          info.client?.torre,
          info.client?.numero_apartamento,
          info.client?.numero_casa,
          info.displayLines.map(l => l.nombre_articulo).join(' '),
          info.lines.map(l => l.nombre_articulo).join(' ')
        ].join(' ').toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    }).sort((a, b) => {
      if (a.loan.devuelto !== b.loan.devuelto) return a.loan.devuelto === 'No' ? -1 : 1;
      return String(b.loan.fecha_prestamo).localeCompare(String(a.loan.fecha_prestamo)) ||
        String(b.loan.id_prestamo).localeCompare(String(a.loan.id_prestamo));
    });

    container.innerHTML = `
      <div class="page-header">
        <div>
          <h1 class="page-title">Préstamos y Alquileres</h1>
          <p class="page-subtitle">Registra entregas, transporte, abonos y devoluciones</p>
        </div>
        <button type="button" class="btn btn-lg btn-primary" id="btn-new-loan-top">${icon('plus')} Nuevo Préstamo</button>
      </div>

      <div class="toolbar">
        <div class="search-wrap">
          <span class="search-icon">${icon('search')}</span>
          <input type="search" id="loan-search-input" class="search-input" placeholder="Buscar por nombre, teléfono, dirección o artículo..." value="${escapeHtml(uiState.loanSearch)}">
        </div>
        <div class="filter-pills">
          <button type="button" class="filter-pill ${uiState.loanFilter === 'todos' ? 'active' : ''}" data-loan-filter="todos">Todos (${counts.todos})</button>
          <button type="button" class="filter-pill ${uiState.loanFilter === 'sin_devolver' ? 'active' : ''}" data-loan-filter="sin_devolver">Sin devolver (${counts.sin_devolver})</button>
          <button type="button" class="filter-pill ${uiState.loanFilter === 'reservas' ? 'active' : ''}" data-loan-filter="reservas">Reservas (${counts.reservas})</button>
          <button type="button" class="filter-pill ${uiState.loanFilter === 'por_cobrar' ? 'active' : ''}" data-loan-filter="por_cobrar">Por cobrar (${counts.por_cobrar})</button>
          <button type="button" class="filter-pill ${uiState.loanFilter === 'completados' ? 'active' : ''}" data-loan-filter="completados">Completados (${counts.completados})</button>
        </div>
      </div>

      ${filtered.length === 0 ? `
        <div class="empty-state">
          <div class="empty-icon-wrap">${icon('clipboard', 'icon-lg')}</div>
          <h2 class="empty-title">${allLoans.length === 0 ? 'Aún no hay préstamos registrados' : 'No se encontraron préstamos con ese filtro'}</h2>
          <p class="empty-text">${allLoans.length === 0 ? 'Cuando alguien alquile sillas, mesas o manteles, presiona el botón azul para anotarlo.' : 'Prueba borrando la búsqueda o cambiando el filtro de arriba.'}</p>
          <button type="button" class="btn btn-lg btn-primary" id="btn-new-loan-empty">${icon('plus')} Nuevo Préstamo</button>
        </div>
      ` : `
        <div class="cards-stack">
          ${filtered.map(info => renderLoanCardHtml(info, today)).join('')}
        </div>
      `}
    `;

    document.getElementById('btn-new-loan-top').addEventListener('click', () => openLoanModal());
    const emptyBtn = document.getElementById('btn-new-loan-empty');
    if (emptyBtn) emptyBtn.addEventListener('click', () => openLoanModal());

    const searchInput = document.getElementById('loan-search-input');
    searchInput.addEventListener('input', (e) => {
      uiState.loanSearch = e.target.value;
      const pos = e.target.selectionStart;
      renderPrestamos(container);
      const nextInput = document.getElementById('loan-search-input');
      nextInput.focus();
      nextInput.setSelectionRange(pos, pos);
    });

    container.querySelectorAll('[data-loan-filter]').forEach(btn => {
      btn.addEventListener('click', () => {
        uiState.loanFilter = btn.dataset.loanFilter;
        renderPrestamos(container);
      });
    });

    bindCardActions(container);
  }

  // ---------- VIEW 3: AGENDA Y DISPONIBILIDAD ----------
  function renderAgenda(container) {
    const today = getLocalDateStr();
    const tomorrow = addDaysStr(today, 1);
    const weekend = getUpcomingWeekend(today);
    const next7End = addDaysStr(today, 6);

    let rangeStart = uiState.agendaStart || today;
    let rangeEnd = uiState.agendaEnd || rangeStart;
    if (rangeEnd < rangeStart) rangeEnd = rangeStart;
    uiState.agendaStart = rangeStart;
    uiState.agendaEnd = rangeEnd;

    const derived = computeDerivedMaps(db, today);
    const activeChairItems = db.inventario.filter(i => i.categoria === 'Sillas' && i.activo !== 'No');
    const activeOtherItems = db.inventario.filter(i => i.activo !== 'No' && i.categoria !== 'Sillas');

    function buildAgendaRangeResultsHtml(rStart, rEnd) {
      const availData = getRangeAvailability(db, rStart, rEnd, { todayStr: today });

      const formatOccupBreakdown = (entry) => {
        if (!entry || entry.occupied === 0) return 'Todas libres en estas fechas';
        const parts = [];
        if (entry.overdue > 0) parts.push(`${entry.overdue} atrasadas`);
        if (entry.outNow > 0) parts.push(`${entry.outNow} en préstamo`);
        if (entry.reserved > 0) parts.push(`${entry.reserved} reservadas`);
        const peakNote = rStart !== rEnd && entry.peakDate ? ` (pico ${formatDateEs(entry.peakDate)})` : '';
        return parts.join(' · ') + peakNote;
      };

      const chairBreakdownText = activeChairItems.map(it => {
        const st = availData.byItem.get(it.id_articulo);
        const av = st ? st.available : (Number(it.cantidad_total) || 0);
        const tot = st ? st.total : (Number(it.cantidad_total) || 0);
        return `${it.nombre_articulo}: ${av}/${tot}`;
      }).join(' · ');

      const ss = availData.sillasSummary;
      const ssNumClass = ss.available === 0 ? 'zero' : (ss.total > 0 && ss.available / ss.total <= 0.3 ? 'low' : 'ok');

      const otherTilesHtml = activeOtherItems.map(item => {
        const st = availData.byItem.get(item.id_articulo) || {
          total: Number(item.cantidad_total) || 0,
          occupied: 0,
          available: Number(item.cantidad_total) || 0,
          availableIfReturned: Number(item.cantidad_total) || 0,
          returningOnStart: 0,
          outNow: 0,
          reserved: 0,
          overdue: 0
        };
        const numClass = st.available === 0 ? 'zero' : (st.total > 0 && st.available / st.total <= 0.3 ? 'low' : 'ok');
        return `
          <div class="agenda-summary-tile ${st.available === 0 ? 'is-zero' : ''}">
            <div class="agenda-summary-title">${escapeHtml(item.nombre_articulo)}</div>
            <div class="agenda-summary-num tabular ${numClass}">${st.available} <span style="font-size:15px;font-weight:500;color:var(--ink-secondary);">de ${st.total}</span></div>
            <div class="agenda-summary-sub">${escapeHtml(formatOccupBreakdown(st))}</div>
            ${st.returningOnStart > 0 ? `
              <div style="font-size:13px;font-weight:600;color:var(--apple-amber);margin-top:2px;">
                Devuelven ${formatDateEs(rStart)}: +${st.returningOnStart} (hasta ${st.availableIfReturned})
              </div>
            ` : ''}
          </div>
        `;
      }).join('');

      const hasSameDayReturns = availData.overlappingLoans.some(ol => ol.isReturningOnStart);

      const overlapHtml = availData.overlappingLoans.length === 0
        ? `<div class="inline-info" style="margin-top:14px;">${icon('checkCircle', 'icon-sm')} No hay préstamos ni reservas cruzadas en esas fechas. Tienes el 100% del inventario libre.</div>`
        : `
          <div style="margin-top:16px;">
            <p class="field-label" style="margin-bottom:8px;">Préstamos y reservas que se cruzan ${rStart === rEnd ? `con el ${formatDateEs(rStart)}` : `del ${formatDateEs(rStart)} al ${formatDateEs(rEnd)}`} (${availData.overlappingLoans.length})</p>
            <div class="cards-stack">
              ${availData.overlappingLoans.map(ol => {
                const info = getLoanComputed(ol.loan, derived);
                const itemsText = info.displayLines.map(l => `${l.cantidad} ${l.nombre_articulo}`).join(', ');
                const badgeHtml = ol.status === 'atrasado'
                  ? `<span class="badge badge-danger">${icon('alert', 'icon-sm')} Atrasado · Debía devolver: ${formatDateEs(ol.loanEnd)}</span>`
                  : ol.status === 'reservado'
                    ? `<span class="badge badge-reserved">${icon('calendar', 'icon-sm')} Reserva · ${formatDateEs(ol.loanStart)} al ${formatDateEs(ol.loanEnd)}</span>`
                    : `<span class="badge badge-info">${icon('box', 'icon-sm')} En préstamo · Devuelve: ${formatDateEs(ol.loanEnd)}</span>`;
                return `
                  <div class="grouped-well" style="display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;">
                    <div style="min-width:230px;flex:1;">
                      <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
                        <strong style="font-size:17px;">${escapeHtml(ol.client?.nombre_completo || 'Cliente')}</strong>
                        ${badgeHtml}
                        ${ol.isReturningOnStart ? `<span class="badge badge-warn">${icon('clock', 'icon-sm')} Devuelve este mismo día</span>` : ''}
                      </div>
                      <div class="entity-meta" style="margin-top:4px;">${escapeHtml(itemsText || 'Sin artículos')}</div>
                    </div>
                    <div style="display:flex;gap:8px;flex-wrap:wrap;">
                      <button type="button" class="btn btn-sm btn-success-soft" data-action="return-loan" data-id="${escapeHtml(ol.loan.id_prestamo)}">${icon('checkCircle', 'icon-sm')} Ya Devolvió</button>
                      <button type="button" class="btn btn-sm btn-outline" data-action="edit-loan" data-id="${escapeHtml(ol.loan.id_prestamo)}">${icon('edit', 'icon-sm')} Editar</button>
                    </div>
                  </div>
                `;
              }).join('')}
            </div>
          </div>
        `;

      return `
        <p style="margin:0 0 12px 0;font-size:15px;color:var(--ink-secondary);">
          Consultando: <strong>${escapeHtml(formatDayShortEs(rStart, today))}</strong>
          ${rEnd !== rStart ? ` hasta <strong>${escapeHtml(formatDayShortEs(rEnd, today))}</strong>` : ''}
        </p>

        <div class="agenda-summary-grid">
          <div class="agenda-summary-tile ${ss.available === 0 ? 'is-zero' : 'is-highlight'}">
            <div class="agenda-summary-title">Sillas (todas)</div>
            <div class="agenda-summary-num tabular ${ssNumClass}">${ss.available} <span style="font-size:15px;font-weight:500;color:var(--ink-secondary);">de ${ss.total}</span></div>
            <div class="agenda-summary-sub">${escapeHtml(formatOccupBreakdown(ss))}</div>
            ${chairBreakdownText ? `<div style="font-size:12.5px;color:var(--ink-tertiary);">${escapeHtml(chairBreakdownText)}</div>` : ''}
            ${ss.returningOnStart > 0 ? `
              <div style="font-size:13px;font-weight:600;color:var(--apple-amber);margin-top:2px;">
                Devuelven ${formatDateEs(rStart)}: +${ss.returningOnStart} (hasta ${ss.availableIfReturned})
              </div>
            ` : ''}
          </div>
          ${otherTilesHtml}
        </div>

        ${hasSameDayReturns ? `
          <div class="inline-warning" style="margin-top:14px;">
            ${icon('clock', 'icon-sm')} Atención: hay artículos programados para devolución el mismo <strong>${formatDateEs(rStart)}</strong>. El sistema los cuenta ocupados ese día por seguridad; confirma la hora de entrega si los vas a volver a prestar el mismo día.
          </div>
        ` : ''}

        ${overlapHtml}

        <div style="display:flex;justify-content:flex-end;margin-top:14px;">
          <button type="button" class="btn btn-lg btn-primary" id="agenda-prefill-loan-btn">
            ${icon('plus')} Prestar / Reservar para estas fechas (${formatDateEs(rStart)})
          </button>
        </div>
      `;
    }

    const rangeDaysCount = countCalendarDaysInclusive(rangeStart, rangeEnd);
    const isPresetToday = rangeStart === today && rangeEnd === today;
    const isPresetTomorrow = rangeStart === tomorrow && rangeEnd === tomorrow;
    const isPresetWeekend = rangeStart === weekend.start && rangeEnd === weekend.end;
    const isPreset7Days = rangeStart === today && rangeEnd === next7End;

    const allLoansInfo = db.prestamos.map(p => getLoanComputed(p, derived));
    const overdueLoans = allLoansInfo
      .filter(l => classifyLoanStatus(l.loan, today) === 'atrasado')
      .sort((a, b) => String(a.loan.fecha_devolucion || '9999').localeCompare(String(b.loan.fecha_devolucion || '9999')));
    const outNowLoans = allLoansInfo
      .filter(l => classifyLoanStatus(l.loan, today) === 'en_prestamo')
      .sort((a, b) => String(a.loan.fecha_devolucion || '9999').localeCompare(String(b.loan.fecha_devolucion || '9999')));
    const reservedLoans = allLoansInfo
      .filter(l => classifyLoanStatus(l.loan, today) === 'reservado')
      .sort((a, b) => String(a.loan.fecha_prestamo || '9999').localeCompare(String(b.loan.fecha_prestamo || '9999')) ||
        String(a.loan.fecha_devolucion || '9999').localeCompare(String(b.loan.fecha_devolucion || '9999')));

    const scheduleRowsHtml = Array.from({ length: 14 }, (_, offset) => {
      const d = addDaysStr(today, offset);
      const dayAvail = getRangeAvailability(db, d, d, { todayStr: today });
      const dSs = dayAvail.sillasSummary;
      const ssPillClass = dSs.available === 0 ? 'zero' : (dSs.total > 0 && dSs.available / dSs.total <= 0.3 ? 'low' : '');

      const dayOutEvents = allLoansInfo
        .filter(info => info.loan.devuelto !== 'Sí' && (info.loan.fecha_prestamo || '') === d)
        .map(info => {
          const st = classifyLoanStatus(info.loan, today);
          const summary = info.displayLines.map(l => `${l.cantidad} ${l.nombre_articulo}`).join(', ');
          return `<span class="badge ${st === 'reservado' ? 'badge-reserved' : 'badge-info'}">↑ Sale: ${escapeHtml(info.client?.nombre_completo || 'Cliente')} (${escapeHtml(summary)})</span>`;
        });

      const dayReturnEvents = allLoansInfo
        .filter(info => info.loan.devuelto !== 'Sí' && (info.loan.fecha_devolucion || info.loan.fecha_prestamo || '') === d)
        .map(info => {
          const st = classifyLoanStatus(info.loan, today);
          const summary = info.displayLines.map(l => `${l.cantidad} ${l.nombre_articulo}`).join(', ');
          return `<span class="badge ${st === 'atrasado' ? 'badge-danger' : 'badge-warn'}">↓ Devuelve: ${escapeHtml(info.client?.nombre_completo || 'Cliente')} (${escapeHtml(summary)})</span>`;
        });

      const overdueBanner = d === today && overdueLoans.length > 0
        ? [`<span class="badge badge-danger">${icon('alert', 'icon-sm')} ${overdueLoans.length} ${overdueLoans.length === 1 ? 'préstamo atrasado sin devolver' : 'préstamos atrasados sin devolver'}</span>`]
        : [];

      const eventBadges = [...overdueBanner, ...dayOutEvents, ...dayReturnEvents];

      const otherPills = activeOtherItems.map(it => {
        const st = dayAvail.byItem.get(it.id_articulo);
        const av = st ? st.available : (Number(it.cantidad_total) || 0);
        const tot = st ? st.total : (Number(it.cantidad_total) || 0);
        const pillCls = av === 0 ? 'zero' : (tot > 0 && av / tot <= 0.3 ? 'low' : '');
        return `<span class="agenda-avail-pill ${pillCls} tabular">${escapeHtml(it.nombre_articulo)}: ${av}/${tot}</span>`;
      }).join('');

      const isSelected = d >= rangeStart && d <= rangeEnd;
      const isTodayRow = d === today;

      return `
        <div class="agenda-day-row ${isSelected ? 'is-selected' : ''} ${isTodayRow ? 'is-today' : ''}" data-agenda-row-date="${escapeHtml(d)}">
          <div class="agenda-day-date">
            <div class="agenda-day-title">${escapeHtml(formatDayShortEs(d, today))}</div>
            <div style="font-size:13px;color:var(--ink-secondary);">${formatDateEs(d)}</div>
          </div>
          <div class="agenda-day-events">
            ${eventBadges.length > 0
              ? eventBadges.join('')
              : `<span style="color:var(--ink-tertiary);font-size:14px;">Sin entregas ni devoluciones programadas</span>`}
          </div>
          <div class="agenda-mini-avail">
            <span class="agenda-avail-pill ${ssPillClass} tabular">Sillas: ${dSs.available}/${dSs.total}</span>
            ${otherPills}
          </div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <button type="button" class="btn btn-sm btn-outline" data-agenda-day="${escapeHtml(d)}">Ver día</button>
            <button type="button" class="btn btn-sm btn-primary" data-agenda-lend="${escapeHtml(d)}">${icon('plus', 'icon-sm')} Prestar</button>
          </div>
        </div>
      `;
    }).join('');

    container.innerHTML = `
      <div class="page-header">
        <div>
          <h1 class="page-title">Agenda y Disponibilidad</h1>
          <p class="page-subtitle">Consulta qué tienes disponible por fechas, qué sale, qué regresa y tus reservas futuras</p>
        </div>
        <button type="button" class="btn btn-lg btn-primary" id="agenda-new-loan-top">${icon('plus')} Prestar / Reservar</button>
      </div>

      <section class="section-block">
        <div class="entity-card">
          <div class="entity-top">
            <div>
              <h2 class="section-heading" style="margin:0;">1. Consultar disponibilidad por fecha o rango</h2>
              <p class="entity-meta" style="margin-top:4px;">Elige cuándo se llevan los artículos y cuándo los devuelven para saber exactamente cuánto puedes prestar</p>
            </div>
            <span class="badge badge-info" id="agenda-days-badge" style="font-size:14.5px;">${rangeDaysCount} ${rangeDaysCount === 1 ? 'día calendario' : 'días calendario'}</span>
          </div>

          <div class="filter-pills">
            <button type="button" class="filter-pill ${isPresetToday ? 'active' : ''}" id="agenda-preset-today">Hoy</button>
            <button type="button" class="filter-pill ${isPresetTomorrow ? 'active' : ''}" id="agenda-preset-tomorrow">Mañana</button>
            <button type="button" class="filter-pill ${isPresetWeekend ? 'active' : ''}" id="agenda-preset-weekend">Este fin de semana</button>
            <button type="button" class="filter-pill ${isPreset7Days ? 'active' : ''}" id="agenda-preset-7days">Próximos 7 días</button>
          </div>

          <div class="form-grid-2">
            <div class="field-block">
              <label class="field-label" for="agenda-start-input">Desde (fecha de entrega)</label>
              <input type="date" id="agenda-start-input" class="input" value="${escapeHtml(rangeStart)}">
            </div>
            <div class="field-block">
              <label class="field-label" for="agenda-end-input">Hasta (fecha de devolución)</label>
              <input type="date" id="agenda-end-input" class="input" value="${escapeHtml(rangeEnd)}" min="${escapeHtml(rangeStart)}">
            </div>
          </div>

          <div id="agenda-dynamic-results">
            ${buildAgendaRangeResultsHtml(rangeStart, rangeEnd)}
          </div>
        </div>
      </section>

      <section class="section-block">
        <div class="section-bar">
          <div>
            <h2 class="section-heading">2. Movimiento de los próximos 14 días</h2>
            <p class="page-subtitle" style="margin:2px 0 0 0;font-size:15px;">Entregas (↑), devoluciones (↓) y disponibilidad mínima estimada por día</p>
          </div>
        </div>
        <div class="agenda-day-list">
          ${scheduleRowsHtml}
        </div>
      </section>

      <section class="section-block">
        <div class="section-bar">
          <div>
            <h2 class="section-heading">3. Relación de préstamos activos y reservas futuras</h2>
            <p class="page-subtitle" style="margin:2px 0 0 0;font-size:15px;">Todo lo que aún no ha sido devuelto, ordenado por urgencia de regreso o salida</p>
          </div>
        </div>
        ${(overdueLoans.length === 0 && outNowLoans.length === 0 && reservedLoans.length === 0) ? `
          <div class="empty-state">
            <div class="empty-icon-wrap">${icon('checkCircle', 'icon-lg')}</div>
            <h3 class="empty-title">No tienes préstamos activos ni reservas futuras</h3>
            <p class="empty-text">Todo tu inventario está disponible. Usa los controles de arriba para consultar una fecha o registrar un préstamo o reserva.</p>
          </div>
        ` : `
          ${overdueLoans.length > 0 ? `
            <div style="margin-bottom:22px;">
              <h3 class="field-label" style="margin-bottom:10px;color:var(--apple-red);">Atrasados por devolver (${overdueLoans.length})</h3>
              <div class="cards-stack">${overdueLoans.map(info => renderLoanCardHtml(info, today)).join('')}</div>
            </div>
          ` : ''}
          ${outNowLoans.length > 0 ? `
            <div style="margin-bottom:22px;">
              <h3 class="field-label" style="margin-bottom:10px;">En préstamo ahora — ordenados por devolución más cercana (${outNowLoans.length})</h3>
              <div class="cards-stack">${outNowLoans.map(info => renderLoanCardHtml(info, today)).join('')}</div>
            </div>
          ` : ''}
          ${reservedLoans.length > 0 ? `
            <div>
              <h3 class="field-label" style="margin-bottom:10px;">Reservas futuras (${reservedLoans.length})</h3>
              <div class="cards-stack">${reservedLoans.map(info => renderLoanCardHtml(info, today)).join('')}</div>
            </div>
          ` : ''}
        `}
      </section>
    `;

    const bindDynamicResults = () => {
      const resultsEl = document.getElementById('agenda-dynamic-results');
      if (!resultsEl) return;
      const prefillBtn = document.getElementById('agenda-prefill-loan-btn');
      if (prefillBtn) {
        prefillBtn.addEventListener('click', () => {
          openLoanModal(null, null, { fechaPrestamo: uiState.agendaStart, fechaDevolucion: uiState.agendaEnd });
        });
      }
      bindCardActions(resultsEl);
    };

    const applyRange = (s, e, { syncInputs = true } = {}) => {
      const nextStart = s || today;
      const nextEnd = e && e >= nextStart ? e : nextStart;
      uiState.agendaStart = nextStart;
      uiState.agendaEnd = nextEnd;

      const sInp = document.getElementById('agenda-start-input');
      const eInp = document.getElementById('agenda-end-input');
      if (sInp && syncInputs) sInp.value = nextStart;
      if (eInp) {
        eInp.min = nextStart;
        if (syncInputs || eInp.value < nextStart) eInp.value = nextEnd;
      }

      const daysCount = countCalendarDaysInclusive(nextStart, nextEnd);
      const badgeEl = document.getElementById('agenda-days-badge');
      if (badgeEl) {
        badgeEl.textContent = `${daysCount} ${daysCount === 1 ? 'día calendario' : 'días calendario'}`;
      }

      const presetTodayEl = document.getElementById('agenda-preset-today');
      const presetTomorrowEl = document.getElementById('agenda-preset-tomorrow');
      const presetWeekendEl = document.getElementById('agenda-preset-weekend');
      const preset7El = document.getElementById('agenda-preset-7days');
      if (presetTodayEl) presetTodayEl.classList.toggle('active', nextStart === today && nextEnd === today);
      if (presetTomorrowEl) presetTomorrowEl.classList.toggle('active', nextStart === tomorrow && nextEnd === tomorrow);
      if (presetWeekendEl) presetWeekendEl.classList.toggle('active', nextStart === weekend.start && nextEnd === weekend.end);
      if (preset7El) preset7El.classList.toggle('active', nextStart === today && nextEnd === next7End);

      const resultsEl = document.getElementById('agenda-dynamic-results');
      if (resultsEl) {
        resultsEl.innerHTML = buildAgendaRangeResultsHtml(nextStart, nextEnd);
        bindDynamicResults();
      }

      container.querySelectorAll('[data-agenda-row-date]').forEach(row => {
        const d = row.dataset.agendaRowDate;
        row.classList.toggle('is-selected', d >= nextStart && d <= nextEnd);
      });
    };

    document.getElementById('agenda-new-loan-top').addEventListener('click', () => {
      openLoanModal(null, null, { fechaPrestamo: uiState.agendaStart, fechaDevolucion: uiState.agendaEnd });
    });

    document.getElementById('agenda-preset-today').addEventListener('click', () => applyRange(today, today));
    document.getElementById('agenda-preset-tomorrow').addEventListener('click', () => applyRange(tomorrow, tomorrow));
    document.getElementById('agenda-preset-weekend').addEventListener('click', () => applyRange(weekend.start, weekend.end));
    document.getElementById('agenda-preset-7days').addEventListener('click', () => applyRange(today, next7End));

    const startInput = document.getElementById('agenda-start-input');
    const endInput = document.getElementById('agenda-end-input');
    startInput.addEventListener('change', (e) => {
      const nextStart = e.target.value || today;
      const nextEnd = uiState.agendaEnd >= nextStart ? uiState.agendaEnd : nextStart;
      applyRange(nextStart, nextEnd, { syncInputs: false });
    });
    endInput.addEventListener('change', (e) => {
      const nextEnd = e.target.value || uiState.agendaStart;
      applyRange(uiState.agendaStart, nextEnd < uiState.agendaStart ? uiState.agendaStart : nextEnd, { syncInputs: false });
    });

    container.querySelectorAll('[data-agenda-day]').forEach(btn => {
      btn.addEventListener('click', () => {
        const d = btn.dataset.agendaDay;
        applyRange(d, d, { syncInputs: true });
        window.scrollTo({ top: 0, behavior: 'smooth' });
      });
    });

    container.querySelectorAll('[data-agenda-lend]').forEach(btn => {
      btn.addEventListener('click', () => {
        const d = btn.dataset.agendaLend;
        openLoanModal(null, null, { fechaPrestamo: d, fechaDevolucion: d });
      });
    });

    bindCardActions(container);
    const resultsEl = document.getElementById('agenda-dynamic-results');
    const prefillBtn = document.getElementById('agenda-prefill-loan-btn');
    if (resultsEl && prefillBtn) {
      prefillBtn.addEventListener('click', () => {
        openLoanModal(null, null, { fechaPrestamo: uiState.agendaStart, fechaDevolucion: uiState.agendaEnd });
      });
    }
  }

  // ---------- VIEW 4: CLIENTES ----------
  function renderClientes(container) {
    const derived = computeDerivedMaps(db);
    const loansInfo = db.prestamos.map(p => getLoanComputed(p, derived));

    const clientStats = new Map();
    for (const c of db.clientes) {
      const cLoans = loansInfo.filter(l => l.loan.id_cliente === c.id_cliente);
      clientStats.set(c.id_cliente, {
        totalLoans: cLoans.length,
        activeLoans: cLoans.filter(l => l.loan.devuelto !== 'Sí').length,
        pendingBalance: cLoans.reduce((s, l) => s + l.saldo, 0)
      });
    }

    const q = uiState.clientSearch.trim().toLowerCase();
    const filtered = db.clientes.filter(c => {
      const st = clientStats.get(c.id_cliente);
      if (uiState.clientFilter === 'Unidad' && c.tipo_vivienda !== 'Unidad') return false;
      if (uiState.clientFilter === 'Casa' && c.tipo_vivienda !== 'Casa') return false;
      if (uiState.clientFilter === 'con_prestamo' && (!st || st.activeLoans === 0)) return false;
      if (uiState.clientFilter === 'con_deuda' && (!st || st.pendingBalance <= 0)) return false;

      if (q) {
        const hay = [
          c.nombre_completo,
          c.telefono,
          c.direccion,
          c.torre,
          c.numero_apartamento,
          c.numero_casa,
          c.notas
        ].join(' ').toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    }).sort((a, b) => a.nombre_completo.localeCompare(b.nombre_completo, 'es'));

    container.innerHTML = `
      <div class="page-header">
        <div>
          <h1 class="page-title">Clientes</h1>
          <p class="page-subtitle">Directorio con teléfono, dirección, unidad o casa, torre y apartamento</p>
        </div>
        <button type="button" class="btn btn-lg btn-primary" id="btn-new-client-top">${icon('plus')} Nuevo Cliente</button>
      </div>

      <div class="toolbar">
        <div class="search-wrap">
          <span class="search-icon">${icon('search')}</span>
          <input type="search" id="client-search-input" class="search-input" placeholder="Buscar por nombre, teléfono, dirección, torre o apartamento..." value="${escapeHtml(uiState.clientSearch)}">
        </div>
        <div class="filter-pills">
          <button type="button" class="filter-pill ${uiState.clientFilter === 'todos' ? 'active' : ''}" data-client-filter="todos">Todos (${db.clientes.length})</button>
          <button type="button" class="filter-pill ${uiState.clientFilter === 'Unidad' ? 'active' : ''}" data-client-filter="Unidad">En Unidad (${db.clientes.filter(c => c.tipo_vivienda === 'Unidad').length})</button>
          <button type="button" class="filter-pill ${uiState.clientFilter === 'Casa' ? 'active' : ''}" data-client-filter="Casa">En Casa (${db.clientes.filter(c => c.tipo_vivienda === 'Casa').length})</button>
          <button type="button" class="filter-pill ${uiState.clientFilter === 'con_prestamo' ? 'active' : ''}" data-client-filter="con_prestamo">Con préstamo activo</button>
          <button type="button" class="filter-pill ${uiState.clientFilter === 'con_deuda' ? 'active' : ''}" data-client-filter="con_deuda">Con saldo pendiente</button>
        </div>
      </div>

      ${filtered.length === 0 ? `
        <div class="empty-state">
          <div class="empty-icon-wrap">${icon('users', 'icon-lg')}</div>
          <h2 class="empty-title">${db.clientes.length === 0 ? 'Todavía no hay clientes guardados' : 'No se encontraron clientes'}</h2>
          <p class="empty-text">${db.clientes.length === 0 ? 'Guarda aquí a tus clientes con su dirección, si viven en unidad o casa, su torre y apartamento.' : 'Intenta buscar con otro nombre o quitar los filtros.'}</p>
          <button type="button" class="btn btn-lg btn-primary" id="btn-new-client-empty">${icon('plus')} Nuevo Cliente</button>
        </div>
      ` : `
        <div class="cards-grid-2">
          ${filtered.map(c => {
            const st = clientStats.get(c.id_cliente) || { totalLoans: 0, activeLoans: 0, pendingBalance: 0 };
            const waPhone = formatWhatsAppPhone(c.telefono);
            return `
              <article class="entity-card">
                <div class="entity-top">
                  <div>
                    <h3 class="entity-title">${escapeHtml(c.nombre_completo)}</h3>
                    <p class="entity-meta">
                      <span class="meta-item">${icon('phone', 'icon-sm')} <strong>${escapeHtml(c.telefono || 'Sin teléfono')}</strong></span>
                    </p>
                  </div>
                  <span class="badge ${c.tipo_vivienda === 'Unidad' ? 'badge-info' : 'badge-ok'}">
                    ${c.tipo_vivienda === 'Unidad' ? `${icon('building', 'icon-sm')} Unidad` : `${icon('house', 'icon-sm')} Casa`}
                  </span>
                </div>

                <div class="grouped-well">
                  <div class="address-line">
                    ${icon('pin', 'icon-sm')}
                    <div>
                      <div><strong>Dirección:</strong> ${escapeHtml(c.direccion)}</div>
                      ${c.tipo_vivienda === 'Unidad' ? `
                        <div style="margin-top:3px;color:var(--ink-secondary);">
                          ${escapeHtml(formatAddressPrefix('Torre', c.torre, ['Bloque', 'Interior', 'Int']) || 'Torre no indicada')} ·
                          ${escapeHtml(formatAddressPrefix('Apto', c.numero_apartamento, ['Apartamento', 'Ap']) || 'Apto no indicado')}
                        </div>
                      ` : `
                        <div style="margin-top:3px;color:var(--ink-secondary);">
                          ${escapeHtml(formatAddressPrefix('Casa', c.numero_casa) || 'Número de casa no indicado')}
                        </div>
                      `}
                    </div>
                  </div>
                </div>

                ${c.notas ? `<p style="margin:0;font-size:15px;color:var(--ink-secondary);"><strong>Nota:</strong> ${escapeHtml(c.notas)}</p>` : ''}

                <div class="badges-row">
                  <span class="badge badge-neutral">Préstamos: ${st.totalLoans}</span>
                  ${st.activeLoans > 0 ? `<span class="badge badge-warn">${st.activeLoans} sin devolver</span>` : ''}
                  ${st.pendingBalance > 0 ? `<span class="badge badge-danger">Debe ${formatCOP(st.pendingBalance)}</span>` : (st.totalLoans > 0 ? `<span class="badge badge-ok">Al día</span>` : '')}
                </div>

                <div class="card-actions">
                  <button type="button" class="btn btn-primary" data-action="loan-for-client" data-id="${escapeHtml(c.id_cliente)}">${icon('plus', 'icon-sm')} Prestarle</button>
                  ${waPhone ? `<a class="btn btn-whatsapp" href="https://wa.me/${waPhone}" target="_blank" rel="noopener">${icon('chat', 'icon-sm')} WhatsApp</a>` : ''}
                  ${c.telefono ? `<a class="btn btn-outline" href="tel:${escapeHtml(c.telefono)}">${icon('phone', 'icon-sm')} Llamar</a>` : ''}
                  <button type="button" class="btn btn-outline" data-action="client-history" data-id="${escapeHtml(c.id_cliente)}">${icon('history', 'icon-sm')} Historial</button>
                  <button type="button" class="btn btn-outline" data-action="edit-client" data-id="${escapeHtml(c.id_cliente)}">${icon('edit', 'icon-sm')} Editar</button>
                  <button type="button" class="btn btn-danger-outline" data-action="delete-client" data-id="${escapeHtml(c.id_cliente)}" aria-label="Borrar cliente">${icon('trash', 'icon-sm')}</button>
                </div>
              </article>
            `;
          }).join('')}
        </div>
      `}
    `;

    document.getElementById('btn-new-client-top').addEventListener('click', () => openClientModal());
    const emptyBtn = document.getElementById('btn-new-client-empty');
    if (emptyBtn) emptyBtn.addEventListener('click', () => openClientModal());

    const searchInput = document.getElementById('client-search-input');
    searchInput.addEventListener('input', (e) => {
      uiState.clientSearch = e.target.value;
      const pos = e.target.selectionStart;
      renderClientes(container);
      const nextInput = document.getElementById('client-search-input');
      nextInput.focus();
      nextInput.setSelectionRange(pos, pos);
    });

    container.querySelectorAll('[data-client-filter]').forEach(btn => {
      btn.addEventListener('click', () => {
        uiState.clientFilter = btn.dataset.clientFilter;
        renderClientes(container);
      });
    });

    bindCardActions(container);
  }

  // ---------- VIEW 4: INVENTARIO ----------
  function renderInventario(container) {
    const today = getLocalDateStr();
    const derived = computeDerivedMaps(db, today);
    const totalOwned = db.inventario.reduce((s, i) => s + (Number(i.cantidad_total) || 0), 0);
    const totalOutNow = db.inventario.reduce((s, i) => s + (derived.itemOutNow.get(i.id_articulo) || 0), 0);
    const totalReserved = db.inventario.reduce((s, i) => s + (derived.itemReservedFuture.get(i.id_articulo) || 0), 0);
    const totalAvailToday = Math.max(0, totalOwned - totalOutNow);

    const q = uiState.invSearch.trim().toLowerCase();
    const filtered = db.inventario.filter(item => {
      const outNow = derived.itemOutNow.get(item.id_articulo) || 0;
      const avail = Math.max(0, (Number(item.cantidad_total) || 0) - outNow);
      if (uiState.invOnlyAvail && avail <= 0) return false;
      if (q) {
        const hay = `${item.nombre_articulo} ${item.categoria} ${item.notas}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    const recentMovements = [...db.movimientos_inventario].reverse().slice(0, 25);

    container.innerHTML = `
      <div class="page-header">
        <div>
          <h1 class="page-title">Inventario y Precios</h1>
          <p class="page-subtitle">Controla cuántas unidades tienes, cuántas están prestadas hoy, futuras reservas y su tarifa</p>
        </div>
        <div class="header-cta-row">
          <button type="button" class="btn btn-lg btn-secondary" id="inv-go-agenda">${icon('calendar')} Ver agenda por fechas</button>
          <button type="button" class="btn btn-lg btn-primary" id="btn-new-item-top">${icon('plus')} Agregar Artículo</button>
        </div>
      </div>

      <section class="kpi-grid" style="margin-bottom:22px;">
        <div class="kpi-card">
          <div class="kpi-top">
            <p class="kpi-label">Total de Artículos</p>
            <span class="kpi-icon-chip blue">${icon('chair')}</span>
          </div>
          <p class="kpi-value tabular">${totalOwned}</p>
          <p class="kpi-meta">${db.inventario.length} tipos en catálogo</p>
        </div>
        <div class="kpi-card">
          <div class="kpi-top">
            <p class="kpi-label">Prestadas Hoy</p>
            <span class="kpi-icon-chip amber">${icon('box')}</span>
          </div>
          <p class="kpi-value tabular ${totalOutNow > 0 ? 'money-due' : ''}">${totalOutNow}</p>
          <p class="kpi-meta">${totalReserved > 0 ? `${totalReserved} reservadas para después` : 'En poder de clientes'}</p>
        </div>
        <div class="kpi-card">
          <div class="kpi-top">
            <p class="kpi-label">Disponibles Hoy</p>
            <span class="kpi-icon-chip green">${icon('checkCircle')}</span>
          </div>
          <p class="kpi-value tabular money-ok">${totalAvailToday}</p>
          <p class="kpi-meta">Listas para alquilar hoy</p>
        </div>
      </section>

      <div class="toolbar">
        <div style="display:flex;gap:12px;flex-wrap:wrap;align-items:center;">
          <div class="search-wrap" style="flex:1;min-width:240px;">
            <span class="search-icon">${icon('search')}</span>
            <input type="search" id="inv-search-input" class="search-input" placeholder="Buscar artículo (ej: silla, mesa, mantel)..." value="${escapeHtml(uiState.invSearch)}">
          </div>
          <button type="button" class="filter-pill ${uiState.invOnlyAvail ? 'active' : ''}" id="inv-only-avail-btn">
            ${uiState.invOnlyAvail ? 'Mostrando solo disponibles' : 'Mostrar solo disponibles'}
          </button>
        </div>
      </div>

      <div class="cards-grid-2" style="margin-bottom:28px;">
        ${filtered.map(item => {
          const total = Number(item.cantidad_total) || 0;
          const outNow = derived.itemOutNow.get(item.id_articulo) || 0;
          const reserved = derived.itemReservedFuture.get(item.id_articulo) || 0;
          const avail = Math.max(0, total - outNow);
          const pctAvail = total > 0 ? Math.round((avail / total) * 100) : 0;
          const fillClass = avail === 0 ? 'empty' : (pctAvail <= 30 ? 'low' : '');
          const totalMoves = outNow + reserved;

          return `
            <article class="entity-card">
              <div class="entity-top">
                <div>
                  <h3 class="entity-title">${escapeHtml(item.nombre_articulo)}</h3>
                  <p class="entity-meta">Categoría: <strong>${escapeHtml(item.categoria)}</strong></p>
                </div>
                <span class="badge badge-ok" style="font-size:17px;padding:7px 14px;">
                  ${formatCOP(item.valor_unitario)} <span style="font-weight:500;font-size:14px;">c/u</span>
                </span>
              </div>

              <div class="inv-stats-row">
                <div class="inv-stat-box">
                  <div class="inv-stat-num tabular">${total}</div>
                  <div class="inv-stat-lbl">Total</div>
                </div>
                <div class="inv-stat-box ${outNow > 0 ? 'loaned' : ''}">
                  <div class="inv-stat-num tabular" style="color:${outNow > 0 ? 'var(--apple-amber)' : 'var(--ink-primary)'};">${outNow}</div>
                  <div class="inv-stat-lbl">Prestadas</div>
                </div>
                <div class="inv-stat-box ${avail > 0 ? 'avail' : 'empty'}">
                  <div class="inv-stat-num tabular" style="color:${avail > 0 ? 'var(--apple-green)' : 'var(--apple-red)'};">${avail}</div>
                  <div class="inv-stat-lbl">Disponibles</div>
                </div>
              </div>

              <div class="progress-track" aria-hidden="true">
                <div class="progress-fill ${fillClass}" style="width:${pctAvail}%;"></div>
              </div>

              ${reserved > 0 ? `
                <div>
                  <span class="badge badge-reserved">${icon('calendar', 'icon-sm')} Reservadas para después: ${reserved}</span>
                </div>
              ` : ''}

              ${item.notas ? `<p style="margin:0;font-size:15px;color:var(--ink-secondary);">${escapeHtml(item.notas)}</p>` : ''}

              <div class="card-actions">
                <button type="button" class="btn btn-primary" data-action="edit-item" data-id="${escapeHtml(item.id_articulo)}">${icon('edit', 'icon-sm')} Cambiar Cantidad o Precio</button>
                <button type="button" class="btn ${outNow > 0 ? 'btn-warn' : (reserved > 0 ? 'btn-secondary' : 'btn-outline')}" data-action="view-item-loans" data-id="${escapeHtml(item.id_articulo)}">${icon('eye', 'icon-sm')} Ver Préstamos (${totalMoves})</button>
              </div>
            </article>
          `;
        }).join('')}
      </div>

      <section class="section-block">
        <div class="section-bar">
          <h2 class="section-heading">Historial de Cambios de Inventario y Precios</h2>
        </div>
        <div class="table-wrap">
          <table class="clean-table">
            <thead>
              <tr>
                <th>Fecha</th>
                <th>Artículo</th>
                <th>Cambio</th>
                <th>Cantidad</th>
                <th>Precio</th>
                <th>Motivo</th>
              </tr>
            </thead>
            <tbody>
              ${recentMovements.map(m => {
                const it = derived.itemMap.get(m.id_articulo);
                return `
                  <tr>
                    <td>${formatDateEs(m.fecha)}</td>
                    <td><strong>${escapeHtml(it ? it.nombre_articulo : m.id_articulo)}</strong></td>
                    <td>${escapeHtml(m.tipo_movimiento)}</td>
                    <td class="tabular">${m.cantidad_anterior} → <strong>${m.cantidad_nueva}</strong></td>
                    <td class="tabular">${formatCOP(m.precio_anterior)} → <strong>${formatCOP(m.precio_nuevo)}</strong></td>
                    <td>${escapeHtml(m.motivo || '—')}</td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </section>
    `;

    document.getElementById('inv-go-agenda').addEventListener('click', () => switchTab('agenda'));
    document.getElementById('btn-new-item-top').addEventListener('click', () => openItemModal());
    const searchInput = document.getElementById('inv-search-input');
    searchInput.addEventListener('input', (e) => {
      uiState.invSearch = e.target.value;
      const pos = e.target.selectionStart;
      renderInventario(container);
      const nextInput = document.getElementById('inv-search-input');
      nextInput.focus();
      nextInput.setSelectionRange(pos, pos);
    });
    document.getElementById('inv-only-avail-btn').addEventListener('click', () => {
      uiState.invOnlyAvail = !uiState.invOnlyAvail;
      renderInventario(container);
    });

    bindCardActions(container);
  }

  // ---------- Action Binding ----------
  function bindCardActions(scopeEl) {
    scopeEl.querySelectorAll('[data-action]').forEach(btn => {
      btn.addEventListener('click', () => {
        const action = btn.dataset.action;
        const id = btn.dataset.id;
        if (action === 'pay-loan') openPaymentModal(id);
        else if (action === 'return-loan') openReturnConfirmModal(id);
        else if (action === 'whatsapp-loan') sendWhatsAppReceipt(id);
        else if (action === 'edit-loan') openLoanModal(id);
        else if (action === 'delete-loan') openDeleteLoanConfirm(id);
        else if (action === 'loan-for-client') openLoanModal(null, id);
        else if (action === 'client-history') openClientHistoryModal(id);
        else if (action === 'edit-client') openClientModal(id);
        else if (action === 'delete-client') openDeleteClientConfirm(id);
        else if (action === 'edit-item') openItemModal(id);
        else if (action === 'view-item-loans') openItemLoansModal(id);
      });
    });
  }

  // ---------- MODAL: CLIENTE ----------
  function openClientModal(clientId = null, onSavedCallback = null) {
    const existing = clientId ? db.clientes.find(c => c.id_cliente === clientId) : null;
    let tipo = existing ? existing.tipo_vivienda : 'Casa';

    const bodyHtml = `
      <form id="client-form" class="cards-stack">
        <div class="field-group">
          <label class="field-label" for="cli-nombre">Nombre completo de la persona *</label>
          <input type="text" id="cli-nombre" class="input" required placeholder="Ej: Doña Martha Gómez" value="${escapeHtml(existing?.nombre_completo || '')}">
        </div>

        <div class="field-group">
          <label class="field-label" for="cli-telefono">Teléfono de contacto / WhatsApp *</label>
          <input type="tel" id="cli-telefono" class="input" required placeholder="Ej: 300 456 7890" value="${escapeHtml(existing?.telefono || '')}">
        </div>

        <div class="field-group">
          <label class="field-label" for="cli-direccion">Dirección *</label>
          <input type="text" id="cli-direccion" class="input" required placeholder="Ej: Calle 45 # 21-15, Barrio La Floresta" value="${escapeHtml(existing?.direccion || '')}">
        </div>

        <div class="field-group">
          <span class="field-label">¿Vive en Unidad o en Casa? *</span>
          <div class="choice-row">
            <button type="button" class="choice-btn ${tipo === 'Casa' ? 'selected' : ''}" id="cli-tipo-casa">${icon('house', 'icon-sm')} Es Casa</button>
            <button type="button" class="choice-btn ${tipo === 'Unidad' ? 'selected' : ''}" id="cli-tipo-unidad">${icon('building', 'icon-sm')} Es Unidad / Conjunto</button>
          </div>
        </div>

        <div id="cli-unidad-fields" class="form-grid-2" style="${tipo === 'Unidad' ? '' : 'display:none;'}">
          <div class="field-group">
            <label class="field-label" for="cli-torre">Torre o Bloque</label>
            <input type="text" id="cli-torre" class="input" placeholder="Ej: Torre 3" value="${escapeHtml(existing?.torre || '')}">
          </div>
          <div class="field-group">
            <label class="field-label" for="cli-apto">Número de Apartamento</label>
            <input type="text" id="cli-apto" class="input" placeholder="Ej: 502" value="${escapeHtml(existing?.numero_apartamento || '')}">
          </div>
        </div>

        <div id="cli-casa-fields" class="field-group" style="${tipo === 'Casa' ? '' : 'display:none;'}">
          <label class="field-label" for="cli-casa">Número de Casa o referencia</label>
          <input type="text" id="cli-casa" class="input" placeholder="Ej: Casa 14 o segundo piso puerta café" value="${escapeHtml(existing?.numero_casa || '')}">
        </div>

        <div class="field-group">
          <label class="field-label" for="cli-notas">Notas adicionales (opcional)</label>
          <textarea id="cli-notas" class="textarea" placeholder="Ej: Llamar antes de llegar, dejar en portería...">${escapeHtml(existing?.notas || '')}</textarea>
        </div>
      </form>
    `;

    const footerHtml = `
      <button type="button" class="btn btn-outline" id="cli-cancel">Cancelar</button>
      <button type="button" class="btn btn-lg btn-primary" id="cli-save">${icon('check')} Guardar Cliente</button>
    `;

    openModal(existing ? 'Editar Cliente' : 'Nuevo Cliente', bodyHtml, footerHtml);

    const btnCasa = document.getElementById('cli-tipo-casa');
    const btnUnidad = document.getElementById('cli-tipo-unidad');
    const boxCasa = document.getElementById('cli-casa-fields');
    const boxUnidad = document.getElementById('cli-unidad-fields');

    function setTipo(nextTipo) {
      tipo = nextTipo;
      btnCasa.classList.toggle('selected', tipo === 'Casa');
      btnUnidad.classList.toggle('selected', tipo === 'Unidad');
      boxCasa.style.display = tipo === 'Casa' ? '' : 'none';
      boxUnidad.style.display = tipo === 'Unidad' ? '' : 'none';
    }

    btnCasa.addEventListener('click', () => setTipo('Casa'));
    btnUnidad.addEventListener('click', () => setTipo('Unidad'));
    document.getElementById('cli-cancel').addEventListener('click', closeModal);

    document.getElementById('cli-save').addEventListener('click', () => {
      const nombre = document.getElementById('cli-nombre').value.trim();
      const telefono = document.getElementById('cli-telefono').value.trim();
      const direccion = document.getElementById('cli-direccion').value.trim();
      const torre = document.getElementById('cli-torre').value.trim();
      const apto = document.getElementById('cli-apto').value.trim();
      const casa = document.getElementById('cli-casa').value.trim();
      const notas = document.getElementById('cli-notas').value.trim();

      if (!nombre) return showToast('Por favor escribe el nombre de la persona.', 'warn');
      if (!telefono) return showToast('Por favor escribe el teléfono de contacto.', 'warn');
      if (!direccion) return showToast('Por favor escribe la dirección.', 'warn');

      if (existing) {
        existing.nombre_completo = nombre;
        existing.telefono = telefono;
        existing.direccion = direccion;
        existing.tipo_vivienda = tipo;
        existing.torre = tipo === 'Unidad' ? torre : '';
        existing.numero_apartamento = tipo === 'Unidad' ? apto : '';
        existing.numero_casa = tipo === 'Casa' ? casa : '';
        existing.notas = notas;
        existing.updated_at = new Date().toISOString();
        saveDatabase(db);
        showToast('Cliente actualizado correctamente.');
        closeModal();
        renderAll();
      } else {
        const newCli = {
          id_cliente: nextId('CLI', db.clientes, 'id_cliente'),
          nombre_completo: nombre,
          telefono,
          direccion,
          tipo_vivienda: tipo,
          torre: tipo === 'Unidad' ? torre : '',
          numero_apartamento: tipo === 'Unidad' ? apto : '',
          numero_casa: tipo === 'Casa' ? casa : '',
          notas,
          fecha_registro: getLocalDateStr(),
          activo: 'Sí',
          updated_at: new Date().toISOString()
        };
        db.clientes.push(newCli);
        saveDatabase(db);
        showToast(`Cliente "${nombre}" guardado.`);
        closeModal();
        if (onSavedCallback) onSavedCallback(newCli.id_cliente);
        else renderAll();
      }
    });
  }

  function openClientHistoryModal(clientId) {
    const client = db.clientes.find(c => c.id_cliente === clientId);
    if (!client) return;
    const derived = computeDerivedMaps(db);
    const cLoans = db.prestamos
      .filter(p => p.id_cliente === clientId)
      .map(p => getLoanComputed(p, derived))
      .reverse();

    const totalGastado = cLoans.reduce((s, l) => s + l.total, 0);
    const totalSaldo = cLoans.reduce((s, l) => s + l.saldo, 0);

    const bodyHtml = `
      <div class="grouped-well">
        <div><strong>${escapeHtml(client.nombre_completo)}</strong> (${escapeHtml(client.tipo_vivienda)})</div>
        <div style="color:var(--ink-secondary);font-size:15.5px;margin-top:4px;">${escapeHtml(client.telefono)} · ${escapeHtml(formatAddressFull(client))}</div>
      </div>

      <div class="money-strip" style="border-top:none;padding-top:0;">
        <div>
          <div class="money-cell-label">Total préstamos</div>
          <div class="money-cell-val tabular">${cLoans.length}</div>
        </div>
        <div>
          <div class="money-cell-label">Total alquilado</div>
          <div class="money-cell-val tabular">${formatCOP(totalGastado)}</div>
        </div>
        <div>
          <div class="money-cell-label">Saldo pendiente</div>
          <div class="money-cell-val tabular" style="color:${totalSaldo > 0 ? 'var(--apple-red)' : 'var(--apple-green)'};">${formatCOP(totalSaldo)}</div>
        </div>
      </div>

      ${cLoans.length === 0 ? `
        <div class="inline-info">Este cliente aún no ha realizado alquileres.</div>
      ` : `
        <div class="cards-stack">
          ${cLoans.map(info => `
            <div class="grouped-well">
              <div style="display:flex;justify-content:space-between;flex-wrap:wrap;gap:8px;margin-bottom:6px;">
                <strong>${formatDateEs(info.loan.fecha_prestamo)}${info.diasCobrados > 1 ? ` · ${info.diasCobrados} días` : ''}</strong>
                <span>${info.loan.devuelto === 'Sí' ? 'Devuelto' : 'Sin devolver'} · ${info.estadoPago}</span>
              </div>
              <div style="font-size:15.5px;color:var(--ink-secondary);">
                ${info.displayLines.map(l => `${l.cantidad}× ${escapeHtml(l.nombre_articulo)}`).join(', ')}
                ${info.loan.tuvo_transporte === 'Sí' ? ` + Transporte (${formatCOP(info.transporte)})` : ''}
              </div>
              <div style="margin-top:6px;font-weight:700;">
                Total: ${formatCOP(info.total)} · Pagado: ${formatCOP(info.pagado)} · Saldo: ${formatCOP(info.saldo)}
              </div>
            </div>
          `).join('')}
        </div>
      `}
    `;

    openModal('Historial del Cliente', bodyHtml, `
      <button type="button" class="btn btn-outline" id="hist-close">Cerrar</button>
      <button type="button" class="btn btn-primary" id="hist-new-loan">${icon('plus', 'icon-sm')} Nuevo Préstamo para este Cliente</button>
    `);
    document.getElementById('hist-close').addEventListener('click', closeModal);
    document.getElementById('hist-new-loan').addEventListener('click', () => openLoanModal(null, client.id_cliente));
  }

  function openDeleteClientConfirm(clientId) {
    const client = db.clientes.find(c => c.id_cliente === clientId);
    if (!client) return;
    const hasLoans = db.prestamos.some(p => p.id_cliente === clientId);
    if (hasLoans) {
      openModal('No se puede borrar este cliente', `
        <div class="inline-warning">
          <strong>${escapeHtml(client.nombre_completo)}</strong> tiene préstamos registrados en el historial. Para no perder las cuentas, primero debes borrar sus préstamos o editar sus datos si cambiaron.
        </div>
      `, `<button type="button" class="btn btn-primary" id="del-cli-ok">Entendido</button>`);
      document.getElementById('del-cli-ok').addEventListener('click', closeModal);
      return;
    }

    openModal('Borrar Cliente', `
      <p style="margin:0;">¿Estás segura de borrar a <strong>${escapeHtml(client.nombre_completo)}</strong>?</p>
    `, `
      <button type="button" class="btn btn-outline" id="del-cli-cancel">Cancelar</button>
      <button type="button" class="btn btn-danger" id="del-cli-confirm">Sí, borrar cliente</button>
    `);
    document.getElementById('del-cli-cancel').addEventListener('click', closeModal);
    document.getElementById('del-cli-confirm').addEventListener('click', () => {
      db.clientes = db.clientes.filter(c => c.id_cliente !== clientId);
      recordDeletion(db, 'clientes', clientId);
      saveDatabase(db);
      showToast('Cliente eliminado.');
      closeModal();
      renderAll();
    });
  }

  // ---------- MODAL: PRESTAMO ----------
  function openLoanModal(loanId = null, preselectedClientId = null, initialDates = null) {
    const existingLoan = loanId ? db.prestamos.find(p => p.id_prestamo === loanId) : null;
    const derived = computeDerivedMaps(db);
    const existingComputed = existingLoan ? getLoanComputed(existingLoan, derived) : null;
    const today = getLocalDateStr();
    const excludeLoanId = existingLoan ? existingLoan.id_prestamo : null;

    let selectedClientId = existingLoan ? existingLoan.id_cliente : (preselectedClientId || (db.clientes[0]?.id_cliente || ''));
    let showInlineClient = db.clientes.length === 0;
    let inlineClientTipo = 'Casa';

    const chairItems = db.inventario.filter(i => i.categoria === 'Sillas');
    const activeChairItems = chairItems.filter(i => i.activo !== 'No');
    const effectiveChairItems = activeChairItems.length > 0 ? activeChairItems : chairItems;
    const existingChairLines = existingComputed ? existingComputed.lines.filter(l => l.categoria === 'Sillas') : [];
    const existingChairQty = existingChairLines.reduce((s, l) => s + (Number(l.cantidad) || 0), 0);
    const chairCatalogPrice = Number((effectiveChairItems[0] || chairItems[0])?.valor_unitario) || 0;
    const chairUnitPrice = existingChairQty > 0
      ? Math.round(existingChairLines.reduce((s, l) => s + l.subtotal, 0) / existingChairQty)
      : chairCatalogPrice;

    const catalogEntries = [];
    const itemSelection = {};
    let chairsEntryAdded = false;

    for (const item of db.inventario) {
      if (item.categoria === 'Sillas') {
        if (!chairsEntryAdded && (activeChairItems.length > 0 || existingChairQty > 0)) {
          chairsEntryAdded = true;
          catalogEntries.push({
            key: 'GRP-SILLAS',
            label: 'Sillas',
            isGroup: true,
            items: effectiveChairItems,
            catalogPrice: chairCatalogPrice
          });
          itemSelection['GRP-SILLAS'] = {
            qty: existingChairQty,
            unitPrice: chairUnitPrice
          };
        }
      } else {
        const existingLine = existingComputed?.lines.find(l => l.id_articulo === item.id_articulo);
        const qty = existingLine ? Number(existingLine.cantidad) : 0;
        if (item.activo !== 'No' || qty > 0) {
          catalogEntries.push({
            key: item.id_articulo,
            label: item.nombre_articulo,
            isGroup: false,
            items: [item],
            catalogPrice: Number(item.valor_unitario) || 0
          });
          itemSelection[item.id_articulo] = {
            qty,
            unitPrice: existingLine ? Number(existingLine.valor_unitario_aplicado) : Number(item.valor_unitario)
          };
        }
      }
    }

    let fechaPrestamo = existingLoan
      ? existingLoan.fecha_prestamo
      : ((initialDates && initialDates.fechaPrestamo) || today);
    let fechaDevolucion = existingLoan
      ? existingLoan.fecha_devolucion
      : ((initialDates && initialDates.fechaDevolucion) || addDaysStr(fechaPrestamo, 1));
    if (!existingLoan && fechaDevolucion < fechaPrestamo) {
      fechaDevolucion = fechaPrestamo;
    }

    function getCurrentRangeAvail() {
      const endStr = fechaDevolucion >= fechaPrestamo ? fechaDevolucion : fechaPrestamo;
      return getRangeAvailability(db, fechaPrestamo, endStr, { todayStr: today, excludeLoanId });
    }

    function getEntryAvail(entry, rangeAvail = null) {
      const ra = rangeAvail || getCurrentRangeAvail();
      if (entry.isGroup) {
        return ra.sillasSummary ? ra.sillasSummary.available : 0;
      }
      const st = ra.byItem.get(entry.key);
      return st ? st.available : (Number(entry.items[0]?.cantidad_total) || 0);
    }

    function renderLoanAvailBannerHtml(ra) {
      if (fechaDevolucion < fechaPrestamo) {
        return `<div class="inline-warning">${icon('alert', 'icon-sm')} La fecha de devolución es anterior a la entrega. Ajusta las fechas para revisar disponibilidad real.</div>`;
      }

      const conflicts = [];
      const sameDayNotes = [];
      for (const entry of catalogEntries) {
        const sel = itemSelection[entry.key];
        const qty = Number(sel && sel.qty) || 0;
        const st = entry.isGroup ? ra.sillasSummary : ra.byItem.get(entry.key);
        const avail = st ? st.available : (Number(entry.items[0]?.cantidad_total) || 0);
        const retOnStart = st ? st.returningOnStart : 0;
        const availIfRet = st ? st.availableIfReturned : avail;

        if (qty > 0 && qty > avail) {
          if (retOnStart > 0 && qty <= availIfRet) {
            sameDayNotes.push(`${entry.label}: pides ${qty}; hay ${avail} fijas y regresan ${retOnStart} el ${formatDateEs(fechaPrestamo)} (hasta ${availIfRet} si las entregan antes).`);
          } else {
            conflicts.push(`${entry.label}: pides ${qty}, pero solo quedan ${avail} disponibles en estas fechas${retOnStart > 0 ? ` (regresan ${retOnStart} ese día, máx. ${availIfRet})` : ''}.`);
          }
        } else if (retOnStart > 0) {
          sameDayNotes.push(`${entry.label}: ${avail} fijas + ${retOnStart} que devuelven el mismo ${formatDateEs(fechaPrestamo)} (hasta ${availIfRet}).`);
        }
      }

      const reserveTag = fechaPrestamo > today
        ? `<div style="margin-bottom:6px;"><span class="badge badge-reserved">${icon('calendar', 'icon-sm')} Reserva futura para el ${formatDateEs(fechaPrestamo)} (sigue libre hoy mientras no se crucen las fechas)</span></div>`
        : '';

      const overlapDetails = ra.overlappingLoans.length > 0
        ? `<div style="margin-top:6px;font-size:13.5px;opacity:0.9;">
            <strong>Movimientos en paralelo (${ra.overlappingLoans.length}):</strong>
            ${ra.overlappingLoans.slice(0, 3).map(ol => {
              const tag = ol.status === 'atrasado' ? 'Atrasado' : (ol.status === 'reservado' ? 'Reserva' : 'En préstamo');
              const retTag = ol.isReturningOnStart ? ' · devuelve este día' : ` · dev. ${formatDateEs(ol.loanEnd)}`;
              return `${escapeHtml(ol.client?.nombre_completo || 'Cliente')} (${tag}${retTag})`;
            }).join(' · ')}${ra.overlappingLoans.length > 3 ? ` · y ${ra.overlappingLoans.length - 3} más` : ''}
          </div>`
        : '';

      if (conflicts.length > 0 || sameDayNotes.length > 0) {
        return `
          ${reserveTag}
          <div class="inline-warning" style="font-size:14.5px;line-height:1.45;">
            ${conflicts.map(c => `<div>${icon('alert', 'icon-sm')} <strong>${escapeHtml(c)}</strong></div>`).join('')}
            ${sameDayNotes.map(n => `<div>${icon('clock', 'icon-sm')} ${escapeHtml(n)}</div>`).join('')}
            ${overlapDetails}
          </div>
        `;
      }

      if (ra.overlappingLoans.length > 0) {
        return `
          ${reserveTag}
          <div class="inline-info" style="font-size:14.5px;line-height:1.45;">
            <div>${icon('checkCircle', 'icon-sm')} Hay disponibilidad en estas fechas del <strong>${formatDateEs(fechaPrestamo)}</strong> al <strong>${formatDateEs(fechaDevolucion)}</strong> (otros alquileres ya descontados arriba).</div>
            ${overlapDetails}
          </div>
        `;
      }

      return `
        ${reserveTag}
        <div class="inline-info" style="font-size:14.5px;">
          ${icon('checkCircle', 'icon-sm')} Todo el inventario está 100% libre del <strong>${formatDateEs(fechaPrestamo)}</strong> al <strong>${formatDateEs(fechaDevolucion)}</strong>.
        </div>
      `;
    }

    let diasFechas = countCalendarDaysInclusive(fechaPrestamo, fechaDevolucion);
    let diasCobrados = existingLoan
      ? getLoanPricingBreakdown(existingLoan, 0).diasCobrados
      : diasFechas;
    let totalManual = existingLoan
      && existingLoan.total_manual !== undefined
      && existingLoan.total_manual !== null
      && existingLoan.total_manual !== ''
      && Number.isFinite(Number(existingLoan.total_manual))
      ? Math.max(0, Number(existingLoan.total_manual))
      : null;

    let tuvoTransporte = existingLoan ? existingLoan.tuvo_transporte : 'No';
    let costoTransporte = existingLoan ? (Number(existingLoan.costo_transporte) || 0) : 0;
    let devuelto = existingLoan ? existingLoan.devuelto : 'No';

    const existingPaymentsSum = existingComputed ? existingComputed.pagado : 0;
    let payMode = 'Pendiente';
    if (existingComputed) {
      if (existingComputed.estadoPago === 'Pagado') payMode = 'Pagado';
      else if (existingComputed.estadoPago === 'Abonado') payMode = 'Abonado';
    }
    let abonoAmount = payMode === 'Abonado' ? existingPaymentsSum : 0;
    let payMethod = 'Efectivo';
    let observaciones = existingLoan?.observaciones || '';
    const inlineDraft = { nombre: '', tel: '', dir: '', torre: '', apto: '', numcasa: '' };
    let hasRenderedLoanModal = false;

    function computeModalTotals() {
      let dailySub = 0;
      for (const entry of catalogEntries) {
        const sel = itemSelection[entry.key];
        if (sel) dailySub += (Number(sel.qty) || 0) * (Number(sel.unitPrice) || 0);
      }
      const dias = Math.max(1, Math.round(Number(diasCobrados) || 1));
      const sub = dailySub * dias;
      const transp = tuvoTransporte === 'Sí' ? (Number(costoTransporte) || 0) : 0;
      const totalSugerido = sub + transp;
      const total = totalManual !== null ? totalManual : totalSugerido;
      return { dailySub, dias, sub, transp, totalSugerido, total };
    }

    function renderQuickDayChoicesHtml() {
      if (diasFechas <= 1) {
        return `<span class="field-hint">Alquiler de 1 día (puedes ajustar con − o +)</span>`;
      }
      const choices = Array.from({ length: Math.min(diasFechas, 5) }, (_, idx) => idx + 1);
      return `
        <div class="filter-pills" style="margin-top:2px;">
          ${choices.map(d => `
            <button type="button" class="filter-pill ${diasCobrados === d ? 'active' : ''}" data-pick-dias="${d}">
              ${d} ${d === 1 ? 'día' : 'días'}${d === diasFechas ? ' (todos)' : ''}
            </button>
          `).join('')}
        </div>
      `;
    }

    function renderLoanModalContent() {
      const clientsSorted = [...db.clientes].sort((a, b) => a.nombre_completo.localeCompare(b.nombre_completo, 'es'));
      const selectedClient = db.clientes.find(c => c.id_cliente === selectedClientId);
      const modalRangeAvail = getCurrentRangeAvail();

      const itemsHtml = catalogEntries.map(entry => {
        const sel = itemSelection[entry.key];
        const avail = getEntryAvail(entry, modalRangeAvail);
        const lineDailySub = sel.qty * sel.unitPrice;
        const exceeds = sel.qty > avail;

        return `
          <div class="calc-item-row ${sel.qty > 0 ? 'has-qty' : ''}" data-calc-row="${escapeHtml(entry.key)}" data-avail="${avail}">
            <div style="flex:1;min-width:210px;">
              <div style="font-weight:700;font-size:18px;">${escapeHtml(entry.label)}</div>
              <div style="font-size:14.5px;color:var(--ink-secondary);font-weight:500;" data-price-meta="${escapeHtml(entry.key)}">
                ${formatCOP(sel.unitPrice)} c/u · día ·
                <span style="color:${avail > 0 ? 'var(--apple-green)' : 'var(--apple-red)'};font-weight:600;">Disponibles: ${avail}</span>
                ${sel.unitPrice !== entry.catalogPrice ? `<button type="button" class="btn btn-sm btn-outline" style="min-height:30px;padding:2px 8px;margin-left:6px;" data-use-current-price="${escapeHtml(entry.key)}">Usar tarifa actual (${formatCOP(entry.catalogPrice)})</button>` : ''}
              </div>
              <div data-qty-warn="${escapeHtml(entry.key)}" style="color:var(--apple-red);font-size:14px;font-weight:600;margin-top:4px;${exceeds ? '' : 'display:none;'}">
                ${exceeds ? `Ojo: pides ${sel.qty} pero solo hay ${avail} disponibles en estas fechas` : ''}
              </div>
            </div>

            <div class="qty-stepper">
              <button type="button" class="qty-btn" data-qty-minus="${escapeHtml(entry.key)}" aria-label="Restar ${escapeHtml(entry.label)}">−</button>
              <input type="number" min="0" step="1" class="qty-input tabular" data-qty-input="${escapeHtml(entry.key)}" value="${sel.qty}" aria-label="Cantidad de ${escapeHtml(entry.label)}">
              <button type="button" class="qty-btn" data-qty-plus="${escapeHtml(entry.key)}" aria-label="Sumar ${escapeHtml(entry.label)}">+</button>
            </div>

            <div style="min-width:115px;text-align:right;font-weight:700;font-size:19px;" class="tabular" data-line-sub="${escapeHtml(entry.key)}">
              ${formatCOP(lineDailySub)}<span style="display:block;font-size:12.5px;font-weight:500;color:var(--ink-tertiary);">por día</span>
            </div>
          </div>
        `;
      }).join('');

      const totalsPreview = computeModalTotals();

      const bodyHtml = `
        <div class="cards-stack">
          <section class="step-section">
            <h3 class="step-heading"><span class="step-num">1</span> ¿Quién alquila?</h3>

            <div style="display:flex;gap:10px;flex-wrap:wrap;align-items:flex-end;">
              <div class="field-group" style="flex:1;min-width:240px;">
                <label class="field-label" for="loan-client-select">Selecciona un cliente guardado</label>
                <select id="loan-client-select" class="select" ${clientsSorted.length === 0 ? 'disabled' : ''}>
                  ${clientsSorted.length === 0 ? '<option value="">-- Aún no hay clientes --</option>' : ''}
                  ${clientsSorted.map(c => `
                    <option value="${escapeHtml(c.id_cliente)}" ${c.id_cliente === selectedClientId ? 'selected' : ''}>
                      ${escapeHtml(c.nombre_completo)} — ${escapeHtml(c.telefono)} (${c.tipo_vivienda})
                    </option>
                  `).join('')}
                </select>
              </div>
              <button type="button" class="btn btn-secondary" id="btn-toggle-inline-client">
                ${showInlineClient ? 'Cerrar nuevo cliente' : `${icon('userPlus', 'icon-sm')} Cliente Nuevo`}
              </button>
            </div>

            ${selectedClient && !showInlineClient ? `
              <div class="grouped-well" style="background:var(--bg-surface);">
                <div><strong>${escapeHtml(selectedClient.nombre_completo)}</strong> · ${escapeHtml(selectedClient.telefono)}</div>
                <div style="color:var(--ink-secondary);font-size:15.5px;margin-top:3px;"><strong>${selectedClient.tipo_vivienda}:</strong> ${escapeHtml(formatAddressFull(selectedClient))}</div>
              </div>
            ` : ''}

            <div id="inline-client-box" style="background:var(--bg-surface);border:1.5px solid var(--apple-blue);border-radius:14px;padding:16px;display:${showInlineClient ? 'flex' : 'none'};flex-direction:column;gap:12px;">
              <strong style="color:var(--apple-blue);">Crear Cliente Nuevo Rápido</strong>
              <div class="form-grid-2">
                <div class="field-group">
                  <label class="field-label" for="in-cli-nombre">Nombre completo *</label>
                  <input type="text" id="in-cli-nombre" class="input" placeholder="Ej: Don Carlos Ruiz" value="${escapeHtml(inlineDraft.nombre)}">
                </div>
                <div class="field-group">
                  <label class="field-label" for="in-cli-tel">Teléfono *</label>
                  <input type="tel" id="in-cli-tel" class="input" placeholder="Ej: 311 222 3344" value="${escapeHtml(inlineDraft.tel)}">
                </div>
              </div>
              <div class="field-group">
                <label class="field-label" for="in-cli-dir">Dirección *</label>
                <input type="text" id="in-cli-dir" class="input" placeholder="Ej: Carrera 80 # 32-10" value="${escapeHtml(inlineDraft.dir)}">
              </div>
              <div class="choice-row">
                <button type="button" class="choice-btn ${inlineClientTipo === 'Casa' ? 'selected' : ''}" id="in-cli-casa-btn">${icon('house', 'icon-sm')} Casa</button>
                <button type="button" class="choice-btn ${inlineClientTipo === 'Unidad' ? 'selected' : ''}" id="in-cli-unidad-btn">${icon('building', 'icon-sm')} Unidad / Conjunto</button>
              </div>
              <div id="in-cli-unidad-wrap" class="form-grid-2" style="${inlineClientTipo === 'Unidad' ? '' : 'display:none;'}">
                <div class="field-group">
                  <label class="field-label" for="in-cli-torre">Torre / Bloque</label>
                  <input type="text" id="in-cli-torre" class="input" placeholder="Ej: Torre 2" value="${escapeHtml(inlineDraft.torre)}">
                </div>
                <div class="field-group">
                  <label class="field-label" for="in-cli-apto">Apartamento</label>
                  <input type="text" id="in-cli-apto" class="input" placeholder="Ej: 401" value="${escapeHtml(inlineDraft.apto)}">
                </div>
              </div>
              <div id="in-cli-casa-wrap" class="field-group" style="${inlineClientTipo === 'Casa' ? '' : 'display:none;'}">
                <label class="field-label" for="in-cli-numcasa">Número de Casa / ref.</label>
                <input type="text" id="in-cli-numcasa" class="input" placeholder="Ej: Casa 5" value="${escapeHtml(inlineDraft.numcasa)}">
              </div>
              <button type="button" class="btn btn-primary" id="btn-save-inline-client">${icon('check', 'icon-sm')} Guardar y usar este cliente</button>
            </div>
          </section>

          <section class="step-section">
            <h3 class="step-heading"><span class="step-num">2</span> ¿Qué artículos lleva?</h3>
            <p class="field-hint" style="margin:0;">El valor de cada fila es por día y en el paso 3 y 4 se multiplica por los días del préstamo.</p>
            <div class="cards-stack" style="gap:10px;">
              ${itemsHtml}
            </div>
          </section>

          <section class="step-section">
            <h3 class="step-heading"><span class="step-num">3</span> Fechas y Transporte</h3>
            <div class="form-grid-2">
              <div class="field-group">
                <label class="field-label" for="loan-fecha-inicio">Fecha del préstamo *</label>
                <input type="date" id="loan-fecha-inicio" class="input" value="${escapeHtml(fechaPrestamo)}">
              </div>
              <div class="field-group">
                <label class="field-label" for="loan-fecha-dev">Fecha de devolución *</label>
                <input type="date" id="loan-fecha-dev" class="input" value="${escapeHtml(fechaDevolucion)}">
                <div class="filter-pills" style="margin-top:4px;">
                  <button type="button" class="filter-pill ${fechaDevolucion === addDaysStr(fechaPrestamo, 0) ? 'active' : ''}" data-quick-days="0">Hoy (1 día)</button>
                  <button type="button" class="filter-pill ${fechaDevolucion === addDaysStr(fechaPrestamo, 1) ? 'active' : ''}" data-quick-days="1">Mañana (2 días)</button>
                  <button type="button" class="filter-pill ${fechaDevolucion === addDaysStr(fechaPrestamo, 2) ? 'active' : ''}" data-quick-days="2">En 2 días (3 días)</button>
                  <button type="button" class="filter-pill ${fechaDevolucion === addDaysStr(fechaPrestamo, 3) ? 'active' : ''}" data-quick-days="3">En 3 días (4 días)</button>
                </div>
              </div>
            </div>

            <div class="days-billing-card">
              <div class="days-billing-head">
                <div>
                  <div style="font-weight:700;font-size:17px;">
                    Duración según fechas: <span style="color:var(--apple-blue);" id="calc-dias-fechas-lbl">${diasFechas} ${diasFechas === 1 ? 'día' : 'días'}</span>
                  </div>
                  <div class="field-hint" id="calc-dias-fechas-hint" style="margin-top:2px;">
                    ${fechaDevolucion < fechaPrestamo
                      ? '<span style="color:var(--apple-red);font-weight:600;">Ojo: la fecha de devolución es anterior al préstamo</span>'
                      : `Del ${formatDateEs(fechaPrestamo)} al ${formatDateEs(fechaDevolucion)} (contando ambos días)`}
                  </div>
                </div>
              </div>

              <div class="days-billing-controls">
                <div class="field-group" style="flex:1;min-width:210px;">
                  <span class="field-label">¿Cuántos días le vas a cobrar?</span>
                  <div id="quick-day-choices-container">
                    ${renderQuickDayChoicesHtml()}
                  </div>
                </div>

                <div class="qty-stepper" aria-label="Días a cobrar">
                  <button type="button" class="qty-btn" id="btn-dias-minus" aria-label="Restar un día">−</button>
                  <input type="number" min="1" step="1" class="qty-input tabular" id="loan-dias-input" value="${diasCobrados}" aria-label="Días a cobrar">
                  <button type="button" class="qty-btn" id="btn-dias-plus" aria-label="Sumar un día">+</button>
                </div>
              </div>

              <div id="dias-custom-note" class="inline-info" style="padding:8px 12px;font-size:14.5px;${diasCobrados !== diasFechas ? '' : 'display:none;'}">
                ${diasCobrados < diasFechas
                  ? `Se los lleva ${diasFechas} ${diasFechas === 1 ? 'día' : 'días'}, pero solo cobrarás <strong>${diasCobrados} ${diasCobrados === 1 ? 'día' : 'días'}</strong>.`
                  : `Cobrando <strong>${diasCobrados} ${diasCobrados === 1 ? 'día' : 'días'}</strong> (las fechas marcan ${diasFechas} ${diasFechas === 1 ? 'día' : 'días'}).`}
              </div>
            </div>

            <div id="loan-avail-banner">${renderLoanAvailBannerHtml(modalRangeAvail)}</div>

            <div class="field-group">
              <span class="field-label">¿Se cobra transporte o domicilio?</span>
              <div class="choice-row">
                <button type="button" class="choice-btn ${tuvoTransporte === 'No' ? 'selected' : ''}" id="transp-no">No hubo transporte</button>
                <button type="button" class="choice-btn ${tuvoTransporte === 'Sí' ? 'selected' : ''}" id="transp-si">${icon('truck', 'icon-sm')} Sí hubo transporte</button>
              </div>
            </div>

            <div id="transp-cost-wrap" class="field-group" style="${tuvoTransporte === 'Sí' ? '' : 'display:none;'}">
              <label class="field-label" for="loan-transp-cost">Costo del transporte ($ pesos colombianos)</label>
              <input type="number" min="0" step="500" id="loan-transp-cost" class="input tabular" value="${costoTransporte}" placeholder="Ej: 15000">
            </div>
          </section>

          <section class="step-section">
            <h3 class="step-heading"><span class="step-num">4</span> ${existingLoan ? 'Total, Cobro y Devolución' : 'Total y Cobro'}</h3>

            <div class="receipt-box">
              <div class="receipt-line">
                <span>Artículos por día</span>
                <span class="tabular" id="calc-daily-lbl">$ 0</span>
              </div>
              <div class="receipt-line">
                <span>Días a cobrar</span>
                <span class="tabular" id="calc-days-lbl">1 día</span>
              </div>
              <div class="receipt-line">
                <span>Subtotal artículos (<span id="calc-days-mult-lbl">1 día</span>)</span>
                <span class="tabular" id="calc-subtotal-lbl">$ 0</span>
              </div>
              <div class="receipt-line">
                <span>Transporte</span>
                <span class="tabular" id="calc-transp-lbl">$ 0</span>
              </div>
              <div class="receipt-line" id="calc-suggested-row" style="${totalManual !== null && totalManual !== totalsPreview.totalSugerido ? '' : 'display:none;'}">
                <span>Total sugerido</span>
                <span style="display:inline-flex;align-items:center;gap:8px;flex-wrap:wrap;">
                  <span class="tabular" id="calc-suggested-lbl" style="text-decoration:line-through;color:var(--ink-tertiary);">$ 0</span>
                  <button type="button" class="btn btn-sm btn-secondary" id="btn-reset-total-manual" style="min-height:30px;padding:3px 10px;">Usar sugerido</button>
                </span>
              </div>
              <div class="receipt-total-edit">
                <div class="receipt-total-label-wrap">
                  <label class="receipt-total-label" for="loan-total-input">Total a cobrar ($)</label>
                  <span class="field-hint" id="calc-total-hint">Calculado automáticamente · editable si deseas ajustar el valor</span>
                </div>
                <div class="receipt-total-input-wrap">
                  <span class="currency-prefix">$</span>
                  <input type="number" min="0" step="500" id="loan-total-input" class="input tabular receipt-total-input" value="${totalsPreview.total}" aria-label="Total a cobrar en pesos">
                </div>
              </div>
            </div>

            ${existingLoan && existingComputed.payments.length > 0 ? `
              <div class="inline-info">
                <strong>Cobros ya registrados:</strong> ${formatCOP(existingPaymentsSum)}
                (${existingComputed.payments.length} ${existingComputed.payments.length === 1 ? 'registro' : 'registros'}).
                Si el cliente dio un nuevo abono, puedes anotarlo desde "Anotar Abono / Cobro" en la tarjeta del préstamo.
              </div>
            ` : `
              <div class="field-group">
                <span class="field-label">Estado del cobro</span>
                <div class="choice-row">
                  <button type="button" class="choice-btn ${payMode === 'Pendiente' ? 'selected' : ''}" data-pay-mode="Pendiente">${icon('clock', 'icon-sm')} Pendiente</button>
                  <button type="button" class="choice-btn ${payMode === 'Abonado' ? 'selected' : ''}" data-pay-mode="Abonado">${icon('wallet', 'icon-sm')} Abonó</button>
                  <button type="button" class="choice-btn ${payMode === 'Pagado' ? 'selected' : ''}" data-pay-mode="Pagado">${icon('checkCircle', 'icon-sm')} Pagado completo</button>
                </div>
              </div>

              <div id="abono-fields-wrap" class="form-grid-2" style="${payMode === 'Abonado' ? '' : 'display:none;'}">
                <div class="field-group">
                  <label class="field-label" for="loan-abono-input">¿Cuánto abonó? ($)</label>
                  <input type="number" min="0" step="500" id="loan-abono-input" class="input tabular" value="${abonoAmount}">
                </div>
                <div class="field-group">
                  <span class="field-label">Saldo que queda debiendo</span>
                  <div class="input tabular" style="display:flex;align-items:center;font-weight:700;color:var(--apple-red);background:var(--bg-well);" id="loan-saldo-preview">$ 0</div>
                </div>
              </div>

              <div id="pay-method-wrap" class="field-group" style="${payMode === 'Pendiente' ? 'display:none;' : ''}">
                <label class="field-label" for="loan-pay-method">¿Cómo pagó el cliente?</label>
                <select id="loan-pay-method" class="select">
                  <option value="Efectivo" ${payMethod === 'Efectivo' ? 'selected' : ''}>Efectivo</option>
                  <option value="Nequi / Daviplata" ${payMethod === 'Nequi / Daviplata' ? 'selected' : ''}>Nequi / Daviplata</option>
                  <option value="Transferencia bancaria" ${payMethod === 'Transferencia bancaria' ? 'selected' : ''}>Transferencia bancaria</option>
                </select>
              </div>
            `}

            ${existingLoan ? `
              <div class="field-group">
                <span class="field-label">¿Ya devolvió los artículos?</span>
                <div class="choice-row">
                  <button type="button" class="choice-btn ${devuelto === 'No' ? 'selected' : ''}" id="dev-no">${icon('box', 'icon-sm')} No, en préstamo</button>
                  <button type="button" class="choice-btn ${devuelto === 'Sí' ? 'selected' : ''}" id="dev-si">${icon('checkCircle', 'icon-sm')} Sí, ya devolvió</button>
                </div>
              </div>
            ` : ''}

            <div class="field-group">
              <label class="field-label" for="loan-obs">Observaciones (opcional)</label>
              <textarea id="loan-obs" class="textarea" placeholder="Ej: Evento primera comunión, recoger a las 5pm...">${escapeHtml(observaciones)}</textarea>
            </div>
          </section>
        </div>
      `;

      const footerHtml = `
        <button type="button" class="btn btn-outline" id="loan-cancel">Cancelar</button>
        <button type="button" class="btn btn-lg btn-primary" id="loan-save">${icon('check')} Guardar Préstamo</button>
      `;

      openModal(
        existingLoan ? 'Editar Préstamo' : 'Nuevo Préstamo',
        bodyHtml,
        footerHtml,
        { preserveScroll: hasRenderedLoanModal }
      );
      hasRenderedLoanModal = true;
      bindLoanModalEvents();
      updateTotalsUI(false);
    }

    function updateTotalsUI(skipTotalInputSync = false) {
      const { dailySub, dias, sub, transp, totalSugerido, total } = computeModalTotals();
      const dailyEl = document.getElementById('calc-daily-lbl');
      const daysEl = document.getElementById('calc-days-lbl');
      const daysMultEl = document.getElementById('calc-days-mult-lbl');
      const subEl = document.getElementById('calc-subtotal-lbl');
      const trEl = document.getElementById('calc-transp-lbl');
      const sugRow = document.getElementById('calc-suggested-row');
      const sugLbl = document.getElementById('calc-suggested-lbl');
      const hintEl = document.getElementById('calc-total-hint');
      const totalInput = document.getElementById('loan-total-input');

      const daysText = `${dias} ${dias === 1 ? 'día' : 'días'}`;
      if (dailyEl) dailyEl.textContent = formatCOP(dailySub);
      if (daysEl) daysEl.textContent = dias !== diasFechas ? `${daysText} (de ${diasFechas} días)` : daysText;
      if (daysMultEl) daysMultEl.textContent = daysText;
      if (subEl) subEl.textContent = formatCOP(sub);
      if (trEl) trEl.textContent = formatCOP(transp);

      const isManualOverride = totalManual !== null && totalManual !== totalSugerido;
      if (sugRow) sugRow.style.display = isManualOverride ? '' : 'none';
      if (sugLbl) sugLbl.textContent = formatCOP(totalSugerido);
      if (hintEl) {
        hintEl.textContent = isManualOverride
          ? `Valor ajustado manualmente (el cálculo sugerido era ${formatCOP(totalSugerido)})`
          : 'Calculado automáticamente · editable si deseas ajustar el valor';
      }
      if (!skipTotalInputSync && totalInput) {
        totalInput.value = total;
      }

      const saldoPrev = document.getElementById('loan-saldo-preview');
      if (saldoPrev) {
        const abono = Number(abonoAmount) || 0;
        saldoPrev.textContent = formatCOP(Math.max(0, total - abono));
      }
    }

    function refreshModalAvailabilityUI() {
      const ra = getCurrentRangeAvail();
      for (const entry of catalogEntries) {
        const id = entry.key;
        const sel = itemSelection[id];
        if (!sel) continue;
        const v = Math.max(0, Number(sel.qty) || 0);
        const avail = getEntryAvail(entry, ra);
        const rowEl = document.querySelector(`[data-calc-row="${id}"]`);
        if (rowEl) {
          rowEl.dataset.avail = String(avail);
          const warnEl = document.querySelector(`[data-qty-warn="${id}"]`);
          if (warnEl) {
            if (v > avail) {
              warnEl.style.display = '';
              warnEl.textContent = `Ojo: pides ${v} pero solo hay ${avail} disponibles en estas fechas`;
            } else {
              warnEl.style.display = 'none';
              warnEl.textContent = '';
            }
          }
        }
        const priceMeta = document.querySelector(`[data-price-meta="${id}"]`);
        if (priceMeta) {
          priceMeta.innerHTML = `
            ${formatCOP(sel.unitPrice)} c/u · día ·
            <span style="color:${avail > 0 ? 'var(--apple-green)' : 'var(--apple-red)'};font-weight:600;">Disponibles: ${avail}</span>
            ${sel.unitPrice !== entry.catalogPrice ? `<button type="button" class="btn btn-sm btn-outline" style="min-height:30px;padding:2px 8px;margin-left:6px;" data-use-current-price="${escapeHtml(entry.key)}">Usar tarifa actual (${formatCOP(entry.catalogPrice)})</button>` : ''}
          `;
        }
      }
      const bannerEl = document.getElementById('loan-avail-banner');
      if (bannerEl) {
        bannerEl.innerHTML = renderLoanAvailBannerHtml(ra);
      }
    }

    function updateItemRowUI(id, skipQtyInputSync = false) {
      const sel = itemSelection[id];
      const entry = catalogEntries.find(e => e.key === id);
      if (!sel || !entry) return;
      const v = Math.max(0, Number(sel.qty) || 0);

      if (!skipQtyInputSync) {
        const qtyInp = document.querySelector(`[data-qty-input="${id}"]`);
        if (qtyInp) qtyInp.value = v;
      }

      const subEl = document.querySelector(`[data-line-sub="${id}"]`);
      if (subEl) {
        subEl.innerHTML = `${formatCOP(v * sel.unitPrice)}<span style="display:block;font-size:12.5px;font-weight:500;color:var(--ink-tertiary);">por día</span>`;
      }

      const rowEl = document.querySelector(`[data-calc-row="${id}"]`);
      if (rowEl) {
        rowEl.classList.toggle('has-qty', v > 0);
      }

      refreshModalAvailabilityUI();
      updateTotalsUI(false);
    }

    function updateDatesAndDaysUI(skipDiasInputSync = false) {
      const inicioEl = document.getElementById('loan-fecha-inicio');
      const devEl = document.getElementById('loan-fecha-dev');
      if (inicioEl && inicioEl.value !== fechaPrestamo) inicioEl.value = fechaPrestamo;
      if (devEl && devEl.value !== fechaDevolucion) devEl.value = fechaDevolucion;

      document.querySelectorAll('[data-quick-days]').forEach(btn => {
        const offset = parseInt(btn.dataset.quickDays, 10);
        btn.classList.toggle('active', fechaDevolucion === addDaysStr(fechaPrestamo, offset));
      });

      const diasFechasLbl = document.getElementById('calc-dias-fechas-lbl');
      if (diasFechasLbl) {
        diasFechasLbl.textContent = `${diasFechas} ${diasFechas === 1 ? 'día' : 'días'}`;
      }

      const diasFechasHint = document.getElementById('calc-dias-fechas-hint');
      if (diasFechasHint) {
        diasFechasHint.innerHTML = fechaDevolucion < fechaPrestamo
          ? '<span style="color:var(--apple-red);font-weight:600;">Ojo: la fecha de devolución es anterior al préstamo</span>'
          : `Del ${formatDateEs(fechaPrestamo)} al ${formatDateEs(fechaDevolucion)} (contando ambos días)`;
      }

      const quickWrap = document.getElementById('quick-day-choices-container');
      if (quickWrap) {
        quickWrap.innerHTML = renderQuickDayChoicesHtml();
      }

      if (!skipDiasInputSync) {
        const diasInp = document.getElementById('loan-dias-input');
        if (diasInp) diasInp.value = diasCobrados;
      }

      const noteEl = document.getElementById('dias-custom-note');
      if (noteEl) {
        if (diasCobrados !== diasFechas) {
          noteEl.style.display = '';
          noteEl.innerHTML = diasCobrados < diasFechas
            ? `Se los lleva ${diasFechas} ${diasFechas === 1 ? 'día' : 'días'}, pero solo cobrarás <strong>${diasCobrados} ${diasCobrados === 1 ? 'día' : 'días'}</strong>.`
            : `Cobrando <strong>${diasCobrados} ${diasCobrados === 1 ? 'día' : 'días'}</strong> (las fechas marcan ${diasFechas} ${diasFechas === 1 ? 'día' : 'días'}).`;
        } else {
          noteEl.style.display = 'none';
        }
      }

      refreshModalAvailabilityUI();
      updateTotalsUI(false);
    }

    function updateTransportUI() {
      const noBtn = document.getElementById('transp-no');
      const siBtn = document.getElementById('transp-si');
      const costWrap = document.getElementById('transp-cost-wrap');
      const costInp = document.getElementById('loan-transp-cost');
      if (noBtn) noBtn.classList.toggle('selected', tuvoTransporte === 'No');
      if (siBtn) siBtn.classList.toggle('selected', tuvoTransporte === 'Sí');
      if (costWrap) costWrap.style.display = tuvoTransporte === 'Sí' ? '' : 'none';
      if (costInp && tuvoTransporte === 'No') costInp.value = 0;
      updateTotalsUI(false);
    }

    function updatePayModeUI() {
      document.querySelectorAll('[data-pay-mode]').forEach(btn => {
        btn.classList.toggle('selected', btn.dataset.payMode === payMode);
      });
      const abonoWrap = document.getElementById('abono-fields-wrap');
      const methodWrap = document.getElementById('pay-method-wrap');
      if (abonoWrap) abonoWrap.style.display = payMode === 'Abonado' ? '' : 'none';
      if (methodWrap) methodWrap.style.display = payMode === 'Pendiente' ? 'none' : '';
      updateTotalsUI(true);
    }

    function updateDevueltoUI() {
      const devNoBtn = document.getElementById('dev-no');
      const devSiBtn = document.getElementById('dev-si');
      if (devNoBtn) devNoBtn.classList.toggle('selected', devuelto === 'No');
      if (devSiBtn) devSiBtn.classList.toggle('selected', devuelto === 'Sí');
    }

    function bindLoanModalEvents() {
      const selCli = document.getElementById('loan-client-select');
      if (selCli) {
        selCli.addEventListener('change', (e) => {
          selectedClientId = e.target.value;
          renderLoanModalContent();
        });
      }

      document.getElementById('btn-toggle-inline-client').addEventListener('click', () => {
        showInlineClient = !showInlineClient;
        renderLoanModalContent();
      });

      const draftBindings = [
        ['in-cli-nombre', 'nombre'],
        ['in-cli-tel', 'tel'],
        ['in-cli-dir', 'dir'],
        ['in-cli-torre', 'torre'],
        ['in-cli-apto', 'apto'],
        ['in-cli-numcasa', 'numcasa']
      ];
      draftBindings.forEach(([elId, key]) => {
        const el = document.getElementById(elId);
        if (el) el.addEventListener('input', (e) => { inlineDraft[key] = e.target.value; });
      });

      const obsEl = document.getElementById('loan-obs');
      if (obsEl) obsEl.addEventListener('input', (e) => { observaciones = e.target.value; });

      const inCasaBtn = document.getElementById('in-cli-casa-btn');
      const inUnidBtn = document.getElementById('in-cli-unidad-btn');
      if (inCasaBtn && inUnidBtn) {
        inCasaBtn.addEventListener('click', () => {
          inlineClientTipo = 'Casa';
          inCasaBtn.classList.add('selected');
          inUnidBtn.classList.remove('selected');
          document.getElementById('in-cli-casa-wrap').style.display = '';
          document.getElementById('in-cli-unidad-wrap').style.display = 'none';
        });
        inUnidBtn.addEventListener('click', () => {
          inlineClientTipo = 'Unidad';
          inUnidBtn.classList.add('selected');
          inCasaBtn.classList.remove('selected');
          document.getElementById('in-cli-casa-wrap').style.display = 'none';
          document.getElementById('in-cli-unidad-wrap').style.display = '';
        });
      }

      const saveInlineBtn = document.getElementById('btn-save-inline-client');
      if (saveInlineBtn) {
        saveInlineBtn.addEventListener('click', () => {
          const nombre = document.getElementById('in-cli-nombre').value.trim();
          const telefono = document.getElementById('in-cli-tel').value.trim();
          const direccion = document.getElementById('in-cli-dir').value.trim();
          const torre = document.getElementById('in-cli-torre').value.trim();
          const apto = document.getElementById('in-cli-apto').value.trim();
          const casa = document.getElementById('in-cli-numcasa').value.trim();
          if (!nombre) return showToast('Escribe el nombre del cliente nuevo.', 'warn');
          if (!telefono) return showToast('Escribe el teléfono del cliente nuevo.', 'warn');
          if (!direccion) return showToast('Escribe la dirección del cliente nuevo.', 'warn');

          const newCli = {
            id_cliente: nextId('CLI', db.clientes, 'id_cliente'),
            nombre_completo: nombre,
            telefono,
            direccion,
            tipo_vivienda: inlineClientTipo,
            torre: inlineClientTipo === 'Unidad' ? torre : '',
            numero_apartamento: inlineClientTipo === 'Unidad' ? apto : '',
            numero_casa: inlineClientTipo === 'Casa' ? casa : '',
            notas: '',
            fecha_registro: getLocalDateStr(),
            activo: 'Sí',
            updated_at: new Date().toISOString()
          };
          db.clientes.push(newCli);
          saveDatabase(db);
          selectedClientId = newCli.id_cliente;
          showInlineClient = false;
          inlineDraft.nombre = '';
          inlineDraft.tel = '';
          inlineDraft.dir = '';
          inlineDraft.torre = '';
          inlineDraft.apto = '';
          inlineDraft.numcasa = '';
          showToast(`Cliente "${nombre}" agregado.`);
          renderLoanModalContent();
        });
      }

      document.querySelectorAll('[data-qty-minus]').forEach(btn => {
        btn.addEventListener('click', () => {
          const id = btn.dataset.qtyMinus;
          itemSelection[id].qty = Math.max(0, (Number(itemSelection[id].qty) || 0) - 1);
          totalManual = null;
          updateItemRowUI(id, false);
        });
      });
      document.querySelectorAll('[data-qty-plus]').forEach(btn => {
        btn.addEventListener('click', () => {
          const id = btn.dataset.qtyPlus;
          itemSelection[id].qty = (Number(itemSelection[id].qty) || 0) + 1;
          totalManual = null;
          updateItemRowUI(id, false);
        });
      });
      document.querySelectorAll('[data-qty-input]').forEach(inp => {
        inp.addEventListener('input', (e) => {
          const id = inp.dataset.qtyInput;
          const v = Math.max(0, parseInt(e.target.value, 10) || 0);
          itemSelection[id].qty = v;
          totalManual = null;
          updateItemRowUI(id, true);
        });
      });
      document.querySelectorAll('[data-price-meta]').forEach(metaEl => {
        metaEl.addEventListener('click', (e) => {
          const btn = e.target.closest('[data-use-current-price]');
          if (!btn) return;
          const id = btn.dataset.useCurrentPrice;
          const entry = catalogEntries.find(item => item.key === id);
          if (entry && itemSelection[id]) {
            itemSelection[id].unitPrice = entry.catalogPrice;
            totalManual = null;
            updateItemRowUI(id, false);
          }
        });
      });

      document.getElementById('loan-fecha-inicio').addEventListener('change', (e) => {
        fechaPrestamo = e.target.value || getLocalDateStr();
        diasFechas = countCalendarDaysInclusive(fechaPrestamo, fechaDevolucion);
        diasCobrados = diasFechas;
        totalManual = null;
        updateDatesAndDaysUI(false);
      });
      document.getElementById('loan-fecha-dev').addEventListener('change', (e) => {
        fechaDevolucion = e.target.value || fechaPrestamo;
        diasFechas = countCalendarDaysInclusive(fechaPrestamo, fechaDevolucion);
        diasCobrados = diasFechas;
        totalManual = null;
        updateDatesAndDaysUI(false);
      });
      document.querySelectorAll('[data-quick-days]').forEach(btn => {
        btn.addEventListener('click', () => {
          const days = parseInt(btn.dataset.quickDays, 10);
          const base = document.getElementById('loan-fecha-inicio').value || getLocalDateStr();
          fechaPrestamo = base;
          fechaDevolucion = addDaysStr(base, days);
          diasFechas = countCalendarDaysInclusive(fechaPrestamo, fechaDevolucion);
          diasCobrados = diasFechas;
          totalManual = null;
          updateDatesAndDaysUI(false);
        });
      });

      const quickChoicesContainer = document.getElementById('quick-day-choices-container');
      if (quickChoicesContainer) {
        quickChoicesContainer.addEventListener('click', (e) => {
          const btn = e.target.closest('[data-pick-dias]');
          if (!btn) return;
          diasCobrados = Math.max(1, parseInt(btn.dataset.pickDias, 10) || 1);
          totalManual = null;
          updateDatesAndDaysUI(false);
        });
      }
      document.getElementById('btn-dias-minus').addEventListener('click', () => {
        diasCobrados = Math.max(1, (Number(diasCobrados) || 1) - 1);
        totalManual = null;
        updateDatesAndDaysUI(false);
      });
      document.getElementById('btn-dias-plus').addEventListener('click', () => {
        diasCobrados = Math.max(1, (Number(diasCobrados) || 1) + 1);
        totalManual = null;
        updateDatesAndDaysUI(false);
      });
      const diasInp = document.getElementById('loan-dias-input');
      if (diasInp) {
        diasInp.addEventListener('input', (e) => {
          const raw = String(e.target.value || '').trim();
          diasCobrados = raw === '' ? 1 : Math.max(1, parseInt(raw, 10) || 1);
          totalManual = null;
          updateDatesAndDaysUI(true);
        });
        diasInp.addEventListener('blur', () => {
          diasInp.value = diasCobrados;
        });
      }

      document.getElementById('transp-no').addEventListener('click', () => {
        tuvoTransporte = 'No';
        costoTransporte = 0;
        totalManual = null;
        updateTransportUI();
      });
      document.getElementById('transp-si').addEventListener('click', () => {
        tuvoTransporte = 'Sí';
        totalManual = null;
        updateTransportUI();
        const inp = document.getElementById('loan-transp-cost');
        if (inp) {
          try {
            inp.focus({ preventScroll: true });
          } catch (_) {
            inp.focus();
          }
        }
      });
      const transpInp = document.getElementById('loan-transp-cost');
      if (transpInp) {
        transpInp.addEventListener('input', (e) => {
          costoTransporte = Math.max(0, Number(e.target.value) || 0);
          totalManual = null;
          updateTotalsUI(false);
        });
      }

      const totalInp = document.getElementById('loan-total-input');
      if (totalInp) {
        totalInp.addEventListener('input', (e) => {
          const raw = String(e.target.value || '').trim();
          const { totalSugerido } = computeModalTotals();
          if (raw === '') {
            totalManual = null;
          } else {
            const val = Math.max(0, Math.round(Number(raw) || 0));
            totalManual = val === totalSugerido ? null : val;
          }
          updateTotalsUI(true);
        });
        totalInp.addEventListener('blur', () => {
          if (String(totalInp.value || '').trim() === '') {
            const { total } = computeModalTotals();
            totalInp.value = total;
            updateTotalsUI(true);
          }
        });
      }

      const resetTotalBtn = document.getElementById('btn-reset-total-manual');
      if (resetTotalBtn) {
        resetTotalBtn.addEventListener('click', () => {
          totalManual = null;
          updateTotalsUI(false);
        });
      }

      document.querySelectorAll('[data-pay-mode]').forEach(btn => {
        btn.addEventListener('click', () => {
          payMode = btn.dataset.payMode;
          updatePayModeUI();
        });
      });
      const abonoInp = document.getElementById('loan-abono-input');
      if (abonoInp) {
        abonoInp.addEventListener('input', (e) => {
          abonoAmount = Math.max(0, Number(e.target.value) || 0);
          updateTotalsUI(true);
        });
      }
      const methodSel = document.getElementById('loan-pay-method');
      if (methodSel) {
        methodSel.addEventListener('change', (e) => { payMethod = e.target.value; });
      }

      const devNoBtn = document.getElementById('dev-no');
      const devSiBtn = document.getElementById('dev-si');
      if (devNoBtn && devSiBtn) {
        devNoBtn.addEventListener('click', () => {
          devuelto = 'No';
          updateDevueltoUI();
        });
        devSiBtn.addEventListener('click', () => {
          devuelto = 'Sí';
          updateDevueltoUI();
        });
      }

      document.getElementById('loan-cancel').addEventListener('click', closeModal);
      document.getElementById('loan-save').addEventListener('click', handleSaveLoan);
    }

    function expandSelectedDetailLines() {
      const ra = getCurrentRangeAvail();
      const lines = [];
      for (const entry of catalogEntries) {
        const sel = itemSelection[entry.key];
        const qty = Number(sel && sel.qty) || 0;
        const unitPrice = Number(sel && sel.unitPrice) || 0;
        if (qty <= 0) continue;

        if (!entry.isGroup) {
          lines.push({
            id_articulo: entry.key,
            cantidad: qty,
            valor_unitario_aplicado: unitPrice
          });
        } else {
          let remaining = qty;
          const groupAllocations = [];
          for (const it of entry.items) {
            if (remaining <= 0) break;
            const st = ra.byItem.get(it.id_articulo);
            const avail = st
              ? st.available
              : Math.max(0, (Number(it.cantidad_total) || 0) - getItemLoanedQty(it.id_articulo, excludeLoanId));
            const take = Math.min(remaining, avail);
            if (take > 0) {
              groupAllocations.push({
                id_articulo: it.id_articulo,
                cantidad: take,
                valor_unitario_aplicado: unitPrice
              });
              remaining -= take;
            }
          }
          if (remaining > 0 && entry.items.length > 0) {
            const firstId = entry.items[0].id_articulo;
            const firstLine = groupAllocations.find(l => l.id_articulo === firstId);
            if (firstLine) firstLine.cantidad += remaining;
            else {
              groupAllocations.push({
                id_articulo: firstId,
                cantidad: remaining,
                valor_unitario_aplicado: unitPrice
              });
            }
          }
          lines.push(...groupAllocations);
        }
      }
      return lines;
    }

    function handleSaveLoan() {
      if (!selectedClientId || !db.clientes.some(c => c.id_cliente === selectedClientId)) {
        return showToast('Primero selecciona o guarda un cliente.', 'warn');
      }

      fechaPrestamo = document.getElementById('loan-fecha-inicio').value || getLocalDateStr();
      fechaDevolucion = document.getElementById('loan-fecha-dev').value || fechaPrestamo;
      if (fechaDevolucion < fechaPrestamo) {
        return showToast('La fecha de devolución no puede ser anterior al préstamo.', 'warn');
      }

      const selectedLines = expandSelectedDetailLines();
      if (selectedLines.length === 0) {
        return showToast('Elige al menos 1 silla, mesa, mantel o dispensador.', 'warn');
      }

      const diasFechasFinal = countCalendarDaysInclusive(fechaPrestamo, fechaDevolucion);
      const diasCobradosFinal = Math.max(1, Math.round(Number(diasCobrados) || 1));
      const obs = document.getElementById('loan-obs').value.trim();
      const transpFinal = tuvoTransporte === 'Sí' ? (Number(costoTransporte) || 0) : 0;

      const dailySub = selectedLines.reduce((s, l) => s + l.cantidad * l.valor_unitario_aplicado, 0);
      const subtotalFinal = dailySub * diasCobradosFinal;
      const totalSugeridoFinal = subtotalFinal + transpFinal;
      const totalManualFinal = totalManual !== null && totalManual !== totalSugeridoFinal
        ? Math.max(0, Math.round(Number(totalManual) || 0))
        : null;
      const total = totalManualFinal !== null ? totalManualFinal : totalSugeridoFinal;

      const nowIso = new Date().toISOString();

      if (existingLoan) {
        existingLoan.id_cliente = selectedClientId;
        existingLoan.fecha_prestamo = fechaPrestamo;
        existingLoan.fecha_devolucion = fechaDevolucion;
        existingLoan.dias_fechas = diasFechasFinal;
        existingLoan.dias_cobrados = diasCobradosFinal;
        existingLoan.devuelto = devuelto;
        if (devuelto === 'Sí' && !existingLoan.fecha_devolucion_real) {
          existingLoan.fecha_devolucion_real = getLocalDateStr();
        } else if (devuelto === 'No') {
          existingLoan.fecha_devolucion_real = '';
        }
        existingLoan.tuvo_transporte = tuvoTransporte;
        existingLoan.costo_transporte = transpFinal;
        existingLoan.total_manual = totalManualFinal;
        existingLoan.observaciones = obs;
        existingLoan.updated_at = nowIso;

        db.detalle_prestamos
          .filter(d => d.id_prestamo === existingLoan.id_prestamo)
          .forEach(d => recordDeletion(db, 'detalle_prestamos', d.id_detalle));
        db.detalle_prestamos = db.detalle_prestamos.filter(d => d.id_prestamo !== existingLoan.id_prestamo);
        for (const l of selectedLines) {
          db.detalle_prestamos.push({
            id_detalle: nextId('DET', db.detalle_prestamos, 'id_detalle'),
            id_prestamo: existingLoan.id_prestamo,
            id_articulo: l.id_articulo,
            cantidad: l.cantidad,
            valor_unitario_aplicado: l.valor_unitario_aplicado,
            updated_at: nowIso
          });
        }

        if (existingComputed.payments.length === 0) {
          let paidAmt = 0;
          let stPago = 'Pendiente';
          if (payMode === 'Pagado') {
            paidAmt = total;
            stPago = 'Pagado';
          } else if (payMode === 'Abonado') {
            paidAmt = Math.min(total, Number(abonoAmount) || 0);
            stPago = paidAmt >= total ? 'Pagado' : (paidAmt > 0 ? 'Abonado' : 'Pendiente');
          }
          existingLoan.monto_pagado = paidAmt;
          existingLoan.estado_pago = stPago;
          if (paidAmt > 0) {
            db.pagos_abonos.push({
              id_pago: nextId('PAG', db.pagos_abonos, 'id_pago'),
              id_prestamo: existingLoan.id_prestamo,
              id_cliente: selectedClientId,
              fecha_pago: getLocalDateStr(),
              monto: paidAmt,
              tipo_pago: stPago === 'Pagado' ? 'Pago completo' : 'Abono',
              metodo_pago: payMethod,
              nota: 'Cobro registrado al editar préstamo',
              updated_at: nowIso
            });
          }
        } else {
          const pSum = existingComputed.payments.reduce((s, p) => s + (Number(p.monto) || 0), 0);
          existingLoan.monto_pagado = pSum;
          existingLoan.estado_pago = pSum >= total ? 'Pagado' : (pSum > 0 ? 'Abonado' : 'Pendiente');
        }

        saveDatabase(db);
        showToast('Préstamo actualizado correctamente.');
        closeModal();
        renderAll();
      } else {
        const newLoanId = nextId('PRE', db.prestamos, 'id_prestamo');
        let paidAmt = 0;
        let stPago = 'Pendiente';
        if (payMode === 'Pagado') {
          paidAmt = total;
          stPago = 'Pagado';
        } else if (payMode === 'Abonado') {
          paidAmt = Math.min(total, Number(abonoAmount) || 0);
          if (paidAmt <= 0) {
            return showToast('Si eligió "Abonó", por favor escribe el valor del abono.', 'warn');
          }
          stPago = paidAmt >= total ? 'Pagado' : 'Abonado';
        }

        const newLoan = {
          id_prestamo: newLoanId,
          id_cliente: selectedClientId,
          fecha_prestamo: fechaPrestamo,
          fecha_devolucion: fechaDevolucion,
          dias_fechas: diasFechasFinal,
          dias_cobrados: diasCobradosFinal,
          devuelto: 'No',
          fecha_devolucion_real: '',
          tuvo_transporte: tuvoTransporte,
          costo_transporte: transpFinal,
          total_manual: totalManualFinal,
          estado_pago: stPago,
          monto_pagado: paidAmt,
          observaciones: obs,
          updated_at: nowIso
        };
        db.prestamos.push(newLoan);

        for (const l of selectedLines) {
          db.detalle_prestamos.push({
            id_detalle: nextId('DET', db.detalle_prestamos, 'id_detalle'),
            id_prestamo: newLoanId,
            id_articulo: l.id_articulo,
            cantidad: l.cantidad,
            valor_unitario_aplicado: l.valor_unitario_aplicado,
            updated_at: nowIso
          });
        }

        if (paidAmt > 0) {
          db.pagos_abonos.push({
            id_pago: nextId('PAG', db.pagos_abonos, 'id_pago'),
            id_prestamo: newLoanId,
            id_cliente: selectedClientId,
            fecha_pago: fechaPrestamo,
            monto: paidAmt,
            tipo_pago: stPago === 'Pagado' ? 'Pago completo' : 'Abono',
            metodo_pago: payMethod,
            nota: stPago === 'Pagado' ? 'Pago inicial completo' : 'Abono inicial',
            updated_at: nowIso
          });
        }

        saveDatabase(db);
        showToast(`Préstamo guardado por ${formatCOP(total)}.`);
        closeModal();
        renderAll();
      }
    }

    renderLoanModalContent();
  }

  // ---------- MODAL: COBROS / ABONOS ----------
  function openPaymentModal(loanId) {
    const loan = db.prestamos.find(p => p.id_prestamo === loanId);
    if (!loan) return;
    const derived = computeDerivedMaps(db);
    const info = getLoanComputed(loan, derived);

    const bodyHtml = `
      <div class="grouped-well">
        <div><strong>Cliente:</strong> ${escapeHtml(info.client?.nombre_completo || '')}</div>
      </div>

      <div class="money-strip" style="border-top:none;padding-top:0;">
        <div>
          <div class="money-cell-label">Total del préstamo</div>
          <div class="money-cell-val tabular">${formatCOP(info.total)}</div>
        </div>
        <div>
          <div class="money-cell-label">Ya pagado</div>
          <div class="money-cell-val tabular" style="color:var(--apple-green);">${formatCOP(info.pagado)}</div>
        </div>
        <div>
          <div class="money-cell-label">Falta por pagar</div>
          <div class="money-cell-val tabular" style="color:${info.saldo > 0 ? 'var(--apple-red)' : 'var(--apple-green)'};">${formatCOP(info.saldo)}</div>
        </div>
      </div>

      ${info.saldo > 0 ? `
        <section class="step-section">
          <h3 class="step-heading">Registrar nuevo abono o cobro recibido</h3>
          <button type="button" class="btn btn-success" id="btn-pay-full-balance">${icon('checkCircle', 'icon-sm')} Marcar saldo recibido (${formatCOP(info.saldo)})</button>

          <div class="form-grid-2">
            <div class="field-group">
              <label class="field-label" for="pag-monto">¿Cuánto entrega hoy? ($)</label>
              <input type="number" min="0" step="500" id="pag-monto" class="input tabular" value="${info.saldo}">
            </div>
            <div class="field-group">
              <label class="field-label" for="pag-metodo">Método</label>
              <select id="pag-metodo" class="select">
                <option value="Efectivo">Efectivo</option>
                <option value="Nequi / Daviplata">Nequi / Daviplata</option>
                <option value="Transferencia bancaria">Transferencia bancaria</option>
              </select>
            </div>
          </div>

          <div class="form-grid-2">
            <div class="field-group">
              <label class="field-label" for="pag-fecha">Fecha</label>
              <input type="date" id="pag-fecha" class="input" value="${getLocalDateStr()}">
            </div>
            <div class="field-group">
              <label class="field-label" for="pag-nota">Nota (opcional)</label>
              <input type="text" id="pag-nota" class="input" placeholder="Ej: Abono en efectivo">
            </div>
          </div>
          <button type="button" class="btn btn-lg btn-primary" id="btn-save-payment">${icon('check')} Guardar Cobro</button>
        </section>
      ` : `
        <div class="inline-info">Este préstamo ya está pagado en su totalidad.</div>
      `}

      <section>
        <h3 style="margin:0 0 10px 0;font-size:18px;font-weight:700;">Historial de Cobros (${info.payments.length})</h3>
        ${info.payments.length === 0 ? '<p style="color:var(--ink-secondary);margin:0;">Aún no se han registrado cobros en este préstamo.</p>' : `
          <div class="table-wrap">
            <table class="clean-table">
              <thead>
                <tr>
                  <th>Fecha</th>
                  <th>Tipo</th>
                  <th>Método</th>
                  <th>Valor</th>
                  <th>Nota</th>
                  <th></th>
                </tr>
              </thead>
              <tbody>
                ${info.payments.map(pa => `
                  <tr>
                    <td>${formatDateEs(pa.fecha_pago)}</td>
                    <td>${escapeHtml(pa.tipo_pago)}</td>
                    <td>${escapeHtml(pa.metodo_pago)}</td>
                    <td class="tabular"><strong>${formatCOP(pa.monto)}</strong></td>
                    <td>${escapeHtml(pa.nota || '—')}</td>
                    <td><button type="button" class="btn btn-sm btn-danger-outline" data-del-pago="${escapeHtml(pa.id_pago)}" aria-label="Eliminar cobro">${icon('trash', 'icon-sm')}</button></td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        `}
      </section>
    `;

    openModal('Cobros y Abonos', bodyHtml, `<button type="button" class="btn btn-outline" id="pag-close">Cerrar</button>`);
    document.getElementById('pag-close').addEventListener('click', closeModal);

    const fullBtn = document.getElementById('btn-pay-full-balance');
    if (fullBtn) {
      fullBtn.addEventListener('click', () => {
        document.getElementById('pag-monto').value = info.saldo;
      });
    }

    const saveBtn = document.getElementById('btn-save-payment');
    if (saveBtn) {
      saveBtn.addEventListener('click', () => {
        const monto = Number(document.getElementById('pag-monto').value) || 0;
        const metodo = document.getElementById('pag-metodo').value;
        const fecha = document.getElementById('pag-fecha').value || getLocalDateStr();
        const nota = document.getElementById('pag-nota').value.trim();

        if (monto <= 0) return showToast('Escribe un valor mayor a $ 0.', 'warn');
        const newTotalPaid = info.pagado + monto;
        const isComplete = newTotalPaid >= info.total;

        const nowIso = new Date().toISOString();
        db.pagos_abonos.push({
          id_pago: nextId('PAG', db.pagos_abonos, 'id_pago'),
          id_prestamo: loan.id_prestamo,
          id_cliente: loan.id_cliente,
          fecha_pago: fecha,
          monto,
          tipo_pago: isComplete ? 'Pago completo' : 'Abono',
          metodo_pago: metodo,
          nota: nota || (isComplete ? 'Saldo cancelado' : 'Abono'),
          updated_at: nowIso
        });

        loan.monto_pagado = newTotalPaid;
        loan.estado_pago = isComplete ? 'Pagado' : 'Abonado';
        loan.updated_at = nowIso;
        saveDatabase(db);
        showToast(isComplete ? '¡Préstamo pagado completo!' : `Abono de ${formatCOP(monto)} guardado.`);
        closeModal();
        renderAll();
      });
    }

    document.querySelectorAll('[data-del-pago]').forEach(btn => {
      btn.addEventListener('click', () => {
        const pid = btn.dataset.delPago;
        db.pagos_abonos = db.pagos_abonos.filter(pa => pa.id_pago !== pid);
        recordDeletion(db, 'pagos_abonos', pid);
        const remainingPaid = db.pagos_abonos
          .filter(pa => pa.id_prestamo === loan.id_prestamo)
          .reduce((s, pa) => s + (Number(pa.monto) || 0), 0);
        loan.monto_pagado = remainingPaid;
        loan.estado_pago = remainingPaid >= info.total && info.total > 0 ? 'Pagado' : (remainingPaid > 0 ? 'Abonado' : 'Pendiente');
        loan.updated_at = new Date().toISOString();
        saveDatabase(db);
        showToast('Cobro eliminado.');
        openPaymentModal(loanId);
        renderAll();
      });
    });
  }

  // ---------- MODAL: DEVOLUCION ----------
  function openReturnConfirmModal(loanId) {
    const loan = db.prestamos.find(p => p.id_prestamo === loanId);
    if (!loan) return;
    const derived = computeDerivedMaps(db);
    const info = getLoanComputed(loan, derived);

    const bodyHtml = `
      <p style="margin:0;font-size:19px;">
        ¿Confirmas que <strong>${escapeHtml(info.client?.nombre_completo || 'el cliente')}</strong> ya devolvió todos los artículos?
      </p>
      <div class="grouped-well">
        <ul class="items-list">
          ${info.displayLines.map(l => `<li><span>${l.cantidad} × ${escapeHtml(l.nombre_articulo)}</span></li>`).join('')}
        </ul>
      </div>
      <div class="field-group">
        <label class="field-label" for="ret-real-date">Fecha real en que devolvió</label>
        <input type="date" id="ret-real-date" class="input" value="${getLocalDateStr()}">
      </div>
      ${info.saldo > 0 ? `
        <div class="inline-warning">
          Nota: Este préstamo aún tiene un saldo pendiente de <strong>${formatCOP(info.saldo)}</strong>. Después de confirmar la devolución puedes anotar el cobro.
        </div>
      ` : ''}
    `;

    openModal('Confirmar Devolución', bodyHtml, `
      <button type="button" class="btn btn-outline" id="ret-cancel">Cancelar</button>
      <button type="button" class="btn btn-lg btn-success" id="ret-confirm">${icon('check')} Sí, ya devolvió todo</button>
    `);
    document.getElementById('ret-cancel').addEventListener('click', closeModal);
    document.getElementById('ret-confirm').addEventListener('click', () => {
      loan.devuelto = 'Sí';
      loan.fecha_devolucion_real = document.getElementById('ret-real-date').value || getLocalDateStr();
      loan.updated_at = new Date().toISOString();
      saveDatabase(db);
      showToast('¡Devolución registrada! Los artículos volvieron a estar disponibles.');
      closeModal();
      renderAll();
    });
  }

  function openDeleteLoanConfirm(loanId) {
    const loan = db.prestamos.find(p => p.id_prestamo === loanId);
    if (!loan) return;
    const client = db.clientes.find(c => c.id_cliente === loan.id_cliente);
    openModal('Borrar Préstamo', `
      <div class="inline-warning">
        ¿Estás segura de borrar el préstamo de <strong>${escapeHtml(client?.nombre_completo || 'este cliente')}</strong>? Esta acción también borrará el detalle y cobros de este préstamo.
      </div>
    `, `
      <button type="button" class="btn btn-outline" id="del-loan-cancel">Cancelar</button>
      <button type="button" class="btn btn-danger" id="del-loan-confirm">Sí, borrar préstamo</button>
    `);
    document.getElementById('del-loan-cancel').addEventListener('click', closeModal);
    document.getElementById('del-loan-confirm').addEventListener('click', () => {
      recordDeletion(db, 'prestamos', loanId);
      db.detalle_prestamos.filter(d => d.id_prestamo === loanId).forEach(d => recordDeletion(db, 'detalle_prestamos', d.id_detalle));
      db.pagos_abonos.filter(pa => pa.id_prestamo === loanId).forEach(pa => recordDeletion(db, 'pagos_abonos', pa.id_pago));
      db.prestamos = db.prestamos.filter(p => p.id_prestamo !== loanId);
      db.detalle_prestamos = db.detalle_prestamos.filter(d => d.id_prestamo !== loanId);
      db.pagos_abonos = db.pagos_abonos.filter(pa => pa.id_prestamo !== loanId);
      saveDatabase(db);
      showToast('Préstamo eliminado.');
      closeModal();
      renderAll();
    });
  }

  // ---------- WHATSAPP ----------
  function sendWhatsAppReceipt(loanId) {
    const loan = db.prestamos.find(p => p.id_prestamo === loanId);
    if (!loan) return;
    const derived = computeDerivedMaps(db);
    const info = getLoanComputed(loan, derived);
    const waPhone = formatWhatsAppPhone(info.client?.telefono);
    if (!waPhone) return showToast('Este cliente no tiene teléfono registrado.', 'warn');

    const linesTxt = info.displayLines
      .map(l => `• ${l.cantidad} × ${l.nombre_articulo}${info.diasCobrados > 1 ? ` (${formatCOP(l.valor_unitario_aplicado)}/día)` : ''} = ${formatCOP(l.subtotal)}${info.diasCobrados > 1 ? '/día' : ''}`)
      .join('\n');
    const msg = [
      `Hola ${info.client.nombre_completo}, te envío el resumen de tu alquiler en ${db.configuracion?.nombre_negocio || 'Mi Alquiler'}:`,
      `Préstamo: ${formatDateEs(loan.fecha_prestamo)} · Devolución: ${formatDateEs(loan.fecha_devolucion)} (${info.diasFechas} ${info.diasFechas === 1 ? 'día' : 'días'})`,
      `Entrega: ${formatAddressFull(info.client)}`,
      `Artículos:`,
      linesTxt,
      info.diasCobrados > 1 ? `Subtotal (${info.diasCobrados} días cobrados): ${formatCOP(info.subtotal)}` : null,
      loan.tuvo_transporte === 'Sí' ? `Transporte: ${formatCOP(info.transporte)}` : null,
      info.totalManual !== null && info.totalManual !== info.totalSugerido
        ? `Total acordado: ${formatCOP(info.total)}`
        : `Total: ${formatCOP(info.total)}`,
      `Pagado/Abonado: ${formatCOP(info.pagado)}`,
      info.saldo > 0 ? `Saldo pendiente: ${formatCOP(info.saldo)}` : `Estado: Pagado completo`,
      `¡Muchas gracias!`
    ].filter(Boolean).join('\n');

    const url = `https://wa.me/${waPhone}?text=${encodeURIComponent(msg)}`;
    window.open(url, '_blank', 'noopener');
  }

  // ---------- MODAL: INVENTARIO ----------
  function openItemModal(itemId = null) {
    const existing = itemId ? db.inventario.find(i => i.id_articulo === itemId) : null;
    const loanedNow = existing ? getItemLoanedQty(existing.id_articulo) : 0;
    const categories = ['Sillas', 'Mesas', 'Mantelería', 'Dispensadores', 'Carpas', 'Otros'];

    const bodyHtml = `
      <div class="cards-stack">
        ${existing ? `
          <div class="inline-info">
            Actualmente tienes <strong>${existing.cantidad_total}</strong> unidades, de las cuales <strong>${loanedNow}</strong> están prestadas ahora.
            Los préstamos que ya guardaste conservan la tarifa con la que se acordaron.
          </div>
        ` : ''}

        <div class="form-grid-2">
          <div class="field-group">
            <label class="field-label" for="inv-nombre">Nombre del artículo *</label>
            <input type="text" id="inv-nombre" class="input" placeholder="Ej: Sillas Rimax" value="${escapeHtml(existing?.nombre_articulo || '')}">
          </div>
          <div class="field-group">
            <label class="field-label" for="inv-cat">Categoría</label>
            <select id="inv-cat" class="select">
              ${categories.map(cat => `<option value="${cat}" ${existing?.categoria === cat ? 'selected' : ''}>${cat}</option>`).join('')}
            </select>
          </div>
        </div>

        <div class="form-grid-2">
          <div class="field-group">
            <label class="field-label" for="inv-cant">Cantidad total que tienes *</label>
            <input type="number" min="0" step="1" id="inv-cant" class="input tabular" value="${existing ? existing.cantidad_total : 1}">
            <div class="filter-pills" style="margin-top:4px;">
              <button type="button" class="filter-pill" data-delta="-1">− 1</button>
              <button type="button" class="filter-pill" data-delta="1">+ 1</button>
              <button type="button" class="filter-pill" data-delta="5">+ 5</button>
              <button type="button" class="filter-pill" data-delta="10">+ 10</button>
            </div>
          </div>
          <div class="field-group">
            <label class="field-label" for="inv-precio">Costo de alquiler por unidad ($) *</label>
            <input type="number" min="0" step="500" id="inv-precio" class="input tabular" value="${existing ? existing.valor_unitario : 1000}">
          </div>
        </div>

        <div class="field-group">
          <label class="field-label" for="inv-notas">Descripción o notas (opcional)</label>
          <input type="text" id="inv-notas" class="input" placeholder="Ej: Con descansabrazos..." value="${escapeHtml(existing?.notas || '')}">
        </div>

        <div class="field-group">
          <label class="field-label" for="inv-motivo">Motivo del cambio (opcional)</label>
          <input type="text" id="inv-motivo" class="input" placeholder="Ej: Compré 5 sillas más / Actualización de precio">
        </div>
      </div>
    `;

    openModal(existing ? `Editar: ${existing.nombre_articulo}` : 'Agregar Artículo al Inventario', bodyHtml, `
      <button type="button" class="btn btn-outline" id="inv-cancel">Cancelar</button>
      <button type="button" class="btn btn-lg btn-primary" id="inv-save">${icon('check')} Guardar Cambios</button>
    `);

    document.querySelectorAll('[data-delta]').forEach(btn => {
      btn.addEventListener('click', () => {
        const delta = parseInt(btn.dataset.delta, 10);
        const inp = document.getElementById('inv-cant');
        inp.value = Math.max(0, (parseInt(inp.value, 10) || 0) + delta);
      });
    });

    document.getElementById('inv-cancel').addEventListener('click', closeModal);
    document.getElementById('inv-save').addEventListener('click', () => {
      const nombre = document.getElementById('inv-nombre').value.trim();
      const cat = document.getElementById('inv-cat').value;
      const cant = Math.max(0, parseInt(document.getElementById('inv-cant').value, 10) || 0);
      const precio = Math.max(0, Number(document.getElementById('inv-precio').value) || 0);
      const notas = document.getElementById('inv-notas').value.trim();
      const motivo = document.getElementById('inv-motivo').value.trim();
      const today = getLocalDateStr();

      if (!nombre) return showToast('Escribe el nombre del artículo.', 'warn');
      if (existing && cant < loanedNow) {
        return showToast(`No puedes poner ${cant} porque actualmente hay ${loanedNow} prestadas.`, 'warn');
      }

      const nowIso = new Date().toISOString();

      if (existing) {
        const oldCant = Number(existing.cantidad_total) || 0;
        const oldPrecio = Number(existing.valor_unitario) || 0;
        existing.nombre_articulo = nombre;
        existing.categoria = cat;
        existing.cantidad_total = cant;
        existing.valor_unitario = precio;
        existing.notas = notas;
        existing.ultima_actualizacion = today;
        existing.updated_at = nowIso;

        if (oldCant !== cant || oldPrecio !== precio) {
          let tipoMov = 'Ajuste de inventario';
          if (oldCant !== cant && oldPrecio !== precio) tipoMov = 'Cambio de cantidad y precio';
          else if (oldCant !== cant) tipoMov = 'Cambio de cantidad';
          else if (oldPrecio !== precio) tipoMov = 'Cambio de precio';

          db.movimientos_inventario.push({
            id_movimiento: nextId('MOV', db.movimientos_inventario, 'id_movimiento'),
            id_articulo: existing.id_articulo,
            fecha: today,
            tipo_movimiento: tipoMov,
            cantidad_anterior: oldCant,
            cantidad_nueva: cant,
            precio_anterior: oldPrecio,
            precio_nuevo: precio,
            motivo: motivo || 'Actualización desde Inventario',
            updated_at: nowIso
          });
        }
        saveDatabase(db);
        showToast(`"${nombre}" actualizado correctamente.`);
      } else {
        const newId = nextId('ART', db.inventario, 'id_articulo');
        db.inventario.push({
          id_articulo: newId,
          nombre_articulo: nombre,
          categoria: cat,
          cantidad_total: cant,
          valor_unitario: precio,
          activo: 'Sí',
          ultima_actualizacion: today,
          notas,
          updated_at: nowIso
        });
        db.movimientos_inventario.push({
          id_movimiento: nextId('MOV', db.movimientos_inventario, 'id_movimiento'),
          id_articulo: newId,
          fecha: today,
          tipo_movimiento: 'Artículo nuevo',
          cantidad_anterior: 0,
          cantidad_nueva: cant,
          precio_anterior: 0,
          precio_nuevo: precio,
          motivo: motivo || 'Nuevo artículo agregado',
          updated_at: nowIso
        });
        saveDatabase(db);
        showToast(`"${nombre}" agregado al inventario.`);
      }
      closeModal();
      renderAll();
    });
  }

  function openItemLoansModal(itemId) {
    const item = db.inventario.find(i => i.id_articulo === itemId);
    if (!item) return;
    const today = getLocalDateStr();
    const derived = computeDerivedMaps(db, today);
    const matchingLines = db.detalle_prestamos.filter(d => {
      if (d.id_articulo !== itemId) return false;
      const loan = derived.loanMap.get(d.id_prestamo);
      return loan && loan.devuelto !== 'Sí';
    });

    const activeOutLines = [];
    const futureReservedLines = [];
    for (const d of matchingLines) {
      const loan = derived.loanMap.get(d.id_prestamo);
      const st = classifyLoanStatus(loan, today);
      if (st === 'reservado') futureReservedLines.push(d);
      else activeOutLines.push(d);
    }

    activeOutLines.sort((a, b) => {
      const la = derived.loanMap.get(a.id_prestamo);
      const lb = derived.loanMap.get(b.id_prestamo);
      return String(la.fecha_devolucion || '9999').localeCompare(String(lb.fecha_devolucion || '9999'));
    });
    futureReservedLines.sort((a, b) => {
      const la = derived.loanMap.get(a.id_prestamo);
      const lb = derived.loanMap.get(b.id_prestamo);
      return String(la.fecha_prestamo || '9999').localeCompare(String(lb.fecha_prestamo || '9999'));
    });

    const totalOutNow = activeOutLines.reduce((s, d) => s + (Number(d.cantidad) || 0), 0);
    const totalReserved = futureReservedLines.reduce((s, d) => s + (Number(d.cantidad) || 0), 0);
    const totalOwned = Number(item.cantidad_total) || 0;
    const availToday = Math.max(0, totalOwned - totalOutNow);

    const renderLineCard = (d, isReserved) => {
      const loan = derived.loanMap.get(d.id_prestamo);
      const cli = derived.clientMap.get(loan.id_cliente);
      const st = classifyLoanStatus(loan, today);
      const isOverdue = st === 'atrasado';
      const dateSummary = isReserved
        ? `Reserva · Sale: <strong>${formatDateEs(loan.fecha_prestamo)}</strong> · Devuelve: <strong>${formatDateEs(loan.fecha_devolucion)}</strong>`
        : `${isOverdue ? 'Atrasado · Debía devolver:' : 'Devuelve:'} <strong>${formatDateEs(loan.fecha_devolucion)}</strong>`;
      const badgeClass = isReserved ? 'badge-reserved' : (isOverdue ? 'badge-danger' : 'badge-warn');
      return `
        <div class="entity-card ${isOverdue ? 'overdue' : ''}" style="padding:16px;">
          <div class="entity-top">
            <div>
              <strong style="font-size:19px;">${escapeHtml(cli?.nombre_completo || 'Cliente')}</strong>
              <div class="entity-meta">${escapeHtml(cli?.telefono || '')} · ${dateSummary}</div>
            </div>
            <span class="badge ${badgeClass}" style="font-size:15.5px;">${d.cantidad} unidades</span>
          </div>
          <div class="grouped-well">
            <div class="address-line">${icon('pin', 'icon-sm')} <span>${escapeHtml(formatAddressFull(cli))}</span></div>
          </div>
          <div style="display:flex;gap:10px;flex-wrap:wrap;">
            ${!isReserved ? `<button type="button" class="btn btn-sm btn-success-soft" data-quick-return="${escapeHtml(loan.id_prestamo)}">${icon('checkCircle', 'icon-sm')} Marcar como Devuelto</button>` : ''}
            <button type="button" class="btn btn-sm btn-outline" data-quick-edit="${escapeHtml(loan.id_prestamo)}">${icon('edit', 'icon-sm')} Ver / Editar ${isReserved ? 'Reserva' : 'Préstamo'}</button>
          </div>
        </div>
      `;
    };

    const bodyHtml = `
      <div class="inv-stats-row">
        <div class="inv-stat-box">
          <div class="inv-stat-num tabular">${totalOwned}</div>
          <div class="inv-stat-lbl">Total</div>
        </div>
        <div class="inv-stat-box ${totalOutNow > 0 ? 'loaned' : ''}">
          <div class="inv-stat-num tabular" style="color:${totalOutNow > 0 ? 'var(--apple-amber)' : 'var(--ink-primary)'};">${totalOutNow}</div>
          <div class="inv-stat-lbl">Prestadas ahora</div>
        </div>
        <div class="inv-stat-box ${availToday > 0 ? 'avail' : 'empty'}">
          <div class="inv-stat-num tabular" style="color:${availToday > 0 ? 'var(--apple-green)' : 'var(--apple-red)'};">${availToday}</div>
          <div class="inv-stat-lbl">Disponibles hoy</div>
        </div>
      </div>

      ${totalReserved > 0 ? `
        <div class="inline-info" style="margin-bottom:14px;display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;">
          <span>${icon('calendar', 'icon-sm')} <strong>${totalReserved}</strong> unidades reservadas para próximas fechas (siguen disponibles hoy si no se cruzan las fechas).</span>
        </div>
      ` : ''}

      ${matchingLines.length === 0 ? `
        <div class="inline-info">En este momento todas las unidades de <strong>${escapeHtml(item.nombre_articulo)}</strong> están disponibles contigo y sin reservas futuras.</div>
      ` : `
        ${activeOutLines.length > 0 ? `
          <div style="margin-bottom:${futureReservedLines.length > 0 ? '18px' : '0'};">
            <p class="field-label" style="margin-bottom:10px;">En préstamo ahora (${activeOutLines.length})</p>
            <div class="cards-stack">
              ${activeOutLines.map(d => renderLineCard(d, false)).join('')}
            </div>
          </div>
        ` : ''}
        ${futureReservedLines.length > 0 ? `
          <div>
            <p class="field-label" style="margin-bottom:10px;">Reservas para después (${futureReservedLines.length})</p>
            <div class="cards-stack">
              ${futureReservedLines.map(d => renderLineCard(d, true)).join('')}
            </div>
          </div>
        ` : ''}
      `}
    `;

    openModal(`Movimientos de: ${item.nombre_articulo}`, bodyHtml, `
      <button type="button" class="btn btn-outline" id="item-loans-close">Cerrar</button>
    `);
    document.getElementById('item-loans-close').addEventListener('click', closeModal);
    document.querySelectorAll('[data-quick-return]').forEach(btn => {
      btn.addEventListener('click', () => openReturnConfirmModal(btn.dataset.quickReturn));
    });
    document.querySelectorAll('[data-quick-edit]').forEach(btn => {
      btn.addEventListener('click', () => openLoanModal(btn.dataset.quickEdit));
    });
  }

  function openLogoutConfirmModal() {
    openModal('Cerrar sesión', `
      <p style="margin:0;color:var(--ink-secondary);">
        ¿Quieres salir de <strong>Mi Alquiler</strong> en este dispositivo? Para volver a entrar deberás ingresar tu número de cédula y tu PIN.
      </p>
    `, `
      <button type="button" class="btn btn-outline" id="logout-cancel">Cancelar</button>
      <button type="button" class="btn btn-lg btn-danger" id="logout-confirm">Sí, cerrar sesión</button>
    `);
    document.getElementById('logout-cancel').addEventListener('click', closeModal);
    document.getElementById('logout-confirm').addEventListener('click', async () => {
      const btn = document.getElementById('logout-confirm');
      btn.disabled = true;
      btn.textContent = 'Saliendo...';
      await syncManager.logoutBackend();
      try {
        localStorage.removeItem(STORAGE_KEY);
      } catch (_) {}
      db = normalizeDb(getInitialDatabase(), getInitialDatabase);
      const cedEl = document.getElementById('auth-cedula');
      const pinEl = document.getElementById('auth-pin');
      if (cedEl) cedEl.value = '';
      if (pinEl) pinEl.value = '';
      showAuthGate();
      showToast('Sesión cerrada.');
    });
  }

  function openChangePinModal() {
    const user = syncManager.loadCachedAuthUser();
    openModal('Cambiar mi PIN', `
      <form id="change-pin-form" class="cards-stack" novalidate>
        <div class="inline-info">
          Usuario conectado: <strong>${escapeHtml(user?.nombre || 'Usuario')}</strong> (${escapeHtml(user?.cedulaMasked || '••••')})
        </div>

        <div class="field-group">
          <label class="field-label" for="cpin-actual">PIN actual (4 dígitos) *</label>
          <input type="password" id="cpin-actual" class="input" inputmode="numeric" maxlength="4" autocomplete="current-password" placeholder="Ej: 1234" required>
        </div>

        <div class="form-grid-2">
          <div class="field-group">
            <label class="field-label" for="cpin-nuevo">Nuevo PIN (4 dígitos) *</label>
            <input type="password" id="cpin-nuevo" class="input" inputmode="numeric" maxlength="4" autocomplete="new-password" placeholder="••••" required>
          </div>
          <div class="field-group">
            <label class="field-label" for="cpin-confirmar">Confirmar nuevo PIN *</label>
            <input type="password" id="cpin-confirmar" class="input" inputmode="numeric" maxlength="4" autocomplete="new-password" placeholder="••••" required>
          </div>
        </div>

        <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;">
          <button type="button" class="btn btn-sm btn-outline" id="cpin-toggle">${icon('eye', 'icon-sm')} Mostrar dígitos</button>
          <span class="field-hint">Tu nuevo PIN servirá en todos tus dispositivos.</span>
        </div>

        <div id="cpin-error" class="auth-error hidden" role="alert"></div>
      </form>
    `, `
      <button type="button" class="btn btn-outline" id="cpin-cancel">Cancelar</button>
      <button type="button" class="btn btn-lg btn-primary" id="cpin-save">${icon('check')} Guardar nuevo PIN</button>
    `);

    const elActual = document.getElementById('cpin-actual');
    const elNuevo = document.getElementById('cpin-nuevo');
    const elConf = document.getElementById('cpin-confirmar');
    const elErr = document.getElementById('cpin-error');
    const btnToggle = document.getElementById('cpin-toggle');
    const btnSave = document.getElementById('cpin-save');
    const btnCancel = document.getElementById('cpin-cancel');

    let shown = false;
    btnToggle.addEventListener('click', () => {
      shown = !shown;
      const nextType = shown ? 'text' : 'password';
      elActual.type = nextType;
      elNuevo.type = nextType;
      elConf.type = nextType;
      btnToggle.innerHTML = `${icon('eye', 'icon-sm')} ${shown ? 'Ocultar dígitos' : 'Mostrar dígitos'}`;
    });

    btnCancel.addEventListener('click', closeModal);

    const setErr = (msg) => {
      if (msg) {
        elErr.textContent = msg;
        elErr.classList.remove('hidden');
      } else {
        elErr.textContent = '';
        elErr.classList.add('hidden');
      }
    };

    const submitPinChange = async () => {
      const currentPin = (elActual.value || '').replace(/\D/g, '');
      const newPin = (elNuevo.value || '').replace(/\D/g, '');
      const confirmPin = (elConf.value || '').replace(/\D/g, '');

      if (!/^\d{4}$/.test(currentPin)) {
        setErr('Escribe tu PIN actual de 4 dígitos.');
        elActual.focus();
        return;
      }
      if (!/^\d{4}$/.test(newPin)) {
        setErr('El nuevo PIN debe tener exactamente 4 dígitos numéricos.');
        elNuevo.focus();
        return;
      }
      if (newPin !== confirmPin) {
        setErr('El nuevo PIN y la confirmación no coinciden.');
        elConf.focus();
        return;
      }
      if (newPin === currentPin) {
        setErr('El nuevo PIN debe ser diferente al actual.');
        elNuevo.focus();
        return;
      }

      setErr('');
      btnSave.disabled = true;
      btnSave.textContent = 'Guardando...';
      try {
        const res = await syncManager.changePin(currentPin, newPin);
        if (!res.ok) {
          setErr(res.error || 'No se pudo cambiar el PIN.');
          btnSave.disabled = false;
          btnSave.innerHTML = `${icon('check')} Guardar nuevo PIN`;
          return;
        }
        closeModal();
        showToast('¡PIN actualizado correctamente!');
      } catch (_) {
        setErr('Necesitas conexión a internet para cambiar tu PIN.');
        btnSave.disabled = false;
        btnSave.innerHTML = `${icon('check')} Guardar nuevo PIN`;
      }
    };

    btnSave.addEventListener('click', submitPinChange);
    document.getElementById('change-pin-form').addEventListener('submit', (e) => {
      e.preventDefault();
      submitPinChange();
    });
    setTimeout(() => elActual.focus(), 40);
  }

  // ---------- Bootstrap ----------
  document.addEventListener('DOMContentLoaded', async () => {
    document.querySelectorAll('.nav-tab').forEach(btn => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });

    document.getElementById('modal-close-x').addEventListener('click', closeModal);
    document.getElementById('modal-backdrop').addEventListener('click', (e) => {
      if (e.target.id === 'modal-backdrop') closeModal();
    });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && !document.getElementById('modal-backdrop').classList.contains('hidden')) {
        closeModal();
      }
    });

    const changePinBtn = document.getElementById('btn-change-pin');
    if (changePinBtn) {
      changePinBtn.addEventListener('click', openChangePinModal);
    }

    const logoutBtn = document.getElementById('btn-logout');
    if (logoutBtn) {
      logoutBtn.addEventListener('click', openLogoutConfirmModal);
    }

    const pinInput = document.getElementById('auth-pin');
    const pinToggle = document.getElementById('auth-pin-toggle');
    if (pinToggle && pinInput) {
      pinToggle.addEventListener('click', () => {
        pinInput.type = pinInput.type === 'password' ? 'text' : 'password';
        pinInput.focus();
      });
    }

    const authForm = document.getElementById('auth-form');
    if (authForm) {
      authForm.addEventListener('submit', async (e) => {
        e.preventDefault();
        const cedEl = document.getElementById('auth-cedula');
        const pinEl = document.getElementById('auth-pin');
        const errEl = document.getElementById('auth-error');
        const btn = document.getElementById('auth-submit');

        const cedula = (cedEl ? cedEl.value : '').replace(/\D/g, '');
        const pin = (pinEl ? pinEl.value : '').replace(/\D/g, '');

        const setErr = (msg) => {
          if (!errEl) return;
          if (msg) {
            errEl.textContent = msg;
            errEl.classList.remove('hidden');
          } else {
            errEl.textContent = '';
            errEl.classList.add('hidden');
          }
        };

        if (!cedula || cedula.length < 4) {
          setErr('Por favor escribe tu número de cédula.');
          if (cedEl) cedEl.focus();
          return;
        }
        if (!/^\d{4}$/.test(pin)) {
          setErr('Por favor escribe tu PIN numérico de 4 dígitos.');
          if (pinEl) pinEl.focus();
          return;
        }

        setErr('');
        btn.disabled = true;
        btn.textContent = 'Verificando...';

        try {
          const result = await syncManager.loginWithCedulaPin(cedula, pin);
          if (!result.ok) {
            setErr(result.error || 'Cédula o PIN incorrectos.');
            btn.disabled = false;
            btn.textContent = 'Ingresar';
            if (pinEl) pinEl.select();
            return;
          }
          if (pinEl) pinEl.value = '';
          unlockAppShell(result.user);
          showToast(`¡Bienvenido(a), ${result.user.nombre}!`);
        } catch (_) {
          setErr('No se pudo conectar. Verifica tu internet e intenta de nuevo.');
          btn.disabled = false;
          btn.textContent = 'Ingresar';
        }
      });
    }

    const rawHash = window.location.hash || '';
    if (rawHash.startsWith('#activar=')) {
      try {
        window.history.replaceState(null, '', window.location.pathname + window.location.search);
      } catch (_) {}
      unlockAppShell(null);
      await syncManager.activateFromHash(rawHash);
    } else if (window.location.protocol === 'file:' || syncManager.loadConfig()) {
      unlockAppShell(null);
      checkLocalServer();
      syncManager.pullOrReconcileOnStart();
    } else {
      const cachedUser = syncManager.loadCachedAuthUser();
      if (cachedUser) {
        unlockAppShell(cachedUser);
        syncManager.pullOrReconcileOnStart();
      } else {
        const status = await syncManager.detectBackendAuth();
        if (status.available && status.authenticated) {
          await syncManager.pullOrReconcileOnStart();
          unlockAppShell(status.user);
        } else if (status.available && !status.authenticated) {
          try {
            localStorage.removeItem(STORAGE_KEY);
          } catch (_) {}
          db = normalizeDb(getInitialDatabase(), getInitialDatabase);
          showAuthGate(status.setupMissing ? 'Falta configurar GITHUB_TOKEN en Vercel.' : '');
        } else if (status.networkError && (syncManager.isBackendBound() || window.location.hostname.endsWith('.vercel.app'))) {
          showAuthGate('Sin conexión a internet. Conéctate para ingresar con tu cédula y PIN.');
        } else {
          unlockAppShell(null);
          checkLocalServer();
        }
      }
    }

    window.addEventListener('online', () => {
      syncManager.pullOrReconcileOnStart();
    });
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') {
        syncManager.pullOrReconcileOnStart();
      }
    });
  });
})();
