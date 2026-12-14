// Silent, offline-first GitHub private repository sync engine for Mi Alquiler
// Works in both browser (window.MiAlquilerSync) and Node.js (for automated tests).

(function (globalScope) {
  const SYNC_CFG_KEY = 'mi_alquiler_gh_sync_v1';
  const PENDING_SYNC_KEY = 'mi_alquiler_pending_sync_v1';
  const AUTH_USER_KEY = 'mi_alquiler_auth_user_v1';
  const BACKEND_SHA_KEY = 'mi_alquiler_backend_sha_v1';
  const BACKEND_BOUND_KEY = 'mi_alquiler_backend_bound_v1';

  const DEFAULT_SYNC_TARGET = {
    owner: 'jrami169',
    repo: 'mi-alquiler-datos',
    branch: 'main',
    path: 'datos.json'
  };

  function utf8ToBase64(str) {
    if (typeof TextEncoder !== 'undefined' && typeof btoa === 'function') {
      const bytes = new TextEncoder().encode(str);
      let bin = '';
      for (let i = 0; i < bytes.length; i++) {
        bin += String.fromCharCode(bytes[i]);
      }
      return btoa(bin);
    }
    return Buffer.from(str, 'utf8').toString('base64');
  }

  function base64ToUtf8(b64) {
    const clean = String(b64 || '').replace(/\s+/g, '');
    if (typeof TextDecoder !== 'undefined' && typeof atob === 'function') {
      const bin = atob(clean);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) {
        bytes[i] = bin.charCodeAt(i);
      }
      return new TextDecoder('utf-8').decode(bytes);
    }
    return Buffer.from(clean, 'base64').toString('utf8');
  }

  function normalizeEliminados(el) {
    const src = el && typeof el === 'object' ? el : {};
    return {
      clientes: Array.isArray(src.clientes) ? src.clientes.slice(-500) : [],
      inventario: Array.isArray(src.inventario) ? src.inventario.slice(-500) : [],
      prestamos: Array.isArray(src.prestamos) ? src.prestamos.slice(-500) : [],
      detalle_prestamos: Array.isArray(src.detalle_prestamos) ? src.detalle_prestamos.slice(-500) : [],
      pagos_abonos: Array.isArray(src.pagos_abonos) ? src.pagos_abonos.slice(-500) : []
    };
  }

  function normalizeDb(raw, fallbackInitialFn) {
    const base = fallbackInitialFn ? fallbackInitialFn() : {
      configuracion: { nombre_negocio: 'Mi Alquiler', moneda: 'COP', tamano_letra: 'normal', version_esquema: '1.0' },
      clientes: [],
      inventario: [],
      prestamos: [],
      detalle_prestamos: [],
      pagos_abonos: [],
      movimientos_inventario: []
    };
    const src = raw && typeof raw === 'object' ? raw : {};
    return {
      configuracion: { ...base.configuracion, ...(src.configuracion || {}) },
      clientes: Array.isArray(src.clientes) ? src.clientes : [],
      inventario: Array.isArray(src.inventario) && src.inventario.length > 0 ? src.inventario : base.inventario,
      prestamos: Array.isArray(src.prestamos) ? src.prestamos : [],
      detalle_prestamos: Array.isArray(src.detalle_prestamos) ? src.detalle_prestamos : [],
      pagos_abonos: Array.isArray(src.pagos_abonos) ? src.pagos_abonos : [],
      movimientos_inventario: Array.isArray(src.movimientos_inventario) && src.movimientos_inventario.length > 0
        ? src.movimientos_inventario
        : base.movimientos_inventario,
      eliminados: normalizeEliminados(src.eliminados),
      updated_at: String(src.updated_at || new Date().toISOString())
    };
  }

  function recordDeletion(db, table, id) {
    if (!db || !id) return;
    db.eliminados = normalizeEliminados(db.eliminados);
    if (!db.eliminados[table]) db.eliminados[table] = [];
    if (!db.eliminados[table].includes(id)) {
      db.eliminados[table].push(id);
      if (db.eliminados[table].length > 500) {
        db.eliminados[table] = db.eliminados[table].slice(-500);
      }
    }
  }

  function mergeTable(localArr, remoteArr, pkField, deletedSet) {
    const map = new Map();
    for (const item of (remoteArr || [])) {
      const id = item && item[pkField];
      if (!id || deletedSet.has(id)) continue;
      map.set(id, item);
    }
    for (const item of (localArr || [])) {
      const id = item && item[pkField];
      if (!id || deletedSet.has(id)) continue;
      const existing = map.get(id);
      if (!existing) {
        map.set(id, item);
      } else {
        const localTs = String(item.updated_at || '');
        const remoteTs = String(existing.updated_at || '');
        if (!remoteTs || localTs >= remoteTs) {
          map.set(id, item);
        }
      }
    }
    return Array.from(map.values());
  }

  function mergeDatabases(localRaw, remoteRaw, fallbackInitialFn) {
    const localDb = normalizeDb(localRaw, fallbackInitialFn);
    const remoteDb = normalizeDb(remoteRaw, fallbackInitialFn);

    const tables = ['clientes', 'inventario', 'prestamos', 'detalle_prestamos', 'pagos_abonos'];
    const eliminados = {};
    for (const t of tables) {
      const set = new Set([...(remoteDb.eliminados[t] || []), ...(localDb.eliminados[t] || [])]);
      eliminados[t] = Array.from(set).slice(-500);
    }

    const delCli = new Set(eliminados.clientes);
    const delInv = new Set(eliminados.inventario);
    const delPre = new Set(eliminados.prestamos);
    const delDet = new Set(eliminados.detalle_prestamos);
    const delPag = new Set(eliminados.pagos_abonos);

    const localNewer = String(localDb.updated_at || '') >= String(remoteDb.updated_at || '');

    return {
      configuracion: localNewer
        ? { ...remoteDb.configuracion, ...localDb.configuracion }
        : { ...localDb.configuracion, ...remoteDb.configuracion },
      clientes: mergeTable(localDb.clientes, remoteDb.clientes, 'id_cliente', delCli),
      inventario: mergeTable(localDb.inventario, remoteDb.inventario, 'id_articulo', delInv),
      prestamos: mergeTable(localDb.prestamos, remoteDb.prestamos, 'id_prestamo', delPre),
      detalle_prestamos: mergeTable(localDb.detalle_prestamos, remoteDb.detalle_prestamos, 'id_detalle', delDet),
      pagos_abonos: mergeTable(localDb.pagos_abonos, remoteDb.pagos_abonos, 'id_pago', delPag),
      movimientos_inventario: mergeTable(
        localDb.movimientos_inventario,
        remoteDb.movimientos_inventario,
        'id_movimiento',
        new Set()
      ),
      eliminados,
      updated_at: new Date().toISOString()
    };
  }

  function parseActivationHash(hashStr) {
    const h = String(hashStr || '');
    if (!h.startsWith('#activar=')) return null;
    const rawVal = decodeURIComponent(h.slice('#activar='.length).trim());
    if (!rawVal) return null;

    if (rawVal.startsWith('{')) {
      try {
        const obj = JSON.parse(rawVal);
        if (obj && obj.token) {
          return { ...DEFAULT_SYNC_TARGET, ...obj, token: String(obj.token).trim() };
        }
      } catch (_) {
        return null;
      }
    }

    return { ...DEFAULT_SYNC_TARGET, token: rawVal };
  }

  function isDbEmptyUserRecords(db) {
    if (!db) return true;
    return (!db.clientes || db.clientes.length === 0) && (!db.prestamos || db.prestamos.length === 0);
  }

  function createSyncManager(options) {
    const {
      storage,
      fetchImpl,
      getInitialDatabase,
      getLocalDb,
      applySyncedDb,
      onActivatedToast,
      onAuthRequired,
      onBackendUserSync
    } = options;

    let syncTimer = null;
    let inFlight = false;
    let queuedAgain = false;

    function loadConfig() {
      try {
        const raw = storage.getItem(SYNC_CFG_KEY);
        if (!raw) return null;
        const parsed = JSON.parse(raw);
        if (parsed && parsed.token && parsed.owner && parsed.repo) {
          return { ...DEFAULT_SYNC_TARGET, ...parsed };
        }
      } catch (_) {}
      return null;
    }

    function saveConfig(cfg) {
      if (!cfg) {
        storage.removeItem(SYNC_CFG_KEY);
        return;
      }
      storage.setItem(SYNC_CFG_KEY, JSON.stringify(cfg));
    }

    function loadCachedAuthUser() {
      try {
        const raw = storage.getItem(AUTH_USER_KEY);
        if (!raw) return null;
        const parsed = JSON.parse(raw);
        if (parsed && parsed.nombre) return parsed;
      } catch (_) {}
      return null;
    }

    function saveCachedAuthUser(user) {
      if (!user) {
        storage.removeItem(AUTH_USER_KEY);
        return;
      }
      storage.setItem(AUTH_USER_KEY, JSON.stringify({
        nombre: String(user.nombre || 'Usuario'),
        cedulaMasked: String(user.cedulaMasked || '••••')
      }));
    }

    function isBackendBound() {
      return storage.getItem(BACKEND_BOUND_KEY) === 'true';
    }

    function setBackendBound(flag) {
      if (flag) storage.setItem(BACKEND_BOUND_KEY, 'true');
      else storage.removeItem(BACKEND_BOUND_KEY);
    }

    function getBackendSha() {
      return storage.getItem(BACKEND_SHA_KEY) || null;
    }

    function saveBackendSha(sha) {
      if (!sha) storage.removeItem(BACKEND_SHA_KEY);
      else storage.setItem(BACKEND_SHA_KEY, String(sha));
    }

    function isBackendActive() {
      return Boolean(loadCachedAuthUser());
    }

    function isPending() {
      return storage.getItem(PENDING_SYNC_KEY) === 'true';
    }

    function setPending(flag) {
      storage.setItem(PENDING_SYNC_KEY, flag ? 'true' : 'false');
    }

    async function detectBackendAuth() {
      try {
        const res = await fetchImpl('/api/auth', {
          method: 'GET',
          credentials: 'same-origin',
          cache: 'no-store'
        });
        if (res.status === 404) {
          return { available: false };
        }
        const ct = String(res.headers && res.headers.get ? res.headers.get('content-type') || '' : '');
        if (!ct.includes('application/json')) {
          return { available: false };
        }
        const data = await res.json();
        setBackendBound(true);
        if (data && data.authenticated && data.user) {
          saveCachedAuthUser(data.user);
          if (onBackendUserSync) onBackendUserSync(data.user);
        } else if (data && data.authenticated === false && !res.status.toString().startsWith('5')) {
          saveCachedAuthUser(null);
          saveBackendSha(null);
        }
        return {
          available: true,
          authenticated: Boolean(data && data.authenticated),
          user: (data && data.user) || null,
          setupMissing: Boolean(data && data.setupMissing),
          error: (data && data.error) || null
        };
      } catch (err) {
        return { available: false, networkError: true, error: err && err.message ? err.message : 'Sin conexión' };
      }
    }

    async function pullBackendDatosOnLogin() {
      const res = await fetchImpl('/api/datos', {
        method: 'GET',
        credentials: 'same-origin',
        cache: 'no-store'
      });
      if (res.status === 401) {
        saveCachedAuthUser(null);
        saveBackendSha(null);
        if (onAuthRequired) onAuthRequired();
        return null;
      }
      if (!res.ok) {
        throw new Error(`Error cargando datos (${res.status})`);
      }
      const data = await res.json();
      if (data.user) {
        saveCachedAuthUser(data.user);
        if (onBackendUserSync) onBackendUserSync(data.user);
      }
      saveBackendSha(data.sha || null);
      if (data.db) {
        const nextDb = normalizeDb(data.db, getInitialDatabase);
        setPending(false);
        applySyncedDb(nextDb);
        return nextDb;
      }
      return null;
    }

    async function loginWithCedulaPin(cedula, pin) {
      const res = await fetchImpl('/api/auth', {
        method: 'POST',
        credentials: 'same-origin',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'login', cedula, pin })
      });
      let data = {};
      try {
        data = await res.json();
      } catch (_) {}
      if (!res.ok || !data.ok) {
        return {
          ok: false,
          status: res.status,
          code: data.code || null,
          error: data.error || 'Cédula o PIN incorrectos. Verifica e intenta de nuevo.'
        };
      }
      setBackendBound(true);
      saveCachedAuthUser(data.user);
      if (onBackendUserSync && data.user) onBackendUserSync(data.user);
      await pullBackendDatosOnLogin();
      return { ok: true, user: data.user };
    }

    async function logoutBackend() {
      if (isBackendActive() && isPending() && (typeof navigator === 'undefined' || navigator.onLine !== false)) {
        try {
          await runPushNow();
        } catch (_) {}
      }
      try {
        await fetchImpl('/api/auth', {
          method: 'POST',
          credentials: 'same-origin',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ action: 'logout' })
        });
      } catch (_) {}
      saveCachedAuthUser(null);
      saveBackendSha(null);
      setPending(false);
    }

    async function changePin(currentPin, newPin) {
      const res = await fetchImpl('/api/auth', {
        method: 'POST',
        credentials: 'same-origin',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'change_pin', currentPin, newPin })
      });
      let data = {};
      try {
        data = await res.json();
      } catch (_) {}
      if (res.status === 401 && data.code === 'AUTH_REQUIRED') {
        saveCachedAuthUser(null);
        saveBackendSha(null);
        if (onAuthRequired) onAuthRequired();
        return { ok: false, error: data.error || 'Tu sesión venció. Ingresa de nuevo.' };
      }
      if (!res.ok || !data.ok) {
        return { ok: false, error: data.error || 'No se pudo cambiar el PIN. Verifica e intenta de nuevo.' };
      }
      if (data.user) {
        saveCachedAuthUser(data.user);
        if (onBackendUserSync) onBackendUserSync(data.user);
      }
      return { ok: true, user: data.user };
    }

    async function fetchRemoteGithub(cfg) {
      const url = `https://api.github.com/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/contents/${cfg.path}?ref=${encodeURIComponent(cfg.branch)}&t=${Date.now()}`;
      const res = await fetchImpl(url, {
        cache: 'no-store',
        headers: {
          Accept: 'application/vnd.github+json',
          Authorization: `Bearer ${cfg.token}`
        }
      });
      if (res.status === 404) {
        return { sha: null, db: null };
      }
      if (!res.ok) {
        const err = new Error(`GitHub GET error ${res.status}`);
        err.status = res.status;
        err.isAuthError = res.status === 401 || res.status === 403;
        throw err;
      }
      const data = await res.json();
      const text = base64ToUtf8(data.content || '');
      const parsed = normalizeDb(JSON.parse(text), getInitialDatabase);
      return { sha: data.sha, db: parsed };
    }

    async function putRemoteGithub(cfg, dbObj, sha, message) {
      const url = `https://api.github.com/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/contents/${cfg.path}`;
      const payload = {
        message: message || 'Actualizar datos desde Mi Alquiler',
        content: utf8ToBase64(JSON.stringify(dbObj, null, 2) + '\n'),
        branch: cfg.branch
      };
      if (sha) payload.sha = sha;

      const res = await fetchImpl(url, {
        method: 'PUT',
        headers: {
          Accept: 'application/vnd.github+json',
          'Content-Type': 'application/json',
          Authorization: `Bearer ${cfg.token}`
        },
        body: JSON.stringify(payload)
      });
      if (res.status === 409 || res.status === 422) {
        const err = new Error(`GitHub conflict ${res.status}`);
        err.status = res.status;
        err.isConflict = true;
        throw err;
      }
      if (!res.ok) {
        const err = new Error(`GitHub PUT error ${res.status}`);
        err.status = res.status;
        err.isAuthError = res.status === 401 || res.status === 403;
        throw err;
      }
      const data = await res.json();
      return data.content?.sha || null;
    }

    async function pushBackendNow() {
      const localDb = normalizeDb(getLocalDb(), getInitialDatabase);
      const res = await fetchImpl('/api/datos', {
        method: 'PUT',
        credentials: 'same-origin',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          db: localDb,
          sha: getBackendSha()
        })
      });
      if (res.status === 401) {
        saveCachedAuthUser(null);
        saveBackendSha(null);
        if (onAuthRequired) onAuthRequired();
        return false;
      }
      if (!res.ok) {
        throw new Error(`Servidor PUT error ${res.status}`);
      }
      const data = await res.json();
      if (data.sha) saveBackendSha(data.sha);
      setPending(false);
      if (data.db) {
        const currentLocal = normalizeDb(getLocalDb(), getInitialDatabase);
        const serverDb = normalizeDb(data.db, getInitialDatabase);
        if (serverDb.updated_at !== currentLocal.updated_at ||
            serverDb.clientes.length !== currentLocal.clientes.length ||
            serverDb.prestamos.length !== currentLocal.prestamos.length) {
          const reconciled = mergeDatabases(currentLocal, serverDb, getInitialDatabase);
          applySyncedDb(reconciled);
        }
      }
      return true;
    }

    async function runPushNow() {
      const useBackend = isBackendActive();
      const cfg = useBackend ? null : loadConfig();
      if (!useBackend && !cfg) return false;
      if (inFlight) {
        queuedAgain = true;
        return false;
      }
      inFlight = true;
      try {
        if (useBackend) {
          return await pushBackendNow();
        }
        for (let attempt = 0; attempt < 3; attempt++) {
          let localDb = normalizeDb(getLocalDb(), getInitialDatabase);
          let shaToUse = cfg.lastSha;

          if (!shaToUse || attempt > 0) {
            const remote = await fetchRemoteGithub(cfg);
            shaToUse = remote.sha;
            if (remote.db) {
              const merged = mergeDatabases(localDb, remote.db, getInitialDatabase);
              localDb = merged;
              applySyncedDb(merged);
            }
          }

          try {
            const nextSha = await putRemoteGithub(
              cfg,
              localDb,
              shaToUse,
              `Actualizar registros (${localDb.clientes.length} clientes, ${localDb.prestamos.length} préstamos)`
            );
            cfg.lastSha = nextSha;
            cfg.lastSyncAt = new Date().toISOString();
            saveConfig(cfg);
            setPending(false);
            return true;
          } catch (err) {
            if (err.isConflict && attempt < 2) {
              cfg.lastSha = null;
              continue;
            }
            throw err;
          }
        }
      } catch (err) {
        setPending(true);
        console.warn('Sincronización en espera:', err.message);
        return false;
      } finally {
        inFlight = false;
        if (queuedAgain) {
          queuedAgain = false;
          schedulePush();
        }
      }
      return false;
    }

    function schedulePush() {
      if (!isBackendActive() && !loadConfig()) return;
      setPending(true);
      if (syncTimer) clearTimeout(syncTimer);
      syncTimer = setTimeout(() => {
        syncTimer = null;
        runPushNow();
      }, 350);
    }

    async function pullOrReconcileOnStart() {
      if (isBackendActive()) {
        if (isPending()) {
          await runPushNow();
          return;
        }
        try {
          const res = await fetchImpl('/api/datos', {
            method: 'GET',
            credentials: 'same-origin',
            cache: 'no-store'
          });
          if (res.status === 401) {
            saveCachedAuthUser(null);
            saveBackendSha(null);
            if (onAuthRequired) onAuthRequired();
            return;
          }
          if (!res.ok) return;
          const data = await res.json();
          if (data.user) {
            saveCachedAuthUser(data.user);
            if (onBackendUserSync) onBackendUserSync(data.user);
          }
          const lastSha = getBackendSha();
          if (data.db && data.sha && data.sha !== lastSha) {
            const localDb = normalizeDb(getLocalDb(), getInitialDatabase);
            let nextDb = normalizeDb(data.db, getInitialDatabase);
            if (!lastSha && !isDbEmptyUserRecords(localDb)) {
              nextDb = mergeDatabases(localDb, nextDb, getInitialDatabase);
            }
            saveBackendSha(data.sha);
            applySyncedDb(nextDb);
          }
        } catch (err) {
          console.warn('No se pudo consultar actualización remota:', err.message);
        }
        return;
      }

      const cfg = loadConfig();
      if (!cfg) return;
      if (isPending()) {
        await runPushNow();
        return;
      }
      try {
        const remote = await fetchRemoteGithub(cfg);
        if (remote.db && remote.sha && remote.sha !== cfg.lastSha) {
          const localDb = normalizeDb(getLocalDb(), getInitialDatabase);
          let nextDb = remote.db;
          if (!cfg.lastSha && !isDbEmptyUserRecords(localDb)) {
            nextDb = mergeDatabases(localDb, remote.db, getInitialDatabase);
          }
          cfg.lastSha = remote.sha;
          cfg.lastSyncAt = new Date().toISOString();
          saveConfig(cfg);
          applySyncedDb(nextDb);
        }
      } catch (err) {
        console.warn('No se pudo consultar actualización remota:', err.message);
      }
    }

    async function activateFromHash(hashStr) {
      const candidate = parseActivationHash(hashStr);
      if (!candidate) return false;

      try {
        const remote = await fetchRemoteGithub(candidate);
        const localDb = normalizeDb(getLocalDb(), getInitialDatabase);
        const nextCfg = { ...candidate, lastSha: remote.sha, lastSyncAt: new Date().toISOString() };
        saveConfig(nextCfg);

        if (remote.db) {
          if (isDbEmptyUserRecords(localDb)) {
            applySyncedDb(remote.db);
            setPending(false);
            if (onActivatedToast) onActivatedToast('Sincronización activada. Datos cargados.', 'ok');
          } else {
            const merged = mergeDatabases(localDb, remote.db, getInitialDatabase);
            applySyncedDb(merged);
            await runPushNow();
            if (onActivatedToast) onActivatedToast('Sincronización activada y datos combinados.', 'ok');
          }
        } else {
          await runPushNow();
          if (onActivatedToast) onActivatedToast('Sincronización activada correctamente.', 'ok');
        }
        return true;
      } catch (err) {
        if (onActivatedToast) {
          onActivatedToast('No se pudo activar la sincronización. Verifica el enlace.', 'error');
        }
        return false;
      }
    }

    return {
      loadConfig,
      saveConfig,
      loadCachedAuthUser,
      saveCachedAuthUser,
      isBackendBound,
      setBackendBound,
      isBackendActive,
      isPending,
      detectBackendAuth,
      loginWithCedulaPin,
      logoutBackend,
      changePin,
      schedulePush,
      runPushNow,
      pullOrReconcileOnStart,
      activateFromHash
    };
  }

  globalScope.MiAlquilerSync = {
    DEFAULT_SYNC_TARGET,
    utf8ToBase64,
    base64ToUtf8,
    normalizeDb,
    recordDeletion,
    mergeDatabases,
    parseActivationHash,
    createSyncManager
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = globalScope.MiAlquilerSync;
  }
})(typeof window !== 'undefined' ? window : globalThis);
