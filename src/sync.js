// Silent, offline-first GitHub private repository sync engine for Mi Alquiler
// Works in both browser (window.MiAlquilerSync) and Node.js (for automated tests).

(function (globalScope) {
  const SYNC_CFG_KEY = 'mi_alquiler_gh_sync_v1';
  const PENDING_SYNC_KEY = 'mi_alquiler_pending_sync_v1';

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
      onActivatedToast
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

    function isPending() {
      return storage.getItem(PENDING_SYNC_KEY) === 'true';
    }

    function setPending(flag) {
      storage.setItem(PENDING_SYNC_KEY, flag ? 'true' : 'false');
    }

    async function fetchRemote(cfg) {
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

    async function putRemote(cfg, dbObj, sha, message) {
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

    async function runPushNow() {
      const cfg = loadConfig();
      if (!cfg) return false;
      if (inFlight) {
        queuedAgain = true;
        return false;
      }
      inFlight = true;
      try {
        for (let attempt = 0; attempt < 3; attempt++) {
          let localDb = normalizeDb(getLocalDb(), getInitialDatabase);
          let shaToUse = cfg.lastSha;

          // Fetch remote SHA first if unknown or retrying after conflict
          if (!shaToUse || attempt > 0) {
            const remote = await fetchRemote(cfg);
            shaToUse = remote.sha;
            if (remote.db) {
              const merged = mergeDatabases(localDb, remote.db, getInitialDatabase);
              localDb = merged;
              applySyncedDb(merged);
            }
          }

          try {
            const nextSha = await putRemote(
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
      const cfg = loadConfig();
      if (!cfg) return;
      setPending(true);
      if (syncTimer) clearTimeout(syncTimer);
      syncTimer = setTimeout(() => {
        syncTimer = null;
        runPushNow();
      }, 350);
    }

    async function pullOrReconcileOnStart() {
      const cfg = loadConfig();
      if (!cfg) return;
      if (isPending()) {
        await runPushNow();
        return;
      }
      try {
        const remote = await fetchRemote(cfg);
        if (remote.db && remote.sha && remote.sha !== cfg.lastSha) {
          const localDb = normalizeDb(getLocalDb(), getInitialDatabase);
          let nextDb = remote.db;
          // If local had unsynced user records while lastSha was unset, merge instead of losing local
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
        const remote = await fetchRemote(candidate);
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
      isPending,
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
