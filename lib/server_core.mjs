import crypto from 'node:crypto';
import syncPkg from '../src/sync.js';
import schemaPkg from '../src/schema_and_excel.js';

const { utf8ToBase64, base64ToUtf8, normalizeDb, mergeDatabases } = syncPkg;
const { getInitialDatabase } = schemaPkg;

const COOKIE_NAME = 'mi_alquiler_session';
const SESSION_TTL_SEC = 400 * 24 * 60 * 60; // 400 días (máximo de navegadores, con renovación automática)
const MAX_BODY_BYTES = 4 * 1024 * 1024;
const FAIL_WINDOW_MS = 10 * 60 * 1000;
const COOLDOWN_MS = 3 * 60 * 1000;
const MAX_FAILED_ATTEMPTS = 8;

const DEFAULT_HEADERS = {
  'Content-Type': 'application/json; charset=utf-8',
  'Cache-Control': 'no-store, max-age=0',
  'X-Robots-Tag': 'noindex, nofollow, noarchive'
};

export function normalizeCedula(val) {
  return String(val ?? '').replace(/\D/g, '');
}

export function normalizePin(val) {
  return String(val ?? '').replace(/\s+/g, '');
}

export function maskCedula(cedula) {
  const digits = normalizeCedula(cedula);
  if (digits.length <= 4) return '••••';
  return '••••' + digits.slice(-4);
}

function timingSafeEqualStr(a, b) {
  const ha = crypto.createHash('sha256').update(String(a)).digest();
  const hb = crypto.createHash('sha256').update(String(b)).digest();
  return crypto.timingSafeEqual(ha, hb);
}

function toB64Url(input) {
  return Buffer.from(input).toString('base64url');
}

function fromB64Url(str) {
  return Buffer.from(String(str || ''), 'base64url').toString('utf8');
}

export function readServerConfig(env = process.env) {
  const token = String(env.GITHUB_TOKEN || env.SYNC_GITHUB_TOKEN || '').trim();
  const owner = String(env.GITHUB_DATA_OWNER || 'jrami169').trim();
  const repo = String(env.GITHUB_DATA_REPO || 'mi-alquiler-datos').trim();
  const branch = String(env.GITHUB_DATA_BRANCH || 'main').trim();
  const explicitSecret = String(env.SESSION_SECRET || '').trim();
  const sessionSecret = explicitSecret || (
    token
      ? crypto.createHmac('sha256', 'mi-alquiler-session-key-v1').update(token).digest('hex')
      : ''
  );
  return {
    token,
    owner,
    repo,
    branch,
    sessionSecret,
    usuariosEnv: String(env.USUARIOS_AUTORIZADOS || env.CEDULAS_AUTORIZADAS || '').trim()
  };
}

function addUserIfValid(map, rawEntry) {
  if (!rawEntry || typeof rawEntry !== 'object') return;
  if (rawEntry.activo === false) return;
  const cedula = normalizeCedula(rawEntry.cedula);
  const pin = normalizePin(rawEntry.pin);
  if (!/^\d{4,20}$/.test(cedula)) return;
  if (!/^\d{4}$/.test(pin)) return;
  const nombre = String(rawEntry.nombre || 'Usuario').trim() || 'Usuario';
  map.set(cedula, { cedula, pin, nombre });
}

export function parseUsersList(rawList) {
  const map = new Map();
  if (Array.isArray(rawList)) {
    for (const item of rawList) addUserIfValid(map, item);
  } else if (rawList && typeof rawList === 'object' && Array.isArray(rawList.usuarios)) {
    for (const item of rawList.usuarios) addUserIfValid(map, item);
  }
  return map;
}

export function parseUsersFromEnv(raw) {
  const text = String(raw || '').trim();
  if (!text) return new Map();

  if (text.startsWith('[') || text.startsWith('{')) {
    try {
      return parseUsersList(JSON.parse(text));
    } catch (_) {
      return new Map();
    }
  }

  const map = new Map();
  const parts = text.split(/[,;\n]+/).map(s => s.trim()).filter(Boolean);
  for (const part of parts) {
    const pieces = part.split(/[:|/]/).map(s => s.trim());
    if (pieces.length >= 2) {
      addUserIfValid(map, {
        cedula: pieces[0],
        pin: pieces[1],
        nombre: pieces.slice(2).join(' ') || 'Usuario',
        activo: true
      });
    }
  }
  return map;
}

function parseCookies(request) {
  const header = request.headers.get('cookie') || '';
  const out = {};
  for (const chunk of header.split(';')) {
    const idx = chunk.indexOf('=');
    if (idx <= 0) continue;
    const key = chunk.slice(0, idx).trim();
    const val = chunk.slice(idx + 1).trim();
    try {
      out[key] = decodeURIComponent(val);
    } catch (_) {
      out[key] = val;
    }
  }
  return out;
}

function isHttpsRequest(request) {
  const proto = String(request.headers.get('x-forwarded-proto') || '').split(',')[0].trim().toLowerCase();
  if (proto === 'https') return true;
  if (proto === 'http') return false;
  try {
    return new URL(request.url).protocol === 'https:';
  } catch (_) {
    return false;
  }
}

function buildCookieHeader(value, maxAgeSec, isHttps) {
  const base = `${COOKIE_NAME}=${encodeURIComponent(value)}; Path=/; HttpOnly; SameSite=Lax; Max-Age=${maxAgeSec}`;
  return isHttps ? `${base}; Secure` : base;
}

function signSessionToken(payloadObj, secret) {
  const bodyB64 = toB64Url(JSON.stringify(payloadObj));
  const sig = crypto.createHmac('sha256', secret).update(bodyB64).digest('base64url');
  return `${bodyB64}.${sig}`;
}

function verifySessionToken(tokenStr, secret) {
  if (!tokenStr || !secret) return null;
  const parts = String(tokenStr).split('.');
  if (parts.length !== 2) return null;
  const [bodyB64, sigB64] = parts;
  const expectedSig = crypto.createHmac('sha256', secret).update(bodyB64).digest('base64url');
  if (!timingSafeEqualStr(sigB64, expectedSig)) return null;
  try {
    const parsed = JSON.parse(fromB64Url(bodyB64));
    if (!parsed || !parsed.cedula || !parsed.exp || Date.now() > Number(parsed.exp)) {
      return null;
    }
    return parsed;
  } catch (_) {
    return null;
  }
}

function jsonResponse(status, data, extraHeaders = {}) {
  return new Response(JSON.stringify(data), {
    status,
    headers: { ...DEFAULT_HEADERS, ...extraHeaders }
  });
}

async function readJsonBody(request) {
  const text = await request.text();
  if (Buffer.byteLength(text, 'utf8') > MAX_BODY_BYTES) {
    const err = new Error('Payload demasiado grande.');
    err.status = 413;
    throw err;
  }
  if (!text.trim()) return {};
  try {
    return JSON.parse(text);
  } catch (_) {
    const err = new Error('JSON inválido.');
    err.status = 400;
    throw err;
  }
}

export function createHandlers(options = {}) {
  const getEnv = typeof options.env === 'function' ? options.env : () => (options.env || process.env);
  const fetchImpl = options.fetchImpl || globalThis.fetch.bind(globalThis);
  const disableDelay = Boolean(options.disableDelay);
  const failureTracker = new Map();

  function getClientIp(request) {
    const fwd = request.headers.get('x-forwarded-for');
    if (fwd) return fwd.split(',')[0].trim();
    return request.headers.get('x-real-ip') || 'local';
  }

  function isRateLimited(ip) {
    const rec = failureTracker.get(ip);
    if (!rec) return false;
    const now = Date.now();
    if (rec.blockedUntil && now < rec.blockedUntil) return true;
    if (now - rec.firstAt > FAIL_WINDOW_MS) {
      failureTracker.delete(ip);
      return false;
    }
    return false;
  }

  function recordFailure(ip) {
    const now = Date.now();
    const rec = failureTracker.get(ip);
    if (!rec || now - rec.firstAt > FAIL_WINDOW_MS) {
      failureTracker.set(ip, { count: 1, firstAt: now, blockedUntil: 0 });
      return;
    }
    rec.count += 1;
    if (rec.count >= MAX_FAILED_ATTEMPTS) {
      rec.blockedUntil = now + COOLDOWN_MS;
    }
  }

  function clearFailures(ip) {
    failureTracker.delete(ip);
  }

  async function minDelay() {
    if (disableDelay) return;
    await new Promise(resolve => setTimeout(resolve, 220));
  }

  async function fetchGithubFile(cfg, filePath) {
    const url = `https://api.github.com/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/contents/${filePath}?ref=${encodeURIComponent(cfg.branch)}&t=${Date.now()}`;
    const res = await fetchImpl(url, {
      cache: 'no-store',
      headers: {
        Accept: 'application/vnd.github+json',
        Authorization: `Bearer ${cfg.token}`,
        'User-Agent': 'Mi-Alquiler-Vercel/1.0'
      }
    });
    if (res.status === 404) {
      return { exists: false, sha: null, content: null };
    }
    if (!res.ok) {
      const err = new Error(`GitHub GET error ${res.status}`);
      err.status = res.status;
      throw err;
    }
    const data = await res.json();
    const text = base64ToUtf8(data.content || '');
    return { exists: true, sha: data.sha || null, content: JSON.parse(text) };
  }

  async function putGithubFile(cfg, filePath, jsonObj, sha, commitMessage) {
    const url = `https://api.github.com/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/contents/${filePath}`;
    const payload = {
      message: commitMessage,
      content: utf8ToBase64(JSON.stringify(jsonObj, null, 2) + '\n'),
      branch: cfg.branch
    };
    if (sha) payload.sha = sha;

    const res = await fetchImpl(url, {
      method: 'PUT',
      headers: {
        Accept: 'application/vnd.github+json',
        'Content-Type': 'application/json',
        Authorization: `Bearer ${cfg.token}`,
        'User-Agent': 'Mi-Alquiler-Vercel/1.0'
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
      throw err;
    }
    const data = await res.json();
    return data.content?.sha || null;
  }

  async function loadAuthorizedUsers(cfg) {
    const merged = new Map(parseUsersFromEnv(cfg.usuariosEnv));
    const remote = await fetchGithubFile(cfg, 'autorizados.json');
    if (remote.exists && remote.content) {
      const list = Array.isArray(remote.content)
        ? remote.content
        : (Array.isArray(remote.content.usuarios) ? remote.content.usuarios : []);
      for (const rawEntry of list) {
        if (!rawEntry || typeof rawEntry !== 'object') continue;
        const cedula = normalizeCedula(rawEntry.cedula);
        if (!/^\d{4,20}$/.test(cedula)) continue;
        if (rawEntry.activo === false) {
          merged.delete(cedula);
          continue;
        }
        const pin = normalizePin(rawEntry.pin);
        if (!/^\d{4}$/.test(pin)) continue;
        const nombre = String(rawEntry.nombre || 'Usuario').trim() || 'Usuario';
        merged.set(cedula, { cedula, pin, nombre });
      }
    }
    return merged;
  }

  async function authenticateRequest(request, cfg) {
    const cookies = parseCookies(request);
    const tokenStr = cookies[COOKIE_NAME];
    const session = verifySessionToken(tokenStr, cfg.sessionSecret);
    if (!session) return { ok: false, hadCookie: Boolean(tokenStr), user: null };

    const users = await loadAuthorizedUsers(cfg);
    const activeUser = users.get(normalizeCedula(session.cedula));
    if (!activeUser) {
      return { ok: false, hadCookie: true, user: null };
    }
    return {
      ok: true,
      hadCookie: true,
      user: {
        cedula: activeUser.cedula,
        nombre: activeUser.nombre,
        pin: activeUser.pin,
        cedulaMasked: maskCedula(activeUser.cedula)
      }
    };
  }

  async function handleAuthRequest(request) {
    if (request.method === 'OPTIONS') {
      return new Response(null, { status: 204, headers: DEFAULT_HEADERS });
    }

    const cfg = readServerConfig(getEnv());
    const https = isHttpsRequest(request);

    if (request.method === 'GET') {
      if (!cfg.token) {
        return jsonResponse(200, { authenticated: false, setupMissing: true });
      }
      try {
        const auth = await authenticateRequest(request, cfg);
        if (!auth.ok) {
          const extra = auth.hadCookie ? { 'Set-Cookie': buildCookieHeader('', 0, https) } : {};
          return jsonResponse(200, { authenticated: false }, extra);
        }
        const now = Date.now();
        const refreshedCookie = signSessionToken({
          cedula: auth.user.cedula,
          nombre: auth.user.nombre,
          iat: now,
          exp: now + SESSION_TTL_SEC * 1000
        }, cfg.sessionSecret);
        return jsonResponse(200, {
          authenticated: true,
          user: { nombre: auth.user.nombre, cedulaMasked: auth.user.cedulaMasked }
        }, {
          'Set-Cookie': buildCookieHeader(refreshedCookie, SESSION_TTL_SEC, https)
        });
      } catch (_) {
        return jsonResponse(502, {
          authenticated: false,
          error: 'No se pudo verificar la conexión con el repositorio privado.'
        });
      }
    }

    if (request.method === 'POST') {
      let body;
      try {
        body = await readJsonBody(request);
      } catch (err) {
        return jsonResponse(err.status || 400, { error: err.message });
      }

      if (body && body.action === 'logout') {
        return jsonResponse(200, { ok: true }, {
          'Set-Cookie': buildCookieHeader('', 0, https)
        });
      }

      if (!cfg.token) {
        return jsonResponse(503, {
          error: 'Falta configurar GITHUB_TOKEN en Vercel.',
          code: 'MISSING_GITHUB_TOKEN'
        });
      }

      const ip = getClientIp(request);
      if (isRateLimited(ip)) {
        return jsonResponse(429, {
          error: 'Demasiados intentos fallidos. Espera 3 minutos e intenta de nuevo.'
        });
      }

      if (body && body.action === 'change_pin') {
        let auth;
        try {
          auth = await authenticateRequest(request, cfg);
        } catch (_) {
          return jsonResponse(502, { error: 'No se pudo validar tu sesión en GitHub.' });
        }
        if (!auth.ok) {
          const extra = auth.hadCookie ? { 'Set-Cookie': buildCookieHeader('', 0, https) } : {};
          return jsonResponse(401, { error: 'Tu sesión venció. Ingresa de nuevo.', code: 'AUTH_REQUIRED' }, extra);
        }

        const currentPin = normalizePin(body.currentPin);
        const newPin = normalizePin(body.newPin);

        if (!/^\d{4}$/.test(currentPin) || !timingSafeEqualStr(currentPin, auth.user.pin)) {
          recordFailure(ip);
          await minDelay();
          return jsonResponse(401, { error: 'El PIN actual es incorrecto.' });
        }

        clearFailures(ip);

        if (!/^\d{4}$/.test(newPin)) {
          return jsonResponse(400, { error: 'El nuevo PIN debe tener exactamente 4 dígitos numéricos.' });
        }
        if (newPin === currentPin) {
          return jsonResponse(400, { error: 'El nuevo PIN debe ser diferente al actual.' });
        }

        try {
          for (let attempt = 0; attempt < 3; attempt++) {
            const remote = await fetchGithubFile(cfg, 'autorizados.json');
            const doc = remote.exists && remote.content && typeof remote.content === 'object'
              ? {
                  nota: remote.content.nota || 'Lista privada de personas autorizadas para ingresar a Mi Alquiler.',
                  usuarios: Array.isArray(remote.content.usuarios) ? [...remote.content.usuarios] : []
                }
              : {
                  nota: 'Lista privada de personas autorizadas para ingresar a Mi Alquiler.',
                  usuarios: []
                };

            let updated = false;
            for (const entry of doc.usuarios) {
              if (entry && normalizeCedula(entry.cedula) === auth.user.cedula) {
                entry.pin = newPin;
                entry.activo = true;
                entry.updated_at = new Date().toISOString();
                updated = true;
                break;
              }
            }
            if (!updated) {
              doc.usuarios.push({
                cedula: auth.user.cedula,
                pin: newPin,
                nombre: auth.user.nombre,
                activo: true,
                updated_at: new Date().toISOString()
              });
            }

            try {
              await putGithubFile(cfg, 'autorizados.json', doc, remote.sha, `Actualizar PIN de ${auth.user.nombre}`);
              const now = Date.now();
              const freshCookie = signSessionToken({
                cedula: auth.user.cedula,
                nombre: auth.user.nombre,
                iat: now,
                exp: now + SESSION_TTL_SEC * 1000
              }, cfg.sessionSecret);
              return jsonResponse(200, {
                ok: true,
                user: { nombre: auth.user.nombre, cedulaMasked: auth.user.cedulaMasked }
              }, {
                'Set-Cookie': buildCookieHeader(freshCookie, SESSION_TTL_SEC, https)
              });
            } catch (err) {
              if (err.isConflict && attempt < 2) continue;
              throw err;
            }
          }
        } catch (_) {
          return jsonResponse(502, { error: 'No se pudo guardar el nuevo PIN en GitHub.' });
        }
      }

      let users;
      try {
        users = await loadAuthorizedUsers(cfg);
      } catch (_) {
        return jsonResponse(502, {
          error: 'No se pudo consultar la lista privada en GitHub. Revisa el token del servidor.'
        });
      }

      if (users.size === 0) {
        return jsonResponse(503, {
          error: 'Aún no hay cédulas ni PIN autorizados en autorizados.json o Vercel.',
          code: 'NO_USERS_CONFIGURED'
        });
      }

      const cedula = normalizeCedula(body.cedula);
      const pin = normalizePin(body.pin);
      const candidate = users.get(cedula);
      const pinValid = candidate
        ? timingSafeEqualStr(pin, candidate.pin)
        : timingSafeEqualStr(pin, '____dummy____');

      if (!/^\d{4,20}$/.test(cedula) || !/^\d{4}$/.test(pin) || !candidate || !pinValid) {
        recordFailure(ip);
        await minDelay();
        return jsonResponse(401, {
          error: 'Cédula o PIN incorrectos. Verifica e intenta de nuevo.'
        });
      }

      clearFailures(ip);
      const now = Date.now();
      const cookieToken = signSessionToken({
        cedula: candidate.cedula,
        nombre: candidate.nombre,
        iat: now,
        exp: now + SESSION_TTL_SEC * 1000
      }, cfg.sessionSecret);

      return jsonResponse(200, {
        ok: true,
        user: {
          nombre: candidate.nombre,
          cedulaMasked: maskCedula(candidate.cedula)
        }
      }, {
        'Set-Cookie': buildCookieHeader(cookieToken, SESSION_TTL_SEC, https)
      });
    }

    return jsonResponse(405, { error: 'Método no permitido.' });
  }

  async function handleDatosRequest(request) {
    if (request.method === 'OPTIONS') {
      return new Response(null, { status: 204, headers: DEFAULT_HEADERS });
    }

    const cfg = readServerConfig(getEnv());
    const https = isHttpsRequest(request);
    if (!cfg.token) {
      return jsonResponse(503, { error: 'Falta configurar GITHUB_TOKEN en el servidor.' });
    }

    if (request.method === 'GET') {
      const cookies = parseCookies(request);
      const tokenStr = cookies[COOKIE_NAME];
      const session = verifySessionToken(tokenStr, cfg.sessionSecret);
      if (!session) {
        const extra = tokenStr ? { 'Set-Cookie': buildCookieHeader('', 0, https) } : {};
        return jsonResponse(401, { error: 'Debes ingresar con tu cédula y PIN.', code: 'AUTH_REQUIRED' }, extra);
      }

      try {
        const [users, remoteDatos] = await Promise.all([
          loadAuthorizedUsers(cfg),
          fetchGithubFile(cfg, 'datos.json')
        ]);
        const activeUser = users.get(normalizeCedula(session.cedula));
        if (!activeUser) {
          return jsonResponse(401, { error: 'Tu acceso no está activo.', code: 'AUTH_REQUIRED' }, {
            'Set-Cookie': buildCookieHeader('', 0, https)
          });
        }

        const db = remoteDatos.exists && remoteDatos.content
          ? normalizeDb(remoteDatos.content, getInitialDatabase)
          : normalizeDb(getInitialDatabase(), getInitialDatabase);

        const now = Date.now();
        const refreshedCookie = signSessionToken({
          cedula: activeUser.cedula,
          nombre: activeUser.nombre,
          iat: now,
          exp: now + SESSION_TTL_SEC * 1000
        }, cfg.sessionSecret);

        return jsonResponse(200, {
          sha: remoteDatos.sha,
          db,
          user: {
            nombre: activeUser.nombre,
            cedulaMasked: maskCedula(activeUser.cedula)
          }
        }, {
          'Set-Cookie': buildCookieHeader(refreshedCookie, SESSION_TTL_SEC, https)
        });
      } catch (_) {
        return jsonResponse(502, { error: 'No se pudieron leer los datos desde GitHub.' });
      }
    }

    if (request.method === 'PUT') {
      let auth;
      try {
        auth = await authenticateRequest(request, cfg);
      } catch (_) {
        return jsonResponse(502, { error: 'No se pudo validar tu usuario en el servidor.' });
      }
      if (!auth.ok) {
        const extra = auth.hadCookie ? { 'Set-Cookie': buildCookieHeader('', 0, https) } : {};
        return jsonResponse(401, { error: 'Sesión vencida o sin permiso.', code: 'AUTH_REQUIRED' }, extra);
      }

      let body;
      try {
        body = await readJsonBody(request);
      } catch (err) {
        return jsonResponse(err.status || 400, { error: err.message });
      }

      if (!body || !body.db || typeof body.db !== 'object') {
        return jsonResponse(400, { error: 'Falta el objeto db válido.' });
      }

      const incomingDb = normalizeDb(body.db, getInitialDatabase);
      let candidateSha = body.sha ? String(body.sha) : null;

      try {
        for (let attempt = 0; attempt < 3; attempt++) {
          let dbToWrite = incomingDb;
          let shaToUse = candidateSha;

          if (!shaToUse || attempt > 0) {
            const remote = await fetchGithubFile(cfg, 'datos.json');
            shaToUse = remote.sha;
            if (remote.exists && remote.content) {
              dbToWrite = mergeDatabases(incomingDb, remote.content, getInitialDatabase);
            }
          }

          try {
            const commitMsg = `Actualizado por ${auth.user.nombre} (${dbToWrite.clientes.length} clientes, ${dbToWrite.prestamos.length} préstamos)`;
            const nextSha = await putGithubFile(cfg, 'datos.json', dbToWrite, shaToUse, commitMsg);
            return jsonResponse(200, {
              ok: true,
              sha: nextSha,
              db: dbToWrite
            });
          } catch (err) {
            if (err.isConflict && attempt < 2) {
              candidateSha = null;
              continue;
            }
            throw err;
          }
        }
      } catch (_) {
        return jsonResponse(502, { error: 'No se pudo guardar en GitHub en este momento.' });
      }
    }

    return jsonResponse(405, { error: 'Método no permitido.' });
  }

  return {
    handleAuthRequest,
    handleDatosRequest
  };
}

const defaultHandlers = createHandlers();
export const handleAuthRequest = defaultHandlers.handleAuthRequest;
export const handleDatosRequest = defaultHandlers.handleDatosRequest;
