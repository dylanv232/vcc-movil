// Catálogos locales para VCO: ART (pasos/riesgos/controles), actividades pendientes y procedimientos respaldados.
// Se precargan desde data/*-seed.json y se pueden actualizar por archivo JSON/CSV.
window.VCOCatalogs = (() => {
  const SEED_VERSION = 'v3';
  const VERSION_KEY = 'vco_seed_version';
  const SOURCES = [
    { store: 'art_catalog', url: 'data/art-seed.json', embedded: () => window.VCO_ART_SEED },
    { store: 'actividades_catalog', url: 'data/actividades-seed.json', embedded: () => window.VCO_ACT_SEED },
    { store: 'procedimientos_catalog', url: 'data/procedimientos-seed.json', embedded: () => window.VCO_PROC_SEED },
  ];

  function norm(s) {
    return String(s || '').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ');
  }

  async function loadSource(src) {
    if (Array.isArray(src.embedded())) return src.embedded();
    try {
      const r = await fetch(src.url, { cache: 'no-cache' });
      if (r.ok) {
        const data = await r.json();
        if (Array.isArray(data)) return data;
      }
    } catch (e) { console.warn('No se pudo cargar semilla', src.url, e); }
    return null;
  }

  async function refreshSeeds() {
    const loaded = await Promise.all(SOURCES.map(loadSource));
    if (loaded.every(x => x === null)) throw new Error('No se pudieron cargar los catálogos actualizados');
    const counts = {};
    for (let i = 0; i < SOURCES.length; i++) {
      const list = loaded[i];
      if (!list) continue;
      await VCCDB.clear(SOURCES[i].store);
      for (const item of list) await VCCDB.put(SOURCES[i].store, item);
      counts[SOURCES[i].store] = list.length;
    }
    await VCCDB.cfg(VERSION_KEY, SEED_VERSION);
    return counts;
  }

  async function ensureSeeds() {
    if (await VCCDB.cfg(VERSION_KEY) === SEED_VERSION) return;
    await refreshSeeds();
  }

  async function artSteps() {
    await ensureSeeds();
    const list = await VCCDB.all('art_catalog');
    return list.filter(x => x && x.title).sort((a, b) => String(a.title).localeCompare(String(b.title), 'es', { sensitivity: 'base' }) || (a.id - b.id));
  }
  async function actividadesPendientes() {
    await ensureSeeds();
    const list = await VCCDB.all('actividades_catalog');
    return list
      .filter(x => x && x.name && !x.deleted_at && Number(x.completed_percent || 0) < 100)
      .sort((a, b) => String(a.code || '').localeCompare(String(b.code || ''), 'es', { numeric: true }) || String(a.name).localeCompare(String(b.name), 'es', { sensitivity: 'base' }));
  }
  async function procedimientos() {
    await ensureSeeds();
    const list = await VCCDB.all('procedimientos_catalog');
    return list
      .filter(x => x && x.nombre)
      .sort((a, b) => String(b.nombre).localeCompare(String(a.nombre), 'es', { sensitivity: 'base' })); // descendente
  }
  // Pasos disponibles según el procedimiento elegido:
  // ART => pasos manuales (sin procedimiento asociado); procedimiento respaldado => pasos con ese backupId.
  function artStepsForProcedimiento(nombre, allSteps, allProcs) {
    const steps = Array.isArray(allSteps) ? allSteps : [];
    if (!nombre || nombre === 'ART') return steps.filter(s => !s.backupId);
    const procs = Array.isArray(allProcs) ? allProcs : [];
    const proc = procs.find(p => norm(p.nombre) === norm(nombre));
    if (!proc) return [];
    return steps.filter(s => s.backupId != null && String(s.backupId) === String(proc.id));
  }

  function readFileText(file) {
    return new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onload = () => resolve(String(r.result || ''));
      r.onerror = () => reject(r.error);
      r.readAsText(file, 'utf-8');
    });
  }
  function parseCSV(text) {
    const lines = String(text || '').replace(/^\uFEFF/, '').split(/\r?\n/).filter(l => l.trim());
    if (!lines.length) return [];
    const sep = (lines[0].match(/;/g) || []).length >= (lines[0].match(/,/g) || []).length ? ';' : ',';
    const split = (line) => {
      const out = []; let cur = '', q = false;
      for (let i = 0; i < line.length; i++) {
        const ch = line[i];
        if (q) { if (ch === '"' && line[i + 1] === '"') { cur += '"'; i++; } else if (ch === '"') q = false; else cur += ch; }
        else { if (ch === '"') q = true; else if (ch === sep) { out.push(cur.trim()); cur = ''; } else cur += ch; }
      }
      out.push(cur.trim()); return out;
    };
    const headers = split(lines[0]).map(h => norm(h));
    const idx = (...names) => headers.findIndex(h => names.map(norm).includes(h));
    return lines.slice(1).map(line => {
      const cols = split(line);
      const get = (...names) => { const i = idx(...names); return i >= 0 ? (cols[i] || '') : ''; };
      return { nombre: get('nombre', 'name', 'procedimiento'), fechaRespaldo: get('fecha_respaldo', 'fecha respaldo', 'fecha', 'respaldo', 'fecha respaldo') };
    }).filter(r => r.nombre);
  }

  async function importProcedimientosFile(file) {
    const text = await readFileText(file);
    let list;
    if (/\.json$/i.test(file.name)) {
      list = JSON.parse(text);
      if (!Array.isArray(list)) throw new Error('El JSON debe ser una lista');
      list = list.map(x => ({
        id: x.id != null ? x.id : undefined,
        code: String(x.code || '').trim(),
        nombre: String(x.nombre || x.name || x.procedimiento || '').trim(),
        fechaRespaldo: String(x.fechaRespaldo || x.fecha_respaldo || x.fecha || '').trim()
      })).filter(x => x.nombre);
    } else {
      list = parseCSV(text);
    }
    // merge by nombre (case-insensitive)
    const existing = await VCCDB.all('procedimientos_catalog');
    const map = new Map(existing.map(p => [norm(p.nombre), p]));
    let added = 0;
    for (const p of list) {
      const k = norm(p.nombre);
      const prev = map.get(k) || {};
      const rec = {
        id: p.id != null ? p.id : (prev.id || ('proc_' + k.replace(/[^a-z0-9]+/g, '_').slice(0, 60))),
        code: p.code || prev.code || '',
        nombre: p.nombre.trim(),
        fechaRespaldo: p.fechaRespaldo || prev.fechaRespaldo || ''
      };
      if (!map.has(k)) added++;
      map.set(k, rec);
      await VCCDB.put('procedimientos_catalog', rec);
    }
    return { total: map.size, added };
  }

  async function importArtFile(file) {
    const text = await readFileText(file);
    const list = JSON.parse(text);
    if (!Array.isArray(list)) throw new Error('El JSON de ART debe ser una lista');
    await VCCDB.clear('art_catalog');
    for (const item of list) {
      if (!item || !item.title) continue;
      const rec = {
        id: item.id || ('art_' + norm(item.title).replace(/[^a-z0-9]+/g, '_').slice(0, 50)),
        title: String(item.title).trim(),
        backupId: item.backupId != null ? item.backupId : null,
        risks: Array.isArray(item.risks) ? item.risks : []
      };
      await VCCDB.put('art_catalog', rec);
    }
    return list.length;
  }

  async function importActividadesFile(file) {
    const text = await readFileText(file);
    const list = JSON.parse(text);
    if (!Array.isArray(list)) throw new Error('El JSON de actividades debe ser una lista');
    await VCCDB.clear('actividades_catalog');
    for (const item of list) {
      if (!item || !item.name) continue;
      const rec = { id: item.id || ('act_' + (item.code || norm(item.name)).replace(/[^a-z0-9]+/gi, '_').slice(0, 50)), code: item.code || '', name: String(item.name).trim(), completed_percent: Number(item.completed_percent || 0) };
      await VCCDB.put('actividades_catalog', rec);
    }
    return list.length;
  }

  async function counts() {
    await ensureSeeds();
    const [a, ac, p] = await Promise.all([VCCDB.all('art_catalog'), VCCDB.all('actividades_catalog'), VCCDB.all('procedimientos_catalog')]);
    return {
      art: a.length,
      artManual: a.filter(x => !x.backupId).length,
      actividades: ac.filter(x => x && !x.deleted_at && Number(x.completed_percent || 0) < 100).length,
      procedimientos: p.length
    };
  }

  async function ensureReady() { await ensureSeeds(); }

  return { ensureReady, refreshSeeds, artSteps, artStepsForProcedimiento, actividadesPendientes, procedimientos, importProcedimientosFile, importArtFile, importActividadesFile, counts, norm };
})();
