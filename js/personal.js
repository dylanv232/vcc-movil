// Planilla de personal: importación de archivo (WhatsApp), alta manual y sincronización opcional.
window.VCCPersonal = (() => {
  const DB = window.VCCDB;

  function normTurno(raw) {
    const s = String(raw || '').trim().toLowerCase();
    if (!s) return '';
    if (s.includes('4x3')) return 'Turno 4x3';
    if (/^(turno\s*)?b\b/.test(s) || s.includes('turno b')) return 'Turno B';
    if (/^(turno\s*)?a\b/.test(s) || s.includes('turno a')) return 'Turno A';
    return '';
  }

  function normNivel(raw) {
    const n = Number(raw);
    return Number.isInteger(n) && n >= 1 && n <= 9 ? n : 99;
  }

  function keyFor(p) {
    return [p.nombre, p.cargo, p.turno].map(x => String(x || '').trim().toLowerCase()).join('|');
  }

  function parseCSV(text) {
    text = text.replace(/^\uFEFF/, '');
    const firstLine = text.split(/\r?\n/).find(l => l.trim()) || '';
    const delim = (firstLine.match(/;/g) || []).length > (firstLine.match(/,/g) || []).length ? ';' : ',';
    const rows = [];
    let row = [], cell = '', quoted = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (quoted) {
        if (c === '"' && text[i + 1] === '"') { cell += '"'; i++; }
        else if (c === '"') quoted = false;
        else cell += c;
      } else if (c === '"') quoted = true;
      else if (c === delim) { row.push(cell.trim()); cell = ''; }
      else if (c === '\n' || c === '\r') {
        if (c === '\r' && text[i + 1] === '\n') i++;
        row.push(cell.trim());
        if (row.some(x => x)) rows.push(row);
        row = []; cell = '';
      } else cell += c;
    }
    row.push(cell.trim());
    if (row.some(x => x)) rows.push(row);
    if (!rows.length) return [];

    const head = rows[0].map(h => h.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, ''));
    const hasHeader = head.some(h => /nombre|full_name|name|persona|cargo|position|turno|shift/.test(h));
    let iNombre = 0, iCargo = 1, iTurno = 2, start = 0;
    if (hasHeader) {
      const find = (rx) => head.findIndex(h => rx.test(h));
      iNombre = Math.max(0, find(/nombre|full_name|^name|persona/));
      iCargo = find(/cargo|position|puesto/);
      iTurno = find(/turno|shift/);
      start = 1;
    }
    const iNivel = hasHeader ? find(/nivel|jerarqu|hierarchy/) : -1;
    return rows.slice(start).map(r => ({
      nombre: (r[iNombre] || '').trim(),
      cargo: iCargo >= 0 ? (r[iCargo] || '').trim() : '',
      turno: iTurno >= 0 ? normTurno(r[iTurno]) : '',
      nivel: iNivel >= 0 ? normNivel(r[iNivel]) : 99
    })).filter(p => p.nombre);
  }

  async function parseFile(file) {
    const text = await file.text();
    let people;
    if (/\.json$/i.test(file.name) || text.trim().startsWith('[') || text.trim().startsWith('{')) {
      const data = JSON.parse(text);
      const arr = Array.isArray(data) ? data : (data.personal || data.personnel || data.data || []);
      people = arr.map(p => ({
        nombre: String(p.nombre || p.full_name || p.name || p.persona || '').trim(),
        cargo: String(p.cargo || p.position || p.puesto || '').trim(),
        turno: normTurno(p.turno || p.shift),
        nivel: normNivel(p.nivel || p.hierarchy_level)
      })).filter(p => p.nombre);
    } else {
      people = parseCSV(text);
    }
    return people.map(p => ({ ...p, id: keyFor(p) }));
  }

  function sortByHierarchy(list) {
    return list.sort((a, b) => (Number(a.nivel) || 99) - (Number(b.nivel) || 99) ||
      a.nombre.localeCompare(b.nombre, 'es'));
  }

  function label(p) {
    const nombre = String(p.nombre || '').trim();
    const cargo = String(p.cargo || '').trim();
    return cargo ? `${nombre} - ${cargo}` : nombre;
  }

  async function savePeople(people) {
    await DB.clear('personal');
    const seen = new Set();
    for (const p of people) {
      const id = keyFor(p);
      if (seen.has(id)) continue;
      seen.add(id);
      await DB.put('personal', {
        id,
        nombre: p.nombre.trim(),
        cargo: (p.cargo || '').trim(),
        turno: normTurno(p.turno),
        nivel: normNivel(p.nivel)
      });
    }
    await DB.cfg('personal_updated_at', new Date().toISOString());
    return seen.size;
  }

  let seedPromise = null;
  async function seedIfEmpty() {
    const existing = await DB.all('personal');
    if (existing.length) return;
    if (!seedPromise) {
      seedPromise = (window.VCC_SEED
        ? Promise.resolve(window.VCC_SEED)
        : fetch('data/personal-seed.json', { cache: 'no-cache' }).then(r => r.ok ? r.json() : []))
        .then(list => savePeople(list))
        .catch(e => { console.warn('No se pudo precargar la planilla:', e); return 0; })
        .finally(() => { seedPromise = null; });
    }
    await seedPromise;
  }
  async function all() {
    await seedIfEmpty();
    const list = await DB.all('personal');
    return sortByHierarchy(list);
  }

  // Sugerencia: turno elegido + todo el personal 4x3, ordenados por nivel jerárquico
  async function suggested(turnoLetra) {
    const target = turnoLetra === 'B' ? 'Turno B' : 'Turno A';
    const list = await all();
    return list.filter(p => p.turno === target || p.turno === 'Turno 4x3');
  }

  async function addManual(person) {
    const p = {
      nombre: (person.nombre || '').trim(),
      cargo: (person.cargo || '').trim(),
      turno: normTurno(person.turno),
      nivel: normNivel(person.nivel)
    };
    if (!p.nombre) throw new Error('Escriba el nombre');
    p.id = keyFor(p);
    await DB.put('personal', p);
    await DB.cfg('personal_updated_at', new Date().toISOString());
    return p;
  }

  async function remove(id) { await DB.del('personal', id); }

  async function sync(apiUrl, token) {
    const base = String(apiUrl || '').replace(/\/+$/, '');
    if (!base || !token) throw new Error('Falta la dirección o la clave de MyG');
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), 8000);
    try {
      const res = await fetch(base + '/api/vcc/personal', {
        headers: { 'X-API-Token': token, 'Accept': 'application/json' },
        signal: ctrl.signal, cache: 'no-store'
      });
      if (!res.ok) throw new Error(res.status === 401 ? 'La clave no es válida' : 'No se pudo conectar con MyG');
      const data = await res.json();
      const list = (data.personal || []).map(p => ({
        nombre: String(p.nombre || '').trim(),
        cargo: String(p.cargo || '').trim(),
        turno: normTurno(p.turno),
        nivel: normNivel(p.nivel || p.hierarchy_level)
      })).filter(p => p.nombre);
      if (!list.length) throw new Error('MyG devolvió una planilla vacía');
      const count = await savePeople(list);
      return count;
    } finally { clearTimeout(timer); }
  }

  return { normTurno, normNivel, label, parseFile, savePeople, all, suggested, addManual, remove, sync, keyFor };
})();
