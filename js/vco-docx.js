// Genera el DOCX VCO (Verificación Control Operacional) rellenando la plantilla oficial.
// Mantiene tamaños/estructura: 3 ítems ocupan el mismo espacio total que la tabla original.
window.VCODocx = (() => {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  function pad2(n) { return String(n).padStart(2, '0'); }
  function fmtDate(iso) {
    const d = iso ? new Date(iso + 'T00:00:00') : new Date();
    return `${pad2(d.getDate())}-${pad2(d.getMonth() + 1)}-${d.getFullYear()}`;
  }
  function safeName(s) {
    return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 40) || 'VCO';
  }
  function child(parent, ns, name) {
    for (let i = 0; i < parent.childNodes.length; i++) {
      const n = parent.childNodes[i];
      if (n.nodeType === 1 && n.localName === name && n.namespaceURI === ns) return n;
    }
    return null;
  }
  function children(parent, ns, name) {
    const out = [];
    for (let i = 0; i < parent.childNodes.length; i++) {
      const n = parent.childNodes[i];
      if (n.nodeType === 1 && n.localName === name && n.namespaceURI === ns) out.push(n);
    }
    return out;
  }
  function descendants(node, ns, name) { return Array.from(node.getElementsByTagNameNS(ns, name)); }
  function getText(node) { return descendants(node, W, 't').map(t => t.textContent).join(''); }
  function setRunText(run, value) {
    descendants(run, W, 't').forEach(t => t.parentNode.removeChild(t));
    const t = run.ownerDocument.createElementNS(W, 'w:t');
    if (/^\s|\s$/.test(value)) t.setAttribute('xml:space', 'preserve');
    t.textContent = value;
    run.appendChild(t);
  }
  function clearTextKeepSize(node) {
    const ps = node.localName === 'p' ? [node] : children(node, W, 'p');
    for (const p of ps) {
      const pPr = child(p, W, 'pPr');
      const runs = children(p, W, 'r');
      const rPr = runs.map(r => child(r, W, 'rPr')).find(Boolean);
      if (rPr && pPr) { const old = child(pPr, W, 'rPr'); if (old) pPr.removeChild(old); pPr.appendChild(rPr.cloneNode(true)); }
      descendants(p, W, 't').forEach(t => { t.textContent = ''; });
    }
  }
  function setCellText(cell, value) {
    const ps = children(cell, W, 'p');
    if (!ps.length) return;
    const p = ps[0];
    const runs = children(p, W, 'r');
    if (runs.length) {
      setRunText(runs[0], value == null ? '' : String(value));
      for (let i = 1; i < runs.length; i++) setRunText(runs[i], '');
    } else {
      const r = p.ownerDocument.createElementNS(W, 'w:r');
      setRunText(r, value == null ? '' : String(value));
      p.appendChild(r);
    }
    for (let i = 1; i < ps.length; i++) clearTextKeepSize(ps[i]);
  }
  function setCellLines(cell, lines) {
    const ps = children(cell, W, 'p');
    if (!ps.length) return;
    // ensure enough paragraphs
    while (children(cell, W, 'p').length < lines.length) {
      const clone = ps[ps.length - 1].cloneNode(true);
      cell.appendChild(clone);
    }
    const ps2 = children(cell, W, 'p');
    lines.forEach((line, idx) => {
      const p = ps2[idx];
      const runs = children(p, W, 'r');
      if (runs.length) { setRunText(runs[0], line); for (let i = 1; i < runs.length; i++) setRunText(runs[i], ''); }
      else { const r = p.ownerDocument.createElementNS(W, 'w:r'); setRunText(r, line); p.appendChild(r); }
    });
    for (let i = lines.length; i < ps2.length; i++) clearTextKeepSize(ps2[i]);
  }

  function findCellByText(tbl, needle) {
    const n = norm(needle);
    for (const row of children(tbl, W, 'tr')) {
      for (const cell of children(row, W, 'tc')) {
        if (norm(getText(cell)).includes(n)) return { row, cell };
      }
    }
    return null;
  }
  function norm(s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim(); }

  function setLabeledField(tbl, label, value) {
    // cells like "SUPERVISOR" followed by empty cell, or "FECHA" etc.
    for (const row of children(tbl, W, 'tr')) {
      const cells = children(row, W, 'tc');
      for (let i = 0; i < cells.length; i++) {
        const t = norm(getText(cells[i]));
        if (t === norm(label) && cells[i + 1]) { setCellText(cells[i + 1], value); return true; }
      }
    }
    return false;
  }

  function setRowHeight(row, val) {
    const trPr = child(row, W, 'trPr') || row.insertBefore(row.ownerDocument.createElementNS(W, 'w:trPr'), row.firstChild);
    let h = child(trPr, W, 'trHeight');
    if (!h) { h = row.ownerDocument.createElementNS(W, 'w:trHeight'); trPr.appendChild(h); }
    h.setAttribute('w:val', String(val));
    h.setAttribute('w:hRule', 'exact');
  }

  async function loadTemplate() {
    if (window.VCO_TEMPLATE_B64) {
      const bin = atob(window.VCO_TEMPLATE_B64); const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      return bytes.buffer;
    }
    const resp = await fetch('assets/plantilla-vco.docx', { cache: 'no-cache' });
    if (!resp.ok) throw new Error('No se pudo cargar la plantilla VCO');
    return resp.arrayBuffer();
  }

  function composeConclusion(items) {
    // returns {felicitado, instruir}
    const sin = items.map((it, i) => ({ n: i + 1, ok: !it.desviacion })).filter(x => x.ok).map(x => x.n);
    const con = items.map((it, i) => ({ n: i + 1, ok: !it.desviacion })).filter(x => !x.ok).map(x => x.n);
    const fmtNos = (arr) => arr.length === 1 ? `N° ${arr[0]}` : `N° ${arr.join(', ')}`;
    return {
      felicitado: sin.length ? `Si, por el paso ${fmtNos(sin)}` : 'No en esta oportunidad',
      instruir: con.length ? `Si, en el paso ${fmtNos(con)}` : 'No fue necesario',
    };
  }

  async function generate(rec) {
    const zip = await JSZip.loadAsync(await loadTemplate());
    const docFile = zip.file('word/document.xml');
    if (!docFile) throw new Error('Plantilla VCO inválida (sin document.xml)');
    const xml = await docFile.async('string');
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    const tables = descendants(doc, W, 'tbl');
    if (tables.length < 3) throw new Error('Plantilla VCO inválida (tablas no encontradas)');
    const [tInfo, tSteps, tRes] = tables;
    const fecha = fmtDate(rec.fecha);

    // Tabla 0: info
    setLabeledField(tInfo, 'Empresa', 'MyG');
    setLabeledField(tInfo, 'SUPERINTENDENCIA', 'Operaciones');
    setLabeledField(tInfo, 'GERENCIA', 'PLANTA');
    setLabeledField(tInfo, 'SUPERVISOR', rec.supervisor || '');
    setLabeledField(tInfo, 'FECHA', fecha);
    setLabeledField(tInfo, 'HORA', rec.horaInicio ? `${rec.horaInicio} - ${rec.horaTermino || ''}` : '');
    setLabeledField(tInfo, 'OPERACION', rec.operacion || ('Turno ' + (rec.turno || 'A')));
    setLabeledField(tInfo, 'TAREA', rec.tarea || '');
    // NOMBRE PROCEDIMIENTO / FECHA DEL PROCEDIMIENTO share row structure; handle by scanning
    for (const row of children(tInfo, W, 'tr')) {
      const cells = children(row, W, 'tc');
      for (let i = 0; i < cells.length; i++) {
        const t = norm(getText(cells[i]));
        if (t === 'nombre procedimiento' && cells[i + 1]) setCellText(cells[i + 1], rec.procedimiento || (rec.esART ? 'ART' : ''));
        if (t === 'fecha del procedimiento' && cells[i + 1]) setCellText(cells[i + 1], rec.fechaProcedimiento || fecha);
        if (t === 'nombre observado' && cells[i + 1]) setCellText(cells[i + 1], rec.observado || '');
        if (t === 'cargo' && cells[i + 1]) setCellText(cells[i + 1], rec.cargoObservado || '');
      }
    }

    // Tabla 1: pasos. Mantener filas 0-1 (encabezados). Combinar datos en 3 filas del mismo tamaño total.
    const rows = children(tSteps, W, 'tr');
    // data rows are index 2..12 (11 rows) total height 4774 twips
    const dataRows = rows.slice(2);
    const totalH = dataRows.reduce((s, r) => {
      const trPr = child(r, W, 'trPr'); const h = trPr && child(trPr, W, 'trHeight');
      return s + (h ? Number(h.getAttribute('w:val') || 0) : 0);
    }, 0) || 4774;
    const base = Math.floor(totalH / 3);
    const heights = [base, base, totalH - base * 2];

    // Build 3 rows using row 2 as template
    const template = dataRows[0];
    const newRows = [];
    for (let i = 0; i < 3; i++) {
      const src = dataRows[i] || template;
      const row = src.cloneNode(true);
      // clear vMerge markers so each is independent
      for (const tc of children(row, W, 'tc')) {
        const tcPr = child(tc, W, 'tcPr');
        const vm = tcPr && child(tcPr, W, 'vMerge');
        if (vm) tcPr.removeChild(vm);
      }
      setRowHeight(row, heights[i]);
      const cells = children(row, W, 'tc'); // 6 cells: N°, Paso, Desviacion, Por que, Reforzamiento, Fecha
      const item = (rec.pasos || [])[i];
      if (item) {
        setCellText(cells[0], String(i + 1));
        setCellText(cells[1], item.pasoTitulo || '');
        if (item.desviacion) {
          // Desviación: riesgo del paso · ¿Por qué?: control que no se cumple
          const riesgo = item.riesgoNombre || 'Desviación';
          const ctrl = item.controlNombre ? `No se cumple: ${item.controlNombre}` : (item.porque || '');
          setCellText(cells[2], riesgo);
          setCellText(cells[3], ctrl || 'No cumple control requerido.');
          setCellText(cells[4], 'Se corrige de forma inmediata y se reinstruye en el momento');
        } else {
          setCellText(cells[2], 'Sin desviación');
          setCellText(cells[3], 'Trabajador cumple con los controles requeridos para ese paso.');
          setCellText(cells[4], 'Se felicita a trabador por cumplimiento');
        }
        setCellText(cells[5], fecha);
      } else {
        cells.forEach(c => clearTextKeepSize(c));
      }
      newRows.push(row);
    }

    // Replace data rows (2..end) with 3 new rows
    for (const r of dataRows) tSteps.removeChild(r);
    // append new rows after row 1
    const anchor = rows[1]; // subheader
    let ref = anchor.nextSibling;
    for (const nr of newRows) {
      if (ref) tSteps.insertBefore(nr, ref); else tSteps.appendChild(nr);
    }

    // Tabla 2: conclusiones
    const items = (rec.pasos || []).filter(Boolean);
    const concl = composeConclusion(items);
    // row 0 headers, row 1 values, row 2 empty, row 3 signatures
    const r2 = children(tRes, W, 'tr');
    if (r2[1]) {
      const c = children(r2[1], W, 'tc');
      if (c[0]) setCellText(c[0], concl.felicitado);
      if (c[1]) setCellText(c[1], concl.instruir);
      if (c[2]) setCellText(c[2], rec.seguimiento || 'No particularmente');
    }
    if (r2[3]) {
      const c = children(r2[3], W, 'tc');
      // keep labels but add names above signature line
      if (c[0]) setCellLines(c[0], [rec.observado || '', '', 'Nombre y Firma del Observado']);
      if (c[1]) setCellLines(c[1], [rec.supervisor || '', '', 'Nombre y Firma del Supervisor']);
    }

    const serializer = new XMLSerializer();
    let outXml = serializer.serializeToString(doc);
    if (!outXml.startsWith('<?xml')) outXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + outXml;
    zip.file('word/document.xml', outXml);
    const blob = await zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    const name = `VCO_PLANTA_${fmtDate(rec.fecha).replace(/-/g, '-')}_${String(rec.horaInicio || '0000').replace(':', '')}.docx`;
    return { blob, name };
  }

  return { generate };
})();
