// Genera el DOCX rellenable a partir de assets/plantilla-vcc.docx (sin servidor, 100% offline).
window.VCCDocx = (() => {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
  const NIVEL = ['MAYOR', 'ALTO', 'MEDIO', 'BAJO', 'LEVE'];
  const AREAS = ['SALUD', 'SEGURIDAD', 'AMBIENTE', 'PROPIEDAD', 'LEGAL'];

  function el(doc, ns, name, attrs) {
    const e = doc.createElementNS(ns, name);
    if (attrs) Object.keys(attrs).forEach(k => e.setAttribute(k, attrs[k]));
    return e;
  }
  function child(node, ns, name) { return node.getElementsByTagNameNS(ns, name)[0] || null; }
  function direct(node, ns, name) {
    return Array.from(node.childNodes).filter(n => n.nodeType === 1 && n.namespaceURI === ns && n.localName === name);
  }
  function leafSdts(node) {
    return Array.from(node.getElementsByTagNameNS(W, 'sdt')).filter(s => !s.getElementsByTagNameNS(W, 'sdt').length);
  }
  function isOrange(run) {
    const c = child(run, W, 'rPr');
    if (!c) return false;
    const col = child(c, W, 'color');
    if (!col) return false;
    const val = col.getAttribute('w:val') || col.getAttributeNS(W, 'val') || '';
    return /E36C0A/i.test(val);
  }
  // Vacía el texto de un párrafo o celda conservando párrafos, estilos y altura original
  function clearTextKeepSize(node) {
    const list = node.localName === 'p' ? [node] : direct(node, W, 'p');
    for (const p of list) {
      const pPr = child(p, W, 'pPr');
      const firstRun = direct(p, W, 'r').find(r => child(r, W, 't'));
      const rPr = firstRun && child(firstRun, W, 'rPr');
      if (rPr && pPr) {
        const old = child(pPr, W, 'rPr');
        if (old) pPr.removeChild(old);
        pPr.appendChild(rPr.cloneNode(true));
      }
      Array.from(p.getElementsByTagNameNS(W, 't')).forEach(t => { t.textContent = ''; });
      leafSdts(p).forEach(s => {
        const pr = child(s, W, 'sdtPr');
        const ph = pr && child(pr, W, 'showingPlcHdr');
        if (ph) pr.removeChild(ph);
      });
    }
  }

  function setSdt(sdt, value) {
    if (!sdt) return;
    const pr = child(sdt, W, 'sdtPr');
    if (pr) {
      const ph = child(pr, W, 'showingPlcHdr');
      if (ph) pr.removeChild(ph);
    }
    const content = child(sdt, W, 'sdtContent');
    if (!content) return;
    const ts = content.getElementsByTagNameNS(W, 't');
    value = String(value == null ? '' : value);
    if (!ts.length) {
      const r = el(sdt.ownerDocument, W, 'r');
      const rPrSrc = pr ? child(pr, W, 'rPr') : null;
      if (rPrSrc) r.appendChild(rPrSrc.cloneNode(true));
      const t = el(sdt.ownerDocument, W, 't', { 'xml:space': 'preserve' });
      t.textContent = value;
      r.appendChild(t);
      content.appendChild(r);
    } else {
      ts[0].textContent = value;
      ts[0].setAttribute('xml:space', 'preserve');
      for (let i = 1; i < ts.length; i++) ts[i].textContent = '';
    }
  }
  function fmtDate(iso) {
    if (!iso) return '';
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
    return m ? `${m[3]}-${m[2]}-${m[1]}` : iso;
  }
  function fillFechaLine(doc, p, sdts, rec) {
    setSdt(sdts[0], rec.horaInicio || '');
    // Primer tab naranja después de "Fecha:" → fecha
    const runs = direct(p, W, 'r');
    const tabRun = runs.find(r => isOrange(r) && child(r, W, 'tab'));
    if (tabRun) {
      const tab = child(tabRun, W, 'tab');
      const t = el(doc, W, 't', { 'xml:space': 'preserve' });
      t.textContent = ' ' + fmtDate(rec.fecha) + '  ';
      tabRun.replaceChild(t, tab);
    }
    // Último texto naranja después de "Hora Termino:" → hora término (sin borrar los ":" ni espacios)
    const kids = Array.from(p.childNodes);
    let after = false;
    const orangeAfter = [];
    for (const node of kids) {
      if (node.nodeType !== 1 || node.namespaceURI !== W) continue;
      if (node.localName === 'r' && node.textContent.includes('Hora Termino')) { after = true; continue; }
      if (after && node.localName === 'r' && isOrange(node)) {
        const t = child(node, W, 't');
        if (t) orangeAfter.push(t);
      }
    }
    if (orangeAfter.length) {
      const t = orangeAfter[orangeAfter.length - 1];
      t.textContent = ' ' + (rec.horaTermino || '') + ' ';
      t.setAttribute('xml:space', 'preserve');
    }
  }
  function fillTextboxes(doc, rec) {
    const tbs = Array.from(doc.getElementsByTagNameNS(W, 'txbxContent'));
    for (const tb of tbs) {
      const ps = direct(tb, W, 'p');
      let partIndex = 0;
      for (const p of ps) {
        const text = p.textContent.replace(/\s+/g, ' ').trim();
        const sdts = leafSdts(p);
        if (/Fecha/.test(text)) fillFechaLine(doc, p, sdts, rec);
        else if (/Gerencia/.test(text)) { setSdt(sdts[0], 'PLANTA'); setSdt(sdts[1], 'MyG'); }
        else if (/[ÁA]rea Inspeccionada/.test(text)) setSdt(sdts[0], rec.area || '');
        else if (/Equipo/.test(text)) setSdt(sdts[0], rec.equipo || '');
        else if (/DESTACABLE/.test(text)) { /* recuadro intacto (no se edita desde la app) */ }
        else if (/^PARTICIPANTES/.test(text)) { /* título */ }
        else if (/^Nombre/.test(text)) {
          const part = (rec.participantes || [])[partIndex++];
          const nombre = String((part && part.nombre) || '').trim();
          if (nombre) {
            // Nombre sin "- cargo"; el cargo va en su propio recuadro (resuelto desde la planilla)
            setSdt(sdts[0], nombre);
            setSdt(sdts[1], String((part && part.cargo) || '').trim());
          }
          else {
            // Línea vacía: quitar "Nombre:" y "Cargo:" sin borrar el párrafo ni achicar el cuadro
            clearTextKeepSize(p);
          }
        }
      }
    }
  }
  function setCellText(tc, text) {
    const ps = direct(tc, W, 'p');
    if (!ps.length) return;
    const first = ps[0];
    for (let i = 1; i < ps.length; i++) tc.removeChild(ps[i]);
    const lines = String(text == null ? '' : text).split('\n');
    const templates = [first];
    for (let i = 1; i < lines.length; i++) {
      const clone = first.cloneNode(true);
      tc.appendChild(clone);
      templates.push(clone);
    }
    templates.forEach((p, idx) => {
      const runs = direct(p, W, 'r');
      let firstRun = runs.find(r => child(r, W, 't'));
      if (!firstRun) {
        firstRun = el(p.ownerDocument, W, 'r');
        const pPr = child(p, W, 'pPr');
        const rPrSrc = pPr ? child(pPr, W, 'rPr') : null;
        if (rPrSrc) firstRun.appendChild(rPrSrc.cloneNode(true));
        const t = el(p.ownerDocument, W, 't', { 'xml:space': 'preserve' });
        firstRun.appendChild(t);
        p.appendChild(firstRun);
      }
      const t = child(firstRun, W, 't');
      t.textContent = lines[idx] || '';
      t.setAttribute('xml:space', 'preserve');
      runs.forEach(r => { if (r !== firstRun) p.removeChild(r); });
    });
  }
  // Estilo de celdas de texto ingresado: centrado vertical, alineado a la izquierda, Calibri 11 negro
  function styleEntryCell(tc) {
    if (!tc) return;
    const doc = tc.ownerDocument;
    const tcPr = child(tc, W, 'tcPr');
    if (tcPr) {
      const old = child(tcPr, W, 'vAlign');
      if (old) tcPr.removeChild(old);
      const va = el(doc, W, 'vAlign', { 'w:val': 'center' });
      const before = direct(tcPr, W, 'hideMark')[0] || direct(tcPr, W, 'headers')[0];
      if (before) tcPr.insertBefore(va, before); else tcPr.appendChild(va);
    }
    const setRunProps = (rPr) => {
      Array.from(rPr.childNodes).forEach(n => rPr.removeChild(n));
      rPr.appendChild(el(doc, W, 'rFonts', { 'w:ascii': 'Calibri', 'w:hAnsi': 'Calibri', 'w:cs': 'Calibri', 'w:eastAsia': 'Calibri' }));
      rPr.appendChild(el(doc, W, 'b', { 'w:val': '0' }));
      rPr.appendChild(el(doc, W, 'bCs', { 'w:val': '0' }));
      rPr.appendChild(el(doc, W, 'color', { 'w:val': '000000' }));
      rPr.appendChild(el(doc, W, 'spacing', { 'w:val': '0' }));
      rPr.appendChild(el(doc, W, 'sz', { 'w:val': '22' }));
      rPr.appendChild(el(doc, W, 'szCs', { 'w:val': '22' }));
    };
    for (const p of direct(tc, W, 'p')) {
      let pPr = child(p, W, 'pPr');
      if (!pPr) { pPr = el(doc, W, 'pPr'); p.insertBefore(pPr, p.firstChild); }
      Array.from(pPr.childNodes).forEach(n => pPr.removeChild(n));
      pPr.appendChild(el(doc, W, 'spacing', { 'w:before': '0', 'w:after': '0', 'w:line': '240', 'w:lineRule': 'auto' }));
      pPr.appendChild(el(doc, W, 'ind', { 'w:left': '0', 'w:right': '0', 'w:firstLine': '0' }));
      pPr.appendChild(el(doc, W, 'jc', { 'w:val': 'left' }));
      const pRPr = el(doc, W, 'rPr');
      setRunProps(pRPr);
      pPr.appendChild(pRPr);
      for (const r of direct(p, W, 'r')) {
        let rPr = child(r, W, 'rPr');
        if (!rPr) { rPr = el(doc, W, 'rPr'); r.insertBefore(rPr, r.firstChild); }
        setRunProps(rPr);
      }
    }
  }
  function setOptionCell(tc, options, selected) {
    const chosen = (selected || []).filter(v => options.includes(v));
    // Mostrar solo las opciones escogidas (sin las no marcadas)
    setCellText(tc, chosen.join('\n'));
  }
  function nextRid(relsDoc) {
    const root = relsDoc.documentElement;
    const items = Array.from(root.getElementsByTagNameNS(REL, 'Relationship'));
    let max = 0;
    items.forEach(it => {
      const m = /^rId(\d+)$/.exec(it.getAttribute('Id') || '');
      if (m) max = Math.max(max, Number(m[1]));
    });
    return 'rId' + (max + 1);
  }
  function blobBase64(blob) {
    return new Promise((resolve, reject) => {
      const fr = new FileReader();
      fr.onload = () => resolve(String(fr.result).split(',')[1]);
      fr.onerror = () => reject(fr.error);
      fr.readAsDataURL(blob);
    });
  }
  async function imageSize(blob) {
    try {
      const bmp = await createImageBitmap(blob);
      const s = { w: bmp.width, h: bmp.height };
      bmp.close();
      return s;
    } catch (e) { return { w: 1200, h: 900 }; }
  }
  function makeDrawing(doc, rId, cx, cy, docPrId) {
    const run = el(doc, W, 'r');
    const drawing = el(doc, W, 'w:drawing');
    const inline = el(doc, WP, 'wp:inline', { distT: '0', distB: '0', distL: '0', distR: '0' });
    inline.appendChild(el(doc, WP, 'wp:extent', { cx: String(cx), cy: String(cy) }));
    inline.appendChild(el(doc, WP, 'wp:effectExtent', { l: '0', t: '0', r: '0', b: '0' }));
    inline.appendChild(el(doc, WP, 'wp:docPr', { id: String(docPrId), name: 'Foto VCC', descr: 'Registro fotográfico' }));
    inline.appendChild(el(doc, WP, 'wp:cNvGraphicFramePr'));
    const graphic = el(doc, A, 'a:graphic');
    const gData = el(doc, A, 'a:graphicData', { uri: PIC });
    const pic = el(doc, PIC, 'pic:pic');
    pic.appendChild(el(doc, PIC, 'pic:nvPicPr'));
    const nvPicPr = pic.firstChild;
    nvPicPr.appendChild(el(doc, PIC, 'pic:cNvPr', { id: String(docPrId), name: 'Foto VCC' }));
    nvPicPr.appendChild(el(doc, PIC, 'pic:cNvPicPr'));
    const blipFill = el(doc, PIC, 'pic:blipFill');
    blipFill.appendChild(el(doc, A, 'a:blip', { 'r:embed': rId }));
    const stretch = el(doc, A, 'a:stretch');
    stretch.appendChild(el(doc, A, 'a:fillRect'));
    blipFill.appendChild(stretch);
    pic.appendChild(blipFill);
    const spPr = el(doc, PIC, 'pic:spPr');
    const xfrm = el(doc, A, 'a:xfrm');
    xfrm.appendChild(el(doc, A, 'a:off', { x: '0', y: '0' }));
    xfrm.appendChild(el(doc, A, 'a:ext', { cx: String(cx), cy: String(cy) }));
    spPr.appendChild(xfrm);
    const geom = el(doc, A, 'a:prstGeom', { prst: 'rect' });
    geom.appendChild(el(doc, A, 'a:avLst'));
    spPr.appendChild(geom);
    pic.appendChild(spPr);
    gData.appendChild(pic);
    graphic.appendChild(gData);
    inline.appendChild(graphic);
    drawing.appendChild(inline);
    run.appendChild(drawing);
    return run;
  }
  async function setCellPhoto(tc, blob, ctx) {
    const p = direct(tc, W, 'p')[0];
    if (!p) return;
    direct(tc, W, 'p').slice(1).forEach(x => tc.removeChild(x));
    direct(p, W, 'r').forEach(r => p.removeChild(r));
    if (!blob) return;
    const b64 = await blobBase64(blob);
    const fileName = `vcc_${ctx.photoIndex++}.jpg`;
    ctx.zip.file('word/media/' + fileName, b64, { base64: true });
    const rId = nextRid(ctx.rels);
    const rel = el(ctx.rels, REL, 'Relationship', {
      Id: rId,
      Type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
      Target: 'media/' + fileName
    });
    ctx.rels.documentElement.appendChild(rel);
    const size = await imageSize(blob);
    const maxCx = 1300000; // ~1,42 pulgadas (cabe en la columna)
    const maxCy = 700000;  // ~0,77 pulgadas (cabe en el alto original de la fila, sin agrandar cuadros)
    const scale = Math.min(maxCx / size.w, maxCy / size.h);
    const cx = Math.round(size.w * scale), cy = Math.round(size.h * scale);
    p.appendChild(makeDrawing(ctx.doc, rId, cx, cy, ctx.photoIndex + 100));
  }
  function ensureJpegContentType(doc) {
    const root = doc.documentElement;
    const exists = Array.from(root.getElementsByTagNameNS(CT, 'Default'))
      .some(e => (e.getAttribute('Extension') || '').toLowerCase() === 'jpg');
    if (!exists) root.appendChild(el(doc, CT, 'Default', { Extension: 'jpg', ContentType: 'image/jpeg' }));
  }
  function isFilled(h) {
    return ['condicion', 'medida', 'nivel', 'responsable'].some(k => String(h[k] || '').trim()) ||
      (h.areas && h.areas.some(a => a !== 'SEGURIDAD')) || h.fotoAntes || h.fotoDespues;
  }

  function base64ToArrayBuffer(b64) {
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return bytes.buffer;
  }
  async function loadTemplate() {
    // En el archivo único offline la plantilla viene incrustada ( sin fetch / file:// )
    if (window.VCC_TEMPLATE_B64) return base64ToArrayBuffer(window.VCC_TEMPLATE_B64);
    const resp = await fetch('assets/plantilla-vcc.docx', { cache: 'no-cache' });
    if (!resp.ok) throw new Error('No se pudo cargar la plantilla VCC');
    return resp.arrayBuffer();
  }

  async function generate(rec) {
    const zip = await JSZip.loadAsync(await loadTemplate());
    const doc = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
    doc.documentElement.setAttribute('xmlns:a', A);
    doc.documentElement.setAttribute('xmlns:pic', PIC);
    const rels = new DOMParser().parseFromString(await zip.file('word/_rels/document.xml.rels').async('string'), 'application/xml');
    const ct = new DOMParser().parseFromString(await zip.file('[Content_Types].xml').async('string'), 'application/xml');

    fillTextboxes(doc, rec);

    // Observaciones adicionales: dejar en blanco sin modificar el tamaño ni estructura del recuadro
    const body = child(doc, W, 'body');
    const ps = direct(body, W, 'p');
    const obsP = ps.find(p => /Observaciones Adicionales/i.test(p.textContent));
    let next = obsP ? obsP.nextSibling : null;
    while (next && next.nodeType === 1 && next.localName !== 'tbl') next = next.nextSibling;
    if (next && next.localName === 'tbl') {
      const tc = direct(next, W, 'tr')[0] && direct(direct(next, W, 'tr')[0], W, 'tc')[0];
      if (tc) clearTextKeepSize(tc);
    }

    // Tabla de hallazgos: conservar siempre las 3 líneas de la plantilla (mismo alto y formato),
    // rellenando solo las filas con hallazgos ingresados en la app.
    const tbl = direct(body, W, 'tbl')[0];
    const rows = direct(tbl, W, 'tr');
    const filled = (rec.hallazgos || []).filter(isFilled);
    const ctx = { doc, zip, rels, photoIndex: 1 };
    for (let i = 0; i < filled.length && i + 1 < rows.length; i++) {
      const h = filled[i];
      const cells = direct(rows[i + 1], W, 'tc');
      setCellText(cells[0], h.condicion || '');
      styleEntryCell(cells[0]);
      if (h.fotoAntes) await setCellPhoto(cells[1], h.fotoAntes, ctx);
      else clearTextKeepSize(cells[1]); // sin foto: celda en blanco, sin "ENVIAR FOTO"
      setOptionCell(cells[2], NIVEL, h.nivel ? [h.nivel] : []);
      setOptionCell(cells[3], AREAS, h.areas || []);
      setCellText(cells[4], h.medida || '');
      styleEntryCell(cells[4]);
      setCellText(cells[5], h.responsable || '');
      styleEntryCell(cells[5]);
      setCellText(cells[6], fmtDate(rec.fecha)); // fecha de creación del VCC
      styleEntryCell(cells[6]);
      if (h.fotoDespues) await setCellPhoto(cells[7], h.fotoDespues, ctx);
      else clearTextKeepSize(cells[7]);
    }
    // Resto de líneas: contenido en blanco, conservando altos y estructura de la tabla
    for (let i = filled.length + 1; i < rows.length; i++) {
      direct(rows[i], W, 'tc').forEach(clearTextKeepSize);
    }

    ensureJpegContentType(ct);
    zip.file('word/document.xml', new XMLSerializer().serializeToString(doc));
    zip.file('word/_rels/document.xml.rels', new XMLSerializer().serializeToString(rels));
    zip.file('[Content_Types].xml', new XMLSerializer().serializeToString(ct));

    return zip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    });
  }

  return { generate, fmtDate };
})();
