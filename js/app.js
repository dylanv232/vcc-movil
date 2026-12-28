(() => {
  const DB = window.VCCDB;
  const P = window.VCCPersonal;
  const DOCX = window.VCCDocx;
  const VCO = window.VCODocx;
  const CAT = window.VCOCatalogs;
  const NIVEL = ['MAYOR', 'ALTO', 'MEDIO', 'BAJO', 'LEVE'];
  const AREAS = ['SALUD', 'SEGURIDAD', 'AMBIENTE', 'PROPIEDAD', 'LEGAL'];

  const $ = (s, root = document) => root.querySelector(s);
  const $$ = (s, root = document) => Array.from(root.querySelectorAll(s));
  const esc = (v) => String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const uid = () => 'vcc_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7);

  let rec = null;
  let saveTimer = null;
  let photoUrls = [];
  let hierarchyOrder = new Map();

  // ---- VCO ----
  let vcoRec = null;
  let vcoSaveTimer = null;
  let vcoArt = [];
  let vcoActs = [];
  let vcoProcs = [];
  const CARGOS_INDIRECTOS = ['supervisor','supervisora','jefe terreno','jefe de terreno','adm. contrato','líder prevención','lider prevencion','prevencionista','asesor en prevencion'];
  const isIndirecto = (cargo) => CARGOS_INDIRECTOS.includes(String(cargo||'').trim().toLowerCase());
  function blankVcoPaso() { return { pasoId:'', pasoTitulo:'', desviacion:false, riesgoId:'', riesgoNombre:'', controlId:'', controlNombre:'', porque:'' }; }
  function blankVco() {
    const inicio = startHour();
    return { id:'vco_'+Date.now()+'_'+Math.random().toString(36).slice(2,7), fecha:todayISO(), horaInicio:inicio, horaTermino:plus15(inicio), turno:'A', operacion:'Turno A', supervisor:'', supervisorCargo:'', tarea:'', procedimiento:'ART', esART:true, fechaProcedimiento:todayISO(), observado:'', cargoObservado:'', pasos:[blankVcoPaso(),blankVcoPaso(),blankVcoPaso()], seguimiento:'No particularmente', updatedAt:Date.now() };
  }
  function vcoLabel(p){ return displayPart(p); }
  function peopleForTurno(turno){ return null; } // filled async via P.suggested

  function todayISO() {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  }
  function nowHM() {
    const d = new Date();
    return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
  }
  // Hora de inicio: entre 08:00 y 18:00; fuera de ese rango → 15:00
  function startHour() {
    const hm = nowHM();
    return (hm >= '08:00' && hm <= '18:00') ? hm : '15:00';
  }
  // Hora término = inicio + 15 minutos (no se solicita al usuario)
  function plus15(hm) {
    if (!/^\d{2}:\d{2}$/.test(hm || '')) return '';
    let [h, m] = hm.split(':').map(Number);
    m += 15;
    if (m >= 60) { m -= 60; h = (h + 1) % 24; }
    return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}`;
  }
  function blankRec() {
    const inicio = startHour();
    return {
      id: uid(),
      fecha: todayISO(),
      horaInicio: inicio,
      horaTermino: plus15(inicio),
      area: '',
      equipo: '',
      turno: 'A',
      participantes: [{ nombre: '', cargo: '' }],
      hallazgos: [blankHallazgo(), blankHallazgo()],
      updatedAt: Date.now()
    };
  }
  function blankHallazgo() {
    return { condicion: '', fotoAntes: null, nivel: '', areas: ['SEGURIDAD'], medida: '', responsable: '', fotoDespues: null };
  }
  function displayPart(p) {
    const nombre = String((p && p.nombre) || '').trim();
    const cargo = String((p && p.cargo) || '').trim();
    return cargo ? `${nombre} - ${cargo}` : nombre;
  }
  async function refreshHierarchy() {
    const people = await P.all();
    hierarchyOrder = new Map(people.map((p, idx) => [p.nombre.trim().toLowerCase(), idx]));
    return people;
  }
  function sortedParticipants() {
    return rec.participantes
      .map((p, idx) => ({ p, idx }))
      .filter(({ p }) => p.nombre.trim())
      .sort((a, b) => { const ra = hierarchyOrder.get(a.p.nombre.trim().toLowerCase()); const rb = hierarchyOrder.get(b.p.nombre.trim().toLowerCase()); return (ra == null ? 9999 : ra) - (rb == null ? 9999 : rb) || a.idx - b.idx; })
      .map(x => x.p);
  }

  // ---------- UI helpers ----------
  function toast(msg, ms = 3200) {
    const t = $('#toast');
    t.textContent = msg;
    t.classList.remove('hidden');
    clearTimeout(toast._t);
    toast._t = setTimeout(() => t.classList.add('hidden'), ms);
  }
  function modal(title, bodyHtml, actions) {
    $('#modalTitle').textContent = title;
    $('#modalBody').innerHTML = bodyHtml;
    const box = $('#modalActions');
    box.innerHTML = '';
    (actions || [{ label: 'Cerrar', cls: 'btn-primary' }]).forEach(a => {
      const b = document.createElement('button');
      b.className = 'btn ' + (a.cls || 'btn-outline');
      b.textContent = a.label;
      b.onclick = () => { if (a.onClick) a.onClick(); else closeModal(); };
      box.appendChild(b);
    });
    $('#modal').classList.remove('hidden');
  }
  function closeModal() { $('#modal').classList.add('hidden'); }
  async function go(screen) {
    $$('.screen').forEach(s => s.classList.toggle('active', s.id === 'screen-' + screen));
    $$('.bottombar button').forEach(b => b.classList.toggle('active', b.dataset.nav === screen));
    window.scrollTo({ top: 0, behavior: 'instant' });
    if (screen === 'home') refreshHome();
    if (screen === 'saved') renderSaved();
    if (screen === 'personal') renderPersonal();
    if (screen === 'settings') renderSettings();
    if (screen === 'step1' || screen === 'step2') {
      if (rec) await Promise.all((rec.participantes || []).map(resolveCargo));
      await refreshHierarchy();
    }
    if (screen === 'step1') renderStep1();
    if (screen === 'step2') renderStep2();
    if (screen === 'step3') renderStep3();
    if (screen === 'vco1') { await loadVcoCatalogs(); await renderVco1(); }
    if (screen === 'vco2') renderVco2();
    if (screen === 'vco3') renderVco3();
  }

  // ---------- Autoguardado ----------
  function scheduleSave() {
    if (!rec) return;
    rec.updatedAt = Date.now();
    clearTimeout(saveTimer);
    saveTimer = setTimeout(async () => {
      try { await DB.put('registros', rec); } catch (e) { console.error(e); toast('No se pudo guardar el borrador'); }
    }, 400);
  }
  async function saveNow() {
    if (!rec) return;
    clearTimeout(saveTimer);
    rec.updatedAt = Date.now();
    await DB.put('registros', rec);
  }

  // ---------- Fotos ----------
  async function compressImage(file) {
    let bitmap;
    try { bitmap = await createImageBitmap(file); }
    catch (e) { return file; }
    const max = 1600;
    const scale = Math.min(max / bitmap.width, max / bitmap.height, 1);
    const w = Math.max(1, Math.round(bitmap.width * scale));
    const h = Math.max(1, Math.round(bitmap.height * scale));
    const canvas = document.createElement('canvas');
    canvas.width = w; canvas.height = h;
    canvas.getContext('2d').drawImage(bitmap, 0, 0, w, h);
    if (bitmap.close) bitmap.close();
    const blob = await new Promise((res, rej) => canvas.toBlob(b => b ? res(b) : rej(new Error('Error al comprimir foto')), 'image/jpeg', 0.82));
    return blob;
  }
  function clearPhotoUrls() { photoUrls.forEach(u => URL.revokeObjectURL(u)); photoUrls = []; }
  function photoUrl(blob) {
    if (!blob) return null;
    const u = URL.createObjectURL(blob);
    photoUrls.push(u);
    return u;
  }

  // ---------- Inicio ----------
  async function refreshHome() {
    const all = await DB.all('registros');
    const drafts = all.filter(r => !r.docxBlob).sort((a, b) => b.updatedAt - a.updatedAt);
    const ready = all.filter(r => r.docxBlob);
    const banner = $('#draftBanner');
    if (drafts.length) {
      banner.classList.remove('hidden');
      const d = drafts[0];
      $('#draftInfo').textContent = `${d.fecha || ''} · ${d.participantes.filter(p => p.nombre.trim()).length} participantes · actualizado ${new Date(d.updatedAt).toLocaleTimeString('es-CL', { hour: '2-digit', minute: '2-digit' })}`;
      $('#btnResume').onclick = () => { rec = d; rec.hallazgos = rec.hallazgos && rec.hallazgos.length ? rec.hallazgos : [blankHallazgo(), blankHallazgo()]; go('step1'); };
    } else banner.classList.add('hidden');

    const allV = await DB.all('vco_registros');
    const draftsV = allV.filter(r => !r.docxBlob).sort((a,b)=> (b.updatedAt||0)-(a.updatedAt||0));
    const readyV = allV.filter(r=>r.docxBlob);
    const bV = document.getElementById('draftBannerVCO');
    if (bV) {
      if (draftsV.length) {
        bV.classList.remove('hidden');
        const d = draftsV[0];
        document.getElementById('draftInfoVCO').textContent = `${d.fecha||''} · ${d.observado||'sin observado'} · actualizado ${new Date(d.updatedAt).toLocaleTimeString('es-CL',{hour:'2-digit',minute:'2-digit'})}`;
        document.getElementById('btnResumeVCO').onclick = () => openVcoRecord(d);
      } else bV.classList.add('hidden');
    }
    $('#savedCount').textContent = `${ready.length + readyV.length} documento${(ready.length+readyV.length) === 1 ? '' : 's'}`;
    const people = await refreshHierarchy();
    $('#personalCount').textContent = `${people.length} persona${people.length === 1 ? '' : 's'}`;
  }

  // ---------- Paso 1: datos y participantes ----------
  function renderStep1() {
    if (!rec) rec = blankRec();
    $('#fFecha').value = rec.fecha || '';
    $('#vHoraInicio').textContent = `${rec.horaInicio} – ${rec.horaTermino} hrs`;
    $('#fArea').value = rec.area || '';
    $('#fEquipo').value = rec.equipo || '';
    $$('#turnoSeg .seg-btn').forEach(b => b.classList.toggle('active', b.dataset.turno === (rec.turno || 'A')));
    renderParticipantes();
  }
  async function renderParticipantes() {
    const list = $('#participantesList');
    const suggested = (await P.suggested(rec.turno || 'A')).map(P.label);
    await Promise.all((rec.participantes || []).map(resolveCargo));
    list.innerHTML = rec.participantes.map((p, i) => {
      const current = String(displayPart(p) || '').trim();
      const opts = ['<option value="">Seleccione...</option>']
        .concat(suggested.map(s => `<option value="${esc(s)}" ${s === current ? 'selected' : ''}>${esc(s)}</option>`));
      if (current && !suggested.includes(current)) {
        opts.push(`<option value="${esc(current)}" selected>${esc(current)}</option>`);
      }
      return `
      <div class="part-row" data-i="${i}">
        <div class="row-head"><strong>Participante ${i + 1}</strong>${rec.participantes.length > 1 ? `<button type="button" class="btn btn-danger" data-del-part="${i}">Quitar</button>` : ''}</div>
        <label>Nombre - Cargo
          <select data-part="nombre" data-i="${i}">${opts.join('')}</select>
        </label>
      </div>`;
    }).join('');
    if (!suggested.length) {
      const hint = document.createElement('small');
      hint.className = 'hint';
      hint.textContent = 'Aun no hay planilla cargada. Actualice la planilla en Personal.';
      list.appendChild(hint);
    }
  }
  // Acepta "Nombre" o "Nombre - Cargo" y resuelve el cargo desde la planilla
  async function resolveCargo(part) {
    const raw = String(part.nombre || '').trim();
    if (!raw) { part.cargo = ''; return false; }
    const people = await P.all();
    const lower = raw.toLowerCase();
    const hit = people.find(p => P.label(p).toLowerCase() === lower) ||
      people.find(p => p.nombre.trim().toLowerCase() === lower) ||
      people.find(p => p.nombre.trim().toLowerCase() === raw.split(/\s+-\s+/)[0].trim().toLowerCase());
    if (hit) {
      part.nombre = hit.nombre.trim();
      part.cargo = hit.cargo || '';
      return true;
    }
    const m = /^(.*?)\s+-\s+(.*)$/.exec(raw);
    part.nombre = m ? m[1].trim() : raw;
    part.cargo = '';
    return false;
  }
  function onPartChange(e) {
    const i = Number(e.target.dataset.i);
    if (e.target.dataset.part !== 'nombre' || !rec.participantes[i]) return;
    rec.participantes[i].nombre = e.target.value;
    resolveCargo(rec.participantes[i]).then(() => {
      if (e.type === 'change') e.target.value = displayPart(rec.participantes[i]);
      scheduleSave();
      renderStep3IfActive();
    });
    scheduleSave();
  }

  // ---------- Paso 2: hallazgos ----------
  function renderStep2() {
    if (!rec) rec = blankRec();
    const nombres = new Set(rec.participantes.filter(p => p.nombre.trim()).map(p => p.nombre.trim()));
    rec.hallazgos.forEach(h => { if (h.responsable && !nombres.has(h.responsable)) h.responsable = ''; });
    const parts = sortedParticipants();
    clearPhotoUrls();
    const list = $('#hallazgosList');
    list.innerHTML = rec.hallazgos.map((h, i) => `
      <div class="hallazgo-card" data-h="${i}">
        <div class="row-head"><h3>Hallazgo ${i + 1}</h3></div>
        <label>Condición de Peligro <span class="req">*</span>
          <textarea data-hfield="condicion" data-i="${i}" rows="2" placeholder="Describa la condición encontrada">${esc(h.condicion)}</textarea>
        </label>
        <div class="photo-area">
          <strong style="font-size:15px">Foto ANTES</strong>
          ${h.fotoAntes ? `<img class="photo-preview" src="${photoUrl(h.fotoAntes)}" alt="Foto antes">` : ''}
          <div class="photo-actions">
            <button type="button" class="btn btn-outline" data-photo="antes" data-mode="camera" data-i="${i}">📷 Tomar foto</button>
            <button type="button" class="btn btn-outline" data-photo="antes" data-mode="gallery" data-i="${i}">🖼 Galería</button>
          </div>
          ${h.fotoAntes ? `<button type="button" class="btn btn-danger" data-del-photo="antes" data-i="${i}" style="margin-top:8px">Quitar foto</button>` : ''}
        </div>
        <label>Nivel de Impacto
          <div class="chips">${NIVEL.map(o => `<button type="button" class="chip-opt ${h.nivel === o ? 'sel' : ''}" data-nivel="${o}" data-i="${i}">${o}</button>`).join('')}</div>
        </label>
        <label>Área de Impacto
          <div class="chips">${AREAS.map(o => `<button type="button" class="chip-opt ${(h.areas || []).includes(o) ? 'sel' : ''}" data-area="${o}" data-i="${i}">${o}</button>`).join('')}</div>
        </label>
        <label>Medida Recomendada <span class="req">*</span>
          <textarea data-hfield="medida" data-i="${i}" rows="2" placeholder="Qué se debe hacer">${esc(h.medida)}</textarea>
        </label>
        <label>Responsable
          <select data-hfield="responsable" data-i="${i}">
            <option value="">Seleccione...</option>
            ${parts.map(p => `<option value="${esc(p.nombre.trim())}" ${h.responsable === p.nombre.trim() ? 'selected' : ''}>${esc(displayPart(p))}</option>`).join('')}
          </select>
          ${parts.length ? '' : '<small class="hint">Primero agregue un participante en el paso 1.</small>'}
        </label>
        <div class="photo-area">
          <strong style="font-size:15px">Foto DESPUÉS</strong>
          ${h.fotoDespues ? `<img class="photo-preview" src="${photoUrl(h.fotoDespues)}" alt="Foto después">` : ''}
          <div class="photo-actions">
            <button type="button" class="btn btn-outline" data-photo="despues" data-mode="camera" data-i="${i}">📷 Tomar foto</button>
            <button type="button" class="btn btn-outline" data-photo="despues" data-mode="gallery" data-i="${i}">🖼 Galería</button>
          </div>
          ${h.fotoDespues ? `<button type="button" class="btn btn-danger" data-del-photo="despues" data-i="${i}" style="margin-top:8px">Quitar foto</button>` : ''}
        </div>
      </div>`).join('');
  }
  function onHallazgoInput(e) {
    const f = e.target.dataset.hfield;
    const i = Number(e.target.dataset.i);
    if (!f || !rec.hallazgos[i]) return;
    rec.hallazgos[i][f] = e.target.value;
    scheduleSave();
  }
  async function handlePhotoPick(input) {
    const i = Number(input.dataset.i);
    const slot = input.dataset.photo;
    const file = input.files && input.files[0];
    if (!file || !rec.hallazgos[i]) return;
    try {
      const blob = await compressImage(file);
      rec.hallazgos[i][slot === 'antes' ? 'fotoAntes' : 'fotoDespues'] = blob;
      await saveNow();
      renderStep2();
      toast('Foto agregada');
    } catch (err) { console.error(err); toast('No se pudo cargar la foto'); }
    input.value = '';
  }

  // ---------- Paso 3: resumen ----------
  function renderStep3() {
    const parts = rec.participantes.filter(p => p.nombre.trim());
    const filled = rec.hallazgos.filter(h => h.condicion.trim() || h.medida.trim() || h.fotoAntes || h.fotoDespues);
    $('#resumen').innerHTML = `
      <div><strong>Fecha:</strong> ${esc(DOCX.fmtDate(rec.fecha))} &nbsp; <strong>Hora:</strong> ${esc(rec.horaInicio)} – ${esc(rec.horaTermino)}</div>
      <div><strong>Turno:</strong> ${esc(rec.turno)}</div>
      <div><strong>Área:</strong> ${esc(rec.area || '—')}</div>
      <div><strong>Equipo:</strong> ${esc(rec.equipo || '—')}</div>
      <div><strong>Participantes:</strong> ${parts.length ? parts.map(p => esc(displayPart(p))).join(', ') : 'Ninguno'}</div>
      <div><strong>Hallazgos completos:</strong> ${filled.length}</div>`;
  }
  function renderStep3IfActive() { if ($('#screen-step3').classList.contains('active')) renderStep3(); }

  // ---------- Validación y envío ----------
  function validate() {
    const parts = rec.participantes.filter(p => p.nombre.trim());
    if (!parts.length) return 'Agregue al menos un participante en el paso 1.';
    if (!rec.fecha) return 'Seleccione la fecha en el paso 1.';
    const valid = rec.hallazgos.filter(h => h.condicion.trim() && h.medida.trim());
    if (!valid.length) return 'Complete Condición de Peligro y Medida Recomendada en al menos una fila.';
    const partial = rec.hallazgos.map((h, i) => ({ h, i })).filter(({ h }) =>
      !h.condicion.trim() && !h.medida.trim() &&
      (h.nivel || (h.areas && h.areas.some(a => a !== 'SEGURIDAD')) || h.fotoAntes || h.fotoDespues || h.responsable)
    );
    if (partial.length) {
      return { warning: `Las filas ${partial.map(x => x.i + 1).join(', ')} están incompletas y no se incluirán en el documento.` };
    }
    return null;
  }
  function fileName() {
    return `VCC_PLANTA_${(rec.fecha || todayISO())}_${(rec.horaInicio || nowHM()).replace(':', '')}.docx`;
  }
  function triggerDownload(blob, name) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }
  async function doEnviar() {
    rec.horaTermino = plus15(rec.horaInicio);
    await refreshHierarchy();
    await Promise.all((rec.participantes || []).map(resolveCargo));
    const err = validate();
    if (err && typeof err === 'string') { toast(err, 5000); return; }
    const proceed = async () => {
      const btn = $('#btnEnviar');
      btn.disabled = true; btn.textContent = 'Generando documento...';
      try {
        await saveNow();
        const blob = await DOCX.generate(rec);
        rec.docxBlob = blob;
        rec.docxName = fileName();
        rec.generatedAt = Date.now();
        await DB.put('registros', rec);
        btn.disabled = false;
        btn.innerHTML = '<span class="ico">➤</span> Enviar';
        documentoListoModal(blob, rec.docxName);
      } catch (e) {
        console.error(e);
        btn.disabled = false;
        btn.innerHTML = '<span class="ico">➤</span> Enviar';
        toast('No se pudo generar el documento: ' + e.message, 6000);
      }
    };
    if (err && err.warning) {
      modal('Revisar filas incompletas', `<p>${esc(err.warning)}</p><p>¿Desea continuar igual?</p>`, [
        { label: 'Sí, generar documento', cls: 'btn-primary', onClick: () => { closeModal(); proceed(); } },
        { label: 'Volver a revisar', cls: 'btn-ghost' }
      ]);
    } else await proceed();
  }
  function documentoListoModal(blob, name) {
    modal('Documento listo', `
      <p>Se generó <strong>${esc(name)}</strong> y quedó guardado en <strong>Guardados</strong>.</p>
      <p><strong>1.</strong> Toca <strong>Compartir archivo Word</strong>.<br>
      <strong>2.</strong> En el menú del celular elige <strong>WhatsApp</strong>.<br>
      <strong>3.</strong> Elige el contacto o grupo y toca <strong>Enviar</strong>.</p>
      <p class="hint">Para adjuntarlo manualmente: primero <strong>Guardar en Descargas</strong>, luego en WhatsApp toca 📎 → Documentos.</p>`, [
      { label: 'Compartir archivo Word', cls: 'btn-primary', onClick: () => { shareDocx(blob, name); } },
      { label: 'Guardar en Descargas', cls: 'btn-outline', onClick: () => { triggerDownload(blob, name); toast('Descargando Word en la carpeta Descargas', 4000); } },
      { label: 'Volver al inicio', cls: 'btn-ghost', onClick: () => { closeModal(); go('home'); } }
    ]);
  }
  async function shareDocx(blob, name) {
    const diag = [];
    // En el APK (Capacitor) compartir el archivo nativamente con WhatsApp
    const Cap = window.Capacitor;
    if (Cap && Cap.Plugins && Cap.Plugins.Share && Cap.Plugins.Filesystem) {
      try {
        const b64 = await new Promise((res, rej) => {
          const fr = new FileReader();
          fr.onload = () => res(String(fr.result).split(',')[1]);
          fr.onerror = () => rej(fr.error);
          fr.readAsDataURL(blob);
        });
        const saved = await Cap.Plugins.Filesystem.writeFile({ path: name, data: b64, directory: 'CACHE' });
        await Cap.Plugins.Share.share({ title: 'VCC · Verificación Controles Críticos', files: [saved.uri] });
        return;
      } catch (e) {
        if (e && /cancel/i.test(String(e.message || ''))) return;
        diag.push('Capacitor error: ' + (e && e.message ? e.message : String(e)));
      }
    }
    // Compartir SOLO el archivo (sin title/text, porque WhatsApp puede enviar solo el texto).
    // No bloquear por canShare=false: en Android a veces canShare da falso negativo y share funciona.
    const fileDocx = new File([blob], name, { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
    const fileOctet = new File([blob], name, { type: 'application/octet-stream' });
    diag.push('secureContext=' + window.isSecureContext + ' | share=' + (typeof navigator.share) + ' | canShare=' + (typeof navigator.canShare));
    try {
      const pp = document.permissionsPolicy || document.featurePolicy;
      diag.push('web-share policy=' + (pp ? String(pp.allowsFeature('web-share')) : 'n/a'));
    } catch (e) { diag.push('web-share policy error=' + (e && e.name ? e.name : '')); }
    diag.push('focus=' + document.hasFocus() + ' | userActivation=' + (navigator.userActivation ? navigator.userActivation.isActive : 'n/a') + ' | standalone=' + window.matchMedia('(display-mode: standalone)').matches);
    diag.push('ua=' + navigator.userAgent);
    if (!navigator.share) {
      diag.push('navigator.share no existe en este navegador (abre desde Chrome o el icono instalado).');
      fallbackWhatsApp(blob, name, diag.join('\n'));
      return;
    }
    try { diag.push('canShare(docx)=' + (navigator.canShare ? String(navigator.canShare({ files: [fileDocx] })) : 'n/a')); } catch (e) { diag.push('canShare(docx) lanzo: ' + (e && e.name ? e.name : '') + ' ' + (e && e.message ? e.message : '')); }
    try { diag.push('canShare(octet)=' + (navigator.canShare ? String(navigator.canShare({ files: [fileOctet] })) : 'n/a')); } catch (e) { diag.push('canShare(octet) lanzo: ' + (e && e.name ? e.name : '') + ' ' + (e && e.message ? e.message : '')); }

    // Intento 1: llamado directo y sincrono desde el clic del boton (gesto vigente), MIME oficial .docx
    try {
      await navigator.share({ files: [fileDocx] });
      return;
    } catch (e) {
      const nm = e && e.name ? e.name : 'Error';
      const ms = e && e.message ? e.message : String(e);
      diag.push('Intento 1 (docx): ' + nm + ' - ' + ms);
      if (nm === 'AbortError') return; // el usuario cerro el menu de compartir
      // Permission denied consume el gesto del usuario: reintentar no puede abrir el menu.
      // Solo reintentar con octet-stream cuando el fallo fue de tipo/MIME.
      if (nm !== 'NotAllowedError' && nm !== 'SecurityError') {
        try {
          await navigator.share({ files: [fileOctet] });
          return;
        } catch (e2) {
          const nm2 = e2 && e2.name ? e2.name : 'Error';
          const ms2 = e2 && e2.message ? e2.message : String(e2);
          diag.push('Intento 2 (octet): ' + nm2 + ' - ' + ms2);
          if (nm2 === 'AbortError') return;
        }
      }
    }
    fallbackWhatsApp(blob, name, diag.join('\n'));
  }
  function openWhatsAppDirect() {
    // Abrir la app WhatsApp instalada en Android sin pasar por wa.me (pagina web)
    let leftForApp = false;
    const onLeave = () => { leftForApp = true; };
    window.addEventListener('pagehide', onLeave);
    document.addEventListener('visibilitychange', onLeave);
    const launch = (href) => {
      const a = document.createElement('a');
      a.href = href; a.style.display = 'none';
      document.body.appendChild(a);
      try { a.click(); } catch (e) {}
      a.remove();
    };
    launch('intent://send/#Intent;scheme=whatsapp;package=com.whatsapp;end');
    setTimeout(() => {
      window.removeEventListener('pagehide', onLeave);
      document.removeEventListener('visibilitychange', onLeave);
      if (!leftForApp && document.visibilityState === 'visible') launch('whatsapp://send');
    }, 1500);
  }
  function copyDiagText(txt) {
    const ta = document.getElementById('diagShareBox');
    const value = ta ? ta.value : txt;
    const done = () => toast('Diagnóstico copiado. Pégalo en el chat.', 4500);
    const legacy = () => {
      try {
        const aux = document.createElement('textarea');
        aux.value = value; aux.style.position = 'fixed'; aux.style.left = '-9999px';
        document.body.appendChild(aux); aux.focus(); aux.select();
        const ok = document.execCommand('copy');
        aux.remove();
        if (ok) { done(); return; }
      } catch (e) {}
      toast('Abre «Detalle técnico» y mantén presionado el texto para copiarlo.', 5000);
    };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(value).then(done).catch(legacy);
    else legacy();
  }
  function fallbackWhatsApp(blob, name, diagText) {
    const info = diagText || '';
    modal('Enviar el Word en WhatsApp', `
      <p>Tu navegador bloqueó el menú automático de compartir. El archivo <strong>${esc(name)}</strong> se descarga para adjuntarlo desde WhatsApp:</p>
      <p><strong>1.</strong> Toca abajo <strong>Guardar Word en Descargas</strong>.<br>
      <strong>2.</strong> Toca <strong>Abrir WhatsApp</strong> (abre la app, sin texto) y entra a tu contacto o grupo.<br>
      <strong>3.</strong> Toca el clip 📎 → <strong>Documentos</strong> → elige <strong>${esc(name)}</strong> (sale el primero arriba) → <strong>Enviar</strong>.</p>
      <details style="margin-top:8px"><summary style="font-size:13px;color:#555;cursor:pointer"><strong>Detalle técnico (tocar para ver)</strong></summary>
        <textarea id="diagShareBox" readonly style="width:100%;height:130px;font-size:11px;margin-top:6px;padding:6px;border:1px solid #ccc;border-radius:6px;box-sizing:border-box">${esc(info)}</textarea>
      </details>`, [
      { label: '1. Guardar Word en Descargas', cls: 'btn-primary', onClick: () => { triggerDownload(blob, name); toast('Descargando Word en la carpeta Descargas', 4000); } },
      { label: '2. Abrir WhatsApp', cls: 'btn-outline', onClick: () => { openWhatsAppDirect(); } },
      { label: 'Reintentar compartir archivo', cls: 'btn-outline', onClick: () => { shareDocx(blob, name); } },
      { label: 'Copiar diagnóstico', cls: 'btn-outline', onClick: () => { copyDiagText(info); } },
      { label: 'Cerrar', cls: 'btn-ghost' }
    ]);
  }

  // ---------- Guardados ----------
  async function renderSaved() {
    const allVcc = (await DB.all('registros')).map(r=>({...r,_tipo:'VCC'}));
    const allVco = (await DB.all('vco_registros')).map(r=>({...r,_tipo:'VCO'}));
    const all = [...allVcc,...allVco].sort((a, b) => (b.updatedAt||0) - (a.updatedAt||0));
    const box = $('#savedList');
    if (!all.length) { box.innerHTML = '<div class="card"><p>Todavía no hay documentos guardados en este celular.</p></div>'; return; }
    box.innerHTML = all.map(r => {
      const tipo = r._tipo || 'VCC';
      const label = tipo === 'VCO' ? `VCO ${esc(DOCX.fmtDate(r.fecha))} ${esc(r.horaInicio||'')}` : `VCC ${esc(DOCX.fmtDate(r.fecha))} ${esc(r.horaInicio || '')}`;
      const sub = tipo === 'VCO' ? `${r.docxBlob ? 'Documento listo' : 'Borrador'} · ${esc(r.observado||'sin observado')}` : `${r.docxBlob ? 'Documento listo' : 'Borrador'} · ${(r.participantes || []).filter(p => p.nombre.trim()).length} participantes`;
      const openAttr = tipo==='VCO' ? 'data-vco-open' : 'data-saved-open';
      const dlAttr = tipo==='VCO' ? 'data-vco-dl' : 'data-saved-dl';
      const shAttr = tipo==='VCO' ? 'data-vco-share' : 'data-saved-share';
      const delAttr = tipo==='VCO' ? 'data-vco-del' : 'data-saved-del';
      return `<div class="list-item"><div><strong>${label}</strong><small>${sub}</small></div><div style="display:flex;flex-wrap:wrap;justify-content:flex-end;gap:6px;max-width:64%">
          ${r.docxBlob ? `<button class="btn btn-primary" ${shAttr}="${esc(r.id)}">Compartir</button><button class="btn btn-outline" style="width:auto;margin-top:0" ${dlAttr}="${esc(r.id)}">Descargar</button>` : `<button class="btn btn-outline" style="width:auto;margin-top:0" ${openAttr}="${esc(r.id)}">Abrir</button>`}
          <button class="btn btn-danger" ${delAttr}="${esc(r.id)}">Borrar</button></div></div>`;
    }).join('');
  }

  // ---------- Personal ----------
  async function renderPersonal() {
    const people = await refreshHierarchy();
    const q = ($('#personalSearch').value || '').trim().toLowerCase();
    const shown = q ? people.filter(p => (p.nombre + ' ' + p.cargo).toLowerCase().includes(q)) : people;
    $('#personalSearchBox').classList.toggle('hidden', people.length < 6);
    $('#personalList').innerHTML = shown.length
      ? shown.map(p => `<div class="list-item">
          <div><strong>${esc(P.label(p))}</strong></div>
          <div><span class="pill ${p.turno === 'Turno 4x3' ? 'pill-4x3' : p.turno === 'Turno A' ? 'pill-A' : p.turno === 'Turno B' ? 'pill-B' : ''}">${esc(p.turno || 'Sin turno')}</span>
          <button class="btn btn-danger" data-del-person="${esc(p.id)}">Quitar</button></div>
        </div>`).join('')
      : '<div class="card"><p>No hay personas en la planilla. Toque «Actualizar personal» para cargar el archivo del supervisor.</p></div>';
  }
  function addPersonModal() {
    modal('Agregar persona', `
      <label>Nombre<input type="text" id="npNombre" placeholder="Nombre completo" autocomplete="off"></label>
      <label>Cargo<input type="text" id="npCargo" placeholder="Ej.: Supervisor" autocomplete="off"></label>
      <label>Turno<select id="npTurno"><option value="">Sin turno</option><option value="Turno A">Turno A</option><option value="Turno B">Turno B</option><option value="Turno 4x3">Turno 4x3</option></select></label>
      <label>Nivel jerárquico<select id="npNivel"><option value="99">Al final de la lista</option>${[1,2,3,4,5,6,7,8,9].map(n => `<option value="${n}">Nivel ${n}</option>`).join('')}</select></label>`, [
      { label: 'Guardar', cls: 'btn-primary', onClick: async () => {
        try { await P.addManual({ nombre: $('#npNombre').value, cargo: $('#npCargo').value, turno: $('#npTurno').value, nivel: $('#npNivel').value }); closeModal(); renderPersonal(); toast('Persona agregada'); }
        catch (e) { toast(e.message); }
      } },
      { label: 'Cancelar', cls: 'btn-ghost' }
    ]);
  }

  // ---------- Ajustes / sincronización ----------
  async function renderSettings() {
    const url = await DB.cfg('api_url') || '';
    const tok = await DB.cfg('api_token') || '';
    $('#cfgUrl').value = url;
    $('#cfgToken').value = tok;
    const hasCfg = !!(url && tok);
    $('#btnSyncNow').classList.toggle('hidden', !hasCfg);
    $('#btnShowQr').classList.toggle('hidden', !hasCfg);
    const upd = await DB.cfg('personal_updated_at');
    $('#syncInfo').textContent = upd ? `Planilla actualizada: ${new Date(upd).toLocaleString('es-CL')}` : 'Planilla aún no actualizada.';
    const c = CAT && CAT.counts ? await CAT.counts() : null;
    const ci = document.getElementById('catalogInfo');
    if (ci) ci.textContent = c ? `En este celular: ${c.art} pasos ART (${c.artManual} manuales) · ${c.actividades} tareas pendientes · ${c.procedimientos} procedimientos.` : '';
    $('#qrBox').innerHTML = '';
  }
  function showQr() {
    const url = $('#cfgUrl').value.trim(), tok = $('#cfgToken').value.trim();
    if (!url || !tok) { toast('Guarde primero la dirección y la clave'); return; }
    const payload = JSON.stringify({ u: url, t: tok });
    const qr = qrcode(0, 'M');
    qr.addData(payload); qr.make();
    $('#qrBox').innerHTML = `<div class="card" style="background:#fff"><p class="hint">Muestre este código al trabajador para que lo escanee una sola vez en Ajustes.</p>${qr.createImgTag(5, 8)}</div>`;
  }

  // ---------- Eventos ----------


  // ==================== VCO ====================
  async function loadVcoCatalogs() {
    if (CAT && CAT.ensureReady) await CAT.ensureReady();
    vcoArt = CAT ? await CAT.artSteps() : [];
    vcoActs = CAT ? await CAT.actividadesPendientes() : [];
    vcoProcs = CAT ? await CAT.procedimientos() : [];
  }

  function scheduleVcoSave() {
    if (!vcoRec) return;
    clearTimeout(vcoSaveTimer);
    vcoSaveTimer = setTimeout(saveVcoNow, 450);
  }
  async function saveVcoNow() {
    if (!vcoRec) return;
    clearTimeout(vcoSaveTimer);
    vcoRec.updatedAt = Date.now();
    // keep derived fields consistent
    vcoRec.esART = (vcoRec.procedimiento === 'ART');
    if (vcoRec.esART) vcoRec.fechaProcedimiento = vcoRec.fecha; else {
      const p = vcoProcs.find(x => x.nombre === vcoRec.procedimiento);
      vcoRec.fechaProcedimiento = (p && p.fechaRespaldo) ? p.fechaRespaldo : vcoRec.fechaProcedimiento || vcoRec.fecha;
    }
    const plain = JSON.parse(JSON.stringify(vcoRec));
    if (vcoRec.docxBlob instanceof Blob) plain.docxBlob = vcoRec.docxBlob;
    await DB.put('vco_registros', plain);
  }

  function openVcoRecord(r) {
    vcoRec = { ...r, pasos: (r.pasos || []).map(p => ({ ...p })) };
    if (!vcoRec.pasos || !vcoRec.pasos.length) vcoRec.pasos = [blankVcoPaso(), blankVcoPaso(), blankVcoPaso()];
    while (vcoRec.pasos.length < 3) vcoRec.pasos.push(blankVcoPaso());
    go('vco1');
  }

  function vcoPeopleByTurno(turno) {
    return P.suggested(turno); // includes 4x3 in both, ordered by hierarchy
  }

  async function renderVco1() {
    if (!vcoRec) return;
    const people = await vcoPeopleByTurno(vcoRec.turno || 'A');
    $('#vcoFechaHora').textContent = `${DOCX.fmtDate(vcoRec.fecha)} · ${vcoRec.horaInicio || ''} - ${vcoRec.horaTermino || ''} hrs`;
    $$('#vcoTurnoSeg .seg-btn').forEach(b => b.classList.toggle('active', b.dataset.vcoTurno === vcoRec.turno));
    await renderVcoPeople(people);
    renderVcoTareas();
    renderVcoProcedimientos();
    $('#vcoCargoObs').value = vcoRec.cargoObservado || '';
    applyProcedimientoSelection(vcoRec.procedimiento || 'ART', false);
  }

  async function renderVcoPeople(people) {
    if (!people) people = await vcoPeopleByTurno(vcoRec.turno || 'A');
    const supSel = $('#vcoSupervisor');
    const obsSel = $('#vcoObservado');
    const sups = people.filter(p => isIndirecto(p.cargo));
    const supOpts = ['<option value="">Seleccione...</option>'].concat(
      sups.map(p => `<option value="${esc(p.nombre)}" data-cargo="${esc(p.cargo||'')}" ${p.nombre===vcoRec.supervisor?'selected':''}>${esc(displayPart(p))}</option>`)
    );
    // keep current if not in list
    if (vcoRec.supervisor && !sups.some(p=>p.nombre===vcoRec.supervisor)) {
      supOpts.push(`<option value="${esc(vcoRec.supervisor)}" data-cargo="${esc(vcoRec.supervisorCargo||'')}" selected>${esc(vcoRec.supervisor)}${vcoRec.supervisorCargo?' - '+esc(vcoRec.supervisorCargo):''}</option>`);
    }
    supSel.innerHTML = supOpts.join('');
    renderVcoObservados(people);
  }

  function renderVcoObservados(peoplePromise) {
    const run = async () => {
      const people = Array.isArray(peoplePromise) ? peoplePromise : await vcoPeopleByTurno(vcoRec.turno || 'A');
      const obsSel = $('#vcoObservado');
      const opts = ['<option value="">Seleccione...</option>'].concat(
        people.filter(p => p.nombre !== vcoRec.supervisor).map(p => `<option value="${esc(p.nombre)}" data-cargo="${esc(p.cargo||'')}" ${p.nombre===vcoRec.observado?'selected':''}>${esc(displayPart(p))}</option>`)
      );
      if (vcoRec.observado && vcoRec.observado !== vcoRec.supervisor && !people.some(p=>p.nombre===vcoRec.observado)) {
        opts.push(`<option value="${esc(vcoRec.observado)}" data-cargo="${esc(vcoRec.cargoObservado||'')}" selected>${esc(vcoRec.observado)}${vcoRec.cargoObservado?' - '+esc(vcoRec.cargoObservado):''}</option>`);
      }
      obsSel.innerHTML = opts.join('');
      $('#vcoCargoObs').value = vcoRec.cargoObservado || '';
    };
    run();
  }

  function renderVcoTareas() {
    const sel = $('#vcoTarea');
    const opts = ['<option value="">Seleccione...</option>'].concat(
      vcoActs.map(a => `<option value="${esc(a.name)}" ${a.name===vcoRec.tarea?'selected':''}>${esc(a.name)}</option>`)
    );
    if (vcoRec.tarea && !vcoActs.some(a=>a.name===vcoRec.tarea)) opts.push(`<option value="${esc(vcoRec.tarea)}" selected>${esc(vcoRec.tarea)}</option>`);
    sel.innerHTML = opts.join('');
  }

  function renderVcoProcedimientos() {
    const sel = $('#vcoProcedimiento');
    const opts = [`<option value="ART" ${vcoRec.procedimiento==='ART'?'selected':''}>ART</option>`]
      .concat(vcoProcs.map(p => `<option value="${esc(p.nombre)}" data-fecha="${esc(p.fechaRespaldo||'')}" ${p.nombre===vcoRec.procedimiento?'selected':''}>${esc(p.nombre)}</option>`));
    if (vcoRec.procedimiento && vcoRec.procedimiento !== 'ART' && !vcoProcs.some(p=>p.nombre===vcoRec.procedimiento)) {
      opts.push(`<option value="${esc(vcoRec.procedimiento)}" data-fecha="${esc(vcoRec.fechaProcedimiento||'')}" selected>${esc(vcoRec.procedimiento)}</option>`);
    }
    sel.innerHTML = opts.join('');
  }

  // Pasos ART disponibles para el procedimiento actualmente elegido
  function currentVcoSteps() {
    if (!CAT || !CAT.artStepsForProcedimiento) return vcoArt;
    return CAT.artStepsForProcedimiento(vcoRec ? vcoRec.procedimiento : 'ART', vcoArt, vcoProcs);
  }

  function applyProcedimientoSelection(value, doSchedule=true) {
    const prev = vcoRec.procedimiento || 'ART';
    vcoRec.procedimiento = value || 'ART';
    vcoRec.esART = vcoRec.procedimiento === 'ART';
    if (prev !== vcoRec.procedimiento) {
      // Al cambiar de procedimiento se limpian los pasos para no mezclar riesgos/controles de otro documento
      vcoRec.pasos = [blankVcoPaso(), blankVcoPaso(), blankVcoPaso()];
    }
    if (vcoRec.esART) {
      vcoRec.fechaProcedimiento = vcoRec.fecha;
      $('#vcoFechaProc').textContent = DOCX.fmtDate(vcoRec.fecha);
      $('#vcoFechaProcHint').textContent = 'ART: se usa la fecha de creación del VCO.';
    } else {
      const p = vcoProcs.find(x => x.nombre === vcoRec.procedimiento);
      const f = (p && p.fechaRespaldo) ? p.fechaRespaldo : (vcoRec.fechaProcedimiento || vcoRec.fecha);
      vcoRec.fechaProcedimiento = f;
      $('#vcoFechaProc').textContent = DOCX.fmtDate(f);
      $('#vcoFechaProcHint').textContent = 'Procedimiento: se usa la fecha de respaldo.';
    }
    if (doSchedule) scheduleVcoSave();
  }

  function validateVco1() {
    if (!vcoRec) return false;
    if (!vcoRec.supervisor) { toast('Seleccione el supervisor.'); return false; }
    if (!vcoRec.tarea) { toast('Seleccione la tarea.'); return false; }
    if (!vcoRec.procedimiento) { toast('Seleccione el procedimiento.'); return false; }
    if (!vcoRec.observado) { toast('Seleccione el nombre observado.'); return false; }
    if (vcoRec.observado === vcoRec.supervisor) { toast('El observado no puede ser el mismo supervisor.'); return false; }
    return true;
  }

  // ---- Paso 2 VCO ----
  function vcoPasoOptionsHtml(selectedId, idx) {
    const chosen = new Set(vcoRec.pasos.map((p,i)=> i!==idx ? p.pasoId : null).filter(Boolean));
    return ['<option value="">Seleccione paso...</option>'].concat(currentVcoSteps().map(s => {
      const dis = chosen.has(String(s.id)) ? 'disabled' : '';
      const sel = String(s.id)===String(selectedId) ? 'selected' : '';
      return `<option value="${esc(String(s.id))}" ${sel} ${dis}>${esc(s.title)}</option>`;
    })).join('');
  }

  function renderVco2() {
    if (!vcoRec) return;
    const box = $('#vcoPasosList');
    const steps = currentVcoSteps();
    const label = vcoRec.esART ? 'ART' : (vcoRec.procedimiento || 'procedimiento');
    const aviso = steps.length < 3
      ? `<div class="card" style="border-color:#e0a800;background:#fff8e1;"><strong>${esc(label)} con menos de 3 pasos</strong><p class="hint" style="margin:4px 0 0;">En MyG hay ${steps.length} paso${steps.length === 1 ? '' : 's'} registrado${steps.length === 1 ? '' : 's'} para ${esc(label)}. Para completar el VCO se necesitan 3 pasos distintos; agregue pasos en MyG y luego actualice los catálogos en Ajustes.</p></div>`
      : '';
    box.innerHTML = aviso + vcoRec.pasos.map((p, i) => renderVcoPasoCard(p, i)).join('');
  }

  function renderVcoPasoCard(p, i) {
    const steps = currentVcoSteps();
    const step = steps.find(s => String(s.id) === String(p.pasoId));
    const risks = step ? (step.risks || []) : [];
    const risk = risks.find(r => String(r.id) === String(p.riesgoId));
    const controls = risk ? (risk.controls || []) : [];
    const riskOpts = ['<option value="">Seleccione riesgo...</option>'].concat(risks.map(r => `<option value="${esc(String(r.id))}" ${String(r.id)===String(p.riesgoId)?'selected':''}>${esc(r.name)}</option>`)).join('');
    const ctrlOpts = ['<option value="">Seleccione control (¿qué no se cumple?)...</option>'].concat(controls.map(c => `<option value="${esc(String(c.id))}" ${String(c.id)===String(p.controlId)?'selected':''}>${esc(c.name)}</option>`)).join('');
    return `<div class="card hallazgo-card" data-vco-paso="${i}">
      <div class="hallazgo-head"><h3>Paso ${i+1}</h3><span class="chip-soft">${esc(vcoRec.esART ? 'ART' : (vcoRec.procedimiento || 'Procedimiento'))}</span></div>
      <label>Paso a verificar <span class="req">*</span>
        <select data-vcof="pasoId" data-i="${i}">${vcoPasoOptionsHtml(p.pasoId,i)}</select>
      </label>
      <label class="check-row" style="display:flex;gap:10px;align-items:center;margin:10px 0;font-weight:800;">
        <input type="checkbox" data-vcof="desviacion" data-i="${i}" ${p.desviacion?'checked':''} style="width:22px;height:22px;"> ¿Hubo desviación?
      </label>
      <div data-vco-dev="${i}" class="${p.desviacion?'':'hidden'}">
        <label>Riesgo del paso <span class="req">*</span>
          <select data-vcof="riesgoId" data-i="${i}" ${!p.pasoId?'disabled':''}>${riskOpts}</select>
        </label>
        <label>¿Qué no se cumple? (control) <span class="req">*</span>
          <select data-vcof="controlId" data-i="${i}" ${!p.riesgoId?'disabled':''}>${ctrlOpts}</select>
        </label>
        <div class="hint" style="margin:6px 0 8px;">Reforzamiento: "Se corrige de forma inmediata y se reinstruye en el momento" · Fecha: automática.</div>
      </div>
      <div data-vco-ok="${i}" class="${p.desviacion?'hidden':''}">
        <div class="hint" style="margin:6px 0 8px;">Sin desviación: "Trabajador cumple con los controles requeridos para ese paso." · Reforzamiento: "Se felicita a trabador por cumplimiento" · Fecha: automática.</div>
      </div>
    </div>`;
  }

  // delegated events for VCO pasos
  document.addEventListener('change', (e) => {
    const sel = e.target.closest('[data-vcof]'); if (!sel || !vcoRec) return;
    const i = Number(sel.dataset.i); const f = sel.dataset.vcof; if (!vcoRec.pasos[i]) return;
    if (f === 'pasoId') {
      vcoRec.pasos[i].pasoId = sel.value;
      const steps = currentVcoSteps();
      const step = steps.find(s => String(s.id) === String(sel.value));
      vcoRec.pasos[i].pasoTitulo = step ? step.title : '';
      vcoRec.pasos[i].riesgoId=''; vcoRec.pasos[i].riesgoNombre=''; vcoRec.pasos[i].controlId=''; vcoRec.pasos[i].controlNombre='';
      renderVco2();
    } else if (f === 'desviacion') {
      vcoRec.pasos[i].desviacion = !!sel.checked;
      if (!vcoRec.pasos[i].desviacion) { vcoRec.pasos[i].riesgoId=''; vcoRec.pasos[i].riesgoNombre=''; vcoRec.pasos[i].controlId=''; vcoRec.pasos[i].controlNombre=''; vcoRec.pasos[i].porque=''; }
      const card = sel.closest('[data-vco-paso]');
      const dev = card && card.querySelector('[data-vco-dev]');
      const ok = card && card.querySelector('[data-vco-ok]');
      if (dev) dev.classList.toggle('hidden', !vcoRec.pasos[i].desviacion);
      if (ok) ok.classList.toggle('hidden', vcoRec.pasos[i].desviacion);
      if (dev) {
        const rs = dev.querySelector('[data-vcof="riesgoId"]');
        const cs = dev.querySelector('[data-vcof="controlId"]');
        if (rs) rs.disabled = !vcoRec.pasos[i].pasoId;
        if (cs) cs.disabled = !vcoRec.pasos[i].riesgoId;
      }
    } else if (f === 'riesgoId') {
      vcoRec.pasos[i].riesgoId = sel.value;
      const step = currentVcoSteps().find(s => String(s.id) === String(vcoRec.pasos[i].pasoId));
      const risk = step && (step.risks||[]).find(r => String(r.id)===String(sel.value));
      vcoRec.pasos[i].riesgoNombre = risk ? risk.name : '';
      vcoRec.pasos[i].controlId=''; vcoRec.pasos[i].controlNombre='';
      renderVco2();
    } else if (f === 'controlId') {
      vcoRec.pasos[i].controlId = sel.value;
      const step = currentVcoSteps().find(s => String(s.id) === String(vcoRec.pasos[i].pasoId));
      const risk = step && (step.risks||[]).find(r => String(r.id)===String(vcoRec.pasos[i].riesgoId));
      const ctrl = risk && (risk.controls||[]).find(c => String(c.id)===String(sel.value));
      vcoRec.pasos[i].controlNombre = ctrl ? ctrl.name : '';
    }
    scheduleVcoSave();
  });

  function validateVco2() {
    if (!vcoRec) return false;
    const ids = vcoRec.pasos.map(p=>p.pasoId).filter(Boolean);
    if (ids.length < 3) { toast('Seleccione los 3 pasos a verificar.'); return false; }
    if (new Set(ids).size !== ids.length) { toast('Los 3 pasos no deben repetirse.'); return false; }
    for (let i=0;i<3;i++) {
      const p = vcoRec.pasos[i];
      if (!p.pasoId) { toast(`Seleccione el paso ${i+1}.`); return false; }
      if (p.desviacion) {
        if (!p.riesgoId) { toast(`Paso ${i+1}: seleccione el riesgo.`); return false; }
        if (!p.controlId) { toast(`Paso ${i+1}: seleccione el control (qué no se cumple).`); return false; }
      }
    }
    return true;
  }

  function renderVco3() {
    if (!vcoRec) return;
    $('#vcoSeguimiento').value = vcoRec.seguimiento || 'No particularmente';
    const concl = (window.VCODocx && VCODocx._concl) ? null : null;
    // compute conclusions for preview
    const items = vcoRec.pasos || [];
    const sin = items.map((it,i)=>({n:i+1,ok:!it.desviacion})).filter(x=>x.ok).map(x=>x.n);
    const con = items.map((it,i)=>({n:i+1,ok:!it.desviacion})).filter(x=>!x.ok).map(x=>x.n);
    const fmtNos = (arr)=> arr.length===1 ? `N° ${arr[0]}` : `N° ${arr.join(', ')}`;
    const felicitado = sin.length ? `Si, por el paso ${fmtNos(sin)}` : 'No en esta oportunidad';
    const instruir = con.length ? `Si, en el paso ${fmtNos(con)}` : 'No fue necesario';
    const pasosHtml = items.map((p,i)=>`<li><strong>Paso ${i+1}:</strong> ${esc(p.pasoTitulo||'—')} — ${p.desviacion?'<span style="color:#C0392B;font-weight:800">Con desviación</span>':'<span style="color:#1F6A3A;font-weight:800">Sin desviación</span>'}</li>`).join('');
    $('#vcoResumen').innerHTML = `
      <p><strong>Fecha/Hora:</strong> ${esc(DOCX.fmtDate(vcoRec.fecha))} ${esc(vcoRec.horaInicio||'')} - ${esc(vcoRec.horaTermino||'')}</p>
      <p><strong>Supervisor:</strong> ${esc(vcoRec.supervisor||'—')}</p>
      <p><strong>Operación:</strong> ${esc(vcoRec.operacion||('Turno '+(vcoRec.turno||'')))}</p>
      <p><strong>Tarea:</strong> ${esc(vcoRec.tarea||'—')}</p>
      <p><strong>Procedimiento:</strong> ${esc(vcoRec.procedimiento||'ART')} (${esc(DOCX.fmtDate(vcoRec.fechaProcedimiento||vcoRec.fecha))})</p>
      <p><strong>Observado:</strong> ${esc(vcoRec.observado||'—')} ${vcoRec.cargoObservado? '· '+esc(vcoRec.cargoObservado):''}</p>
      <p><strong>Pasos:</strong></p><ul style="margin:6px 0 8px 18px;">${pasosHtml}</ul>
      <p><strong>¿Ha felicitado al trabajador?</strong> ${esc(felicitado)}</p>
      <p><strong>¿Ha vuelto a instruir al trabajador?</strong> ${esc(instruir)}</p>
    `;
  }

  function vcoFilename(r) {
    const f = DOCX.fmtDate(r.fecha).replace(/-/g,'-');
    const h = String(r.horaInicio||'0000').replace(':','');
    return `VCO_PLANTA_${f}_${h}.docx`;
  }

  async function doVcoEnviar() {
    if (!vcoRec) return;
    if (!validateVco1()) { go('vco1'); return; }
    if (!validateVco2()) { go('vco2'); return; }
    vcoRec.operacion = 'Turno ' + (vcoRec.turno || 'A');
    vcoRec.seguimiento = $('#vcoSeguimiento').value || vcoRec.seguimiento || 'No particularmente';
    await saveVcoNow();
    const btn = $('#btnVcoEnviar');
    btn.disabled = true; btn.textContent = 'Generando...';
    try {
      const { blob, name } = await VCODocx.generate(vcoRec);
      vcoRec.docxBlob = blob;
      vcoRec.docxName = name || vcoFilename(vcoRec);
      vcoRec.updatedAt = Date.now();
      await DB.put('vco_registros', { ...vcoRec });
      documentoListoModal(blob, vcoRec.docxName);
      await refreshHome();
    } catch (err) {
      console.error(err);
      toast('No se pudo generar el VCO: ' + (err.message || err));
    } finally {
      btn.disabled = false; btn.innerHTML = '<span class="ico">➤</span> Enviar VCO';
    }
  }
  function bind() {
    $$('[data-nav]').forEach(b => b.addEventListener('click', () => go(b.dataset.nav)));
    const startNewVcc = async () => {
      await saveNow().catch(() => {});
      rec = blankRec();
      await saveNow(); // la hora de inicio queda guardada desde el primer momento
      go('step1');
    };
    const startNewVco = async () => { await saveVcoNow().catch(()=>{}); vcoRec = blankVco(); await saveVcoNow(); go('vco1'); };
    $('#btnNew').addEventListener('click', startNewVcc);
    $('#btnNavNew').addEventListener('click', startNewVcc);
    const bNewVco = document.getElementById('btnNewVCO'); if (bNewVco) bNewVco.addEventListener('click', startNewVco);
    const bNavVco = document.getElementById('btnNavNewVCO'); if (bNavVco) bNavVco.addEventListener('click', startNewVco);
    $('#btnGoSaved').onclick = () => go('saved');
    $('#btnGoPersonal').onclick = () => go('personal');
    $('#btnGoSettings').onclick = () => go('settings');

    ['fFecha', 'fArea', 'fEquipo'].forEach(id => {
      $('#' + id).addEventListener('input', e => {
        const map = { fFecha: 'fecha', fArea: 'area', fEquipo: 'equipo' };
        rec[map[id]] = e.target.value;
        scheduleSave();
      });
    });
    $('#turnoSeg').addEventListener('click', e => {
      const b = e.target.closest('[data-turno]');
      if (!b) return;
      rec.turno = b.dataset.turno;
      $$('#turnoSeg .seg-btn').forEach(x => x.classList.toggle('active', x === b));
      renderParticipantes();
      scheduleSave();
    });
    $('#participantesList').addEventListener('input', onPartChange);
    $('#participantesList').addEventListener('change', onPartChange);
    $('#participantesList').addEventListener('click', e => {
      const del = e.target.closest('[data-del-part]');
      if (del) {
        rec.participantes.splice(Number(del.dataset.delPart), 1);
        if (!rec.participantes.length) rec.participantes.push({ nombre: '', cargo: '' });
        renderParticipantes(); scheduleSave(); renderStep3IfActive();
      }
    });
    $('#btnAddParticipante').onclick = () => {
      if (rec.participantes.length >= 8) { toast('Máximo 8 participantes'); return; }
      rec.participantes.push({ nombre: '', cargo: '' });
      renderParticipantes(); scheduleSave();
    };

    // VCO bindings
    document.getElementById('vcoTurnoSeg').addEventListener('click', async (e) => {
      const b = e.target.closest('[data-vco-turno]'); if(!b||!vcoRec) return;
      vcoRec.turno = b.dataset.vcoTurno; $$('#vcoTurnoSeg .seg-btn').forEach(x=>x.classList.toggle('active', x===b));
      vcoRec.supervisor=''; vcoRec.supervisorCargo=''; vcoRec.observado=''; vcoRec.cargoObservado='';
      await renderVcoPeople(); scheduleVcoSave();
    });
    document.getElementById('vcoSupervisor').addEventListener('change', e => { if(!vcoRec) return; const opt=e.target.selectedOptions[0]; vcoRec.supervisor=opt?opt.value:''; vcoRec.supervisorCargo=opt?opt.dataset.cargo||'':''; renderVcoObservados(); scheduleVcoSave(); });
    document.getElementById('vcoTarea').addEventListener('change', e => { if(!vcoRec) return; vcoRec.tarea=e.target.value; scheduleVcoSave(); });
    document.getElementById('vcoProcedimiento').addEventListener('change', e => { if(!vcoRec) return; applyProcedimientoSelection(e.target.value); scheduleVcoSave(); });
    document.getElementById('vcoObservado').addEventListener('change', e => { if(!vcoRec) return; const opt=e.target.selectedOptions[0]; vcoRec.observado=opt?opt.value:''; vcoRec.cargoObservado=opt?opt.dataset.cargo||'':''; $('#vcoCargoObs').value=vcoRec.cargoObservado; scheduleVcoSave(); });
    document.getElementById('vcoSeguimiento').addEventListener('change', e => { if(!vcoRec) return; vcoRec.seguimiento=e.target.value; scheduleVcoSave(); });
    document.getElementById('btnVco1Next').addEventListener('click', () => { if(!validateVco1()) return; go('vco2'); });
    document.getElementById('btnVco2Next').addEventListener('click', () => { if(!validateVco2()) return; go('vco3'); });
    document.getElementById('btnVcoEnviar').addEventListener('click', doVcoEnviar);
    $$('[data-save-vco-draft]').forEach(b => b.addEventListener('click', async () => { try { await saveVcoNow(); toast('Borrador VCO guardado. Puede continuarlo después desde Inicio.', 4500); go('home'); } catch(e){ console.error(e); toast('No se pudo guardar el borrador'); } }));

    $('#btnStep1Next').onclick = () => {
      if (!rec.participantes.some(p => p.nombre.trim())) { toast('Agregue al menos un participante'); return; }
      go('step2');
    };

    $('#hallazgosList').addEventListener('input', onHallazgoInput);
    $('#hallazgosList').addEventListener('change', onHallazgoInput);
    $('#hallazgosList').addEventListener('click', e => {
      const i = Number(e.target.dataset.i);
      const h = rec.hallazgos[i];
      if (e.target.dataset.nivel && h) {
        h.nivel = e.target.dataset.nivel; renderStep2(); scheduleSave(); return;
      }
      if (e.target.dataset.area && h) {
        h.areas = h.areas || [];
        const a = e.target.dataset.area;
        h.areas = h.areas.includes(a) ? h.areas.filter(x => x !== a) : [...h.areas, a];
        renderStep2(); scheduleSave(); return;
      }
      const pick = e.target.closest('[data-photo]');
      if (pick && h) {
        const inp = document.createElement('input');
        inp.type = 'file';
        inp.accept = 'image/*';
        inp.dataset.i = String(i);
        inp.dataset.photo = pick.dataset.photo;
        if (pick.dataset.mode === 'camera') inp.setAttribute('capture', 'environment');
        inp.onchange = () => handlePhotoPick(inp);
        inp.click();
        return;
      }
      const delPh = e.target.closest('[data-del-photo]');
      if (delPh && h) {
        h[delPh.dataset.delPhoto === 'antes' ? 'fotoAntes' : 'fotoDespues'] = null;
        renderStep2(); saveNow(); return;
      }
    });
    $('#btnStep2Next').onclick = () => go('step3');
    $('#btnEnviar').onclick = doEnviar;
    $$('[data-save-draft]').forEach(b => b.addEventListener('click', async () => {
      try {
        await saveNow();
        toast('Borrador guardado. Puede continuarlo después desde Inicio.', 4500);
        go('home');
      } catch (e) { console.error(e); toast('No se pudo guardar el borrador'); }
    }));

    $('#savedList').addEventListener('click', async (e) => {
      const del = e.target.closest('[data-saved-del]'); const dl = e.target.closest('[data-saved-dl]'); const open = e.target.closest('[data-saved-open]');
      const vdel = e.target.closest('[data-vco-del]'); const vdl = e.target.closest('[data-vco-dl]'); const vopen = e.target.closest('[data-vco-open]');
      const sh = e.target.closest('[data-saved-share]'); const vsh = e.target.closest('[data-vco-share]');
      if (sh) { const r = await DB.get('registros', sh.dataset.savedShare); if (r && r.docxBlob) shareDocx(r.docxBlob, r.docxName || 'VCC.docx'); }
      else if (vsh) { const r = await DB.get('vco_registros', vsh.dataset.vcoShare); if (r && r.docxBlob) shareDocx(r.docxBlob, r.docxName || 'VCO.docx'); }
      else if (del) { const id = del.dataset.savedDel; modal('Borrar registro', '<p>¿Quiere borrar este VCC de este celular?</p>', [{ label: 'Cancelar', cls: 'btn-ghost' }, { label: 'Borrar', cls: 'btn-danger', onClick: async () => { await DB.del('registros', id); renderSaved(); refreshHome(); toast('Registro borrado'); } }]); }
      else if (dl) { const r = await DB.get('registros', dl.dataset.savedDl); if (r && r.docxBlob) triggerDownload(r.docxBlob, r.docxName || 'VCC.docx'); }
      else if (open) { const r = await DB.get('registros', open.dataset.savedOpen); if (r) { rec = r; rec.hallazgos = rec.hallazgos && rec.hallazgos.length ? rec.hallazgos : [blankHallazgo(), blankHallazgo()]; go('step1'); } }
      else if (vdel) { const id = vdel.dataset.vcoDel; modal('Borrar registro', '<p>¿Quiere borrar este VCO de este celular?</p>', [{ label: 'Cancelar', cls: 'btn-ghost' }, { label: 'Borrar', cls: 'btn-danger', onClick: async () => { await DB.del('vco_registros', id); renderSaved(); refreshHome(); toast('Registro borrado'); } }]); }
      else if (vdl) { const r = await DB.get('vco_registros', vdl.dataset.vcoDl); if (r && r.docxBlob) triggerDownload(r.docxBlob, r.docxName || 'VCO.docx'); }
      else if (vopen) { const r = await DB.get('vco_registros', vopen.dataset.vcoOpen); if (r) openVcoRecord(r); }
    });

    const btnRefreshCatalogs = document.getElementById('btnRefreshCatalogs');
    if (btnRefreshCatalogs) btnRefreshCatalogs.onclick = async () => {
      btnRefreshCatalogs.disabled = true;
      try {
        const c = await CAT.refreshSeeds();
        await loadVcoCatalogs();
        renderSettings();
        toast(`Catálogos actualizados: ${c.art_catalog || 0} pasos ART, ${c.actividades_catalog || 0} tareas, ${c.procedimientos_catalog || 0} procedimientos.`, 5000);
      } catch (e) { console.error(e); toast('No se pudieron actualizar los catálogos: ' + (e.message || e), 5000); }
      finally { btnRefreshCatalogs.disabled = false; }
    };

    const importPersonal = () => $('#filePersonal').click();
    $('#btnImportPersonal').onclick = importPersonal;
    $('#btnSettingsImport').onclick = importPersonal;
    $('#filePersonal').onchange = async e => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        const people = await P.parseFile(file);
        if (!people.length) throw new Error('El archivo no tiene nombres');
        const count = await P.savePeople(people);
        toast(`Planilla actualizada: ${count} personas`);
        renderPersonal(); refreshHome(); renderSettings();
      } catch (err) { console.error(err); toast('No se pudo leer el archivo: ' + err.message, 5000); }
      e.target.value = '';
    };
    $('#btnAddPerson').onclick = addPersonModal;
    $('#personalSearch').oninput = renderPersonal;
    $('#personalList').addEventListener('click', async e => {
      const d = e.target.closest('[data-del-person]');
      if (d) { await P.remove(d.dataset.delPerson); renderPersonal(); refreshHome(); }
    });

    $('#btnSaveCfg').onclick = async () => {
      const url = $('#cfgUrl').value.trim().replace(/\/+$/, '');
      const tok = $('#cfgToken').value.trim();
      if (!url || !tok) { toast('Complete la dirección y la clave'); return; }
      await DB.cfg('api_url', url);
      await DB.cfg('api_token', tok);
      renderSettings(); toast('Conexión guardada');
    };
    $('#btnTestCfg').onclick = async () => {
      try {
        const n = await P.sync($('#cfgUrl').value, $('#cfgToken').value);
        toast(`Conectado. ${n} personas actualizadas`);
        renderSettings(); renderPersonal(); refreshHome();
      } catch (e) { toast(e.message, 5000); }
    };
    $('#btnSyncNow').onclick = async () => {
      try {
        const n = await P.sync(await DB.cfg('api_url'), await DB.cfg('api_token'));
        toast(`Planilla actualizada: ${n} personas`);
        renderSettings(); renderPersonal(); refreshHome();
      } catch (e) { toast('Sin conexión. Se usó la planilla guardada', 5000); }
    };
    $('#btnShowQr').onclick = showQr;

    // Escaneo de QR de configuración (opcional) en Ajustes
    $('#cfgToken').addEventListener('change', () => {
      const val = $('#cfgToken').value.trim();
      if (val.startsWith('{') && val.includes('"u"')) {
        try {
          const obj = JSON.parse(val);
          if (obj.u && obj.t) { $('#cfgUrl').value = obj.u; $('#cfgToken').value = obj.t; toast('Datos de conexión leídos. Toque Guardar'); }
        } catch (e) { /* texto normal */ }
      }
    });

    // Estado de red
    const net = () => {
      const el = $('#netStatus');
      el.textContent = navigator.onLine ? 'Sin conexión requerida' : 'Sin internet';
      el.className = 'chip ' + (navigator.onLine ? 'chip-online' : 'chip-offline');
    };
    window.addEventListener('online', net);
    window.addEventListener('offline', net);
    net();
  }

  async function init() {
    bind();
    const secure = location.protocol === 'https:' ||
      (location.protocol === 'http:' && (location.hostname === 'localhost' || location.hostname === '127.0.0.1'));
    if ('serviceWorker' in navigator && secure) {
      navigator.serviceWorker.register('sw.js').catch(e => console.warn('SW:', e));
    }
    await refreshHome();
  }
  init();
})();
