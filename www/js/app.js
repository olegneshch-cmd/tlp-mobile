/* =====================================================================
   app.js — інтерфейс застосунку (замість main.py + вікон tkinter).
   • Навігація: #/ (меню), #/step/<id> (крок), #/docs (документи)
   • Дані зберігаються в localStorage ПРИ КОЖНОМУ ВВЕДЕННІ
     (аналог tlp_session.json) — нічого не надсилається в інтернет.
   ===================================================================== */
(function () {
  'use strict';
  const U = window.TLPUtil, SC = window.TLPSchema, R = window.TLPReport, D = window.TLPDocx;
  const KEY = 'tlp_session_v1';
  const $ = (sel, el) => (el || document).querySelector(sel);
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  // ---------- Стан (база даних сеансу) ----------
  function newState() { return { created: new Date().toISOString(), v: {}, saved: {} }; }
  function load() {
    try {
      const s = JSON.parse(localStorage.getItem(KEY));
      if (s && s.created && s.v && s.saved) return s;
    } catch (e) { /* пошкоджений запис — почнемо з нуля */ }
    return newState();
  }
  let S = load();
  let saveTimer = null;
  function persist(now) {
    clearTimeout(saveTimer);
    const write = () => { try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) { toast('⚠️ Не вдалося зберегти дані на пристрої'); } };
    if (now) write(); else saveTimer = setTimeout(write, 300);
  }

  const stepById = (id) => SC.STEPS.find((s) => s.id === id);
  function setVal(id, k, val) { (S.v[id] = S.v[id] || {})[k] = val; persist(); }
  const editedCount = (id) => Object.keys(S.v[id] || {}).length;

  // ---------- Повідомлення ----------
  let toastTimer = null;
  function toast(msg) {
    const t = $('#toast');
    t.textContent = msg; t.classList.add('show');
    clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove('show'), 2600);
  }

  // ---------- Верхня панель ----------
  function bar(title, back) {
    $('#bar-title').textContent = title;
    $('#btn-back').hidden = !back;
  }

  // =================================================================
  //                         ГОЛОВНЕ МЕНЮ
  // =================================================================
  function renderHome() {
    bar('TLP — інженерні війська', false);
    const done = SC.STEPS.filter((s) => S.saved[s.id]).length;
    const items = SC.STEPS.map((s) => {
      const st = S.saved[s.id] ? '<span class="badge ok">✓ збережено</span>'
        : editedCount(s.id) ? '<span class="badge draft">✎ чернетка</span>' : '<span class="badge">—</span>';
      return `<button class="step-btn c-${s.color}" data-go="${s.id}">
        <span class="step-num">${esc(s.num)}</span><span class="step-title">${esc(s.title)}</span>${st}</button>`;
    }).join('');
    $('#view').innerHTML = `
      <div class="card acad-box">
        <div class="acad-title">Національна академія сухопутних військ імені гетьмана Петра Сагайдачного</div>
        <div class="acad-dept">Інститут інженерних військ • Кафедра тактики інженерних військ</div>
        <div class="acad-authors">Розробники комплексу: О. Нещадін, Д. Окіпняк, В. Міщенко, Д. Данилов</div>
      </div>
      <details class="card academy">
        <summary>Програмний комплекс TLP командирів підрозділів інженерних військ</summary>
        <p>Національна академія сухопутних військ імені гетьмана Петра Сагайдачного</p>
        <p>Інститут інженерних військ · Кафедра тактики інженерних військ</p>
        <p>Розробники комплексу: О. Нещадін, Д. Окіпняк, В. Міщенко, Д. Данилов</p>
        <p>Мобільна версія: дані зберігаються лише на цьому пристрої, інтернет не потрібен.</p>
      </details>
      <div class="card">
        <b>Послідовне виконання процедури Troop Leading Procedures</b>
        <div class="hint">Збережено кроків: ${done} з ${SC.STEPS.length}. У TLP.docx потрапляють лише збережені кроки.</div>
        <div class="progress"><i style="width:${Math.round(done / SC.STEPS.length * 100)}%"></i></div>
      </div>
      <div class="steps">${items}</div>
      <div style="height:12px"></div>
      <button class="btn primary block" data-nav="#/docs">📄 Сформувати документи Word</button>`;
  }

  // =================================================================
  //                         ЕКРАН КРОКУ
  // =================================================================
  let currentStep = null;

  function fieldHTML(st, f, fi) {
    const id = st.id;
    if (f.type === 'info') {
      return `<details class="info"><summary>${esc(f.l)}</summary><pre>${esc(f.text)}</pre></details>`;
    }
    if (f.type === 'calc') {
      return `<div class="fld"><span class="fld-label">${esc(f.l)}</span><div class="calc" data-calc="${fi}"></div></div>`;
    }
    const edited = SC.isEdited(S, id, f.k);
    const cls = edited ? '' : 'sample';
    const val = SC.get(S, id, f.k);
    const fid = `f_${id.replace('.', '_')}_${f.k}`;
    if (f.type === 'list') {
      const items = val.map((x, i) => `<div class="item">
          <textarea class="${cls}" data-k="${f.k}" data-i="${i}" aria-label="${esc(f.l)} ${i + 1}" placeholder="${esc(f.itemHint || '')}">${esc(x)}</textarea>
          <button class="btn-x" data-del="${f.k}" data-i="${i}" aria-label="Видалити">✕</button></div>`).join('');
      return `<div class="fld" id="w_${fid}"><span class="fld-label">${esc(f.l)}</span>${items || '<div class="hint">Порожньо</div>'}
        <button class="btn-add" data-add="${f.k}">${esc(f.addLabel || '+ Додати')}</button></div>`;
    }
    if (f.type === 'table') {
      const rows = val.map((row, r) => `<div class="row-card"><div class="row-head"><span>Рядок ${r + 1}</span>
          <button class="btn-x" data-del="${f.k}" data-i="${r}" aria-label="Видалити рядок">✕</button></div>
          ${f.cols.map((c, ci) => {
            const v = row[ci] == null ? '' : row[ci];
            const input = c.area
              ? `<textarea class="${cls}" data-k="${f.k}" data-r="${r}" data-c="${ci}">${esc(v)}</textarea>`
              : `<input type="text" class="${cls}" data-k="${f.k}" data-r="${r}" data-c="${ci}" value="${esc(v)}"${c.type === 'dt' ? ' inputmode="numeric" placeholder="ГГ:ХХ ДД.ММ"' : ''}>`;
            return `<div class="cell"><label>${esc(c.l)}</label>${input}</div>`;
          }).join('')}</div>`).join('');
      return `<div class="fld" id="w_${fid}"><span class="fld-label">${esc(f.l)}</span>${rows || '<div class="hint">Порожньо</div>'}
        <button class="btn-add" data-add="${f.k}">${esc(f.addLabel || '+ Додати рядок')}</button></div>`;
    }
    const hint = f.hint ? ` <small>(${esc(f.hint)})</small>` : '';
    if (f.type === 'area') {
      return `<div class="fld"><label for="${fid}">${esc(f.l)}</label>
        <textarea id="${fid}" class="${cls}" data-k="${f.k}" rows="${f.rows || 3}">${esc(val)}</textarea></div>`;
    }
    const im = f.type === 'num' ? ' inputmode="decimal"' : f.type === 'dt' ? ' inputmode="numeric"' : '';
    return `<div class="fld"><label for="${fid}">${esc(f.l)}${hint}</label>
      <input type="text" id="${fid}" class="${cls}" data-k="${f.k}" value="${esc(val)}"${im} autocomplete="off"></div>`;
  }

  function renderStep(id) {
    const st = stepById(id);
    if (!st) { location.hash = '#/'; return; }
    currentStep = st;
    bar(`${st.num}`, true);
    let fi = 0;
    const calcs = [];
    const secs = st.sections.map((sec, si) => {
      const body = sec.fields.map((f) => { if (f.type === 'calc') calcs.push(f); return fieldHTML(st, f, f.type === 'calc' ? calcs.length - 1 : fi++); }).join('');
      return `<details class="sec"${si === 0 ? ' open' : ''}><summary>${esc(sec.title)}</summary><div class="sec-body">${body}</div></details>`;
    }).join('');
    $('#view').innerHTML = `
      <div class="card"><b>${esc(st.num)}: ${esc(st.title)}</b>
        <div class="hint"><b>Червоним</b> позначено зразок. Змініть під свою обстановку — текст стане чорним. Усе зберігається автоматично.</div>
        ${S.saved[id] ? '<span class="badge ok">✓ Крок збережено та увійде в TLP.docx</span>' : ''}
      </div>
      <div id="errors"></div>
      ${secs}
      <div class="actions">
        <button class="btn danger" id="btn-reset" aria-label="Скинути крок до зразка">↺</button>
        <button class="btn ok" id="btn-save">✓ Зберегти крок</button>
      </div>`;
    currentStep._calcs = calcs;
    updateCalcs();
    document.querySelectorAll('#view textarea').forEach(autoGrow);
    window.scrollTo(0, 0);
  }

  function updateCalcs() {
    if (!currentStep || !currentStep._calcs) return;
    document.querySelectorAll('[data-calc]').forEach((el) => {
      const f = currentStep._calcs[+el.dataset.calc];
      let r;
      try { r = f.calc(S); } catch (e) { r = { error: 'Помилка розрахунку' }; }
      el.textContent = r.error || r.text;
      el.className = 'calc' + (r.error ? ' err' : r.warn ? ' warn' : '');
    });
  }

  function autoGrow(t) { t.style.height = 'auto'; t.style.height = (t.scrollHeight + 2) + 'px'; }

  function rerenderField(k) {
    const st = currentStep;
    const f = SC.field(st.id, k);
    const wrap = document.getElementById(`w_f_${st.id.replace('.', '_')}_${k}`);
    if (!wrap) return renderStep(st.id);
    const tmp = document.createElement('div');
    tmp.innerHTML = fieldHTML(st, f, 0);
    wrap.replaceWith(tmp.firstElementChild);
    document.querySelectorAll(`[data-k="${k}"]`).forEach((el) => { if (el.tagName === 'TEXTAREA') autoGrow(el); });
  }

  function onInput(e) {
    const el = e.target;
    if (!currentStep || !el.dataset || !el.dataset.k) return;
    const id = currentStep.id, k = el.dataset.k, f = SC.field(id, k);
    if (f.type === 'list') {
      const arr = SC.get(S, id, k); arr[+el.dataset.i] = el.value; setVal(id, k, arr);
    } else if (f.type === 'table') {
      const arr = SC.get(S, id, k); const r = +el.dataset.r, c = +el.dataset.c;
      while (arr[r].length < f.cols.length) arr[r].push('');
      arr[r][c] = el.value; setVal(id, k, arr);
    } else {
      setVal(id, k, el.value);
    }
    document.querySelectorAll(`[data-k="${k}"]`).forEach((x) => x.classList.remove('sample'));
    if (el.tagName === 'TEXTAREA') autoGrow(el);
    updateCalcs();
  }

  function addItem(k) {
    const id = currentStep.id, f = SC.field(id, k);
    const arr = SC.get(S, id, k);
    arr.push(f.type === 'table' ? f.cols.map(() => '') : '');
    setVal(id, k, arr); rerenderField(k);
    const els = document.querySelectorAll(`[data-k="${k}"]`);
    if (els.length) { const last = f.type === 'table' ? document.querySelector(`[data-k="${k}"][data-r="${arr.length - 1}"][data-c="0"]`) : els[els.length - 1]; if (last) last.focus(); }
    updateCalcs();
  }

  function delItem(k, i) {
    const id = currentStep.id;
    const arr = SC.get(S, id, k);
    const row = arr[i];
    const hasText = Array.isArray(row) ? row.some((x) => String(x).trim()) : String(row || '').trim();
    if (hasText && !confirm('Видалити цей рядок?')) return;
    arr.splice(i, 1); setVal(id, k, arr); rerenderField(k); updateCalcs();
  }

  function saveStep() {
    const st = currentStep;
    persist(true);
    const errs = st.validate ? st.validate(S) : [];
    if (errs.length) {
      $('#errors').innerHTML = `<div class="errors"><b>Перевірте дані:</b><ul>${errs.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></div>`;
      $('#errors').scrollIntoView({ behavior: 'smooth' });
      return;
    }
    S.saved[st.id] = new Date().toISOString();
    persist(true);
    toast(`✓ ${st.num} збережено — увійде в TLP.docx`);
    location.hash = '#/';
  }

  function resetStep() {
    const st = currentStep;
    if (!confirm(`Скинути всі зміни ${st.num} до зразка?`)) return;
    delete S.v[st.id]; delete S.saved[st.id]; persist(true);
    renderStep(st.id); toast('Крок повернуто до зразка');
  }

  // =================================================================
  //                         ДОКУМЕНТИ
  // =================================================================
  function renderDocs() {
    bar('Документи', true);
    currentStep = null;
    const inc = SC.STEPS.map((s) => `<div class="inc"><span>${esc(s.num)}</span><span>${S.saved[s.id] ? '✅ увійде' : '— не збережено'}</span></div>`).join('');
    const any = SC.STEPS.some((s) => S.saved[s.id]);
    $('#view').innerHTML = `
      <div class="card"><b>Зведений бойовий документ</b>
        <div class="hint">Документ щоразу збирається заново з усіх збережених кроків (без дублікатів).</div>${inc}</div>
      <div class="stack">
        <button class="btn primary block" id="btn-tlp"${any ? '' : ' disabled'}>📄 TLP.docx — зведений документ</button>
        <button class="btn block" id="btn-timeline">🗓 TLP_Timeline_A3.docx — графік часу (А3)</button>
      </div>
      <div class="card" style="margin-top:12px"><b>Резервна копія</b>
        <div class="hint">Збережіть файл .json, щоб перенести план на інший телефон або відновити його.</div>
        <div class="stack">
          <button class="btn block" id="btn-backup">💾 Зберегти копію (.json)</button>
          <label class="btn block" for="file-restore">📂 Відновити з копії</label>
          <input type="file" id="file-restore" accept=".json,application/json" hidden>
          <button class="btn danger block" id="btn-new">🗑 Почати новий план</button>
        </div>
      </div>`;
  }

  function fileName(base, ext) {
    const d = new Date();
    return `${base}_${d.getFullYear()}${U.pad(d.getMonth() + 1)}${U.pad(d.getDate())}_${U.pad(d.getHours())}${U.pad(d.getMinutes())}.${ext}`;
  }

  function toBase64(bytes) {
    let s = '';
    for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(s);
  }

  async function deliver(name, bytes, mime) {
    const cap = window.Capacitor;
    if (cap && cap.isNativePlatform && cap.isNativePlatform()) {
      const { Filesystem, Share } = cap.Plugins || {};
      if (!Filesystem || !Share) throw new Error('Не встановлено плагіни @capacitor/filesystem та @capacitor/share');
      const res = await Filesystem.writeFile({ path: name, data: toBase64(bytes), directory: 'CACHE' });
      await Share.share({ title: name, files: [res.uri], dialogTitle: 'Зберегти або надіслати документ' });
      return;
    }
    const blob = new Blob([bytes], { type: mime });
    const file = typeof File === 'function' ? new File([blob], name, { type: mime }) : null;
    if (file && navigator.canShare && navigator.canShare({ files: [file] })) {
      try { await navigator.share({ files: [file], title: name }); return; }
      catch (e) { if (e && e.name === 'AbortError') return; }
    }
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  }

  const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

  async function exportTLP() {
    try {
      const bytes = D.buildDocx(R.buildReportBlocks(S), { author: R.author(S), title: 'TLP' });
      await deliver(fileName('TLP', 'docx'), bytes, DOCX_MIME);
      toast('📄 TLP.docx сформовано');
    } catch (e) { toast('⚠️ Помилка: ' + (e.message || e)); }
  }

  async function exportTimeline() {
    const errs = stepById('1').validate(S);
    if (errs.length) { toast('Спочатку виправте Крок 1: ' + errs[0]); return; }
    try {
      const blocks = R.buildTimelineBlocks(S);
      const bytes = D.buildDocx(blocks, { page: D.A3_LANDSCAPE, author: R.author(S), title: 'TLP Timeline' });
      await deliver(fileName('TLP_Timeline_A3', 'docx'), bytes, DOCX_MIME);
      toast('🗓 Таймлайн А3 сформовано');
    } catch (e) { toast('⚠️ Помилка: ' + (e.message || e)); }
  }

  async function backup() {
    try {
      const bytes = new TextEncoder().encode(JSON.stringify({ app: 'TLP', version: 1, state: S }, null, 1));
      await deliver(fileName('TLP_backup', 'json'), bytes, 'application/json');
    } catch (e) { toast('⚠️ Помилка: ' + (e.message || e)); }
  }

  function restore(file) {
    const r = new FileReader();
    r.onload = () => {
      try {
        const j = JSON.parse(r.result);
        const st = j && j.state;
        if (!st || !st.created || typeof st.v !== 'object' || typeof st.saved !== 'object') throw new Error('це не копія TLP');
        if (!confirm('Замінити поточний план даними з копії?')) return;
        S = st; persist(true); toast('✓ План відновлено'); location.hash = '#/';
      } catch (e) { toast('⚠️ Не вдалося відновити: ' + e.message); }
    };
    r.readAsText(file);
  }

  function newPlan() {
    if (!confirm('Видалити всі введені дані та почати новий план? Порада: спершу збережіть копію.')) return;
    S = newState(); persist(true); toast('Створено новий план'); location.hash = '#/';
  }

  // =================================================================
  //                         МАРШРУТИЗАЦІЯ ТА ПОДІЇ
  // =================================================================
  function route() {
    const h = location.hash || '#/';
    const m = h.match(/^#\/step\/(.+)$/);
    if (m) renderStep(decodeURIComponent(m[1]));
    else if (h === '#/docs') renderDocs();
    else { currentStep = null; renderHome(); }
    window.scrollTo(0, 0);
  }

  document.addEventListener('input', onInput);
  document.addEventListener('change', (e) => {
    if (e.target.id === 'file-restore' && e.target.files[0]) restore(e.target.files[0]);
  });
  document.addEventListener('click', (e) => {
    const t = e.target.closest('button, [data-nav]');
    if (!t) return;
    if (t.dataset.go) location.hash = '#/step/' + encodeURIComponent(t.dataset.go);
    else if (t.dataset.nav) location.hash = t.dataset.nav;
    else if (t.dataset.add) addItem(t.dataset.add);
    else if (t.dataset.del) delItem(t.dataset.del, +t.dataset.i);
    else if (t.id === 'btn-save') saveStep();
    else if (t.id === 'btn-reset') resetStep();
    else if (t.id === 'btn-back') goBack();
    else if (t.id === 'btn-docs') location.hash = '#/docs';
    else if (t.id === 'btn-tlp') exportTLP();
    else if (t.id === 'btn-timeline') exportTimeline();
    else if (t.id === 'btn-backup') backup();
    else if (t.id === 'btn-new') newPlan();
  });

  function goBack() { if ((location.hash || '#/') !== '#/') location.hash = '#/'; }

  const cap = window.Capacitor;
  if (cap && cap.isNativePlatform && cap.isNativePlatform() && cap.Plugins && cap.Plugins.App) {
    cap.Plugins.App.addListener('backButton', () => {
      if ((location.hash || '#/') !== '#/') goBack(); else cap.Plugins.App.exitApp();
    });
  }
  document.addEventListener('visibilitychange', () => { if (document.hidden) persist(true); });
  window.addEventListener('pagehide', () => persist(true));

  if ('serviceWorker' in navigator && !(cap && cap.isNativePlatform && cap.isNativePlatform()) && location.protocol === 'https:') {
    navigator.serviceWorker.register('sw.js').catch(() => {});
  }

  window.addEventListener('hashchange', route);
  route();
})();