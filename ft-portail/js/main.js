(function () {
  const $ = (s, c = document) => c.querySelector(s), $$ = (s, c = document) => [...c.querySelectorAll(s)];
  const LV = { L2: 'Licence 2', L3: 'Licence 3', M1: 'Master 1', M2: 'Master 2' };
  const SL = [['08:00', '09:30'], ['09:40', '11:10'], ['11:20', '12:50'], ['13:00', '14:30'], ['14:40', '16:10'], ['16:20', '17:50']];
  const DAYS = ['Samedi', 'Dimanche', 'Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi'];
  const store = { get: k => { try { return localStorage.getItem(k); } catch (e) { return null; } }, set: (k, v) => { try { localStorage.setItem(k, v); } catch (e) {} } };
  const mins = t => { const [h, m] = t.split(':'); return +h * 60 + +m; };
  const dayIdx = () => (new Date().getDay() + 1) % 7;
  const flat = s => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  const dept = document.body.dataset.dept || '';
  const root = document.documentElement;

  $('.theme').addEventListener('click', () => {
    const dark = root.dataset.theme === 'dark';
    dark ? root.removeAttribute('data-theme') : (root.dataset.theme = 'dark');
    store.set('theme', dark ? 'light' : 'dark');
  });
  const burger = $('.burger'), nav = $('#nav');
  burger.addEventListener('click', () => burger.setAttribute('aria-expanded', nav.classList.toggle('open')));

  $$('.copy').forEach(b => b.addEventListener('click', async () => {
    try { await navigator.clipboard.writeText(b.dataset.mail); b.textContent = 'Copié'; setTimeout(() => (b.textContent = 'Copier'), 1500); }
    catch (e) { location.href = 'mailto:' + b.dataset.mail; }
  }));

  // ---- Annuaire des enseignants ----
  const q = $('#q');
  if (q) {
    const rows = $$('.trow'), sp = $('#sp'), cnt = $('#cnt'), none = $('#none');
    const run = () => {
      const t = flat(q.value.trim()); let k = 0;
      rows.forEach(r => {
        const okSpec = !sp.value || (sp.value === '_none' ? !r.dataset.spec : r.dataset.spec.split('|').includes(sp.value));
        const ok = okSpec && flat(r.dataset.q).includes(t); r.hidden = !ok; if (ok) k++;
      });
      cnt.textContent = k; none.hidden = k > 0;
    };
    q.addEventListener('input', run); sp.addEventListener('change', run);
  }

  // ---- Page emplois du temps ----
  const blocks = $$('.ttb');
  if (blocks.length) {
    const KEY = 'sec:' + dept, fs = $('#fspec'), fl = $('#flvl'), fc = $('#fsec'), none = $('#nosec');
    const uniq = a => [...new Set(a)];
    uniq(blocks.map(b => b.dataset.spec)).forEach(v => fs.add(new Option(v, v)));
    uniq(blocks.map(b => b.dataset.lvl)).forEach(v => fl.add(new Option(LV[v], v)));
    const highlight = () => {
      const d = dayIdx(), m = new Date().getHours() * 60 + new Date().getMinutes();
      $$('.tt th[data-day]').forEach(th => th.classList.toggle('today', +th.dataset.day === d));
      $$('.tt td[data-d]').forEach(td => td.classList.toggle('now', +td.dataset.d === d && m >= mins(td.dataset.from) && m < mins(td.dataset.to)));
    };
    const show = () => {
      blocks.forEach(b => (b.hidden = b.id !== fc.value));
      none.hidden = !!fc.value; if (fc.value) store.set(KEY, fc.value); highlight();
    };
    const fill = keep => {
      fc.innerHTML = '';
      blocks.filter(b => (!fs.value || b.dataset.spec === fs.value) && (!fl.value || b.dataset.lvl === fl.value)).forEach(b => fc.add(new Option(b.dataset.label, b.id)));
      if (keep && [...fc.options].some(o => o.value === keep)) fc.value = keep; show();
    };
    const saved = store.get(KEY); const sb = blocks.find(b => b.id === saved);
    if (sb) { fs.value = sb.dataset.spec; fl.value = sb.dataset.lvl; }
    fill(saved);
    fs.addEventListener('change', () => fill()); fl.addEventListener('change', () => fill()); fc.addEventListener('change', show);
    $('#print').addEventListener('click', () => window.print());
  }

  // ---- Panneau « Aujourd'hui » ----
  const tp = $('#tsec');
  if (tp && window.DEPT) {
    const KEY = 'sec:' + dept, list = $('#tlist'), info = $('#tinfo');
    const bySpec = {};
    DEPT.sections.forEach(s => (bySpec[s.spec] = bySpec[s.spec] || []).push(s));
    tp.add(new Option('Choisir ma section…', ''));
    Object.keys(bySpec).forEach(k => { const g = document.createElement('optgroup'); g.label = k; bySpec[k].forEach(s => g.appendChild(new Option(s.label, 'tt-' + s.id))); tp.appendChild(g); });
    const saved = store.get(KEY); if (saved) tp.value = saved.replace(/^s-/, 'tt-');
    const render = () => {
      list.innerHTML = ''; const d = dayIdx(), s = DEPT.sections.find(x => 'tt-' + x.id === tp.value);
      $('#tday').textContent = DAYS[d];
      if (!s) { info.textContent = 'Choisissez votre section pour afficher vos séances du jour.'; return; }
      store.set(KEY, 's-' + s.id);
      if (d === 6) { info.textContent = 'Pas de cours le vendredi.'; return; }
      const cs = s.cells.filter(c => c[0] === d).sort((a, b) => a[1] - b[1]);
      if (!cs.length) { info.textContent = 'Aucune séance aujourd\'hui.'; return; }
      info.textContent = ''; const now = new Date().getHours() * 60 + new Date().getMinutes(); let nextSet = false;
      cs.forEach(c => {
        const [a, b] = SL[c[1]], li = document.createElement('li');
        li.className = c[3] === 'TP' ? 'k-t' : c[3] === 'TD' ? 'k-d' : 'k-c';
        const t = document.createElement('time'); t.textContent = a + ' – ' + b;
        const w = document.createElement('div'), n = document.createElement('b'), sm = document.createElement('small');
        n.textContent = c[2]; sm.textContent = c[3] + (c[4] ? ' groupe ' + c[4] : '') + ', salle ' + c[5] + (c[6] ? ', ' + c[6] : '');
        w.append(n, sm);
        if (now >= mins(a) && now < mins(b)) { li.classList.add('now'); const g = document.createElement('span'); g.className = 'tag'; g.textContent = 'En cours'; n.appendChild(g); }
        else if (!nextSet && mins(a) > now) { li.classList.add('next'); nextSet = true; const g = document.createElement('span'); g.className = 'tag'; g.textContent = 'Ensuite'; n.appendChild(g); }
        li.append(t, w); list.appendChild(li);
      });
    };
    tp.addEventListener('change', render); render();
  }

  // ---- Réclamation ----
  const f = $('#rec');
  if (f) {
    const KEY = 'reclamations-' + dept, type = $('#type'), modw = $('#modw'), msg = $('#message'), nc = $('#nc');
    type.addEventListener('change', () => { modw.hidden = type.value !== 'note'; if (modw.hidden) $('#module').value = ''; });
    msg.addEventListener('input', () => { nc.textContent = msg.value.length + ' / 500'; nc.classList.toggle('warn', msg.value.length > 450); });
    const load = () => { try { return JSON.parse(store.get(KEY) || '[]'); } catch (e) { return []; } };
    const save = L => store.set(KEY, JSON.stringify(L));
    const render = () => {
      const L = load(), tb = $('#hist tbody'); tb.innerHTML = '';
      $('#hnone').hidden = L.length > 0; $('#hwrap').hidden = !L.length;
      L.forEach((r, i) => {
        const tr = document.createElement('tr');
        ['ref', 'date', 'type', 'sujet'].forEach(k => { const td = document.createElement('td'); td.textContent = r[k]; tr.appendChild(td); });
        const td = document.createElement('td'), b = document.createElement('button');
        b.type = 'button'; b.className = 'btn sm ghost'; b.textContent = 'Supprimer';
        b.onclick = () => { L.splice(i, 1); save(L); render(); };
        td.appendChild(b); tr.appendChild(td); tb.appendChild(tr);
      });
    };
    render();
    f.addEventListener('submit', e => {
      e.preventDefault(); let ok = true;
      const v = id => $('#' + id).value.trim();
      const check = (id, valid, text) => { $('#' + id).setAttribute('aria-invalid', !valid); $('#e-' + id).textContent = valid ? '' : text; if (!valid) ok = false; };
      const name = /^[A-Za-zÀ-ÿ' -]{2,}$/;
      check('nom', name.test(v('nom')), 'Saisissez un nom valide (lettres, 2 caractères minimum).');
      check('prenom', name.test(v('prenom')), 'Saisissez un prénom valide (lettres, 2 caractères minimum).');
      check('matricule', /^[A-Za-z0-9]{6,14}$/.test(v('matricule')), 'Le matricule contient 6 à 14 lettres ou chiffres.');
      check('email', /^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i.test(v('email')), 'Saisissez une adresse email valide, par exemple nom@domaine.dz.');
      check('spec', v('spec') !== '', 'Choisissez votre spécialité.');
      check('niveau', v('niveau') !== '', 'Choisissez votre niveau.');
      check('type', v('type') !== '', 'Choisissez le type de réclamation.');
      check('module', type.value !== 'note' || v('module').length >= 2, 'Indiquez le module concerné.');
      check('sujet', v('sujet').length >= 5, 'Le sujet contient au moins 5 caractères.');
      check('message', v('message').length >= 20 && v('message').length <= 500, 'Le message contient entre 20 et 500 caractères.');
      check('certif', $('#certif').checked, 'Cochez la case pour certifier l\'exactitude des informations.');
      if (!ok) { const bad = $('[aria-invalid=true]', f); if (bad) bad.focus(); return; }
      const ref = 'REC-' + Date.now().toString(36).toUpperCase(), L = load();
      L.unshift({ ref, date: new Date().toLocaleString('fr-FR'), type: type.options[type.selectedIndex].text, sujet: v('sujet') });
      save(L); render(); $('#ok').hidden = false; $('#okref').textContent = ref;
      f.reset(); nc.textContent = '0 / 500'; modw.hidden = true; $('#ok').scrollIntoView({ behavior: 'smooth', block: 'center' });
    });
    f.addEventListener('reset', () => { $$('[aria-invalid]', f).forEach(x => x.removeAttribute('aria-invalid')); $$('.err', f).forEach(x => (x.textContent = '')); });
  }
  // ---- Annonces : filtre par catégorie ----
  const pills = $$('.pill');
  if (pills.length) {
    const items = $$('.news-item');
    pills.forEach(p => p.addEventListener('click', () => {
      pills.forEach(x => x.setAttribute('aria-pressed', String(x === p)));
      items.forEach(i => (i.hidden = !!p.dataset.cat && i.dataset.cat !== p.dataset.cat));
    }));
  }

  // ---- Accès Moodle ----
  const mf = $('#moodle');
  if (mf) {
    const inp = $('#mat'), done = $('#matok'), saved = store.get('matricule'); if (saved) inp.value = saved;
    mf.addEventListener('submit', async e => {
      e.preventDefault(); const v = inp.value.trim();
      if (v && !/^[A-Za-z0-9]{6,14}$/.test(v)) { $('#e-mat').textContent = 'Le matricule contient 6 à 14 lettres ou chiffres.'; inp.setAttribute('aria-invalid', 'true'); return; }
      $('#e-mat').textContent = ''; inp.removeAttribute('aria-invalid');
      if (v) { store.set('matricule', v); try { await navigator.clipboard.writeText(v); done.hidden = false; } catch (x) {} }
      window.open(mf.dataset.url, '_blank', 'noopener');
    });
  }

  // ---- Contact : ouvre le client mail avec un message prêt ----
  const cf = $('#contactf');
  if (cf) {
    cf.addEventListener('submit', e => {
      e.preventDefault(); let ok = true;
      const v = id => $('#' + id).value.trim();
      const check = (id, valid, text) => { $('#' + id).setAttribute('aria-invalid', !valid); $('#e-' + id).textContent = valid ? '' : text; if (!valid) ok = false; };
      check('cn', /^[A-Za-zÀ-ÿ' -]{3,}$/.test(v('cn')), 'Saisissez votre nom complet.');
      check('cm', /^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i.test(v('cm')), 'Saisissez une adresse email valide.');
      check('co', v('co').length >= 4, 'L\'objet contient au moins 4 caractères.');
      check('cx', v('cx').length >= 15, 'Le message contient au moins 15 caractères.');
      if (!ok) { const bad = $('[aria-invalid=true]', cf); if (bad) bad.focus(); return; }
      const to = $('#cd').value, role = $('#cd').options[$('#cd').selectedIndex].text;
      const subject = '[' + role + '] ' + v('co'), body = v('cx') + '\n\n' + v('cn') + '\n' + v('cm');
      location.href = 'mailto:' + to + '?subject=' + encodeURIComponent(subject) + '&body=' + encodeURIComponent(body);
      $('#csent').hidden = false;
    });
  }
})();
