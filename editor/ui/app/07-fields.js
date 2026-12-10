  // ---------------------------------------------------------------------------------------------
  // Fields
  // ---------------------------------------------------------------------------------------------
  const GRAPH_PROPS = ['givenName', 'surname', 'displayName', 'jobTitle', 'department', 'companyName', 'officeLocation', 'mobilePhone', 'businessPhones[0]', 'faxNumber', 'mail', 'userPrincipalName', 'streetAddress', 'postalCode', 'city', 'state', 'country', 'employeeId']
    .concat(Array.from({ length: 15 }, (_, i) => 'onPremisesExtensionAttributes.extensionAttribute' + (i + 1)));
  $('graphProps').append(...GRAPH_PROPS.map((p) => el('option', { value: p })));

  function editable(f) {
    const c = el('input', { type: 'checkbox', 'aria-label': t('Users may change this field in their own variants'), title: t('Users may change this field in their own variants') });
    c.checked = !!f.userEditable;
    c.addEventListener('change', () => { if (c.checked) f.userEditable = true; else delete f.userEditable; changed({ list: false }); });
    return c;
  }
  // The AD attributes the server lets fields read (the local admin can allow more): offered, and
  // one it does not allow marked, since it would stay empty.
  const adAllowed = () => ((S.info && S.info.features && S.info.features.adAttributes) || []);
  function adInput(f, x) {
    const mark = () => {
      const bad = !!f.ad && adAllowed().length > 0 && !adAllowed().some((a) => a.toLowerCase() === f.ad.toLowerCase());
      x.classList.toggle('bad', bad);
      x.title = bad ? t('Not read from AD: the local admin can allow it under Server connections → Active Directory.') : '';
    };
    x.addEventListener('input', mark); mark();
    return x;
  }
  function renderFields() {
    $('adAttrs').replaceChildren(...adAllowed().map((a) => el('option', { value: a })));
    const tb = $('fieldRows'); tb.textContent = '';
    S.config.fields.forEach((f, i) => {
      const inp = (prop, attrs) => {
        const x = el('input', Object.assign({ value: f[prop] || '' }, attrs || {}));
        x.addEventListener('input', () => { f[prop] = x.value.trim(); changed({ list: false }); if (prop === 'graph') x.closest('td').classList.toggle('nograph', !f.graph); });
        return x;
      };
      const key = el('input', { value: f.key, 'aria-label': t('Placeholder name') });
      let oldKey = f.key;
      key.addEventListener('change', async () => {
        const nk = key.value.trim().replace(/^@@/, '');
        if (!/^[A-Za-z][A-Za-z0-9_]*$/.test(nk)) { toast(t('A placeholder name is letters, digits and _, starting with a letter.'), true); key.value = oldKey; return; }
        if (S.config.fields.some((x) => x !== f && x.key === nk)) { toast(t('@@{0} is already a field.', nk), true); key.value = oldKey; return; }
        const uses = S.config.signatures.filter((s) => core.placeholdersIn(s.html).indexOf(oldKey) >= 0);
        if (uses.length && await ask(t('Change @@{0} to @@{1} in {2} signature(s) too?', oldKey, nk, uses.length), t('Change them too'), false, t('Only the field'))) {
          const re = new RegExp('@@' + oldKey + '(?![A-Za-z0-9_])', 'g');
          uses.forEach((s) => { s.html = s.html.replace(re, '@@' + nk); });
          S.config.blocks.forEach((b) => { b.html = b.html.replace(re, '@@' + nk); });
        }
        f.key = nk; oldKey = nk; changed({ list: false });
      });
      const del = el('button', { class: 'ghost small danger', title: t('Remove field'), 'aria-label': t('Remove field @@{0}', f.key), onclick: async () => {
        const uses = S.config.signatures.filter((s) => core.placeholdersIn(sigFull(s)).indexOf(f.key) >= 0).map((s) => s.name).concat(S.config.blocks.filter((b) => core.placeholdersIn(b.html).indexOf(f.key) >= 0).map((b) => '{{' + b.key + '}}'));
        if (uses.length && !(await ask(t('@@{0} is used in: {1}. Remove the field anyway? The placeholder then stays as typed.', f.key, uses.join(', ')), t('Remove'), true))) return;
        S.config.fields.splice(i, 1); changed({ list: false }); renderFields();
        // Back as it was, at its place, while the note shows.
        toast(t('Field @@{0} removed.', f.key), false, { label: t('Undo'), run: () => {
          if (S.config.fields.some((x) => x.key === f.key)) return;
          S.config.fields.splice(Math.min(i, S.config.fields.length), 0, f); changed({ list: false }); renderFields();
        } });
      } }, '✕');
      // Where the value comes from: in one line, opened to change it (rarely needed).
      const src = el('td', { class: 'src' + (f.graph ? '' : ' nograph') });
      const sum = el('button', { type: 'button', class: 'src-sum', 'aria-expanded': 'false', title: t('Change where the value comes from') });
      const sumText = () => { sum.textContent = (f.ad ? 'AD ' + f.ad : t('no AD attribute')) + ' · ' + (f.graph ? 'Graph ' + f.graph : t('not in Entra ID')) + (f.format === 'phone' ? ' · ' + t('phone') : ''); src.classList.toggle('nograph', !f.graph); };
      sumText();
      sum.addEventListener('click', () => { const on = !src.classList.contains('open'); src.classList.toggle('open', on); sum.setAttribute('aria-expanded', String(on)); if (on) src.querySelector('.src-edit input').focus(); });
      // How the value is written in the signature: as it comes, or as a phone number alike for all.
      const fmtSel = el('select', { 'aria-label': t('Written as') }, el('option', { value: '' }, t('as it comes')), el('option', { value: 'phone' }, t('phone number: +41 79 123 45 67')));
      fmtSel.value = f.format || '';
      fmtSel.addEventListener('change', () => { if (fmtSel.value) f.format = fmtSel.value; else delete f.format; sumText(); changed({ list: false }); });
      const adI = inp('ad', { list: 'adAttrs', 'aria-label': t('AD attribute') }), grI = inp('graph', { list: 'graphProps', placeholder: t('not available'), 'aria-label': t('Graph source') });
      [adI, grI].forEach((x) => x.addEventListener('input', () => { sumText(); sum.classList.toggle('bad', adI.classList.contains('bad')); }));
      src.append(sum, el('div', { class: 'src-edit' },
        el('label', null, el('span', null, t('AD attribute')), adInput(f, adI)),
        el('label', null, el('span', null, t('Graph source')), grI),
        el('label', null, el('span', null, t('Written as')), fmtSel)));
      sum.classList.toggle('bad', adI.classList.contains('bad'));
      tb.append(el('tr', null,
        el('td', null, inp('label', { 'aria-label': t('Field') })),
        el('td', null, el('div', { class: 'ph' }, el('span', null, '@@'), key)),
        src,
        el('td', null, inp('sample', { 'aria-label': t('Sample value') })),
        el('td', { class: 'center' }, editable(f)),
        el('td', null, del)));
    });
  }
  // The starter fields as they were at first: missing ones come back, changed ones are reset
  // (label, AD attribute, Graph source, sample, editable in the add-in); fields of your own stay.
  $('btnResetFields').addEventListener('click', async () => {
    const defs = core.DEFAULT_FIELDS;
    const changedKeys = defs.filter((d) => { const f = S.config.fields.find((x) => x.key === d.key); return !f || ['label', 'ad', 'graph', 'sample'].some((k) => (f[k] || '') !== (d[k] || '')) || f.userEditable; }).map((d) => '@@' + d.key);
    if (!changedKeys.length) { toast(t('The default fields are as they were at first.')); return; }
    if (!(await ask(t('Restore the default fields? This resets: {0}. Fields of your own stay.', changedKeys.join(', ')), t('Restore'), true))) return;
    const own = S.config.fields.filter((f) => !defs.some((d) => d.key === f.key));
    S.config.fields = defs.map((d) => Object.assign({}, d)).concat(own);
    changed({ list: false }); renderFields();
    toast(t('Default fields restored.'));
  });
  $('btnAddField').addEventListener('click', () => {
    let n = 1; while (S.config.fields.some((f) => f.key === 'field' + n)) n++;
    S.config.fields.push({ key: 'field' + n, label: t('New field'), ad: '', graph: '', sample: '' });
    changed({ list: false }); renderFields();
    const rows = $('fieldRows').querySelectorAll('tr'); rows[rows.length - 1].querySelector('input').focus();
  });

  // ---------------------------------------------------------------------------------------------
  // Add-in options
  // ---------------------------------------------------------------------------------------------
  const OPTS = { optDisable: 'disableOutlookSignature', optChoice: 'allowUserChoice', optMeetings: 'meetings', optNoProfile: 'insertWithoutProfile', optOwn: 'allowOwnSignatures' };
  // The manifest's address, as the add-in's files were made for it (Settings → Outlook add-in).
  function installShow() {
    const base = S.settings && S.settings.addinUrl ? S.settings.addinUrl.replace(/\/+$/, '') + '/' : '';
    $('installManifest').textContent = base ? base + 'manifest.xml' : '';
    $('installLink').hidden = !base; $('installNone').hidden = !!base;
  }
  function renderOptions() {
    Object.entries(OPTS).forEach(([id, k]) => { $(id).checked = !!S.config.options[k]; });
    $('optSupportMail').value = S.config.options.supportMail || '';
    installShow();
    const mode = core.valueSource(S.config);
    document.querySelectorAll('input[name=vsrc]').forEach((r) => { r.checked = r.value === mode; });
    // The server version: it exports the users itself, every day at the time set on it.
    const sn = $('vsrcServerNote');
    sn.hidden = mode === 'graph' || !onServer();
    if (!sn.hidden) {
      const f = S.info.features, x = f.adExport;
      let text = t('With AD, the users are written into users/ in the OSign folder on Publish: one small file per person with their fields and groups. The add-in reads only the file of whoever writes.');
      if (!f.adLookup) text += ' ' + t('Active Directory is not set up on the server: {0}', t(f.adProblem));
      else if (!x) text += ' ' + t('The server does not export them by itself (no daily time in Settings → Server connections): the values change only when you publish.');
      else {
        text += ' ' + t('The server exports them every day at {0}.', x.at);
        const when = x.last && new Date(x.last.at).toLocaleString(I18N.lang);
        // Skipped (nothing published that takes values from AD, or AD answered nobody): said as that.
        if (x.last) text += ' ' + (!x.last.ok ? t('Last run {0} failed: {1}', when, t(x.last.error)) : x.last.result && x.last.result.skipped ? t('Last run {0}: skipped, {1}', when, t(x.last.result.skipped)) : t('Last run {0}: fine.', when));
      }
      sn.textContent = text;
      sn.className = 'lead' + (!f.adLookup || (x && x.last && !x.last.ok) ? ' warn' : '');
    }
  }
  document.querySelectorAll('input[name=vsrc]').forEach((r) => r.addEventListener('change', () => {
    if (!r.checked) return;
    S.config.options.valueSource = r.value; changed({ list: false }); renderOptions();
  }));
  Object.entries(OPTS).forEach(([id, k]) => $(id).addEventListener('change', () => { S.config.options[k] = $(id).checked; changed({ list: false }); }));
  // Where users report wrong details: an address, or none (then the add-in offers no link).
  $('optSupportMail').addEventListener('change', () => {
    const v = $('optSupportMail').value.trim();
    if (v && !/^[^\s@<>"]+@[^\s@<>"]+\.[^\s@<>"]+$/.test(v)) { toast(t('Not an e-mail address: {0}', v), true); $('optSupportMail').value = S.config.options.supportMail || ''; return; }
    if (v) S.config.options.supportMail = v; else delete S.config.options.supportMail;
    changed({ list: false });
  });
  $('lnkSetup').addEventListener('click', (e) => { e.preventDefault(); $('dlgHelp').showModal(); });

  document.querySelectorAll('.nav-list a[data-view]').forEach((a) => a.addEventListener('click', (e) => {
    e.preventDefault();
    // Not loaded yet (a slow server): nothing to show.
    if (!S.config) return;
    flushSource();
    goView(a.dataset.view);
  }));

  // ---------------------------------------------------------------------------------------------
  // Users from AD: read, look at, and only then publish
  // ---------------------------------------------------------------------------------------------
  const adRequest = (c) => ({ fields: core.adFields(c).map((f) => ({ key: f.key, ad: f.ad })), groups: core.groupsUsed(c) });
  S.snap = null; S.snapMatches = false;
  async function loadSnapshot() {
    // The users read from AD are the editors' (the campaign role does not see them).
    if (S.info && S.info.user && S.info.user.campaigns) { S.snap = null; S.snapMatches = false; return; }
    try { const r = await api('ad/snapshot', adRequest(S.config)); S.snap = r.snapshot; S.snapMatches = !!r.matches; }
    catch (e) { S.snap = null; S.snapMatches = false; }
  }
  const when = (ms) => new Date(ms).toLocaleString(I18N.lang);

  let usersCsvRows = null;
  function renderUsers() {
    const mode = core.valueSource(S.config);
    const fields = core.adFields(S.config);
    const off = mode === 'graph' || !fields.length;
    $('usersOff').hidden = !off;
    $('usersOff').textContent = mode === 'graph'
      ? t('The values come from Entra ID (Add-in → Where the users\' values come from): there is nothing to read from AD.')
      : t('No field takes its value from AD (Fields: an AD attribute, and no Graph source in the mixed mode).');
    offFor($('btnAdRead'), off ? $('usersOff').textContent : '');
    const snap = S.snap;
    const head = $('usersHead'), body = $('usersRows');
    head.textContent = ''; body.textContent = ''; $('usersMore').textContent = '';
    // Nothing read yet: no empty table, the button says what to do.
    $('usersRows').closest('.table-wrap').hidden = off || !snap;
    $('usersCsv').hidden = off || !snap; usersCsvRows = null;
    // Not read yet: said in the page, as the other pages say what to do first.
    $('usersEmpty').replaceChildren(...(!off && !snap ? [emptyState('photo', t('Not read from AD yet.'),
      t('Read from AD shows everyone with the values their signature would get, and who gets none. Nothing is written until you publish.'))] : []));
    if (off || !snap) { $('usersInfo').textContent = ''; $('usersSum').hidden = true; return; }
    const c = snap.counts;
    $('usersInfo').textContent = t('Read {0}: {1} users - {2} new, {3} changed, {4} removed.', when(snap.readAt), snap.users.length, c.new, c.changed, c.removed) +
      (!S.snapMatches ? ' ' + t('The fields or groups changed since: read again.') : snap.written ? ' ' + t('Published already.') : ' ' + t('Not published yet.'));
    const showGroups = core.groupsUsed(S.config).length > 0;
    // Who gets what: the signature each person gets for new mail and for replies, as published now.
    const gets = whoGets(snap.users);
    const none = snap.users.filter((u) => !gets.get(u).new);
    $('usersInfo').textContent += ' ' + (none.length ? t('{0} of them get no signature for new mail.', none.length) : t('Everyone gets a signature for new mail.'));
    usersSummary(snap.users, gets);
    head.append(el('tr', null, el('th', null, t('Name')), el('th', null, t('Mail')), el('th', null, t('New mail')), el('th', null, t('Replies')), fields.map((f) => el('th', null, (f.label || f.key))), showGroups ? el('th', null, t('Groups')) : null));
    const q = $('usersFilter').value.trim().toLowerCase();
    const only = $('usersChanges').checked, noneOnly = $('usersNone').checked;
    const rows = snap.users.filter((u) => (!only || u.status !== 'unchanged') && (!noneOnly || !gets.get(u).new) &&
      (!q || u.mail.toLowerCase().includes(q) || String(u.name || '').toLowerCase().includes(q) || Object.values(u.values || {}).some((v) => String(v).toLowerCase().includes(q))));
    usersCsvRows = () => [[t('State'), t('Name'), t('Mail'), t('New mail'), t('Replies')].concat(fields.map((f) => f.label || f.key), showGroups ? [t('Groups')] : [])]
      .concat(rows.map((u) => [t(u.status), u.name || '', u.mail, ...['new', 'reply'].map((k) => { const g = gets.get(u)[k]; return g ? g.name : t('none'); })]
        .concat(fields.map((f) => (u.values || {})[f.key] || ''), showGroups ? [(u.groups || []).join(', ')] : [])));
    const LIMIT = 500;
    rows.slice(0, LIMIT).forEach((u) => {
      body.append(el('tr', null,
        // No column of states: a new one is said beside the name, a changed value shows the old
        // one under it, the same ones need no word.
        el('td', { class: 'nowrap' }, u.name || '', u.status === 'new' ? el('span', { class: 'st new', style: 'margin-left:6px' }, t('new')) : null),
        el('td', null, u.mail),
        ['new', 'reply'].map((k) => { const g = gets.get(u)[k]; return el('td', { class: 'nowrap' + (g ? '' : ' none') }, g ? g.name : t('none'), alsoMark(gets.get(u), k)); }),
        fields.map((f) => {
          const v = (u.values || {})[f.key] || '', was = u.old ? (u.old[f.key] || '') : null;
          const chg = u.status === 'changed' && was !== null && was !== v;
          // A phone number on one line (not broken in the middle of it).
          const num = /^\+?[\d\s()./-]{6,}$/.test(v) ? ' nowrap' : '';
          return el('td', { class: (chg ? 'chg' : '') + num }, v, chg ? el('span', { class: 'was' }, was || t('(empty)')) : null);
        }),
        showGroups ? el('td', null, (u.groups || []).join(', ')) : null));
    });
    snap.removed.filter((m) => !q || m.includes(q)).forEach((m) => {
      body.append(el('tr', { class: 'removed' }, el('td', { colspan: fields.length + (showGroups ? 5 : 4) }, el('s', null, m), el('span', { class: 'st removed', style: 'margin-left:6px' }, t('removed')))));
    });
    if (rows.length > LIMIT) $('usersMore').textContent = t('{0} more - narrow the search to see them.', rows.length - LIMIT);
    if (!rows.length && !snap.removed.length) body.append(el('tr', null, el('td', { colspan: fields.length + (showGroups ? 5 : 4) }, only ? t('No changes: everything is as published.') : t('No users found.'))));
  }
  // Several defaults open to someone: beside the one that goes in, how many more, and why that one.
  function alsoMark(g, k) {
    const all = g.all[k];
    if (all.length < 2) return null;
    const others = all.slice(1).map((x) => x.sig.name).join(', ');
    return el('span', { class: 'also' + (g.tie[k] ? ' tie' : ''), title: g.tie[k]
      ? t('Also a default for them: {0}. Just as specific, so the first in the list goes in: change the order with right-click → Move up / Move down.', others)
      : t('Also a default for them: {0}. «{1}» goes in: it is meant for fewer people (a campaign, their language, a domain, group or department).', others, all[0].sig.name) }, '+' + (all.length - 1));
  }
  // The overview, for a pilot too: how many get a signature by OSign, which one, by group; and where
  // several defaults meet (the order in the list deciding).
  function usersSummary(users, gets) {
    const box = $('usersSum'), n = users.length;
    const withSig = users.filter((u) => gets.get(u).new).length;
    const by = new Map(); users.forEach((u) => { const g = gets.get(u).new; if (g) by.set(g, (by.get(g) || 0) + 1); });
    const order = (S.config.signatures || []).filter((s) => by.has(s));
    const pct = (x) => n ? Math.round(x * 100 / n) + '%' : '';
    const parts = [el('p', { class: 'sum-head' }, el('b', null, t('{0} of {1} get a signature by OSign ({2})', withSig, n, pct(withSig))),
      n - withSig ? el('span', { class: 'sum-none' }, ' · ' + t('{0} without', n - withSig)) : null)];
    if (order.length) parts.push(el('p', null, el('span', { class: 'sum-k' }, t('New mail') + ':'), ...order.map((s) => el('span', { class: 'sum-chip' }, s.name, el('b', null, String(by.get(s)))))));
    // As the signatures write them (the list of those used is in lower case).
    const spelt = {}; (S.config.signatures || []).forEach((x) => ((x.audience || {}).groups || []).forEach((gr) => { spelt[gr.toLowerCase()] = spelt[gr.toLowerCase()] || gr; }));
    const groups = core.groupsUsed(S.config).map((gr) => spelt[gr.toLowerCase()] || gr);
    if (groups.length) {
      parts.push(el('p', null, el('span', { class: 'sum-k' }, t('Groups') + ':'), ...groups.map((gr) => {
        const lc = gr.toLowerCase(), members = users.filter((u) => (u.groups || []).some((x) => String(x).toLowerCase() === lc));
        const w = members.filter((u) => gets.get(u).new).length;
        return el('span', { class: 'sum-chip', title: t('{0} members, {1} of them with a signature', members.length, w) }, gr, el('b', null, w + '/' + members.length));
      })));
    }
    const several = users.filter((u) => gets.get(u).all.new.length > 1), ties = several.filter((u) => gets.get(u).tie.new);
    if (several.length) {
      parts.push(el('p', { class: ties.length ? 'sum-tie' : '' }, t('{0} match several defaults for new mail (+ in the table).', several.length) + ' ' +
        (ties.length ? t('For {0} of them they are equally specific: the first in the list goes in. Change the order with right-click → Move up / Move down.', ties.length) : t('The one meant for fewer people goes in.'))));
    }
    box.replaceChildren(...parts); box.hidden = false;
  }
  $('btnAdRead').addEventListener('click', async () => {
    $('btnAdRead').disabled = true; $('usersInfo').textContent = t('Reading…');
    try { await saving; const r = await api('ad/read', adRequest(prepared())); S.snap = r; S.snapMatches = true; }
    catch (e) { toast(t(e.message), true); }
    finally { $('btnAdRead').disabled = false; renderUsers(); }
  });
  // Who gets what, as the table shows it now (its filters too), for Excel: all rows, not only 500.
  $('usersCsv').addEventListener('click', () => { if (usersCsvRows) downloadCsv('nobs-osign-users-' + new Date().toISOString().slice(0, 10) + '.csv', usersCsvRows()); });
  $('usersChanges').addEventListener('change', renderUsers);
  $('usersNone').addEventListener('change', () => { if ($('usersNone').checked) $('usersChanges').checked = false; renderUsers(); });
  // For each user read from AD: { new, reply }, the signatures they get by the central defaults
  // (their own pick in the add-in aside), all the defaults open to them (all: { new, reply }, the one
  // going in first), and whether the order in the list decided (tie: { new, reply }).
  function whoGets(list) {
    const m = new Map(), now = new Date();
    (list || []).forEach((u) => {
      const v = Object.assign({}, u.values || {});
      const all = { new: core.defaultsFor(S.config, v, u.mail, 'new', u.groups || [], now), reply: core.defaultsFor(S.config, v, u.mail, 'reply', u.groups || [], now) };
      // Equal: the first two as specific as each other, so the order in the list decides.
      const tie = (d) => d.length > 1 && d[0].score === d[1].score;
      m.set(u, { new: all.new.length ? all.new[0].sig : null, reply: all.reply.length ? all.reply[0].sig : null, all, tie: { new: tie(all.new), reply: tie(all.reply) } });
    });
    return m;
  }
  $('usersFilter').addEventListener('input', renderUsers);

