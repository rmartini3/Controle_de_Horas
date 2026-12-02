/* =====================================================================
   Controle de Horas RM · Aplicação principal (v1.0)
   Uso individual. Armazenamento: localStorage (chave KEY). Funciona offline.
   ===================================================================== */
'use strict';

const $ = s => document.querySelector(s);
const $$ = s => [...document.querySelectorAll(s)];
const KEY = 'controleHorasRM12';
const VERSION = 'v1.0';

/** Links do rodapé. Para incluir GitHub/LinkedIn, acrescente ['GitHub', 'https://…']. */
const PROFILE_LINKS = [['Portfólio', 'https://rafael-martiniano.vercel.app/']];

const DEFAULT_SETTINGS = {
  name: '', contractor: '', start: '08:00', end: '17:00', daily: 8, weekends: false,
  theme: 'light', state: 'SP', city: 'São Paulo', holidaysAuto: true, lastBackup: null, sidebar: 'expanded',
  clients: [], defaultClient: '', setupDone: false, setupAt: null
};
const emptyState = () => ({ settings: { ...DEFAULT_SETTINGS, clients: [] }, records: {}, extras: [], company: {}, finance: {} });
let S = emptyState();
let currentView = 'home', heroVisible = true;
/** Visualização de Registros: day | week | fortnight | month | year | custom, ancorada em recAnchor (aaaa-mm-dd). */
let recPeriod = 'month', recAnchor = '';

const STATE_CAPITALS = {
  AC: 'Rio Branco', AL: 'Maceió', AP: 'Macapá', AM: 'Manaus', BA: 'Salvador',
  CE: 'Fortaleza', DF: 'Brasília', ES: 'Vitória', GO: 'Goiânia', MA: 'São Luís',
  MT: 'Cuiabá', MS: 'Campo Grande', MG: 'Belo Horizonte', PA: 'Belém', PB: 'João Pessoa',
  PR: 'Curitiba', PE: 'Recife', PI: 'Teresina', RJ: 'Rio de Janeiro', RN: 'Natal',
  RS: 'Porto Alegre', RO: 'Porto Velho', RR: 'Boa Vista', SC: 'Florianópolis',
  SP: 'São Paulo', SE: 'Aracaju', TO: 'Palmas'
};

function populateSetupLocations(selectedState = 'SP', selectedCity = 'São Paulo') {
  const stateSelect = $('#suState');
  if (!stateSelect || typeof BRAZIL_LOCATIONS === 'undefined') return;

  stateSelect.innerHTML = Object.entries(BRAZIL_LOCATIONS)
    .map(([uf, info]) => `<option value="${esc(uf)}"${uf === selectedState ? ' selected' : ''}>${esc(uf)} - ${esc(info.nome)}</option>`)
    .join('');
  populateSetupCities(selectedState, selectedCity);
}

function populateSetupCities(state, selectedCity) {
  const citySelect = $('#suCity');
  const locations = BRAZIL_LOCATIONS[state];
  if (!citySelect || !locations) return;

  const capital = STATE_CAPITALS[state];
  const mainCities = capital ? [capital] : [];
  const remaining = locations.cidades.filter(city => !mainCities.includes(city)).sort((a, b) => a.localeCompare(b, 'pt-BR'));

  citySelect.innerHTML =
    `<optgroup label="Principal">${mainCities.map(city => `<option${city === selectedCity ? ' selected' : ''}>${esc(city)}</option>`).join('')}</optgroup>` +
    `<optgroup label="Demais cidades">${remaining.map(city => `<option${city === selectedCity ? ' selected' : ''}>${esc(city)}</option>`).join('')}</optgroup>`;

  if (!Array.from(citySelect.options).some(option => option.value === selectedCity)) {
    citySelect.value = mainCities[0] || remaining[0] || '';
  }
}

/* ---------- utilidades ---------- */
const pad = n => String(n).padStart(2, '0');
const iso = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const today = () => iso(new Date());
const mins = t => t ? t.split(':').reduce((a, v, i) => a + (i ? +v : +v * 60), 0) : 0;
const fmt = m => { const s = m < 0 ? '-' : ''; m = Math.abs(Math.round(m)); return s + pad(Math.floor(m / 60)) + ':' + pad(m % 60); };
const money = n => (+n || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
const dateBR = d => d.split('-').reverse().join('/');
const day = d => ['Domingo', 'Segunda', 'Terça', 'Quarta', 'Quinta', 'Sexta', 'Sábado'][new Date(d + 'T12:00:00').getDay()];
const monthLabel = (y, m) => new Date(y, m - 1, 1).toLocaleDateString('pt-BR', { month: 'long', year: 'numeric' }).replace(' de ', ' ');
const slug = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
/** Escapa texto antes de inserir em innerHTML (proteção contra HTML/JS injetado). */
const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
const icon = (n, cls = '') => `<svg class="ic ${cls}" aria-hidden="true"><use href="#i-${n}"/></svg>`;
const NO_PUNCH = ExcelIO.NO_PUNCH;
const NOT_EXPECTED = ['Feriado', 'Folga', 'Ponto facultativo'];

/** Aviso flutuante. action = { label, fn } adiciona um botão (ex.: Desfazer). */
function toast(msg, action, ms = 3800) {
  const x = $('#toast');
  x.innerHTML = `<span>${esc(msg)}</span>${action ? `<button type="button" class="toast-act">${esc(action.label)}</button>` : ''}`;
  if (action) x.querySelector('.toast-act').onclick = () => { action.fn(); x.classList.remove('show'); x.innerHTML = ''; };
  x.classList.add('show'); clearTimeout(toast.t);
  toast.t = setTimeout(() => { x.classList.remove('show'); setTimeout(() => { if (!x.classList.contains('show')) x.innerHTML = ''; }, 250); }, action ? 6000 : ms);
}
function download(blob, name) { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 1500); }
function setNum(sel, value) { const el = $(sel); if (!el) return; const v = String(value); if (el.textContent !== v) { el.textContent = v; el.classList.remove('bump'); void el.offsetWidth; el.classList.add('bump'); } }

/* ---------- persistência ---------- */
function normalizeRecords(records) {
  const out = {};
  Object.values(records || {}).forEach(r => { if (r && r.date) out[r.date] = { ...r, status: ExcelIO.normStatus(r.status) }; });
  return out;
}
/** Monta o estado a partir de dados salvos ou de um backup (compatível com versões anteriores). */
function fromData(d) {
  return { settings: { ...DEFAULT_SETTINGS, ...(d.settings || {}), clients: Array.isArray(d.settings?.clients) ? d.settings.clients : [] }, records: normalizeRecords(d.records), extras: Array.isArray(d.extras) ? d.extras : [], company: d.company || {}, finance: d.finance || {} };
}
/** Há dados de uso (versões anteriores, sem a marca setupDone, continuam funcionando sem abrir o setup). */
const hasUsage = st => Object.keys(st.records).length > 0 || st.extras.length > 0 || !!st.settings.name || Object.keys(st.company).length > 0;
function load() {
  try {
    const raw = localStorage.getItem(KEY);
    if (!raw) { S = emptyState(); return; }
    S = fromData(JSON.parse(raw));
    if (!S.settings.setupDone && hasUsage(S)) { S.settings.setupDone = true; S.settings.setupAt = S.settings.setupAt || new Date().toISOString(); save(); }
  } catch { S = emptyState(); }
}
function save() {
  try { localStorage.setItem(KEY, JSON.stringify(S)); }
  catch { toast('Não foi possível salvar: armazenamento do navegador cheio ou bloqueado.'); }
}

/* ---------- regras de cálculo ---------- */
/** Horas trabalhadas: (saída almoço − entrada) + (saída − retorno). Sem almoço: saída − entrada. */
function worked(r) {
  if (!r) return 0;
  let v = 0;
  if (r.in && r.lunch) v += mins(r.lunch) - mins(r.in);
  if (r.back && r.out) v += mins(r.out) - mins(r.back);
  else if (r.in && r.out && !r.lunch) v += mins(r.out) - mins(r.in);
  return Math.max(0, v);
}
const isWeekend = d => [0, 6].includes(new Date(d + 'T12:00:00').getDay());
const expected = r => (S.settings.weekends || !isWeekend(r.date)) && !NOT_EXPECTED.includes(r.status);
/** Pendência real: batidas incompletas, ou parcial/ausência sem justificativa. */
function isPending(r) {
  const p = [r.in, r.lunch, r.back, r.out];
  if (p.some(Boolean)) {
    if (!r.in || !r.out) return true;
    if (!!r.lunch !== !!r.back) return true;
  }
  if (['Parcial', 'Ausência'].includes(r.status) && !r.reason && !r.note) return true;
  return false;
}
const STEPS = { in: ['Registrar entrada', 'Entrada registrada'], lunch: ['Sair para almoço', 'Saída para almoço registrada'], back: ['Voltar do almoço', 'Retorno do almoço registrado'], out: ['Encerrar jornada', 'Saída registrada'] };
function next(r) {
  if (!r?.in) return ['in', STEPS.in[0]];
  if (!r.lunch) return ['lunch', STEPS.lunch[0]];
  if (!r.back) return ['back', STEPS.back[0]];
  if (!r.out) return ['out', STEPS.out[0]];
  return [null, 'Jornada finalizada'];
}
const statusClass = s => s === 'Parcial' ? 'partial' : s === 'Ausência' ? 'absent' : ['Feriado', 'Ponto facultativo', 'Folga'].includes(s) ? 'holiday' : '';
const badge = s => `<span class="status ${statusClass(s)}">${esc(s)}</span>`;

/* ---------- calendário nacional (offline) ---------- */
function easter(y) {
  const a = y % 19, b = Math.floor(y / 100), c = y % 100, d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3),
    h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451),
    mo = Math.floor((h + l - 7 * m + 114) / 31), da = (h + l - 7 * m + 114) % 31 + 1;
  return new Date(y, mo - 1, da);
}
function addDays(d, n) { const x = new Date(d); x.setDate(x.getDate() + n); return iso(x); }
function nationalCalendar(y) {
  const e = easter(y), cal = {};
  [['01-01', 'Confraternização Universal'], ['04-21', 'Tiradentes'], ['05-01', 'Dia do Trabalho'], ['09-07', 'Independência do Brasil'], ['10-12', 'Nossa Senhora Aparecida'],
   ['11-02', 'Finados'], ['11-15', 'Proclamação da República'], ['11-20', 'Dia Nacional de Zumbi e da Consciência Negra'], ['12-25', 'Natal']]
    .forEach(([md, n]) => cal[`${y}-${md}`] = { name: n, type: 'Feriado nacional' });
  cal[addDays(e, -2)] = { name: 'Paixão de Cristo', type: 'Feriado nacional' };
  cal[addDays(e, -48)] = { name: 'Carnaval', type: 'Ponto facultativo' };
  cal[addDays(e, -47)] = { name: 'Carnaval', type: 'Ponto facultativo' };
  cal[addDays(e, -46)] = { name: 'Quarta-feira de Cinzas', type: 'Ponto facultativo' };
  cal[addDays(e, 60)] = { name: 'Corpus Christi', type: 'Ponto facultativo' };
  return cal;
}
const holidayFor = d => nationalCalendar(+d.slice(0, 4))[d] || null;
function missingWorkdays(y, m) {
  const out = [], last = new Date(y, m, 0).getDate(), t = today();
  for (let d = 1; d <= last; d++) {
    const k = `${y}-${pad(m)}-${pad(d)}`;
    if (k > t) break;
    if (!S.settings.weekends && isWeekend(k)) continue;
    if (holidayFor(k)?.type === 'Feriado nacional') continue;
    if (!S.records[k]) out.push(k);
  }
  return out;
}

/* ---------- navegação e header contextual ---------- */
const TITLES = { home: 'Hoje', records: 'Registros', reports: 'Relatório mensal', company: 'Empresa', help: 'Ajuda e links', settings: 'Ajustes', transfer: 'Dados e backup' };
const GESTAO = ['company', 'help', 'settings', 'transfer'];
function headerActions() {
  $$('.h-actions [data-for]').forEach(b => { b.hidden = b.dataset.for !== currentView || (b.id === 'headerPunch' && (heroVisible || !next(S.records[today()])[0])); });
}
function show(id) {
  if (!TITLES[id]) return;
  currentView = id;
  $$('.view').forEach(v => v.classList.toggle('active', v.id === id));
  $$('[data-view]').forEach(b => { const on = b.dataset.view === id; b.classList.toggle('active', on); on ? b.setAttribute('aria-current', 'page') : b.removeAttribute('aria-current'); });
  $$('.bottom [data-go]').forEach(b => b.classList.toggle('active', b.dataset.go === id || (b.dataset.go === 'more' && GESTAO.includes(id))));
  $('#pageTitle').textContent = TITLES[id];
  document.title = `${TITLES[id]} · Controle de Horas RM`;
  [...$('#' + id).children].forEach((c, i) => c.style.setProperty('--i', Math.min(i, 5)));
  if (id === 'records') renderRecords();
  if (id === 'reports') report();
  if (id === 'company') fillCompany();
  if (id === 'settings') fillSettings();
  if ($('#moreSheet')?.open) $('#moreSheet').close();
  scrollTo(0, 0); heroVisible = true;
  headerActions();
}
function applySidebar() { document.body.classList.toggle('side-collapsed', S.settings.sidebar === 'collapsed'); $('#collapse').setAttribute('aria-label', S.settings.sidebar === 'collapsed' ? 'Expandir menu lateral' : 'Recolher menu lateral'); $('#collapse span').textContent = S.settings.sidebar === 'collapsed' ? 'Expandir menu' : 'Recolher menu'; }

/* ---------- ponto ---------- */
function punch() {
  const k = today(), r = S.records[k] || { date: k, status: 'Parcial' }, [f] = next(r);
  if (!f) return toast('Jornada de hoje já finalizada. Para ajustar, edite o registro.');
  r[f] = new Date().toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
  r.updatedAt = new Date().toISOString();
  if (r.in && r.lunch && r.back && r.out) r.status = worked(r) >= S.settings.daily * 60 ? 'Trabalhado' : 'Parcial';
  S.records[k] = r; save(); render();
  const btn = $('#mainPunch'); btn.classList.add('ok'); $('#punchLabel').textContent = `${STEPS[f][1]} · ${r[f]}`;
  btn.querySelector('use').setAttribute('href', '#i-check');
  clearTimeout(punch.t); punch.t = setTimeout(() => { btn.classList.remove('ok'); btn.querySelector('use').setAttribute('href', '#i-punch'); render(); }, 1200);
  $(`#timeline .step[data-k="${f}"]`)?.classList.add('just');
  toast(`${STEPS[f][1]} às ${r[f]}.`);
}

/* ---------- Hoje ---------- */
function greeting() { const h = new Date().getHours(); return h < 12 ? 'Bom dia' : h < 18 ? 'Boa tarde' : 'Boa noite'; }
function render() {
  document.documentElement.dataset.theme = S.settings.theme;
  const r = S.records[today()], [f, label] = next(r);
  $('#greet').textContent = greeting() + (S.settings.name ? ', ' + S.settings.name.split(' ')[0] : '');
  $('#dayState').textContent = !r?.in ? 'Sua jornada ainda não começou.' : r.out ? `Jornada concluída · ${fmt(worked(r))} trabalhadas.` : (r.lunch && !r.back ? `Em intervalo desde ${r.lunch}.` : `Em andamento desde ${r.in}.`);
  $('#schedule').textContent = `Escala ${S.settings.start}–${S.settings.end}`;
  if (!$('#mainPunch').classList.contains('ok')) $('#punchLabel').textContent = label;
  $('#mainPunch').disabled = !f;
  $('#headerPunch span').textContent = f ? label : 'Bater ponto';
  $('#timeline').innerHTML = [['in', 'Entrada'], ['lunch', 'Almoço'], ['back', 'Retorno'], ['out', 'Saída']]
    .map(([k, n]) => `<div class="step ${r?.[k] ? 'done' : f === k ? 'current' : ''}" data-k="${k}"><i aria-hidden="true"></i><b>${n}</b><span>${esc(r?.[k] || (f === k ? 'Próxima' : '—'))}</span></div>`).join('');
  const ym = today().slice(0, 7), month = Object.values(S.records).filter(x => x.date.startsWith(ym));
  const tw = worked(r), mw = month.reduce((a, x) => a + worked(x), 0), days = month.filter(expected).length;
  setNum('#todayHours', fmt(tw));
  setNum('#todayBalance', fmt(r?.out ? tw - S.settings.daily * 60 : 0));
  setNum('#monthHours', fmt(mw));
  $('#monthDays').textContent = month.length + (month.length === 1 ? ' registro' : ' registros');
  setNum('#monthBalance', fmt(mw - days * S.settings.daily * 60));
  $('#monthBalance').classList.toggle('neg', mw - days * S.settings.daily * 60 < 0);
  const ex = S.extras.filter(x => x.date === today());
  $('#extraList').classList.toggle('empty', !ex.length);
  $('#extraList').innerHTML = ex.length ? ex.map(x => `<div class="extra-item"><span>${esc(x.start)}–${esc(x.end)} · <b>${fmt(x.minutes)}</b> · ${esc(x.project || 'Adicional')}${x.bill ? ' · faturável' : ''}</span><button type="button" class="icon-btn sm" data-del-extra="${x.id}" aria-label="Excluir hora adicional das ${esc(x.start)}">${icon('trash')}</button></div>`).join('') : 'Nenhuma hora adicional hoje.';
  renderFinance(); backupLabels(); headerActions();
}

function finance() { return S.finance[today().slice(0, 7)] || { competence: today().slice(0, 7), mode: 'manual', rate: 0, monthly: 0, invoiced: 0, received: 0, proLabore: 0, monthlyCosts: 0, reserveMonths: 2 }; }
function renderFinance() {
  const f = finance(), hrs = Object.values(S.records).filter(r => r.date.startsWith(f.competence)).reduce((a, r) => a + worked(r), 0) / 60;
  const p = f.mode === 'hourly' ? hrs * (+f.rate || 0) : +f.monthly || 0;
  const pro = Math.min(+f.proLabore || 0, +f.received || 0), ret = Math.max((+f.received || 0) - pro, 0), target = (+f.monthlyCosts || 0) * (+f.reserveMonths || 0);
  $('#projected').textContent = money(p); $('#invoiced').textContent = money(f.invoiced); $('#received').textContent = money(f.received);
  $('#allocation').innerHTML = [['Recebido/hora', money(hrs ? (+f.received || 0) / hrs : 0)], ['Pró-labore', money(pro)], ['Retenção possível', money(ret)], ['Meta restante', money(Math.max(target - ret, 0))]]
    .map(([l, v]) => `<div><span>${l}</span><b>${v}</b></div>`).join('');
}

/* ---------- Registros: visualização por período ---------- */
const MONTHS_SHORT = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
function periodRange(period, anchor) {
  const d = new Date(anchor + 'T12:00:00'), y = d.getFullYear(), m = d.getMonth();
  if (period === 'day') return [anchor, anchor];
  if (period === 'week') { const s = new Date(d); s.setDate(d.getDate() - (d.getDay() + 6) % 7); const e = new Date(s); e.setDate(s.getDate() + 6); return [iso(s), iso(e)]; }
  if (period === 'fortnight') return d.getDate() <= 15 ? [iso(new Date(y, m, 1)), iso(new Date(y, m, 15))] : [iso(new Date(y, m, 16)), iso(new Date(y, m + 1, 0))];
  if (period === 'year') return [`${y}-01-01`, `${y}-12-31`];
  return [iso(new Date(y, m, 1)), iso(new Date(y, m + 1, 0))];
}
function periodLabel(period, anchor) {
  const [a, b] = periodRange(period, anchor), d = new Date(anchor + 'T12:00:00'), dm = x => `${x.slice(8)}/${x.slice(5, 7)}`;
  if (period === 'day') return `${day(anchor)}, ${dateBR(anchor)}`;
  if (period === 'week') return `${dm(a)} – ${dm(b)}/${b.slice(0, 4)}`;
  if (period === 'fortnight') return `${d.getDate() <= 15 ? '1ª' : '2ª'} quinzena · ${MONTHS_SHORT[d.getMonth()]} ${d.getFullYear()}`;
  if (period === 'year') return String(d.getFullYear());
  return monthLabel(d.getFullYear(), d.getMonth() + 1);
}
function setPeriod(period, anchor = recAnchor || today()) {
  recPeriod = period; recAnchor = anchor;
  const [a, b] = periodRange(period, anchor); $('#from').value = a; $('#to').value = b;
  $$('.chips [data-period]').forEach(c => { const on = c.dataset.period === period; c.classList.toggle('on', on); c.setAttribute('aria-pressed', on); });
  renderRecords();
}
function shiftPeriod(dir) {
  if (recPeriod === 'custom') recPeriod = 'month';
  const d = new Date(recAnchor + 'T12:00:00');
  if (recPeriod === 'day') d.setDate(d.getDate() + dir);
  else if (recPeriod === 'week') d.setDate(d.getDate() + 7 * dir);
  else if (recPeriod === 'fortnight') { if (d.getDate() <= 15) { if (dir > 0) d.setDate(16); else { d.setDate(0); d.setDate(16); } } else { if (dir > 0) { d.setDate(1); d.setMonth(d.getMonth() + 1); } else d.setDate(1); } }
  else if (recPeriod === 'year') d.setFullYear(d.getFullYear() + dir);
  else { d.setDate(1); d.setMonth(d.getMonth() + dir); }
  setPeriod(recPeriod, iso(d));
}
function setRecordMonth(y, m) { setPeriod('month', `${y}-${pad(m)}-01`); }
function filteredRecords() {
  let a = Object.values(S.records).sort((x, y) => y.date.localeCompare(x.date));
  const fr = $('#from').value, to = $('#to').value, st = $('#statusFilter').value;
  if (fr) a = a.filter(r => r.date >= fr); if (to) a = a.filter(r => r.date <= to); if (st) a = a.filter(r => r.status === st);
  return a;
}
function renderRecords() {
  const a = filteredRecords(), fr = $('#from').value, to = $('#to').value;
  const [pa, pb] = recPeriod === 'custom' ? [] : periodRange(recPeriod, recAnchor || today());
  if (recPeriod !== 'custom' && (fr !== pa || to !== pb)) { recPeriod = 'custom'; $$('.chips [data-period]').forEach(c => { c.classList.remove('on'); c.setAttribute('aria-pressed', 'false'); }); }
  const raw = recPeriod === 'custom' ? 'Período personalizado' : periodLabel(recPeriod, recAnchor || today()), label = raw.charAt(0).toUpperCase() + raw.slice(1);
  $('#recMonthLabel').textContent = label;
  const t = today();
  const act = r => `<button type="button" class="icon-btn sm" data-edit="${r.date}" aria-label="Editar registro de ${dateBR(r.date)}" title="Editar">${icon('edit')}</button><button type="button" class="icon-btn sm danger" data-del="${r.date}" aria-label="Excluir registro de ${dateBR(r.date)}" title="Excluir">${icon('trash')}</button>`;
  const cls = r => [isPending(r) ? 'pending' : '', r.date === t ? 'today' : ''].filter(Boolean).join(' ');
  const empty = `<div class="empty-state">${icon('calendar', 'big')}<p>Nenhum registro ${recPeriod === 'custom' ? 'no período' : 'em ' + esc(label)}.</p><button type="button" class="btn secondary sm" data-new="1">${icon('plus')}<span>Novo registro</span></button></div>`;
  $('#rows').innerHTML = a.map(r => `<tr class="${cls(r)}"><td>${dateBR(r.date)}</td><td>${day(r.date)}</td><td>${esc(r.in || '–')}</td><td>${esc(r.lunch || '–')}</td><td>${esc(r.back || '–')}</td><td>${esc(r.out || '–')}</td><td class="num">${fmt(worked(r))}</td><td>${badge(r.status)}</td><td class="just" title="${esc(r.note || '')}">${esc(r.reason || r.note || '')}</td><td class="actions">${act(r)}</td></tr>`).join('')
    || `<tr><td colspan="10">${empty}</td></tr>`;
  $('#mobileRows').innerHTML = a.map(r => `<article class="mobile-card ${cls(r)}"><div class="top"><b>${dateBR(r.date)} · ${day(r.date)}</b>${badge(r.status)}</div><div class="times">${esc(r.in || '--:--')} → ${esc(r.out || '--:--')}<small>${fmt(worked(r))}</small></div>${r.reason || r.note ? `<p class="mjust">${esc(r.reason || r.note)}</p>` : ''}<div class="actions">${act(r)}</div></article>`).join('') || empty;
  const pend = a.filter(isPending).length;
  $('#recordSummary').innerHTML = [['Registros', a.length], ['Total', fmt(a.reduce((s, r) => s + worked(r), 0))], ['Completos', a.filter(r => r.status === 'Trabalhado').length], ['Pendências', pend]]
    .map(([l, v]) => `<article${l === 'Pendências' && pend ? ' class="warn"' : ''}><span>${l}</span><b>${v}</b></article>`).join('');
}
function openRecord(d) {
  const r = d ? S.records[d] || {} : {}, h = S.settings.holidaysAuto && !d ? holidayFor(today()) : null;
  $('#recordTitle').textContent = d ? `Editar ${dateBR(d)}` : 'Novo registro';
  $('#rDate').value = r.date || today(); $('#rDate').disabled = !!d;
  $('#rIn').value = r.in || ''; $('#rLunch').value = r.lunch || ''; $('#rReturn').value = r.back || ''; $('#rOut').value = r.out || '';
  $('#rStatus').value = r.status || (h ? (h.type === 'Feriado nacional' ? 'Feriado' : 'Ponto facultativo') : 'Trabalhado');
  $('#rReason').value = r.reason || (h?.type || ''); $('#rNote').value = r.note || (h?.name || '');
  $('#recordError').textContent = '';
  $('#recordDialog').showModal();
}
function saveRecord(e) {
  e.preventDefault();
  const d = $('#rDate').value, err = m => { $('#recordError').textContent = m; toast(m); };
  const r = { date: d, in: $('#rIn').value, lunch: $('#rLunch').value, back: $('#rReturn').value, out: $('#rOut').value, status: $('#rStatus').value, reason: $('#rReason').value, note: $('#rNote').value.trim(), updatedAt: new Date().toISOString() };
  if (!d) return err('Informe a data.');
  const hasPunch = [r.in, r.lunch, r.back, r.out].some(Boolean);
  if (!hasPunch && !NO_PUNCH.includes(r.status)) return err(`Para "${r.status}" informe ao menos a entrada e a saída.`);
  if (hasPunch && !r.in) return err('Informe o horário de entrada.');
  if (!!r.lunch !== !!r.back) return err('Informe saída e retorno do almoço juntos (ou deixe ambos vazios).');
  if (!ExcelIO.validateOrder(r)) return err('Os horários precisam estar em ordem crescente.');
  if (r.reason === 'Outros' && !r.note) return err('Descreva a justificativa ao escolher "Outros".');
  if (!$('#rDate').disabled && S.records[d] && !confirm(`Já existe registro em ${dateBR(d)}. Substituir?`)) return;
  S.records[d] = r; save(); $('#recordDialog').close(); render(); renderRecords(); report(); toast('Registro salvo.');
}
function deleteRecord(d) {
  const old = S.records[d]; if (!old) return;
  delete S.records[d]; save(); renderRecords(); render(); report();
  toast(`Registro de ${dateBR(d)} excluído.`, { label: 'Desfazer', fn: () => { S.records[d] = old; save(); renderRecords(); render(); report(); toast('Exclusão desfeita.'); } });
}

/* ---------- Relatório mensal (2 páginas) ---------- */
const shortReason = r => { const s = r.reason || r.note || ''; return s.length > 34 ? s.slice(0, 33) + '…' : s; };
function reportPeriod() { const y = +$('#repYear').value || new Date().getFullYear(), m = +$('#repMonth').value || 1; return { y, m, key: `${y}-${pad(m)}`, label: new Date(y, m - 1, 1).toLocaleDateString('pt-BR', { month: 'long', year: 'numeric' }) }; }
function shiftReport(delta) { const p = reportPeriod(), d = new Date(p.y, p.m - 1 + delta, 1); $('#repMonth').value = d.getMonth() + 1; $('#repYear').value = d.getFullYear(); report(); }
function reportData() { const p = reportPeriod(); return Object.values(S.records).filter(r => r.date.startsWith(p.key)).sort((a, b) => a.date.localeCompare(b.date)); }
function reportExtras() { const p = reportPeriod(); return S.extras.filter(x => x.date?.startsWith(p.key)); }
function report() {
  const p = reportPeriod(), a = reportData(), ex = reportExtras();
  const total = a.reduce((s, r) => s + worked(r), 0), extraMin = ex.reduce((s, x) => s + (+x.minutes || 0), 0);
  const counts = { 'Trabalhado': 0, 'Parcial': 0, 'Ausência': 0, 'Feriado': 0, 'Ponto facultativo': 0, 'Folga': 0 };
  a.forEach(r => counts[r.status] = (counts[r.status] || 0) + 1);
  const days = a.filter(expected).length, exp = days * S.settings.daily * 60, pend = a.filter(isPending).length, missing = missingWorkdays(p.y, p.m);
  const person = [S.settings.name, S.settings.contractor].filter(Boolean).join(' · ');
  $('#repTitle').textContent = 'Controle de Horas · ' + p.label;
  $('#repPerson').textContent = person || 'Configure nome e empresa em Ajustes';
  $('#repTotal').textContent = fmt(total);
  $('#consolidatedPeriod').textContent = [p.label, person].filter(Boolean).join(' · ');
  $('#repStats').innerHTML = [['Dias', a.length], ['Completas', counts['Trabalhado']], ['Parciais', counts['Parcial']], ['Ausências', counts['Ausência']], ['Feriados', counts['Feriado']], ['Pendências', pend]]
    .map(([l, v]) => `<div${l === 'Pendências' && v ? ' class="warn"' : ''}><span>${l}</span><b>${v}</b></div>`).join('');
  $('#repRows').innerHTML = a.map(r => `<tr><td>${dateBR(r.date)}</td><td>${day(r.date)}</td><td>${esc(r.in || '-')}</td><td>${esc(r.lunch || '-')}</td><td>${esc(r.back || '-')}</td><td>${esc(r.out || '-')}</td><td>${fmt(worked(r))}</td><td>${esc(r.status)}</td><td>${esc(shortReason(r))}</td></tr>`).join('')
    || '<tr><td colspan="9">Nenhum registro na competência selecionada.</td></tr>';
  const line = (l, v, cls = '') => `<div${cls ? ` class="${cls}"` : ''}><span>${l}</span><b>${v}</b></div>`;
  $('#repSummary').innerHTML = [
    line('Jornada diária', fmt(S.settings.daily * 60)), line('Dias previstos', days), line('Horas previstas', fmt(exp)), line('Horas trabalhadas', fmt(total)),
    line('Horas adicionais', fmt(extraMin)), line('Total com adicionais', fmt(total + extraMin)), line('Saldo', fmt(total - exp), 'total')
  ].join('');
  $('#distribution').innerHTML = Object.entries(counts).map(([k, v]) => line(k, v)).join('') + line('Pendências', pend, pend ? 'warn' : '') + line('Dias úteis sem registro', missing.length, missing.length ? 'warn' : '');
  const occ = a.filter(r => r.reason || r.note || r.status !== 'Trabalhado');
  $('#occurrenceList').innerHTML = (occ.length ? occ.map(r => `<div class="occurrence"><b>${dateBR(r.date)}</b><span>${esc(r.reason || r.status)}</span><span>${esc(r.note || '-')}</span></div>`).join('') : '<p class="muted">Não há ocorrências no período.</p>')
    + (missing.length ? `<p class="missing"><b>Dias úteis sem registro:</b> ${missing.map(dateBR).join(', ')}</p>` : '')
    + (ex.length ? `<p class="missing"><b>Horas adicionais:</b> ${ex.map(x => `${dateBR(x.date)} ${esc(x.start)}–${esc(x.end)} (${esc(x.project || 'adicional')})`).join('; ')}</p>` : '');
  $('#repGenerated').textContent = `Gerado em ${new Date().toLocaleString('pt-BR')} · ${VERSION}`;
}
async function exportReportXlsx(records, extras, fileName, period) {
  const blob = await ExcelIO.build(records, {
    title: 'Controle de Horas RM' + (period ? ' · ' + period : ''), person: [S.settings.name, S.settings.contractor].filter(Boolean).join(' · '), period,
    daily: S.settings.daily, weekends: S.settings.weekends, extras, workedFn: worked, version: VERSION
  });
  download(blob, fileName);
}

/* ---------- CSV ---------- */
function exportCsv(a, name) {
  const rows = [['Data', 'Dia', 'Entrada', 'Saida almoco', 'Retorno almoco', 'Saida', 'Horas', 'Situacao', 'Justificativa', 'Tipo de justificativa'],
    ...[...a].sort((x, z) => x.date.localeCompare(z.date)).map(r => [dateBR(r.date), day(r.date), r.in || '', r.lunch || '', r.back || '', r.out || '', fmt(worked(r)), r.status, r.note || '', r.reason || ''])];
  download(new Blob(['\ufeff' + rows.map(r => r.map(v => '"' + String(v).replaceAll('"', '""') + '"').join(';')).join('\r\n')], { type: 'text/csv;charset=utf-8' }), name);
}

/* ---------- importação ---------- */
function applyImport(res) { res.valid.forEach(r => { const { sourceRow, ...clean } = r; S.records[r.date] = { ...clean, calculatedHours: fmt(worked(r)), updatedAt: new Date().toISOString() }; }); }
function commitImport(res, type) {
  const conflicts = res.valid.filter(r => S.records[r.date]).length;
  const div = res.valid.filter(r => r.importedHours && r.importedHours !== fmt(worked(r)));
  const parts = [`${res.valid.length} válidas`, `${res.invalid.length} rejeitadas`, `${conflicts} já existentes (serão substituídas)`, `${div.length} divergências de horas`];
  if (res.ignored) parts.push(`${res.ignored} linhas de título/resumo ignoradas`);
  const detail = res.invalid.slice(0, 5).map(i => `linha ${i.row}: ${i.reason}`).join('; ') + (res.invalid.length > 5 ? '…' : '');
  const divTxt = div.slice(0, 3).map(r => `${dateBR(r.date)} informado ${r.importedHours} × calculado ${fmt(worked(r))}`).join('; ');
  $('#importResult').innerHTML = `<b>${esc(type)} analisado</b><br>${esc(parts.join(', '))}.${detail ? `<br><small>Rejeitadas — ${esc(detail)}</small>` : ''}${divTxt ? `<br><small>Divergências — ${esc(divTxt)}. Será usado o cálculo pelas batidas.</small>` : ''}`;
  if (!confirm(`${parts.join(', ')}.\n\nImportar usando o cálculo pelas batidas?`)) return;
  applyImport(res); save(); render(); renderRecords(); report();
  toast(`${res.valid.length} registros importados. ${res.invalid.length} linhas rejeitadas.`);
}
function parseBackup(text) {
  const x = JSON.parse(text), d = x.data || x;
  if (!d || typeof d.records !== 'object' || Array.isArray(d.records)) throw Error('Backup JSON inválido.');
  return { x, d, n: Object.keys(d.records).length };
}
function backupFileName() { return `backup-controle-horas-${slug(S.settings.name) ? slug(S.settings.name) + '-' : ''}${today()}.json`; }
function doBackup() {
  S.settings.lastBackup = new Date().toISOString(); save();
  download(new Blob([JSON.stringify({ app: 'Controle de Horas RM', schema: 3, version: VERSION, exportedAt: new Date().toISOString(), data: S }, null, 2)], { type: 'application/json' }), backupFileName());
  backupLabels(); toast('Backup gerado. Guarde o arquivo em local seguro.');
}

/* ---------- Clientes ---------- */
function renderClients() {
  const cl = S.settings.clients || [], def = S.settings.defaultClient;
  $('#clientList').innerHTML = cl.length ? cl.map(c => `<span class="client-chip${c === def ? ' default' : ''}"><button type="button" data-default-client="${esc(c)}" aria-pressed="${c === def}" title="${c === def ? 'Cliente padrão' : 'Definir como padrão'}">${c === def ? '★ ' : ''}${esc(c)}</button><button type="button" class="rm" data-remove-client="${esc(c)}" aria-label="Remover ${esc(c)}">${icon('x')}</button></span>`).join('') : '<span class="muted">Nenhum cliente cadastrado.</span>';
  $('#clientOptions').innerHTML = cl.map(c => `<option value="${esc(c)}"></option>`).join('');
}
function addClient() {
  const c = $('#newClient').value.trim(); if (!c) return toast('Informe o nome do cliente.');
  S.settings.clients = S.settings.clients || [];
  if (S.settings.clients.some(x => x.toLowerCase() === c.toLowerCase())) return toast('Este cliente já está cadastrado.');
  S.settings.clients.push(c); if (!S.settings.defaultClient) S.settings.defaultClient = c;
  $('#newClient').value = ''; save(); renderClients(); toast(`Cliente ${c} adicionado.`);
}

/* ---------- Empresa e Ajustes ---------- */
function validCnpj(v) {
  const n = v.replace(/\D/g, '');
  if (n.length !== 14 || /^(\d)\1+$/.test(n)) return false;
  for (let t = 12; t <= 13; t++) { let s = 0, p = t - 7; for (let i = 0; i < t; i++) { s += +n[i] * p--; if (p < 2) p = 9; } const d = s % 11 < 2 ? 0 : 11 - s % 11; if (d !== +n[t]) return false; }
  return true;
}
const maskCnpj = v => v.replace(/\D/g, '').slice(0, 14).replace(/^(\d{2})(\d)/, '$1.$2').replace(/^(\d{2})\.(\d{3})(\d)/, '$1.$2.$3').replace(/\.(\d{3})(\d)/, '.$1/$2').replace(/(\d{4})(\d)/, '$1-$2');
function cnpjMsg() { const v = $('#cnpj').value, el = $('#cnpjState'); el.className = !v ? '' : validCnpj(v) ? 'ok' : 'bad'; el.textContent = !v ? 'Validação matemática offline.' : validCnpj(v) ? '✓ CNPJ matematicamente válido. Confirme a situação na Receita Federal.' : '✕ CNPJ matematicamente inválido.'; }
function fillCompany() {
  const c = S.company, f = finance();
  $('#cnpj').value = c.cnpj || ''; $('#cnae').value = c.cnae || ''; $('#category').value = c.category || ''; $('#checkedAt').value = c.checkedAt || '';
  $('#finMonth').value = f.competence; $('#finMode').value = f.mode; $('#hourRate').value = f.rate || ''; $('#monthlyValue').value = f.monthly || '';
  $('#finInvoiced').value = f.invoiced || ''; $('#finReceived').value = f.received || ''; $('#proLabore').value = f.proLabore || ''; $('#monthlyCosts').value = f.monthlyCosts || ''; $('#reserveMonths').value = f.reserveMonths ?? 2;
  cnpjMsg();
}
function fillSettings() {
  ['name', 'contractor', 'start', 'end', 'daily', 'state', 'city'].forEach(id => $('#' + id).value = S.settings[id] ?? '');
  $('#weekends').checked = !!S.settings.weekends; $('#holidaysAuto').checked = S.settings.holidaysAuto !== false;
  renderClients();
  $('#shift').value = S.settings.start === '08:00' && S.settings.end === '17:00' ? '8-17' : S.settings.start === '09:00' && S.settings.end === '18:00' ? '9-18' : 'custom';
}
function backupLabels() {
  const lb = S.settings.lastBackup, age = lb ? Math.floor((Date.now() - new Date(lb)) / 86400000) : null;
  const t = !lb ? 'Backup recomendado' : age === 0 ? 'Backup feito hoje' : age === 1 ? 'Backup há 1 dia' : `Backup há ${age} dias`;
  $('#footerBackup').textContent = `Dados locais · ${t}`;
  $('.app-footer').classList.toggle('stale', !lb || age > 7);
}

/* =====================================================================
   Setup inicial · abre uma única vez (até concluir) e após "Restaurar padrões"
   ===================================================================== */
const SU = { step: 1, clients: [], file: null, parsed: null };
const SHIFTS = { '8-17': ['08:00', '17:00', 8], '9-18': ['09:00', '18:00', 8] };
function openSetup() {
  Object.assign(SU, { step: 1, clients: [], file: null, parsed: null });
  $('#setupForm').reset();
  $('#suStart').value = '08:00'; $('#suEnd').value = '17:00'; $('#suDaily').value = 8; populateSetupLocations('SP', 'São Paulo'); $('#suHolidays').checked = true;
  $$('#setup .form-error').forEach(e => e.textContent = ''); $('#suFileInfo').textContent = ''; $('#suFileBox').hidden = true;
  suClients(); suGo(1);
  if (!$('#setup').open) $('#setup').showModal();
  setTimeout(() => $('#suName').focus(), 50);
}
function suGo(n) {
  SU.step = n;
  $$('.setup-step').forEach(s => s.hidden = +s.dataset.step !== n);
  $$('#setupSteps li').forEach(li => { const s = +li.dataset.s; li.classList.toggle('done', s < n); li.classList.toggle('now', s === n); li.setAttribute('aria-current', s === n ? 'step' : 'false'); });
  $('#setupBar').style.width = `${n * 25}%`;
  $('#setupCount').textContent = `Passo ${n} de 4`;
  $('#suBack').hidden = n === 1;
  $('#suNext').innerHTML = n === 4 ? `${icon('check')}<span>Concluir<span class="hide-sm"> e começar</span></span>` : `Continuar${icon('right')}`;
  if (n === 4) suSummary();
  const first = $(`.setup-step[data-step="${n}"]`).querySelector('input:not([type=radio]):not([type=checkbox]), input[type=radio]:checked');
  if (n > 1 && first) setTimeout(() => first.focus(), 30);
}
function suClients() {
  $('#suClients').innerHTML = SU.clients.length ? SU.clients.map((c, i) => `<span class="client-chip${i === 0 ? ' default' : ''}"><button type="button" tabindex="-1">${i === 0 ? '★ ' : ''}${esc(c)}</button><button type="button" class="rm" data-su-rm="${i}" aria-label="Remover ${esc(c)}">${icon('x')}</button></span>`).join('') : '<span class="muted">Nenhum cliente ainda. O primeiro adicionado será o padrão (★).</span>';
}
function suAddClient() {
  const c = $('#suClient').value.trim(); if (!c) return;
  if (!SU.clients.some(x => x.toLowerCase() === c.toLowerCase())) SU.clients.push(c);
  $('#suClient').value = ''; suClients(); $('#suClient').focus();
}
function suData() {
  return {
    name: $('#suName').value.trim(), start: $('#suStart').value, end: $('#suEnd').value, daily: +$('#suDaily').value, weekends: $('#suWeekends').checked,
    contractor: $('#suContractor').value.trim(), clients: [...SU.clients], defaultClient: SU.clients[0] || '',
    state: $('#suState').value.trim().toUpperCase(), city: $('#suCity').value.trim(), holidaysAuto: $('#suHolidays').checked
  };
}
function suValidate(n) {
  const d = suData(), err = (id, m) => { $(id).textContent = m; return false; };
  $$('#setup .form-error').forEach(e => e.textContent = '');
  if (n === 1 && d.name.length < 2) { $('#suName').focus(); return err('#suErr1', 'Informe seu nome para continuar.'); }
  if (n === 2) {
    if (!d.start || !d.end || mins(d.end) <= mins(d.start)) return err('#suErr2', 'O fim da escala deve ser depois do início.');
    if (!(d.daily > 0 && d.daily <= 16)) return err('#suErr2', 'Horas previstas por dia devem estar entre 0,25 e 16.');
  }
  if (n === 4) {
    const mode = $('input[name=suStartMode]:checked').value;
    if (mode !== 'zero' && !SU.parsed) return err('#suErr4', mode === 'backup' ? 'Selecione o arquivo de backup (.json) ou escolha "Começar do zero".' : 'Selecione uma planilha válida (.xlsx ou .csv) ou escolha "Começar do zero".');
  }
  return true;
}
function suSummary() {
  const d = suData();
  const rows = [['Nome', d.name], ['Escala', `${d.start}–${d.end} · ${String(d.daily).replace('.', ',')} h/dia${d.weekends ? ' · inclui fins de semana' : ''}`], ['Empresa contratante', d.contractor || '—'], ['Clientes', d.clients.length ? d.clients.join(', ') : '—'], ['Local', [d.city, d.state].filter(Boolean).join(' / ') || '—'], ['Feriados nacionais', d.holidaysAuto ? 'Sugerir automaticamente' : 'Não sugerir']];
  $('#suSummary').innerHTML = rows.map(([k, v]) => `<div><dt>${k}</dt><dd>${esc(v)}</dd></div>`).join('');
}
async function suPickFile(f) {
  SU.file = f; SU.parsed = null; $('#suErr4').textContent = '';
  if (!f) { $('#suFileInfo').textContent = ''; return; }
  const mode = $('input[name=suStartMode]:checked').value;
  try {
    if (mode === 'backup') {
      if (!/\.json$/i.test(f.name)) throw Error('Selecione um arquivo .json gerado por esta ferramenta.');
      const b = parseBackup(await f.text()); SU.parsed = { kind: 'backup', ...b };
      $('#suFileInfo').innerHTML = `<b>${esc(f.name)}</b> · ${b.n} registros${b.x.exportedAt ? ` · gerado em ${esc(new Date(b.x.exportedAt).toLocaleString('pt-BR'))}` : ''}.<br><small>As configurações do backup substituirão as informadas nos passos anteriores.</small>`;
    } else {
      const res = /\.xlsx$/i.test(f.name) ? await ExcelIO.parse(f) : ExcelIO.parseCsv(await f.text(), f.name);
      SU.parsed = { kind: 'sheet', res };
      $('#suFileInfo').innerHTML = `<b>${esc(f.name)}</b> · ${res.valid.length} registros válidos${res.invalid.length ? `, ${res.invalid.length} rejeitados` : ''}${res.ignored ? `, ${res.ignored} linhas de título ignoradas` : ''}. As horas serão recalculadas pelas batidas.`;
    }
  } catch (e) { SU.parsed = null; $('#suFileInfo').textContent = ''; $('#suErr4').textContent = e.message || 'Arquivo inválido.'; }
}
function finishSetup() {
  const mode = $('input[name=suStartMode]:checked').value, d = suData();
  if (mode === 'backup' && SU.parsed?.kind === 'backup') {
    S = fromData(SU.parsed.d);
  } else {
    S = emptyState();
    S.settings = { ...DEFAULT_SETTINGS, ...d, theme: S.settings.theme };
    if (mode === 'sheet' && SU.parsed?.kind === 'sheet') applyImport(SU.parsed.res);
  }
  S.settings.setupDone = true; S.settings.setupAt = new Date().toISOString();
  save(); $('#setup').close();
  fillSettings(); applySidebar(); render(); report(); setPeriod('month', today()); show('home');
  const n = Object.keys(S.records).length;
  toast(`Tudo pronto${S.settings.name ? ', ' + S.settings.name.split(' ')[0] : ''}!${n ? ` ${n} registros carregados.` : ' Bom trabalho.'}`);
}

/* =====================================================================
   Restaurar padrões · apaga todos os dados e oferece sair ou iniciar o setup
   ===================================================================== */
function openReset() {
  $('#resetCount').textContent = Object.keys(S.records).length;
  $('#resetConfirm').value = ''; $('#resetGo').disabled = true;
  $('#resetDialog').showModal(); setTimeout(() => $('#resetConfirm').focus(), 30);
}
function doReset(e) {
  e.preventDefault();
  if ($('#resetConfirm').value.trim().toUpperCase() !== 'APAGAR') return;
  localStorage.removeItem(KEY);
  S = emptyState();
  $('#resetDialog').close();
  document.documentElement.dataset.theme = 'light'; applySidebar(); render(); report(); fillSettings();
  $('#resetDone').showModal();
}
/** "Sair": tenta fechar a janela; se o navegador não permitir, mostra a tela de encerramento. */
function exitApp() {
  $('#resetDone').close();
  try { window.close(); } catch { /* navegadores só fecham janelas abertas por script */ }
  setTimeout(() => { if (!window.closed) $('#byeScreen').showModal(); }, 150);
}

/* ---------- Ajuda e links ---------- */
const services = [
  ['Receita Federal', 'Consultar CNPJ', 'https://solucoes.receita.fazenda.gov.br/servicos/cnpjreva/Cnpjreva_Solicitacao.asp'],
  ['Simples Nacional', 'Consulta e serviços', 'https://www8.receita.fazenda.gov.br/SimplesNacional/'],
  ['DAS MEI', 'Emitir guia mensal no PGMEI', 'https://www.gov.br/pt-br/servicos/emitir-das-para-pagamento-de-tributos-do-mei'],
  ['DASN-SIMEI / MAED', 'Declaração anual e multa por atraso', 'https://www.gov.br/pt-br/noticias/financas-impostos-e-gestao-publica/2022/07/mei-pode-regularizar-atraso-na-entrega-da-dasn-simei'],
  ['NFS-e Nacional', 'Emitir nota fiscal de serviço', 'https://www.gov.br/pt-br/servicos/emitir-nota-fiscal-de-servico-eletronica'],
  ['Prefeitura de São Paulo', 'Nota Fiscal Paulistana', 'https://nfe.prefeitura.sp.gov.br/login.aspx'],
  ['Sebrae', 'Conteúdo para empreendedores', 'https://sebrae.com.br/']
];
const faqs = [
  ['Como funcionam os feriados?', 'Feriados nacionais e datas móveis são sugeridos offline ao criar um registro. Pontos facultativos nunca são aplicados silenciosamente. Feriados estaduais e municipais devem ser confirmados manualmente.'],
  ['A planilha importada controla o cálculo das horas?', 'Não. A ferramenta recalcula as horas pelas batidas. O valor da coluna Horas é usado apenas para apontar divergências antes da importação.'],
  ['Quais arquivos posso importar?', 'XLSX e CSV com as colunas Data e Entrada/Saída. Situações com ou sem acento são aceitas (ex.: Ausencia). Linhas de título e resumo são ignoradas. TXT não é aceito.'],
  ['O que conta como pendência?', 'Batidas incompletas (sem entrada ou saída, ou almoço sem retorno) e registros Parciais ou de Ausência sem justificativa. Feriados e ausências justificadas não são pendências.'],
  ['Como gerar PDF?', 'Em Relatório mensal escolha o mês e clique em Gerar PDF. Selecione "Salvar como PDF", orientação paisagem e desative cabeçalhos e rodapés do navegador. O documento tem 2 páginas: folha de ponto e consolidado.'],
  ['Como é o Excel exportado?', 'Três abas (Controle de Horas, Consolidado e Horas adicionais), com o logo RM à esquerda e título centralizado. As horas e o consolidado são fórmulas: se você corrigir um horário no Excel, os totais se atualizam.'],
  ['Como ver por dia, semana, quinzena ou ano?', 'Em Registros, use os botões Dia, Semana, Quinzena, Mês e Ano. As setas ‹ › avançam na unidade escolhida, e Excel/CSV exportam exatamente o período exibido.'],
  ['Excluí um registro por engano. E agora?', 'Logo após excluir, use o botão Desfazer no aviso (disponível por 6 segundos). Depois disso, restaure um backup ou registre novamente.'],
  ['Como refaço a configuração inicial?', 'Em Ajustes, use Restaurar padrões. Todos os dados deste navegador são apagados (faça um backup antes). Em seguida, escolha Iniciar setup ou Sair; se sair, o setup abre automaticamente na próxima vez.'],
  ['Outra pessoa pode usar no mesmo computador?', 'A ferramenta é de uso individual. Para outra pessoa, o ideal é usar outro perfil do navegador (Edge/Chrome) ou outro computador, onde ela fará o próprio setup.'],
  ['Existem atalhos de teclado?', 'Sim, no computador: P bate o ponto (na tela Hoje), N abre um novo registro e R abre o Relatório mensal. Os atalhos não funcionam enquanto você digita em um campo.'],
  ['Como usar no celular e no computador?', 'Faça o backup em Dados e backup em um dispositivo e restaure no outro. Os dados não são sincronizados automaticamente.'],
  ['A aplicação calcula impostos?', 'Não. A visão financeira é apenas gerencial e informativa.']
];
function help(q = '') {
  q = q.toLowerCase().trim();
  const sv = services.filter(x => x.join(' ').toLowerCase().includes(q)), fq = faqs.filter(x => x.join(' ').toLowerCase().includes(q));
  $('#services').innerHTML = sv.map(x => `<a class="service" href="${x[2]}" target="_blank" rel="noopener"><em>${esc(x[0])}</em><h3>${esc(x[1])}</h3><span>Abrir serviço oficial ${icon('external')}</span></a>`).join('');
  $('#faq').innerHTML = fq.map((x, i) => `<div class="faq"><button type="button" aria-expanded="false" aria-controls="faq${i}">${esc(x[0])}${icon('right', 'chev')}</button><p id="faq${i}">${esc(x[1])}</p></div>`).join('') || '<p class="muted">Nenhum resultado para a pesquisa.</p>';
}

/* ---------- inicialização ---------- */
function init() {
  load();
  const n = new Date();
  $('#dateLabel').textContent = n.toLocaleDateString('pt-BR', { weekday: 'short', day: '2-digit', month: 'short', year: 'numeric' }).replace(/\./g, '');
  const tick = () => $('#clock').textContent = new Date().toLocaleTimeString('pt-BR'); tick(); setInterval(tick, 1000);
  $('#repMonth').innerHTML = [...Array(12)].map((_, i) => `<option value="${i + 1}"${i === n.getMonth() ? ' selected' : ''}>${new Date(2020, i).toLocaleDateString('pt-BR', { month: 'long' })}</option>`).join('');
  $('#repYear').value = n.getFullYear();
  recAnchor = today(); [$('#from').value, $('#to').value] = periodRange('month', recAnchor);
  $$('.version').forEach(e => e.textContent = VERSION);
  $('#footerLinks').innerHTML = PROFILE_LINKS.map(([l, u]) => `<a href="${u}" target="_blank" rel="noopener">${esc(l)}</a>`).join('') + '<button type="button" class="link" data-go="help">Ajuda</button>';

  // navegação
  $$('[data-view]').forEach(b => b.addEventListener('click', () => show(b.dataset.view)));
  document.addEventListener('click', e => { const b = e.target.closest('[data-go]'); if (!b) return; b.dataset.go === 'more' ? $('#moreSheet').showModal() : show(b.dataset.go); });
  $('#collapse').addEventListener('click', () => { S.settings.sidebar = S.settings.sidebar === 'collapsed' ? 'expanded' : 'collapsed'; save(); applySidebar(); });
  applySidebar();

  // header: borda/desfoque ao rolar e "Bater ponto" quando o botão principal sai da tela
  const topbar = $('.topbar');
  const onScroll = () => {
    topbar.classList.toggle('scrolled', scrollY > 4);
    const v = $('#mainPunch').getBoundingClientRect().bottom > topbar.offsetHeight;
    if (v !== heroVisible) { heroVisible = v; headerActions(); }
  };
  addEventListener('scroll', onScroll, { passive: true }); addEventListener('resize', onScroll);

  // ponto
  $('#mainPunch').addEventListener('click', punch);
  $('#headerPunch').addEventListener('click', punch);
  $('#mobilePunch').addEventListener('click', () => { show('home'); punch(); });
  $('#theme').addEventListener('click', () => {
    const html = document.documentElement; html.classList.add('theme-anim');
    S.settings.theme = S.settings.theme === 'light' ? 'dark' : 'light'; save(); render();
    setTimeout(() => html.classList.remove('theme-anim'), 260);
  });

  // registros
  $('#recPrev').addEventListener('click', () => shiftPeriod(-1));
  $('#recNext').addEventListener('click', () => shiftPeriod(1));
  $$('.chips [data-period]').forEach(c => c.addEventListener('click', () => setPeriod(c.dataset.period, recPeriod === 'custom' ? ($('#from').value || today()) : recAnchor)));
  ['#from', '#to', '#statusFilter'].forEach(s => $(s).addEventListener('change', renderRecords));
  $('#recCsv').addEventListener('click', () => exportCsv(filteredRecords(), `controle-horas-${$('#from').value}_a_${$('#to').value}.csv`));
  $('#recXlsx').addEventListener('click', () => { const fr = $('#from').value, to = $('#to').value; exportReportXlsx(filteredRecords(), S.extras.filter(x => (!fr || x.date >= fr) && (!to || x.date <= to)), `controle-horas-${fr}_a_${to}.xlsx`, $('#recMonthLabel').textContent); });
  $('#manual').addEventListener('click', () => openRecord());
  const rowAction = e => { const b = e.target.closest('button'); if (!b) return; if (b.dataset.edit) openRecord(b.dataset.edit); if (b.dataset.del) deleteRecord(b.dataset.del); if (b.dataset.new) openRecord(); };
  $('#rows').addEventListener('click', rowAction); $('#mobileRows').addEventListener('click', rowAction);
  $('#recordForm').addEventListener('submit', saveRecord);
  $$('.close, .close-txt').forEach(b => b.addEventListener('click', () => b.closest('dialog').close()));
  $$('dialog:not(.locked)').forEach(d => d.addEventListener('click', e => { if (e.target === d) d.close(); }));
  $('#rDate').addEventListener('change', e => {
    if (!S.settings.holidaysAuto) return;
    const h = holidayFor(e.target.value);
    if (h) { $('#rReason').value = h.type; $('#rNote').value = h.name; $('#rStatus').value = h.type === 'Feriado nacional' ? 'Feriado' : 'Ponto facultativo'; ['#rIn', '#rLunch', '#rReturn', '#rOut'].forEach(s => $(s).value = ''); toast(h.type === 'Ponto facultativo' ? `${h.name}: ponto facultativo detectado. Confirme se se aplica.` : `${h.name} detectado.`); }
  });

  // horas adicionais
  $('#addExtra').addEventListener('click', () => { $('#eDate').value = today(); $('#eStart').value = ''; $('#eEnd').value = ''; $('#eProject').value = S.settings.defaultClient || ''; $('#eBill').checked = false; $('#extraDialog').showModal(); });
  $('#extraForm').addEventListener('submit', e => {
    e.preventDefault();
    const a = $('#eStart').value, b = $('#eEnd').value;
    if (!$('#eDate').value || !a || !b || mins(b) <= mins(a)) return toast('Informe data, início e fim válidos (fim depois do início).');
    S.extras.push({ id: Date.now(), date: $('#eDate').value, start: a, end: b, minutes: mins(b) - mins(a), project: $('#eProject').value.trim(), bill: $('#eBill').checked });
    save(); $('#extraDialog').close(); render(); report(); toast('Hora adicional registrada.');
  });
  $('#extraList').addEventListener('click', e => {
    const id = e.target.closest('[data-del-extra]')?.dataset.delExtra; if (!id) return;
    const old = S.extras.find(x => String(x.id) === id); S.extras = S.extras.filter(x => String(x.id) !== id); save(); render(); report();
    toast('Hora adicional excluída.', { label: 'Desfazer', fn: () => { S.extras.push(old); save(); render(); report(); } });
  });

  // relatório
  $('#repMonth').addEventListener('change', report); $('#repYear').addEventListener('input', report);
  $('#repPrev').addEventListener('click', () => shiftReport(-1)); $('#repNext').addEventListener('click', () => shiftReport(1));
  $('#printBtn').addEventListener('click', () => { report(); window.print(); });
  window.addEventListener('beforeprint', report);
  $('#reportCsv').addEventListener('click', () => exportCsv(reportData(), `controle-horas-${reportPeriod().key}.csv`));
  $('#reportXlsx').addEventListener('click', () => { const p = reportPeriod(); exportReportXlsx(reportData(), reportExtras(), `controle-horas-${p.key}.xlsx`, p.label); });

  // empresa, ajustes e clientes
  $('#companyForm').addEventListener('submit', e => { e.preventDefault(); if ($('#cnpj').value && !validCnpj($('#cnpj').value)) return toast('CNPJ inválido. Confira os dígitos.'); S.company = { cnpj: $('#cnpj').value, cnae: $('#cnae').value.trim(), category: $('#category').value, checkedAt: $('#checkedAt').value }; save(); toast('Dados da empresa salvos.'); });
  $('#cnpj').addEventListener('input', e => { e.target.value = maskCnpj(e.target.value); cnpjMsg(); });
  $('#financeForm').addEventListener('submit', e => {
    e.preventDefault(); const k = $('#finMonth').value || today().slice(0, 7);
    S.finance[k] = { competence: k, mode: $('#finMode').value, rate: +$('#hourRate').value || 0, monthly: +$('#monthlyValue').value || 0, invoiced: +$('#finInvoiced').value || 0, received: +$('#finReceived').value || 0, proLabore: +$('#proLabore').value || 0, monthlyCosts: +$('#monthlyCosts').value || 0, reserveMonths: +$('#reserveMonths').value || 0 };
    save(); renderFinance(); toast('Visão financeira salva.');
  });
  $('#settingsForm').addEventListener('submit', e => {
    e.preventDefault();
    if (mins($('#end').value) <= mins($('#start').value)) return toast('O fim da escala deve ser depois do início.');
    const daily = +$('#daily').value; if (!(daily > 0 && daily <= 16)) return toast('Horas previstas por dia devem estar entre 0,25 e 16.');
    S.settings = { ...S.settings, name: $('#name').value.trim(), contractor: $('#contractor').value.trim(), start: $('#start').value, end: $('#end').value, daily, weekends: $('#weekends').checked, state: $('#state').value.toUpperCase(), city: $('#city').value.trim(), holidaysAuto: $('#holidaysAuto').checked };
    save(); render(); toast('Ajustes salvos.');
  });
  $('#shift').addEventListener('change', e => { const p = SHIFTS[e.target.value]; if (p) { $('#start').value = p[0]; $('#end').value = p[1]; } });
  $('#addClient').addEventListener('click', addClient);
  $('#newClient').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); addClient(); } });
  $('#clientList').addEventListener('click', e => {
    const d = e.target.closest('[data-default-client]'), r = e.target.closest('[data-remove-client]');
    if (d) { S.settings.defaultClient = d.dataset.defaultClient; save(); renderClients(); toast(`${d.dataset.defaultClient} definido como cliente padrão.`); }
    if (r) { const c = r.dataset.removeClient, list = [...S.settings.clients], def = S.settings.defaultClient;
      S.settings.clients = list.filter(x => x !== c); if (def === c) S.settings.defaultClient = S.settings.clients[0] || ''; save(); renderClients();
      toast(`Cliente ${c} removido.`, { label: 'Desfazer', fn: () => { S.settings.clients = list; S.settings.defaultClient = def; save(); renderClients(); } }); }
  });
  fillSettings();

  // restaurar padrões
  $('#resetOpen').addEventListener('click', openReset);
  $('#resetConfirm').addEventListener('input', e => { $('#resetGo').disabled = e.target.value.trim().toUpperCase() !== 'APAGAR'; });
  $('#resetForm').addEventListener('submit', doReset);
  $('#resetBackup').addEventListener('click', doBackup);
  $('#resetSetup').addEventListener('click', () => { $('#resetDone').close(); openSetup(); });
  $('#resetExit').addEventListener('click', exitApp);
  $('#byeSetup').addEventListener('click', () => { $('#byeScreen').close(); openSetup(); });
  ['#setup', '#resetDone', '#byeScreen'].forEach(s => $(s).addEventListener('cancel', e => e.preventDefault()));

  // setup
  $('#setupForm').addEventListener('submit', e => { e.preventDefault(); if (!suValidate(SU.step)) return; SU.step < 4 ? suGo(SU.step + 1) : finishSetup(); });
  $('#suBack').addEventListener('click', () => suGo(Math.max(1, SU.step - 1)));
  $$('input[name=suShift]').forEach(r => r.addEventListener('change', () => { const p = SHIFTS[r.value]; if (p) { $('#suStart').value = p[0]; $('#suEnd').value = p[1]; $('#suDaily').value = p[2]; } }));
  ['#suStart', '#suEnd', '#suDaily'].forEach(s => $(s).addEventListener('input', () => { $('input[name=suShift][value=custom]').checked = true; }));
  $('#suState').addEventListener('change', e => populateSetupCities(e.target.value, STATE_CAPITALS[e.target.value]));
  $('#suAddClient').addEventListener('click', suAddClient);
  $('#suClient').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); suAddClient(); } });
  $('#suClients').addEventListener('click', e => { const b = e.target.closest('[data-su-rm]'); if (b) { SU.clients.splice(+b.dataset.suRm, 1); suClients(); } });
  $$('input[name=suStartMode]').forEach(r => r.addEventListener('change', () => {
    const m = r.value; $('#suFileBox').hidden = m === 'zero'; SU.parsed = null; SU.file = null; $('#suFile').value = ''; $('#suFileInfo').textContent = ''; $('#suErr4').textContent = '';
    $('#suFile').accept = m === 'backup' ? '.json,application/json' : '.xlsx,.csv,text/csv';
    $('#suFileLabel').textContent = m === 'backup' ? 'Selecionar backup (.json)' : 'Selecionar planilha (.xlsx ou .csv)';
  }));
  $('#suFile').addEventListener('change', e => suPickFile(e.target.files[0]));

  // dados e backup
  $('#backup').addEventListener('click', doBackup);
  $('#restore').addEventListener('change', async e => {
    try {
      const { x, d, n } = parseBackup(await e.target.files[0].text());
      if (!confirm(`Backup com ${n} registros${x.exportedAt ? ` de ${new Date(x.exportedAt).toLocaleString('pt-BR')}` : ''}. Ele substituirá os dados deste dispositivo. Continuar?`)) return;
      S = fromData(d); S.settings.setupDone = true;
      save(); fillSettings(); applySidebar(); render(); report(); toast(`Backup restaurado: ${n} registros.`);
    } catch { toast('Backup JSON inválido. Nenhum dado foi alterado.'); }
    finally { e.target.value = ''; }
  });
  const importHandler = (fn, type) => async e => {
    const f = e.target.files[0]; if (!f) return;
    try { commitImport(await fn(f), type); }
    catch (err) { $('#importResult').innerHTML = `<b class="bad">${esc(err.message)}</b>`; toast(err.message); }
    finally { e.target.value = ''; }
  };
  $('#importXlsx').addEventListener('change', importHandler(f => ExcelIO.parse(f), 'XLSX'));
  $('#importCsv').addEventListener('change', importHandler(async f => ExcelIO.parseCsv(await f.text(), f.name), 'CSV'));
  $('#allXlsx').addEventListener('click', () => exportReportXlsx(Object.values(S.records), S.extras, `controle-horas-completo-${today()}.xlsx`, 'Histórico completo'));
  $('#allCsv').addEventListener('click', () => exportCsv(Object.values(S.records), `controle-horas-completo-${today()}.csv`));
  $('#templateCsv').addEventListener('click', () => exportCsv([{ date: today(), in: '08:00', lunch: '12:00', back: '13:00', out: '17:00', status: 'Trabalhado', reason: '', note: 'Linha de exemplo: substitua ou apague' }], 'modelo-controle-horas.csv'));

  // ajuda
  $('#helpSearch').addEventListener('input', e => help(e.target.value));
  $('#faq').addEventListener('click', e => { const b = e.target.closest('.faq button'); if (!b) return; const open = b.parentElement.classList.toggle('open'); b.setAttribute('aria-expanded', open); });

  // atalhos de teclado (desktop): P = bater ponto, N = novo registro, R = relatório
  document.addEventListener('keydown', e => {
    if (e.ctrlKey || e.metaKey || e.altKey || e.repeat) return;
    if (e.target.closest('input, select, textarea, [contenteditable]') || document.querySelector('dialog[open]')) return;
    const k = e.key.toLowerCase();
    if (k === 'p' && currentView === 'home') { e.preventDefault(); punch(); }
    else if (k === 'n') { e.preventDefault(); openRecord(); }
    else if (k === 'r') { e.preventDefault(); show('reports'); }
  });

  help(); render(); report(); show('home');
  if (!S.settings.setupDone) openSetup();
}
init();
