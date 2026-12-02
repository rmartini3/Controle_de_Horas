/* =====================================================================
   Controle de Horas RM · Módulo Excel (leitura e geração de XLSX) · v1.0
   Sem dependências externas além do JSZip local (js/vendor/jszip.min.js)
   e do logo embutido (js/logo.js).
   ===================================================================== */
const ExcelIO = (() => {
  'use strict';

  /* ---------- utilidades ---------- */
  const norm = s => String(s ?? '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim();
  const xml = s => String(s ?? '')
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const col = n => { let s = ''; while (n) { n--; s = String.fromCharCode(65 + n % 26) + s; n = Math.floor(n / 26); } return s; };
  const toMin = t => t ? t.split(':').reduce((a, v, i) => a + (i ? +v : +v * 60), 0) : 0;
  const hhmm = m => `${String(Math.floor(m / 60)).padStart(2, '0')}:${String(Math.round(m % 60)).padStart(2, '0')}`;

  /** Situações oficiais aceitas pela aplicação (com ou sem acento na origem). */
  const STATUS = { 'trabalhado': 'Trabalhado', 'parcial': 'Parcial', 'ausencia': 'Ausência', 'feriado': 'Feriado', 'ponto facultativo': 'Ponto facultativo', 'folga': 'Folga' };
  const normStatus = s => STATUS[norm(s)] || (String(s ?? '').trim() ? String(s).trim() : 'Trabalhado');
  /** Situações que podem não ter batidas. */
  const NO_PUNCH = ['Feriado', 'Ausência', 'Folga', 'Ponto facultativo'];

  /** Converte qualquer representação de horário para "HH:MM" (ou ''). */
  const toTime = v => {
    if (v === null || v === undefined || v === '') return '';
    if (typeof v === 'number') {
      if (v < 0 || v >= 1) return '';
      const m = Math.round(v * 1440);
      return hhmm(m % 1440);
    }
    const q = String(v).match(/(\d{1,2}):(\d{2})/);
    return q && +q[1] < 24 && +q[2] < 60 ? `${q[1].padStart(2, '0')}:${q[2]}` : '';
  };

  /** Coluna "Horas" informada: aceita duração Excel (fração do dia), horas decimais (8, 7,5) ou "HH:MM". */
  const toDuration = v => {
    if (v === null || v === undefined || v === '') return '';
    if (typeof v === 'number') return v < 1 ? hhmm(Math.round(v * 1440)) : hhmm(Math.round(v * 60));
    const s = String(v).trim();
    const q = s.match(/^(\d{1,3}):(\d{2})/);
    if (q) return `${q[1].padStart(2, '0')}:${q[2]}`;
    const d = parseFloat(s.replace(',', '.'));
    return isNaN(d) ? '' : hhmm(Math.round(d * 60));
  };

  /** Converte data (serial Excel, dd/mm/aaaa ou aaaa-mm-dd) para ISO aaaa-mm-dd; '' se não for data. */
  const toISODate = v => {
    if (typeof v === 'number' && v > 20000 && v < 80000) return new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000).toISOString().slice(0, 10);
    const s = String(v ?? '').trim();
    let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
    m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? `${m[1]}-${m[2]}-${m[3]}` : '';
  };
  const validISO = d => { if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return false; const x = new Date(d + 'T12:00:00'); return !isNaN(x) && x.toISOString().slice(0, 10) === d; };

  /** Horários em ordem crescente (entrada ≤ almoço ≤ retorno ≤ saída). */
  function validateOrder(r) {
    const a = [r.in, r.lunch, r.back, r.out].filter(Boolean).map(toMin);
    return !a.some((x, i) => i && x < a[i - 1]);
  }

  /** Mapeia cabeçalhos conhecidos para campos internos. */
  function fieldFor(h) {
    if (h === 'data') return 'date';
    if (h === 'entrada') return 'in';
    if (h === 'saida almoco' || h === 'almoco') return 'lunch';
    if (h === 'retorno almoco' || h === 'entrada almoco' || h === 'retorno') return 'back';
    if (h === 'saida') return 'out';
    if (h === 'horas') return 'importedHours';
    if (h === 'situacao') return 'status';
    if (h === 'tipo de justificativa' || h === 'tipo justificativa' || h === 'tipo') return 'reason';
    if (h === 'justificativa' || h === 'detalhes') return 'note';
    return null;
  }

  /**
   * Validação comum (XLSX e CSV). Linhas sem data e sem batidas (títulos, resumos) são ignoradas;
   * linhas com conteúdo de ponto mas inválidas são rejeitadas com motivo.
   */
  function validateRows(rawRows) {
    const valid = [], invalid = []; let ignored = 0;
    rawRows.forEach(({ row, line }) => {
      const r = {
        date: toISODate(row.date), in: toTime(row.in), lunch: toTime(row.lunch), back: toTime(row.back), out: toTime(row.out),
        status: normStatus(row.status), reason: String(row.reason ?? '').trim(), note: String(row.note ?? '').trim(),
        importedHours: toDuration(row.importedHours), sourceRow: line
      };
      const hasPunch = [r.in, r.lunch, r.back, r.out].some(Boolean);
      if (!r.date) {
        if (hasPunch && String(row.date ?? '').trim()) invalid.push({ row: line, reason: 'Data inválida' });
        else ignored++;
        return;
      }
      if (!validISO(r.date)) return invalid.push({ row: line, reason: 'Data inexistente' });
      if (!hasPunch && !NO_PUNCH.includes(r.status)) return invalid.push({ row: line, reason: 'Sem batidas e sem situação que justifique' });
      if (!validateOrder(r)) return invalid.push({ row: line, reason: 'Horários fora de ordem' });
      valid.push(r);
    });
    const byDate = new Map(); valid.forEach(r => byDate.set(r.date, r));
    return { valid: [...byDate.values()], invalid, ignored, duplicated: valid.length - byDate.size, total: valid.length + invalid.length };
  }

  /* ---------- Leitura XLSX ---------- */
  async function parse(file) {
    if (!file || !/\.xlsx$/i.test(file.name)) throw Error('Arquivo recusado: selecione um arquivo .xlsx.');
    let z;
    try { z = await JSZip.loadAsync(await file.arrayBuffer()); } catch { throw Error('Arquivo recusado: não é um XLSX válido ou está corrompido.'); }
    if (!z.file('xl/workbook.xml')) throw Error('Arquivo recusado: estrutura interna do Excel não encontrada.');
    const dom = async p => new DOMParser().parseFromString(await z.file(p).async('text'), 'application/xml');

    let shared = [];
    if (z.file('xl/sharedStrings.xml')) shared = [...(await dom('xl/sharedStrings.xml')).querySelectorAll('si')].map(si => [...si.querySelectorAll('t')].map(t => t.textContent).join(''));
    const wb = await dom('xl/workbook.xml'), rels = await dom('xl/_rels/workbook.xml.rels');
    const sheet = wb.querySelector('sheet');
    if (!sheet) throw Error('Arquivo recusado: a pasta de trabalho não possui planilha.');
    const rid = sheet.getAttribute('r:id') || sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    const target = [...rels.querySelectorAll('Relationship')].find(x => x.getAttribute('Id') === rid)?.getAttribute('Target') || 'worksheets/sheet1.xml';
    const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
    if (!z.file(path)) throw Error('Arquivo recusado: a primeira planilha não pôde ser lida.');

    const rows = [...(await dom(path)).querySelectorAll('sheetData row')].map(row => {
      const o = { _line: +row.getAttribute('r') };
      row.querySelectorAll('c').forEach(c => {
        const k = c.getAttribute('r').match(/[A-Z]+/)[0], t = c.getAttribute('t');
        let v = c.querySelector('v')?.textContent ?? '';
        if (t === 's') v = shared[+v] ?? '';
        else if (t === 'inlineStr') v = c.querySelector('is t')?.textContent ?? '';
        else if (t === 'str' || t === 'e') v = v;
        else if (v !== '' && !isNaN(v)) v = +v;
        o[k] = v;
      });
      return o;
    });

    const hi = rows.findIndex(r => { const vals = Object.values(r).map(norm); return vals.includes('data') && vals.some(v => v.includes('entrada') || v === 'saida'); });
    if (hi < 0) throw Error('Arquivo recusado: cabeçalho de controle de ponto não reconhecido (são obrigatórias as colunas Data e Entrada/Saída).');
    const map = {};
    Object.entries(rows[hi]).forEach(([k, v]) => { if (k !== '_line') { const f = fieldFor(norm(v)); if (f && !Object.values(map).includes(f)) map[k] = f; } });
    if (!Object.values(map).includes('date') || !Object.values(map).some(f => ['in', 'lunch', 'back', 'out'].includes(f)))
      throw Error('Arquivo recusado: são obrigatórias a coluna Data e ao menos uma coluna de batida.');

    const raw = rows.slice(hi + 1).map(r => { const row = {}; for (const [k, f] of Object.entries(map)) row[f] = r[k]; return { row, line: r._line }; });
    const res = validateRows(raw);
    if (!res.valid.length) throw Error('Arquivo recusado: nenhuma linha válida de controle de ponto foi encontrada.');
    return res;
  }

  /* ---------- Leitura CSV ---------- */
  function splitCsvLine(line, sep) {
    const out = []; let cur = '', q = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (q) { if (ch === '"' && line[i + 1] === '"') { cur += '"'; i++; } else if (ch === '"') q = false; else cur += ch; }
      else if (ch === '"') q = true; else if (ch === sep) { out.push(cur); cur = ''; } else cur += ch;
    }
    out.push(cur); return out;
  }
  function parseCsv(text, fileName = '') {
    if (fileName && !/\.csv$/i.test(fileName)) throw Error('Arquivo recusado: selecione um arquivo .csv (arquivos TXT não são aceitos).');
    const lines = String(text).replace(/^\ufeff/, '').split(/\r?\n/).filter(l => l.trim());
    if (!lines.length) throw Error('Arquivo recusado: CSV vazio.');
    const sep = lines[0].includes(';') ? ';' : ',';
    const head = splitCsvLine(lines[0], sep).map(norm);
    const map = {}; head.forEach((h, i) => { const f = fieldFor(h); if (f && !Object.values(map).includes(f)) map[i] = f; });
    if (!Object.values(map).includes('date') || !Object.values(map).some(f => ['in', 'lunch', 'back', 'out'].includes(f)))
      throw Error('Arquivo recusado: cabeçalho de controle de ponto não reconhecido (são obrigatórias as colunas Data e Entrada/Saída).');
    const raw = lines.slice(1).map((l, i) => { const v = splitCsvLine(l, sep), row = {}; for (const [k, f] of Object.entries(map)) row[f] = v[k] ?? ''; return { row, line: i + 2 }; });
    const res = validateRows(raw);
    if (!res.valid.length) throw Error('Arquivo recusado: nenhuma linha válida de controle de ponto foi encontrada.');
    return res;
  }

  /* ---------- Geração XLSX (identidade RM) ---------- */
  /**
   * Faixa de título: logo RM à esquerda; título e subtítulo centralizados em todas as abas.
   * A coluna Horas é fórmula sobre as batidas, e o Consolidado usa fórmulas vivas.
   * @param {Array} records  registros do período
   * @param {Object} ctx     { title, person, period, daily (h), weekends (bool), extras: [...], workedFn, version }
   */
  async function build(records, ctx = {}) {
    const worked = ctx.workedFn || (() => 0);
    const logo = typeof LOGO_PNG !== 'undefined' && LOGO_PNG.base64 ? LOGO_PNG : null, hasLogo = !!logo;
    const drawTag = hasLogo ? '<drawing r:id="rIdLogo"/>' : '';
    const ordered = [...records].sort((a, b) => a.date.localeCompare(b.date));
    const extras = [...(ctx.extras || [])].sort((a, b) => (a.date + a.start).localeCompare(b.date + b.start));
    const daily = +ctx.daily || 8;
    const serial = d => (Date.parse(d + 'T00:00:00Z') - Date.UTC(1899, 11, 30)) / 86400000;
    const clock = t => toMin(t) / 1440;
    const dayName = d => ['Domingo', 'Segunda', 'Terça', 'Quarta', 'Quinta', 'Sexta', 'Sábado'][new Date(d + 'T12:00:00').getDay()];
    const footer = `<headerFooter><oddFooter>&amp;L&amp;8Controle de Horas RM · ${xml(ctx.version || 'v1.0')}&amp;R&amp;8Página &amp;P de &amp;N</oddFooter></headerFooter>`;

    const S = { title: 1, sub: 2, head: 3, label: 4, cell: 5, ok: 6, part: 7, hol: 8, abs: 9, key: 10, wrap: 11, date: 12, time: 13, dur: 14, durKey: 15, num: 16, text: 17, durR: 18 };
    const str = (ref, v, s = S.cell) => `<c r="${ref}" t="inlineStr" s="${s}"><is><t xml:space="preserve">${xml(v)}</t></is></c>`;
    const num = (ref, v, s = S.num) => `<c r="${ref}" s="${s}"><v>${Number(v) || 0}</v></c>`;
    const fml = (ref, f, cached, s = S.num, isStr = false) => isStr
      ? `<c r="${ref}" t="str" s="${s}"><f>${xml(f)}</f><v>${xml(cached)}</v></c>`
      : `<c r="${ref}" s="${s}"><f>${xml(f)}</f><v>${Number(cached) || 0}</v></c>`;
    const row = (n, cells, ht = 18) => `<row r="${n}" ht="${ht}" customHeight="1">${cells}</row>`;
    /** Linhas 1–2 preenchidas em toda a largura mesclada (faixa navy e faixa clara). */
    const band = (n, lastCol, text, style, ht) => row(n, str(`A${n}`, text, style) + Array.from({ length: lastCol - 1 }, (_, i) => `<c r="${col(i + 2)}${n}" s="${style}"/>`).join(''), ht);
    const statusStyle = s => ({ 'Trabalhado': S.ok, 'Parcial': S.part, 'Feriado': S.hol, 'Ponto facultativo': S.hol, 'Ausência': S.abs, 'Folga': S.hol }[s] || S.cell);

    /* Aba 1 · Controle de Horas */
    const H = ['Data', 'Dia', 'Entrada', 'Saída almoço', 'Retorno almoço', 'Saída', 'Horas', 'Situação', 'Tipo de justificativa', 'Justificativa'];
    const r1 = [];
    r1.push(band(1, 10, ctx.title || 'Controle de Horas RM', S.title, 38));
    r1.push(band(2, 10, [ctx.person, ctx.period, 'Exportado em ' + new Date().toLocaleString('pt-BR')].filter(Boolean).join(' · '), S.sub, 20));
    r1.push(row(4, H.map((h, i) => str(`${col(i + 1)}4`, h, S.head)).join(''), 26));
    ordered.forEach((r, i) => {
      const n = i + 5, w = worked(r);
      const cells = [
        num(`A${n}`, serial(r.date), S.date), str(`B${n}`, dayName(r.date)),
        ...['in', 'lunch', 'back', 'out'].map((k, j) => r[k] ? num(`${col(3 + j)}${n}`, clock(r[k]), S.time) : str(`${col(3 + j)}${n}`, '', S.cell)),
        fml(`G${n}`, `IF(AND(C${n}<>"",F${n}<>""),IF(AND(D${n}<>"",E${n}<>""),(D${n}-C${n})+(F${n}-E${n}),F${n}-C${n}),0)`, w / 1440, S.dur),
        str(`H${n}`, r.status, statusStyle(r.status)), str(`I${n}`, r.reason || ''), str(`J${n}`, r.note || '', S.wrap)
      ];
      r1.push(row(n, cells.join(''), Math.min(60, 18 * Math.max(1, Math.ceil(String(r.note || '').length / 48)))));
    });
    const first = 5, last = Math.max(5, ordered.length + 4);
    const sheet1 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0" showGridLines="0"><pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="18"/><cols><col min="1" max="1" width="12" customWidth="1"/><col min="2" max="2" width="11" customWidth="1"/><col min="3" max="3" width="10" customWidth="1"/><col min="4" max="4" width="14" customWidth="1"/><col min="5" max="5" width="16" customWidth="1"/><col min="6" max="7" width="10" customWidth="1"/><col min="8" max="8" width="17" customWidth="1"/><col min="9" max="9" width="22" customWidth="1"/><col min="10" max="10" width="46" customWidth="1"/></cols><sheetData>${r1.join('')}</sheetData>${ordered.length ? `<autoFilter ref="A4:J${last}"/>` : ''}<mergeCells count="2"><mergeCell ref="A1:J1"/><mergeCell ref="A2:J2"/></mergeCells><pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="1"/>${footer}${drawTag}</worksheet>`;

    /* Aba 2 · Consolidado */
    const R = `'Controle de Horas'!`, rg = c => `${R}$${c}$${first}:$${c}$${last}`;
    const cnt = s => ordered.filter(r => r.status === s).length;
    const workedMin = ordered.reduce((a, r) => a + worked(r), 0);
    const expDays = ordered.filter(r => (ctx.weekends || ![0, 6].includes(new Date(r.date + 'T12:00:00').getDay())) && !['Feriado', 'Folga', 'Ponto facultativo'].includes(r.status)).length;
    const extraMin = extras.reduce((a, x) => a + (+x.minutes || 0), 0);
    const balance = workedMin - expDays * daily * 60;
    const sgn = m => (m < 0 ? '-' : '') + hhmm(Math.abs(m));
    const weekdayFactor = ctx.weekends ? '' : `(WEEKDAY(${rg('A')},2)<6)*`;
    const expFormula = `SUMPRODUCT(${weekdayFactor}(${rg('A')}<>"")*(${rg('H')}<>"Feriado")*(${rg('H')}<>"Folga")*(${rg('H')}<>"Ponto facultativo"))`;

    const r2 = [];
    r2.push(band(1, 2, 'Consolidado de horas', S.title, 38));
    r2.push(band(2, 2, [ctx.person, ctx.period, 'Valores calculados por fórmula a partir da aba Controle de Horas'].filter(Boolean).join(' · '), S.sub, 20));
    r2.push(row(4, str('A4', 'Resumo do período', S.head) + str('B4', 'Resultado', S.head), 24));
    const lines = [
      ['Jornada diária', num('B5', daily / 24, S.durR)],
      ['Dias previstos', fml('B6', expFormula, expDays)],
      ['Horas previstas', fml('B7', 'B6*B5', expDays * daily / 24, S.durR)],
      ['Horas trabalhadas', fml('B8', `SUM(${rg('G')})`, workedMin / 1440, S.durR)],
      ['Horas adicionais', fml('B9', `SUM('Horas adicionais'!$E$5:$E$500)`, extraMin / 1440, S.durR)],
      ['Total com adicionais', fml('B10', 'B8+B9', (workedMin + extraMin) / 1440, S.durKey)],
      ['Saldo (trabalhado − previsto)', fml('B11', 'IF(B8-B7<0,"-","")&TEXT(ABS(B8-B7),"[h]:mm")', sgn(balance), S.key, true)]
    ];
    lines.forEach(([l, c], i) => r2.push(row(i + 5, str(`A${i + 5}`, l, S.label) + c, 21)));
    r2.push(row(13, str('A13', 'Distribuição', S.head) + str('B13', 'Dias', S.head), 24));
    ['Trabalhado', 'Parcial', 'Ausência', 'Feriado', 'Ponto facultativo', 'Folga'].forEach((s, i) => r2.push(row(14 + i, str(`A${14 + i}`, s, S.label) + fml(`B${14 + i}`, `COUNTIF(${rg('H')},"${s}")`, cnt(s)), 21)));
    r2.push(row(20, str('A20', 'Total de registros', S.label) + fml('B20', `COUNT(${rg('A')})`, ordered.length, S.key), 21));
    r2.push(row(22, str('A22', 'Ocorrências e justificativas', S.head) + str('B22', 'Detalhes', S.head), 24));
    let rr = 23;
    ordered.filter(r => r.reason || r.note || r.status !== 'Trabalhado').forEach(r => {
      const d = r.date.split('-').reverse().join('/');
      r2.push(row(rr, str(`A${rr}`, `${d} · ${r.reason || r.status}`, S.cell) + str(`B${rr}`, r.note || '-', S.wrap), Math.min(60, 20 * Math.max(1, Math.ceil(String(r.note || '').length / 60)))));
      rr++;
    });
    if (rr === 23) r2.push(row(23, str('A23', 'Nenhuma ocorrência no período', S.cell) + str('B23', '-', S.cell), 20));
    const sheet2 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews><sheetFormatPr defaultRowHeight="18"/><cols><col min="1" max="1" width="34" customWidth="1"/><col min="2" max="2" width="64" customWidth="1"/></cols><sheetData>${r2.join('')}</sheetData><mergeCells count="2"><mergeCell ref="A1:B1"/><mergeCell ref="A2:B2"/></mergeCells><pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.2" footer="0.2"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="1"/>${footer}${drawTag}</worksheet>`;

    /* Aba 3 · Horas adicionais */
    const r3 = [];
    r3.push(band(1, 6, 'Horas adicionais', S.title, 38));
    r3.push(band(2, 6, [ctx.person, ctx.period].filter(Boolean).join(' · ') || 'Trabalho fora da jornada', S.sub, 20));
    r3.push(row(4, ['Data', 'Início', 'Fim', 'Cliente / projeto', 'Duração', 'Faturável'].map((h, i) => str(`${col(i + 1)}4`, h, S.head)).join(''), 24));
    extras.forEach((x, i) => {
      const n = i + 5;
      r3.push(row(n, num(`A${n}`, serial(x.date), S.date) + num(`B${n}`, clock(x.start), S.time) + num(`C${n}`, clock(x.end), S.time) + str(`D${n}`, x.project || '-') + fml(`E${n}`, `C${n}-B${n}`, (+x.minutes || 0) / 1440, S.dur) + str(`F${n}`, x.bill ? 'Sim' : 'Não'), 20));
    });
    if (!extras.length) r3.push(row(5, str('A5', 'Nenhuma hora adicional no período', S.cell), 20));
    const sheet3 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0" showGridLines="0"><pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="18"/><cols><col min="1" max="3" width="12" customWidth="1"/><col min="4" max="4" width="34" customWidth="1"/><col min="5" max="6" width="12" customWidth="1"/></cols><sheetData>${r3.join('')}</sheetData><mergeCells count="2"><mergeCell ref="A1:F1"/><mergeCell ref="A2:F2"/></mergeCells><pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.2" footer="0.2"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="1"/>${footer}${drawTag}</worksheet>`;

    /* Estilos (navy #111827, dourado #806321, off-white #F8F5EF) */
    const B = '<border><left style="thin"><color rgb="FFD9D3C8"/></left><right style="thin"><color rgb="FFD9D3C8"/></right><top style="thin"><color rgb="FFD9D3C8"/></top><bottom style="thin"><color rgb="FFD9D3C8"/></bottom><diagonal/></border>';
    const fill = c => `<fill><patternFill patternType="solid"><fgColor rgb="${c}"/><bgColor indexed="64"/></patternFill></fill>`;
    const xf = (font, fillId, border, numFmt = 0, align = '') => `<xf numFmtId="${numFmt}" fontId="${font}" fillId="${fillId}" borderId="${border}" applyFont="1" applyFill="1" applyBorder="1"${numFmt ? ' applyNumberFormat="1"' : ''}${align ? ' applyAlignment="1">' + align + '</xf>' : '/>'}`;
    const C = '<alignment horizontal="center" vertical="center"/>', W = '<alignment vertical="top" wrapText="1"/>', V = '<alignment vertical="center"/>';
    const RA = '<alignment horizontal="right" vertical="center"/>';
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="3"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="hh:mm"/><numFmt numFmtId="166" formatCode="[h]:mm"/></numFmts><fonts count="5"><font><sz val="10"/><color rgb="FF182132"/><name val="Aptos"/></font><font><b/><sz val="18"/><color rgb="FFFDFBF7"/><name val="Aptos"/></font><font><sz val="9"/><color rgb="FF657084"/><name val="Aptos"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Aptos"/></font><font><b/><sz val="10"/><color rgb="FF182132"/><name val="Aptos"/></font></fonts><fills count="8"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fill('FF111827')}${fill('FF806321')}${fill('FFF8F5EF')}${fill('FFE7F5ED')}${fill('FFFFF1D9')}${fill('FFFDE8EC')}</fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>${B}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="19">${[
      xf(0, 0, 0), xf(1, 2, 0, 0, C), xf(2, 4, 0, 0, C), xf(3, 3, 1, 0, C), xf(4, 4, 1, 0, V),
      xf(0, 0, 1, 0, V), xf(4, 5, 1, 0, C), xf(4, 6, 1, 0, C), xf(4, 4, 1, 0, C), xf(4, 7, 1, 0, C),
      xf(4, 4, 1, 0, RA), xf(0, 0, 1, 0, W), xf(0, 0, 1, 164, C), xf(0, 0, 1, 165, C), xf(0, 0, 1, 166, C),
      xf(4, 4, 1, 166, RA), xf(0, 0, 1, 0, RA), xf(0, 0, 1, 0, V), xf(0, 0, 1, 166, RA)
    ].join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

    const z = new JSZip();
    const drawTypes = hasLogo ? '<Default Extension="png" ContentType="image/png"/>' + [1, 2, 3].map(n => `<Override PartName="/xl/drawings/drawing${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`).join('') : '';
    z.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${drawTypes}<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`);
    z.folder('_rels').file('.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    z.folder('xl').file('workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets><sheet name="Controle de Horas" sheetId="1" r:id="rId1"/><sheet name="Consolidado" sheetId="2" r:id="rId2"/><sheet name="Horas adicionais" sheetId="3" r:id="rId3"/></sheets>${ordered.length ? `<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'Controle de Horas'!$A$4:$J$${last}</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">'Controle de Horas'!$4:$4</definedName></definedNames>` : ''}<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`);
    z.folder('xl/_rels').file('workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
    z.folder('xl/worksheets').file('sheet1.xml', sheet1).file('sheet2.xml', sheet2).file('sheet3.xml', sheet3);
    z.folder('xl').file('styles.xml', styles);
    if (hasLogo) {
      /* Logo de 40 px no canto esquerdo da faixa do título, impresso junto com a planilha. */
      const px = 9525, hPx = 40, wPx = Math.round(hPx * logo.width / logo.height), cx = wPx * px, cy = hPx * px;
      const drawing = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>${6 * px}</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>${5 * px}</xdr:rowOff></xdr:from><xdr:ext cx="${cx}" cy="${cy}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo RM" descr="Logo RM"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData fPrintsWithSheet="1"/></xdr:oneCellAnchor></xdr:wsDr>`;
      const relHdr = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
      z.folder('xl/media').file('logo-rm.png', logo.base64, { base64: true });
      [1, 2, 3].forEach(n => {
        z.folder('xl/drawings').file(`drawing${n}.xml`, drawing);
        z.folder('xl/drawings/_rels').file(`drawing${n}.xml.rels`, relHdr + '<Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/logo-rm.png"/></Relationships>');
        z.folder('xl/worksheets/_rels').file(`sheet${n}.xml.rels`, relHdr + `<Relationship Id="rIdLogo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${n}.xml"/></Relationships>`);
      });
    }
    return z.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  return { parse, parseCsv, build, validateOrder, normStatus, toTime, NO_PUNCH };
})();
