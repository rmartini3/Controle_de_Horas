"""Bateria de testes funcionais, de layout, UX e relatórios do Controle de Horas RM (v1.0).
Uso: python test_suite.py <pasta_do_projeto> <pasta_de_saida> <pasta_com_arquivos_de_teste>
Arquivos esperados na pasta de teste: controle-horas-2026-11.csv, controle-horas-2026-11-29.xlsx, original_planilha.xlsx
Requer: pip install playwright pypdf openpyxl  (e um Chromium instalado; ajuste CHROME se necessário)
"""
import json, sys, time, io, os
from pathlib import Path
from playwright.sync_api import sync_playwright
from pypdf import PdfReader
import openpyxl

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8')

ROOT = Path(sys.argv[1]).resolve()
OUT = Path(sys.argv[2]).resolve(); OUT.mkdir(parents=True, exist_ok=True)
DATA = Path(sys.argv[3]).resolve() if len(sys.argv) > 3 else Path('.').resolve()
CHROME = os.environ.get('CHROME', '/opt/pw-browsers/chromium-1228/chrome-linux64/chrome')
results = []

def rec(tid, area, name, ok, detail=''):
    results.append(dict(id=tid, area=area, teste=name, ok=bool(ok), detalhe=str(detail)[:400]))
    print(('PASS ' if ok else 'FAIL ') + tid + ' ' + name + (' | ' + str(detail)[:170] if detail else ''))

def safe(tid, area, name, fn):
    try:
        ok, det = fn(); rec(tid, area, name, ok, det)
    except Exception as e:
        rec(tid, area, name, False, 'Exceção: ' + str(e).splitlines()[0])

def ts(y, mo, d, h=9, mi=0):
    return time.mktime((y, mo, d, h, mi, 0, 0, 0, -1))

def new_page(browser, **kw):
    ctx = browser.new_context(accept_downloads=True, viewport=dict(width=1366, height=768), **kw)
    page = ctx.new_page(); page.errors = []
    page.on('pageerror', lambda e: page.errors.append(str(e)))
    page.on('dialog', lambda d: d.accept())
    page.clock.install(time=ts(2026, 11, 29, 9))
    page.goto((ROOT / 'index.html').as_uri()); page.wait_for_timeout(300)
    page.evaluate("""()=>localStorage.setItem('controleHorasRM12', JSON.stringify({
      settings:{setupDone:true,setupAt:'2026-11-29T12:00:00.000Z',theme:'light',sidebar:'expanded'},
      records:{},extras:[],company:{},finance:{}
    }))""")
    page.reload(); page.wait_for_timeout(300)
    return ctx, page

def import_file(page, selector, path):
    page.locator(selector).set_input_files(str(path)); page.wait_for_timeout(600)

def reset(page):
    page.evaluate("""()=>localStorage.setItem('controleHorasRM12', JSON.stringify({
      settings:{setupDone:true,setupAt:'2026-11-29T12:00:00.000Z',theme:'light',sidebar:'expanded'},
      records:{},extras:[],company:{},finance:{}
    }))""")
    page.reload(); page.wait_for_timeout(300)

def set_report(page, m=11, y=2026):
    page.evaluate(f"show('reports');document.querySelector('#repMonth').value='{m}';document.querySelector('#repYear').value='{y}';report()")

def report_snapshot(page):
    return page.evaluate("""()=>({
      total:document.querySelector('#repTotal').innerText,
      stats:[...document.querySelectorAll('#repStats div')].map(d=>d.innerText.replace(/\\n/g,':')),
      summary:[...document.querySelectorAll('#repSummary div')].map(d=>d.innerText.replace(/\\n/g,':')),
      rows:document.querySelectorAll('#repRows tr').length,
      dist:[...document.querySelectorAll('#distribution div')].map(d=>d.innerText.replace(/\\n/g,':')),
      occ:document.querySelectorAll('#occurrenceList .occurrence').length})""")

def stat(snap, label):
    for s in snap['stats'] + snap['summary'] + snap['dist']:
        k, _, v = s.partition(':')
        if k.strip().lower() == label.lower(): return v.strip()
    return None

def visible_ids(page, sel):
    return page.evaluate(f"[...document.querySelectorAll('{sel}')].filter(e=>e.offsetParent&&!e.hidden).map(e=>e.id)")

with sync_playwright() as p:
    br = p.chromium.launch(executable_path=CHROME, args=['--no-sandbox'])
    ctx, page = new_page(br)
    CSV = DATA / 'controle-horas-2026-11.csv'

    # ================= FUNCIONAL =================
    safe('F01', 'Funcional', 'Aplicação abre sem erros de JavaScript', lambda: (not page.errors, page.errors))

    def t_punch():
        reset(page)
        for hh in ['08:02', '12:00', '13:01', '17:05']:
            h, m = map(int, hh.split(':')); page.clock.set_system_time(ts(2026, 11, 27, h, m))
            page.click('#mainPunch'); page.wait_for_timeout(100)
        r = page.evaluate("S.records['2026-11-27']")
        return r and r.get('in') == '08:02' and r.get('out') == '17:05' and page.is_disabled('#mainPunch'), r
    safe('F02', 'Funcional', 'Quatro batidas sequenciais com hora do sistema', t_punch)
    safe('F03', 'Funcional', 'Cálculo da jornada (08:02-12:00 / 13:01-17:05 = 08:02)',
         lambda: (page.evaluate("fmt(worked(S.records['2026-11-27']))") == '08:02', page.evaluate("fmt(worked(S.records['2026-11-27']))")))

    # ================= IMPORTAÇÃO =================
    def t_csv():
        reset(page); import_file(page, '#importCsv', CSV)
        n = page.evaluate("Object.keys(S.records).length")
        return n == 15, f'{n} de 15; ' + page.inner_text('#importResult')
    safe('I01', 'Importação', 'CSV de novembro importa as 15 linhas (inclui "Ausencia" sem acento)', t_csv)

    def t_xlsx(path):
        def f():
            reset(page); import_file(page, '#importXlsx', path)
            n = page.evaluate("Object.keys(S.records).length"); tot = page.evaluate("Object.values(S.records).reduce((s,r)=>s+worked(r),0)")
            return n == 15 and tot == 6060, f'{n} registros, {tot} min; ' + page.inner_text('#importResult')
        return f
    safe('I02', 'Importação', 'XLSX no formato da v1.1 importa 15 linhas / 101h', t_xlsx(DATA / 'controle-horas-2026-11-29.xlsx'))
    safe('I03', 'Importação', 'Planilha original de referência importa 15 linhas / 101h', t_xlsx(DATA / 'original_planilha.xlsx'))

    def t_txt():
        reset(page); f = OUT / 'teste.txt'; f.write_text(CSV.read_text(encoding='utf-8-sig'), encoding='utf-8')
        import_file(page, '#importCsv', f); n = page.evaluate("Object.keys(S.records).length")
        return n == 0, f'{n} registros gravados a partir de .txt'
    safe('I05', 'Importação', 'Arquivo .txt é recusado mesmo com conteúdo de CSV', t_txt)

    def t_bad_xlsx():
        reset(page); wb = openpyxl.Workbook(); ws = wb.active
        ws.append(['Produto', 'Quantidade', 'Valor']); ws.append(['Caneta', 3, 2.5]); f = OUT / 'nao_e_ponto.xlsx'; wb.save(f)
        import_file(page, '#importXlsx', f); n = page.evaluate("Object.keys(S.records).length"); msg = page.inner_text('#importResult')
        return n == 0 and 'recusado' in msg.lower(), msg
    safe('I06', 'Importação', 'Planilha que não é controle de ponto é recusada', t_bad_xlsx)

    def t_order():
        reset(page); f = OUT / 'fora_de_ordem.csv'
        f.write_text('"Data";"Entrada";"Saida almoco";"Retorno almoco";"Saida";"Situacao"\n"02/11/2026";"13:00";"12:00";"14:00";"18:00";"Trabalhado"\n"03/11/2026";"08:00";"12:00";"13:00";"17:00";"Trabalhado"\n', encoding='utf-8')
        import_file(page, '#importCsv', f); keys = page.evaluate("Object.keys(S.records)")
        return keys == ['2026-11-03'], f'gravados: {keys}'
    safe('I07', 'Importação', 'Linha com horários fora de ordem é rejeitada; linha válida é gravada', t_order)

    def t_div():
        reset(page); f = OUT / 'divergente.csv'
        f.write_text('"Data";"Entrada";"Saida almoco";"Retorno almoco";"Saida";"Horas";"Situacao"\n"03/11/2026";"08:00";"12:00";"13:00";"17:00";"09:30";"Trabalhado"\n', encoding='utf-8')
        import_file(page, '#importCsv', f); msg = page.inner_text('#importResult'); h = page.evaluate("fmt(worked(S.records['2026-11-03']||{}))")
        return h == '08:00' and '1 diverg' in msg, f'horas {h}; {msg}'
    safe('I08', 'Importação', 'Coluna "Horas" divergente é sinalizada; cálculo usa as batidas', t_div)

    # ================= RELATÓRIO =================
    reset(page); import_file(page, '#importCsv', CSV)
    page.evaluate("S.settings.name='Pessoa de teste';S.settings.contractor='Cliente exemplo';save()")
    set_report(page); snap = report_snapshot(page)
    (OUT / 'report_snapshot.json').write_text(json.dumps(snap, ensure_ascii=False, indent=1), encoding='utf-8')
    safe('R01', 'Relatório', 'Total trabalhado novembro/2026 = 101:00', lambda: (snap['total'] == '101:00', snap['total']))
    safe('R02', 'Relatório', 'Horas previstas = 112:00 e saldo = -11:00', lambda: (stat(snap, 'Horas previstas') == '112:00' and stat(snap, 'Saldo') == '-11:00', snap['summary']))
    safe('R03', 'Relatório', 'Distribuição: 12 completas, 1 parcial, 1 ausência, 1 feriado',
         lambda: ((stat(snap, 'Completas'), stat(snap, 'Parciais'), stat(snap, 'Ausências'), stat(snap, 'Feriados')) == ('12', '1', '1', '1'), snap['stats']))
    safe('R04', 'Relatório', 'Pendências = 0 (justificados não são pendência)', lambda: (stat(snap, 'Pendências') == '0', snap['stats']))
    safe('R05', 'Relatório', 'Folha de ponto lista as 15 linhas', lambda: (snap['rows'] == 15, snap['rows']))
    safe('R06', 'Relatório', 'Consolidado lista as 3 ocorrências justificadas', lambda: (snap['occ'] == 3, snap['occ']))

    def t_extra():
        page.evaluate("S.extras.push({id:1,date:'2026-11-25',start:'19:00',end:'21:30',minutes:150,project:'Cliente X',bill:true});save()")
        set_report(page); v = stat(report_snapshot(page), 'Horas adicionais')
        page.evaluate("S.extras=[];save()"); set_report(page)
        return v == '02:30', f'Horas adicionais: {v}'
    safe('R07', 'Relatório', 'Horas adicionais aparecem no consolidado', t_extra)
    safe('R08', 'Relatório', 'Consolidado indica dias úteis sem registro', lambda: (stat(report_snapshot(page), 'Dias úteis sem registro') == '4', stat(report_snapshot(page), 'Dias úteis sem registro')))

    def t_pdf():
        page.emulate_media(media='print'); pdf = page.pdf(prefer_css_page_size=True, print_background=True); page.emulate_media(media='screen')
        (OUT / 'relatorio_teste.pdf').write_bytes(pdf)
        rd = PdfReader(io.BytesIO(pdf)); n = len(rd.pages); w, h = float(rd.pages[0].mediabox.width), float(rd.pages[0].mediabox.height)
        txt = ''.join(pg.extract_text() for pg in rd.pages)
        return n == 2 and w > h and '101:00' in txt and 'Consolidado' in txt, f'{n} páginas, {w:.0f}x{h:.0f} pt, texto ok={"101:00" in txt}'
    safe('R09', 'Relatório', 'PDF sai com 2 páginas A4 paisagem e conteúdo visível', t_pdf)

    def t_pdf_dark():
        page.evaluate("S.settings.theme='dark';render()"); set_report(page)
        page.emulate_media(media='print'); pdf = page.pdf(prefer_css_page_size=True, print_background=True); page.emulate_media(media='screen')
        (OUT / 'relatorio_tema_escuro.pdf').write_bytes(pdf)
        th = page.evaluate("getComputedStyle(document.querySelector('.report-table th')).backgroundColor")
        page.evaluate("S.settings.theme='light';render()")
        return len(PdfReader(io.BytesIO(pdf)).pages) == 2 and th in ('rgb(243, 239, 231)',), f'cabeçalho da tabela no tema escuro: {th}'
    safe('R11', 'Relatório', 'Relatório impresso com tema escuro ativo mantém cores claras', t_pdf_dark)

    def t_pdf_full():
        page.evaluate("""()=>{for(let d=1;d<=30;d++){let k='2026-09-'+String(d).padStart(2,'0');
          S.records[k]={date:k,in:'08:00',lunch:'12:00',back:'13:00',out:'17:00',status:'Trabalhado',reason:d%5?'':'Consulta médica',note:d%5?'':'Consulta médica agendada com antecedência, comprovante entregue ao cliente responsável pelo contrato.'}};save()}""")
        set_report(page, 9, 2026); page.emulate_media(media='print'); pdf = page.pdf(prefer_css_page_size=True, print_background=True); page.emulate_media(media='screen')
        n = len(PdfReader(io.BytesIO(pdf)).pages); set_report(page)
        return n == 2, f'{n} páginas para mês com 30 registros'
    safe('R10', 'Relatório', 'Mês cheio (30 registros, justificativas longas) mantém 2 páginas', t_pdf_full)

    # ================= EXPORTAÇÃO =================
    def t_export_xlsx():
        set_report(page)
        with page.expect_download() as d: page.click('#reportXlsx')
        f = OUT / 'export_relatorio.xlsx'; d.value.save_as(f); names = openpyxl.load_workbook(f).sheetnames
        return names == ['Controle de Horas', 'Consolidado', 'Horas adicionais'], f'abas: {names}'
    safe('E01', 'Exportação', 'XLSX do relatório com 3 abas (controle, consolidado, adicionais)', t_export_xlsx)

    def t_roundtrip_xlsx():
        page.evaluate("for(const k of Object.keys(S.records)) if(k.startsWith('2026-09')) delete S.records[k]; save()")
        reset(page); import_file(page, '#importXlsx', OUT / 'export_relatorio.xlsx')
        n = page.evaluate("Object.keys(S.records).length"); tot = page.evaluate("Object.values(S.records).reduce((s,r)=>s+worked(r),0)")
        st = page.evaluate("Object.values(S.records).map(r=>r.status).sort().join(',')")
        return n == 15 and tot == 6060 and 'Ausência' in st, f'{n} registros, {tot} min'
    safe('E02', 'Exportação', 'XLSX exportado reimporta sem perda (15 / 101h / situações)', t_roundtrip_xlsx)

    def t_roundtrip_csv():
        set_report(page)
        with page.expect_download() as d: page.click('#reportCsv')
        f = OUT / 'export_relatorio.csv'; d.value.save_as(f); reset(page); import_file(page, '#importCsv', f)
        n = page.evaluate("Object.keys(S.records).length"); tot = page.evaluate("Object.values(S.records).reduce((s,r)=>s+worked(r),0)")
        return n == 15 and tot == 6060, f'{n} registros, {tot} min'
    safe('E03', 'Exportação', 'CSV exportado reimporta sem perda', t_roundtrip_csv)

    def t_backup():
        page.evaluate("S.extras.push({id:7,date:'2026-11-26',start:'18:00',end:'19:00',minutes:60,project:'Projeto exemplo',bill:false});S.company={cnpj:'98.765.432/1098-74'};save()")
        before = page.evaluate("JSON.stringify({r:S.records,e:S.extras,c:S.company})"); page.evaluate("show('transfer')")
        with page.expect_download() as d: page.click('#backup')
        f = OUT / 'backup.json'; d.value.save_as(f); reset(page); import_file(page, '#restore', f)
        after = page.evaluate("JSON.stringify({r:S.records,e:S.extras,c:S.company})")
        return before == after, 'idêntico' if before == after else 'diferente'
    safe('E04', 'Exportação', 'Backup JSON restaura registros, horas adicionais e empresa', t_backup)

    def t_bad_backup():
        f = OUT / 'backup_ruim.json'; f.write_text('{"foo":1}', encoding='utf-8'); n0 = page.evaluate("Object.keys(S.records).length")
        import_file(page, '#restore', f); return page.evaluate("Object.keys(S.records).length") == n0, 'dados preservados'
    safe('E05', 'Exportação', 'Backup inválido é recusado sem apagar dados', t_bad_backup)

    # ================= REGRAS =================
    def t_holidays():
        out = {}; page.evaluate("show('records')")
        for d in ['2026-11-20', '2026-04-03', '2026-02-16', '2026-06-04']:
            page.click('#manual'); page.fill('#rDate', d); page.dispatch_event('#rDate', 'change')
            out[d] = (page.input_value('#rReason'), page.input_value('#rNote')); page.evaluate("document.querySelector('#recordDialog').close()")
        ok = out['2026-11-20'][0] == 'Feriado nacional' and 'Paixão' in out['2026-04-03'][1] and out['2026-02-16'][0] == 'Ponto facultativo' and 'Corpus' in out['2026-06-04'][1]
        return ok, out
    safe('N01', 'Regras', 'Feriados nacionais, Paixão, Carnaval e Corpus Christi detectados', t_holidays)
    safe('N02', 'Regras', 'Validação offline de CNPJ (válido / dígito errado / repetido)',
         lambda: (page.evaluate("[validCnpj('98.765.432/1098-74'),validCnpj('98.765.432/1098-75'),validCnpj('00.000.000/0000-00')]") == [True, False, False], 'ok'))

    def t_outros():
        page.click('#manual'); page.fill('#rDate', '2026-11-02'); page.select_option('#rStatus', 'Ausência'); page.select_option('#rReason', 'Outros'); page.fill('#rNote', '')
        page.click('#recordForm button.primary'); saved = page.evaluate("!!S.records['2026-11-02'] && S.records['2026-11-02'].reason==='Outros'")
        page.evaluate("document.querySelector('#recordDialog').close()"); return not saved, 'bloqueado' if not saved else 'salvou sem descrição'
    safe('N03', 'Regras', '"Outros" exige descrição', t_outros)

    def t_worked_empty():
        page.click('#manual'); page.fill('#rDate', '2026-11-03')
        for s in ['#rIn', '#rLunch', '#rReturn', '#rOut']: page.fill(s, '')
        page.select_option('#rStatus', 'Trabalhado'); page.select_option('#rReason', ''); page.fill('#rNote', '')
        page.click('#recordForm button.primary'); saved = page.evaluate("!!S.records['2026-11-03']")
        page.evaluate("document.querySelector('#recordDialog').close()"); return not saved, 'bloqueado' if not saved else 'salvou sem batidas'
    safe('N04', 'Regras', '"Trabalhado" sem batidas é bloqueado', t_worked_empty)

    def t_xss():
        page.evaluate("S.records['2026-11-05']={date:'2026-11-05',status:'Ausência',note:'<img src=x id=xss onerror=\"window.__x=1\">'};save()")
        set_report(page); page.evaluate("show('records');renderRecords()"); page.wait_for_timeout(200)
        hit = page.evaluate("!!document.querySelector('#xss')||window.__x===1"); page.evaluate("delete S.records['2026-11-05'];save()")
        return not hit, 'tratado como texto' if not hit else 'HTML interpretado'
    safe('N05', 'Segurança', 'Justificativa com HTML não é interpretada (anti-XSS)', t_xss)

    # ================= LAYOUT / ACESSIBILIDADE =================
    def t_theme():
        page.evaluate("show('home')"); t0 = page.evaluate("document.documentElement.dataset.theme")
        page.click('#theme'); page.reload(); page.wait_for_timeout(200); t1 = page.evaluate("document.documentElement.dataset.theme")
        if t1 != t0: page.click('#theme')
        return t0 != t1, f'{t0} -> {t1} (persistido)'
    safe('L01', 'Layout', 'Tema claro/escuro alterna e persiste', t_theme)

    overflow, shots = [], []
    for w, h in [(320, 640), (390, 844), (768, 1024), (1366, 768), (1920, 1080)]:
        page.set_viewport_size(dict(width=w, height=h))
        for theme in ['light', 'dark']:
            page.evaluate(f"S.settings.theme='{theme}';render()")
            for v in ['home', 'records', 'reports', 'company', 'help', 'settings', 'transfer']:
                page.evaluate(f"show('{v}')"); page.wait_for_timeout(240)
                if page.evaluate("document.documentElement.scrollWidth > innerWidth + 1"): overflow.append(f'{w}px/{theme}/{v}')
                if (w, v) in [(390, 'home'), (390, 'records'), (390, 'reports'), (1366, 'home'), (1366, 'records'), (1366, 'reports'), (1366, 'transfer'), (1366, 'help')]:
                    fp = OUT / f'shot_{w}_{theme}_{v}.png'; page.screenshot(path=str(fp)); shots.append(fp.name)
    page.evaluate("S.settings.theme='light';render()"); page.set_viewport_size(dict(width=1366, height=768))
    rec('L02', 'Layout', 'Sem rolagem horizontal em 5 larguras × 2 temas × 7 telas', not overflow, ', '.join(overflow) or '70 combinações OK')

    def t_targets():
        page.set_viewport_size(dict(width=390, height=844)); bad = []
        for v in ['home', 'records', 'reports', 'transfer']:
            page.evaluate(f"show('{v}')"); page.wait_for_timeout(220)
            bad += page.evaluate("""[...document.querySelectorAll('button,a,label.file,select,input:not([type=checkbox]):not([type=file])')].filter(e=>e.offsetParent&&!e.hidden&&!e.closest('dialog:not([open])')&&!e.closest('.print-sheet')).filter(e=>e.getBoundingClientRect().height<40).map(e=>(e.id||e.className||e.tagName)+':'+Math.round(e.getBoundingClientRect().height))""")
        page.set_viewport_size(dict(width=1366, height=768))
        return not bad, ', '.join(bad[:8]) or 'todos ≥ 40px'
    safe('L03', 'Acessibilidade', 'Alvos de toque no celular ≥ 40 px (4 telas)', t_targets)

    safe('L04', 'Acessibilidade', 'Todos os botões possuem nome acessível',
         lambda: (lambda bad: (not bad, ', '.join(map(str, bad[:8])) or 'ok'))(page.evaluate("""[...document.querySelectorAll('button')].filter(b=>{let t=(b.getAttribute('aria-label')||b.innerText||'').trim();return !/[A-Za-zÀ-ú]{3,}/.test(t)}).map(b=>b.id||b.className)""")))

    def t_motion():
        page.evaluate("show('records')"); page.wait_for_timeout(50)
        normal = page.evaluate("getComputedStyle(document.querySelector('#records').children[0]).animationName")
        c2 = br.new_context(reduced_motion='reduce'); pg = c2.new_page(); pg.goto((ROOT / 'index.html').as_uri()); pg.wait_for_timeout(200)
        pg.evaluate("show('records')"); red = pg.evaluate("getComputedStyle(document.querySelector('#records').children[0]).animationName"); c2.close()
        return normal == 'rise' and red == 'none', f'normal: {normal} · movimento reduzido: {red}'
    safe('L05', 'Acessibilidade', 'Animação de entrada ativa e desligada com movimento reduzido', t_motion)

    def t_mobile_nav():
        page.set_viewport_size(dict(width=390, height=844)); page.evaluate("show('home')"); reached = []
        for v in ['company', 'help', 'settings', 'transfer']:
            page.click('.bottom [data-go=more]'); page.wait_for_timeout(250); page.click(f'#moreSheet [data-go={v}]'); page.wait_for_timeout(150)
            if page.evaluate(f"document.querySelector('#{v}').classList.contains('active')"): reached.append(v)
        for v in ['records', 'reports', 'home']:
            page.click(f'.bottom [data-go={v}]'); page.wait_for_timeout(100)
            if page.evaluate(f"document.querySelector('#{v}').classList.contains('active')"): reached.append(v)
        page.set_viewport_size(dict(width=1366, height=768))
        return len(reached) == 7, f'telas acessíveis: {reached}'
    safe('L06', 'Layout', 'No celular todas as 7 telas são acessíveis pela navegação inferior', t_mobile_nav)

    def t_template():
        page.evaluate("show('transfer')")
        with page.expect_download() as d: page.click('#templateCsv')
        f = OUT / 'modelo.csv'; d.value.save_as(f); reset(page); import_file(page, '#importCsv', f)
        return page.evaluate("Object.keys(S.records).length") == 1, 'modelo CSV reimportado'
    safe('I09', 'Importação', 'Modelo CSV baixado pela aplicação é importável', t_template)

    # ================= UX v1.2.5 =================
    page.clock.set_system_time(ts(2026, 11, 29, 9))  # dia sem jornada registrada
    reset(page); import_file(page, '#importCsv', CSV)

    def t_header():
        page.evaluate("show('records')"); d = page.evaluate("document.querySelector('.topbar').getBoundingClientRect().height")
        page.set_viewport_size(dict(width=390, height=844)); m = page.evaluate("document.querySelector('.topbar').getBoundingClientRect().height")
        page.set_viewport_size(dict(width=1366, height=768))
        return d <= 56 and m <= 52, f'desktop {d:.0f}px · celular {m:.0f}px'
    safe('U01', 'UX', 'Header compacto: 56 px no desktop, 52 px no celular', t_header)

    safe('U02', 'UX', 'Rodapé em faixa única de até 44 px', lambda: (lambda h: (h <= 44, f'{h:.0f}px'))(page.evaluate("document.querySelector('.app-footer').getBoundingClientRect().height")))

    def t_names():
        labels = page.evaluate("[...document.querySelectorAll('#nav [data-view] span')].map(s=>s.innerText.trim())")
        groups = page.evaluate("[...document.querySelectorAll('.nav-group')].map(s=>s.innerText.trim().toLowerCase())")
        exp = ['Hoje', 'Registros', 'Relatório mensal', 'Empresa', 'Dados e backup', 'Ajustes', 'Ajuda e links']
        return labels == exp and groups == ['operação', 'gestão'], f'{labels} · grupos {groups}'
    safe('U03', 'UX', 'Nova nomenclatura e grupos Operação/Gestão no menu', t_names)

    def t_icons():
        r = page.evaluate("""()=>{const els=[...document.querySelectorAll('#nav [data-view], .bottom button, #theme, #collapse')];
          return {total:els.length, semSvg:els.filter(e=>!e.querySelector('svg use')).map(e=>e.innerText), glifos:els.filter(e=>/[⌂▤▥◇⚙⇄◷•✎🗑]/.test(e.innerText)).length}}""")
        return r['semSvg'] == [] and r['glifos'] == 0, r
    safe('U04', 'UX', 'Ícones SVG locais em menu, barra inferior e header (sem caracteres Unicode)', t_icons)

    def t_context():
        out = {}
        for v in ['records', 'reports', 'company', 'home']:
            page.evaluate(f"show('{v}')"); page.wait_for_timeout(80); out[v] = visible_ids(page, '.h-actions .btn')
        page.set_viewport_size(dict(width=1366, height=420)); page.evaluate("show('home')"); page.mouse.move(700, 300); page.mouse.wheel(0, 900); page.wait_for_timeout(400)
        out['home_rolado'] = visible_ids(page, '.h-actions .btn'); page.evaluate("scrollTo(0,0)"); page.set_viewport_size(dict(width=1366, height=768))
        ok = out['records'] == ['manual'] and out['reports'] == ['printBtn'] and out['company'] == [] and out['home'] == [] and out['home_rolado'] == ['headerPunch']
        return ok, out
    safe('U05', 'UX', 'Ação contextual única no header (e "Bater ponto" ao rolar)', t_context)

    def t_stepper():
        page.evaluate("show('records');setRecordMonth(2026,11)"); page.click('#recPrev'); page.wait_for_timeout(100)
        a = (page.inner_text('#recMonthLabel').lower(), page.input_value('#from'), page.input_value('#to'))
        page.click('#recNext'); n = page.evaluate("document.querySelectorAll('#rows tr').length")
        page.evaluate("show('reports')"); page.click('#repPrev'); b = (page.input_value('#repMonth'), page.input_value('#repYear'))
        page.click('#repNext')
        return a == ('outubro 2026', '2026-10-01', '2026-10-31') and n == 15 and b == ('10', '2026'), f'registros {a}, voltou com {n} linhas; relatório {b}'
    safe('U06', 'UX', 'Seletor de mês ‹ › em Registros e no Relatório', t_stepper)

    def t_undo():
        page.evaluate("show('records');setRecordMonth(2026,11)"); page.click('#rows [data-del="2026-11-24"]'); page.wait_for_timeout(150)
        gone = page.evaluate("!S.records['2026-11-24']"); has = page.is_visible('#toast .toast-act')
        page.click('#toast .toast-act'); page.wait_for_timeout(150); back = page.evaluate("S.records['2026-11-24']?.status")
        return gone and has and back == 'Parcial', f'excluído={gone}, Desfazer visível={has}, restaurado={back}'
    safe('U07', 'UX', 'Excluir oferece "Desfazer" e restaura o registro', t_undo)

    def t_keys():
        page.evaluate("show('home')"); page.keyboard.press('n'); page.wait_for_timeout(150); dlg = page.evaluate("document.querySelector('#recordDialog').open")
        page.keyboard.press('Escape'); page.wait_for_timeout(100); page.keyboard.press('r'); page.wait_for_timeout(100); rep = page.evaluate("currentView")
        page.evaluate("show('help')"); page.click('#helpSearch'); page.keyboard.type('r'); page.wait_for_timeout(100); still = page.evaluate("currentView")
        page.fill('#helpSearch', ''); page.dispatch_event('#helpSearch', 'input')
        page.evaluate("show('home')"); page.clock.set_system_time(ts(2026, 11, 30, 8, 3)); page.evaluate('document.activeElement && document.activeElement.blur()'); page.keyboard.press('p'); page.wait_for_timeout(150)
        p_ok = page.evaluate("S.records['2026-11-30']?.in")
        page.evaluate("delete S.records['2026-11-30'];save();render()"); page.clock.set_system_time(ts(2026, 11, 29, 9))
        return dlg and rep == 'reports' and still == 'help' and p_ok == '08:03', f'N abre diálogo={dlg}, R→{rep}, digitando "r" fica em {still}, P registrou {p_ok}'
    safe('U08', 'UX', 'Atalhos N, R e P funcionam e são ignorados durante digitação', t_keys)

    def t_greet():
        g = []
        for h in (9, 14, 20):
            page.clock.set_system_time(ts(2026, 11, 29, h)); page.evaluate("render()"); g.append(page.inner_text('#greet'))
        page.clock.set_system_time(ts(2026, 11, 29, 9)); page.evaluate("render()")
        return [x.split(',')[0] for x in g] == ['Bom dia', 'Boa tarde', 'Boa noite'], g
    safe('U09', 'UX', 'Saudação conforme horário', t_greet)

    def t_fit():
        page.set_viewport_size(dict(width=1366, height=768)); page.evaluate("scrollTo(0,0);show('home')"); page.wait_for_timeout(300)
        b = page.evaluate("document.querySelector('#allocation').getBoundingClientRect().bottom")
        return b <= 768, f'fim da visão financeira em {b:.0f}px (tela 768px)'
    safe('U10', 'UX', 'Tela Hoje cabe sem rolagem em 1366×768', t_fit)

    def t_collapse():
        page.evaluate("show('home')"); w0 = page.evaluate("document.querySelector('.side').getBoundingClientRect().width")
        page.click('#collapse'); page.wait_for_timeout(300); w1 = page.evaluate("document.querySelector('.side').getBoundingClientRect().width")
        page.reload(); page.wait_for_timeout(300); w2 = page.evaluate("document.querySelector('.side').getBoundingClientRect().width")
        page.click('#collapse'); page.wait_for_timeout(300)
        return round(w0) == 232 and round(w1) == 72 and round(w2) == 72, f'{w0:.0f} → {w1:.0f}px, após recarregar {w2:.0f}px'
    safe('U11', 'UX', 'Menu lateral recolhível (232 ↔ 72 px) e persistente', t_collapse)

    def t_contrast():
        js = """()=>{const lum=c=>{const v=c.match(/[\\d.]+/g).slice(0,3).map(x=>{x/=255;return x<=.03928?x/12.92:((x+.055)/1.055)**2.4});return .2126*v[0]+.7152*v[1]+.0722*v[2]};
          const cr=(a,b)=>{const [x,y]=[lum(a),lum(b)].sort((p,q)=>q-p);return +( (x+.05)/(y+.05) ).toFixed(2)};
          const c=s=>getComputedStyle(document.querySelector(s)), bg=getComputedStyle(document.body).backgroundColor;
          return {texto:cr(c('.metrics b').color,c('.metrics article').backgroundColor),secundario:cr(c('.metrics span').color,c('.metrics article').backgroundColor),
                  rodape:cr(c('.app-footer').color,bg),botao:cr(c('#mainPunch').color,c('#mainPunch').backgroundColor)}}"""
        out = {}
        for th in ('light', 'dark'):
            page.evaluate(f"S.settings.theme='{th}';show('home');render()"); page.wait_for_timeout(250); out[th] = page.evaluate(js)
        page.evaluate("S.settings.theme='light';render()")
        ok = all(v >= 4.5 for t in out.values() for v in t.values())
        return ok, out
    safe('U12', 'Acessibilidade', 'Contraste ≥ 4,5:1 em textos e botão principal (claro e escuro)', t_contrast)

    def t_today():
        page.evaluate("S.records['2026-11-29']={date:'2026-11-29',status:'Folga'};save();show('records');setRecordMonth(2026,11)")
        hit = page.evaluate("[...document.querySelectorAll('#rows tr.today')].map(r=>r.cells[0].innerText)"); page.evaluate("delete S.records['2026-11-29'];save()")
        return hit == ['29/11/2026'], hit
    safe('U13', 'UX', 'Dia atual destacado na tabela de registros', t_today)

    def t_feedback():
        page.evaluate("show('home')"); page.clock.set_system_time(ts(2026, 11, 29, 9, 5)); page.click('#mainPunch'); page.wait_for_timeout(80)
        r = page.evaluate("({ok:document.querySelector('#mainPunch').classList.contains('ok'),label:document.querySelector('#punchLabel').innerText,step:document.querySelector('#timeline .step[data-k=in]').className})")
        page.evaluate("delete S.records['2026-11-29'];save();render()")
        return r['ok'] and 'Entrada registrada' in r['label'] and 'done' in r['step'], r
    safe('U14', 'UX', 'Batida confirma no botão (✓ por 1,2 s) e preenche a linha do tempo', t_feedback)


    # ================= v1.0 =================
    import zipfile
    def t_brand():
        b = page.inner_text('.brand small'); f = page.inner_text('.f-left')
        return b == 'Controle PJ · v1.0' and 'Gestão' not in page.inner_text('.brand') and 'v1.0' in f, f'marca "{b}" · rodapé "{f}"'
    safe('V01', 'v1.0', 'Marca "Controle PJ · v1.0" (sem "Gestão") e versão no rodapé', t_brand)

    def t_xlsx_logo():
        reset(page); import_file(page, '#importCsv', CSV); set_report(page)
        with page.expect_download() as d: page.click('#reportXlsx')
        f = OUT / 'export_com_logo.xlsx'; d.value.save_as(f)
        with zipfile.ZipFile(f) as z:
            n = z.namelist(); media = [x for x in n if x.startswith('xl/media/') and not x.endswith('/')]; dr = [x for x in n if x.startswith('xl/drawings/drawing')]
            refs = all('<drawing r:id="rIdLogo"/>' in z.read(f'xl/worksheets/sheet{i}.xml').decode() for i in (1, 2, 3))
            size = len(z.read(media[0])) if media else 0
        return media == ['xl/media/logo-rm.png'] and len(dr) == 3 and refs, f'imagem {size} bytes · desenhos {len(dr)} · referências de desenho válidas'
    safe('V02', 'v1.0', 'XLSX traz o logo RM impresso nas 3 abas', t_xlsx_logo)

    def t_periods():
        page.evaluate("show('records')"); out = {}
        for per in ['day', 'week', 'fortnight', 'month', 'year']:
            page.evaluate(f"setPeriod('{per}','2026-11-27')"); page.wait_for_timeout(60)
            out[per] = (page.input_value('#from'), page.input_value('#to'), page.inner_text('#recMonthLabel'), page.evaluate("filteredRecords().length"))
        page.evaluate("setPeriod('fortnight','2026-11-27')"); page.click('#recPrev'); prev = (page.input_value('#from'), page.input_value('#to'))
        page.evaluate("setPeriod('week','2026-11-27')"); page.click('#recNext'); nxt = (page.input_value('#from'), page.input_value('#to'))
        exp = {'day': ('2026-11-27', '2026-11-27', 1), 'week': ('2026-11-23', '2026-11-29', 5), 'fortnight': ('2026-11-16', '2026-11-30', 10), 'month': ('2026-11-01', '2026-11-30', 15), 'year': ('2026-01-01', '2026-12-31', 15)}
        ok = all((out[k][0], out[k][1], out[k][3]) == v for k, v in exp.items()) and prev == ('2026-11-01', '2026-11-15') and nxt == ('2026-11-30', '2026-12-06')
        page.evaluate("setPeriod('month','2026-11-27')")
        return ok, {k: (v[2], v[3]) for k, v in out.items()} | {'quinzena anterior': prev, 'semana seguinte': nxt}
    safe('V03', 'v1.0', 'Visualização diária, semanal, quinzenal, mensal e anual com navegação ‹ ›', t_periods)

    def t_custom():
        page.evaluate("setPeriod('month','2026-11-27')"); page.fill('#from', '2026-11-10'); page.dispatch_event('#from', 'change')
        lab = page.inner_text('#recMonthLabel'); on = page.evaluate("document.querySelectorAll('.chips .on').length")
        page.click('.chips [data-period=week]'); lab2 = page.inner_text('#recMonthLabel')
        page.evaluate("setPeriod('month','2026-11-27')")
        return lab.lower() == 'período personalizado' and on == 0 and lab2.startswith('09/11'), f'{lab} → semana: {lab2}'
    safe('V04', 'v1.0', 'Datas digitadas viram período personalizado; botões retomam a visualização', t_custom)

    def t_export_period():
        page.evaluate("show('records');setPeriod('week','2026-11-27')")
        with page.expect_download() as d: page.click('#recCsv')
        f = OUT / 'semana.csv'; d.value.save_as(f); lines = [l for l in f.read_text(encoding='utf-8-sig').splitlines() if l.strip()]
        with page.expect_download() as d2: page.click('#recXlsx')
        f2 = OUT / 'semana.xlsx'; d2.value.save_as(f2); rows = openpyxl.load_workbook(f2)['Controle de Horas'].max_row - 4
        page.evaluate("setPeriod('month','2026-11-27')")
        return len(lines) - 1 == 5 and rows == 5, f'CSV {len(lines)-1} linhas · XLSX {rows} linhas ({d.value.suggested_filename})'
    safe('V05', 'v1.0', 'Exportar período exibido (Excel e CSV) em Registros', t_export_period)

    def t_clients():
        page.evaluate("show('settings')")
        for c in ['Cliente Alfa', 'Cliente Beta', 'cliente alfa']:
            page.fill('#newClient', c); page.click('#addClient'); page.wait_for_timeout(80)
        cl = page.evaluate("S.settings.clients"); dft = page.evaluate("S.settings.defaultClient")
        page.click('[data-default-client="Cliente Beta"]'); dft2 = page.evaluate("S.settings.defaultClient")
        page.evaluate("show('home')"); page.click('#addExtra'); pre = page.input_value('#eProject'); opts = page.evaluate("document.querySelectorAll('#clientOptions option').length")
        page.evaluate("document.querySelector('#extraDialog').close();show('settings')")
        page.click('[data-remove-client="Cliente Alfa"]'); after = page.evaluate("S.settings.clients"); page.click('#toast .toast-act'); undo = page.evaluate("S.settings.clients")
        page.fill('#name', 'Pessoa de teste'); page.click('#settingsForm button.primary'); kept = page.evaluate("S.settings.clients")
        ok = cl == ['Cliente Alfa', 'Cliente Beta'] and dft == 'Cliente Alfa' and dft2 == 'Cliente Beta' and pre == 'Cliente Beta' and opts == 2 and after == ['Cliente Beta'] and undo == ['Cliente Alfa', 'Cliente Beta'] and kept == undo
        return ok, f'lista {cl}, padrão {dft}→{dft2}, sugerido {pre}, opções {opts}, remover {after}, desfazer {undo}, após salvar ajustes {kept}'
    safe('V06', 'v1.0', 'Vários clientes: adicionar, sem duplicar, padrão ★, sugestão, remover e desfazer', t_clients)

    def t_clients_backup():
        page.evaluate("show('transfer')")
        with page.expect_download() as d: page.click('#backup')
        f = OUT / 'backup_clientes.json'; d.value.save_as(f); reset(page); import_file(page, '#restore', f)
        r = page.evaluate("[S.settings.clients, S.settings.defaultClient]")
        return r == [['Cliente Alfa', 'Cliente Beta'], 'Cliente Beta'], r
    safe('V07', 'v1.0', 'Clientes e cliente padrão viajam no backup JSON', t_clients_backup)

    rec('F99', 'Funcional', 'Nenhum erro de JavaScript durante toda a bateria', not page.errors, '; '.join(page.errors[:3]))
    br.close()

(OUT / 'results.json').write_text(json.dumps(results, ensure_ascii=False, indent=1), encoding='utf-8')
print(f'\nRESULTADO: {sum(r["ok"] for r in results)}/{len(results)} aprovados')
