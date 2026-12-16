#!/usr/bin/env python3
"""Gera convenios/convenios.json (só dados públicos) a partir da planilha
"TERMOS DE CONVÊNIO CELEBRADOS" e mescla os locais vindos das pastas dos alunos.

Uso: python3 build_convenios.py PLANILHA.xlsx JSON_EXISTENTE JSON_SAIDA [novos.json]
  - novos.json (opcional): lista de locais extraídos de termos novos nas pastas
    dos alunos, com as chaves nome, cnpj, rua, bairro, cep, cidade, uf, telefone, tipo.
Campos pessoais (representante, supervisor, CRF, e-mails) nunca são gravados.
"""
import json, re, sys, unicodedata, datetime, collections
import openpyxl

PUB = ['nome', 'cnpj', 'rua', 'bairro', 'cep', 'cidade', 'uf', 'telefone', 'tipo']
UFS = set('AC AL AP AM BA CE DF ES GO MA MT MS MG PA PB PR PE PI RJ RN RS RO RR SC SP SE TO'.split())
LOWER = {'da', 'de', 'do', 'das', 'dos', 'e', 'em', 'na', 'no', 'a', 'o'}
PUBLICO = re.compile(r'prefeitura|secretaria|munic[ií]p|fundo municipal|ubs|unidade b[aá]sica|estado d|governo|sus\b|departamento municipal|farm[aá]cia b[aá]sica|consórcio|consorcio', re.I)


def strip_acc(s):
    return ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn')


def key(s):
    return re.sub(r'\s+', ' ', strip_acc(str(s or '')).lower()).strip()


def titlecase(s):
    s = re.sub(r'\s+', ' ', str(s or '')).strip()
    if not s:
        return ''
    if s.upper() == s or s.lower() == s:
        parts = s.lower().split(' ')
        s = ' '.join(p if (i and p in LOWER) else p[:1].upper() + p[1:] for i, p in enumerate(parts))
    return s


def digits(s):
    return re.sub(r'\D', '', str(s or ''))


def cnpj_ok(c):
    if len(c) != 14 or len(set(c)) == 1:
        return False
    def dv(n):
        w = [5,4,3,2,9,8,7,6,5,4,3,2] if n == 12 else [6,5,4,3,2,9,8,7,6,5,4,3,2]
        r = sum(int(c[i]) * w[i] for i in range(n)) % 11
        return 0 if r < 2 else 11 - r
    return dv(12) == int(c[12]) and dv(13) == int(c[13])


def fmt_cnpj(c):
    c = digits(c)
    if len(c) < 14 and len(c) >= 11:
        c = c.zfill(14)
    return f'{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}' if len(c) == 14 else ''


def fmt_cep(c):
    c = digits(c)
    if len(c) == 7:
        c = '0' + c
    return f'{c[:5]}-{c[5:]}' if len(c) == 8 else ''


def fmt_fone(f):
    x = digits(f)
    if x.startswith('55') and len(x) in (12, 13):
        x = x[2:]
    if len(x) == 11:
        return f'({x[:2]}) {x[2:7]}-{x[7:]}'
    if len(x) == 10:
        return f'({x[:2]}) {x[2:6]}-{x[6:]}'
    return str(f or '').strip() if len(x) >= 8 else ''


# grafias corrigidas (chave sem acento/minúscula -> nome oficial)
ALIAS = {
    's. do livramento': "Sant'Ana do Livramento", 'santana do livramento': "Sant'Ana do Livramento", "sant'ana do livramento": "Sant'Ana do Livramento",
    's. j. meriti': 'São João de Meriti', 'sao joao del rei': 'São João del-Rei', 'sao joao del-rei': 'São João del-Rei',
    'itaborai': 'Itaboraí', 'mondai': 'Mondaí', 'marataizes': 'Marataízes',
}
# cidade errada na planilha, corrigida pelo CEP (prefixo de 5 dígitos -> cidade)
CEP_CIDADE = {'78455': 'Lucas do Rio Verde', '68270': 'Oriximiná'}


def fix_city(c, cep):
    c = re.sub(r'[.,;]\s*\d[\d\s-]*$', '', str(c or '')).strip()
    c = titlecase(c)
    c = ALIAS.get(key(c), c)
    p = digits(cep)[:5]
    if p in CEP_CIDADE and key(c) != key(CEP_CIDADE[p]):
        c = CEP_CIDADE[p]
    return c


def clean(r, origem):
    nome = titlecase(r.get('nome'))
    nome = re.sub(r'\b(Ltda|Me|Epp|Eireli|S/a|S\.a\.?|Sa|Cia|Ubs|Sus|Rj|Sp)\b', lambda m: {'S.a': 'S.A.', 'S.a.': 'S.A.', 'Cia': 'Cia'}.get(m.group(0), m.group(0).upper()), nome)
    uf = str(r.get('uf') or '').strip().upper()[:2]
    cidade = fix_city(r.get('cidade'), r.get('cep'))
    if not nome or uf not in UFS or not cidade:
        return None  # sem cidade/UF não dá para listar
    tipo = str(r.get('tipo') or '').strip().capitalize()
    if tipo not in ('Pública', 'Privada'):
        tipo = 'Pública' if PUBLICO.search(nome) else 'Privada'
    return {
        'nome': nome,
        'cnpj': fmt_cnpj(r.get('cnpj')),
        'rua': re.sub(r'\s+', ' ', str(r.get('rua') or '')).strip(),
        'bairro': titlecase(r.get('bairro')),
        'cep': fmt_cep(r.get('cep')),
        'cidade': cidade,
        'uf': uf,
        'telefone': fmt_fone(r.get('telefone')),
        'tipo': tipo,
        'origem': origem,
    }


def from_sheet(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb['Cadastro de Concedentes']
    head = None
    rows = []
    for row in ws.iter_rows(values_only=True):
        if head is None:
            if row and 'Razão Social' in [str(c or '').strip() for c in row]:
                head = [str(c or '').strip() for c in row]
            continue
        g = lambda name: row[head.index(name)] if name in head else None
        if not g('Razão Social'):
            continue
        if key(g('Status')) not in ('ativo', ''):
            continue  # encerrados/pendentes ficam fora
        rows.append(clean({'nome': g('Razão Social'), 'cnpj': g('CNPJ'), 'rua': g('Rua / Número'), 'bairro': g('Bairro'),
                           'cep': g('CEP'), 'cidade': g('Cidade'), 'uf': g('UF'), 'telefone': g('Telefone'),
                           'tipo': g('Tipo (Pública/Privada)')}, 'planilha'))
    return [r for r in rows if r]


def ident(r):
    c = digits(r['cnpj'])
    return 'c' + c if len(c) == 14 else 'n' + key(r['nome']) + '|' + key(r['cidade']) + '|' + r['uf']


def main():
    planilha, existente, saida = sys.argv[1:4]
    novos_path = sys.argv[4] if len(sys.argv) > 4 else None
    base = from_sheet(planilha)
    try:
        old = json.load(open(existente, encoding='utf-8')).get('locais', [])
    except Exception:
        old = []
    extra = [r for r in old if r.get('origem') == 'pasta']
    if novos_path:
        hoje = datetime.date.today().isoformat()
        for r in json.load(open(novos_path, encoding='utf-8')):
            c = clean(r, 'pasta')
            if c:
                c['incluido'] = hoje
                extra.append(c)
    seen, out = set(), []
    for r in base + extra:  # planilha tem prioridade
        k = ident(r)
        if k in seen:
            continue
        seen.add(k)
        out.append(r)
    # unifica grafias de cidade (com/sem acento, maiúsculas) dentro de cada UF
    votes = collections.defaultdict(collections.Counter)
    for r in out:
        votes[(r['uf'], key(r['cidade']))][r['cidade']] += 1
    best = {k: max(c.items(), key=lambda kv: (kv[0] != strip_acc(kv[0]), kv[1]))[0] for k, c in votes.items()}
    for r in out:
        r['cidade'] = best[(r['uf'], key(r['cidade']))]
    out.sort(key=lambda r: (r['uf'], key(r['cidade']), key(r['nome'])))
    agora = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=-3)))
    json.dump({'atualizado': agora.strftime('%Y-%m-%dT%H:%M:%S-03:00'), 'total': len(out), 'locais': out},
              open(saida, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    novos_aceitos = sum(1 for r in out if r.get('incluido') == datetime.date.today().isoformat())
    das_pastas = sum(1 for r in out if r['origem'] == 'pasta')
    print(f'{len(out)} locais publicados ({len(out) - das_pastas} da planilha, {das_pastas} das pastas dos alunos; {novos_aceitos} novos hoje)')


if __name__ == '__main__':
    main()
