"""Completa as leituras de KM com a distância diária do rastreador (GPS) da Contele.

Uso:
    python km_gps_preencher.py <controle_de_frota.json> <fonte> [--pular PLACA,PLACA] [--aplicar]

<fonte> pode ser:
  - uma pasta com relatórios de rotas exportados da Contele (.xlsx; precisa do pacote openpyxl), ou
  - um arquivo .json no formato {"distancias_m": {"PLACA": {"AAAA-MM-DD": metros}}}
    (por exemplo, montado a partir do relatório de KM da frota da API/MCP da Contele).

Só preenche dias em que o veículo andou no GPS e que ainda não têm nenhum KM no sistema (leitura,
abastecimento ou manutenção). O odômetro do rastreador é ignorado; vale só a distância percorrida.
Pontos de apoio = KM já lançados que não diminuem:
  - entre dois apoios: distância do GPS ajustada para fechar com o apoio seguinte;
  - depois do último apoio: apoio + distância do GPS; antes do primeiro: apoio - distância do GPS.
Sem --aplicar, só mostra o que faria. Com --aplicar, faz backup do JSON antes de gravar.
Pode rodar de novo: dias que já têm KM são pulados.
"""
import argparse
import datetime
import glob
import json
import os
import re
import shutil
import sys
from collections import defaultdict

ORIGEM = 'distância GPS Contele'


def norm(p):
    return re.sub(r'[\s\-]', '', str(p or '')).upper()


def data_de(texto):
    try:
        return datetime.date.fromisoformat(str(texto)[:10])
    except ValueError:
        return None


def ler_gps(fonte):
    """distância (km) por placa e dia"""
    gps = defaultdict(lambda: defaultdict(int))
    if fonte.lower().endswith('.json'):
        for p, dias_m in json.load(open(fonte, encoding='utf-8'))['distancias_m'].items():
            for dt, m in dias_m.items():
                gps[norm(p)][datetime.date.fromisoformat(dt)] += round(m / 1000)
        return gps
    import openpyxl  # só necessário para os relatórios .xlsx
    for f in sorted(glob.glob(os.path.join(fonte, '*.xlsx'))):
        # colunas do relatório de rotas: B = placa, G = data (dd/mm/aaaa), M = distância total (km)
        for r in openpyxl.load_workbook(f, data_only=True).active.iter_rows(min_row=2, values_only=True):
            if r[1]:
                gps[norm(r[1])][datetime.datetime.strptime(r[6], '%d/%m/%Y').date()] += r[12] or 0
    return gps


def km_lancados(d):
    """KM já registrados por placa e dia (leituras válidas, abastecimentos e manutenções)"""
    lancado = defaultdict(lambda: defaultdict(list))
    for k in d['km_atual']:
        if k.get('status_leitura', 'VALIDA') == 'VALIDA' and data_de(k.get('data')) and isinstance(k.get('km'), (int, float)):
            lancado[norm(k['veiculo'])][data_de(k['data'])].append(k['km'])
    for lista, campo in (('abastecimentos', 'data'), ('manutencoes', 'data_realizada')):
        for r in d[lista]:
            km = r.get('km_atual')
            if data_de(r.get(campo)) and isinstance(km, (int, float)) and km > 0:
                lancado[norm(r.get('veiculo'))][data_de(r.get(campo))].append(km)
    return lancado


def estimar(dias, apoios, dt, ini, fim):
    """KM estimado no fim do dia dt; devolve (km, explicação) ou None"""
    antes = [a for a in apoios if a[0] < dt]
    depois = [a for a in apoios if a[0] > dt]
    # apoio fora do período do relatório: entre ele e o relatório o veículo rodou sem GPS
    antes_dentro = bool(antes) and antes[-1][0] >= ini - datetime.timedelta(days=1)
    depois_dentro = bool(depois) and depois[0][0] <= fim
    if antes_dentro and depois_dentro:
        (da, ka), (db, kb) = antes[-1], depois[0]
        total = sum(v for x, v in dias.items() if da < x <= db)
        ate = sum(v for x, v in dias.items() if da < x <= dt)
        fator = (kb - ka) / total if total else 0
        return round(ka + ate * fator), f'{dias[dt]} km no dia; ajustado entre {da:%d/%m} ({ka}) e {db:%d/%m} ({kb}), fator {fator:.2f}'
    if depois_dentro or (depois and not antes):
        db, kb = depois[0]
        km = kb - sum(v for x, v in dias.items() if dt < x <= db)
        como = f'{dias[dt]} km no dia; contado para trás de {db:%d/%m} ({kb})'
        if antes and km < antes[-1][1]:
            km, como = antes[-1][1], como + f'; limitado ao KM de {antes[-1][0]:%d/%m}'
        return km, como
    if antes:
        da, ka = antes[-1]
        km = ka + sum(v for x, v in dias.items() if da < x <= dt)
        como = f'{dias[dt]} km no dia; a partir de {da:%d/%m} ({ka})'
        if depois and km > depois[0][1]:
            km, como = depois[0][1], como + f'; limitado ao KM de {depois[0][0]:%d/%m}'
        return km, como
    return None


def main():
    ap = argparse.ArgumentParser(description='Completa leituras de KM com a distância diária do GPS da Contele.')
    ap.add_argument('banco', help='arquivo controle_de_frota.json')
    ap.add_argument('fonte', help='pasta com relatórios .xlsx ou arquivo .json com distancias_m')
    ap.add_argument('--pular', default='', help='placas a ignorar, separadas por vírgula')
    ap.add_argument('--aplicar', action='store_true', help='grava no banco (sem isso, só mostra)')
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

    pular = {norm(p) for p in a.pular.split(',') if p.strip()}
    d = json.load(open(a.banco, encoding='utf-8-sig'))
    cadastro = {norm(v['placa']): v['placa'] for v in d['veiculos']}
    gps, lancado = ler_gps(a.fonte), km_lancados(d)

    novas = []
    for pn in sorted(gps):
        if pn in pular:
            continue
        if pn not in cadastro:
            print(f'\n{pn}: placa fora do cadastro, ignorada')
            continue
        dias = gps[pn]
        ini, fim = min(dias), max(dias)
        apoios, maior = [], 0
        for dt in sorted(lancado[pn]):
            km = max(lancado[pn][dt])
            if km >= maior:
                apoios.append((dt, km))
                maior = km
        print(f'\n{cadastro[pn]}: {ini:%d/%m} a {fim:%d/%m}, {sum(dias.values())} km no GPS')
        for dt in [x for x in sorted(dias) if x not in lancado[pn] and dias[x] > 0]:
            r = estimar(dias, apoios, dt, ini, fim)
            if r is None:
                print(f'  {dt:%d/%m}: sem nenhum KM de apoio, pulado')
                continue
            print(f'  {dt:%d/%m} {dias[dt]:>4} km -> {r[0]:>7}   ({r[1]})')
            novas.append((cadastro[pn], dt, r[0], r[1]))

    print(f'\n{len(novas)} leituras novas')
    if not a.aplicar:
        print('(só conferência; use --aplicar para gravar)')
        return
    if not novas:
        return

    agora = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    pasta_bkp = os.path.join(os.path.dirname(os.path.abspath(a.banco)), 'backups')
    os.makedirs(pasta_bkp, exist_ok=True)
    copia = os.path.join(pasta_bkp, 'controle_de_frota_antes_km_gps_' + datetime.datetime.now().strftime('%Y-%m-%d_%Hh%Mm%Ss') + '.json')
    shutil.copy2(a.banco, copia)
    excluidas = [e['registro'].get('id') or 0 for e in d.get('excluidos', []) if e.get('lista') == 'km_atual' and 'registro' in e]
    prox = max([k.get('id') or 0 for k in d['km_atual']] + excluidas + [0]) + 1
    for placa, dt, km, como in novas:
        d['km_atual'].append({'id': prox, 'data': dt.isoformat(), 'veiculo': placa, 'km': km, 'status_leitura': 'VALIDA',
                              'justificativa': f'{ORIGEM}: {como}', 'registrado_em': agora})
        prox += 1
    d.setdefault('auditoria', []).append({'data_hora': agora, 'acao': 'IMPORTAR', 'lista': 'km_atual', 'codigo': None,
                                          'observacao': f'{len(novas)} leituras de KM estimadas pela {ORIGEM}'})
    tmp = a.banco + '.tmp'
    with open(tmp, 'w', encoding='utf-8', newline='\n') as f:
        json.dump(d, f, ensure_ascii=False, indent=2)
    json.load(open(tmp, encoding='utf-8'))  # confere antes de substituir
    os.replace(tmp, a.banco)
    print('gravado. cópia do original em: ' + copia)


if __name__ == '__main__':
    main()
