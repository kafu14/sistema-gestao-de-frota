"""Gera um banco de dados de EXEMPLO (dados ficticios) para testar o Sistema de Gestao de Frota.

Uso:
    python gerar_dados_exemplo.py [arquivo_saida.json] [--base controle_de_frota.json]

- Parte do banco vazio (--base, padrao: controle_de_frota.json da raiz) para manter a estrutura e o plano de manutencao.
- Cria 8 veiculos de grupos diferentes, 6 motoristas, postos e oficinas, e 4 meses de leituras de KM,
  abastecimentos, manutencoes corretivas e trocas de oleo coerentes com o plano de manutencao.
- Todos os nomes, placas e valores sao inventados. A semente fixa gera sempre o mesmo resultado.
"""
import argparse
import datetime as dt
import json
import os
import random

AQUI = os.path.dirname(os.path.abspath(__file__))
INICIO = dt.date(2026, 8, 1)
FIM = dt.date(2026, 11, 25)
REGISTRO = '2026-11-25 18:00:00'

# placa, tipo, modelo, grupo, cidade, ano, cor, odometro inicial, uso por dia, km por litro (ou litros por hora),
# combustivel, motorista
VEICULOS = [
    ('DEM1A11', 'CAMINHONETE', 'NISSAN FRONTIER XE', 'CAMINHONETE', 'MATRIZ', 2022, 'BRANCA', 61200, 120, 9.5, 'DIESEL S10', 'JOAO EXEMPLO'),
    ('DEM2B22', 'CAMINHONETE', 'CHEVROLET S10 LT', 'CAMINHONETE', 'FILIAL 1', 2023, 'PRATA', 38400, 140, 9.0, 'DIESEL S10', 'MARIA EXEMPLO'),
    ('DEM3C33', 'CARRO', 'FIAT STRADA FREEDOM', 'CARRO', 'MATRIZ', 2024, 'BRANCA', 15300, 70, 11.5, 'GASOLINA', 'ANA EXEMPLO'),
    ('DEM4D44', 'ONIBUS', 'MERCEDES-BENZ OF-1519', 'ONIBUS', 'MATRIZ', 2015, 'BRANCA', 412000, 95, 3.4, 'DIESEL', 'PEDRO EXEMPLO'),
    ('DEM5E55', 'CAMINHAO TRUCK', 'VW CONSTELLATION 24.280', 'CAMINHAO', 'FILIAL 1', 2019, 'BRANCA', 198500, 110, 3.0, 'DIESEL', 'LUCAS EXEMPLO'),
    ('DEM6F66', 'CAMINHAO CACAMBA', 'IVECO TECTOR 240E30', 'CAMINHAO', 'MATRIZ', 2021, 'AMARELA', 87900, 60, 2.6, 'DIESEL', 'CARLA EXEMPLO'),
    ('DEM7G77', 'MOTO', 'HONDA CG 160 CARGO', 'MOTO', 'MATRIZ', 2023, 'VERMELHA', 22100, 45, 38.0, 'GASOLINA', 'ANA EXEMPLO'),
    ('RETRO-01', 'RETROESCAVADEIRA', 'RETROESCAVADEIRA 4X4', 'MAQUINA', 'FILIAL 1', 2018, 'AMARELA', 4210, 5, 7.0, 'DIESEL', 'LUCAS EXEMPLO'),
]
MOTORISTAS = [
    ('JOAO EXEMPLO', 'B', 380), ('MARIA EXEMPLO', 'B', 25), ('ANA EXEMPLO', 'AB', 900),
    ('PEDRO EXEMPLO', 'D', 610), ('LUCAS EXEMPLO', 'E', 200), ('CARLA EXEMPLO', 'E', 45),
]
PRECOS = {'GASOLINA': 6.19, 'ETANOL': 4.39, 'DIESEL': 6.29, 'DIESEL S10': 6.49}
POSTOS = [('POSTO MODELO CENTRO', 'MATRIZ'), ('POSTO MODELO RODOVIA', 'MATRIZ'), ('POSTO MODELO FILIAL', 'FILIAL 1')]
FORNECEDORES = [('OFICINA MODELO', 'MATRIZ', 'MECÂNICA'), ('AUTO PEÇAS MODELO', 'MATRIZ', 'AUTO PEÇAS'),
                ('BORRACHARIA MODELO', 'FILIAL 1', 'BORRACHARIA'), ('ELÉTRICA MODELO', 'MATRIZ', 'ELETRICISTA AUTOMOTIVO')]
CORRETIVAS = [('Troca das pastilhas de freio dianteiras', 320, 150), ('Reparo no sistema elétrico (alternador)', 480, 200),
              ('Troca da correia do alternador', 140, 90), ('Substituição de lâmpadas e farol', 95, 40),
              ('Reparo na suspensão (bucha da bandeja)', 260, 180), ('Troca da bateria', 690, 0),
              ('Conserto de pneu furado', 0, 40), ('Troca do amortecedor traseiro', 780, 220)]
OLEO = {'CAMINHONETE': 10000, 'CARRO': 10000, 'ONIBUS': 15000, 'CAMINHAO': 15000, 'MOTO': 3000, 'MAQUINA': 250}


def dias(a, b):
    d = a
    while d <= b:
        yield d
        d += dt.timedelta(days=1)


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument('saida', nargs='?', default=os.path.join(AQUI, '..', 'dados', 'exemplo_ficticio.json'))
    ap.add_argument('--base', default=os.path.join(AQUI, '..', 'controle_de_frota.json'))
    a = ap.parse_args()
    rnd = random.Random(2026)
    d = json.load(open(a.base, encoding='utf-8'))

    d['combustiveis'] = [{'id': i + 1, 'combustivel': c, 'unidade_consumo': None, 'preco_litro': p,
                          'preco_vigencia': INICIO.isoformat(), 'historico_precos': [{'data': INICIO.isoformat(), 'preco_litro': p}]}
                         for i, (c, p) in enumerate(PRECOS.items())]
    d['postos'] = [{'id': i + 1, 'nome_do_posto': n, 'endereco': c, 'observacoes': None, 'registrado_em': REGISTRO}
                   for i, (n, c) in enumerate(POSTOS)]
    d['fornecedores'] = [{'id': i + 1, 'nome_do_fornecedor': n, 'endereco': c, 'observacoes': t, 'contato': None, 'registrado_em': REGISTRO}
                         for i, (n, c, t) in enumerate(FORNECEDORES)]
    d['motoristas'] = [{'id': i + 1, 'nome': n, 'endereco': 'MATRIZ', 'telefone': None, 'identidade': None, 'cpf': None,
                        'cnh_categoria': cat, 'vencimento_cnh': (FIM + dt.timedelta(days=venc)).isoformat(), 'status': 'Em dia',
                        'vencimento_toxicologico': None, 'status_cadastro': 'ATIVO', 'registrado_em': REGISTRO}
                       for i, (n, cat, venc) in enumerate(MOTORISTAS)]
    id_mot = {m['nome']: m['id'] for m in d['motoristas']}
    d['veiculos'] = []
    for i, v in enumerate(VEICULOS):
        placa, tipo, modelo, grupo, cidade, ano, cor, odo = v[:8]
        d['veiculos'].append({'id': i + 1, 'tipo_de_veiculo': tipo, 'placa': placa, 'modelo': modelo, 'grupo': grupo, 'cor': cor,
                              'ano': ano, 'cidade': cidade, 'km_inicial': odo, 'status': 'Em dia', 'status_cadastro': 'ATIVO',
                              'vencimento_de_documentacao': (FIM + dt.timedelta(days=rnd.choice([12, 40, 95, 160, 210, 300]))).isoformat(),
                              'registrado_em': REGISTRO})

    km, abast, manut, rev = [], [], [], []
    for placa, tipo, modelo, grupo, cidade, ano, cor, odo, uso, consumo, comb, motorista in VEICULOS:
        horas = grupo == 'MAQUINA'
        posto = next(p for p, c in POSTOS if c == cidade)
        tanque = 0.0
        ultima_troca = odo - rnd.uniform(0.3, 0.95) * OLEO[grupo]
        for dia in dias(INICIO, FIM):
            if dia.weekday() == 6:                      # domingo parado
                continue
            rodado = max(0.0, rnd.gauss(uso, uso * 0.25))
            odo += rodado
            tanque += rodado * consumo if horas else rodado / consumo
            if (dia.weekday() in (1, 4)) or dia == FIM:   # leitura de KM duas vezes por semana
                km.append((dia, placa, round(odo, 1) if horas else int(odo)))
            limite = 150 if horas else (12 if grupo == 'MOTO' else (45 if grupo in ('CARRO', 'CAMINHONETE') else 160))
            if tanque >= limite:
                litros = round(tanque * rnd.uniform(0.97, 1.03), 2)
                preco = PRECOS[comb]
                abast.append({'data': dia, 'veiculo': placa, 'motorista': motorista, 'km_atual': round(odo, 1) if horas else int(odo),
                              'tipo_de_combustivel': comb, 'posto': posto, 'quantidade': litros, 'quantidade_estimada': litros,
                              'preco_litro': preco, 'valor': round(litros * preco, 2), 'observacoes': 'Dado fictício de exemplo'})
                tanque = 0.0
            if odo - ultima_troca >= OLEO[grupo]:
                pecas = {'MOTO': 60, 'CARRO': 220, 'CAMINHONETE': 380, 'MAQUINA': 650}.get(grupo, 900)
                rev.append({'data': dia, 'veiculo': placa, 'motorista': motorista, 'cidade': cidade, 'fornecedor': 'OFICINA MODELO',
                            'km_atual': round(odo, 1) if horas else int(odo), 'valor_pecas': pecas, 'valor_mao_obra': round(pecas * 0.3),
                            'valor': pecas + round(pecas * 0.3), 'descricao': 'Troca de óleo do motor e filtro de óleo',
                            'nota_fiscal': None, 'origem_manutencao': [], 'manutencao_relacionada': None})
                ultima_troca = odo
            if rnd.random() < 0.012:
                desc, pecas, mo = rnd.choice(CORRETIVAS)
                manut.append({'controle_por_data_ou_km': 'DATA', 'data_agendada': dia, 'km_para_o_servico': None, 'veiculo': placa,
                              'km_atual': round(odo, 1) if horas else int(odo), 'tipo': 'CORRETIVA', 'controle': 'Manutenção',
                              'servico_executado': desc, 'valor': pecas + mo, 'fornecedor': rnd.choice(['OFICINA MODELO', 'ELÉTRICA MODELO']),
                              'foi_realizado': 'SIM', 'data_realizada': dia, 'status': 'Realizado', 'nota_fiscal': None,
                              'observacoes': 'Dado fictício de exemplo', 'motorista': motorista, 'cidade': cidade,
                              'valor_pecas': pecas, 'valor_mao_obra': mo})

    def iso(r, *campos):
        for c in campos:
            if isinstance(r.get(c), dt.date):
                r[c] = r[c].isoformat()
        return r

    d['km_atual'] = [{'id': i + 1, 'data': dia.isoformat(), 'veiculo': p, 'km': k, 'status_leitura': 'VALIDA',
                      'justificativa': None, 'registrado_em': REGISTRO} for i, (dia, p, k) in enumerate(sorted(km))]
    d['abastecimentos'] = [dict(cod=i + 1, **iso(r, 'data'), motorista_id=id_mot[r['motorista']], registrado_em=REGISTRO)
                           for i, r in enumerate(sorted(abast, key=lambda r: r['data']))]
    d['manutencoes'] = [dict(cod=i + 1, **iso(r, 'data_agendada', 'data_realizada'), motorista_id=id_mot[r['motorista']], registrado_em=REGISTRO)
                        for i, r in enumerate(sorted(manut, key=lambda r: r['data_agendada']))]
    d['revisoes'] = [dict(id=i + 1, **iso(r, 'data'), motorista_id=id_mot[r['motorista']], registrado_em=REGISTRO)
                     for i, r in enumerate(sorted(rev, key=lambda r: r['data']))]

    with open(a.saida, 'w', encoding='utf-8', newline='\n') as f:
        json.dump(d, f, ensure_ascii=False, indent=2)
    print(f"{a.saida}: {len(d['veiculos'])} veículos, {len(d['motoristas'])} motoristas, {len(d['km_atual'])} leituras de KM, "
          f"{len(d['abastecimentos'])} abastecimentos, {len(d['manutencoes'])} manutenções, {len(d['revisoes'])} revisões")


if __name__ == '__main__':
    main()
