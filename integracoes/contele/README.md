# Integração com o rastreador Contele

`km_gps_preencher.py` completa as leituras de KM dos dias em que o veículo andou mas ninguém anotou o odômetro, usando a distância diária registrada pelo GPS do rastreador.

## De onde vêm os dados

- **Relatórios de rotas (.xlsx)** exportados do Contele Fleet: coloque os arquivos numa pasta e passe a pasta. Precisa do pacote `openpyxl`.
- **JSON de distâncias** no formato abaixo, montado por exemplo a partir do relatório de KM da frota da API da Contele (distância em metros por dia; a data final da consulta é exclusiva):

```json
{"distancias_m": {"ABC1D23": {"2026-11-18": 118000, "2026-11-19": 125000}}}
```

## Como o KM é estimado

- O odômetro do rastreador é ignorado. Ele costuma ser acertado em datas diferentes e diverge do painel; vale só a distância percorrida.
- Os pontos de apoio são os KM já lançados no sistema (leituras, abastecimentos e manutenções) que não diminuem.
- Entre dois apoios, a distância do GPS é ajustada proporcionalmente para fechar com o apoio seguinte. Depois do último apoio, soma a distância. Antes do primeiro, subtrai.
- Dias que já têm KM são pulados, então o script pode rodar de novo sem duplicar.
- Sem `--aplicar`, só mostra o que faria. Com `--aplicar`, faz backup do JSON e registra a importação na auditoria.

## Uso

```
python km_gps_preencher.py ../../controle_de_frota.json pasta_dos_relatorios
python km_gps_preencher.py ../../controle_de_frota.json distancias.json --pular ABC1D23 --aplicar
```
