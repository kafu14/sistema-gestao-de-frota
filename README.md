# Sistema de Gestão de Frota

Sistema para controlar uma frota de veículos e máquinas: abastecimentos, quilometragem, manutenções, revisões, pneus, documentos e plano de manutenção preventiva. Feito em **Excel + VBA**, com os dados num arquivo **JSON** e scripts em **Python** para importação e integração com rastreador veicular.

Nasceu para resolver um problema real: a frota de uma empresa com cerca de 35 veículos (ônibus, caminhões, caminhonetes, retroescavadeiras e motos) em três cidades era controlada por planilhas soltas. Esta é a versão **genérica e sem dados**, pronta para qualquer frota usar.

![Painel principal](docs/prints/01_painel.png)

> Todos os dados mostrados nas imagens e em `dados/exemplo_ficticio.json` são **fictícios**.

## Funcionalidades

- **Lançamentos:** leituras de KM (ou horímetro, para máquinas), abastecimentos, manutenções preventivas e corretivas (peças e mão de obra separadas), revisões e movimentação de pneus.
- **Cadastros:** veículos, motoristas (com vencimento de CNH e exame toxicológico), combustíveis com histórico de preços, fornecedores, postos e pneus.
- **Plano de manutenção:** itens por grupo de veículo (caminhão, ônibus, caminhonete, carro, moto, máquina), por KM, horas ou meses. A última troca é encontrada sozinha no histórico de revisões e manutenções, e o sistema mostra o que está vencido, próximo ou em dia.
- **Painel:** indicadores do período (KM rodado, custo de combustível, manutenção e revisões) e avisos das revisões mais próximas, pneus perto da troca, alinhamento e documentos ou CNH a vencer.
- **Consultas e relatórios:** lançamentos com filtros, histórico completo por placa, KM rodado por dia, gráficos mensais e custo por veículo. Tudo exporta para Excel ou CSV e imprime.
- **Edição segura:** editar e excluir registros com lixeira (`excluidos`) e trilha de auditoria (`auditoria`) no próprio arquivo de dados.
- **Proteção dos dados:** gravação em arquivo temporário conferido antes de substituir o original, backup automático diário e manual, e restauração de backup.
- **Validações:** leitura de KM menor que a anterior é bloqueada (pede justificativa), aviso de abastecimento em dobro, placa repetida bloqueada, campos obrigatórios.

| Plano de manutenção | Relatórios |
|---|---|
| ![Plano de manutenção](docs/prints/03_plano_manutencao.png) | ![Relatórios](docs/prints/04_relatorios.png) |

| Histórico por placa | KM rodado por dia |
|---|---|
| ![Histórico por placa](docs/prints/05_historico_placa.png) | ![KM por dia](docs/prints/06_km_por_dia.png) |

## Como funciona

```
 Sistema_Gestao_Frota.xlsm                      controle_de_frota.json
 ┌──────────────────────────────┐   lê / grava   ┌──────────────────────┐
 │ Telas (painel, lançamentos,  │ ─────────────► │ veiculos, motoristas │
 │ cadastros, consultas)        │ ◄───────────── │ abastecimentos, km,  │
 │ Abas DB_* = cópia de leitura │                │ manutencoes, revisoes│
 │ VBA: validação, cálculo de   │                │ plano, auditoria...  │
 │ KM, plano, relatórios        │                └──────────┬───────────┘
 └──────────────────────────────┘                           │
                                                            │ Python
                        integracoes/contele ── KM do GPS ───┘
```

- O **JSON é a única fonte dos dados**. As abas internas `DB_*` são refeitas a cada carga, o que evita planilhas corrompidas e facilita integrar com outras ferramentas.
- O **leitor e o gravador de JSON foram escritos em VBA** (`modJSON`), sem bibliotecas externas.
- O **KM rodado** é calculado sobre a maior sequência coerente de leituras (KM não diminui, limite de km/dia), combinando leituras do odômetro e o KM informado nos abastecimentos.

## Como usar

1. Baixe o repositório (**Code → Download ZIP**) e extraia numa pasta. Deixe `Sistema_Gestao_Frota.xlsm` e `controle_de_frota.json` **na mesma pasta**.
2. Clique com o botão direito no `.xlsm` → **Propriedades** → marque **Desbloquear** → OK. Arquivos baixados da internet vêm com as macros bloqueadas.
3. Abra no Excel (Windows) e clique em **Habilitar Conteúdo**.
4. Comece pelos cadastros: fornecedores (postos com o tipo **POSTO**), motoristas e veículos. Depois escolha o grupo de cada veículo em **Plano de manutenção → Configurar plano**.

Para **testar com dados fictícios**, troque o `controle_de_frota.json` pelo `dados/exemplo_ficticio.json` (renomeie para `controle_de_frota.json`) e clique em **Atualizar dados**. Para gerar outro exemplo: `python scripts/gerar_dados_exemplo.py`.

Cidades e tipos de fornecedor vêm com exemplos (MATRIZ, FILIAL 1...). Para trocar, reexiba a aba oculta `LISTAS` e edite as colunas I (cidades) e H (tipos de fornecedor).

> **Cuidado ao usar com dados reais num clone deste repositório:** o `controle_de_frota.json` passa a ter os dados da sua frota. Não faça commit dele.

## Integração com rastreador (Contele)

`integracoes/contele/km_gps_preencher.py` completa os dias sem leitura de KM usando a distância diária registrada pelo GPS do rastreador. Ele aceita relatórios de rotas exportados da Contele (`.xlsx`) ou um JSON com as distâncias por dia. A distância do GPS é ajustada entre as leituras reais do odômetro, para fechar com elas.

```
python integracoes/contele/km_gps_preencher.py controle_de_frota.json pasta_dos_relatorios          # só mostra
python integracoes/contele/km_gps_preencher.py controle_de_frota.json pasta_dos_relatorios --aplicar # grava (com backup)
```

## Estrutura

```
Sistema_Gestao_Frota.xlsm        planilha com telas, botões e VBA
controle_de_frota.json           banco de dados vazio (estrutura + plano de manutenção padrão)
codigo_vba/                      módulos VBA exportados, para ler o código no GitHub
dados/exemplo_ficticio.json      banco com dados fictícios para testar
scripts/gerar_dados_exemplo.py   gera o banco fictício
scripts/exportar_modulos.ps1     exporta os módulos VBA da planilha para codigo_vba/
integracoes/contele/             KM pelo GPS do rastreador
docs/prints/                     imagens das telas
```

## Tecnologias

Excel / VBA · JSON · Python 3 · PowerShell (automação do Excel via COM) · integração com rastreador veicular

## Requisitos e limitações

- Excel para Windows com macros habilitadas (não funciona no Excel Online nem no Mac).
- Pensado para um usuário por vez. O JSON pode ficar numa pasta de rede, mas não há trava contra duas pessoas gravando ao mesmo tempo.
- Python 3 só é necessário para os scripts. Para ler relatórios `.xlsx` da Contele: `pip install openpyxl`.

## Autor

**Elionilson Viana**: Gerente de Frota e estudante de Ciência da Computação (IFPA).
[LinkedIn](https://www.linkedin.com/in/elionilson-viana-075206326) · [GitHub](https://github.com/kafu14)

Licença [MIT](LICENSE).
