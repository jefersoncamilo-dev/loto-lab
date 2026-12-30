# Lotofácil por UF: tratativa e reconciliação auditável

[![Testes](https://github.com/jefersoncamilo-dev/loto-lab/actions/workflows/tests.yml/badge.svg)](https://github.com/jefersoncamilo-dev/loto-lab/actions/workflows/tests.yml)
[![Licença: MIT](https://img.shields.io/badge/licen%C3%A7a-MIT-blue.svg)](LICENSE)

Pipeline em Python que padroniza a planilha `Lotofácil_todos_UF.xlsx` e reconcilia os
ganhadores de 15 acertos por local e por UF. A aba original `LOTOFÁCIL` é preservada
sem alterações, para auditoria.

## Arquivos

| Arquivo | Conteúdo |
|---|---|
| `processar_lotofacil_todos_uf.py` | Script principal (CLI). |
| `test_processar_lotofacil.py` | Testes `pytest`. |
| `requirements.txt` | Dependências Python. |
| `.github/workflows/tests.yml` | Integração contínua (GitHub Actions). |
| `LICENSE` | Licença MIT. |
| `CHANGELOG.md` | Histórico de versões. |
| `CONTRIBUTING.md` | Guia de contribuição. |
| `CODE_OF_CONDUCT.md` | Código de conduta. |
| `SECURITY.md` | Política de segurança e como relatar vulnerabilidades. |
| `entrada/Lotofácil_todos_UF.xlsx` | Cópia da planilha de origem. O script nunca grava nela. |
| `Lotofácil_todos_UF_tratada.xlsx` | Planilha de saída. |
| `locais_reconciliados.csv` | Locais reconciliados: UTF-8 com BOM, separador `;`, decimal `,`. |

## Como rodar

Requisitos: Python 3.11 ou mais recente, com `pandas`, `openpyxl`, `numpy` e `pytest`.

```powershell
python -m pip install -r requirements.txt
```

```powershell
python processar_lotofacil_todos_uf.py --input "entrada\Lotofácil_todos_UF.xlsx"
```

```powershell
python -m pytest -q test_processar_lotofacil.py
```

| Opção | Padrão | Descrição |
|---|---|---|
| `--input` | procura `Lotofácil_todos_UF_padronizada.xlsx` e depois `Lotofácil_todos_UF.xlsx` no diretório atual | Planilha de entrada. |
| `--output` | `Lotofácil_todos_UF_tratada.xlsx` | Planilha de saída. |
| `--metodo` | `uf_ficticia` | `uf_ficticia`, `base_resto` ou `proporcional_historico`. |
| `--csv` | `locais_reconciliados.csv`, na mesma pasta da saída | Caminho do CSV. |
| `--csv-sep` | `;` | Separador do CSV. Com `;` o decimal é `,`; com outro separador, `.`. |

O script termina com código 0 quando as verificações principais passam e com código 1
se alguma falhar (ver "Verificações automáticas"). Ao final, ele imprime no terminal os totais e a confirmação de que `CEIL`
não foi usado.

## Regras de tratamento

### Acumulados
- `Ganhadores 15 acertos == 0` gera `acumulado_sem_ganhador = True`.
- Nesses concursos, `Cidade / UF` vazia é esperada. Ela não gera divergência, não gera
  ocorrência e não cria linhas em `Locais_Reconciliados`.
- `Observação` é texto livre e não precisa estar preenchida. Dela são extraídos
  metadados opcionais: `obs_menciona_acumulou`, `obs_estimativa_proximo_rs` e
  `obs_acumulado_proximo_rs`.

### Padronização de `Cidade / UF`
- Converte para caixa alta, colapsa espaços repetidos, remove espaços em volta de `/` e
  usa `; ` como separador. Itens vazios e `0` são descartados.
- O valor original fica em `cidade_uf_bruto` (por concurso) e em `local_bruto` (por local).
- "Canal Eletrônico" e "CANAL ELETRONICO" viram `CANAL ELETRONICO`. Os nomes de cidades
  mantêm os acentos; a coluna `cidade_chave` traz o nome sem acento, para agrupar.

### Correções explícitas de dados da fonte
Cada correção está escrita uma a uma no script e gera uma ocorrência do tipo `INFO`.
O dado original nunca é sobrescrito.

| Concurso | Fonte | Corrigido | Constante | Ocorrência |
|---|---|---|---|---|
| 2030 | `SANTA HELENA DE GOIAS/G` | `.../GO` | `CORRECOES_UF_TRUNCADA` | `UF_TRUNCADA_CORRIGIDA` |
| 2034 | `FORTALEZA/C` | `.../CE` | `CORRECOES_UF_TRUNCADA` | `UF_TRUNCADA_CORRIGIDA` |
| 16 | `R$1.200.00,00` | R$ 1.200.000,00 | `CORRECOES_VALOR_OBS` | `OBSERVACAO_VALOR_CORRIGIDO` |
| 50, 52 | `R$1.500.000,0000` | R$ 1.500.000,00 | `CORRECOES_VALOR_OBS` | `OBSERVACAO_VALOR_CORRIGIDO` |
| 97 | `R$1.300.00,00` | R$ 1.300.000,00 | `CORRECOES_VALOR_OBS` | `OBSERVACAO_VALOR_CORRIGIDO` |

As correções da `Observação` só afetam os metadados extraídos. O texto continua igual
ao da fonte.

### Divergências
Para concursos com `ganhadores_15 > 0`:

- `qtd_locais_listados` = número de itens em `Cidade / UF`;
- `divergencia_ganhadores = ganhadores_15 - qtd_locais_listados`;
- `flag_divergencia = ganhadores_15 > qtd_locais_listados`.

A divergência acontece porque a fonte lista cada local uma única vez, mesmo quando ele
teve vários ganhadores. Isso é comum nos concursos antigos, que informam só a UF.

## Reconciliação em duas camadas

1. **`peso_exato` (fracionário):** `ganhadores_15 / qtd_locais_listados` para cada local
   listado. Serve para proporções e taxas. A soma por concurso é exatamente `ganhadores_15`.
2. **`ganhadores_estimados_int` (inteiro):** segue o método escolhido em `--metodo`. A
   soma por concurso é sempre igual a `ganhadores_15`.

**`CEIL` nunca é usado.** Arredondar para cima e multiplicar pelo número de locais
inflaria os totais: por exemplo, `ceil(5/4) × 4 = 8` em vez de 5. As distribuições
inteiras usam divisão inteira e repartem o resto.

### Métodos

| Método | Locais listados | Ganhadores sem local |
|---|---|---|
| **`uf_ficticia`** (padrão) | 1 cada | Vão para a UF fictícia **`XX`** |
| `base_resto` | `G // n` cada | Resto `G % n` em +1 para os primeiros da lista. Favorece as UFs que vêm primeiro na ordem alfabética. |
| `proporcional_historico` | 1 cada | Divididos pelo peso histórico de cada UF (maiores restos). Favorece as UFs com mais histórico, principalmente SP. |

Os três métodos são sempre calculados, nas colunas `ganhadores_uf_ficticia`,
`ganhadores_base_resto` e `ganhadores_proporcional_historico`, para análise de
sensibilidade. A coluna `ganhadores_estimados_int` repete a do método ativo, e esse
método fica registrado na coluna `metodo` e no KPI `metodo_inteiro`.

## Nota metodológica: UF fictícia `XX`

> **`XX` não é um estado.** É a categoria que agrupa os ganhadores de 15 acertos cujo
> local individual não aparece na fonte.

### Por que existe
Quando um concurso tem mais ganhadores do que locais listados, a fonte não diz em qual
local ficaram os ganhadores excedentes. Distribuí-los entre as UFs reais seria um chute,
seja pela ordem da lista ou pelo histórico. O método `uf_ficticia` isola essa incerteza
numa categoria explícita e mantém o total geral fechado.

### Como é calculada
Em cada concurso com `flag_divergencia = True`:

- cada local listado recebe **1** ganhador, o mínimo garantido, já que ele aparece na lista;
- uma linha extra recebe o excedente `ganhadores_15 - qtd_locais_listados`, com
  `uf = XX`, `local_padronizado = SEM LOCAL INFORMADO`, `tipo_local = sem_local` e
  `eh_sem_local = True`.

**Exemplo: concurso 1 (29/09/2003), com 5 ganhadores e `Cidade / UF` = `BA; PR; SP`**

| ordem_local | local_padronizado | uf | eh_sem_local | peso_exato | ganhadores_estimados_int |
|---|---|---|---|---|---|
| 1 | BA | BA | FALSE | 1,6667 | 1 |
| 2 | PR | PR | FALSE | 1,6667 | 1 |
| 3 | SP | SP | FALSE | 1,6667 | 1 |
| 4 | SEM LOCAL INFORMADO | **XX** | TRUE | 0 | **2** |
| | | | | **5** | **5** |

### Propriedades da linha `XX`
- Aparece **só** em concursos com divergência. Acumulados e concursos sem divergência
  não têm linha XX.
- Não conta em `qtd_locais_listados`.
- Tem `peso_exato = 0`. A camada fracionária reparte os ganhadores apenas entre os
  locais reais, então as proporções entre estados não são distorcidas.
- Em `Resumo_UF_Sensibilidade`, XX fica sempre na última linha, com `tipo = sem_local`,
  `min_possivel = 0` e `max_possivel` igual a todo o excedente. O mínimo é 0 porque,
  na realidade, os excedentes podem estar todos nas UFs reais.

### Como ler os números
- **Mínimo garantido por estado:** filtre `uf != "XX"` (ou `eh_sem_local = FALSE`). O
  valor de cada UF em `ganhadores_estimados_uf_ficticia` é um **piso auditável, não um
  total**. O valor real fica entre `min_possivel` e `max_possivel`.
- **Total geral:** inclua XX. Sem essa linha, a soma não fecha com `Ganhadores 15 acertos`.
- **Nunca** some, ranqueie ou compare XX como se fosse um estado.
- **Proporções e taxas por UF:** use `soma_peso_exato`, que é neutra em relação ao método.

### Números da base atual (concursos 1 a 3.865)

| Indicador | Valor |
|---|---|
| Concursos | 3.865 |
| Acumulados (0 ganhadores) | 500 |
| Concursos com divergência | 561 |
| Soma de `Ganhadores 15 acertos` | 12.618 |
| Ganhadores na UF `XX` | 1.944, igual à soma das divergências |
| Soma de `peso_exato` e de `ganhadores_estimados_int` | 12.618 e 12.618 |

## Abas da planilha de saída

| Aba | Conteúdo |
|---|---|
| `LOTOFÁCIL` | Original, idêntica à fonte. Conferida célula a célula; só ganha cabeçalho congelado e filtro. |
| `Concursos_Auditoria` | Uma linha por concurso: padronização, divergência, `status_auditoria` (`ACUMULADO`, `CONCILIADO` ou `DIVERGENTE`), valores em R$ e metadados da `Observação`. |
| `Locais_Reconciliados` | Uma linha por local listado, mais uma linha XX por concurso divergente: `peso_exato`, os três métodos, `eh_estimado`, `eh_sem_local`, `origem_bruta`. |
| `Resumo_UF_Sensibilidade` | Por UF: `concursos_com_uf`, `soma_peso_exato`, os três métodos, `min_possivel`, `max_possivel`, `amplitude`. |
| `Ocorrencias_Qualidade` | Problemas e correções de qualidade, por severidade (`ERRO`, `AVISO`, `INFO`). |
| `KPIs_Auditoria` | Totais, verificações, método usado e a nota metodológica da UF XX, destacada em amarelo. |

## Verificações automáticas

Ficam registradas em `KPIs_Auditoria`. O código de saída 1 cobre as três principais:
soma de `peso_exato`, soma inteira do método ativo e aba `LOTOFÁCIL` idêntica. As demais
ficam registradas nos KPIs e são cobertas pelos testes.

- soma de `peso_exato` igual à soma de `Ganhadores 15 acertos`;
- soma inteira igual à soma de ganhadores, nos três métodos e em cada concurso
  (`concursos_com_soma_int_diferente = 0`);
- ganhadores em XX iguais à soma das divergências (`check_uf_XX_igual_divergencia`);
- nenhum acumulado em `Locais_Reconciliados` nem com `flag_divergencia`;
- estimativas por UF dentro de `[min_possivel, max_possivel]`;
- aba `LOTOFÁCIL` idêntica à origem.

## Integração contínua

O workflow `.github/workflows/tests.yml` roda a cada push no `main`, em cada pull
request, e também pode ser disparado manualmente na aba Actions. Ele executa em Ubuntu
e Windows, com Python 3.11, 3.12 e 3.13:

1. instala as dependências de `requirements.txt`;
2. roda `pytest`;
3. roda o pipeline na planilha de `entrada/`. A etapa falha se as verificações
   principais não passarem (código de saída 1).

## Licença

O código deste repositório é distribuído sob a [licença MIT](LICENSE).

A planilha em `entrada/` reúne resultados públicos da Lotofácil e está no repositório
apenas para tornar o pipeline reprodutível. A licença MIT cobre o código e a
documentação deste projeto, não os dados de origem.
