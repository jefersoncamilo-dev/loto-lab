# Changelog

Todas as mudanças relevantes deste projeto ficam registradas aqui.

O formato segue o [Keep a Changelog](https://keepachangelog.com/pt-BR/1.1.0/), e o projeto
usa [Versionamento Semântico](https://semver.org/lang/pt-BR/).

## [Não lançado]

### Adicionado
- `SECURITY.md` com a política de segurança: versões com suporte, escopo e
  riscos do projeto, e relato de vulnerabilidades por pedido de canal privado em
  issue, sem e-mail público e sem detalhes técnicos na issue.
- README: `SECURITY.md` na tabela de arquivos.

## [1.0.4] - 2026-12-30

### Adicionado
- `CODE_OF_CONDUCT.md`, adaptado do Contributor Covenant 2.1, com denúncias só por
  canais do GitHub (sem e-mail público).
- README: `CODE_OF_CONDUCT.md` na tabela de arquivos.
- CONTRIBUTING: referência ao Código de Conduta.

Nenhuma mudança no script, nos testes, nos métodos ou nos números.

## [1.0.3] - 2026-12-30

### Adicionado
- `CONTRIBUTING.md` com o guia de contribuição: preparação do ambiente,
  regras do pipeline que não podem ser quebradas, testes, estilo, pull requests
  e versionamento.
- README: `CONTRIBUTING.md` na tabela de arquivos.

Nenhuma mudança no script, nos testes, nos métodos ou nos números.

## [1.0.2] - 2026-12-30

### Adicionado
- `CHANGELOG.md` com o histórico de versões, no formato Keep a Changelog, e links
  de comparação entre as tags.
- README: `CHANGELOG.md` na tabela de arquivos.

Nenhuma mudança no script, nos testes, nos métodos ou nos números.

## [1.0.1] - 2026-12-30

### Adicionado
- `LICENSE` com a licença MIT. O GitHub passa a reconhecer o repositório como
  "MIT License".
- README: badge da licença, `LICENSE` na tabela de arquivos e uma seção "Licença".
  A seção explica que a MIT cobre o código e a documentação, e não a planilha de
  resultados públicos em `entrada/`.

Nenhuma mudança no script, nos testes, nos métodos ou nos números. O CSV gerado é
idêntico byte a byte ao da 1.0.0.

## [1.0.0] - 2026-12-30

Primeira versão do pipeline.

### Adicionado
- **CLI** `processar_lotofacil_todos_uf.py`, com as opções `--input`, `--output`,
  `--metodo`, `--csv` e `--csv-sep`.
- **Aba original preservada:** a aba `LOTOFÁCIL` é conferida célula a célula contra a origem.
- **Planilha de saída** `Lotofácil_todos_UF_tratada.xlsx`, com as abas
  `Concursos_Auditoria`, `Locais_Reconciliados`, `Resumo_UF_Sensibilidade`,
  `Ocorrencias_Qualidade` e `KPIs_Auditoria`. Todas têm cabeçalho congelado, filtro e
  formatos de número, moeda e data.
- **CSV** `locais_reconciliados.csv`: UTF-8 com BOM, separador `;` e decimal `,`.
- **Padronização de `Cidade / UF`:** caixa alta, espaços colapsados e separador `; `. O
  valor original é preservado. As variantes de "Canal Eletrônico" são unificadas.
- **Acumulados** (0 ganhadores com `Cidade / UF` vazia) não são tratados como erro.
  A `Observação` é texto livre, e dela são extraídos metadados opcionais.
- **Auditoria de divergências:** `qtd_locais_listados`, `divergencia_ganhadores` e
  `flag_divergencia`.
- **Reconciliação em duas camadas:** `peso_exato`, fracionário, e
  `ganhadores_estimados_int`, inteiro, com soma exata por concurso. Nenhum total usa `CEIL`.
- **Método padrão `uf_ficticia`:** cada local listado recebe 1 ganhador, e o excedente
  vai para a UF fictícia `XX` ("SEM LOCAL INFORMADO"). Os métodos `base_resto` e
  `proporcional_historico` ficam disponíveis para comparação.
- **`Resumo_UF_Sensibilidade`:** `concursos_com_uf`, `soma_peso_exato`, os três
  métodos, `min_possivel` e `max_possivel`.
- **Nota metodológica da UF `XX`** no README e na aba `KPIs_Auditoria`.
- **Testes:** 31 testes com `pytest`.
- **CI:** GitHub Actions em Ubuntu e Windows, com Python 3.11, 3.12 e 3.13.
- **Arquivos de apoio:** `requirements.txt` e `README.md`.

### Corrigido (dados da fonte)
Correções explícitas e registradas em `Ocorrencias_Qualidade`. O dado original não é
sobrescrito.
- **UFs truncadas:** `SANTA HELENA DE GOIAS/G` passa a `/GO` (concurso 2030) e
  `FORTALEZA/C` passa a `/CE` (concurso 2034).
- **Valores malformados na `Observação`:**
  - concurso 16: `R$1.200.00,00` passa a R$ 1.200.000,00;
  - concursos 50 e 52: `R$1.500.000,0000` passa a R$ 1.500.000,00;
  - concurso 97: `R$1.300.00,00` passa a R$ 1.300.000,00.

[Não lançado]: https://github.com/jefersoncamilo-dev/loto-lab/compare/v1.0.4...HEAD
[1.0.4]: https://github.com/jefersoncamilo-dev/loto-lab/compare/v1.0.3...v1.0.4
[1.0.3]: https://github.com/jefersoncamilo-dev/loto-lab/compare/v1.0.2...v1.0.3
[1.0.2]: https://github.com/jefersoncamilo-dev/loto-lab/compare/v1.0.1...v1.0.2
[1.0.1]: https://github.com/jefersoncamilo-dev/loto-lab/compare/v1.0.0...v1.0.1
[1.0.0]: https://github.com/jefersoncamilo-dev/loto-lab/releases/tag/v1.0.0
