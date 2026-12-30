# Como contribuir

Obrigado pelo interesse no **loto-lab**. Este guia explica como preparar o ambiente,
quais regras do pipeline não podem ser quebradas e como enviar uma mudança.

Ao participar, você concorda em seguir o [Código de Conduta](CODE_OF_CONDUCT.md).

## Formas de contribuir

- **Relatar um problema:** abra uma
  [issue](https://github.com/jefersoncamilo-dev/loto-lab/issues). Informe o concurso,
  a coluna e o valor envolvidos, o resultado esperado e o resultado obtido.
- **Sugerir uma melhoria:** abra uma issue antes de começar uma mudança grande, como um
  método novo ou uma aba nova, para combinar a abordagem.
- **Enviar código ou documentação:** faça um pull request seguindo os passos abaixo.

## Preparar o ambiente

Requisitos: Python 3.11 ou mais recente e Git.

```powershell
git clone https://github.com/jefersoncamilo-dev/loto-lab.git
```

```powershell
cd loto-lab
```

```powershell
python -m venv .venv
```

```powershell
.venv\Scripts\Activate.ps1
```

```powershell
python -m pip install -r requirements.txt
```

No Linux ou no macOS, ative o ambiente virtual com `source .venv/bin/activate`.

## Rodar os testes e o pipeline

```powershell
python -m pytest -q test_processar_lotofacil.py
```

```powershell
python processar_lotofacil_todos_uf.py --input "entrada\Lotofácil_todos_UF.xlsx"
```

O pipeline termina com código 0 e mostra `OK` nas três verificações finais. Se o
terminal exibir caracteres acentuados errados no Windows, defina antes
`$env:PYTHONIOENCODING = "utf-8"`.

## Regras do pipeline

Estas regras garantem que os números continuem auditáveis. Um pull request que quebre
alguma delas não será aceito.

1. **A aba `LOTOFÁCIL` não pode ser alterada.** Toda transformação acontece em abas ou
   colunas derivadas. A função `verificar_aba_original` precisa continuar retornando `True`.
2. **Nada de `CEIL` em totais.** Distribuições inteiras usam divisão inteira e
   distribuição do resto. Em todo concurso com ganhadores, a soma de
   `ganhadores_estimados_int` precisa ser exatamente igual a `Ganhadores 15 acertos`,
   em todos os métodos.
3. **Acumulados não são erro.** `Ganhadores 15 acertos == 0` com `Cidade / UF` vazia não
   pode gerar divergência, ocorrência nem linhas em `Locais_Reconciliados`.
4. **A UF `XX` não é um estado.** Ela só existe em concursos com divergência, tem
   `peso_exato = 0` e não conta em `qtd_locais_listados`. Não a inclua em rankings nem em
   comparações entre estados.
5. **Correções de dados são explícitas.** Para corrigir um dado da fonte, adicione o caso
   em `CORRECOES_UF_TRUNCADA` ou `CORRECOES_VALOR_OBS`, explique no comentário como a
   leitura foi confirmada e registre uma ocorrência em `Ocorrencias_Qualidade`. Nunca
   sobrescreva o valor original e nunca adivinhe um valor sem confirmação.
6. **Um método novo** entra em `METODOS`, ganha a coluna `ganhadores_<metodo>` e precisa
   respeitar a regra 2 e o intervalo `[min_possivel, max_possivel]` de cada UF.
7. **Mudou um número da saída?** Explique no pull request por que ele mudou e qual
   concurso foi afetado.

## Testes

- Toda mudança de comportamento vem com um teste em `test_processar_lotofacil.py`.
- Use a função auxiliar `_df()` para montar casos pequenos em memória, em vez de
  depender da planilha real.
- Para correções de dados, teste o valor corrigido, a preservação do valor bruto e a
  ocorrência gerada.

## Estilo de código

- Siga a PEP 8 e procure manter as linhas em até 110 caracteres.
- Nomes de funções, colunas e mensagens ficam em português, como no restante do projeto.
- Use type hints e docstrings curtas nas funções novas.
- Não adicione dependências sem necessidade. Se precisar de uma, inclua-a em
  `requirements.txt` e justifique no pull request.

## Enviar um pull request

1. Crie um branch a partir do `main`, por exemplo:
   ```powershell
   git checkout -b corrige-uf-truncada
   ```
2. Faça commits pequenos, com mensagens em português no imperativo, por exemplo
   "Corrige UF truncada no concurso 2100".
3. Registre a mudança no [`CHANGELOG.md`](CHANGELOG.md), na seção **[Não lançado]**,
   dentro da categoria certa: "Adicionado", "Alterado", "Corrigido" ou "Removido".
4. Atualize o `README.md` se a mudança afetar o uso, as colunas ou a metodologia.
5. Rode os testes e o pipeline localmente.
6. Abra o pull request descrevendo o que mudou, por que mudou e como você testou.

O GitHub Actions roda os testes e o pipeline em Ubuntu e Windows, com Python 3.11, 3.12
e 3.13. O pull request só é aceito com todos os jobs passando.

## Versões e releases

O projeto usa [versionamento semântico](https://semver.org/lang/pt-BR/):

- **patch** (`1.0.x`): documentação, correções que não mudam números ou manutenção;
- **minor** (`1.x.0`): funcionalidades novas compatíveis, como um método ou uma coluna nova;
- **major** (`x.0.0`): mudanças incompatíveis, como colunas renomeadas ou removidas ou
  um método padrão diferente.

As releases são publicadas pelo mantenedor. A cada versão, a seção "[Não lançado]" do
`CHANGELOG.md` vira a seção da versão, e a planilha tratada e o CSV gerados pelo código
da tag são anexados à release.

## Licença

Ao contribuir, você concorda que sua contribuição será distribuída sob a
[licença MIT](LICENSE) do projeto.
