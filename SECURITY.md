# Política de Segurança

## Versões com suporte

Só a versão mais recente recebe correções de segurança.

| Versão | Suporte |
|---|---|
| 1.0.x (mais recente) | ✅ |
| Versões anteriores à última release | ❌ Atualize para a mais recente. |

## Escopo

O **loto-lab** é um script Python executado localmente. Ele lê uma planilha `.xlsx` e
gera outra planilha `.xlsx` e um CSV. O script não abre conexões de rede, não usa
credenciais e não executa código vindo da planilha.

Estes são os riscos que interessam a este projeto:

- **Planilhas de entrada maliciosas:** um `.xlsx` montado para travar, consumir memória
  em excesso ou explorar falhas nas bibliotecas de leitura (`pandas` e `openpyxl`).
- **Injeção de fórmulas nas saídas:** textos da fonte que comecem com `=`, `+`, `-` ou
  `@` e sejam interpretados como fórmulas ao abrir o CSV ou a planilha num programa de
  planilhas.
- **Gravação fora do lugar esperado:** caminhos de entrada ou saída tratados de forma
  insegura pelo script.
- **Dependências:** versões de `pandas`, `openpyxl` ou `numpy` com vulnerabilidades
  conhecidas, aceitas pelo `requirements.txt`.

Ficam **fora do escopo** os erros nos dados da Lotofácil e as divergências nos números.
Esses casos são problemas de qualidade de dados: abra uma issue normal, seguindo o
[CONTRIBUTING.md](CONTRIBUTING.md).

## Como relatar uma vulnerabilidade

**Não publique detalhes de uma vulnerabilidade em issues, pull requests ou discussões
públicas.** Este projeto não divulga e-mail de contato. Para relatar:

1. Abra uma [issue](https://github.com/jefersoncamilo-dev/loto-lab/issues/new) com o
   título **"Relato de segurança: pedido de canal privado"**. **Não inclua** nenhum
   detalhe técnico, arquivo de exemplo ou passo de reprodução.
2. O mantenedor (@jefersoncamilo-dev) vai responder na issue combinando um canal
   privado para receber os detalhes.
3. Pelo canal privado, envie:
   - a versão (tag ou commit) afetada;
   - a descrição do problema e do impacto;
   - os passos para reproduzir, de preferência com uma planilha de exemplo mínima;
   - uma sugestão de correção, se você tiver.

Se a falha estiver numa dependência, como `pandas` ou `openpyxl`, relate também ao
projeto da biblioteca, seguindo a política de segurança dele.

## O que esperar

Este é um projeto mantido por uma pessoa, e os prazos são de melhor esforço:

- resposta ao pedido de canal privado em até **7 dias**;
- avaliação inicial do relato em até **14 dias** após receber os detalhes;
- quando a falha for confirmada, uma correção numa nova versão, com registro no
  [CHANGELOG.md](CHANGELOG.md) e crédito a quem relatou, se a pessoa quiser.

Pedimos que você não divulgue a vulnerabilidade publicamente antes de a correção ser
publicada ou de se passarem **90 dias** desde o relato, o que acontecer primeiro.

## Boas práticas para quem usa

- Processe apenas planilhas de origem confiável.
- Mantenha as dependências atualizadas:
  ```powershell
  python -m pip install --upgrade -r requirements.txt
  ```
- Ao abrir o CSV ou a planilha gerados, desconfie de células que pareçam fórmulas
  inesperadas.
