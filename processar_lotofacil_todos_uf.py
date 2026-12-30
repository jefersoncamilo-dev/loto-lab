#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Tratativa, padronização e reconciliação auditável da planilha Lotofácil (todos os UF).

Regras principais
-----------------
* A aba original ``LOTOFÁCIL`` é copiada sem nenhuma alteração de células
  (valores, ordem das linhas, ``Ganhadores 15 acertos`` e ``Observação`` intactos).
* ``Ganhadores 15 acertos == 0``  ->  ``acumulado_sem_ganhador = True``.
  ``Cidade / UF`` vazia nesses concursos é esperada: não gera divergência,
  ocorrência de preenchimento nem linhas em ``Locais_Reconciliados``.
* Para concursos com ganhadores > 0:
    - ``qtd_locais_listados``  = nº de itens de ``Cidade / UF`` separados por ``;``
      (ignorando vazios e ``0``);
    - ``divergencia_ganhadores = ganhadores_15 - qtd_locais_listados``;
    - ``flag_divergencia      = ganhadores_15 > qtd_locais_listados``.
* Duas camadas em ``Locais_Reconciliados``:
    - ``peso_exato = ganhadores_15 / qtd_locais_listados`` (fração exata);
    - ``ganhadores_estimados_int`` (inteiro) via ``uf_ficticia`` (padrão),
      ``base_resto`` ou ``proporcional_historico``, sempre com soma por concurso
      == ganhadores_15.
* ``uf_ficticia``: cada local listado recebe 1 ganhador e o excedente
  (ganhadores_15 - qtd_locais_listados) vai para uma linha extra com UF
  fictícia ``XX`` ("SEM LOCAL INFORMADO"), sem atribuir ganhadores a UFs reais
  por suposição. Ex.: 5 ganhadores em 3 locais -> 1 + 1 + 1 + XX=2.
* Arredondamento para cima (CEIL) **nunca** é usado: todas as distribuições
  inteiras usam divisão inteira + distribuição do resto (maiores restos).

Uso
---
    python processar_lotofacil_todos_uf.py --input Lotofácil_todos_UF.xlsx \
        --output Lotofácil_todos_UF_tratada.xlsx --metodo uf_ficticia
"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------- #
# Constantes
# --------------------------------------------------------------------------- #
ABA_ORIGINAL = "LOTOFÁCIL"
COL_CONCURSO = "Concurso"
COL_DATA = "Data Sorteio"
COL_G15 = "Ganhadores 15 acertos"
COL_LOCAL = "Cidade / UF"
COL_OBS = "Observação"

METODOS = ("uf_ficticia", "base_resto", "proporcional_historico")
METODO_PADRAO = "uf_ficticia"
# UF fictícia que recebe os ganhadores sem local individual listado.
UF_SEM_LOCAL = "XX"
LOCAL_SEM_LOCAL = "SEM LOCAL INFORMADO"
ENTRADAS_PADRAO = ("Lotofácil_todos_UF_padronizada.xlsx", "Lotofácil_todos_UF.xlsx")
SAIDA_PADRAO = "Lotofácil_todos_UF_tratada.xlsx"
CSV_PADRAO = "locais_reconciliados.csv"

UFS_VALIDAS = {
    "AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA", "MT", "MS", "MG", "PA",
    "PB", "PR", "PE", "PI", "RJ", "RN", "RS", "RO", "RR", "SC", "SP", "SE", "TO",
}
CANAL_ELETRONICO = "CANAL ELETRONICO"
# Aliases canônicos aplicados ao token inteiro, comparados sem acento.
ALIASES_TOKEN = {"CANAL ELETRONICO": CANAL_ELETRONICO}
# UFs truncadas na fonte (sigla com 1 letra após a '/'), corrigidas de forma
# explícita e auditável. Casos observados: concurso 2030 'SANTA HELENA DE GOIAS/G'
# e concurso 2034 'FORTALEZA/C'. Só se aplica a tokens 'CIDADE/UF'.
CORRECOES_UF_TRUNCADA = {"G": "GO", "C": "CE"}
# Valores monetários malformados em `Observação`, corrigidos de forma explícita.
# Leitura confirmada pelo contexto (estimativas dos concursos vizinhos e valor por
# extenso no próprio texto): 16 -> 1,2 mi; 50 e 52 -> 1,5 mi ("HUM MILHÃO E
# QUINHENTOS MIL REAIS"); 97 -> 1,3 mi. O texto de `Observação` não é alterado.
CORRECOES_VALOR_OBS = {
    "1.200.00,00": "1.200.000,00",
    "1.300.00,00": "1.300.000,00",
    "1.500.000,0000": "1.500.000,00",
}

COLUNAS_MONETARIAS = [
    "Rateio 15 acertos", "Rateio 14 acertos", "Rateio 13 acertos", "Rateio 12 acertos",
    "Rateio 11 acertos", "Acumulado 15 acertos", "Arrecadacao Total", "Estimativa Prêmio",
    "Acumulado sorteio especial Lotofácil da Independência",
]

RE_VALOR_BR = re.compile(r"R\$\s*([\d.,]+\d)")
RE_VALOR_BR_VALIDO = re.compile(r"^\d{1,3}(\.\d{3})*(,\d{1,2})?$|^\d+(,\d{1,2})?$")


# --------------------------------------------------------------------------- #
# Utilitários de texto / valores
# --------------------------------------------------------------------------- #
def _vazio(valor) -> bool:
    if valor is None:
        return True
    if isinstance(valor, float) and np.isnan(valor):
        return True
    try:
        if pd.isna(valor):
            return True
    except (TypeError, ValueError):
        pass
    return str(valor).strip() == ""


def remover_acentos(texto: str) -> str:
    nfkd = unicodedata.normalize("NFKD", texto)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def _normalizar_token(token: str) -> str:
    """Caixa alta, espaços colapsados, sem espaços ao redor de '/', aliases."""
    t = re.sub(r"\s+", " ", str(token)).strip().upper()
    t = re.sub(r"\s*/\s*", "/", t)
    chave = remover_acentos(t)
    t = ALIASES_TOKEN.get(chave, t)
    return _corrigir_uf_truncada(t)[0]


def _corrigir_uf_truncada(token: str) -> tuple[str, str | None]:
    """Aplica CORRECOES_UF_TRUNCADA a um token 'CIDADE/UF' já em caixa alta.
    Retorna (token_corrigido, uf_original_ou_None)."""
    if "/" not in token:
        return token, None
    cidade, uf = token.rsplit("/", 1)
    uf = uf.strip()
    if uf in CORRECOES_UF_TRUNCADA:
        return f"{cidade}/{CORRECOES_UF_TRUNCADA[uf]}", uf
    return token, None


def uf_original_truncada(token_bruto: str) -> str | None:
    """UF truncada presente no token bruto (antes da correção), se houver."""
    t = re.sub(r"\s+", " ", str(token_bruto)).strip().upper()
    t = re.sub(r"\s*/\s*", "/", t)
    return _corrigir_uf_truncada(t)[1]


def tokens_locais(valor) -> list[str]:
    """Lista de locais normalizados (ignora vazios e '0')."""
    if _vazio(valor):
        return []
    saida = []
    for bruto in str(valor).split(";"):
        t = _normalizar_token(bruto)
        if t and t != "0":
            saida.append(t)
    return saida


def padronizar_cidade_uf(valor) -> str | None:
    """Normaliza `Cidade / UF` para 'CIDADE/UF; CIDADE/UF' (None se vazio)."""
    toks = tokens_locais(valor)
    return "; ".join(toks) if toks else None


def contar_locais(valor) -> int:
    return len(tokens_locais(valor))


def decompor_local(token: str) -> tuple[str | None, str, str]:
    """Retorna (cidade, uf, tipo_local) a partir de um token já normalizado."""
    if remover_acentos(token) == CANAL_ELETRONICO:
        return None, CANAL_ELETRONICO, "canal_eletronico"
    if "/" in token:
        cidade, uf = token.rsplit("/", 1)
        return cidade.strip() or None, uf.strip(), "municipio"
    return None, token, "somente_uf"


def parse_moeda_br(valor) -> float | None:
    """'R$1.234,56' -> 1234.56 ; retorna None se vazio ou inválido."""
    if _vazio(valor):
        return None
    if isinstance(valor, (int, float, np.integer, np.floating)):
        return float(valor)
    s = str(valor).replace("R$", "").replace("\xa0", "").strip()
    if not s:
        return None
    if not RE_VALOR_BR_VALIDO.match(s):
        return None
    return float(s.replace(".", "").replace(",", "."))


def extrair_metadados_observacao(obs) -> dict:
    """Metadados opcionais de `Observação` (texto livre, nunca obrigatório)."""
    vazio = {
        "obs_preenchida": False,
        "obs_menciona_acumulou": False,
        "obs_estimativa_proximo_rs": None,
        "obs_acumulado_proximo_rs": None,
        "obs_valor_malformado": None,
        "obs_valor_corrigido": None,
    }
    if _vazio(obs):
        return vazio
    texto = str(obs)
    chave = remover_acentos(texto).upper()
    meta = dict(vazio)
    meta["obs_preenchida"] = True
    meta["obs_menciona_acumulou"] = bool(re.search(r"\bACUMULOU\b", chave))
    m = RE_VALOR_BR.search(texto)
    if m:
        bruto = m.group(1).rstrip(".")
        valor = parse_moeda_br(bruto)
        if valor is None:
            meta["obs_valor_malformado"] = "R$" + bruto
            if bruto in CORRECOES_VALOR_OBS:
                corrigido = CORRECOES_VALOR_OBS[bruto]
                meta["obs_valor_corrigido"] = "R$" + corrigido
                valor = parse_moeda_br(corrigido)
        if valor is not None and "ESTIMATIVA" in chave:
            meta["obs_estimativa_proximo_rs"] = valor
        elif valor is not None and "ACUMULADO" in chave:
            meta["obs_acumulado_proximo_rs"] = valor
    return meta


# --------------------------------------------------------------------------- #
# Distribuição inteira (sem CEIL)
# --------------------------------------------------------------------------- #
def distribuir_base_resto(total: int, n: int) -> list[int]:
    """base = total // n para todos; o resto (total % n) recebe +1 na ordem listada."""
    if n <= 0:
        return []
    base, resto = divmod(int(total), n)
    return [base + (1 if i < resto else 0) for i in range(n)]


def distribuir_maiores_restos(total: int, pesos: list[float]) -> list[int]:
    """Método de Hamilton (maiores restos): soma exata == total, sem CEIL."""
    n = len(pesos)
    if n == 0:
        return []
    p = np.asarray(pesos, dtype=float)
    if not np.isfinite(p).all() or p.sum() <= 0:
        p = np.ones(n)
    cotas = total * p / p.sum()
    inteiros = np.floor(cotas).astype(int)
    faltam = int(total - inteiros.sum())
    # Ordem estável: maior fração primeiro; empate -> ordem listada.
    ordem = sorted(range(n), key=lambda i: (-(cotas[i] - inteiros[i]), i))
    for i in ordem[:faltam]:
        inteiros[i] += 1
    return inteiros.tolist()


def distribuir_proporcional(total: int, pesos: list[float]) -> list[int]:
    """Cada local listado recebe 1 (está listado => teve >=1 ganhador);
    o excedente (total - n) é distribuído pelos pesos históricos (maiores restos).
    Se total < n, recai em base_resto (cenário inconsistente, sinalizado à parte)."""
    n = len(pesos)
    if n == 0:
        return []
    if total < n:
        return distribuir_base_resto(total, n)
    extra = distribuir_maiores_restos(total - n, pesos)
    return [1 + e for e in extra]


def pesos_historicos_uf(locais_sem_div: pd.DataFrame, suavizacao: float = 1.0) -> dict:
    """Peso por UF a partir dos concursos SEM divergência (1 ganhador por local).
    Suavização de Laplace evita peso zero para UFs raras."""
    contagem = locais_sem_div.groupby("uf").size().to_dict() if len(locais_sem_div) else {}
    universo = set(UFS_VALIDAS) | {CANAL_ELETRONICO} | set(contagem)
    return {uf: float(contagem.get(uf, 0)) + suavizacao for uf in universo}


# --------------------------------------------------------------------------- #
# Núcleo do processamento
# --------------------------------------------------------------------------- #
@dataclass
class Resultado:
    original: pd.DataFrame
    concursos: pd.DataFrame
    locais: pd.DataFrame
    resumo_uf: pd.DataFrame
    ocorrencias: pd.DataFrame
    kpis: pd.DataFrame
    metodo: str


def _construir_concursos(df: pd.DataFrame) -> pd.DataFrame:
    g15 = pd.to_numeric(df[COL_G15], errors="coerce").fillna(0).astype(int)
    obs = df[COL_OBS] if COL_OBS in df.columns else pd.Series([None] * len(df), index=df.index)
    qtd = df[COL_LOCAL].map(contar_locais).astype(int)
    tem_ganhador = g15 > 0

    c = pd.DataFrame({
        "linha_origem": np.arange(2, len(df) + 2),  # linha na aba (com cabeçalho na 1)
        "concurso": df[COL_CONCURSO].values,
        "data_sorteio": pd.to_datetime(df[COL_DATA], format="%d/%m/%Y", errors="coerce").values,
        "ganhadores_15": g15.values,
        "cidade_uf_bruto": df[COL_LOCAL].values,
        "cidade_uf_padronizada": df[COL_LOCAL].map(padronizar_cidade_uf).values,
        "qtd_locais_listados": qtd.values,
    })
    c["acumulado_sem_ganhador"] = (g15 == 0).values
    c["divergencia_ganhadores"] = np.where(tem_ganhador, g15 - qtd, np.nan)
    c["divergencia_ganhadores"] = c["divergencia_ganhadores"].astype("Int64")
    c["flag_divergencia"] = (tem_ganhador & (g15 > qtd)).values
    c["status_auditoria"] = np.select(
        [c["acumulado_sem_ganhador"], c["flag_divergencia"], tem_ganhador.values & (g15 < qtd).values],
        ["ACUMULADO", "DIVERGENTE", "LOCAIS_EXCEDEM"],
        default="CONCILIADO",
    )
    for col in COLUNAS_MONETARIAS:
        if col in df.columns:
            nome = "rs_" + re.sub(r"[^a-z0-9]+", "_", remover_acentos(col).lower()).strip("_")
            c[nome] = df[col].map(parse_moeda_br).values
    c["observacao"] = obs.values
    meta = pd.DataFrame([extrair_metadados_observacao(o) for o in obs], index=c.index)
    return pd.concat([c, meta], axis=1)


def _construir_locais(concursos: pd.DataFrame, metodo: str) -> pd.DataFrame:
    linhas = []
    ativos = concursos[concursos["ganhadores_15"] > 0]
    for r in ativos.itertuples(index=False):
        toks = tokens_locais(r.cidade_uf_bruto)
        n = len(toks)
        brutos = [b for b in str(r.cidade_uf_bruto).split(";") if _normalizar_token(b) not in ("", "0")] \
            if not _vazio(r.cidade_uf_bruto) else []
        for i, tok in enumerate(toks):
            cidade, uf, tipo = decompor_local(tok)
            linhas.append({
                "concurso": r.concurso,
                "data_sorteio": r.data_sorteio,
                "ganhadores_15": r.ganhadores_15,
                "qtd_locais_listados": n,
                "divergencia_ganhadores": r.divergencia_ganhadores,
                "flag_divergencia": r.flag_divergencia,
                "ordem_local": i + 1,
                "local_bruto": brutos[i].strip() if i < len(brutos) else None,
                "local_padronizado": tok,
                "cidade": cidade,
                "cidade_chave": remover_acentos(cidade) if cidade else None,
                "uf": uf,
                "tipo_local": tipo,
                "uf_corrigida_de": uf_original_truncada(brutos[i]) if i < len(brutos) else None,
                "peso_exato": r.ganhadores_15 / n,
                "origem_bruta": r.cidade_uf_bruto,
            })
    cols = ["concurso", "data_sorteio", "ganhadores_15", "qtd_locais_listados",
            "divergencia_ganhadores", "flag_divergencia", "ordem_local", "local_bruto",
            "local_padronizado", "cidade", "cidade_chave", "uf", "tipo_local", "uf_corrigida_de", "peso_exato",
            "origem_bruta"]
    locais = pd.DataFrame(linhas, columns=cols)
    if locais.empty:
        for col in [f"ganhadores_{m}" for m in METODOS] + [
                "ganhadores_estimados_int", "metodo", "eh_estimado", "eh_sem_local", "peso_historico_uf"]:
            locais[col] = pd.Series(dtype="object")
        return locais

    # Camada inteira — ambos os métodos são calculados (sensibilidade).
    sem_div = locais[(~locais["flag_divergencia"]) & (locais["ganhadores_15"] == locais["qtd_locais_listados"])]
    pesos_uf = pesos_historicos_uf(sem_div)

    base, prop, fict = [], [], []
    extras = []
    for conc, grp in locais.groupby("concurso", sort=False):
        g, n = int(grp["ganhadores_15"].iloc[0]), len(grp)
        base.extend(distribuir_base_resto(g, n))
        prop.extend(distribuir_proporcional(g, [pesos_uf.get(u, 1.0) for u in grp["uf"]]))
        if g > n:
            # uf_ficticia: 1 por local listado; o excedente vai para a UF XX.
            fict.extend([1] * n)
            r0 = grp.iloc[0]
            extras.append({
                "concurso": conc, "data_sorteio": r0["data_sorteio"], "ganhadores_15": g,
                "qtd_locais_listados": n, "divergencia_ganhadores": r0["divergencia_ganhadores"],
                "flag_divergencia": r0["flag_divergencia"], "ordem_local": n + 1,
                "local_bruto": None, "local_padronizado": LOCAL_SEM_LOCAL, "cidade": None,
                "cidade_chave": None, "uf": UF_SEM_LOCAL, "tipo_local": "sem_local",
                "uf_corrigida_de": None, "peso_exato": 0.0, "origem_bruta": r0["origem_bruta"],
                "ganhadores_base_resto": 0, "ganhadores_proporcional_historico": 0,
                "ganhadores_uf_ficticia": g - n,
            })
        else:
            fict.extend(distribuir_base_resto(g, n))
    locais["ganhadores_uf_ficticia"] = fict
    locais["ganhadores_base_resto"] = base
    locais["ganhadores_proporcional_historico"] = prop
    if extras:
        locais = pd.concat([locais, pd.DataFrame(extras)], ignore_index=True)
        locais = locais.sort_values(["concurso", "ordem_local"], kind="stable").reset_index(drop=True)
    for m in METODOS:
        locais[f"ganhadores_{m}"] = locais[f"ganhadores_{m}"].astype(int)
    locais["ganhadores_estimados_int"] = locais[f"ganhadores_{metodo}"]
    locais["metodo"] = metodo
    # Estimado quando o nº de ganhadores por local não é determinado pela fonte.
    locais["eh_estimado"] = locais["ganhadores_15"] != locais["qtd_locais_listados"]
    locais["eh_sem_local"] = locais["uf"] == UF_SEM_LOCAL
    locais["peso_historico_uf"] = locais["uf"].map(pesos_uf).where(~locais["eh_sem_local"])
    return locais


def _construir_resumo_uf(locais: pd.DataFrame) -> pd.DataFrame:
    cols_est = [f"ganhadores_estimados_{m}" for m in METODOS]
    cols = ["uf", "tipo", "concursos_com_uf", "concursos_divergentes_com_uf", "locais_listados",
            "soma_peso_exato", *cols_est, "min_possivel", "max_possivel",
            "amplitude", "participacao_peso_exato_pct"]
    if locais.empty:
        return pd.DataFrame(columns=cols)
    sem_local = locais[locais["uf"] == UF_SEM_LOCAL]
    locais = locais[locais["uf"] != UF_SEM_LOCAL]
    # Limites por concurso x UF: cada local listado tem >= 1 ganhador (quando G >= n);
    # o excedente G - n pode, no limite, ir todo para a UF.
    por_cu = locais.groupby(["concurso", "uf"]).agg(
        k=("local_padronizado", "size"),
        g=("ganhadores_15", "first"),
        n=("qtd_locais_listados", "first"),
        div=("flag_divergencia", "first"),
    ).reset_index()
    g, n, k = por_cu["g"], por_cu["n"], por_cu["k"]
    por_cu["min_possivel"] = np.where(g >= n, k, np.maximum(0, g - (n - k)))
    por_cu["max_possivel"] = np.where(g >= n, k + (g - n), np.minimum(k, g))

    lim = por_cu.groupby("uf").agg(
        concursos_com_uf=("concurso", "nunique"),
        concursos_divergentes_com_uf=("div", "sum"),
        min_possivel=("min_possivel", "sum"),
        max_possivel=("max_possivel", "sum"),
    )
    somas = locais.groupby("uf").agg(
        locais_listados=("local_padronizado", "size"),
        soma_peso_exato=("peso_exato", "sum"),
        **{f"ganhadores_estimados_{m}": (f"ganhadores_{m}", "sum") for m in METODOS},
    )
    r = lim.join(somas).reset_index()
    r["tipo"] = np.where(r["uf"] == CANAL_ELETRONICO, "canal_eletronico",
                         np.where(r["uf"].isin(UFS_VALIDAS), "uf", "uf_invalida"))
    if len(sem_local):
        # Linha da UF fictícia: no mínimo 0 (excedente poderia estar nas UFs reais),
        # no máximo todo o excedente dos concursos divergentes.
        excedente = int(sem_local["ganhadores_uf_ficticia"].sum())
        xx = {"uf": UF_SEM_LOCAL, "tipo": "sem_local",
              "concursos_com_uf": sem_local["concurso"].nunique(),
              "concursos_divergentes_com_uf": sem_local["concurso"].nunique(),
              "locais_listados": 0, "soma_peso_exato": 0.0,
              "min_possivel": 0, "max_possivel": excedente}
        xx.update({f"ganhadores_estimados_{m}": int(sem_local[f"ganhadores_{m}"].sum()) for m in METODOS})
        r = pd.concat([r, pd.DataFrame([xx])], ignore_index=True)
    r["amplitude"] = r["max_possivel"] - r["min_possivel"]
    total = r["soma_peso_exato"].sum()
    r["participacao_peso_exato_pct"] = r["soma_peso_exato"] / total if total else 0.0
    r["_xx"] = r["uf"] == UF_SEM_LOCAL
    r = r.sort_values(["_xx", "soma_peso_exato"], ascending=[True, False]).drop(columns="_xx").reset_index(drop=True)
    for col in ("concursos_com_uf", "concursos_divergentes_com_uf", "locais_listados", "min_possivel",
                "max_possivel", "amplitude", *cols_est):
        r[col] = r[col].astype(int)
    return r[cols]


def _construir_ocorrencias(df: pd.DataFrame, concursos: pd.DataFrame, locais: pd.DataFrame) -> pd.DataFrame:
    oc = []

    def add(concurso, tipo, severidade, campo, valor, detalhe):
        oc.append({"concurso": concurso, "tipo": tipo, "severidade": severidade,
                   "campo": campo, "valor_bruto": valor, "detalhe": detalhe})

    for r in concursos.itertuples(index=False):
        bruto = r.cidade_uf_bruto
        if r.ganhadores_15 > 0:
            if r.qtd_locais_listados == 0:
                add(r.concurso, "GANHADOR_SEM_LOCAL", "ERRO", COL_LOCAL, bruto,
                    f"{r.ganhadores_15} ganhador(es) e nenhum local listado.")
            elif r.flag_divergencia:
                add(r.concurso, "DIVERGENCIA_GANHADORES_LOCAIS", "AVISO", COL_LOCAL, bruto,
                    f"{r.ganhadores_15} ganhadores para {r.qtd_locais_listados} local(is): "
                    f"diferença {r.divergencia_ganhadores} (no método uf_ficticia vão para a UF {UF_SEM_LOCAL}).")
            elif r.ganhadores_15 < r.qtd_locais_listados:
                add(r.concurso, "LOCAIS_EXCEDEM_GANHADORES", "ERRO", COL_LOCAL, bruto,
                    f"{r.qtd_locais_listados} locais para {r.ganhadores_15} ganhador(es).")
        elif not _vazio(bruto):
            # Acumulado com local preenchido é incomum; acumulado com local vazio é ESPERADO
            # e propositalmente não gera ocorrência.
            add(r.concurso, "ACUMULADO_COM_LOCAL_PREENCHIDO", "AVISO", COL_LOCAL, bruto,
                "Concurso sem ganhadores de 15 acertos, mas com Cidade / UF preenchida.")

        if not _vazio(bruto):
            s = str(bruto)
            if s != s.upper():
                add(r.concurso, "CIDADE_UF_CAIXA_MISTA", "INFO", COL_LOCAL, s,
                    "Convertido para caixa alta na coluna padronizada.")
            if re.search(r"\s{2,}", s) or s != s.strip() or re.search(r"\s;|;(?! )|\s/|/\s", s):
                add(r.concurso, "CIDADE_UF_ESPACAMENTO_IRREGULAR", "INFO", COL_LOCAL, s,
                    "Espaços/separadores normalizados para '; '.")
            partes = [p.strip() for p in s.split(";")]
            if any(p in ("", "0") for p in partes):
                add(r.concurso, "CIDADE_UF_ITEM_VAZIO_OU_ZERO", "INFO", COL_LOCAL, s,
                    "Itens vazios/'0' ignorados na contagem de locais.")
            if any(_normalizar_token(p) == CANAL_ELETRONICO and remover_acentos(p.upper()) != p.upper()
                   for p in partes if p):
                add(r.concurso, "CIDADE_UF_ALIAS_CANAL_ELETRONICO", "INFO", COL_LOCAL, s,
                    "Variação acentuada de 'CANAL ELETRONICO' unificada.")

        # Rateio x ganhadores
        rateio = getattr(r, "rs_rateio_15_acertos", None)
        if rateio is not None and not pd.isna(rateio):
            if r.ganhadores_15 == 0 and rateio > 0:
                add(r.concurso, "RATEIO_15_SEM_GANHADOR", "AVISO", "Rateio 15 acertos", rateio,
                    "Rateio > 0 em concurso acumulado.")
            if r.ganhadores_15 > 0 and rateio == 0:
                add(r.concurso, "GANHADOR_SEM_RATEIO_15", "AVISO", "Rateio 15 acertos", rateio,
                    "Ganhadores > 0 com rateio zerado.")
        if not _vazio(r.obs_valor_corrigido):
            add(r.concurso, "OBSERVACAO_VALOR_CORRIGIDO", "INFO", COL_OBS, r.obs_valor_malformado,
                f"Valor malformado em Observação interpretado como {r.obs_valor_corrigido} "
                "(texto original preservado).")
        elif not _vazio(r.obs_valor_malformado):
            add(r.concurso, "OBSERVACAO_VALOR_MALFORMADO", "INFO", COL_OBS, r.obs_valor_malformado,
                "Valor monetário em Observação fora do padrão (metadado não extraído).")
        if pd.isna(r.data_sorteio):
            add(r.concurso, "DATA_INVALIDA", "ERRO", COL_DATA, None, "Data não reconhecida (dd/mm/aaaa).")

    # Valores monetários não parseáveis
    for col in COLUNAS_MONETARIAS:
        if col not in df.columns:
            continue
        for conc, v in zip(df[COL_CONCURSO], df[col]):
            if not _vazio(v) and parse_moeda_br(v) is None:
                add(conc, "VALOR_MONETARIO_INVALIDO", "AVISO", col, v, "Não foi possível converter para número.")

    # Locais com UF fora da lista oficial
    if not locais.empty:
        inval = locais[(~locais["tipo_local"].isin(["canal_eletronico", "sem_local"]))
                       & (~locais["uf"].isin(UFS_VALIDAS))]
        for r in inval.itertuples(index=False):
            add(r.concurso, "UF_INVALIDA", "AVISO", COL_LOCAL, r.local_padronizado,
                f"UF '{r.uf}' não reconhecida.")
        corrigidas = locais[locais["uf_corrigida_de"].notna()]
        for r in corrigidas.itertuples(index=False):
            add(r.concurso, "UF_TRUNCADA_CORRIGIDA", "INFO", COL_LOCAL, r.local_bruto,
                f"UF '{r.uf_corrigida_de}' truncada na fonte corrigida para '{r.uf}' "
                f"({r.local_padronizado}).")
        so_uf = locais[locais["tipo_local"] == "somente_uf"].groupby("concurso").size()
        for conc, qtd in so_uf.items():
            add(conc, "LOCAL_SOMENTE_UF", "INFO", COL_LOCAL, None,
                f"{qtd} local(is) informado(s) apenas como UF (sem município).")

    # Concursos duplicados / lacunas de sequência
    conc = pd.to_numeric(concursos["concurso"], errors="coerce")
    for d in conc[conc.duplicated()].unique():
        add(d, "CONCURSO_DUPLICADO", "ERRO", COL_CONCURSO, d, "Número de concurso repetido.")
    if conc.notna().any():
        faltando = sorted(set(range(int(conc.min()), int(conc.max()) + 1)) - set(conc.dropna().astype(int)))
        for f in faltando:
            add(f, "CONCURSO_AUSENTE", "AVISO", COL_CONCURSO, None, "Lacuna na sequência de concursos.")

    out = pd.DataFrame(oc, columns=["concurso", "tipo", "severidade", "campo", "valor_bruto", "detalhe"])
    ordem_sev = {"ERRO": 0, "AVISO": 1, "INFO": 2}
    out["_o"] = out["severidade"].map(ordem_sev)
    out = out.sort_values(["_o", "tipo", "concurso"], kind="stable").drop(columns="_o").reset_index(drop=True)
    out.insert(0, "id_ocorrencia", range(1, len(out) + 1))
    return out


def _construir_kpis(concursos, locais, resumo, ocorrencias, metodo) -> pd.DataFrame:
    ativos = concursos[concursos["ganhadores_15"] > 0]
    soma_g = int(concursos["ganhadores_15"].sum())
    soma_peso = float(locais["peso_exato"].sum()) if len(locais) else 0.0
    soma_int = int(locais["ganhadores_estimados_int"].sum()) if len(locais) else 0
    somas_m = {m: (int(locais[f"ganhadores_{m}"].sum()) if len(locais) else 0) for m in METODOS}
    xx = locais[locais["uf"] == UF_SEM_LOCAL] if len(locais) else locais
    soma_xx = int(xx["ganhadores_uf_ficticia"].sum()) if len(xx) else 0
    soma_div = int(concursos.loc[concursos["flag_divergencia"], "divergencia_ganhadores"].sum())

    if len(locais):
        por_conc = locais.groupby("concurso").agg(
            g=("ganhadores_15", "first"),
            **{m: (f"ganhadores_{m}", "sum") for m in METODOS})
        erro = np.zeros(len(por_conc), dtype=bool)
        for m in METODOS:
            erro |= (por_conc["g"] != por_conc[m]).to_numpy()
        conc_soma_errada = int(erro.sum())
    else:
        conc_soma_errada = 0
    acum_em_locais = int(locais["concurso"].isin(concursos.loc[concursos["acumulado_sem_ganhador"], "concurso"]).sum()) \
        if len(locais) else 0
    acum_em_div = int((concursos["acumulado_sem_ganhador"] & concursos["flag_divergencia"]).sum())
    fora = np.zeros(len(resumo), dtype=bool)
    for m in METODOS:
        col = resumo[f"ganhadores_estimados_{m}"]
        fora |= ((col < resumo["min_possivel"]) | (col > resumo["max_possivel"])).to_numpy()
    fora_limite = int(fora.sum())

    linhas = [
        ("Geral", "total_concursos", len(concursos), "Linhas da aba LOTOFÁCIL."),
        ("Geral", "concurso_inicial", int(concursos["concurso"].min()), ""),
        ("Geral", "concurso_final", int(concursos["concurso"].max()), ""),
        ("Acumulados", "total_acumulados_sem_ganhador", int(concursos["acumulado_sem_ganhador"].sum()),
         "Ganhadores 15 acertos == 0 (Cidade / UF vazia é esperada)."),
        ("Acumulados", "acumulados_com_cidade_uf_vazia",
         int((concursos["acumulado_sem_ganhador"] & concursos["cidade_uf_bruto"].map(_vazio)).sum()), ""),
        ("Acumulados", "acumulados_com_observacao_vazia",
         int((concursos["acumulado_sem_ganhador"] & ~concursos["obs_preenchida"]).sum()),
         "Observação não é exigida nos acumulados."),
        ("Acumulados", "observacoes_mencionando_acumulou", int(concursos["obs_menciona_acumulou"].sum()), ""),
        ("Ganhadores", "concursos_com_ganhadores", len(ativos), ""),
        ("Ganhadores", "concursos_conciliados", int((concursos["status_auditoria"] == "CONCILIADO").sum()),
         "ganhadores_15 == qtd_locais_listados"),
        ("Ganhadores", "concursos_divergentes", int(concursos["flag_divergencia"].sum()),
         "ganhadores_15 > qtd_locais_listados"),
        ("Ganhadores", "concursos_locais_excedem", int((concursos["status_auditoria"] == "LOCAIS_EXCEDEM").sum()), ""),
        ("Ganhadores", "soma_divergencia_ganhadores", soma_div,
         "Ganhadores sem local individual listado."),
        ("Ganhadores", "soma_ganhadores_15", soma_g, "Soma de Ganhadores 15 acertos (fonte)."),
        ("Reconciliação", "locais_reconciliados_linhas", len(locais), ""),
        ("Reconciliação", "soma_peso_exato", round(soma_peso, 6), "Deve ser igual a soma_ganhadores_15."),
        ("Reconciliação", f"soma_ganhadores_estimados_int ({metodo})", soma_int, "Método selecionado."),
        *[("Reconciliação", f"soma_ganhadores_{m}", v, "") for m, v in somas_m.items()],
        ("Reconciliação", f"linhas_uf_{UF_SEM_LOCAL}_sem_local", len(xx),
         f"Uma linha extra (UF {UF_SEM_LOCAL}) por concurso divergente."),
        ("Reconciliação", f"ganhadores_uf_{UF_SEM_LOCAL}_sem_local", soma_xx,
         "Excedente atribuído à UF fictícia no método uf_ficticia."),
        ("Validação", "check_soma_peso_igual_ganhadores", bool(abs(soma_peso - soma_g) < 1e-6), ""),
        ("Validação", "check_soma_int_igual_ganhadores",
         bool(soma_int == soma_g and all(v == soma_g for v in somas_m.values())), ""),
        ("Validação", f"check_uf_{UF_SEM_LOCAL}_igual_divergencia", bool(soma_xx == soma_div), ""),
        ("Validação", "concursos_com_soma_int_diferente", conc_soma_errada, "Esperado 0 (por concurso)."),
        ("Validação", "acumulados_em_locais_reconciliados", acum_em_locais, "Esperado 0."),
        ("Validação", "acumulados_com_flag_divergencia", acum_em_div, "Esperado 0."),
        ("Validação", "ufs_fora_do_intervalo_min_max", fora_limite, "Esperado 0."),
        ("Validação", "ceil_usado_para_totais", "NÃO",
         "Distribuição inteira por divisão inteira + resto; nenhum CEIL * qtd_locais."),
        ("Qualidade", "ocorrencias_total", len(ocorrencias), ""),
    ]
    for sev in ("ERRO", "AVISO", "INFO"):
        linhas.append(("Qualidade", f"ocorrencias_{sev.lower()}", int((ocorrencias["severidade"] == sev).sum()), ""))
    linhas.append(("Execução", "metodo_inteiro", metodo,
                   "Método usado em ganhadores_estimados_int (também na coluna 'metodo' de "
                   "Locais_Reconciliados). Reprocessar com --metodo para comparar."))
    nota = [
        ("nota_uf_XX",
         f"UF '{UF_SEM_LOCAL}' NÃO é um estado: agrupa os ganhadores sem local individual listado "
         "na fonte (ganhadores_15 - qtd_locais_listados) nos concursos divergentes."),
        ("nota_leitura_estadual",
         f"Para o piso estadual auditável, filtre uf != '{UF_SEM_LOCAL}' (ou eh_sem_local = FALSE). "
         "Esses valores são mínimos garantidos, não totais: o excedente em XX pode pertencer a "
         "qualquer UF listada no mesmo concurso (ver min_possivel/max_possivel)."),
        ("nota_nao_somar_xx",
         f"Nunca some, ranqueie ou compare '{UF_SEM_LOCAL}' como se fosse um estado. "
         "Ele entra apenas no fechamento do total geral."),
        ("nota_peso_exato",
         f"Na linha '{UF_SEM_LOCAL}', peso_exato = 0 e ela não conta em qtd_locais_listados; "
         "a camada fracionária reparte os ganhadores só entre os locais reais."),
    ]
    linhas.extend(("Nota metodológica", k, "LEIA", v) for k, v in nota)
    linhas.append(("Execução", "gerado_em", datetime.now().strftime("%Y-%m-%d %H:%M:%S"), ""))
    return pd.DataFrame(linhas, columns=["grupo", "indicador", "valor", "observacao"])


def processar(df: pd.DataFrame, metodo: str = METODO_PADRAO) -> Resultado:
    if metodo not in METODOS:
        raise ValueError(f"metodo deve ser um de {METODOS}")
    faltantes = [c for c in (COL_CONCURSO, COL_DATA, COL_G15, COL_LOCAL) if c not in df.columns]
    if faltantes:
        raise KeyError(f"Colunas obrigatórias ausentes: {faltantes}")
    original = df.copy(deep=True)
    concursos = _construir_concursos(df)
    locais = _construir_locais(concursos, metodo)
    resumo = _construir_resumo_uf(locais)
    ocorr = _construir_ocorrencias(df, concursos, locais)
    kpis = _construir_kpis(concursos, locais, resumo, ocorr, metodo)
    return Resultado(original, concursos, locais, resumo, ocorr, kpis, metodo)


# --------------------------------------------------------------------------- #
# Saída Excel / CSV
# --------------------------------------------------------------------------- #
FMT_MOEDA = '"R$" #,##0.00'
FMT_INT = "#,##0"
FMT_PESO = "0.000000"
FMT_PCT = "0.00%"
FMT_DATA = "DD/MM/YYYY"


def _formato_coluna(nome: str) -> str | None:
    if nome.startswith("rs_") or nome.endswith("_rs"):
        return FMT_MOEDA
    if nome in ("peso_exato", "soma_peso_exato", "peso_historico_uf"):
        return FMT_PESO
    if nome.endswith("_pct"):
        return FMT_PCT
    if nome.startswith("data"):
        return FMT_DATA
    if nome in ("concurso", "linha_origem", "id_ocorrencia", "ordem_local"):
        return "0"
    if (nome.startswith(("ganhadores", "qtd_", "divergencia", "concursos_", "locais_", "min_", "max_"))
            or nome == "amplitude"):
        return FMT_INT
    return None


def _valor_celula(v):
    if v is None:
        return None
    if isinstance(v, pd.Timestamp):
        return None if pd.isna(v) else v.to_pydatetime()
    if isinstance(v, np.datetime64):
        return None if np.isnat(v) else pd.Timestamp(v).to_pydatetime()
    if v is pd.NA or v is pd.NaT:
        return None
    if isinstance(v, (np.bool_,)):
        return bool(v)
    if isinstance(v, np.integer):
        return int(v)
    if isinstance(v, (np.floating, float)):
        return None if np.isnan(v) else float(v)
    return v


def _escrever_aba(wb, nome: str, df: pd.DataFrame) -> None:
    ws = wb.create_sheet(nome)
    ws.append(list(df.columns))
    for linha in df.itertuples(index=False, name=None):
        ws.append([_valor_celula(v) for v in linha])
    _formatar_aba(ws, list(df.columns), formatos=True)


def _formatar_aba(ws, colunas, formatos: bool) -> None:
    cab_fill = PatternFill("solid", fgColor="1F4E78")
    cab_font = Font(bold=True, color="FFFFFF")
    for i, nome in enumerate(colunas, start=1):
        cel = ws.cell(row=1, column=i)
        cel.fill, cel.font = cab_fill, cab_font
        cel.alignment = Alignment(vertical="center", wrap_text=True)
        letra = get_column_letter(i)
        fmt = _formato_coluna(str(nome)) if formatos else None
        if fmt:
            for (c,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                c.number_format = fmt
        amostra = [len(str(nome))] + [len(str(c.value)) for (c,) in
                                      ws.iter_rows(min_row=2, max_row=min(ws.max_row, 300), min_col=i, max_col=i)
                                      if c.value is not None]
        ws.column_dimensions[letra].width = max(10, min(60, max(amostra) + 2))
    ws.freeze_panes = "B2" if len(colunas) > 3 else "A2"
    if ws.max_row >= 1 and colunas:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(colunas))}{max(ws.max_row, 1)}"


def salvar_excel(res: Resultado, entrada: Path, saida: Path) -> None:
    """Abre o arquivo original (preservando a aba LOTOFÁCIL célula a célula)
    e acrescenta as abas derivadas."""
    wb = load_workbook(entrada)
    nome_orig = ABA_ORIGINAL if ABA_ORIGINAL in wb.sheetnames else wb.sheetnames[0]
    for nome in list(wb.sheetnames):
        if nome != nome_orig:
            del wb[nome]
    ws_orig = wb[nome_orig]
    ws_orig.title = ABA_ORIGINAL
    # Somente visualização (não altera valores): congelar cabeçalho e filtro.
    ws_orig.freeze_panes = "C2"
    ws_orig.auto_filter.ref = ws_orig.dimensions

    concursos = res.concursos.copy()
    locais = res.locais.copy()
    _escrever_aba(wb, "Concursos_Auditoria", concursos)
    _escrever_aba(wb, "Locais_Reconciliados", locais)
    _escrever_aba(wb, "Resumo_UF_Sensibilidade", res.resumo_uf)
    _escrever_aba(wb, "Ocorrencias_Qualidade", res.ocorrencias)
    _escrever_aba(wb, "KPIs_Auditoria", res.kpis)
    ws_kpi = wb["KPIs_Auditoria"]
    ws_kpi.freeze_panes = "A2"
    ws_kpi.column_dimensions["D"].width = 100
    for (cel,) in ws_kpi.iter_rows(min_row=2, min_col=4, max_col=4):
        cel.alignment = Alignment(wrap_text=True, vertical="top")
    destaque = PatternFill("solid", fgColor="FFF2CC")
    for linha in ws_kpi.iter_rows(min_row=2):
        if linha[0].value == "Nota metodológica":
            for cel in linha:
                cel.fill = destaque
    saida.parent.mkdir(parents=True, exist_ok=True)
    wb.save(saida)


def salvar_csv(locais: pd.DataFrame, caminho: Path, sep: str = ";") -> None:
    decimal = "," if sep == ";" else "."
    out = locais.copy()
    out["data_sorteio"] = pd.to_datetime(out["data_sorteio"]).dt.strftime("%d/%m/%Y")
    out.to_csv(caminho, index=False, sep=sep, decimal=decimal, encoding="utf-8-sig")


def verificar_aba_original(entrada: Path, saida: Path) -> bool:
    """Confere célula a célula que a aba LOTOFÁCIL da saída é idêntica à da entrada."""
    a = load_workbook(entrada, read_only=True)
    b = load_workbook(saida, read_only=True)
    wa = a[ABA_ORIGINAL] if ABA_ORIGINAL in a.sheetnames else a[a.sheetnames[0]]
    wb_ = b[ABA_ORIGINAL]
    # Alguns arquivos trazem a tag <dimension> incorreta (ex.: "A1"); em modo
    # read-only isso truncaria a leitura. Recalcula a área real.
    wa.reset_dimensions()
    wb_.reset_dimensions()
    try:
        def _sem_vazios_finais(linha):
            linha = list(linha)
            while linha and linha[-1] is None:
                linha.pop()
            return linha

        for ra, rb in zip(wa.iter_rows(values_only=True), wb_.iter_rows(values_only=True), strict=True):
            if _sem_vazios_finais(ra) != _sem_vazios_finais(rb):
                return False
        return True
    except ValueError:  # nº de linhas diferente
        return False
    finally:
        a.close()
        b.close()


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def ler_entrada(caminho: Path) -> pd.DataFrame:
    xls = pd.ExcelFile(caminho)
    aba = ABA_ORIGINAL if ABA_ORIGINAL in xls.sheet_names else xls.sheet_names[0]
    return pd.read_excel(xls, sheet_name=aba, dtype={COL_LOCAL: object, COL_OBS: object})


def _resolver_entrada(arg: str | None) -> Path:
    if arg:
        return Path(arg)
    for nome in ENTRADAS_PADRAO:
        if Path(nome).exists():
            return Path(nome)
    raise SystemExit(f"Arquivo de entrada não encontrado. Informe --input (procurado: {ENTRADAS_PADRAO}).")


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Tratativa e reconciliação auditável da Lotofácil por UF.")
    ap.add_argument("--input", help="Planilha de entrada (padrão: procura no diretório atual).")
    ap.add_argument("--output", default=SAIDA_PADRAO, help=f"Planilha de saída (padrão: {SAIDA_PADRAO}).")
    ap.add_argument("--metodo", choices=METODOS, default=METODO_PADRAO,
                    help=f"Estimativa inteira por local (padrão: {METODO_PADRAO}).")
    ap.add_argument("--csv", default=None, help=f"CSV de locais (padrão: {CSV_PADRAO} ao lado da saída).")
    ap.add_argument("--csv-sep", default=";", help="Separador do CSV (padrão ';' com decimal ',').")
    args = ap.parse_args(argv)

    entrada = _resolver_entrada(args.input)
    saida = Path(args.output)
    csv = Path(args.csv) if args.csv else saida.with_name(CSV_PADRAO)

    df = ler_entrada(entrada)
    res = processar(df, args.metodo)
    salvar_excel(res, entrada, saida)
    salvar_csv(res.locais, csv, args.csv_sep)
    aba_ok = verificar_aba_original(entrada, saida)

    c, l = res.concursos, res.locais
    soma_g = int(c["ganhadores_15"].sum())
    soma_peso = float(l["peso_exato"].sum()) if len(l) else 0.0
    soma_int = int(l["ganhadores_estimados_int"].sum()) if len(l) else 0

    print("=" * 66)
    print(" Lotofácil — tratativa e reconciliação auditável")
    print("=" * 66)
    print(f" Entrada                          : {entrada}")
    print(f" Saída Excel                      : {saida}")
    print(f" Saída CSV (UTF-8 com BOM)        : {csv}")
    print(f" Método inteiro                   : {res.metodo}")
    print("-" * 66)
    print(f" Total de concursos               : {len(c):,}".replace(",", "."))
    print(f" Total de acumulados (0 ganhad.)  : {int(c['acumulado_sem_ganhador'].sum()):,}".replace(",", "."))
    print(f" Total de divergentes             : {int(c['flag_divergencia'].sum()):,}".replace(",", "."))
    print(f" Soma Ganhadores 15 acertos       : {soma_g:,}".replace(",", "."))
    print(f" Soma peso_exato                  : {soma_peso:,.6f}".replace(",", "X").replace(".", ",").replace("X", "."))
    print(f" Soma ganhadores_estimados_int    : {soma_int:,}".replace(",", "."))
    if res.metodo == "uf_ficticia":
        soma_xx = int(l.loc[l["uf"] == UF_SEM_LOCAL, "ganhadores_estimados_int"].sum()) if len(l) else 0
        print(f"   dos quais na UF fictícia {UF_SEM_LOCAL}    : {soma_xx:,}".replace(",", ".")
              + " (ganhadores sem local listado)")
    print("-" * 66)
    print(f" Soma peso_exato == ganhadores    : {'OK' if abs(soma_peso - soma_g) < 1e-6 else 'FALHOU'}")
    print(f" Soma inteira == ganhadores       : {'OK' if soma_int == soma_g else 'FALHOU'}")
    print(f" Aba LOTOFÁCIL idêntica à origem  : {'OK' if aba_ok else 'FALHOU'}")
    print(" CEIL NÃO foi usado para totais: estimativas inteiras = divisão inteira")
    print(" + distribuição do resto, com soma exata por concurso.")
    print("=" * 66)
    return 0 if (aba_ok and soma_int == soma_g and abs(soma_peso - soma_g) < 1e-6) else 1


if __name__ == "__main__":
    sys.exit(main())
