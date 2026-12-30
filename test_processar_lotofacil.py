# -*- coding: utf-8 -*-
"""Testes de processar_lotofacil_todos_uf.py  —  executar com:  pytest -q"""
import math
import random

import numpy as np
import pandas as pd
import pytest
from openpyxl import Workbook

import processar_lotofacil_todos_uf as P


def _df(linhas):
    """Monta um DataFrame mínimo no layout da aba LOTOFÁCIL."""
    base = []
    for i, (g, local, obs) in enumerate(linhas, start=1):
        base.append({
            P.COL_CONCURSO: i,
            P.COL_DATA: f"{(i % 28) + 1:02d}/01/2020",
            P.COL_G15: g,
            P.COL_LOCAL: local,
            "Rateio 15 acertos": "R$0,00" if g == 0 else "R$100.000,00",
            P.COL_OBS: obs,
        })
    return pd.DataFrame(base)


# --------------------------------------------------------------------------- #
# Padronização de Cidade / UF
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize("bruto, esperado", [
    ("São Paulo/SP", "SÃO PAULO/SP"),
    ("  rio  de   janeiro / rj ;Curitiba/PR", "RIO DE JANEIRO/RJ; CURITIBA/PR"),
    ("Canal Eletrônico; IRECE/BA", "CANAL ELETRONICO; IRECE/BA"),
    ("MG;;0; sp", "MG; SP"),
    ("BA; PR; SP", "BA; PR; SP"),
    (None, None),
    (np.nan, None),
    ("   ", None),
    ("0", None),
])
def test_padronizacao_cidade_uf(bruto, esperado):
    assert P.padronizar_cidade_uf(bruto) == esperado


def test_padronizacao_preserva_bruto_e_original():
    df = _df([(2, "  goiânia/go;  Curitiba/PR ", None)])
    copia = df.copy(deep=True)
    res = P.processar(df)
    pd.testing.assert_frame_equal(df, copia)            # entrada não foi alterada
    pd.testing.assert_frame_equal(res.original, copia)  # aba original preservada
    linha = res.concursos.iloc[0]
    assert linha["cidade_uf_bruto"] == "  goiânia/go;  Curitiba/PR "
    assert linha["cidade_uf_padronizada"] == "GOIÂNIA/GO; CURITIBA/PR"


def test_uf_truncada_corrigida():
    df = _df([(2, "SANTA HELENA DE GOIAS/G; Fortaleza/C", None), (1, "GOIANIA/GO", None)])
    res = P.processar(df)
    assert res.concursos["cidade_uf_padronizada"].iloc[0] == "SANTA HELENA DE GOIAS/GO; FORTALEZA/CE"
    loc = res.locais[res.locais["concurso"] == 1]
    assert loc["uf"].tolist() == ["GO", "CE"]
    assert loc["uf_corrigida_de"].tolist() == ["G", "C"]
    assert loc["local_bruto"].tolist() == ["SANTA HELENA DE GOIAS/G", "Fortaleza/C"]  # bruto preservado
    assert res.locais.loc[res.locais["concurso"] == 2, "uf_corrigida_de"].isna().all()
    oc = res.ocorrencias
    assert (oc["tipo"] == "UF_TRUNCADA_CORRIGIDA").sum() == 2
    assert not (oc["tipo"] == "UF_INVALIDA").any()
    assert set(res.resumo_uf["uf"]) == {"GO", "CE"}
    # Sigla de 1 letra sem cidade não é corrigida (não é 'CIDADE/UF')
    assert P.padronizar_cidade_uf("G") == "G"


def test_contagem_ignora_vazios_e_zero():
    assert P.contar_locais("A/SP; ;0;B/RJ;") == 2
    assert P.contar_locais(None) == 0


# --------------------------------------------------------------------------- #
# Acumulados
# --------------------------------------------------------------------------- #
def test_acumulado_com_observacao_e_local_nulos_nao_e_erro():
    df = _df([
        (0, None, None),        # acumulado, Observação nula
        (0, np.nan, np.nan),    # acumulado, tudo NaN
        (1, "SAO PAULO/SP", None),
    ])
    res = P.processar(df)
    c = res.concursos
    assert c["acumulado_sem_ganhador"].tolist() == [True, True, False]
    assert not c.loc[c["acumulado_sem_ganhador"], "flag_divergencia"].any()
    assert c.loc[c["acumulado_sem_ganhador"], "divergencia_ganhadores"].isna().all()
    assert (c.loc[c["acumulado_sem_ganhador"], "status_auditoria"] == "ACUMULADO").all()
    # Nenhuma linha de acumulado em Locais_Reconciliados
    assert set(res.locais["concurso"]) == {3}
    # Nenhuma ocorrência para os acumulados (local/observação vazios são esperados)
    assert not res.ocorrencias["concurso"].isin([1, 2]).any()
    # Observação continua sendo texto livre preservado (nula)
    assert c["observacao"].iloc[:2].isna().all()


def test_metadados_observacao():
    m = P.extrair_metadados_observacao(
        "ACUMULOU!!! Estimativa de prêmio (15 ACERTOS) próximo concurso: R$4.000.000,00 (QUATRO MILHÕES).")
    assert m["obs_menciona_acumulou"] is True
    assert m["obs_estimativa_proximo_rs"] == 4_000_000.00
    m2 = P.extrair_metadados_observacao("Acumulado próximo concurso R$ 1.519.613,62.")
    assert m2["obs_acumulado_proximo_rs"] == pytest.approx(1_519_613.62)
    assert P.extrair_metadados_observacao(None)["obs_preenchida"] is False


@pytest.mark.parametrize("texto, esperado, corrigido", [
    ("Estimativa de prêmio (15 ACERTOS) próximo concurso: R$1.200.00,00.", 1_200_000.0, "R$1.200.000,00"),
    ("Estimativa ...: R$1.500.000,0000 (HUM MILHÃO E QUINHENTOS  MIL REAIS).", 1_500_000.0, "R$1.500.000,00"),
    ("Estimativa ... em 08/08/2005: R$1.300.00,00.", 1_300_000.0, "R$1.300.000,00"),
])
def test_observacao_valor_malformado_corrigido(texto, esperado, corrigido):
    m = P.extrair_metadados_observacao(texto)
    assert m["obs_estimativa_proximo_rs"] == esperado
    assert m["obs_valor_corrigido"] == corrigido
    assert m["obs_valor_malformado"] is not None  # valor bruto mantido para auditoria


def test_observacao_valor_malformado_desconhecido_nao_e_inventado():
    m = P.extrair_metadados_observacao("Estimativa ... R$9.99.9,9.")
    assert m["obs_estimativa_proximo_rs"] is None
    assert m["obs_valor_corrigido"] is None
    assert m["obs_valor_malformado"] == "R$9.99.9,9"


def test_observacao_corrigida_gera_ocorrencia_e_preserva_texto():
    obs = "Estimativa de prêmio (15 ACERTOS) próximo concurso: R$1.200.00,00."
    res = P.processar(_df([(1, "A/SP", obs)]))
    assert res.concursos["observacao"].iloc[0] == obs
    oc = res.ocorrencias
    assert (oc["tipo"] == "OBSERVACAO_VALOR_CORRIGIDO").sum() == 1
    assert not (oc["tipo"] == "OBSERVACAO_VALOR_MALFORMADO").any()


# --------------------------------------------------------------------------- #
# Caso clássico: 5 ganhadores em 4 UFs
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize("metodo", P.METODOS)
def test_cinco_ganhadores_em_quatro_ufs(metodo):
    df = _df([(5, "BA; MG; PR; SP", "texto livre")])
    res = P.processar(df, metodo)
    c = res.concursos.iloc[0]
    assert c["qtd_locais_listados"] == 4
    assert c["divergencia_ganhadores"] == 1
    assert bool(c["flag_divergencia"]) is True

    todos = res.locais
    assert len(todos) == 5                                     # 4 locais + 1 linha UF XX
    assert todos["ganhadores_estimados_int"].sum() == 5
    assert todos["peso_exato"].sum() == pytest.approx(5)
    loc = todos[todos["uf"] != P.UF_SEM_LOCAL]
    assert loc["peso_exato"].tolist() == pytest.approx([1.25] * 4)
    assert (loc["ganhadores_estimados_int"] >= 1).all()       # todo local listado tem >= 1
    assert loc["eh_estimado"].all()
    assert (loc["origem_bruta"] == "BA; MG; PR; SP").all()
    assert (loc["metodo"] == metodo).all()
    if metodo == "base_resto":
        assert loc["ganhadores_estimados_int"].tolist() == [2, 1, 1, 1]
    if metodo == "uf_ficticia":
        assert todos["ganhadores_estimados_int"].tolist() == [1, 1, 1, 1, 1]

    # CEIL inflaria o total: ceil(1.25) * 4 = 8 != 5
    assert math.ceil(5 / 4) * 4 == 8
    assert todos["ganhadores_estimados_int"].sum() != 8

    r = res.resumo_uf.set_index("uf")
    reais = r.drop(index=P.UF_SEM_LOCAL)
    assert reais["min_possivel"].sum() == 4
    assert (reais["max_possivel"] == 2).all()
    assert r.loc[P.UF_SEM_LOCAL, "ganhadores_estimados_uf_ficticia"] == 1
    assert r.loc["BA", "ganhadores_estimados_base_resto"] == 2


def test_sem_divergencia_nao_e_estimado():
    res = P.processar(_df([(3, "A/SP; B/RJ; C/MG", None)]))
    assert not res.concursos["flag_divergencia"].iloc[0]
    assert res.locais["ganhadores_estimados_int"].tolist() == [1, 1, 1]
    assert not res.locais["eh_estimado"].any()


# --------------------------------------------------------------------------- #
# Soma exata por concurso
# --------------------------------------------------------------------------- #
def test_distribuidores_somam_exato():
    rnd = random.Random(42)
    for _ in range(2000):
        n = rnd.randint(1, 20)
        g = rnd.randint(0, 60)
        pesos = [rnd.random() * 10 for _ in range(n)]
        b = P.distribuir_base_resto(g, n)
        p = P.distribuir_proporcional(g, pesos)
        assert sum(b) == g and len(b) == n
        assert sum(p) == g and len(p) == n
        assert max(b) - min(b) <= 1
        if g >= n:
            assert min(p) >= 1


@pytest.mark.parametrize("metodo", P.METODOS)
def test_soma_exata_por_concurso(metodo):
    rnd = random.Random(7)
    ufs = sorted(P.UFS_VALIDAS)
    linhas = []
    for _ in range(300):
        if rnd.random() < 0.15:
            linhas.append((0, None, None))
            continue
        n = rnd.randint(1, 8)
        locais = "; ".join(f"CIDADE{rnd.randint(1, 99)}/{rnd.choice(ufs)}" for _ in range(n))
        g = n + (rnd.randint(0, 6) if rnd.random() < 0.3 else 0)
        linhas.append((g, locais, None))
    res = P.processar(_df(linhas), metodo)

    soma = res.locais.groupby("concurso").agg(g=("ganhadores_15", "first"),
                                              s=("ganhadores_estimados_int", "sum"),
                                              p=("peso_exato", "sum"))
    assert (soma["g"] == soma["s"]).all()
    assert np.allclose(soma["g"], soma["p"])
    total = res.concursos["ganhadores_15"].sum()
    assert res.locais["ganhadores_estimados_int"].sum() == total
    assert res.locais["peso_exato"].sum() == pytest.approx(total)
    # Estimativas por UF sempre dentro de [min_possivel, max_possivel]
    r = res.resumo_uf
    for col in [f"ganhadores_estimados_{m}" for m in P.METODOS]:
        assert ((r[col] >= r["min_possivel"]) & (r[col] <= r["max_possivel"])).all()
    k = res.kpis.set_index("indicador")["valor"]
    assert k["concursos_com_soma_int_diferente"] == 0
    assert k["ceil_usado_para_totais"] == "NÃO"


# --------------------------------------------------------------------------- #
# Ponta a ponta (Excel + CSV)
# --------------------------------------------------------------------------- #
def test_ponta_a_ponta_excel_csv(tmp_path):
    df = _df([(0, None, None), (5, "BA; MG; PR; SP", "Obs"), (2, "Canal Eletrônico; recife/pe", None)])
    entrada = tmp_path / "entrada.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = P.ABA_ORIGINAL
    ws.append(list(df.columns))
    for row in df.itertuples(index=False):
        ws.append([None if (isinstance(v, float) and np.isnan(v)) else v for v in row])
    wb.save(entrada)

    saida = tmp_path / "saida.xlsx"
    rc = P.main(["--input", str(entrada), "--output", str(saida), "--metodo", "proporcional_historico"])
    assert rc == 0

    abas = pd.read_excel(saida, sheet_name=None)
    assert list(abas) == ["LOTOFÁCIL", "Concursos_Auditoria", "Locais_Reconciliados",
                          "Resumo_UF_Sensibilidade", "Ocorrencias_Qualidade", "KPIs_Auditoria"]
    assert abas["LOTOFÁCIL"].shape == df.shape
    assert P.verificar_aba_original(entrada, saida)

    csv = tmp_path / P.CSV_PADRAO
    assert csv.read_bytes()[:3] == b"\xef\xbb\xbf"  # UTF-8 com BOM
    loc = pd.read_csv(csv, sep=";", decimal=",", encoding="utf-8-sig")
    assert loc["ganhadores_estimados_int"].sum() == 7
    assert "CANAL ELETRONICO" in set(loc["uf"])


def test_metodo_padrao_e_uf_ficticia():
    assert P.METODO_PADRAO == "uf_ficticia"
    res = P.processar(_df([(5, "BA; MG; PR; SP", None)]))
    assert res.metodo == "uf_ficticia"
    assert (res.locais["metodo"] == "uf_ficticia").all()
    assert (res.locais["ganhadores_estimados_int"] == res.locais["ganhadores_uf_ficticia"]).all()


def test_cinco_ganhadores_tres_locais_excedente_na_uf_xx():
    """Exemplo pedido: 5 ganhadores, 3 locais -> 1 + 1 + 1 e 2 na UF fictícia XX."""
    df = _df([(0, None, None), (5, "BA; PR; SP", None), (3, "A/SP; B/RJ; C/MG", None)])
    res = P.processar(df)
    c1 = res.locais[res.locais["concurso"] == 2]
    assert c1["uf"].tolist() == ["BA", "PR", "SP", "XX"]
    assert c1["ganhadores_estimados_int"].tolist() == [1, 1, 1, 2]
    xx = c1.iloc[-1]
    assert xx["local_padronizado"] == P.LOCAL_SEM_LOCAL
    assert xx["tipo_local"] == "sem_local" and bool(xx["eh_sem_local"])
    assert xx["peso_exato"] == 0 and xx["ordem_local"] == 4
    assert xx["qtd_locais_listados"] == 3                      # XX não conta como local listado
    # Concurso sem divergência e acumulado não recebem linha XX
    assert not ((res.locais["uf"] == "XX") & (res.locais["concurso"] != 2)).any()
    r = res.resumo_uf.set_index("uf")
    assert r.loc["XX", "ganhadores_estimados_uf_ficticia"] == 2
    assert r.loc["XX", "min_possivel"] == 0 and r.loc["XX", "max_possivel"] == 2
    assert r.loc["SP", "ganhadores_estimados_uf_ficticia"] == 2  # 1 (conc. 2) + 1 (conc. 3)
    assert not (res.ocorrencias["tipo"] == "UF_INVALIDA").any()
    k = res.kpis.set_index("indicador")["valor"]
    assert k["ganhadores_uf_XX_sem_local"] == 2
    assert bool(k["check_uf_XX_igual_divergencia"]) is True


def test_kpis_registram_metodo_e_nota_xx():
    for metodo in P.METODOS:
        k = P.processar(_df([(5, "BA; PR; SP", None)]), metodo).kpis.set_index("indicador")
        assert k.loc["metodo_inteiro", "valor"] == metodo
        assert "uf != 'XX'" in k.loc["nota_leitura_estadual", "observacao"]
        assert "Nunca some" in k.loc["nota_nao_somar_xx", "observacao"]
