"""Indicadores fiscais de MT (RREO + RGF), série anual + últimos 12 meses do ano corrente.

As contas (cod_conta, colunas, tratamento de anexos sem linha) seguem as do repositório
couri-consult/radar-fiscal-estados (scripts/processar.py), para que o número de MT aqui
seja o mesmo do radar. Diferenças:
  - pessoal: usa a despesa total com pessoal do RGF Anexo 01 em % da RCL ajustada
    (o indicador da LRF), em vez do GND 1 empenhado do RREO;
  - ano corrente (parcial): os fluxos do RREO viram "últimos 12 meses" somando o
    acumulado do ano corrente ao ano anterior completo e tirando o acumulado do ano
    anterior até o mesmo bimestre. Estoques (RGF) usam o último quadrimestre publicado.

Respostas da API ficam em cache em .cache/siconfi/ (fora do git) para não repetir
chamadas: anos fechados não mudam.
"""
import json
import os
import time

from ._http import get_json

BASE = "https://apidatalake.tesouro.gov.br/ords/siconfi/tt"
ID_ENTE = 51  # Mato Grosso
HERE = os.path.dirname(os.path.abspath(__file__))
CACHE = os.path.join(HERE, "..", "..", ".cache", "siconfi")
THROTTLE = 2

RREO_ANEXOS = ["RREO-Anexo 01", "RREO-Anexo 03", "RREO-Anexo 06", "RREO-Anexo 13"]
RGF_ANEXOS = ["RGF-Anexo 01", "RGF-Anexo 02", "RGF-Anexo 03", "RGF-Anexo 04"]


# ── coleta ────────────────────────────────────────────────────────
def _cached(kind, ano, per, anexo, fetch, use_cache):
    os.makedirs(CACHE, exist_ok=True)
    fn = os.path.join(CACHE, f"MT_{kind}_{ano}_{per}_{anexo.replace(' ', '')}.json")
    if use_cache and os.path.exists(fn):
        with open(fn, encoding="utf-8") as f:
            return json.load(f)
    items = fetch()
    if items:
        with open(fn, "w", encoding="utf-8") as f:
            json.dump(items, f, ensure_ascii=False)
    time.sleep(THROTTLE)
    return items


def rreo(ano, bim, anexo, use_cache=True):
    def fetch():
        d = get_json(f"{BASE}/rreo", params={
            "an_exercicio": ano, "nr_periodo": bim, "co_tipo_demonstrativo": "RREO",
            "no_anexo": anexo, "co_esfera": "E", "id_ente": ID_ENTE})
        return d.get("items", [])
    return _cached("rreo", ano, bim, anexo, fetch, use_cache)


def rgf(ano, quad, anexo, use_cache=True):
    def fetch():
        d = get_json(f"{BASE}/rgf", params={
            "an_exercicio": ano, "in_periodicidade": "Q", "nr_periodo": quad,
            "co_tipo_demonstrativo": "RGF", "no_anexo": anexo, "co_poder": "E",
            "co_esfera": "E", "id_ente": ID_ENTE})
        return d.get("items", [])
    return _cached("rgf", ano, quad, anexo, fetch, use_cache)


# ── extração (mesmas regras do radar) ─────────────────────────────
def _num(v):
    try:
        return None if v in (None, "") else float(v)
    except (TypeError, ValueError):
        return None


def pick(items, code, cols, conta=None):
    cand = [i for i in items if i.get("cod_conta") == code
            and (conta is None or (i.get("conta") or "").strip() == conta)]
    for pat in cols:
        pl = pat.lower()
        for i in cand:
            col = (i.get("coluna") or "").strip().lower()
            if col.startswith(pl) or pl in col:
                v = _num(i.get("valor"))
                if v is not None:
                    return v
    return None


def pct(a, b):
    return None if a is None or not b else round(100.0 * a / b, 2)


REC = ["Até o Bimestre (c)"]
EMP = ["DESPESAS EMPENHADAS ATÉ O BIMESTRE (f)", "DESPESAS EMPENHADAS ATÉ O BIMESTRE"]
LIQ = ["DESPESAS LIQUIDADAS ATÉ O BIMESTRE (h)", "DESPESAS LIQUIDADAS ATÉ O BIMESTRE"]
QUAD = ["Até o 3º Quadrimestre", "Até o 2º Quadrimestre", "Até o 1º Quadrimestre"]
VALOC = ["% SOBRE A RCL AJUSTADA"]
EC = ["EXERCÍCIO CORRENTE (EC)"]

# fluxos do RREO que viram "últimos 12 meses" no ano corrente
FLUXOS = ["receita_corrente", "receita_tributaria", "transf_correntes", "desp_corrente_liq",
          "juros_emp", "amortizacao_emp", "invest_liq", "inversoes_liq", "resultado_primario"]


def bases_rreo(a1, a3, a6, a13):
    d = {
        "populacao": next((i.get("populacao") for i in a1 if i.get("populacao")), None),
        "receita_corrente": pick(a1, "ReceitasCorrentes", REC),
        "receita_tributaria": pick(a1, "ReceitaTributaria", REC),
        "transf_correntes": pick(a1, "TransferenciasCorrentes", REC),
        "desp_corrente_liq": pick(a1, "DespesasCorrentes", LIQ),
        "juros_emp": pick(a1, "JurosEEncargosDaDivida", EMP),
        "amortizacao_emp": pick(a1, "AmortizacaoDaDivida", EMP),
        "invest_liq": pick(a1, "Investimentos", LIQ),
        "inversoes_liq": pick(a1, "InversoesFinanceiras", LIQ),
        "rcl": pick(a3, "RREO3ReceitaCorrenteLiquida", ["TOTAL (ÚLTIMOS 12 MESES)", "TOTAL"])
               or pick(a3, "ReceitaCorrenteLiquida", ["TOTAL (ÚLTIMOS 12 MESES)", "TOTAL"]),
        "resultado_primario": pick(a6, "ResultadoPrimarioComRPPSAcimaDaLinha", ["VALOR"])
                              or pick(a6, "RREO6ResultadoPrimarioEstadosMunicipios", ["VALOR"]),
        "ppp_pct": pick(a13, "TotalDespesasPPPPercentualRCL", EC),
        "ppp_desp": pick(a13, "RREO13TotalDespesasPPP", EC) or pick(a13, "TotalDespesasPPP", EC),
    }
    if a13 and d["ppp_pct"] is None:
        d["ppp_pct"] = d["ppp_desp"] = 0.0  # anexo entregue sem PPP contratada
    return d


def bases_rgf(g1, g2, g3, g4):
    d = {
        "dtp_pct_rcl": pick(g1, "DespesaComPessoalTotal", ["% sobre a RCL Ajustada", "% sobre a RCL"]),
        "dtp": pick(g1, "DespesaComPessoalTotal", ["TOTAL (ÚLTIMOS 12 MESES) (a)", "TOTAL (ÚLTIMOS 12 MESES)"]),
        "dcl": pick(g2, "DividaConsolidadaLiquida", QUAD),
        "dc": pick(g2, "DividaConsolidada", QUAD),
        "rcl_rgf": pick(g2, "ReceitaCorrenteLiquidaAjustadaParaCalculoDosLimitesDeEndividamento", QUAD)
                   or pick(g2, "RGF2ReceitaCorrenteLiquida", QUAD),
        "garantias": pick(g3, "TotalGarantiasConcedidas", QUAD),
        "garantias_pct": pick(g3, "PercentualDoTotalDasGarantiasSobreARCL", QUAD),
        "opcredito": pick(g4, "TotalConsideradoParaFinsDaApuracaoDoCumprimentoDoLimiteOperacoesDeCredito", ["VALOR"]),
        "opcredito_pct": pick(g4, "TotalConsideradoParaFinsDaApuracaoDoCumprimentoDoLimiteOperacoesDeCredito", VALOC),
    }
    if g3 and d["garantias"] is None:
        d["garantias"] = d["garantias_pct"] = 0.0
    if g4 and d["opcredito"] is None:
        d["opcredito"] = d["opcredito_pct"] = 0.0
    return d


def indicadores(b):
    """b: bases RREO + RGF de um período. Devolve os 15 indicadores pedidos."""
    serv = None if None in (b["juros_emp"], b["amortizacao_emp"]) else b["juros_emp"] + b["amortizacao_emp"]
    ampl = None if None in (b["invest_liq"], b["inversoes_liq"]) else b["invest_liq"] + b["inversoes_liq"]
    pc = None if not (b["receita_tributaria"] and b["populacao"]) else round(b["receita_tributaria"] / b["populacao"], 2)
    return {
        "despcorr_reccorr": pct(b["desp_corrente_liq"], b["receita_corrente"]),
        "resultado_primario": b["resultado_primario"],
        "resprim_rcl": pct(b["resultado_primario"], b["rcl"]),
        "servdivida_rcl": pct(serv, b["rcl"]),
        "pessoal_rcl": b["dtp_pct_rcl"],
        "invest_rcl": pct(b["invest_liq"], b["rcl"]),
        "investampl_rcl": pct(ampl, b["rcl"]),
        "transf_reccorr": pct(b["transf_correntes"], b["receita_corrente"]),
        "rectrib_pc": pc,
        "dcl_rcl": pct(b["dcl"], b["rcl_rgf"]),
        "dc_rcl": pct(b["dc"], b["rcl_rgf"]),
        "garantias_rcl": b["garantias_pct"] if b["garantias_pct"] is not None else pct(b["garantias"], b["rcl_rgf"]),
        "opcredito_rcl": b["opcredito_pct"],
        "ppp_rcl": b["ppp_pct"],
    }


def _rreo_bases(ano, bim):
    a = {x: rreo(ano, bim, x) for x in RREO_ANEXOS}
    return bases_rreo(a["RREO-Anexo 01"], a["RREO-Anexo 03"], a["RREO-Anexo 06"], a["RREO-Anexo 13"])


def _rgf_bases(ano, quad):
    g = {x: rgf(ano, quad, x) for x in RGF_ANEXOS}
    return bases_rgf(g["RGF-Anexo 01"], g["RGF-Anexo 02"], g["RGF-Anexo 03"], g["RGF-Anexo 04"])


def serie(anos_fechados, ano_corrente=None, bim_corrente=None, quad_corrente=None):
    """Lista de períodos [{periodo, rotulo, bases, ind}] para MT."""
    out = []
    for ano in anos_fechados:
        print(f"[indicadores] {ano} (RREO 6º bim, RGF 3º quad)")
        b = {**_rreo_bases(ano, 6), **_rgf_bases(ano, 3)}
        out.append({"periodo": str(ano), "rotulo": str(ano), "parcial": False,
                    "rreo": f"{ano}/6", "rgf": f"{ano}/3", "bases": b, "ind": indicadores(b)})
    if ano_corrente and bim_corrente and quad_corrente:
        print(f"[indicadores] {ano_corrente} 12 meses (RREO {bim_corrente}º bim, RGF {quad_corrente}º quad)")
        cur = _rreo_bases(ano_corrente, bim_corrente)
        ant_full = _rreo_bases(ano_corrente - 1, 6)
        ant_ytd = _rreo_bases(ano_corrente - 1, bim_corrente)
        b = dict(cur)
        for k in FLUXOS:
            vals = (cur[k], ant_full[k], ant_ytd[k])
            b[k] = None if None in vals else vals[0] + vals[1] - vals[2]
        b.update(_rgf_bases(ano_corrente, quad_corrente))
        meses = ["fev", "abr", "jun", "ago", "out", "dez"][bim_corrente - 1]
        out.append({"periodo": f"{ano_corrente}-12m", "rotulo": f"12m até {meses}/{str(ano_corrente)[2:]}",
                    "parcial": True, "rreo": f"{ano_corrente}/{bim_corrente}",
                    "rgf": f"{ano_corrente}/{quad_corrente}", "bases": b, "ind": indicadores(b)})
    return out
