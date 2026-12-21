"""Comparação entre estados a partir do repositório couri-consult/radar-fiscal-estados.

O radar já coleta RREO/RGF dos 27 entes e calcula os indicadores com as mesmas contas
usadas em loaders/indicadores.py. Aqui só lemos o JSON publicado no GitHub; nenhuma
chamada extra ao SICONFI.
"""
from ._http import get_json

URL = "https://raw.githubusercontent.com/couri-consult/radar-fiscal-estados/main/dados/indicadores_{ano}.json"

# chave no panorama -> chave no radar
MAPA = {
    "despcorr_reccorr": "i4_despcorr_reccorr",
    "resprim_rcl": "i7_resprim_rcl",
    "servdivida_rcl": "i8_servdivida_rcl",
    "pessoal_rcl": "dtp_pct_rcl_rgf",
    "invest_rcl": "i1_invest_rcl",
    "investampl_rcl": "i9_investampl_rcl",
    "transf_reccorr": "i2_transf_reccorr",
    "rectrib_pc": "i12_recpropria_pc",
    "dcl_rcl": "i6_dcl_rcl",
    "dc_rcl": "i13_dc_rcl",
    "garantias_rcl": "i14_garantias_rcl",
    "opcredito_rcl": "i15_opcredito_rcl",
    "ppp_rcl": "i16_ppp_rcl",
}


def load(ano):
    return get_json(URL.format(ano=ano), retries=3)


def _mediana(v):
    v = sorted(v)
    n = len(v)
    return None if not n else (v[n // 2] if n % 2 else (v[n // 2 - 1] + v[n // 2]) / 2)


def comparar(rows, uf, chave, maior_melhor):
    """Posição de `uf` (1 = melhor) e mediana dos estados no indicador `chave` do panorama."""
    rk = MAPA.get(chave)
    vals = [(r["uf"], r.get(rk)) for r in rows if rk and r.get(rk) is not None]
    if not vals:
        return None
    meu = next((v for u, v in vals if u == uf), None)
    if meu is None:
        return {"posicao": None, "empate": 0, "n": len(vals), "mediana": round(_mediana([v for _, v in vals]), 2)}
    # posição = 1 + estados estritamente melhores; empatados dividem a mesma posição
    melhores = sum(1 for _, v in vals if (v > meu if maior_melhor else v < meu))
    empate = sum(1 for _, v in vals if v == meu) - 1
    return {"posicao": melhores + 1, "empate": empate, "n": len(vals),
            "mediana": round(_mediana([v for _, v in vals]), 2)}


def investimentos(rows):
    """Ranking de investimento/RCL no formato da aba 'investimentos' do manual."""
    vals = sorted([(r["uf"], r["i1_invest_rcl"]) for r in rows if r.get("i1_invest_rcl") is not None],
                  key=lambda x: x[1])
    n = len(vals)
    out = [{"estado": u, "pct": v, "ranking": n - i, "destaque": None} for i, (u, v) in enumerate(vals)]
    media = round(sum(v for _, v in vals) / n, 2)
    out.append({"estado": "Média BR", "pct": media, "ranking": None, "destaque": "green"})
    return out
