"""Confere a provisão de IRPJ/CSLL: 3º tri igual à guia da JFS e nenhuma baixa contada duas vezes. Uso: python3 src/teste_provisao.py"""
import collections, datetime as dt, json
from gerar_posicao import RAIZ, provisao_ir

D = json.loads((RAIZ / "dados" / "omie.json").read_text(encoding="utf-8"))
q = provisao_ir(D, [], dt.date(2026, 12, 29))
assert q[2]["total"] == 633511.17, q[2]["total"]  # demonstrativo ECF da JFS, 3º tri/2026
assert q[3]["est"] == 0, f"4º tri com base estimada: {q[3]['est']}"  # toda nota recebida tem bruto e retenção reais
b = collections.Counter(l["nCodLanc"] for t in D["R"] for l in t.get("lancamentos", []))
assert max(b.values()) == 1, "baixa repetida"
n = {l["nIdLancCC"] for t in D["R"] for l in t.get("lancamentos", [])}  # um crédito do banco pode cobrir vários títulos
soltos = [x for x in D["L"] if x["cabecalho"]["dDtLanc"][3:] in ("10/2026", "11/2026", "12/2026") and x["diversos"]["cNatureza"] == "R"
          and str(x["detalhes"].get("cCodCateg") or "").startswith("1.01") and x["nCodLanc"] not in n]
assert not soltos, f"{len(soltos)} recebimentos fora das baixas (foi o que dobrou as NFS-e 414 e 415 em 09/12)"
import gerar_posicao as G
w = [x for x in G.ler_webpilot().values() if (x["emis"].year, x["emis"].month) == (2026, 11)]
iss = 0.05 * sum(x["bruto"] for x in w if "ISS RF" not in x["grupo"])
assert abs(iss - 113661.27) < 20, iss  # guia de ISS paga em 10/12/2026
for ref, darf in ((9, 210000), (8, 255000), (12, 400000)):  # DARFs 1841 pagos em 20/10 e 18/09; dez/26 = 3,6 mi distribuídos
    assert abs(G.irpfm(D, dt.date(2026, ref, 1), dt.date(2026, 12, 29), 210000) - darf) < 0.01, ref
print("ok", q[3]["total"])
