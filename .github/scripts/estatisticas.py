# -*- coding: utf-8 -*-
"""
Coleta diária de estatísticas do repositório (executada pelo GitHub Actions).

- Downloads: total acumulado de cada arquivo publicado nas Releases (sempre disponível).
- Visitas, clones e origens: o GitHub só guarda os últimos 14 dias; este script
  acumula o histórico. Exige o segredo TRAFFIC_TOKEN (veja .github/ESTATISTICAS.md na branch main).

Os dados ficam na branch "estatisticas", na pasta estatisticas/.
"""
import csv
import datetime as dt
import json
import os
import urllib.error
import urllib.request
from pathlib import Path

REPO = os.environ["GITHUB_REPOSITORY"]
TOKEN = os.environ.get("GITHUB_TOKEN", "")
TOKEN_TRAFEGO = os.environ.get("TRAFFIC_TOKEN", "")
PASTA = Path("estatisticas")
HOJE = dt.datetime.now(dt.timezone(dt.timedelta(hours=-3))).date().isoformat()  # horário de Brasília


def api(caminho, token):
    req = urllib.request.Request(
        f"https://api.github.com/repos/{REPO}/{caminho}",
        headers={"Accept": "application/vnd.github+json", "X-GitHub-Api-Version": "2022-11-28",
                 **({"Authorization": f"Bearer {token}"} if token else {})})
    with urllib.request.urlopen(req, timeout=60) as r:
        return json.load(r)


def ler_csv(arq):
    if not arq.exists():
        return []
    with open(arq, encoding="utf-8", newline="") as f:
        return list(csv.DictReader(f))


def gravar_csv(arq, campos, linhas):
    with open(arq, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=campos)
        w.writeheader()
        w.writerows(linhas)


def coletar_downloads():
    arq = PASTA / "downloads.csv"
    linhas = [l for l in ler_csv(arq) if l["data"] != HOJE]  # reexecução no mesmo dia substitui
    for rel in api("releases?per_page=100", TOKEN):
        for a in rel.get("assets", []):
            linhas.append({"data": HOJE, "versao": rel["tag_name"], "arquivo": a["name"],
                           "downloads_acumulados": a["download_count"]})
    gravar_csv(arq, ["data", "versao", "arquivo", "downloads_acumulados"], linhas)
    return linhas


def coletar_trafego():
    """Visitas e clones por dia (mescla com o histórico) e origens das visitas."""
    if not TOKEN_TRAFEGO:
        return None, None
    try:
        visitas = api("traffic/views?per=day", TOKEN_TRAFEGO)
        clones = api("traffic/clones?per=day", TOKEN_TRAFEGO)
        origens = api("traffic/popular/referrers", TOKEN_TRAFEGO)
    except urllib.error.HTTPError as e:
        print(f"Não foi possível ler o tráfego (HTTP {e.code}). Confira o segredo TRAFFIC_TOKEN.")
        return None, None

    arq = PASTA / "visitas.csv"
    por_dia = {l["data"]: l for l in ler_csv(arq)}
    for chave, dados in (("visitas", visitas.get("views", [])), ("clones", clones.get("clones", []))):
        for d in dados:
            dia = d["timestamp"][:10]
            l = por_dia.setdefault(dia, {"data": dia, "visitas": 0, "visitantes_unicos": 0,
                                         "clones": 0, "clonadores_unicos": 0})
            if chave == "visitas":
                l["visitas"], l["visitantes_unicos"] = d["count"], d["uniques"]
            else:
                l["clones"], l["clonadores_unicos"] = d["count"], d["uniques"]
    linhas = [por_dia[k] for k in sorted(por_dia)]
    gravar_csv(arq, ["data", "visitas", "visitantes_unicos", "clones", "clonadores_unicos"], linhas)

    arq_o = PASTA / "origens.csv"
    hist = [l for l in ler_csv(arq_o) if l["data"] != HOJE]
    for o in origens:
        hist.append({"data": HOJE, "origem": o["referrer"], "visitas_14_dias": o["count"],
                     "unicos_14_dias": o["uniques"]})
    gravar_csv(arq_o, ["data", "origem", "visitas_14_dias", "unicos_14_dias"], hist)
    return linhas, origens


def total_em(linhas, data):
    return sum(int(l["downloads_acumulados"]) for l in linhas if l["data"] == data)


def escrever_resumo(downloads, visitas, origens):
    datas = sorted({l["data"] for l in downloads})
    total = total_em(downloads, HOJE)

    def ganho(dias):
        limite = (dt.date.fromisoformat(HOJE) - dt.timedelta(days=dias)).isoformat()
        anteriores = [d for d in datas if d <= limite]
        return total - total_em(downloads, anteriores[-1]) if anteriores else None

    def fmt(v):
        return "—" if v is None else str(v)

    r = [f"# Estatísticas — Conversor de Processos", "", f"Atualizado em {HOJE} (coleta diária automática).", "",
         "## Downloads", "", f"- **Total acumulado:** {total}",
         f"- Últimos 7 dias: {fmt(ganho(7))}", f"- Últimos 30 dias: {fmt(ganho(30))}", "",
         "| Versão | Arquivo | Downloads |", "|---|---|---|"]
    for l in sorted((l for l in downloads if l["data"] == HOJE), key=lambda x: x["versao"], reverse=True):
        r.append(f"| {l['versao']} | {l['arquivo']} | {l['downloads_acumulados']} |")
    r += ["", "## Visitas à página do repositório", ""]
    if visitas is None:
        r.append("Não coletadas: falta configurar o segredo TRAFFIC_TOKEN (veja .github/ESTATISTICAS.md na branch main).")
    else:
        ult30 = [l for l in visitas if l["data"] > (dt.date.fromisoformat(HOJE) - dt.timedelta(days=30)).isoformat()]
        r += [f"- Visitas nos últimos 30 dias: {sum(int(l['visitas']) for l in ult30)}",
              f"- Visitas desde o início da coleta: {sum(int(l['visitas']) for l in visitas)}", "",
              "Origens das visitas (últimos 14 dias):", "", "| Origem | Visitas | Únicos |", "|---|---|---|"]
        r += [f"| {o['referrer']} | {o['count']} | {o['uniques']} |" for o in origens] or ["| — | — | — |"]
    r += ["", "Arquivos com o histórico completo: `downloads.csv`, `visitas.csv`, `origens.csv`.", ""]
    (PASTA / "RESUMO.md").write_text("\n".join(r), encoding="utf-8")


if __name__ == "__main__":
    PASTA.mkdir(exist_ok=True)
    d = coletar_downloads()
    v, o = coletar_trafego()
    escrever_resumo(d, v, o)
    print((PASTA / "RESUMO.md").read_text(encoding="utf-8"))
