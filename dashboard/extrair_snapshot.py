"""
Extração única (snapshot) para o dashboard estático de impacto do Saldo+.

O que faz, uma vez só:
  1. chama a API Ludos Pro (via app.ludos_client do saldo_backend, SEM modificar nada lá):
     /report/courses, /report/players, /report/performance e /report/play/course (curso 41);
  2. lê as enquetes da Ludos (Formulário Inicial e Final do 2º semestre) e os formulários do 1º semestre;
  3. aplica as regras aprovadas e grava dados_dashboard.json, já agregado e organizado pela
     Matriz de Indicadores do Saldo+ (R1 a R9) + bloco operacional.

Nada de e-mail, login ou nome completo de estudante no JSON. Pessoas em rankings: primeiro nome + inicial.
Dado que falta = null com o motivo. Nenhum número é inventado.

Uso (PowerShell, com o Python do saldo_backend, que já tem httpx/pydantic/openpyxl):
  cd "C:\\Users\\Cliente\\saldo\\dashboard"; & "C:\\Users\\Cliente\\Desktop\\saldo_backend\\.venv\\Scripts\\python.exe" extrair_snapshot.py
"""
import datetime as dt
import json
import os
import statistics
import sys
from collections import Counter, defaultdict

import openpyxl

# ----------------------------------------------------------------------------- caminhos
AQUI = os.path.dirname(os.path.abspath(__file__))
BACKEND = r"C:\Users\Cliente\Desktop\saldo_backend"
DOWNLOADS = r"C:\Users\Cliente\Downloads"
ENQUETES_XLSX = os.path.join(BACKEND, "ludospro_enquetes_2026-12-04T16-26-50.xlsx")
ESCOLAS_PREMIACAO_XLSX = os.path.join(BACKEND, "escolas_destaque_saldo_2026-11-30.xlsx")
S1_T0_XLSX = os.path.join(DOWNLOADS, "Formulário T0 - Jovem Saldo+ (respostas) (2).xlsx")
S1_FINAL_XLSX = os.path.join(DOWNLOADS, "Formulario_T1_Jovem_Saldo_completo.xlsx")
SAIDA = os.path.join(AQUI, "dados_dashboard.json")

CURSO = "41"
sys.stdout.reconfigure(encoding="utf-8")

# o config do backend lê o .env relativo ao diretório atual
_cwd = os.getcwd()
os.chdir(BACKEND)
sys.path.insert(0, BACKEND)
sys.dont_write_bytecode = True
from app.ludos_client import LudosClient  # noqa: E402
from app.institutions import (  # noqa: E402
    GROUPNAME_TO_SCHOOL, SCHOOL_COORDINATES, get_school_display_name,
    is_conta_teste, is_excluded_group,
)
from app.ingestion.transform import _corrigir_ordem_modulos  # noqa: E402
os.chdir(_cwd)


# ============================================================================= utilidades
def pct(n, d, casas=1):
    return round(100.0 * n / d, casas) if d else None


def media(vals, casas=2):
    vals = [v for v in vals if v is not None]
    return round(statistics.mean(vals), casas) if vals else None


def nome_curto(nome):
    """'Fabiana dos Reis Pires' -> 'Fabiana P.'"""
    partes = [p for p in str(nome or "").split() if p]
    if not partes:
        return None
    ign = {"da", "de", "do", "das", "dos", "e"}
    sobren = [p for p in partes[1:] if p.lower() not in ign]
    return partes[0].capitalize() + (f" {sobren[-1][0].upper()}." if sobren else "")


def likert(v):
    """'3 – Às vezes.' -> 3 ; None se não for escala."""
    s = str(v or "").strip()
    return int(s[0]) if s[:1] in "12345" and s[:1] != "" else None


def parse_dt(s):
    """A Ludos manda o horário em UTC; devolve em horário de Brasília (UTC−3)."""
    if not s:
        return None
    s = str(s).replace("Z", "")[:19]
    try:
        return dt.datetime.fromisoformat(s) - dt.timedelta(hours=3)
    except ValueError:
        return None


def pendente(motivo):
    return {"valor": None, "status": "pendente", "motivo": motivo}


# ============================================================================= 1. API (uma vez)
print("Chamando a API Ludos Pro (uma chamada por endpoint)...")
cli = LudosClient()
try:
    courses = cli.get_courses()
    players = cli.get_players()
    performance = cli.get_performance()
    c41 = next(c for c in courses if str(c["courseId"]) == CURSO)
    amanha = (dt.date.today() + dt.timedelta(days=1)).isoformat()
    play = cli.get_play_course(c41["externalCode"], "2020-01-01", amanha)
finally:
    cli.close()
DATA_EXTRACAO = dt.date.today()
print(f"  courses={len(courses)} players={len(players)} performance={len(performance)} play/course={len(play)}")

# ----------------------------------------------------------------------------- módulos (ordem corrigida)
modulos = _corrigir_ordem_modulos(CURSO, c41["modules"])
MOD_POS = {m["moduleId"]: i + 1 for i, m in enumerate(modulos)}
MOD_NOME = {m["moduleId"]: str(m["moduleName"]).strip() for m in modulos}

# ----------------------------------------------------------------------------- quem é estudante (regra aprovada)
# turma vinculada ao curso 41, com managerId, fora da conta de teste e dos grupos excluídos.
# SEM filtro de status: todos foram bloqueados no encerramento (30/11/2026).
grupos_41 = {str(g["groupName"]).strip() for g in c41["groups"] if not is_excluded_group(g["groupName"])}
por_id = {p["playerId"]: p for p in players}
estudantes = {}
for p in players:
    if not (p.get("managerId") or p.get("managerLogin")) or is_conta_teste(p.get("login")):
        continue
    turmas = [str(g["groupName"]).strip() for g in p.get("groups") or [] if str(g["groupName"]).strip() in grupos_41]
    if not turmas:
        continue
    turma = turmas[0]
    estudantes[p["playerId"]] = {
        "turma": turma,
        "escola": get_school_display_name(turma),
        "manager": p.get("managerId"),
        "status": p.get("status"),
    }
print(f"  estudantes do 2º semestre (regra aprovada): {len(estudantes)}")

prog = {x["playerId"]: float(x.get("progression") or 0) for x in performance if str(x["courseId"]) == CURSO}
for pid, e in estudantes.items():
    e["prog"] = prog.get(pid, 0.0)
    e["engajado"] = e["prog"] > 0
    e["concluinte"] = e["prog"] >= 100

# ----------------------------------------------------------------------------- notas e jogadas (/report/play/course)
JANELA_ESPONTANEA = "sábado/domingo, ou dia útil antes das 7h ou a partir das 19h (horário de Brasília)"


def fora_do_horario(d):
    return d.weekday() >= 5 or d.hour < 7 or d.hour >= 19


for e in estudantes.values():
    e.update(nota_mod={}, tocou=set(), concluiu_mod=set(), espontaneo=False)

for item in play:
    e = estudantes.get(item.get("playerId"))
    if e is None:
        continue
    for m in item.get("modules") or []:
        mid = m.get("moduleId")
        if mid not in MOD_POS:
            continue
        notas_ativ, n_ativ_concl = [], 0
        for a in m.get("activities") or []:
            plays = a.get("plays") or []
            if plays:
                e["tocou"].add(mid)
            concl = [pl for pl in plays if pl.get("completed")]
            if concl:
                n_ativ_concl += 1
                notas_ativ.append(max(float(pl.get("performance") or 0) for pl in concl))
            for pl in plays:
                d = parse_dt(pl.get("startDate"))
                if d and fora_do_horario(d):
                    e["espontaneo"] = True
        if notas_ativ:
            e["nota_mod"][mid] = statistics.mean(notas_ativ)
        total_ativ = len(next(mm for mm in modulos if mm["moduleId"] == mid).get("activities") or [])
        if total_ativ and n_ativ_concl >= total_ativ:
            e["concluiu_mod"].add(mid)

for e in estudantes.values():
    e["nota"] = statistics.mean(e["nota_mod"].values()) if e["nota_mod"] else None
    e["modulo_atual"] = max((MOD_POS[m] for m in e["tocou"]), default=None)


# ============================================================================= 2. Operacional 2º semestre
def resumo(grupo):
    n = len(grupo)
    eng = sum(1 for e in grupo if e["engajado"])
    conc = sum(1 for e in grupo if e["concluinte"])
    nota = media([e["nota"] for e in grupo], 1)
    return {
        "inscritos": n, "engajados": eng, "concluintes": conc,
        "ativacao": pct(eng, n), "retencao": pct(conc, eng), "concluintes_sobre_inscritos": pct(conc, n),
        "nota_media": nota,
    }


todos = list(estudantes.values())
tot_s2 = resumo(todos)

# escolas
por_escola = defaultdict(list)
for e in todos:
    por_escola[e["escola"]].append(e)
escolas_s2 = []
for nome, grupo in por_escola.items():
    r = resumo(grupo)
    eng_grupo = [e for e in grupo if e["engajado"]]
    r.update(
        escola=nome,
        turmas=len({e["turma"] for e in grupo}),
        professores=len({e["manager"] for e in grupo}),
        lat=SCHOOL_COORDINATES.get(nome, (None, None))[0],
        lng=SCHOOL_COORDINATES.get(nome, (None, None))[1],
        engajamento_espontaneo=pct(sum(1 for e in eng_grupo if e["espontaneo"]), len(eng_grupo)),
    )
    # Ranking 2S aprovado: (engajamento + conclusão + performance) ÷ 3
    # engajamento = ativação; conclusão = concluintes ÷ inscritos; performance = nota média (0–100)
    comp = [r["ativacao"], r["concluintes_sobre_inscritos"], r["nota_media"]]
    r["indice_ranking"] = round(sum(comp) / 3, 1) if all(c is not None for c in comp) else None
    escolas_s2.append(r)
escolas_s2.sort(key=lambda r: (r["indice_ranking"] is None, -(r["indice_ranking"] or 0)))
for i, r in enumerate(escolas_s2, 1):
    r["posicao"] = i

# professores (managerId)
por_prof = defaultdict(list)
for e in todos:
    por_prof[e["manager"]].append(e)
professores_s2 = []
for mid, grupo in por_prof.items():
    r = resumo(grupo)
    comp = [r["ativacao"], r["concluintes_sobre_inscritos"], r["nota_media"]]
    r.update(
        professor=nome_curto((por_id.get(mid) or {}).get("playerName")) or "Professor(a) não identificado(a)",
        escola=Counter(e["escola"] for e in grupo).most_common(1)[0][0],
        indice_ranking=round(sum(comp) / 3, 1) if all(c is not None for c in comp) else None,
    )
    professores_s2.append(r)
professores_s2.sort(key=lambda r: (r["indice_ranking"] is None, -(r["indice_ranking"] or 0)))
for i, r in enumerate(professores_s2, 1):
    r["posicao"] = i

# turmas + mapa de calor (turma x módulo: % da turma que concluiu o módulo)
por_turma = defaultdict(list)
for e in todos:
    por_turma[e["turma"]].append(e)
turmas_s2 = []
for t, grupo in sorted(por_turma.items()):
    r = resumo(grupo)
    r.update(turma=t, escola=get_school_display_name(t),
             modulos_concluidos_pct=[pct(sum(1 for e in grupo if m["moduleId"] in e["concluiu_mod"]), len(grupo))
                                     for m in modulos])
    turmas_s2.append(r)

# distribuição por módulo
modulos_s2 = []
for m in modulos:
    mid = m["moduleId"]
    modulos_s2.append({
        "posicao": MOD_POS[mid], "modulo": MOD_NOME[mid],
        "estudantes_neste_modulo": sum(1 for e in todos if e["modulo_atual"] == MOD_POS[mid]),
        "concluiram": sum(1 for e in todos if mid in e["concluiu_mod"]),
        "nota_media": media([e["nota_mod"].get(mid) for e in todos], 1),
    })

eng_todos = [e for e in todos if e["engajado"]]
espontaneo_s2 = {
    "geral": pct(sum(1 for e in eng_todos if e["espontaneo"]), len(eng_todos)),
    "janela": JANELA_ESPONTANEA,
    "base": "estudantes engajados (progresso > 0)",
}

# referência: premiação de escolas do 2º semestre (sync de 30/11/2026, antes do bloqueio)
premiacao_s2 = []
try:
    wb = openpyxl.load_workbook(ESCOLAS_PREMIACAO_XLSX, read_only=True, data_only=True)
    for row in wb["Ranking das Escolas"].iter_rows(min_row=9, max_row=14, values_only=True):
        vals = [v for v in row if v not in (None, "")]
        if vals:
            premiacao_s2.append(str(vals[0]) if not isinstance(vals[0], (int, float)) else str(vals[1]))
except Exception as exc:  # planilha é só referência
    print("  aviso: premiação 2S não lida:", exc)

# ============================================================================= 3. Formulários
LIK_COMUNS = ["planeja", "futuro", "controla", "compara", "guarda", "orcamento", "poupar"]
ITF_ITENS = ["planeja", "futuro", "controla", "compara", "guarda"]  # só itens de frequência (Nunca…Sempre), conforme CLAUDE.md

# --- 2º semestre: enquetes da Ludos (curso 41) -------------------------------------------
MAP_INI = {
    "Você planeja como vai gastar o seu dinheiro?": "planeja",
    "Você costuma pensar no futuro antes de gastar seu dinheiro?": "futuro",
    "Você controla ou registra seus gastos?": "controla",
    "Você compara preços antes de comprar?": "compara",
    "Você guarda dinheiro quando possível?": "guarda",
    "Você sabe como organizar um orçamento pessoal?": "orcamento",
    "Você entende a importância de poupar dinheiro?": "poupar",
    "Em média, quanto você consegue guardar por mês?": "quanto_guarda",
    "Você possui conta bancária ou conta digital?": "conta",
}
MAP_FIN = {
    "Você planeja como vai gastar seu dinheiro?": "planeja",
    "Você pensa no futuro antes de gastar dinheiro?": "futuro",
    "Você controla ou registra seus gastos?": "controla",
    "Você compara preços antes de comprar?": "compara",
    "Você guarda dinheiro quando possível?": "guarda",
    "Você sabe como organizar um orçamento pessoal?": "orcamento",
    "Você entende a importância de poupar dinheiro?": "poupar",
    "Você tem objetivos financeiros definidos?": "objetivos",
    "Após o programa, quanto você consegue guardar por mês?": "quanto_guarda",
    "Após o programa, você passou a planejar melhor seus gastos?": "passou_planejar",
    "Você passou a controlar ou registrar seus gastos?": "passou_controlar",
    "Você passou a guardar dinheiro?": "passou_guardar",
    "Você passou a pensar mais antes de comprar?": "passou_pensar",
    "Você conversou sobre dinheiro com sua família após o programa?": "familia",
    "Você compartilhou o que aprendeu com outras pessoas?": "compartilhou",
    "Você se sente mais preparado(a) para lidar com dinheiro?": "preparado",
    "O programa mudou sua forma de pensar sobre consumo?": "mudou_consumo",
    "Você pretende continuar aplicando o que aprendeu?": "continuar",
    "Após o programa, você sente que consegue usar melhor o dinheiro que recebe?": "usa_melhor",
}

wb = openpyxl.load_workbook(ENQUETES_XLSX, read_only=True, data_only=True)
it = wb.worksheets[0].iter_rows(values_only=True)
hdr = next(it)
ix = {h: i for i, h in enumerate(hdr)}
ultima_rodada = {}          # (form, player) -> id_rodada mais recente
linhas = []
multiplicadora = set()
for r in it:
    if str(r[ix["id_curso"]]) != CURSO or r[ix["id_player"]] not in estudantes:
        continue
    titulo, pid = str(r[ix["titulo"]]).strip(), r[ix["id_player"]]
    if str(r[ix["modulo"]]).strip() == "Atividade Multiplicadora":
        multiplicadora.add(pid)
    form = "pre" if titulo.startswith("Formulário Inicial") else "pos" if titulo.startswith("Formulário Final") else None
    if not form:
        continue
    rod = r[ix["id_rodada"]] or 0
    ultima_rodada[(form, pid)] = max(ultima_rodada.get((form, pid), 0), rod)
    linhas.append((form, pid, rod, str(r[ix["pergunta"]]).strip(), r[ix["alternativa"]] or r[ix["resposta"]]))

resp_s2 = {"pre": defaultdict(dict), "pos": defaultdict(dict)}
for form, pid, rod, perg, val in linhas:
    if rod != ultima_rodada[(form, pid)]:
        continue
    chave = (MAP_INI if form == "pre" else MAP_FIN).get(perg)
    if chave:
        resp_s2[form][pid][chave] = str(val).strip().rstrip(".") if val is not None else None


# --- 1º semestre: planilhas (T0 e Final em base única, digital + impresso) ---------------
MAP_S1 = {
    "Eu planejo como vou gastar meu dinheiro": "planeja",
    "Eu penso no futuro antes de gastar dinheiro": "futuro",
    "Eu controlo ou registro meus gastos": "controla",
    "Eu comparo preços antes de comprar": "compara",
    "Eu guardo dinheiro quando possível": "guarda",
    "Eu sei como organizar um orçamento pessoal": "orcamento",
    "Eu entendo a importância de poupar dinheiro": "poupar",
    "Eu tenho objetivos financeiros definidos": "objetivos",
    "Em média, quanto você consegue guardar por mês?": "quanto_guarda",
    "Após o programa, quanto você consegue guardar por mês?": "quanto_guarda",
    "Você possui conta bancária ou conta digital?": "conta",
    "Após o programa, você passou a planejar melhor seus gastos?": "passou_planejar",
    "Você passou a controlar ou registrar seus gastos?": "passou_controlar",
    "Você passou a guardar dinheiro?": "passou_guardar",
    "Você passou a pensar mais antes de comprar?": "passou_pensar",
    "Você conversou sobre dinheiro com sua família após o programa?": "familia",
    "Você compartilhou o que aprendeu com outras pessoas?": "compartilhou",
    "Me sinto mais preparado(a) para lidar com dinheiro": "preparado",
    "O programa mudou minha forma de pensar sobre consumo": "mudou_consumo",
    "Pretendo continuar aplicando o que aprendi": "continuar",
    "Você percebeu mudança na forma como usa seu dinheiro?": "percebeu_mudanca",
}


def ler_planilha(path):
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    rows = ws.iter_rows(values_only=True)
    cab = [str(h or "").strip() for h in next(rows)]
    out = []
    for r in rows:
        if not any(r):
            continue
        d = {}
        for h, v in zip(cab, r):
            k = MAP_S1.get(h)
            if k:
                d[k] = None if v is None else str(v).strip().rstrip(".")
        out.append(d)
    return out


resp_s1 = {"pre": ler_planilha(S1_T0_XLSX), "pos": ler_planilha(S1_FINAL_XLSX)}


# --- cálculo dos indicadores de formulário ------------------------------------------------
def pct_resp(lista, chave, cond):
    vals = [d.get(chave) for d in lista if d.get(chave) not in (None, "", "None")]
    return {"pct": pct(sum(1 for v in vals if cond(v)), len(vals)), "n": len(vals)}


def media_lik(lista, chaves):
    por_resp = []
    for d in lista:
        vs = [likert(d.get(k)) for k in chaves]
        vs = [v for v in vs if v is not None]
        if vs:
            por_resp.append(statistics.mean(vs))
    return {"media": media(por_resp), "n": len(por_resp)}


def itf(lista):
    m = media_lik(lista, ITF_ITENS)
    return {"valor": round((m["media"] - 1) / 4 * 100, 1) if m["media"] is not None else None, "n": m["n"]}


def guarda_algo(v):
    return not str(v).lower().startswith("não guardo")


def alto(v):
    return (likert(v) or 0) >= 4


def sim(v):
    return str(v).lower().startswith("sim")


def pre_pos(pre, pos, fn):
    a, b = fn(pre), fn(pos)
    va = a.get("pct", a.get("media", a.get("valor")))
    vb = b.get("pct", b.get("media", b.get("valor")))
    return {"pre": va, "pos": vb, "n_pre": a["n"], "n_pos": b["n"],
            "variacao": round(vb - va, 2) if va is not None and vb is not None else None}


def indicadores_form(R):
    pre, pos = R["pre"], R["pos"]
    pre_l = list(pre.values()) if isinstance(pre, dict) else pre
    pos_l = list(pos.values()) if isinstance(pos, dict) else pos
    out = {
        "n_pre": len(pre_l), "n_pos": len(pos_l),
        "itf": pre_pos(pre_l, pos_l, itf),
        "conscientizacao": pre_pos(pre_l, pos_l, lambda L: media_lik(L, ["orcamento", "poupar"])),
        "conhecimento_aprox": pre_pos(pre_l, pos_l, lambda L: {
            "valor": (lambda m: round((m - 1) / 4 * 100, 1) if m is not None else None)(media_lik(L, ["orcamento", "poupar"])["media"]),
            "n": media_lik(L, ["orcamento", "poupar"])["n"]}),
        "controla": pre_pos(pre_l, pos_l, lambda L: pct_resp(L, "controla", alto)),
        "compara": pre_pos(pre_l, pos_l, lambda L: pct_resp(L, "compara", alto)),
        "guarda_algum_valor": pre_pos(pre_l, pos_l, lambda L: pct_resp(L, "quanto_guarda", guarda_algo)),
        "conta_bancaria_pre": pct_resp(pre_l, "conta", sim),
        "radar_pre": {k: media_lik(pre_l, [k])["media"] for k in LIK_COMUNS},
        "radar_pos": {k: media_lik(pos_l, [k])["media"] for k in LIK_COMUNS},
        "faixas_guarda_pos": dict(Counter(d.get("quanto_guarda") for d in pos_l if d.get("quanto_guarda") not in (None, "None"))),
    }
    for k in ["passou_planejar", "passou_controlar", "passou_guardar", "passou_pensar", "familia", "compartilhou"]:
        out[k] = pct_resp(pos_l, k, sim)
    for k in ["preparado", "mudou_consumo", "continuar"]:
        out[k] = media_lik(pos_l, [k])
    if any("usa_melhor" in d for d in pos_l):
        out["usa_melhor"] = dict(Counter(d.get("usa_melhor") for d in pos_l if d.get("usa_melhor")))
    if any("percebeu_mudanca" in d for d in pos_l):
        out["percebeu_mudanca"] = dict(Counter(d.get("percebeu_mudanca") for d in pos_l if d.get("percebeu_mudanca") not in (None, "None")))
    # Versão pareada (só 2S: o mesmo estudante, pelo playerId, nos dois formulários)
    if isinstance(pre, dict):
        ids = sorted(set(pre) & set(pos))
        a, b = [pre[i] for i in ids], [pos[i] for i in ids]
        out["itf_pareado"] = pre_pos(a, b, itf)
        out["pareado"] = {
            "n": len(ids),
            "itf": out["itf_pareado"],
            "conscientizacao": pre_pos(a, b, lambda L: media_lik(L, ["orcamento", "poupar"])),
            "controla": pre_pos(a, b, lambda L: pct_resp(L, "controla", alto)),
            "compara": pre_pos(a, b, lambda L: pct_resp(L, "compara", alto)),
            "guarda_algum_valor": pre_pos(a, b, lambda L: pct_resp(L, "quanto_guarda", guarda_algo)),
        }
    return out


form_s2 = indicadores_form(resp_s2)
# quantos dos que responderam o formulário final concluíram a trilha (o "depois" fala de quem terminou)
form_s2["pos_concluintes"] = sum(1 for p in resp_s2["pos"] if estudantes[p]["concluinte"])
form_s1 = indicadores_form(resp_s1)

# ITF do 1º semestre: usa o número publicado no relatório do semestre (média das 3 dimensões, 1 a 5)
_itf1 = S1_PUBLICADO_FORM["itf_3_dimensoes_1a5"]
_pre1, _pos1 = round((_itf1["T0"] - 1) / 4 * 100, 1), round((_itf1["T1"] - 1) / 4 * 100, 1)
form_s1["itf"] = {"pre": _pre1, "pos": _pos1, "n_pre": _itf1["n_T0"], "n_pos": _itf1["n_T1"],
                  "variacao": round(_pos1 - _pre1, 1), "fonte": "relatório publicado do 1º semestre"}

# notas da plataforma nos módulos ligados a 1.1 e 2.1 (o indicador fica pendente até o teste de conhecimento)
MODS_BASICOS = ["Dinheiro, e agora?", "Grana com propósito: decisões inteligentes", "Grana na mão: controle e organização"]
MODS_INVEST = ["Dinheiro que cresce"]


def pct_nota_70(nomes):
    ids = [mid for mid, n in MOD_NOME.items() if n in nomes]
    base = [e for e in todos if any(m in e["nota_mod"] for m in ids)]
    notas = [statistics.mean([e["nota_mod"][m] for m in ids if m in e["nota_mod"]]) for e in base]
    return {"valor": pct(sum(1 for n in notas if n >= 70), len(base)), "n": len(base), "modulos": nomes,
            "nota_media": media(notas, 1)}


# ============================================================================= 4. 1º semestre (validado / publicado)
# Totais validados pela equipe. Detalhe por escola/turma, coordenadas e formulários publicados vêm do
# dashboard publicado (saldoassociacaohubbrasilia-cpu.github.io/saldo/), porque os estudantes do
# 1º semestre não existem mais na API Ludos (consulta de 04/12/2026: 0 estudantes do 1º semestre).
FONTE_PUB = "Dashboard publicado do 1º semestre (saldoassociacaohubbrasilia-cpu.github.io/saldo/)"
S1_ESCOLAS = [  # (escola, ativação %, inscritos, lat, lng)
    ("CED 104 Recanto das Emas", 88.9, 189, -15.9006715, -48.0715538),
    ("CEMI Taguatinga", 70.6, 102, -15.8043094, -48.1002538),
    ("CED 01 Itapoã", 64.4, 270, -15.7505399, -47.7614468),
    ("CED Jardins Mangueiral", 49.1, 116, -15.8903233, -47.811984),
    ("CED Incra 08", 35.5, 76, -15.7435291, -48.1701137),
    ("CED Pompílio Marques de Souza", 6.2, 48, -15.5990458, -47.6829676),
    ("CEMAB", 2.1, 144, -15.8363812, -48.0539054),
    ("CEM 03 Ceilândia", 0.0, 151, -15.8264226, -48.0964692),
]
S1_TURMAS = list(zip(
    ['CED 104 Recanto - C', 'CED 104 Recanto - B', 'CED 104 Recanto - A', 'CED 104 Recanto - H', 'CED 104 Recanto - G', 'ITAPOÃ - C', 'ITAPOÃ - D', 'Incra 08 - A', 'ITAPOÃ - E', 'CEMI Tag. - A', 'ITAPOÃ - A', 'CED 104 Recanto - I', 'ITAPOÃ - B', 'CEMI Tag. - C', 'CEMI Tag. - E', 'ITAPOÃ - G', 'Jardins Mang. - D', 'ITAPOÃ - F', 'Jardins Mang. - C', 'Jardins Mang. - B', 'Pompílio M.S. - A', 'Cemab - B', 'Pompílio M.S. - C', 'Incra 08 - B', 'Cemab - A', 'Incra 08 - Av', 'ITAPOÃ - K', 'CEM 03 Ceil. - C', 'CEM 03 Ceil. - D', 'CEM 03 Ceil. - E', 'CEM 03 Ceil. - F', 'Cemab - H', 'Cemab - I'],
    [96.9, 93.9, 90.3, 90.3, 87.5, 79.5, 79.4, 78.8, 78.1, 77.8, 75.0, 73.3, 71.1, 66.7, 66.7, 66.7, 64.9, 54.5, 50.0, 32.4, 8.0, 5.6, 4.3, 3.8, 2.9, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0],
))
S1_PODIO_PREMIACAO = ["CED 104 Recanto das Emas", "CED 01 Itapoã", "CED Jardins Mangueiral"]  # Mapa das Conquistas
# Números do 1º semestre já publicados (dashboard publicado e relatório da cerimônia de encerramento)
S1_PUBLICADO_EXTRA = {
    "fonte": "Dashboard publicado do 1º semestre e relatório da cerimônia de encerramento do 1º semestre",
    "regionais": 7,
    "nota_media": 90,
    "tempo_medio_conclusao_dias": 40.34,
    "concluintes_por_escola": {"CED 104 Recanto das Emas": 109, "CED 01 Itapoã": 58, "CED Jardins Mangueiral": 1,
                               "CEMI Taguatinga": 0, "CED Incra 08": 0, "CEMAB": 0,
                               "CED Pompílio Marques de Souza": 0, "CEM 03 Ceilândia": 0},
    "itf_dimensoes": {"n_pre": 142, "n_pos": 137, "escala": "1 a 5", "itens": [
        {"dimensao": "Conhecimento", "pre": 3.88, "pos": 4.09},
        {"dimensao": "Comportamento", "pre": 3.67, "pos": 3.87},
        {"dimensao": "Planejamento", "pre": 3.57, "pos": 3.73}]},
    "pe_de_meia_conhecem": {"n": 128, "itens": [
        {"rotulo": "Guardar o dinheiro", "pct": 39.1}, {"rotulo": "Ainda não sei", "pct": 30.5},
        {"rotulo": "Gastar no dia a dia", "pct": 12.5}, {"rotulo": "Ajudar a família", "pct": 9.4},
        {"rotulo": "Investir em estudos", "pct": 8.6}]},
}
S1_PUBLICADO_FORM = {
    "itf_3_dimensoes_1a5": {"T0": 3.71, "T1": 3.90, "n_T0": 142, "n_T1": 137},
    "dimensoes": {"Conhecimento": [3.88, 4.09], "Comportamento": [3.67, 3.87], "Planejamento": [3.57, 3.73]},
}

CICLOS = {
    "piloto": {"nome": "Piloto", "meta": 100, "inscritos": 333, "engajados": 88, "concluintes": 29,
               "escolas": 2, "turmas": None, "professores": None, "nota_media": None,
               "fonte": "números validados pela equipe (fixos)"},
    "s1": {"nome": "1º Semestre 2026", "meta": 500, "inscritos": 1096, "engajados": 504, "concluintes": 168,
           "escolas": 8, "turmas": 33, "professores": None, "nota_media": None,
           "fonte": "números validados pela equipe (fixos)"},
    "s2": {"nome": "2º Semestre 2026", "meta": 500, "inscritos": tot_s2["inscritos"], "engajados": tot_s2["engajados"],
           "concluintes": tot_s2["concluintes"], "escolas": len(por_escola), "turmas": len(por_turma),
           "professores": len(por_prof), "nota_media": tot_s2["nota_media"],
           "fonte": f"API Ludos Pro (extração de {DATA_EXTRACAO:%d/%m/%Y})"},
}
for c in CICLOS.values():
    c["ativacao"] = pct(c["engajados"], c["inscritos"])
    c["retencao"] = pct(c["concluintes"], c["engajados"])
    c["concluintes_sobre_inscritos"] = pct(c["concluintes"], c["inscritos"])
    c["atingimento_meta"] = pct(c["inscritos"], c["meta"]) if c["meta"] else None
CICLOS["piloto"]["motivo_nota"] = "nota da plataforma não registrada para o Piloto"
CICLOS["s1"]["motivo_nota"] = "estudantes do 1º semestre não estão mais na API; nota não consta nos números validados"
CICLOS["s1"]["motivo_professores"] = CICLOS["piloto"]["motivo_professores"] = "contagem de professores não consta nos números validados"
CICLOS["s2"]["fonte_meta"] = "meta de 500 inscritos informada pela equipe em 09/12/2026"
CICLOS["s2"]["regionais"] = 6
CICLOS["s2"]["fonte_regionais"] = "6 regionais de ensino, informado pela equipe em 09/12/2026"

esc_s1 = {e[0] for e in S1_ESCOLAS}
esc_s2 = set(por_escola)
normal = lambda s: s.lower().replace("cemab", "cemab").replace("ced incra 08", "incra 08").strip()
acumulado = {
    "escolas_distintas_1s_2s": len({normal(x) for x in esc_s1} | {normal(x) for x in esc_s2}),
    "escolas_por_ciclo": {"piloto": 2, "s1": len(esc_s1), "s2": len(esc_s2)},
    "turmas_soma": sum(c["turmas"] or 0 for c in CICLOS.values()),
    "turmas_obs": "Piloto sem contagem de turmas registrada",
    "professores_s2": len(por_prof),
    "professores_obs": "Piloto e 1º semestre sem contagem validada",
    "estudantes_mobilizados": sum(c["inscritos"] for c in CICLOS.values()),
    "estudantes_obs": "soma de inscrições nos 3 ciclos",
}

# ============================================================================= 5. Matriz de indicadores
APROX = "Indicador aproximado: o teste de conhecimento (C1–C8) ainda não foi aplicado nos formulários."


MOTIVO_TESTE = "O teste de conhecimento (C1 a C8) ainda não foi aplicado. A nota dos módulos da plataforma, na aba 2º Semestre, não substitui o teste."


def sem_valor(d):
    """Guarda a nota média dos módulos, sem o % de estudantes com nota ≥ 70 (não é o teste de conhecimento)."""
    return {k: v for k, v in d.items() if k != "valor"}


def ind(nome, s1=None, s2=None, status="medido", aproximado=False, motivo=None, unidade="%", tipo="pre_pos", nota=None):
    return {"nome": nome, "s1": s1, "s2": s2, "status": status, "aproximado": aproximado,
            "motivo": motivo, "unidade": unidade, "tipo": tipo, "nota": nota}


matriz = {
    "R1": {"titulo": "Aumento na conscientização sobre poupança, planejamento financeiro e finanças pessoais básicas",
           "ods": "4.4", "nivel": "estrategico", "aba": "impacto", "indicadores": {
        "1.1": ind("% de estudantes com nível adequado de conhecimento", None, sem_valor(pct_nota_70(MODS_BASICOS)), "pendente",
                   motivo=MOTIVO_TESTE, tipo="pos"),
        # 1.2: a autoavaliação em orçamento e poupar já é o 1.3; sem teste de conhecimento, o 1.2 fica pendente
        "1.2": ind("Variação na nota média de conhecimento financeiro", status="pendente",
                   motivo="O teste de conhecimento (C1 a C8) ainda não foi aplicado.", unidade="pts"),
        "1.3": ind("Nível de conscientização autodeclarada sobre poupar e planejar", form_s1["conscientizacao"],
                   form_s2["conscientizacao"], unidade="1–5"),
    }},
    "R2": {"titulo": "Maior interesse e compreensão sobre temas como juros compostos e diversificação de risco",
           "ods": "4.4", "nivel": "estrategico", "aba": "impacto", "indicadores": {
        "2.1": ind("% de acerto em juros compostos, inflação, risco x retorno e diversificação", None, sem_valor(pct_nota_70(MODS_INVEST)),
                   "pendente", motivo=MOTIVO_TESTE, tipo="pos"),
        "2.2": ind("Nível de interesse declarado por temas financeiros", status="pendente",
                   motivo="Pergunta A7 ainda não aplicada (entra no T1 v3)."),
        "2.3": ind("Engajamento espontâneo na plataforma", None, espontaneo_s2, "medido",
                   motivo="1º semestre: jogadas não disponíveis na API.", tipo="por_escola",
                   nota="% de engajados com jogadas fora do horário de aula: " + JANELA_ESPONTANEA),
    }},
    "R3": {"titulo": "Melhoria nos comportamentos financeiros, com maior controle de gastos e consumo consciente",
           "ods": "12.8", "nivel": "estrategico", "aba": "impacto", "indicadores": {
        "3.1": ind("% de estudantes que registram/controlam os próprios gastos", form_s1["controla"], form_s2["controla"],
                   nota="% que respondeu 'frequentemente' ou 'sempre'"),
        "3.2": ind("% de estudantes que planejam antes de comprar", form_s1["compara"], form_s2["compara"],
                   nota="% que compara preços 'frequentemente' ou 'sempre'"),
        "3.3": ind("Índice de comportamento financeiro (ITF, 0 a 100)", form_s1["itf"], form_s2["itf"], unidade="0–100",
                   nota="1º semestre: ITF publicado no relatório do semestre (média das dimensões conhecimento, comportamento e planejamento, de 1 a 5, convertida em %). 2º semestre: (média dos 5 itens de frequência comuns − 1) ÷ 4 × 100: planeja, pensa no futuro, controla, compara preços, guarda"),
    }},
    "R4": {"titulo": "Aplicação dos conceitos na vida diária e uso de ferramentas financeiras próprias",
           "ods": "8.1", "nivel": "estrategico", "aba": "impacto", "indicadores": {
        "4.1": ind("% de estudantes que passaram a poupar regularmente", form_s1["guarda_algum_valor"], form_s2["guarda_algum_valor"],
                   nota="% que guarda algum valor por mês"),
        "4.2": ind("% de estudantes que usam ferramentas financeiras próprias", form_s1["conta_bancaria_pre"], form_s2["conta_bancaria_pre"],
                   "parcial", motivo="Só há a linha de base (conta bancária ou digital); o pós entra no T1 v3.", tipo="pre"),
        "4.3": ind("% de estudantes que fizeram um orçamento pessoal ou familiar", status="pendente",
                   motivo="Pergunta A6 ainda não aplicada (entra no T1 v3)."),
    }},
    "R5": {"titulo": "Redução do abandono e da evasão escolar", "ods": "4.1", "nivel": "estrategico", "aba": "mobilizacao",
           "indicadores": {
        "5.1": ind("Taxa de abandono escolar das turmas participantes", status="pendente", motivo="Aguardando dados da SEEDF/Censo Escolar."),
        "5.2": ind("Frequência escolar média dos participantes", status="pendente", motivo="Aguardando dados das escolas/SEEDF."),
        "5.3": ind("% de estudantes que relatam mais motivação para continuar estudando", status="pendente",
                   motivo="Pergunta S7 ainda não aplicada (entra no T1 v3)."),
    }},
    "R6": {"titulo": "Jovens beneficiários agindo como multiplicadores", "ods": "4.7", "nivel": "estrategico", "aba": "impacto",
           "indicadores": {
        "6.1": ind("% de estudantes que compartilham o que aprenderam com família e amigos",
                   {"compartilhou": form_s1["compartilhou"], "familia": form_s1["familia"]},
                   {"compartilhou": form_s2["compartilhou"], "familia": form_s2["familia"]}, tipo="pos"),
        "6.2": ind("Nº de jovens capacitados como multiplicadores", None,
                   {"valor": len(multiplicadora), "meta": None}, "parcial", unidade="nº", tipo="contagem",
                   motivo="Meta não definida. Contagem = estudantes que registraram a Atividade Multiplicadora na plataforma."),
        "6.3": ind("Nº de ações de multiplicação e pessoas alcançadas indiretamente", None,
                   {"registros": len(multiplicadora), "pessoas_alcancadas": None}, "parcial", unidade="nº", tipo="contagem",
                   motivo="Pessoas alcançadas não são registradas em número (resposta aberta). Ações = registros individuais; atividades em grupo podem se repetir."),
    }},
    "R7": {"titulo": "Adultos financeiramente responsáveis", "ods": "1.4 / 8.10", "nivel": "impacto", "aba": "impacto",
           "proximo_marco": "Pesquisa anual com egressos, 1 a 2 anos após o programa (escala de bem-estar financeiro CFPB/BCB).",
           "indicadores": {
        "7.1": ind("Índice de bem-estar financeiro dos egressos", status="proximo_marco", motivo="Medição anual com egressos."),
        "7.2": ind("% de egressos com reserva financeira e sem dívidas em atraso", status="proximo_marco", motivo="Medição anual com egressos."),
    }},
    "R8": {"titulo": "Redução do endividamento familiar", "ods": "1.4 / 10.2", "nivel": "impacto", "aba": "impacto",
           "proximo_marco": "Follow-up (T2) de 3 a 6 meses após o fim do semestre, aplicado em sala às 1ª e 2ª séries.",
           "indicadores": {
        "8.1": ind("% de famílias que mudaram hábitos financeiros a partir do estudante", status="proximo_marco", motivo="Follow-up (T2) ainda não aplicado."),
        "8.2": ind("Percepção de redução de dívidas em atraso na família", status="proximo_marco", motivo="Follow-up (T2) ainda não aplicado."),
    }},
    "R9": {"titulo": "Saldo+ como modelo para políticas públicas", "ods": "17.17", "nivel": "impacto", "aba": "impacto",
           "proximo_marco": "Levantamento anual em registros da equipe, parceiros e documentos públicos.",
           "indicadores": {
        "9.1": ind("Nº de redes/regiões que adotam ou replicam o modelo", status="proximo_marco", motivo="Medição anual."),
        "9.2": ind("Nº de citações ou incorporações em políticas públicas e currículo", status="proximo_marco", motivo="Medição anual."),
        "9.3": ind("Nº de novos parceiros e recursos captados para expansão", status="proximo_marco", motivo="Medição anual."),
    }},
}
# Textos oficiais da Matriz de Indicadores (resultado, indicador e como medir), conforme enviados pela equipe.
MATRIZ_OFICIAL = {
    "R1": "Aumento na conscientização sobre poupança, planejamento financeiro e conceitos básicos de finanças pessoais entre os jovens participantes.",
    "R2": "Maior interesse e compreensão sobre temas financeiros como juros compostos e diversificação de risco.",
    "R3": "Melhoria nos comportamentos financeiros, com maior controle de gastos e atitudes mais conscientes em relação ao consumo.",
    "R4": "Aplicação dos conceitos aprendidos na vida diária e uso de ferramentas financeiras próprias (conta poupança, investimentos, controle de gastos e consumo consciente).",
    "R5": "Redução do abandono e evasão escolar.",
    "R6": "Jovens beneficiários do programa agindo como multiplicadores.",
    "R7": "Formação de adultos financeiramente responsáveis, capazes de gerir suas finanças de maneira eficiente e de contribuir para a estabilidade econômica local.",
    "R8": "Redução do endividamento familiar e criação de um ambiente econômico mais estável nas comunidades.",
    "R9": "Programa modelo para políticas públicas em outras regiões ou países, influenciando a criação de iniciativas semelhantes voltadas para a educação financeira.",
}
INDICADOR_OFICIAL = {
    "1.1": ("% de estudantes com nível adequado de conhecimento em finanças pessoais básicas",
            "% de estudantes que acertam pelo menos 70% das questões sobre poupança, orçamento e planejamento financeiro, comparando pré e pós."),
    "1.2": ("Variação na nota média de conhecimento financeiro",
            "Diferença entre a nota média do teste de conhecimento no início e no fim do semestre."),
    "1.3": ("Nível de conscientização autodeclarada sobre a importância de poupar e planejar",
            "Grau de concordância (escala de 1 a 5) com afirmações como \"sei a importância de guardar dinheiro\" e \"consigo planejar meus gastos do mês\"."),
    "2.1": ("% de acerto em questões sobre juros compostos, inflação e diversificação de risco",
            "% de estudantes que acertam as questões de conceitos intermediários (juros compostos, inflação, risco x retorno, diversificação), comparando pré e pós."),
    "2.2": ("Nível de interesse declarado por temas financeiros",
            "% de estudantes que declaram interesse em continuar aprendendo sobre finanças e investimentos (escala de 1 a 5)."),
    "2.3": ("Engajamento espontâneo na plataforma",
            "% de estudantes que fazem atividades opcionais/desafios extras ou acessam a plataforma além do que foi pedido em sala."),
    "3.1": ("% de estudantes que registram/controlam os próprios gastos",
            "% de estudantes que declaram anotar ou acompanhar o que gastam (caderno, planilha ou app), comparando pré e pós."),
    "3.2": ("% de estudantes que planejam antes de comprar",
            "% de estudantes que declaram pesquisar preço, comparar opções ou esperar antes de uma compra não planejada (redução de compra por impulso)."),
    "3.3": ("Índice de comportamento financeiro",
            "Índice composto (0 a 100) com perguntas de comportamento baseadas na metodologia da OCDE/INFE de letramento financeiro (controle de gastos, poupança, consumo consciente)."),
    "4.1": ("% de estudantes que passaram a poupar regularmente",
            "% de estudantes que declaram guardar algum valor todo mês (independente do valor)"),
    "4.2": ("% de estudantes que usam ferramentas financeiras próprias",
            "% de estudantes que possuem e usam conta poupança, conta digital, investimento ou app de controle financeiro."),
    "4.3": ("% de estudantes que fizeram um orçamento pessoal ou familiar",
            "% de estudantes que declaram ter montado um orçamento (pessoal ou com a família) depois do programa."),
    "5.1": ("Taxa de abandono escolar das turmas participantes",
            "% de estudantes participantes que abandonaram a escola no ano, comparada com a média da escola/rede (SEEDF). Indicador de contribuição, não de atribuição direta."),
    "5.2": ("Frequência escolar média dos participantes",
            "Frequência média dos estudantes participantes ao longo do semestre, comparada com a média da escola."),
    "5.3": ("% de estudantes que relatam mais motivação para continuar estudando",
            "% de estudantes que concordam que o programa aumentou sua motivação com a escola e com o projeto de vida."),
    "6.1": ("% de estudantes que compartilham o que aprenderam com família e amigos",
            "% de estudantes que declaram ter conversado ou ensinado algum conteúdo do programa a familiares ou amigos."),
    "6.2": ("Nº de jovens capacitados como multiplicadores",
            "Quantidade de jovens que concluíram a trilha e atuam como multiplicadores (ex.: monitores, embaixadores, apresentadores em atividades)."),
    "6.3": ("Nº de ações de multiplicação e pessoas alcançadas indiretamente",
            "Quantidade de ações feitas pelos multiplicadores (rodas de conversa, apresentações, conteúdos) e estimativa de pessoas alcançadas."),
    "7.1": ("Índice de bem-estar financeiro dos egressos",
            "Pontuação na escala de bem-estar financeiro (metodologia CFPB, adaptada pelo Banco Central do Brasil) aplicada a egressos 1 a 2 anos após o programa."),
    "7.2": ("% de egressos com reserva financeira e sem dívidas em atraso",
            "% de egressos que declaram ter reserva para emergências e não ter contas em atraso."),
    "8.1": ("% de famílias que mudaram hábitos financeiros a partir do estudante",
            "% de estudantes que relatam que a família passou a organizar orçamento, poupar ou evitar dívidas depois das conversas sobre o programa."),
    "8.2": ("Percepção de redução de dívidas em atraso na família",
            "% de estudantes que relatam diminuição de dívidas em atraso ou do uso de crédito caro (cartão rotativo, cheque especial) na família. Usar dados de endividamento do DF (Serasa / PEIC-CNC) só como contexto."),
    "9.1": ("Nº de redes de ensino/regiões que adotam ou replicam o modelo Saldo+",
            "Quantidade de secretarias, redes ou regiões que implementam o programa ou uma adaptação dele."),
    "9.2": ("Nº de citações ou incorporações do programa em políticas públicas e currículo",
            "Menções do Saldo+ em documentos oficiais, itinerários formativos, normativas ou eventos de políticas públicas."),
    "9.3": ("Nº de novos parceiros e recursos captados para expansão",
            "Quantidade de parceiros (públicos e privados) e volume de recursos captados para escalar o programa."),
}
# Como o dado atual se relaciona com a definição oficial (mostrado no card quando a medida difere).
COMO_MEDIMOS = {
    "1.1": "Ainda sem teste de conhecimento: usamos a nota nos módulos de poupança, orçamento e planejamento da plataforma, só no fim.",
    "1.3": "Média (1 a 5) dos itens \"entendo a importância de poupar\" e \"sei organizar um orçamento\" dos formulários inicial e final.",
    "2.1": "Ainda sem teste de conhecimento: usamos a nota no módulo \"Dinheiro que cresce\" da plataforma, só no fim.",
    "2.3": "Estudantes engajados que jogaram fora do horário de aula (" + JANELA_ESPONTANEA + "), por escola.",
    "3.1": "% que controla ou registra os gastos \"frequentemente\" ou \"sempre\", pré e pós.",
    "3.2": "% que compara preços antes de comprar \"frequentemente\" ou \"sempre\", pré e pós.",
    "3.3": "ITF: (média dos 5 itens de frequência comuns aos dois formulários − 1) ÷ 4 × 100. Inspirado na OCDE/INFE, ainda não é o índice completo.",
    "4.1": "% que declara guardar algum valor por mês, pré e pós.",
    "4.2": "Só há a linha de base: % com conta bancária ou digital no formulário inicial.",
    "6.1": "% que conversou sobre dinheiro com a família e % que compartilhou o que aprendeu (formulário final).",
    "6.2": "Estudantes que registraram a Atividade Multiplicadora na plataforma (meta ainda não definida).",
    "6.3": "Registros da Atividade Multiplicadora, com formato, tipo de ação e quem participou. Pessoas alcançadas não são contadas em número.",
}
for rk, r in matriz.items():
    r["resultado_oficial"] = MATRIZ_OFICIAL[rk]
    for ik, i in r["indicadores"].items():
        i["nome"], i["como_medir"] = INDICADOR_OFICIAL[ik]
        i["como_medimos"] = COMO_MEDIMOS.get(ik)

for r in matriz.values():
    st = [i["status"] for i in r["indicadores"].values()]
    r["status"] = ("proximo_marco" if r["nivel"] == "impacto" else
                   "medido" if all(s == "medido" for s in st) else
                   "pendente" if all(s == "pendente" for s in st) else "parcial")

# ============================================================================= 6. Mobilização
mobilizacao = {
    "fonte": FONTE_PUB + " — aba Visitas e Limitações",
    "escolas_visitadas": 8, "com_limitacoes": 6, "alto_engajamento": 2,
    "limitacoes": [
        {"categoria": "Gestão descontínua", "escolas": 3,
         "legenda": "Professor(a) ou coordenação saiu, mudou de função ou entrou em licença no meio do processo."},
        {"categoria": "Infraestrutura", "escolas": 2,
         "legenda": "Internet instável ou poucos computadores impedem o acesso regular à plataforma."},
        {"categoria": "Rotina escolar", "escolas": 2,
         "legenda": "Dias letivos perdidos ou planejamento já fechado, sem espaço na rotina para a trilha."},
        {"categoria": "Metodologia sem plataforma", "escolas": 1,
         "legenda": "A escola aplicava o conteúdo em sala, mas duas turmas ainda não estavam cadastradas na plataforma."},
        {"categoria": "Sem nota", "escolas": 1,
         "legenda": "A trilha não compõe a nota oficial, o que reduz a prioridade para os estudantes."},
    ],
    "matriz_escola_limitacao": {
        "CED Pompílio Marques de Souza": ["Gestão descontínua"],
        "CEMAB": ["Gestão descontínua", "Rotina escolar"],
        "CEM 03 Ceilândia": ["Infraestrutura"],
        "CED Jardins Mangueiral": ["Infraestrutura", "Rotina escolar", "Sem nota"],
        "CED Incra 08": ["Metodologia sem plataforma"],
        "CED 01 Itapoã": [],
        "CED 104 Recanto das Emas": [],
        "CEMI Taguatinga": ["Gestão descontínua"],
    },
    # só totais: nada de nome, escola ou resposta individual de professor
    "feedback_professores": {
        "status": "medido", "fonte": "Formulário de avaliação dos educadores do 2º semestre (planilha de 14/12/2026)",
        "respostas": 7, "professores_com_turma": 8, "satisfacao_media": 4.4, "nota_10": 6, "nota_7": 1,
        "uso_trilha_completa": 5, "uso_talvez": 2,
        "dificuldades_empatadas": {"n": 4, "itens": ["problemas de login", "internet fraca", "falta de computador"]},
    },
}

# ============================================================================= 6b. Enquetes da Ludos (export do painel)
# Curso 41 = estudantes do 2º semestre (mesma regra acima); curso 45 = turma CVP (bloco próprio);
# curso 43 (Pocket) descartado. Equipe/teste ficam fora: no 41, quem não está na base de estudantes;
# no 45, login fora do padrão "cvp<data>.nome" (contas da equipe usam e-mail ou login pessoal).
import re  # noqa: E402

cvp_validos = {}
for p in players:
    if any(str(g["groupName"]).strip() == "CVP - 46" for g in p.get("groups") or []) \
            and re.match(r"^cvp\d", str(p.get("login") or "").lower()) and not is_conta_teste(p.get("login")):
        cvp_validos[p["playerId"]] = p

wb = openpyxl.load_workbook(ENQUETES_XLSX, read_only=True, data_only=True)
it = wb.worksheets[0].iter_rows(values_only=True)
hdr = next(it)
ix = {h: i for i, h in enumerate(hdr)}
enq = {"41": [], "45": []}
for r in it:
    c, pid = str(r[ix["id_curso"]]), r[ix["id_player"]]
    if (c == "41" and pid in estudantes) or (c == "45" and pid in cvp_validos):
        v = r[ix["alternativa"]] if r[ix["alternativa"]] not in (None, "") else r[ix["resposta"]]
        enq[c].append({
            "pid": pid, "mod_id": r[ix["id_modulo"]], "modulo": str(r[ix["modulo"]]).strip(),
            "enquete": str(r[ix["id_enquete"]]), "rodada": r[ix["id_rodada"]] or 0,
            "pergunta": str(r[ix["pergunta"]]).strip(), "valor": "" if v is None else str(v).strip(),
            "inicio": parse_dt(r[ix["inicio"]]),
        })


def respostas(lista, enquete=None, perg_ini=None, modulo=None):
    """Última rodada de cada estudante para a pergunta; devolve {pid: valor}."""
    out, rod = {}, {}
    for x in lista:
        if enquete and x["enquete"] != enquete:
            continue
        if modulo and x["modulo"] != modulo:
            continue
        if perg_ini and not x["pergunta"].lower().startswith(perg_ini.lower()):
            continue
        if x["rodada"] >= rod.get(x["pid"], -1):
            rod[x["pid"]] = x["rodada"]
            out[x["pid"]] = x["valor"]
    return out


def dist(valores, ordem=None):
    c = Counter(str(v).strip().rstrip(".") for v in valores if str(v).strip())
    n = sum(c.values())
    chaves = ordem or [k for k, _ in c.most_common()]
    return {"n": n, "itens": [{"rotulo": k, "n": c.get(k, 0), "pct": pct(c.get(k, 0), n)} for k in chaves]}


# --- texto livre: validade e categorias por palavra-chave ---------------------------------
CURTAS_OK = {"todos", "todas", "tudo", "nada", "nenhum", "nenhuma", "pix", "juros"}


def texto_valido(t):
    t = str(t or "").strip()
    if t.lower().strip(" .!") in CURTAS_OK:
        return True
    if len(t) < 6 or "claro!!" in t.lower() or "vou fazer uma pesquisa" in t.lower():
        return False
    letras = re.sub(r"[^a-zà-ú]", "", t.lower())
    return len(letras) >= 5 and len(set(letras)) >= 5


# Categorias genéricas: só valem quando nenhuma categoria específica bateu.
GENERICAS = [
    ("Todos os temas", ["todos", "todas", "tudo", "a maioria", "muitos"]),
    ("Nenhum / nada a acrescentar", ["nenhum", "nenhuma", "nada", "nem um", "ficou claro", "tudo claro", "entendi tudo", "bem explicado"]),
    ("Educação financeira em geral", ["educação financeira", "educacao financeira", "finança", "financa", "financeir", "dinheiro", "economia"]),
]


def categorizar(textos, cats, multi=True, genericas=True):
    """cats: [(rótulo, [palavras-chave])]. Conta respostas por categoria (várias por resposta se multi).
    Respostas sem conteúdo (teclado, cola de IA, vazias) ficam fora da base e são contadas à parte."""
    validos = [t.lower() for t in textos if texto_valido(t)]
    gen = GENERICAS if genericas else []
    cont = Counter()
    for t in validos:
        hits = [rot for rot, kws in cats if any(k in t for k in kws)]
        if not hits:
            hits = [rot for rot, kws in gen if any(k in t for k in kws)][:1] or ["Outros"]
        for h in (hits if multi else hits[:1]):
            cont[h] += 1
    ordem = [rot for rot, _ in cats] + [rot for rot, _ in gen] + ["Outros"]
    return {"n_validas": len(validos), "n_sem_conteudo": len(textos) - len(validos),
            "itens": [{"rotulo": r, "n": cont[r], "pct": pct(cont[r], len(validos))} for r in ordem if cont[r]]}


TEMAS_FIN = [
    ("Investimentos", ["invest", "renda fixa", "ações", "acoes", "tesouro", "cdb", "fundos", "juros"]),
    ("Golpes e segurança digital", ["golpe", "segurança", "seguranca", "phishing", "senha", "fraude"]),
    ("Poupar e reserva de emergência", ["guardar", "poupar", "econom", "reserva", "poupança", "poupanca"]),
    ("Organização e controle de gastos", ["organiz", "orçamento", "orcamento", "controle", "controlar", "anotar", "planilha", "gastos"]),
    ("Consumo consciente", ["impulso", "consumo", "necessidade", "desejo", "desnecess"]),
    ("Pix, bancos e dinheiro digital", ["pix", "banco", "digital", "cartão", "cartao", "crédito", "credito"]),
    ("Empreendedorismo e trabalho", ["empreend", "negócio", "negocio", "emprego", "trabalho", "currículo", "curriculo", "mercado"]),
    ("Criptomoedas", ["cripto", "bitcoin"]),
    ("Juros, taxas e impostos", ["juro", "taxa", "imposto"]),
    ("Comunicação e oratória", ["comunica", "oratória", "oratoria", "escuta", "falar em público"]),
    ("Economia verde e criativa", ["economia verde", "economia criativa", "sustent", "meio ambiente"]),
    ("Canvas de Vida e projeto de vida", ["canvas", "projeto de vida", "objetivo", "metas"]),
]
PASSO = [
    ("Guardar dinheiro / reserva", ["guardar", "poupar", "econom", "reserva", "juntar"]),
    ("Anotar e controlar gastos", ["anotar", "anotando", "controlar", "controle", "organiz", "planilha", "orçamento", "orcamento"]),
    ("Evitar compras por impulso", ["impulso", "desnecess", "inúte", "inute", "gastar menos", "consumir", "pensar antes"]),
    ("Segurança digital", ["senha", "golpe", "segurança", "seguranca", "autenticação"]),
    ("Investir", ["invest"]),
    ("Pensar antes de gastar / dar valor ao dinheiro", ["pensar", "penso", "consciên", "conscien", "valor", "necessidade", "preciso"]),
]
OBJETIVOS = [
    ("Faculdade, cursos e estudos", ["faculdade", "universidade", "curso", "estud", "formar", "enem", "graduação", "medicina", "direito"]),
    ("Carreira e emprego", ["emprego", "trabalhar", "carreira", "profiss", "concurso", "trabalho"]),
    ("Casa própria", ["casa", "apartamento", "imóvel", "imovel"]),
    ("Carro ou moto", ["carro", "moto"]),
    ("Ajudar a família", ["família", "familia", "mãe", "mae", "pais", "pai"]),
    ("Negócio próprio", ["empresa", "negócio", "negocio", "empreend", "loja"]),
    ("Viajar", ["viajar", "viagem", "conhecer o mundo"]),
    ("Independência financeira", ["independ", "estabilidade", "financeiramente"]),
]
TIPO_ACAO = [
    ("Roda de conversa", ["roda", "conversa", "debate", "diálogo", "dialogo"]),
    ("Palestra ou apresentação", ["palestra", "apresenta", "seminário", "seminario", "explica"]),
    ("Trabalho em grupo ou simulação", ["grupo", "equipe", "simula", "empresa", "dinâmica", "dinamica"]),
    ("Feira, gincana ou evento", ["feira", "gincana", "evento", "fórum", "forum"]),
    ("Atividade on-line / no computador", ["online", "on-line", "computador", "vídeo", "video", "plataforma"]),
    ("Não realizou", ["não participei", "nao participei", "não foi realizado", "não ocorreu", "nada", "não realizei"]),
]
QUEM = [
    ("Colegas de turma", ["colega", "turma", "classe", "amigos de sala"]),
    ("Família", ["famil", "mãe", "mae", "pai", "irm", "primo", "tia", "avó", "avo"]),
    ("Amigos, vizinhos e comunidade", ["amig", "vizinh", "comunidade"]),
    ("Outras turmas e escola", ["outras turmas", "outra turma", "escola", "professor", "comunidade escolar"]),
]
DURACAO = [
    ("Até 1 hora", ["min", "1 hora", "uma hora", "1h", "60"]),
    ("Algumas horas ou 1 dia", ["horas", "1 dia", "um dia", "aula"]),
    ("Vários dias", ["dias", "sextas"]),
    ("1 semana ou mais", ["semana", "mês", "mes"]),
]

E41 = enq["41"]
# a) perfil (Formulário Inicial, enquete 127)
P = lambda ini: respostas(E41, "127", ini).values()  # noqa: E731
perfil = {
    "n": len(respostas(E41, "127", "Qual a sua idade")),
    "idade": dist(P("Qual a sua idade"), ["14", "15", "16", "17", "18", "19", "20", "21 ou mais"]),
    "trabalha": dist(P("Você trabalha")),
    "conta_bancaria": dist(P("Você possui conta bancária")),
    "renda_propria": dist(P("Você possui renda própria")),
    "como_usa_dinheiro": dist(P("Quando você recebe dinheiro")),
    "quanto_guarda": dist(P("Em média, quanto você consegue guardar"),
                          ["Não guardo nada", "Até R$ 50", "De R$ 51 a R$ 100", "De R$ 101 a R$ 300", "Acima de R$ 300"]),
    "conhece_pe_de_meia": dist(P("Você conhece o programa Pé-de-Meia")),
    "intencao_pe_de_meia": dist(P("Caso você conheça o Programa Pé-de-Meia")),
}

# cruzamento: intenção de uso do Pé-de-Meia (Formulário Inicial) x avanço real na trilha (API)
_pdm = defaultdict(list)
for pid, v in respostas(E41, "127", "Caso você conheça o Programa Pé-de-Meia").items():
    if pid in estudantes and str(v).strip():
        _pdm[str(v).strip().rstrip(".")].append(estudantes[pid])
pdm_conclusao = {
    "base": "estudantes que responderam o Formulário Inicial; conclusão = progresso 100% na trilha (API)",
    "itens": sorted([{"rotulo": k, "n": len(L), "iniciaram": sum(1 for e in L if e["engajado"]),
                      "concluiram": sum(1 for e in L if e["concluinte"]),
                      "taxa_conclusao": pct(sum(1 for e in L if e["concluinte"]), len(L))} for k, L in _pdm.items()],
                    key=lambda x: -x["taxa_conclusao"]),
}

# b) pareado por item (Inicial 127 x Final 175), incluindo "quanto guarda"
ids_par = sorted(set(resp_s2["pre"]) & set(resp_s2["pos"]))
ROT = {"planeja": "Planeja os gastos", "futuro": "Pensa no futuro antes de gastar", "controla": "Controla/registra gastos",
       "compara": "Compara preços", "guarda": "Guarda dinheiro quando possível", "orcamento": "Sabe organizar um orçamento",
       "poupar": "Entende a importância de poupar"}
pareado_itens = []
for k in LIK_COMUNS:
    a = [likert(resp_s2["pre"][i].get(k)) for i in ids_par]
    b = [likert(resp_s2["pos"][i].get(k)) for i in ids_par]
    pares = [(x, y) for x, y in zip(a, b) if x is not None and y is not None]
    pareado_itens.append({
        "item": ROT[k], "chave": k, "itf": k in ITF_ITENS, "n": len(pares),
        "media_pre": media([x for x, _ in pares]), "media_pos": media([y for _, y in pares]),
        "pct_alto_pre": pct(sum(1 for x, _ in pares if x >= 4), len(pares)),
        "pct_alto_pos": pct(sum(1 for _, y in pares if y >= 4), len(pares)),
        "melhorou": pct(sum(1 for x, y in pares if y > x), len(pares)),
        "piorou": pct(sum(1 for x, y in pares if y < x), len(pares)),
    })
FAIXAS = ["Não guardo", "Até R$ 50", "De R$ 51 a R$ 100", "De R$ 101 a R$ 300", "Acima de R$ 300"]


def faixa(v):
    v = str(v or "")
    return "Não guardo" if v.lower().startswith("não guardo") else v if v in FAIXAS else None


guarda_par = {
    "pre": dist([faixa(resp_s2["pre"][i].get("quanto_guarda")) for i in ids_par if faixa(resp_s2["pre"][i].get("quanto_guarda"))], FAIXAS),
    "pos": dist([faixa(resp_s2["pos"][i].get("quanto_guarda")) for i in ids_par if faixa(resp_s2["pos"][i].get("quanto_guarda"))], FAIXAS),
}

# c) autodeclaração de mudança (só Final)
fin = list(resp_s2["pos"].values())
autodeclaracao = {
    "n": len(fin),
    "sim_nao": [{"item": rot, "pct_sim": pct_resp(fin, k, sim)["pct"], "n": pct_resp(fin, k, sim)["n"]} for k, rot in [
        ("passou_planejar", "Passou a planejar melhor os gastos"), ("passou_controlar", "Passou a controlar ou registrar gastos"),
        ("passou_guardar", "Passou a guardar dinheiro"), ("passou_pensar", "Passou a pensar mais antes de comprar")]],
    "concordancia": [{"item": rot, "media": media_lik(fin, [k])["media"], "pct_concorda": pct_resp(fin, k, alto)["pct"]} for k, rot in [
        ("preparado", "Sente-se mais preparado(a) para lidar com dinheiro"), ("mudou_consumo", "Mudou a forma de pensar sobre consumo"),
        ("continuar", "Pretende continuar aplicando o que aprendeu"), ("objetivos", "Tem objetivos financeiros definidos")]],
    "usa_melhor": dist([d.get("usa_melhor") for d in fin if d.get("usa_melhor")],
                       ["Sim, muito melhor", "Sim, um pouco melhor", "Não mudou", "Piorou"]),
    "descreve_mudanca": categorizar(respostas(E41, "175", "Você percebeu mudança").values(), PASSO),
}

# d) multiplicação (enquetes 46 e 163)
mult_ids = set(respostas(E41, "46").keys()) | set(respostas(E41, "163").keys())
multiplicacao = {
    "estudantes_com_registro": len(mult_ids),
    "por_escola": dict(Counter(estudantes[i]["escola"] for i in mult_ids)),
    "formato": dist(respostas(E41, "163", "Qual foi o formato").values(), ["On-line", "Presencial", "Híbrido"]),
    "tipo_acao": categorizar(respostas(E41, "163", "Qual foi o tipo de ação").values(), TIPO_ACAO, multi=False, genericas=False),
    "quem_participou": categorizar(respostas(E41, "163", "Quem participou").values(), QUEM, genericas=False),
    "duracao": categorizar(respostas(E41, "163", "Qual foi a duração").values(), DURACAO, multi=False, genericas=False),
    "temas": categorizar(respostas(E41, "46", "Qual foi o principal problema").values(), TEMAS_FIN, genericas=False),
    "conversou_familia_pct": form_s2["familia"]["pct"],
    "compartilhou_pct": form_s2["compartilhou"]["pct"],
}

# e) engajamento por módulo a partir das enquetes (ordem da trilha) + linha do tempo
eng_modulo = []
for m in modulos:
    nome = MOD_NOME[m["moduleId"]]
    linhas_m = [x for x in E41 if x["mod_id"] == m["moduleId"]]
    if not linhas_m:
        continue
    datas = sorted({x["pid"]: x["inicio"] for x in linhas_m if x["inicio"]}.values())
    q = (lambda f: datas[min(len(datas) - 1, int(f * len(datas)))].strftime("%d/%m") if datas else None)
    eng_modulo.append({"posicao": MOD_POS[m["moduleId"]], "modulo": nome, "estudantes": len({x["pid"] for x in linhas_m}),
                       "data_p25": q(0.25), "data_mediana": q(0.5), "data_p75": q(0.75)})
semanas = defaultdict(set)
for x in E41:
    if x["inicio"]:
        seg = (x["inicio"] - dt.timedelta(days=x["inicio"].weekday())).date()
        semanas[seg].add(x["pid"])
linha_tempo = [{"semana": s.strftime("%d/%m"), "estudantes_ativos": len(v)} for s, v in sorted(semanas.items())]
final_por_semana, acum = [], 0
fin_datas = Counter()
for pid in resp_s2["pos"]:
    ds = [x["inicio"] for x in E41 if x["pid"] == pid and x["enquete"] == "175" and x["inicio"]]
    if ds:
        d0 = min(ds)
        fin_datas[(d0 - dt.timedelta(days=d0.weekday())).date()] += 1
for s in sorted(semanas):
    acum += fin_datas.get(s, 0)
    final_por_semana.append(acum)
for lt, a in zip(linha_tempo, final_por_semana):
    lt["chegaram_ao_final_acum"] = a

# f) qualitativo
feedback_temas = categorizar([x["valor"] for x in E41 if x["pergunta"].startswith("Quais temas chamaram")], TEMAS_FIN)
quer_aprender = categorizar([x["valor"] for x in E41 if x["pergunta"].startswith("Relacionado ao tema de finanças")], TEMAS_FIN)
duvidas = categorizar([x["valor"] for x in E41 if x["pergunta"].startswith("O que você gostaria de saber melhor")], TEMAS_FIN)
rodas_aprendizado = categorizar([x["valor"] for x in E41 if x["pergunta"].startswith("Qual foi a principal descoberta")], TEMAS_FIN)
rodas_passo = categorizar([x["valor"] for x in E41 if x["pergunta"].startswith("Depois dessa conversa, qual é um pequeno passo")], PASSO)
canvas_ini = respostas(E41, None, "Este é o momento de definir e escrever quais são seus objetivos", "Canvas de Vida")
canvas_rev = respostas(E41, None, "Seus objetivos e metas continuam os mesmos", "Revisando o Canvas de  Vida")
rev_validos = [t.lower() for t in canvas_rev.values() if texto_valido(t)]
mudou = sum(1 for t in rev_validos if re.search(r"\bmud|não contin|nao contin|diferente|ampli|novo|nova", t))
canvas = {
    "objetivos_inicial": categorizar(canvas_ini.values(), OBJETIVOS),
    "objetivos_revisado": categorizar(canvas_rev.values(), [
        ("Mudaram ou se ampliaram", ["mud", "não contin", "nao contin", "diferente", "ampli", "novo", "nova", "agora"]),
        ("Continuam os mesmos", ["mesm", "contin", "sim"])], multi=False, genericas=False),
    "revisado_n_validas": len(rev_validos),
    "revisado_relatam_mudanca_pct": pct(mudou, len(rev_validos)),
    "estudos_inicial_pct": None,
}
canvas["estudos_inicial_pct"] = next((i["pct"] for i in canvas["objetivos_inicial"]["itens"] if i["rotulo"].startswith("Faculdade")), None)

# Vozes dos estudantes: trechos reais, anônimos, escolhidos à mão no export (ortografia corrigida, sem nomes)
vozes = [
    {"texto": "Eu consegui passar o que aprendi para outras pessoas e percebi que, quando a gente ensina, a gente aprende mais.",
     "contexto": "Atividade Multiplicadora"},
    {"texto": "Hoje penso melhor antes de gastar meu dinheiro. Estou aprendendo a economizar, evitar compras desnecessárias e separar uma parte para realizar meus objetivos.",
     "contexto": "Formulário Final"},
    {"texto": "Me ajudou a enxergar que a educação financeira não é fácil, mas também não é um bicho de sete cabeças.",
     "contexto": "Roda de Apoio"},
    {"texto": "Eu já conseguia guardar meu dinheiro, mas com o tempo consegui melhorar isso e organizar, não só guardar.",
     "contexto": "Formulário Final"},
    {"texto": "Um colega falou sobre separar o dinheiro assim que recebe, guardando um pouquinho antes de gastar. Quero experimentar isso.",
     "contexto": "Roda de Apoio"},
    {"texto": "Isso é importante para nós, jovens que estamos começando a mexer com a vida financeira.",
     "contexto": "Roda de Apoio"},
]

# CVP Trilha Saldo+ (curso 45): bloco próprio, menor
p45 = {x["playerId"]: float(x.get("progression") or 0) for x in performance if str(x["courseId"]) == "45"}
n45 = len(cvp_validos)
eng45 = sum(1 for i in cvp_validos if p45.get(i, 0) > 0)
conc45 = sum(1 for i in cvp_validos if p45.get(i, 0) >= 100)
E45 = enq["45"]
cvp = {
    "curso": "CVP Trilha Saldo+ (CourseId 45)",
    "inscritos": n45, "engajados": eng45, "concluintes": conc45,
    "ativacao": pct(eng45, n45), "retencao": pct(conc45, eng45),
    "progresso_medio_engajados": media([p45[i] for i in cvp_validos if p45.get(i, 0) > 0], 1),
    "formulario_inicial_n": len(respostas(E45, None, "Qual a sua idade")),
    "modulos_com_resposta": [{"modulo": m, "estudantes": len({x["pid"] for x in E45 if x["modulo"] == m})}
                             for m in [MOD_NOME[mm["moduleId"]] for mm in modulos]
                             if any(x["modulo"] == m for x in E45)],
    "obs": "Turma em andamento; regra: grupo 'CVP - 46', login no padrão cvp<data>.nome, sem contas da equipe.",
}

# Se o JSON atual já tem o bloco da CVP vindo do relatório geral (atualizar_cvp.py), ele é mantido
if os.path.exists(SAIDA):
    with open(SAIDA, encoding="utf-8") as f:
        _cvp_atual = json.load(f).get("enquetes", {}).get("cvp", {})
    if "modulos" in _cvp_atual:
        cvp = _cvp_atual

enquetes = {
    "fonte": "Export de enquetes da Ludos Pro (ludospro_enquetes_2026-12-04T16-26-50.xlsx)",
    "perfil": perfil,
    "pdm_conclusao": pdm_conclusao,
    "pareado": {"n": len(ids_par), "itens": pareado_itens, "quanto_guarda": guarda_par,
                "aviso": "Necessidade x desejo mudou de escala (Likert no Inicial, Sim/Não no Final) e não é comparado."},
    "autodeclaracao": autodeclaracao,
    "multiplicacao": multiplicacao,
    "engajamento_por_modulo": eng_modulo,
    "linha_do_tempo": linha_tempo,
    "qualitativo": {"temas_que_chamaram_atencao": feedback_temas, "o_que_querem_aprender": quer_aprender,
                    "duvidas": duvidas, "rodas_principal_aprendizado": rodas_aprendizado,
                    "rodas_pequeno_passo": rodas_passo, "canvas_de_vida": canvas},
    "vozes": vozes,
    "cvp": cvp,
}

# R6 com os detalhes das enquetes; 5.3 ganha um sinal (Canvas de Vida), sem virar o indicador
mult_concluintes = sum(1 for i in mult_ids if i in estudantes and estudantes[i]["concluinte"])
matriz["R6"]["indicadores"]["6.2"]["s2"] = {"valor": mult_concluintes, "registraram_atividade": len(mult_ids), "meta": None}
matriz["R6"]["indicadores"]["6.2"]["como_medimos"] = (
    "Estudantes que concluíram a trilha e registraram a Atividade Multiplicadora na plataforma. "
    "Entre parênteses, todos que registraram a atividade. Meta ainda não definida.")
matriz["R6"]["indicadores"]["6.3"]["s2"] = {"registros": len(mult_ids), "formato": multiplicacao["formato"],
                                            "pessoas_alcancadas": None}
matriz["R5"]["indicadores"]["5.3"]["sinal"] = {
    "descricao": "Sinal de projeto de vida (não substitui o 5.3): % dos objetivos do Canvas de Vida que citam estudos.",
    "valor": canvas["estudos_inicial_pct"]}

# ============================================================================= 6b. Likert completo, ITF individual e comentários
# a) distribuição de cada item Likert (1 a 5), para as barras empilhadas.
#    2º semestre: mesmos estudantes antes e depois (pareado); 1º semestre: grupos não pareados.
ITENS_LIK = [("planeja", "Planeja os gastos"), ("futuro", "Pensa no futuro antes de gastar"),
             ("controla", "Controla ou registra os gastos"), ("compara", "Compara preços"),
             ("guarda", "Guarda dinheiro quando possível"), ("orcamento", "Sabe organizar um orçamento"),
             ("poupar", "Entende a importância de poupar")]
ITENS_PERC = [("preparado", "Sente-se mais preparado(a) para lidar com dinheiro"),
              ("mudou_consumo", "Mudou a forma de pensar sobre consumo"),
              ("continuar", "Pretende continuar aplicando o que aprendeu")]


def rotulos_escala(listas, chaves):
    """Texto de cada nível (1 a 5), como aparece nas respostas, sem o número inicial."""
    rot = {}
    for L in listas:
        for d in L:
            for k in chaves:
                v = str(d.get(k) or "").strip().rstrip(".")
                n = likert(v)
                if n and n not in rot:
                    rot[n] = re.sub(r"^\d\s*[–-]\s*", "", v).strip()
    return [rot.get(i, str(i)) for i in range(1, 6)]


def dist_lik(L, k):
    c = Counter(likert(d.get(k)) for d in L)
    n = sum(c[i] for i in range(1, 6))
    return {"n": n, "pct": [pct(c[i], n) for i in range(1, 6)]}


s1_pre, s1_pos = resp_s1["pre"], resp_s1["pos"]
s2_pre_p = [resp_s2["pre"][i] for i in ids_par]
s2_pos_p = [resp_s2["pos"][i] for i in ids_par]
s2_pos_all = list(resp_s2["pos"].values())

# --- T0 x T1 com os dois semestres juntos (decisão de 10/12/2026) -------------------------
# T0 = todos que responderam o Formulário Inicial (1º + 2º semestre); T1 = todos que responderam
# o Formulário Final (1º + 2º semestre). Grupos não pareados. ITF com os 5 hábitos nos dois semestres.
T0_J = list(resp_s1["pre"]) + list(resp_s2["pre"].values())
T1_J = list(resp_s1["pos"]) + list(resp_s2["pos"].values())
PP_J = lambda fn: pre_pos(T0_J, T1_J, fn)
ROT_J = {"planeja": "Planeja os gastos", "futuro": "Pensa no futuro antes de gastar", "controla": "Controla ou registra os gastos",
         "compara": "Compara preços", "guarda": "Guarda dinheiro quando possível", "orcamento": "Sabe organizar um orçamento",
         "poupar": "Entende a importância de poupar"}
faixas_j = lambda L: dist([faixa(d.get("quanto_guarda")) for d in L if faixa(d.get("quanto_guarda"))], FAIXAS)
juntos = {
    "descricao": "T0 = todos que responderam o Formulário Inicial (1º e 2º semestre); T1 = todos que responderam o Formulário Final (1º e 2º semestre). Grupos não pareados.",
    "n_t0": len(T0_J), "n_t1": len(T1_J),
    "n_t0_s1": len(resp_s1["pre"]), "n_t0_s2": len(resp_s2["pre"]),
    "n_t1_s1": len(resp_s1["pos"]), "n_t1_s2": len(resp_s2["pos"]),
    "itf": PP_J(itf),
    "conscientizacao": PP_J(lambda L: media_lik(L, ["orcamento", "poupar"])),
    "controla": PP_J(lambda L: pct_resp(L, "controla", alto)),
    "compara": PP_J(lambda L: pct_resp(L, "compara", alto)),
    "guarda_algum_valor": PP_J(lambda L: pct_resp(L, "quanto_guarda", guarda_algo)),
    "conta_bancaria_t0": pct_resp(T0_J, "conta", sim),
    "quanto_guarda": {"t0": faixas_j(T0_J), "t1": faixas_j(T1_J)},
    "frequencia": [{"chave": k, "item": ROT_J[k], "itf": k in ITF_ITENS, "t0": dist_lik(T0_J, k), "t1": dist_lik(T1_J, k), "media_t0": media_lik(T0_J, [k])["media"], "media_t1": media_lik(T1_J, [k])["media"]} for k in LIK_COMUNS],
    "so_t1": {k: pct_resp(T1_J, k, sim) for k in ["passou_planejar", "passou_pensar", "passou_guardar", "passou_controlar", "familia", "compartilhou"]},
    "percepcao_t1": {k: dist_lik(T1_J, k) for k in ["preparado", "mudou_consumo", "continuar"]},
}
likert_dist = {
    "frequencia": {
        # escala de frequência (Nunca…Sempre) só nos hábitos do ITF; orçamento e poupar são de concordância
        "escala_s1": rotulos_escala([s1_pre, s1_pos], ITF_ITENS),
        "escala_s2": rotulos_escala([s2_pre_p, s2_pos_p], ITF_ITENS),
        "escala_concordancia_s1": rotulos_escala([s1_pre, s1_pos], [k for k, _ in ITENS_LIK if k not in ITF_ITENS]),
        "escala_concordancia_s2": rotulos_escala([s2_pre_p, s2_pos_p], [k for k, _ in ITENS_LIK if k not in ITF_ITENS]),
        "itens": [{"chave": k, "item": rot, "itf": k in ITF_ITENS,
                   "s1": {"pre": dist_lik(s1_pre, k), "pos": dist_lik(s1_pos, k)},
                   "s2": {"pre": dist_lik(s2_pre_p, k), "pos": dist_lik(s2_pos_p, k)}} for k, rot in ITENS_LIK],
    },
    "percepcao": {
        "escala_s1": rotulos_escala([s1_pos], [k for k, _ in ITENS_PERC]),
        "escala_s2": rotulos_escala([s2_pos_all], [k for k, _ in ITENS_PERC]),
        "itens": [{"chave": k, "item": rot, "s1": dist_lik(s1_pos, k), "s2": dist_lik(s2_pos_all, k)} for k, rot in ITENS_PERC],
    },
    "obs": "2º semestre: frequência com os mesmos estudantes antes e depois; percepção só no Formulário Final.",
}

# b) ITF individual (2º semestre, pareado): quantos melhoraram
itf_ind = []
for i in ids_par:
    a = [likert(resp_s2["pre"][i].get(k)) for k in ITF_ITENS]
    b = [likert(resp_s2["pos"][i].get(k)) for k in ITF_ITENS]
    a, b = [x for x in a if x], [x for x in b if x]
    if a and b:
        itf_ind.append(((statistics.mean(a) - 1) / 4 * 100, (statistics.mean(b) - 1) / 4 * 100))
itf_melhorou = {
    "n": len(itf_ind),
    "melhorou": pct(sum(1 for x, y in itf_ind if y > x), len(itf_ind)),
    "igual": pct(sum(1 for x, y in itf_ind if y == x), len(itf_ind)),
    "piorou": pct(sum(1 for x, y in itf_ind if y < x), len(itf_ind)),
}

# c) comentários abertos do 2º semestre, por tema (só escola e semestre; nada de nome)
PERG_COMENT = [
    ("Qual foi a principal descoberta ou aprendizado", "Aprendizado"),
    ("O(a) mentor(a) trouxe algum conteúdo", "Aprendizado"),
    ("Depois dessa conversa, qual é um pequeno passo", "Mudança de hábito"),
    ("Retomando a missão da 1ª Roda de Apoio", "Mudança de hábito"),
    ("Teve alguma ideia ou sugestão compartilhada", "Mudança de hábito"),
    ("Como foi participar dessa Roda de Apoio", "Rodas de Apoio e troca entre colegas"),
    ("O que você mais gostou desse momento", "Rodas de Apoio e troca entre colegas"),
    ("Você participaria de outra Roda de Apoio", "Rodas de Apoio e troca entre colegas"),
    ("Como foi a dinâmica de circular", "Rodas de Apoio e troca entre colegas"),
    ("O que poderia ser diferente na próxima Roda", "Sugestões"),
    ("Relacionado ao tema de finanças pessoais, o que mais você gostaria de ver", "Sugestões"),
    ("Existe alguma informação que poderia ter sido incluída", "Sugestões"),
]
KW_PLATAFORMA = ["plataforma", "jogo", "jogar", "game", "gamific", "pontuação", "ranking", "fase do",
                 "site", "ludos", "medalha"]
# Palavras com maiúscula que não são nomes de pessoas
NAO_NOME = {"Saldo", "Pix", "Pé", "Meia", "Pé-de-Meia", "Deus", "Brasil", "Brasília", "Enem", "ENEM", "Roda", "Rodas",
            "Apoio", "Canvas", "Vida", "Eu", "Ludos", "Nubank", "Itaú", "Caixa", "Tesouro", "Selic", "CDB", "Bitcoin",
            "Instagram", "TikTok", "YouTube", "Google", "Excel", "Não", "Sim", "Que", "Foi", "Mais", "Muito", "Gostei",
            "Achei", "Aprendi", "Seria", "Poderia", "Talvez", "Acho", "Hoje", "Agora", "Antes", "Depois", "Quando",
            "Porque", "Pois", "Mas", "Também", "Sobre", "Como", "Isso", "Essa", "Esse", "Uma", "Um", "Os", "As", "O",
            "A", "E", "De", "Na", "No", "Em", "Para", "Com", "Se", "Já", "Ter", "Sempre", "Nada", "Tudo", "Todos"}
# Trechos recusados na revisão manual (dados pessoais ou fora de contexto)
BLOQUEIO = ["Roda de comunica pensamentos", "You circular", "Foi bem facil para mim entender",
            "Acho que a explicação foi satisfatória", "Algo como um jogo", "erespitra", "curso longo pra pouca aula"]


def tema_coment(t, tema_base):
    tl = t.lower()
    return "Plataforma e gamificação" if any(k in tl for k in KW_PLATAFORMA) else tema_base


def exibivel(t):
    if not (45 <= len(t) <= 260) or re.search(r"\d{4,}|@|http|www\.", t):
        return False
    if any(b.lower() in t.lower() for b in BLOQUEIO):
        return False
    # palavra com maiúscula no meio da frase = possível nome de pessoa -> fica fora da seleção
    for frase in re.split(r"[.!?]+\s*", t):
        palavras = re.findall(r"[A-Za-zÀ-ú-]+", frase)[1:]
        if any(p[:1].isupper() and p not in NAO_NOME for p in palavras):
            return False
    return True


def limpa(t):
    t = re.sub(r"\s+", " ", str(t).replace("\\!", "!").replace("\\?", "?")).strip().strip('"“”')
    return t[:1].upper() + t[1:]


coment, vistos = [], set()
for perg, tema_base in PERG_COMENT:
    for pid, v in respostas(E41, None, perg).items():
        t = limpa(v)
        if not texto_valido(t) or len(t) < 15 or t.lower() in vistos:
            continue
        vistos.add(t.lower())
        coment.append({"texto": t, "tema": tema_coment(t, tema_base), "escola": estudantes[pid]["escola"],
                       "semestre": "2º semestre 2026", "_ok": exibivel(t), "_pid": pid})
for t in respostas(E41, "175", "Você percebeu mudança").items():
    pid, v = t
    tx = limpa(v)
    if texto_valido(tx) and len(tx) >= 15 and tx.lower() not in vistos:
        vistos.add(tx.lower())
        coment.append({"texto": tx, "tema": tema_coment(tx, "Mudança de hábito"), "escola": estudantes[pid]["escola"],
                       "semestre": "2º semestre 2026", "_ok": exibivel(tx), "_pid": pid})
# O avatar real do estudante nunca vai para o JSON: colegas podem reconhecê-lo. A página desenha um avatar genérico.
# Escola com poucos estudantes comentando também não é identificada junto da frase.
MIN_COMENTARISTAS = 20
_com_escola = Counter(e for _, e in {(c["_pid"], c["escola"]) for c in coment})


def escola_exibida(escola):
    return escola if _com_escola[escola] >= MIN_COMENTARISTAS else "Outra escola do DF"


TEMAS_ORDEM = ["Aprendizado", "Mudança de hábito", "Rodas de Apoio e troca entre colegas", "Plataforma e gamificação", "Sugestões"]
amostra = []
for tema in TEMAS_ORDEM:
    cand = sorted([c for c in coment if c["tema"] == tema and c["_ok"]], key=lambda c: (-len(c["texto"]), c["texto"]))
    por_escola, sel = Counter(), []
    for c in cand:  # no máximo 4 por escola em cada tema, para variar as escolas
        if por_escola[c["escola"]] < 4:
            por_escola[c["escola"]] += 1
            sel.append(c)
    amostra += [{"texto": c["texto"], "tema": c["tema"], "escola": escola_exibida(c["escola"]), "semestre": c["semestre"]}
                for c in sel[:12]]
    for c in sel[:12]:
        c["_mostrado"] = True

# perfil de quem comentou (Formulário Inicial), só em grupo: nenhum dado ligado a uma frase
ids_coment = {c["_pid"] for c in coment if c["_pid"] in estudantes}
PC = lambda ini: [v for pid, v in respostas(E41, "127", ini).items() if pid in ids_coment]  # noqa: E731
perfil_coment = {
    "estudantes": len(ids_coment),
    "n_com_inicial": len([1 for pid in respostas(E41, "127", "Qual a sua idade") if pid in ids_coment]),
    "idade": dist(PC("Qual a sua idade"), ["14", "15", "16", "17", "18", "19", "20", "21 ou mais"]),
    "trabalha": dist(PC("Você trabalha")),
    "renda_propria": dist(PC("Você possui renda própria")),
    "conta_bancaria": dist(PC("Você possui conta bancária")),
    "quanto_guarda": dist(PC("Em média, quanto você consegue guardar"),
                          ["Não guardo nada", "Até R$ 50", "De R$ 51 a R$ 100", "De R$ 101 a R$ 300", "Acima de R$ 300"]),
    "por_escola": dict(Counter(estudantes[i]["escola"] for i in ids_coment).most_common()),
    "concluintes": sum(1 for i in ids_coment if estudantes[i]["concluinte"]),
}

# arquivo de conferência SÓ para a equipe (login de quem escreveu cada comentário).
# Só é gravado se a variável SALDO_CONFERENCIA apontar um caminho FORA do repositório; nunca vai para o JSON.
_conf = os.environ.get("SALDO_CONFERENCIA")
if _conf and not os.path.abspath(_conf).startswith(os.path.abspath(os.path.join(AQUI, ".."))):
    import csv
    with open(_conf, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow(["mostrado_no_painel", "tema", "escola", "turma", "login", "comentario"])
        for c in sorted(coment, key=lambda c: (not c.get("_mostrado"), c["tema"], c["escola"])):
            pl = por_id.get(c["_pid"], {})
            w.writerow(["sim" if c.get("_mostrado") else "não", c["tema"], c["escola"],
                        estudantes.get(c["_pid"], {}).get("turma", ""), pl.get("login", ""), c["texto"]])
    print(f"  conferência (só equipe) gravada em {_conf}")
comentarios = {
    "total": len(coment),
    "temas": [{"tema": t, "n": sum(1 for c in coment if c["tema"] == t)} for t in TEMAS_ORDEM],
    "amostra": amostra,
    "perfil": perfil_coment,
    "s1": pendente("O formulário final do 1º semestre não tinha pergunta aberta; não há comentários registrados."),
    "obs": "Respostas abertas do 2º semestre (Rodas de Apoio, Mentoria, módulos e Formulário Final). "
           "Tema por palavra-chave. Exibimos uma seleção sem nomes; o contador inclui todos os comentários válidos.",
}
enquetes["likert"] = likert_dist
enquetes["itf_individual_s2"] = itf_melhorou
enquetes["comentarios"] = comentarios

# ============================================================================= 7. JSON
dados = {
    "meta": {
        "data_referencia": DATA_EXTRACAO.strftime("%d/%m/%Y"),
        "gerado_em": dt.datetime.now().strftime("%d/%m/%Y %H:%M"),
        "fonte": f"API Ludos Pro (extração de {DATA_EXTRACAO:%d/%m/%Y}) + formulários de avaliação do Saldo+",
        "curso": "Trilha Saldo+ (CourseId 41)",
        "regras": {
            "estudante_2s": "turma vinculada ao curso 41, com professor responsável (managerId), fora da conta de teste e dos grupos excluídos; sem filtro de status (todos bloqueados no encerramento em 30/11/2026)",
            "engajado": "progresso > 0", "concluinte": "progresso = 100",
            "ativacao": "engajados ÷ inscritos", "retencao": "concluintes ÷ engajados",
            "nota": "média da melhor tentativa concluída de cada atividade, por módulo; nota do estudante = média dos módulos",
            "ranking_2s": "(ativação + concluintes÷inscritos + nota média) ÷ 3",
            "itf": "1º semestre: ITF publicado no relatório (média das 3 dimensões, de 1 a 5, convertida em %); 2º semestre: (média dos 5 itens de frequência comuns ao pré e ao pós − 1) ÷ 4 × 100",
            "formularios": "pré = Formulário Inicial/T0; pós = Formulário Final/T1 em base única (digital + impresso)",
        },
    },
    "ciclos": CICLOS,
    "acumulado": acumulado,
    "s1": {
        "fonte_detalhe": FONTE_PUB,
        "escolas": [{"escola": n, "ativacao": a, "inscritos": i, "lat": la, "lng": lo} for n, a, i, la, lo in S1_ESCOLAS],
        "turmas": [{"turma": t, "ativacao": a} for t, a in S1_TURMAS],
        "podio_premiacao": S1_PODIO_PREMIACAO,
        "modulos": pendente("Estudantes do 1º semestre não estão mais na API; distribuição por módulo não foi registrada."),
        "engajamento_espontaneo": pendente("Jogadas do 1º semestre não estão mais na API."),
        "formulario_publicado": S1_PUBLICADO_FORM,
        "publicado": S1_PUBLICADO_EXTRA,
    },
    "s2": {
        "totais": tot_s2,
        "escolas": escolas_s2,
        "professores": professores_s2,
        "turmas": turmas_s2,
        "modulos": modulos_s2,
        "nomes_modulos": [MOD_NOME[m["moduleId"]] for m in modulos],
        "engajamento_espontaneo": espontaneo_s2,
        "premiacao_top3_30_11": premiacao_s2[:3],
    },
    "formularios": {"s1": form_s1, "s2": form_s2, "juntos": juntos},
    "matriz": matriz,
    "mobilizacao": mobilizacao,
    "enquetes": enquetes,
}
with open(SAIDA, "w", encoding="utf-8") as f:
    json.dump(dados, f, ensure_ascii=False, indent=1)
print(f"\nOK: {SAIDA}")
