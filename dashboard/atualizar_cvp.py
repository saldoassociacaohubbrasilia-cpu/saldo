"""Atualiza só o bloco da CVP em dados_dashboard.json a partir do relatório geral da CVP (xlsx).

    python atualizar_cvp.py <caminho do relatorio_geral_cvp_AAAA-MM-DD.xlsx>
    python montar_dashboard.py

Grava apenas totais e médias: nenhum nome, login ou resposta aberta sai da planilha.
A planilha tem dados pessoais e NUNCA deve ir para o repositório.
"""
import ast
import datetime as dt
import json
import re
import statistics
import sys
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl

PASTA = Path(__file__).resolve().parent
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)


def linhas(aba):
    return [r for r in wb[aba].iter_rows(values_only=True) if any(c is not None for c in r)]


def tabela(aba):
    rows = linhas(aba)
    return [dict(zip(rows[2], r)) for r in rows[3:]]


# Mesmas regras da SEEDF: usa as funções e categorias do extrair_snapshot.py sem rodar a extração
_REGRAS = {"pct", "media", "likert", "dist", "CURTAS_OK", "texto_valido", "GENERICAS", "categorizar", "PASSO"}
_fonte = ast.parse((PASTA / "extrair_snapshot.py").read_text(encoding="utf-8"))
_nos = [n for n in _fonte.body if (isinstance(n, ast.FunctionDef) and n.name in _REGRAS)
        or (isinstance(n, ast.Assign) and getattr(n.targets[0], "id", None) in _REGRAS)]
exec(compile(ast.Module(_nos, []), "extrair_snapshot.py", "exec"), globals())
itf = lambda m: round((m - 1) / 4 * 100, 1)

est = [r for r in tabela("Todos os Estudantes") if r["Situação na trilha"]]
inic = [r for r in est if r["Progresso"] > 0]
conc = [r for r in est if r["Progresso"] >= 1]
fonte = linhas("Todos os Estudantes")[1][0]
data_ref = re.search(r"\d{2}/\d{2}/\d{4}", fonte).group(0)

modulos = [{"modulo": re.sub(r"\s+", " ", re.sub(r"^\d+\.\s*", "", r["Módulo"])), "iniciaram": r["Iniciaram o módulo"], "concluiram": r["Concluíram o módulo"],
            "nota_media": round(r["Nota média do módulo (quem concluiu)"] * 100, 1)}
           for r in tabela("Por Módulo") if r["Módulo"]]

por = tabela("T0 x T1 por Estudante")
CH = {"planeja": ("Planeja os gastos", "Planejo como vou gastar meu dinheiro"),
      "futuro": ("Pensa no futuro antes de gastar", "Penso no futuro antes de gastar"),
      "controla": ("Controla os gastos", "Controlo ou registro meus gastos"),
      "compara": ("Compara preços", "Comparo preços antes de comprar"),
      "guarda": ("Guarda dinheiro", "Guardo dinheiro quando possível")}
t0 = [r for r in por if r[CH["planeja"][1] + " (T0)"] is not None]
par = [r for r in t0 if r[CH["planeja"][1] + " (T1)"] is not None]
media_col = lambda L, col: sum(r[col] for r in L) / len(L)
habitos = [{"chave": k, "item": rot, "pre": itf(media_col(par, c + " (T0)")), "pos": itf(media_col(par, c + " (T1)"))} for k, (rot, c) in CH.items()]
geral = lambda L, t: itf(sum(media_col(L, c + f" ({t})") for _, c in CH.values()) / len(CH))

perc = tabela("Percepção (T1)")


def sim(trecho):
    r = [x for x in perc if x["Pergunta"] and trecho in x["Pergunta"]]
    assert r, trecho
    return {"sim": sum(x["Estudantes"] for x in r if x["Resposta"] == "Sim"), "n": sum(x["Estudantes"] for x in r)}


# ---- respostas das enquetes, uma linha por resposta
resp = [r for r in tabela("Respostas das Enquetes") if r["Pergunta"] and r["Enquete"]]


def valores(enquete, trecho):
    """Última resposta de cada estudante à pergunta: {estudante: valor}."""
    out = {}
    achou = [r for r in resp if r["Enquete"] == enquete and trecho in r["Pergunta"]]
    assert achou, trecho
    assert len({r["Pergunta"] for r in achou}) == 1, trecho
    for r in sorted(achou, key=lambda r: r["Respondido em"]):
        out[r["Estudante"]] = r["Alternativa"] or r["Resposta aberta"]
    return out


INI, FIM = "Formulário Inicial Saldo+", "Formulário Final Saldo+"
perfil = {k: dist(valores(INI, t).values()) for k, t in {
    "idade": "Qual a sua idade", "trabalha": "Você trabalha", "conta_bancaria": "conta bancária", "renda_propria": "renda própria",
    "como_usa_dinheiro": "como você costuma usar", "quanto_guarda": "quanto você consegue guardar",
    "conhece_pe_de_meia": "Você conhece o programa"}.items()}
perfil["n"] = perfil["idade"]["n"]
# Turma pequena: só a idade mais comum vai para o painel, para não destacar idades de um único estudante
perfil["idade"]["itens"] = perfil["idade"]["itens"][:1]

ITENS = [("planeja", "Planeja os gastos", "Você planeja como vai gastar", "Você planeja como vai gastar", True),
         ("futuro", "Pensa no futuro antes de gastar", "pensar no futuro antes", "pensa no futuro antes", True),
         ("controla", "Controla/registra gastos", "Você controla ou registra", "Você controla ou registra", True),
         ("compara", "Compara preços", "Você compara preços", "Você compara preços", True),
         ("guarda", "Guarda dinheiro quando possível", "Você guarda dinheiro", "Você guarda dinheiro", True),
         ("orcamento", "Sabe organizar um orçamento", "organizar um orçamento", "organizar um orçamento", False),
         ("poupar", "Entende a importância de poupar", "importância de poupar", "importância de poupar", False)]
itens = []
for chave, rot, p0, p1, no_itf in ITENS:
    a, b = valores(INI, p0), valores(FIM, p1)
    pares = [(likert(a[i]), likert(b[i])) for i in a if i in b]
    itens.append({"item": rot, "chave": chave, "n": len(pares), "itf": no_itf,
                  "media_pre": media([x for x, _ in pares]), "media_pos": media([y for _, y in pares]),
                  "pct_alto_pre": pct(sum(x >= 4 for x, _ in pares), len(pares)),
                  "pct_alto_pos": pct(sum(y >= 4 for _, y in pares), len(pares))})


def concorda(rot, trecho):
    v = [likert(x) for x in valores(FIM, trecho).values()]
    return {"item": rot, "media": media(v), "pct_concorda": pct(sum(x >= 4 for x in v), len(v))}


def passou(rot, trecho):
    v = [str(x) for x in valores(FIM, trecho).values()]
    return {"item": rot, "pct_sim": pct(sum(x.startswith("Sim") for x in v), len(v)), "n": len(v)}


autodeclaracao = {
    "n": len(par),
    "sim_nao": [passou("Passou a planejar melhor os gastos", "planejar melhor"), passou("Passou a controlar ou registrar gastos", "passou a controlar"),
                passou("Passou a guardar dinheiro", "passou a guardar"), passou("Passou a pensar mais antes de comprar", "pensar mais antes")],
    "concordancia": [concorda("Sente-se mais preparado(a) para lidar com dinheiro", "mais preparado"), concorda("Mudou a forma de pensar sobre consumo", "pensar sobre consumo"),
                     concorda("Pretende continuar aplicando o que aprendeu", "continuar aplicando"), concorda("Tem objetivos financeiros definidos", "objetivos financeiros")],
    "usa_melhor": dist(valores(FIM, "usar melhor o dinheiro").values()),
    "descreve_mudanca": categorizar(list(valores(FIM, "Você percebeu mudança").values()), PASSO),
}

# Semanas com resposta em alguma atividade; "chegou ao final" = respondeu o Formulário Final (mesma regra da SEEDF)
segunda = lambda d: (d - dt.timedelta(days=d.weekday())).date()
semanas, fim_em = defaultdict(set), {}
for r in resp:
    semanas[segunda(r["Respondido em"])].add(r["Estudante"])
    if r["Enquete"] == FIM:
        fim_em[r["Estudante"]] = min(r["Respondido em"], fim_em.get(r["Estudante"], r["Respondido em"]))
linha, s = [], min(semanas)
while s <= max(semanas):
    linha.append({"semana": s.strftime("%d/%m"), "estudantes_ativos": len(semanas.get(s, ())),
                  "chegaram_ao_final_acum": sum(segunda(d) <= s for d in fim_em.values())})
    s += dt.timedelta(days=7)

cvp = {
    "curso": "CVP Trilha Saldo+ (CourseId 45)",
    "data_referencia": data_ref,
    "fonte": f"API Ludos Pro e enquetes da CVP (extração de {data_ref})",
    "inscritos": len(est), "engajados": len(inic), "concluintes": len(conc),
    "ativacao": pct(len(inic), len(est)), "retencao": pct(len(conc), len(inic)),
    "concluintes_sobre_inscritos": pct(len(conc), len(est)),
    "progresso_medio_engajados": round(sum(r["Progresso"] for r in inic) / len(inic) * 100, 1),
    "nota_media": round(sum(r["Melhor desempenho"] for r in inic) / len(inic) * 100, 1),
    "tempo_medio_min": round(sum(r["Tempo na trilha (min)"] for r in inic) / len(inic)),
    "turmas": len({r["Turma"] for r in est}),
    "perfil": perfil, "autodeclaracao": autodeclaracao, "linha_do_tempo": linha,
    "formulario_inicial_n": len(t0), "formulario_final_n": len(par),
    "modulos": modulos,
    "pareado": {"n": len(par), "itf": {"pre": geral(par, "T0"), "pos": geral(par, "T1")}, "itf_todos_t0": geral(t0, "T0"), "habitos": habitos, "itens": itens},
    "mudancas": {"planejar": sim("planejar melhor seus gastos"), "pensar": sim("pensar mais antes de comprar"),
                 "controlar": sim("controlar ou registrar seus gastos"), "guardar": sim("passou a guardar dinheiro"),
                 "compartilhou": sim("compartilhou o que aprendeu"), "familia": sim("conversou sobre dinheiro com sua família")},
    "obs": "Turma em andamento; regra: turma CVP 46, sem equipe, coordenação e contas de teste.",
}

# Premiação da CVP por faixa de progresso na trilha: só contagens, nunca nomes nem valores (a lista com nomes fica fora do projeto)
cvp["premiacao"] = {
    "fonte": "Lista de premiação da turma CVP (dezembro de 2026); contas de teste fora",
    "estudantes": 15,
    "criterio": "progresso na trilha",
    "faixas": [
        {
            "faixa": "Até 25% da trilha",
            "estudantes": 10,
            "pct": 66.7
        },
        {
            "faixa": "De 26% a 50%",
            "estudantes": 1,
            "pct": 6.7
        },
        {
            "faixa": "De 51% a 75%",
            "estudantes": 0,
            "pct": 0.0
        },
        {
            "faixa": "De 76% a 99%",
            "estudantes": 0,
            "pct": 0.0
        },
        {
            "faixa": "100% · concluíram a trilha",
            "estudantes": 4,
            "pct": 26.7
        }
    ]
}

saida = PASTA / "dados_dashboard.json"
dados = json.loads(saida.read_text(encoding="utf-8"))
dados["enquetes"]["cvp"] = cvp
with open(saida, "w", encoding="utf-8") as f:
    json.dump(dados, f, ensure_ascii=False, indent=1)
print(json.dumps(cvp, ensure_ascii=False, indent=1))
