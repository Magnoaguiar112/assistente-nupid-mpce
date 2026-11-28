#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Testes de regressão da skill: rode antes de entregar qualquer versão nova.

Uso:
    python3 testar_skill.py [PASTA_DA_SKILL]

Confere, numa pasta temporária (nada é gravado na skill):
1. ponteiros: todo references/, scripts/ e assets/ citado no SKILL.md e nas referências existe;
2. gerador: cada caso de tests/casos vira Word válido, com o número esperado de notas de rodapé;
3. verificador: os achados de cada caso batem com tests/esperado.json (erros, publicação, linguagem);
4. versão acessível: Arial, corpo 16 e a lista ONDE ESTÁ NA LEI;
5. cadastro: ::destinatario @sme monta o endereçamento a partir do cadastro;
6. revisão de minuta: trocas em controle de alterações e comentários no Word revisado;
7. calculadora de prazos: vencimentos conhecidos;
8. cadastro e calendário do gabinete: formato de references/destinatarios.md (colunas, chaves válidas,
   sem chave repetida) e de assets/calendario.json (datas válidas, cada ato no ano certo, calculadora rodando);
9. instalação: cabeçalho do SKILL.md aceito no envio ao Claude.ai (description de até 200 caracteres, YAML
   válido) e conferência de uma cópia instalada com o MANIFESTO.json (completa; e acusa arquivo faltando).
Os testes 2, 5 e 7 usam cópias congeladas do cadastro e do calendário (tests/fixtures), de modo que incluir
ou corrigir destinatário ou dia sem expediente não muda o resultado esperado; o teste 8 confere só o formato
dos arquivos vivos, cujo conteúdo é do gabinete.
Sai com código 1 se algum teste falhar. Só biblioteca padrão (o gerador instala o python-docx).
"""
import datetime as dt
import json
import os
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

OK, FALHAS = [], []


def checa(cond, nome, detalhe=""):
    (OK if cond else FALHAS).append(nome + ("" if cond else ": " + detalhe))


def rodar(*args):
    r = subprocess.run([sys.executable] + [str(a) for a in args], capture_output=True, text=True)
    return r.returncode, r.stdout + r.stderr


def main():
    skill = Path(sys.argv[1] if len(sys.argv) > 1 else Path(__file__).resolve().parent.parent).resolve()
    sc, casos = skill / "scripts", skill / "tests" / "casos"
    esperado = json.loads((skill / "tests" / "esperado.json").read_text(encoding="utf-8"))
    timbre = skill / "assets" / "timbre-extrajudicial.docx"
    fx_dest = skill / "tests" / "fixtures" / "destinatarios.md"
    fx_cal = skill / "tests" / "fixtures" / "calendario.json"
    tmp = Path(tempfile.mkdtemp(prefix="teste-skill-"))
    sys.path.insert(0, str(sc))
    import verificar_vicios as vv  # noqa: E402

    # 1. ponteiros
    textos = [(skill / "SKILL.md").read_text(encoding="utf-8")]
    textos += [p.read_text(encoding="utf-8") for p in (skill / "references").glob("*.md")]
    citados = set()
    for t in textos:
        citados |= set(re.findall(r"\b((?:references|scripts|assets)/[\w./-]+?\.(?:md|py|docx|json))\b", t))
    faltam = sorted(c for c in citados if not (skill / c).exists() and "<" not in c)
    checa(not faltam, "ponteiros (%d arquivos citados)" % len(citados), "faltam " + ", ".join(faltam))

    # 2 e 3. gerador e verificador em cada caso
    for nome, esp in esperado["casos"].items():
        md = casos / nome
        saida = tmp / (md.stem + ".docx")
        extra = ["--acessivel"] if esp.get("acessivel") else []
        cod, out = rodar(sc / "gerar_docx.py", md, saida, "--timbre", timbre, "--cadastro", fx_dest, *extra)
        checa(cod == 0 and saida.exists(), "gerador: %s" % nome, out[-300:])
        if not saida.exists():
            continue
        with zipfile.ZipFile(saida) as z:
            doc = z.read("word/document.xml").decode("utf-8")
            notas = z.read("word/footnotes.xml").decode("utf-8").count("<w:footnote ") - 2 \
                if "word/footnotes.xml" in z.namelist() else 0
        if "notas" in esp:
            checa(notas == esp["notas"], "notas de rodapé: %s" % nome, "%d em vez de %d" % (notas, esp["notas"]))
        if "<<Data ao finalizar>>" in md.read_text(encoding="utf-8"):
            d = dt.date.today()
            meses = ("janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto",
                     "setembro", "outubro", "novembro", "dezembro")
            hoje = "%s de %s de %d" % ("1º" if d.day == 1 else str(d.day), meses[d.month - 1], d.year)
            checa(hoje in doc and "Data ao finalizar" not in doc, "data do sistema no fecho: %s" % nome,
                  "o Word não traz %r no lugar de <<Data ao finalizar>>" % hoje)
        for trecho in esp.get("contem", []):
            checa(trecho in doc, "texto no Word: %s contém %r" % (nome, trecho), "não encontrado")
        achados, _ = vv.verificar_itens(vv.ler(str(saida)))
        cont = {}
        for a in achados:
            cont[a[0]] = cont.get(a[0], 0) + 1
        for nivel in ("ERRO", "PENDÊNCIA", "AVISO"):
            if nivel in esp.get("verificador", {}):
                n, alvo = cont.get(nivel, 0), esp["verificador"][nivel]
                checa(n == alvo, "verificador: %s, %s" % (nome, nivel), "%d em vez de %d" % (n, alvo))
        rotulos = " | ".join(a[1] for a in achados)
        for r in esp.get("rotulos", []):
            checa(r in rotulos, "verificador: %s acusa %r" % (nome, r), "não acusou")
        if esp.get("acessivel"):
            checa('w:ascii="Arial"' in doc and 'w:val="32"' in doc, "versão acessível: Arial 16", "fonte ou tamanho")

    # 5. cadastro de destinatários
    sys.path.insert(0, str(sc))
    import gerar_docx as g  # noqa: E402
    g.CADASTRO[0] = str(fx_dest)
    linhas = g.destinatario_do_cadastro("sme")
    checa(any("MUNICIPAL DA EDUCAÇÃO" in l for l in linhas) and any("CEP" in l for l in linhas),
          "cadastro: @sme", repr(linhas))

    # 6. revisão de minuta
    base = tmp / "minuta-revisao.docx"
    if base.exists():
        cod, out = rodar(sc / "revisar_minuta.py", base, "--saida", tmp / "revisada.docx")
        checa(cod == 0, "revisão: execução", out[-300:])
        if (tmp / "revisada.docx").exists():
            with zipfile.ZipFile(tmp / "revisada.docx") as z:
                d = z.read("word/document.xml").decode("utf-8")
                c = z.read("word/comments.xml").decode("utf-8") if "word/comments.xml" in z.namelist() else ""
            esp = esperado["revisao"]
            checa(d.count("<w:ins ") == esp["trocas"], "revisão: trocas", "%d em vez de %d" % (d.count("<w:ins "), esp["trocas"]))
            checa(c.count("<w:comment ") >= esp["comentarios_min"], "revisão: comentários",
                  "%d (mínimo %d)" % (c.count("<w:comment "), esp["comentarios_min"]))
            checa("portadoras de deficiência" in d, "revisão: citação entre aspas intocada", "a citação foi alterada")

    # 7. prazos
    import calcular_prazo as cp  # noqa: E402
    for t in esperado["prazos"]:
        r = cp.calcular(cp.ler_data(t["inicio"]), t["dias"], t.get("corridos", False), t.get("ambito", "extrajudicial"),
                        t.get("quem", "proprio"), caminho=str(fx_cal))
        checa(r["vencimento"].isoformat() == t["vencimento"], "prazo: %s + %d (%s)" % (t["inicio"], t["dias"], t.get("ambito", "extrajudicial")),
              "%s em vez de %s" % (r["vencimento"].isoformat(), t["vencimento"]))

    # 8. cadastro e calendário do gabinete: o conteúdo é do gabinete; aqui só o formato
    cab, chaves, ruins = None, [], []
    for l in (skill / "references" / "destinatarios.md").read_text(encoding="utf-8").split("\n"):
        s = l.strip()
        if not s.startswith("|") or re.match(r"^\|\s*:?-{2,}", s):
            continue
        cel = [c.strip() for c in s.strip("|").split("|")]
        if cab is None:
            cab = cel if cel and cel[0].lower() == "chave" else None
            continue
        chave = cel[0].strip("`").lower()
        if len(cel) != len(cab) or not re.fullmatch(r"[a-z0-9-]{2,30}", chave) or not cel[1] or not cel[2]:
            ruins.append(chave or s[:40])
        chaves.append(chave)
    dup = sorted({c for c in chaves if chaves.count(c) > 1})
    checa(cab is not None and chaves and not ruins and not dup,
          "cadastro do gabinete: formato (%d destinatários)" % len(chaves),
          "linhas com problema: %s; chaves repetidas: %s" % (", ".join(ruins) or "nenhuma", ", ".join(dup) or "nenhuma"))
    g.CADASTRO[0] = None
    vivos = g.ler_cadastro()
    checa(len(vivos) == len(chaves), "cadastro do gabinete: leitura pelo gerador",
          "%d lidos de %d linhas" % (len(vivos), len(chaves)))

    prob = []
    try:
        cal = json.loads((skill / "assets" / "calendario.json").read_text(encoding="utf-8"))
        for f in cal.get("fixos", []):
            try:
                dt.date(2028, int(f["dia"][:2]), int(f["dia"][3:]))
                assert f["tipo"] in ("feriado", "judicial") and f["nome"] and f["fonte"]
            except (KeyError, ValueError, AssertionError):
                prob.append("feriado fixo %r" % f.get("dia"))
        for m in cal.get("moveis", []):
            if not isinstance(m.get("pascoa"), int) or m.get("tipo") not in ("feriado", "reduzido", "ponto") \
                    or not m.get("nome") or not m.get("fonte"):
                prob.append("feriado móvel %r" % m.get("nome"))
        for ano, atos in cal.get("anos", {}).items():
            if not re.fullmatch(r"\d{4}", ano):
                prob.append("ano %r" % ano)
                continue
            for d in atos.get("confirmados", []):
                try:
                    dt.date.fromisoformat(d)
                except (TypeError, ValueError):
                    prob.append("%s: confirmado %r" % (ano, d))
            for tipo in ("feriado", "judicial", "mpce"):
                for it in atos.get(tipo, []):
                    try:
                        dias = cp.intervalo(it)
                        assert dias and dias[0].year == int(ano) and it["nome"] and it["fonte"]
                    except (KeyError, TypeError, ValueError, AssertionError):
                        prob.append("%s: %s %r" % (ano, tipo, it.get("data", it.get("de"))))
        for ano in sorted(a for a in cal.get("anos", {}) if re.fullmatch(r"\d{4}", a)):
            for amb in ("extrajudicial", "judicial"):
                try:
                    cp.calcular(dt.date(int(ano), 1, 2), 10, ambito=amb, quem="terceiro")
                except Exception as e:  # noqa: BLE001
                    prob.append("calculadora em %s (%s): %s" % (ano, amb, e))
    except Exception as e:  # noqa: BLE001
        prob.append("%s: %s" % (type(e).__name__, e))
    checa(not prob, "calendário do gabinete: formato", "; ".join(prob[:8]))

    # 9. instalação: cabeçalho aceito pelo Claude.ai e conferência da pasta instalada pelo manifesto
    import shutil  # noqa: E402
    import empacotar_skill as es  # noqa: E402
    erros = es.validar(skill)
    checa(not erros, "cabeçalho do SKILL.md aceito no envio ao Claude.ai", "; ".join(erros))
    copia = tmp / "instalada" / skill.name
    shutil.copytree(skill, copia, ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))
    es.gerar_manifesto(copia)
    cod, out = rodar(sc / "conferir_instalacao.py", copia)
    checa(cod == 0 and "completa e idêntica" in out, "instalação: cópia completa conferida pelo manifesto", out[-300:])
    (copia / "references" / "jurisprudencia.md").unlink()
    cod, out = rodar(sc / "conferir_instalacao.py", copia)
    checa(cod == 1 and "references/jurisprudencia.md" in out, "instalação: acusa arquivo faltando", out[-300:])

    for f in FALHAS:
        print("FALHOU  " + f)
    print("TESTES: %d ok, %d falhas (pasta temporária: %s)" % (len(OK), len(FALHAS), tmp))
    sys.exit(1 if FALHAS else 0)


if __name__ == "__main__":
    main()
