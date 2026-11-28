#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Grava dados do gabinete na skill (destinatário ou dia sem expediente) e gera o pacote novo.

Uso:
    python3 salvar_cadastro.py destinatario --chave sesa --tratamento "A Sua Excelência o(a) Senhor(a)"
        --cargo "Secretário(a) da Saúde do Estado do Ceará" --endereco "Av. ..., 600, Bairro"
        --cep "CEP 00000-000, Fortaleza/CE" [--email ...] --vocativo "Senhor(a) Secretário(a),"
        --fonte "site oficial consultado" [--trabalho PASTA] [--saida PASTA] [--sem-pacote] [--editar-aqui]

    python3 salvar_cadastro.py dia --data 2027-02-08 [--ate 2027-02-09] --tipo mpce|judicial|feriado
        --nome "Carnaval" --fonte "Portaria n. .../2027/SEGEP" [--confirmar-movel] [opções acima]

destinatario  inclui ou atualiza a linha de references/destinatarios.md (a chave é o que vai no
              comando ::destinatario @chave). Nunca cadastrar pessoa física.
dia           inclui em assets/calendario.json um dia (ou intervalo) sem expediente: mpce (ato da PGJ,
              vale para o prazo extrajudicial), judicial (portaria do TJCE) ou feriado (lei). Com
              --confirmar-movel, marca Carnaval ou Quinta-feira Santa do ano como confirmados pelo TJCE.

Como salvar_modelo.py: trabalha numa cópia da skill (a instalada é só leitura), sobe a versão no
último número e gera o .skill e o .zip. Só biblioteca padrão.
"""
import argparse
import datetime
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from salvar_modelo import gravavel, proxima_versao, versao_atual  # noqa: E402

COLUNAS = ["Chave", "Tratamento", "Cargo", "Endereço", "CEP e cidade", "E-mail", "Vocativo", "Conferido em", "Fonte"]


def copia_de_trabalho(a):
    origem = Path(__file__).resolve().parent.parent
    if a.editar_aqui:
        if not gravavel(origem):
            sys.exit("A pasta da skill não aceita gravação; rode sem --editar-aqui.")
        return origem
    pasta = Path(a.trabalho).resolve() / origem.name
    if not pasta.exists():
        shutil.copytree(origem, pasta, ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))
        for raiz, dirs, arqs in os.walk(pasta):
            for d in dirs:
                os.chmod(os.path.join(raiz, d), 0o755)
            for f in arqs:
                os.chmod(os.path.join(raiz, f), 0o644)
        print("Cópia de trabalho criada: %s" % pasta)
    else:
        print("Usando a cópia de trabalho existente: %s" % pasta)
    return pasta


def salvar_destinatario(pasta, a):
    if not re.fullmatch(r"[a-z0-9-]{2,30}", a.chave):
        sys.exit("Chave inválida: use letras minúsculas, números e hífen (ex.: sesa, ct-3).")
    arq = pasta / "references" / "destinatarios.md"
    linhas = arq.read_text(encoding="utf-8").rstrip("\n").split("\n")
    valores = [a.chave, a.tratamento, a.cargo, a.endereco, a.cep, a.email or "-", a.vocativo,
               datetime.date.today().strftime("%d/%m/%Y"), a.fonte]
    nova = "| " + " | ".join(v.replace("|", "/") for v in valores) + " |"
    existia = False
    for i, l in enumerate(linhas):
        if l.startswith("| %s |" % a.chave):
            linhas[i], existia = nova, True
            break
    if not existia:
        sep = next(i for i, l in enumerate(linhas) if re.match(r"^\|\s*-{3}", l))
        fim = sep + 1
        while fim < len(linhas) and linhas[fim].startswith("|"):
            fim += 1
        linhas.insert(fim, nova)
    arq.write_text("\n".join(linhas) + "\n", encoding="utf-8")
    print("Destinatário @%s %s em references/destinatarios.md" % (a.chave, "atualizado" if existia else "incluído"))
    return "Destinatário @%s %s no cadastro (%s)." % (a.chave, "atualizado" if existia else "incluído", a.cargo)


def salvar_dia(pasta, a):
    arq = pasta / "assets" / "calendario.json"
    cal = json.loads(arq.read_text(encoding="utf-8"))
    d0 = datetime.date.fromisoformat(a.data)
    ano = cal.setdefault("anos", {}).setdefault(str(d0.year), {"fonte": "", "confirmados": [], "feriado": [],
                                                                 "judicial": [], "mpce": []})
    if a.confirmar_movel:
        if a.data not in ano["confirmados"]:
            ano["confirmados"].append(a.data)
    else:
        item = {"data": a.data} if not a.ate else {"de": a.data, "ate": a.ate}
        item.update({"nome": a.nome, "fonte": a.fonte})
        lista = ano.setdefault(a.tipo, [])
        mesmo = [i for i, x in enumerate(lista)
                 if (x.get("data"), x.get("de"), x.get("ate")) == (item.get("data"), item.get("de"), item.get("ate"))]
        if mesmo:  # o mesmo dia já cadastrado: atualiza nome e fonte em vez de repetir
            lista[mesmo[0]] = item
        else:
            lista.append(item)
    ano["fonte"] = "; ".join(x for x in [ano.get("fonte", ""), a.fonte] if x)
    arq.write_text(json.dumps(cal, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print("Calendário atualizado: %s %s (%s)" % (a.data + (" a " + a.ate if a.ate else ""), a.nome, a.tipo))
    return "Calendário: %s %s (%s; %s)." % (a.data, a.nome, a.tipo, a.fonte)


def main():
    ap = argparse.ArgumentParser(description="Grava destinatário ou dia sem expediente na skill e reempacota.")
    sub = ap.add_subparsers(dest="oque", required=True)
    for nome in ("destinatario", "dia"):
        s = sub.add_parser(nome)
        s.add_argument("--trabalho", default="skill-trabalho")
        s.add_argument("--saida", default="pacote-skill")
        s.add_argument("--sem-pacote", action="store_true")
        s.add_argument("--editar-aqui", action="store_true")
        s.add_argument("--fonte", required=True)
        if nome == "destinatario":
            for c in ("--chave", "--tratamento", "--cargo", "--endereco", "--cep", "--vocativo"):
                s.add_argument(c, required=True)
            s.add_argument("--email", default="")
        else:
            s.add_argument("--data", required=True)
            s.add_argument("--ate", default="")
            s.add_argument("--tipo", choices=["mpce", "judicial", "feriado"], default="mpce")
            s.add_argument("--nome", required=True)
            s.add_argument("--confirmar-movel", action="store_true")
    a = ap.parse_args()
    pasta = copia_de_trabalho(a)
    nota = salvar_destinatario(pasta, a) if a.oque == "destinatario" else salvar_dia(pasta, a)
    if a.sem_pacote:
        return
    versao = proxima_versao(versao_atual(pasta / "SKILL.md"))
    r = subprocess.run([sys.executable, str(pasta / "scripts" / "empacotar_skill.py"), str(pasta),
                        "--saida", str(Path(a.saida).resolve()), "--versao", versao, "--nota", nota])
    if r.returncode != 0:
        sys.exit("O empacotador acusou erro; corrigir antes de entregar.")
    print("Versão da skill: %s" % versao)


if __name__ == "__main__":
    main()
