#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Salva um modelo do gabinete dentro da skill e gera o pacote novo para instalar.

Uso:
    python3 salvar_modelo.py MODELO.md --nome "ACP - vaga em residência inclusiva"
        --quando "adulto com deficiência sem retaguarda familiar e sem vaga na rede"
        [--trabalho PASTA_DE_TRABALHO] [--saida PASTA_DO_PACOTE] [--sem-pacote] [--editar-aqui]

O que faz:
1. Copia a skill em que está este script para PASTA_DE_TRABALHO/<nome da skill>, ou
   reaproveita a cópia que já estiver lá, de modo que vários modelos da mesma conversa saem
   no mesmo pacote. A skill instalada na conta é cache de leitura e nunca é editada no lugar;
   --editar-aqui grava na própria pasta, e só serve para a cópia-mestre do autor.
2. Grava o modelo em references/modelos-do-gabinete/<nome-sem-acento>.md (se o modelo já
   existir, a versão nova substitui a anterior) e atualiza o índice da pasta.
3. Sobe a versão da skill no último número e gera o .skill e o .zip com o empacotador.

O modelo é escrito no formato do gerador de Word, com a ficha no topo em linhas que começam
com %% e campos <<...>> no lugar dos dados do caso. Só usa a biblioteca padrão do Python.
"""
import argparse
import datetime
import os
import re
import shutil
import subprocess
import sys
import unicodedata
from pathlib import Path

CABECALHO_INDICE = """# Modelos do gabinete

Modelos aprovados pela Promotoria e salvos na skill. Antes de redigir, procure aqui um modelo para o caso; se houver, parta dele, conferindo de novo a vigência das normas e trocando os campos <<...>> pelos dados dos autos. Como criar e salvar um modelo: SKILL.md, seção 4.2.

| Modelo | Use quando | Arquivo | Salvo em |
|---|---|---|---|"""
SEM_MODELOS = "Nenhum modelo salvo ainda."


def slug(texto):
    t = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode()
    t = re.sub(r"[^a-zA-Z0-9]+", "-", t).strip("-").lower()
    return t[:60] or "modelo"


def gravavel(pasta):
    teste = pasta / ".teste-de-escrita"
    try:
        teste.write_text("x", encoding="utf-8")
        teste.unlink()
        return True
    except OSError:
        return False


def versao_atual(skill_md):
    m = re.search(r'\n\s+versao:\s*"?([0-9]+(?:\.[0-9]+){0,2})"?', skill_md.read_text(encoding="utf-8"))
    return m.group(1) if m else "1.0.0"


def proxima_versao(v):
    partes = [int(x) for x in v.split(".")]
    partes += [0] * (3 - len(partes))
    partes[2] += 1
    return "%d.%d.%d" % tuple(partes[:3])


def atualizar_indice(indice, nome, quando, arquivo):
    texto = indice.read_text(encoding="utf-8") if indice.exists() else CABECALHO_INDICE + "\n\n" + SEM_MODELOS + "\n"
    linhas = [l for l in texto.rstrip("\n").split("\n") if l.strip() != SEM_MODELOS]
    nova = "| %s | %s | %s | %s |" % (nome.replace("|", "/"), quando.replace("|", "/"), arquivo,
                                      datetime.date.today().strftime("%d/%m/%Y"))
    linhas = [l for l in linhas if not (l.startswith("|") and "| %s |" % arquivo in l)]
    sep = next((i for i, l in enumerate(linhas) if re.match(r"^\|\s*-{3,}", l)), None)
    if sep is None:
        linhas = CABECALHO_INDICE.split("\n")
        sep = len(linhas) - 1
    fim = sep + 1
    while fim < len(linhas) and linhas[fim].startswith("|"):
        fim += 1
    linhas.insert(fim, nova)
    indice.write_text("\n".join(linhas).rstrip("\n") + "\n", encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description="Salva um modelo do gabinete na skill e reempacota.")
    ap.add_argument("modelo", help="arquivo .md do modelo, no formato do gerador de Word")
    ap.add_argument("--nome", required=True, help="nome do modelo, como aparecerá no índice")
    ap.add_argument("--quando", required=True, help="em que caso usar o modelo, em uma linha")
    ap.add_argument("--trabalho", default="skill-trabalho", help="pasta da cópia editável da skill")
    ap.add_argument("--saida", default="pacote-skill", help="pasta onde ficam o .skill e o .zip")
    ap.add_argument("--sem-pacote", action="store_true", help="só grava o modelo, sem empacotar")
    ap.add_argument("--editar-aqui", action="store_true",
                    help="grava na própria pasta do script (só na cópia-mestre do autor, nunca na skill instalada)")
    a = ap.parse_args()

    modelo = Path(a.modelo).resolve()
    if not modelo.is_file():
        sys.exit("Modelo não encontrado: %s" % modelo)
    origem = Path(__file__).resolve().parent.parent
    if a.editar_aqui:
        if not gravavel(origem):
            sys.exit("A pasta da skill não aceita gravação; rode sem --editar-aqui.")
        pasta = origem
    else:  # a skill instalada é cache de leitura: o trabalho é feito numa cópia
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

    biblioteca = pasta / "references" / "modelos-do-gabinete"
    biblioteca.mkdir(parents=True, exist_ok=True)
    arquivo = biblioteca / (slug(a.nome) + ".md")
    existia = arquivo.exists()
    shutil.copyfile(modelo, arquivo)
    atualizar_indice(biblioteca / "indice.md", a.nome, a.quando, arquivo.name)
    print("Modelo %s: references/modelos-do-gabinete/%s" % ("atualizado" if existia else "salvo", arquivo.name))

    if a.sem_pacote:
        return
    versao = proxima_versao(versao_atual(pasta / "SKILL.md"))
    nota = "Modelo do gabinete %s: %s (references/modelos-do-gabinete/%s)." % (
        "atualizado" if existia else "incluído", a.nome, arquivo.name)
    r = subprocess.run([sys.executable, str(pasta / "scripts" / "empacotar_skill.py"), str(pasta),
                        "--saida", str(Path(a.saida).resolve()), "--versao", versao, "--nota", nota])
    if r.returncode != 0:
        sys.exit("O empacotador acusou erro; corrigir antes de entregar.")
    print("Versão da skill: %s" % versao)


if __name__ == "__main__":
    main()
