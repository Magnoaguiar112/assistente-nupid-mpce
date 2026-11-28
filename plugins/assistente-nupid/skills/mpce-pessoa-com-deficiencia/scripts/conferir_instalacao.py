#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Confere se a skill instalada está completa e idêntica ao pacote.

Uso:
    python3 conferir_instalacao.py [PASTA_DA_SKILL]

Sem argumento, confere a pasta da própria skill (a que contém esta pasta scripts/), onde quer
que ela esteja instalada. Compara cada arquivo com o MANIFESTO.json gravado pelo empacotador
(caminho e SHA-256) e lista o que falta, o que mudou e o que sobra.

Uma skill recriada só a partir do SKILL.md (por exemplo, pela proposta de skill de uma conversa)
chega sem references/, scripts/ e assets/: esta conferência mostra a falta, e a correção é
reinstalar o .zip completo em Personalizar > Skills (references/atualizacao.md, seção 2, item 5).

Sai com código 0 quando a instalação está completa e idêntica, 1 quando falta ou mudou algum
arquivo e 2 quando não há manifesto. Só biblioteca padrão.
"""
import hashlib
import json
import sys
from pathlib import Path

IGNORAR_PASTAS = {"__pycache__", "node_modules", ".git"}
IGNORAR_ARQUIVOS = {".DS_Store", "Thumbs.db"}


def conferir(pasta):
    man = pasta / "MANIFESTO.json"
    if not man.is_file():
        return None
    dados = json.loads(man.read_text(encoding="utf-8"))
    esperado = dados.get("arquivos", {})
    faltam, diferentes = [], []
    for rel, h in sorted(esperado.items()):
        p = pasta / rel
        if not p.is_file():
            faltam.append(rel)
        elif hashlib.sha256(p.read_bytes()).hexdigest() != h:
            diferentes.append(rel)
    presentes = set()
    for p in pasta.rglob("*"):
        rel = p.relative_to(pasta)
        if p.is_file() and not (set(rel.parts) & IGNORAR_PASTAS) and p.name not in IGNORAR_ARQUIVOS \
                and p.suffix != ".pyc" and rel.as_posix() != "MANIFESTO.json":
            presentes.add(rel.as_posix())
    sobram = sorted(presentes - set(esperado))
    return dados, faltam, diferentes, sobram


def main():
    pasta = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else Path(__file__).resolve().parent.parent
    r = conferir(pasta)
    if r is None:
        print("Sem MANIFESTO.json em %s: a instalação veio incompleta ou de um pacote anterior à versão 1.5.6. "
              "Reinstale o .zip completo em Personalizar > Skills." % pasta)
        sys.exit(2)
    dados, faltam, diferentes, sobram = r
    total = len(dados.get("arquivos", {})) + 1
    print("Skill %s, versão %s, em %s" % (dados.get("skill", pasta.name), dados.get("versao", "?"), pasta))
    if faltam:
        print("FALTAM %d arquivo(s):" % len(faltam))
        for f in faltam:
            print("  - " + f)
    if diferentes:
        print("DIFERENTES do pacote %d arquivo(s):" % len(diferentes))
        for f in diferentes:
            print("  - " + f)
    if sobram:
        print("A mais, fora do pacote (não impedem o uso): " + ", ".join(sobram))
    if faltam or diferentes:
        print("RESULTADO: instalação incompleta ou alterada. Remova a skill em Personalizar > Skills e envie "
              "de novo o arquivo %s.zip completo." % dados.get("skill", pasta.name))
        sys.exit(1)
    print("RESULTADO: instalação completa e idêntica ao pacote (%d arquivos conferidos)." % total)
    sys.exit(0)


if __name__ == "__main__":
    main()
