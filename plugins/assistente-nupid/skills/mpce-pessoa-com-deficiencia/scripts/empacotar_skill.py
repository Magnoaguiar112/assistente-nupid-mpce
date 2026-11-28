#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Valida e empacota a skill (para instalar ou atualizar).

Uso:
    python3 empacotar_skill.py PASTA_DA_SKILL [--saida PASTA] [--versao 1.0.1]
                               [--nota "o que mudou e a fonte conferida"]

Com --versao, atualiza metadata.versao e metadata.data no SKILL.md e acrescenta a
nota no topo do CHANGELOG.md. Gera dois arquivos com o mesmo conteúdo:
    <nome>.skill  para o botão "Salvar skill" (Save skill) no Claude;
    <nome>.zip    para o envio manual em Personalizar > Skills > Enviar skill.
O zip tem a pasta da skill no primeiro nível, como o Claude exige.
Antes de empacotar, roda os testes de regressão (scripts/testar_skill.py); se algum falhar, não
empacota nem muda a versão. --sem-testes pula essa etapa (só para diagnóstico).
Valida o cabeçalho do SKILL.md como o Claude.ai faz no envio: name igual ao nome da pasta e
description de até 200 caracteres, numa linha que o YAML aceite (sem ": " nem " #" fora de aspas).
Grava MANIFESTO.json (todos os arquivos, com o hash SHA-256 de cada um) e confere o pacote gerado
contra a pasta: depois de instalar, scripts/conferir_instalacao.py compara a skill instalada com
esse manifesto e diz se ela está completa e idêntica ao pacote.
Só usa a biblioteca padrão do Python.
"""
import argparse
import datetime
import hashlib
import json
import re
import sys
import zipfile
from pathlib import Path

IGNORAR_PASTAS = {"__pycache__", "node_modules", ".git"}
IGNORAR_ARQUIVOS = {".DS_Store", "Thumbs.db"}
MANIFESTO = "MANIFESTO.json"
LIMITE_DESCRICAO = 200  # Claude.ai (Personalizar > Skills); a especificação aceita 1024, o envio pelo Claude.ai não


def validar(pasta):
    erros = []
    skill_md = pasta / "SKILL.md"
    if not skill_md.exists():
        return ["SKILL.md não encontrado"]
    texto = skill_md.read_text(encoding="utf-8")
    m = re.match(r"^---\n(.*?)\n---", texto, re.S)
    if not m:
        return ["SKILL.md sem cabeçalho (frontmatter) entre linhas ---"]
    fm = m.group(1)
    nome = re.search(r"^name:\s*(.+)$", fm, re.M)
    desc = re.search(r"^description:\s*(.+)$", fm, re.M)
    if not nome:
        erros.append("falta name no cabeçalho")
    else:
        n = nome.group(1).strip().strip('"\'')
        if not re.fullmatch(r"[a-z0-9]+(-[a-z0-9]+)*", n) or len(n) > 64:
            erros.append("name deve ter só minúsculas, números e hífens (até 64)")
        if n != pasta.name:
            erros.append("a pasta (%s) deve ter o mesmo nome da skill (%s)" % (pasta.name, n))
    if not desc:
        erros.append("falta description no cabeçalho")
    else:
        bruto = desc.group(1).strip()
        d = bruto.strip('"\'')
        if len(d) > LIMITE_DESCRICAO:
            erros.append("description com %d caracteres (o Claude.ai aceita até %d no envio da skill)" % (len(d), LIMITE_DESCRICAO))
        if "<" in d or ">" in d:
            erros.append("description não pode ter os sinais < ou >")
        if not (bruto[:1] in "\"'" and bruto[-1:] == bruto[:1]):
            if ": " in bruto or " #" in bruto or bruto.endswith(":") or bruto[:1] in "!&*[]{}|>%@`,?-":
                erros.append("description inválida em YAML: sem aspas, não pode ter ': ' nem ' #' "
                             "(o Claude.ai recusa a skill); trocar o sinal ou pôr o texto entre aspas")
    extras = [p for p in pasta.rglob("SKILL.md") if p != skill_md and not (set(p.parts) & IGNORAR_PASTAS)]
    if extras:
        erros.append("há mais de um SKILL.md: %s" % ", ".join(str(p) for p in extras))
    return erros


def atualizar_versao(pasta, versao, nota):
    skill_md = pasta / "SKILL.md"
    texto = skill_md.read_text(encoding="utf-8")
    hoje = datetime.date.today().isoformat()
    texto, n1 = re.subn(r'(\n\s+versao:\s*)"?[^"\n]*"?', r'\g<1>"%s"' % versao, texto, count=1)
    texto, n2 = re.subn(r'(\n\s+data:\s*)"?[^"\n]*"?', r'\g<1>"%s"' % hoje, texto, count=1)
    if not (n1 and n2):
        print("Aviso: metadata.versao ou metadata.data não encontrados no SKILL.md", file=sys.stderr)
    skill_md.write_text(texto, encoding="utf-8")
    log = pasta / "CHANGELOG.md"
    antigo = log.read_text(encoding="utf-8") if log.exists() else "# Histórico de versões\n"
    cab, _, resto = antigo.partition("\n")
    entrada = "\n## %s (%s)\n\n%s\n" % (versao, hoje, nota or "Atualização sem nota.")
    log.write_text(cab + "\n" + entrada + resto, encoding="utf-8")


def listar(pasta):
    """Arquivos que vão no pacote, como (caminho, caminho relativo à pasta-mãe), sem o manifesto."""
    arquivos = []
    for p in sorted(pasta.rglob("*")):
        rel = p.relative_to(pasta.parent)
        if not p.is_file() or set(rel.parts) & IGNORAR_PASTAS or p.name in IGNORAR_ARQUIVOS or p.suffix == ".pyc":
            continue
        if len(rel.parts) > 1 and rel.parts[1] == "evals":
            continue
        if rel.parts[1:] == (MANIFESTO,):
            continue
        arquivos.append((p, rel))
    return arquivos


def versao_atual(pasta):
    m = re.search(r'\n\s+versao:\s*"?([^"\n]+)"?', (pasta / "SKILL.md").read_text(encoding="utf-8"))
    return m.group(1).strip() if m else ""


def gerar_manifesto(pasta):
    """Grava MANIFESTO.json na pasta da skill: cada arquivo do pacote com o SHA-256."""
    arquivos = listar(pasta)
    hashes = {rel.relative_to(rel.parts[0]).as_posix(): hashlib.sha256(p.read_bytes()).hexdigest()
              for p, rel in arquivos}
    dados = {
        "skill": pasta.name,
        "versao": versao_atual(pasta),
        "gerado_em": datetime.date.today().isoformat(),
        "total": len(hashes) + 1,
        "sobre": "Arquivos do pacote e o SHA-256 de cada um. Depois de instalar, rode "
                 "scripts/conferir_instalacao.py para confirmar que a skill instalada está completa e idêntica.",
        "arquivos": hashes,
    }
    (pasta / MANIFESTO).write_text(json.dumps(dados, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    return dados


def conferir_pacote(destino, pasta, dados):
    """Abre o zip gerado e confere: pasta no primeiro nível, SKILL.md, e cada arquivo igual ao do manifesto."""
    problemas = []
    with zipfile.ZipFile(destino) as z:
        nomes = [n for n in z.namelist() if not n.endswith("/")]
        if any(not n.startswith(pasta.name + "/") for n in nomes):
            problemas.append("há arquivo fora da pasta %s/ no primeiro nível" % pasta.name)
        if pasta.name + "/SKILL.md" not in nomes:
            problemas.append("falta %s/SKILL.md" % pasta.name)
        for rel, h in dados["arquivos"].items():
            n = pasta.name + "/" + rel
            if n not in nomes:
                problemas.append("falta no pacote: " + rel)
            elif hashlib.sha256(z.read(n)).hexdigest() != h:
                problemas.append("diferente no pacote: " + rel)
        if len(nomes) != dados["total"]:
            problemas.append("o pacote tem %d arquivos e o manifesto %d" % (len(nomes), dados["total"]))
    return problemas


def empacotar(pasta, saida):
    saida.mkdir(parents=True, exist_ok=True)
    dados = gerar_manifesto(pasta)
    arquivos = listar(pasta) + [(pasta / MANIFESTO, Path(pasta.name) / MANIFESTO)]
    gerados = []
    for ext in (".skill", ".zip"):
        destino = saida / (pasta.name + ext)
        with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
            for p, rel in arquivos:
                z.write(p, rel.as_posix())
        problemas = conferir_pacote(destino, pasta, dados)
        if problemas:
            destino.unlink()
            print("Pacote recusado na conferência:\n- " + "\n- ".join(problemas))
            sys.exit(1)
        gerados.append(destino)
    return gerados, len(arquivos)


def main():
    ap = argparse.ArgumentParser(description="Valida e empacota a skill.")
    ap.add_argument("pasta")
    ap.add_argument("--saida", default=".")
    ap.add_argument("--versao", default="")
    ap.add_argument("--nota", default="")
    ap.add_argument("--sem-testes", action="store_true", help="não roda os testes de regressão")
    a = ap.parse_args()
    pasta = Path(a.pasta).resolve()
    testes = pasta / "scripts" / "testar_skill.py"
    if testes.exists() and not a.sem_testes:
        import subprocess
        r = subprocess.run([sys.executable, str(testes), str(pasta)], capture_output=True, text=True)
        linhas = (r.stdout + r.stderr).strip().split("\n")
        print("\n".join(l for l in linhas if l.startswith(("FALHOU", "TESTES"))) or linhas[-1])
        if r.returncode != 0:
            print("Não empacotado: corrigir os testes que falharam (ou atualizar tests/esperado.json, se a mudança foi intencional).")
            sys.exit(1)
    if a.versao:
        atualizar_versao(pasta, a.versao, a.nota)
    erros = validar(pasta)
    if erros:
        print("Não empacotado. Corrigir:\n- " + "\n- ".join(erros))
        sys.exit(1)
    gerados, n = empacotar(pasta, Path(a.saida).resolve())
    print("Skill válida; %d arquivos empacotados e conferidos com o MANIFESTO.json:" % n)
    for g in gerados:
        print("  %s" % g)


if __name__ == "__main__":
    main()
