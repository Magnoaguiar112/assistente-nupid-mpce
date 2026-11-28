#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Revisão de minuta em Word: devolve o mesmo arquivo com controle de alterações e comentários.

Uso:
    python3 revisar_minuta.py minuta.docx [--saida "minuta (revisada).docx"]
                              [--autor "Assistente do Nupid"] [--publicacao] [--simples] [--sem-trocas]

O que faz, sem mexer na formatação nem no restante do texto:
- troca com controle de alterações (o Word mostra riscado e sublinhado, e o membro aceita ou
  recusa cada troca) os termos superados de troca segura: "portador(a) de deficiência" e
  "portador(a) de necessidades especiais" (por "pessoa com deficiência" ou, depois de
  substantivo, "com deficiência"), "Estatuto do Idoso", "pátrio poder" e "abrigamento";
  nunca dentro de aspas nem em citação recuada, porque texto citado não se reescreve;
- comenta cada achado do verificador (verificar_vicios.py) no trecho exato ou, se não der para
  localizar, no parágrafo inteiro: prazo sem base legal, dispositivo sem nota, vícios de escrita,
  dados pessoais em documento publicável (--publicacao, ou sozinho em aviso, edital, portaria e
  recomendação), linguagem simples (--simples) e pendências;
- os achados que não têm parágrafo (notas de rodapé, contagens) e o resumo vão num comentário no
  primeiro parágrafo.

Só python-docx e a biblioteca padrão.
"""
import argparse
import copy
import datetime
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import verificar_vicios as vv  # noqa: E402

try:
    import docx
except ImportError:
    import subprocess
    for extra in ([], ["--break-system-packages"]):
        if subprocess.run([sys.executable, "-m", "pip", "install", "-q", "python-docx"] + extra).returncode == 0:
            break
    import docx

from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT  # noqa: E402
from docx.opc.packuri import PackURI  # noqa: E402
from docx.opc.part import XmlPart  # noqa: E402
from docx.oxml import OxmlElement, parse_xml  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
FEMININO = {"o": "a", "os": "as", "do": "da", "dos": "das", "ao": "à", "aos": "às", "no": "na", "nos": "nas",
            "pelo": "pela", "pelos": "pelas", "um": "uma", "uns": "umas", "a": "a", "as": "as", "da": "da",
            "das": "das", "à": "à", "às": "às", "na": "na", "nas": "nas", "pela": "pela", "pelas": "pelas",
            "uma": "uma", "umas": "umas"}
RX_PORTADOR = re.compile(r"\b(?:(o|os|do|dos|ao|aos|no|nos|pelo|pelos|um|uns|a|as|da|das|à|às|na|nas|pela|pelas|uma|umas)\s+)?"
                         r"(portador(?:a|es|as)?) de (?:deficiência|necessidades especiais)\b", re.I)
TROCAS_SIMPLES = [(re.compile(r"\bEstatuto do Idoso\b"), "Estatuto da Pessoa Idosa"),
                  (re.compile(r"\bpátrio poder\b", re.I), "poder familiar"),
                  (re.compile(r"\babrigamento\b", re.I), "acolhimento institucional")]
ROTULOS_TROCADOS = ("termo superado", "termo superado na infância")
CONTADOR = {"rev": 5000}


# ------------------------------------------------------------------------------ texto e runs
def texto_par(p):
    return "".join(t.text or "" for t in p.iter(qn("w:t")))


def runs_simples(p):
    """Runs diretos do parágrafo com texto comum (sem campo, nota, desenho)."""
    out = []
    for r in p.findall(qn("w:r")):
        filhos = [c for c in r if c.tag != qn("w:rPr")]
        if filhos and all(c.tag == qn("w:t") for c in filhos):
            out.append(r)
    return out


def _rpr_chave(r):
    rpr = r.find(qn("w:rPr"))
    if rpr is None:
        return ""
    c = copy.deepcopy(rpr)
    for el in c.iter():
        for att in list(el.attrib):
            if "rsid" in att:
                del el.attrib[att]
    from lxml import etree
    return etree.tostring(c)


def juntar_runs(p):
    """Une runs vizinhos de mesma formatação, para que as frases fiquem contíguas."""
    filhos = list(p)
    k = 0
    while k < len(filhos) - 1:
        a, b = filhos[k], filhos[k + 1]
        if (a.tag == qn("w:r") and b.tag == qn("w:r") and a in runs_simples(p) and b in runs_simples(p)
                and _rpr_chave(a) == _rpr_chave(b)):
            ta = "".join(t.text or "" for t in a.findall(qn("w:t")))
            tb = "".join(t.text or "" for t in b.findall(qn("w:t")))
            for t in a.findall(qn("w:t")):
                a.remove(t)
            novo = OxmlElement("w:t")
            novo.set(qn("xml:space"), "preserve")
            novo.text = ta + tb
            a.append(novo)
            p.remove(b)
            filhos = list(p)
            continue
        k += 1


def _texto_run(r):
    return "".join(t.text or "" for t in r.findall(qn("w:t")))


def _set_texto(r, s):
    for t in r.findall(qn("w:t")):
        r.remove(t)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = s
    r.append(t)


def dividir(r, k):
    """Divide o run na posição k; devolve o run da direita (o da esquerda é o próprio r)."""
    s = _texto_run(r)
    if k <= 0 or k >= len(s):
        return None
    direita = copy.deepcopy(r)
    _set_texto(r, s[:k])
    _set_texto(direita, s[k:])
    r.addnext(direita)
    return direita


def cobrir(p, ini, fim):
    """Runs que cobrem exatamente o intervalo [ini, fim) do texto dos runs simples do parágrafo."""
    pos, alvo = 0, []
    for r in runs_simples(p):
        s = _texto_run(r)
        a, b = pos, pos + len(s)
        pos = b
        if b <= ini or a >= fim:
            continue
        if a < ini:
            r2 = dividir(r, ini - a)
            r, a = r2, ini
        if b > fim:
            dividir(r, fim - a)
        alvo.append(r)
    return alvo


def texto_runs(p):
    return "".join(_texto_run(r) for r in runs_simples(p))


# ------------------------------------------------------------------------------ alterações controladas
def _autoria(el, autor, data):
    CONTADOR["rev"] += 1
    el.set(qn("w:id"), str(CONTADOR["rev"]))
    el.set(qn("w:author"), autor)
    el.set(qn("w:date"), data)


def trocar(p, ini, fim, novo, autor, data):
    runs = cobrir(p, ini, fim)
    if not runs:
        return False
    d = OxmlElement("w:del")
    _autoria(d, autor, data)
    for r in runs:
        rc = copy.deepcopy(r)
        for t in rc.findall(qn("w:t")):
            dt = OxmlElement("w:delText")
            dt.set(qn("xml:space"), "preserve")
            dt.text = t.text
            t.addprevious(dt)
            rc.remove(t)
        d.append(rc)
    i = OxmlElement("w:ins")
    _autoria(i, autor, data)
    ri = copy.deepcopy(runs[0])
    _set_texto(ri, novo)
    i.append(ri)
    runs[0].addprevious(d)
    d.addnext(i)
    for r in runs:
        p.remove(r)
    return True


def fora_de_aspas(texto, ini):
    """Verdadeiro se a posição não está dentro de um trecho entre aspas."""
    for m in vv.RX_ASPAS.finditer(texto):
        if m.start() <= ini < m.end():
            return False
    return True


def aplicar_trocas(p, autor, data):
    """Trocas seguras de termos superados, da direita para a esquerda (as posições não mudam)."""
    feitas = []
    s = texto_runs(p)
    achados = []
    for m in RX_PORTADOR.finditer(s):
        art, port = m.group(1), m.group(2).lower()
        plural = port.endswith("es") or port.endswith("as")
        if art:
            novo = "%s %s com deficiência" % (FEMININO.get(art.lower(), art), "pessoas" if plural else "pessoa")
            if art[0].isupper():
                novo = novo[0].upper() + novo[1:]
        else:
            novo = "com deficiência"
        achados.append((m.start(), m.end(), novo, m.group(0)))
    for rx, novo in TROCAS_SIMPLES:
        for m in rx.finditer(s):
            achados.append((m.start(), m.end(), novo, m.group(0)))
    for ini, fim, novo, velho in sorted(achados, reverse=True):
        if fora_de_aspas(s, ini) and trocar(p, ini, fim, novo, autor, data):
            feitas.append((velho, novo))
    return feitas


# ------------------------------------------------------------------------------ comentários
def parte_comentarios(doc):
    for rel in doc.part.rels.values():
        if rel.reltype == RT.COMMENTS and not rel.is_external:
            parte = rel.target_part
            if not hasattr(parte, "element"):
                parte._element = parse_xml(parte.blob)
                parte.__class__ = type("PartComentarios", (XmlPart,), {})
            return parte
    xml = '<w:comments xmlns:w="%s"/>' % NS_W
    parte = XmlPart(PackURI("/word/comments.xml"), CT.WML_COMMENTS, parse_xml(xml), doc.part.package)
    doc.part.relate_to(parte, RT.COMMENTS)
    return parte


def comentar(doc, p, texto, autor, data, ini=None, fim=None):
    parte = parte_comentarios(doc)
    raiz = parte.element
    ids = [int(c.get(qn("w:id"))) for c in raiz.findall(qn("w:comment"))]
    cid = str(max(ids + [-1]) + 1)
    c = OxmlElement("w:comment")
    c.set(qn("w:id"), cid)
    c.set(qn("w:author"), autor)
    c.set(qn("w:date"), data)
    c.set(qn("w:initials"), "".join(w[0] for w in autor.split()[:2]).upper() or "AN")
    for k, linha in enumerate(texto.split("\n")):
        cp = OxmlElement("w:p")
        if k == 0:
            r0 = OxmlElement("w:r")
            r0.append(OxmlElement("w:annotationRef"))
            cp.append(r0)
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = linha
        r.append(t)
        cp.append(r)
        c.append(cp)
    raiz.append(c)
    runs = cobrir(p, ini, fim) if ini is not None else []
    inicio = OxmlElement("w:commentRangeStart")
    inicio.set(qn("w:id"), cid)
    final = OxmlElement("w:commentRangeEnd")
    final.set(qn("w:id"), cid)
    ref = OxmlElement("w:r")
    cr = OxmlElement("w:commentReference")
    cr.set(qn("w:id"), cid)
    ref.append(cr)
    if runs:
        runs[0].addprevious(inicio)
        runs[-1].addnext(final)
    else:
        ppr = p.find(qn("w:pPr"))
        if ppr is not None:
            ppr.addnext(inicio)
        else:
            p.insert(0, inicio)
        p.append(final)
    final.addnext(ref)


# ------------------------------------------------------------------------------ principal
def itens_do_documento(doc):
    """Os mesmos itens que o verificador lê, com o parágrafo de cada um."""
    itens, pars, ementa = [], [], False
    for p in doc.element.body.iter(qn("w:p")):
        texto = texto_par(p).strip()
        texto += "".join(" [^%s]" % r.get(qn("w:id")) for r in p.iter(qn("w:footnoteReference")))
        quebra = p.find(qn("w:pPr") + "/" + qn("w:sectPr")) is not None
        if texto.strip():
            ind = p.find(qn("w:pPr") + "/" + qn("w:ind"))
            esq = int(ind.get(qn("w:left")) or ind.get(qn("w:start")) or 0) if ind is not None else 0
            if re.match(r"^EMENTA DA PETI", texto):
                ementa = True
            itens.append((vv.classificar(texto.strip(), esq, ementa), texto.strip()))
            pars.append(p)
        if quebra:
            itens.append(("separador", ""))
            pars.append(None)
    for rel in doc.part.rels.values():
        if rel.reltype == RT.FOOTNOTES and not rel.is_external:
            raiz = rel.target_part.element if hasattr(rel.target_part, "element") else parse_xml(rel.target_part.blob)
            for fn in raiz.findall(qn("w:footnote")):
                if int(fn.get(qn("w:id")) or 0) > 0:
                    t = " ".join(texto_par(pp).strip() for pp in fn.findall(qn("w:p"))).strip()
                    itens.append(("nota", "[^%s]: %s" % (fn.get(qn("w:id")), t)))
                    pars.append(None)
    return itens, pars


def main():
    ap = argparse.ArgumentParser(description="Revisão de minuta com controle de alterações e comentários.")
    ap.add_argument("entrada")
    ap.add_argument("--saida", default="")
    ap.add_argument("--autor", default="Assistente do Nupid")
    ap.add_argument("--publicacao", action="store_true")
    ap.add_argument("--simples", action="store_true")
    ap.add_argument("--sem-trocas", action="store_true", help="só comentários, sem controle de alterações")
    a = ap.parse_args()
    saida = a.saida or re.sub(r"\.docx$", "", a.entrada, flags=re.I) + " (revisada).docx"
    doc = docx.Document(a.entrada)
    data = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    for p in doc.element.body.iter(qn("w:p")):
        juntar_runs(p)
    itens, pars = itens_do_documento(doc)
    achados, _ = vv.verificar_itens(itens, publicacao=a.publicacao, simples=True if a.simples else None)

    trocas = []
    trocou_em = set()
    if not a.sem_trocas:
        for (k, t), p in zip(itens, pars):
            if p is None or k == "bloco":
                continue
            feitas = aplicar_trocas(p, a.autor, data)
            if feitas:
                trocas += feitas
                trocou_em.add(id(p))

    gerais, n_coment, resolvidos = [], 0, 0
    ordem = {"ERRO": 0, "PENDÊNCIA": 1, "AVISO": 2, "INFO": 3}
    for nivel, rot, trecho, ori, i, alvo in sorted(achados, key=lambda x: ordem[x[0]]):
        p = pars[i] if i is not None and i < len(pars) else None
        if p is not None and rot in ROTULOS_TROCADOS and id(p) in trocou_em:
            resolvidos += 1
            continue  # já resolvido no controle de alterações
        if p is None:
            gerais.append("[%s] %s: %s (%s)" % (nivel, rot, trecho[:80], ori))
            continue
        texto = "[%s] %s: %s" % (nivel, rot, ori)
        ini = fim = None
        if alvo:
            s = texto_runs(p)
            k = s.find(alvo)
            if k >= 0:
                ini, fim = k, k + len(alvo)
        comentar(doc, p, texto, a.autor, data, ini, fim)
        n_coment += 1
    cont = {}
    for x in achados:
        cont[x[0]] = cont.get(x[0], 0) + 1
    resumo = ("Revisão automática (verificar_vicios.py): %d erros, %d pendências, %d avisos, %d informações; "
              "%d trocas em controle de alterações (%d achados já resolvidos por elas). Aceite ou recuse cada troca e "
              "apague os comentários resolvidos."
              % (cont.get("ERRO", 0), cont.get("PENDÊNCIA", 0), cont.get("AVISO", 0), cont.get("INFO", 0), len(trocas),
                 resolvidos))
    primeiro = next((p for p in pars if p is not None), None)
    if primeiro is not None:
        comentar(doc, primeiro, "\n".join([resumo] + gerais), a.autor, data)
    doc.save(saida)
    print("Revisão gerada: %s" % saida)
    print("Trocas em controle de alterações: %d%s" % (len(trocas), "" if not trocas else " (" + "; ".join(
        "%s -> %s" % t for t in trocas[:8]) + (" ..." if len(trocas) > 8 else "") + ")"))
    print("Comentários: %d no texto e 1 de resumo (%d achados gerais)" % (n_coment, len(gerais)))


if __name__ == "__main__":
    main()
