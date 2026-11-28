#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Gera o Word de um documento do MP no padrão da Promotoria (modelo da 18ª PmJ de Fortaleza).

Uso:
    python3 gerar_docx.py minuta.md minuta.docx [--timbre assets/timbre-judicial.docx]
                          [--orgao "18ª Promotoria de Justiça de Fortaleza"] [--fonte "Times New Roman"]
                          [--numerar] [--margem 2.0] [--acessivel] [--cadastro references/destinatarios.md]

Timbres (pasta assets/ da skill):
    timbre-judicial.docx       peças judiciais (ação, parecer, manifestação, denúncia, recurso)
    timbre-extrajudicial.docx  documentos do procedimento (despacho, portaria, ofício, termo,
                               recomendação, promoção de arquivamento, relatório)
Sem --timbre, o cabeçalho traz só o nome da instituição e o órgão (--orgao).

Marcação do texto de entrada (uma linha em branco separa os parágrafos):
    # DESPACHO                     título de folha: centralizado, negrito
    ## I. DOS FATOS                capítulo: negrito, caixa alta, à esquerda
    ### III.1 DA RESIDÊNCIA ...    subcapítulo: caixa alta, sem negrito
    texto corrido                  corpo: justificado, 1,5, recuo de 1,5 cm, 12 pt depois
    > linha                        bloco recuado (citação de lei ou julgado): 4 cm, fonte 10,
                                   espaçamento simples; cada linha com > é um parágrafo
    **negrito** e *itálico*        dentro de qualquer linha
    - item                         item de lista (só em relatório interno)
    | a | b |                      tabela (lista de expedientes, quadro de análise)
    ::destinatario                 as linhas seguintes, até a linha em branco, formam o
                                   endereçamento do ofício (tratamento, nome ou cargo,
                                   endereço): à esquerda, espaçamento simples
    ::destinatario @chave          endereçamento tirado do cadastro de destinatários
                                   (references/destinatarios.md, coluna Chave); linhas
                                   escritas logo abaixo entram depois do cadastro
    ::assunto TEXTO                linha de assunto do ofício: "Assunto:" em negrito e o texto,
                                   à esquerda, com espaço depois (antes do vocativo)
    ::instrucao TEXTO              orientação ao gabinete no topo de expediente condicional:
                                   sai em itálico, precedida de "Instrução ao gabinete (apagar
                                   antes de expedir):", com espaço depois; o verificador a
                                   lista como pendência até ser apagada
    ::nova-folha                   o que vem depois começa em folha nova, numa seção própria
                                   (as notas de rodapé recomeçam do 1); uso exclusivo para
                                   separar um expediente do outro no arquivo de expedientes
    ::enderecamento TEXTO          endereçamento ao juízo: negrito, sem recuo, com o espaço
                                   em branco que o modelo deixa antes do preâmbulo
    ::recuo TEXTO                  parágrafo recuado 4 cm em fonte 12 (qualificação das partes)
    ::esquerda TEXTO               parágrafo à esquerda, sem recuo (cabeçalho de procedimento)
    ::direita TEXTO / ::centro TEXTO
    ::assinatura                   as linhas seguintes, até a linha em branco, formam o fecho:
                                   a linha de local e data recuada 3 cm; nome e cargo em
                                   negrito, centralizados; "Assinado..." em itálico; tudo
                                   junto, sem ficar sozinho na página
    %% texto                       ficha do modelo do gabinete (não sai no Word)
    ::ementa                       título EMENTA DA PETIÇÃO; o que vier depois sai em
                                   espaçamento simples, sem recuo (sem quebra de página)
    texto[^cpp600]                 chamada de nota de rodapé (número automático, na ordem)
    [^cpp600]: CPP, art. 600: "texto conferido". [https://link-oficial]
                                   definição da nota, em linha própria e em qualquer ponto
                                   do arquivo; sai em Times 10, com o link clicável em linha
                                   própria. Uso: dispositivo citado sem transcrição no corpo
                                   (texto conferido na fonte oficial e link para conferência);
                                   **negrito** na nota destaca o trecho que fundamenta o texto
                                   (prazo, dever, sanção), com "(grifei)" ao final

Margens: esquerda e direita de 2 cm (padrão do gabinete; --margem muda).
Versão acessível (--acessivel), para a própria pessoa com deficiência ou a família (Lei
15.263/2025, art. 5º, XVII; Lei 13.146/2015, art. 3º, V): Arial, corpo 16, texto alinhado à
esquerda, sem recuo de primeira linha, espaçamento 1,5, títulos com nível de estrutura, idioma
e título do documento definidos, texto alternativo no timbre; as notas de rodapé saem do corpo
e viram a lista "ONDE ESTÁ NA LEI" depois da assinatura, com o texto e o link de cada norma.
Expedientes (texto com ::destinatario ou ::nova-folha, ou --expediente): corpo em espaçamento
simples, com 12 pt entre parágrafos e recuo de 1,5 cm, como o modelo de ofício do gabinete.
Não há quebra de página dentro de um documento: o padrão da Promotoria é texto corrido do
começo ao fim. A única exceção é ::nova-folha, entre um expediente e outro.
"""
import argparse
import re
import subprocess
import sys

try:
    import docx  # python-docx
except ImportError:  # instala no ambiente de trabalho, se faltar
    for extra in ([], ["--break-system-packages"]):
        r = subprocess.run([sys.executable, "-m", "pip", "install", "-q", "python-docx"] + extra)
        if r.returncode == 0:
            break
    import docx

from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

FONTE = "Times New Roman"
RX_DATA = re.compile(r"<<\s*Data|\b\d{1,2}º? de [a-zç]+ de \d{4}\b|\b\d{1,2}/\d{1,2}/\d{4}\b", re.I)
MESES = ("janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro",
         "outubro", "novembro", "dezembro")


def data_extenso(d):
    """Data por extenso, como no fecho do gabinete: 1º de dezembro de 2026, 28 de novembro de 2026."""
    return "%s de %s de %d" % ("1º" if d.day == 1 else str(d.day), MESES[d.month - 1], d.year)
RX_DEF_NOTA = re.compile(r"^\[\^([^\]\s]+)\]:\s*(.+)$")
RX_CHAMADA = re.compile(r"(\[\^[^\]\s]+\])")
RX_CHAMADA_SIMPLES = re.compile(r"\[\^([^\]\s]+)\]")
USADAS_DOC = set()  # notas já chamadas no expediente atual (zera a cada ::nova-folha)
EXPEDIENTE = [False]  # ofício, notificação e demais expedientes: corpo em espaçamento simples
CADASTRO = [None]     # caminho do cadastro de destinatários (references/destinatarios.md)
NOTAS = {}          # chave -> texto da definição
NOTAS_USADAS = []   # chaves na ordem em que aparecem
LISTADAS = []       # versão acessível: normas que foram para a lista ONDE ESTÁ NA LEI
NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


# --------------------------------------------------------------------------- utilidades
def fonte_run(run, tamanho=12, negrito=None, italico=None):
    run.font.name = FONTE
    run.font.size = Pt(tamanho)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for att in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(att), FONTE)
    if negrito is not None:
        run.bold = negrito
    if italico is not None:
        run.italic = italico


def _run_el(texto, tamanho, negrito=False, italico=False, sobrescrito=False):
    """Run em XML puro (usado nas notas de rodapé, que ficam fora do corpo)."""
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    if sobrescrito:
        rs = OxmlElement("w:rStyle")
        rs.set(qn("w:val"), "FootnoteReference")
        rpr.append(rs)
    rf = OxmlElement("w:rFonts")
    for att in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(att), FONTE)
    rpr.append(rf)
    if negrito:
        rpr.append(OxmlElement("w:b"))
    if italico:
        rpr.append(OxmlElement("w:i"))
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(tamanho * 2)))
    rpr.append(sz)
    if sobrescrito:
        va = OxmlElement("w:vertAlign")
        va.set(qn("w:val"), "superscript")
        rpr.append(va)
    run.append(rpr)
    if texto is not None:
        tx = OxmlElement("w:t")
        tx.set(qn("xml:space"), "preserve")
        tx.text = texto
        run.append(tx)
    return run


def _hiperlink_el(parte, url, tamanho):
    """Elemento w:hyperlink com o relacionamento criado na parte certa (corpo ou notas)."""
    r_id = parte.relate_to(url, RT.HYPERLINK, is_external=True)
    h = OxmlElement("w:hyperlink")
    h.set(qn("r:id"), r_id)
    h.append(_run_el(url, tamanho))
    return h


def hiperlink(par, url, tamanho):
    """Link clicável com o próprio endereço como texto, sem cor (padrão do modelo)."""
    par._p.append(_hiperlink_el(par.part, url, tamanho))


# --------------------------------------------------------------------------- notas de rodapé
def extrair_notas(texto):
    """Separa as definições [^chave]: texto do restante do documento."""
    linhas = []
    for linha in texto.split("\n"):
        m = RX_DEF_NOTA.match(linha.strip())
        if m:
            if m.group(1) in NOTAS:
                print("Aviso: a nota [^%s] foi definida duas vezes; vale a última." % m.group(1), file=sys.stderr)
            NOTAS[m.group(1)] = m.group(2).strip()
        else:
            linhas.append(linha)
    return "\n".join(linhas)


def _sucessores_footnotePr():
    return [qn("w:" + t) for t in ("endnotePr", "compat", "docVars", "rsids", "mathPr", "attachedSchema",
                                   "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats",
                                   "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown",
                                   "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags",
                                   "decimalSymbol", "listSeparator")]


def parte_notas(parte_doc):
    """Devolve a parte footnotes.xml, criando-a (com os separadores) na primeira nota."""
    for rel in parte_doc.rels.values():
        if rel.reltype == RT.FOOTNOTES and not rel.is_external:
            return rel.target_part
    xml = ('<w:footnotes xmlns:w="%s" xmlns:r="%s">'
           '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" '
           'w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>'
           '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" '
           'w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
           '</w:footnotes>') % (NS_W, NS_R)
    parte = XmlPart(PackURI("/word/footnotes.xml"), CT.WML_FOOTNOTES, parse_xml(xml), parte_doc.package)
    parte_doc.relate_to(parte, RT.FOOTNOTES)
    # estilos padrão do Word para a chamada (sobrescrita) e o texto da nota (10 pt)
    estilos = parte_doc.styles.element
    ids = {s.get(qn("w:styleId")) for s in estilos.findall(qn("w:style"))}
    if "FootnoteReference" not in ids:
        estilos.append(parse_xml(
            '<w:style xmlns:w="%s" w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/>'
            '<w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>' % NS_W))
    if "FootnoteText" not in ids:
        estilos.append(parse_xml(
            '<w:style xmlns:w="%s" w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/>'
            '<w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="40" '
            'w:line="240" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/>'
            '</w:rPr></w:style>' % NS_W))
    # as configurações apontam os separadores, como faz o Word
    cfg = parte_doc.settings.element if hasattr(parte_doc, "settings") else None
    if cfg is not None and cfg.find(qn("w:footnotePr")) is None:
        fpr = OxmlElement("w:footnotePr")
        for i in ("-1", "0"):
            f = OxmlElement("w:footnote")
            f.set(qn("w:id"), i)
            fpr.append(f)
        alvo = next((c for c in cfg if c.tag in _sucessores_footnotePr()), None)
        if alvo is not None:
            alvo.addprevious(fpr)
        else:
            cfg.append(fpr)
    return parte


def _par_nota(alinhamento, recuo_esq=0):
    p = OxmlElement("w:p")
    ppr = OxmlElement("w:pPr")
    ps = OxmlElement("w:pStyle")
    ps.set(qn("w:val"), "FootnoteText")
    ppr.append(ps)
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:before"), "0")
    sp.set(qn("w:after"), "40")
    sp.set(qn("w:line"), "240")
    sp.set(qn("w:lineRule"), "auto")
    ppr.append(sp)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), alinhamento)
    ppr.append(jc)
    p.append(ppr)
    return p


def _runs_formatados(texto, tamanho):
    out = []
    for parte in re.split(r"(\*\*[^*]+\*\*|\*[^*\s][^*]*\*)", texto):
        if not parte:
            continue
        if parte.startswith("**") and parte.endswith("**") and len(parte) > 4:
            out.append(_run_el(parte[2:-2], tamanho, negrito=True))
        elif parte.startswith("*") and parte.endswith("*") and len(parte) > 2:
            out.append(_run_el(parte[1:-1], tamanho, italico=True))
        else:
            out.append(_run_el(parte, tamanho))
    return out


def nota(par, chave, tamanho):
    """Chamada de nota no corpo e a nota correspondente em footnotes.xml."""
    texto = NOTAS.get(chave)
    if texto is None:
        print("Aviso: chamada [^%s] sem definição; ficou marcada no texto." % chave, file=sys.stderr)
        fonte_run(par.add_run("[CONFERIR nota %s]" % chave), tamanho)
        return
    if chave in USADAS_DOC:
        print("Aviso: a nota [^%s] foi chamada mais de uma vez; a regra é nota só na primeira menção." % chave,
              file=sys.stderr)
    USADAS_DOC.add(chave)
    NOTAS_USADAS.append(chave)
    parte = parte_notas(par.part)
    raiz = parte.element
    nid = str(max([int(f.get(qn("w:id"))) for f in raiz.findall(qn("w:footnote"))] + [0]) + 1)
    fn = OxmlElement("w:footnote")
    fn.set(qn("w:id"), nid)
    links = re.findall(r"\[(https?://[^\]\s]+)\]", texto)
    principal = re.sub(r"\s*\[https?://[^\]\s]+\]\s*", " ", texto).strip()
    p = _par_nota("both")
    ref = _run_el(None, 10, sobrescrito=True)
    ref.append(OxmlElement("w:footnoteRef"))
    p.append(ref)
    p.append(_run_el(" ", 10))
    for r in _runs_formatados(principal, 10):
        p.append(r)
    fn.append(p)
    for url in links:  # o link vai em linha própria, alinhado à esquerda
        pl = _par_nota("left")
        pl.append(_run_el("[", 10))
        pl.append(_hiperlink_el(parte, url, 10))
        pl.append(_run_el("]", 10))
        fn.append(pl)
    raiz.append(fn)
    chamada = _run_el(None, tamanho, sobrescrito=True)
    fr = OxmlElement("w:footnoteReference")
    fr.set(qn("w:id"), nid)
    chamada.append(fr)
    par._p.append(chamada)


def inline(par, texto, tamanho=12, negrito_base=False, italico_base=False):
    """Escreve o texto no parágrafo, tratando **negrito**, *itálico*, [https://link] e [^nota]."""
    if "[^" in texto:
        for pedaco in RX_CHAMADA.split(texto):
            m = re.fullmatch(r"\[\^([^\]\s]+)\]", pedaco)
            if m:
                nota(par, m.group(1), tamanho)
            elif pedaco:
                inline(par, pedaco, tamanho, negrito_base, italico_base)
        return
    pedacos = re.split(r"\[(https?://[^\]\s]+)\]", texto)
    if len(pedacos) > 1:
        for k, pedaco in enumerate(pedacos):
            if k % 2:  # endereço
                fonte_run(par.add_run("["), tamanho)
                hiperlink(par, pedaco, tamanho)
                fonte_run(par.add_run("]"), tamanho)
            elif pedaco:
                inline(par, pedaco, tamanho, negrito_base, italico_base)
        return
    for parte in re.split(r"(\*\*[^*]+\*\*|\*[^*\s][^*]*\*)", texto):
        if not parte:
            continue
        if parte.startswith("**") and parte.endswith("**") and len(parte) > 4:
            fonte_run(par.add_run(parte[2:-2]), tamanho, negrito=True, italico=italico_base or None)
        elif parte.startswith("*") and parte.endswith("*") and len(parte) > 2:
            fonte_run(par.add_run(parte[1:-1]), tamanho, negrito=negrito_base or None, italico=True)
        else:
            fonte_run(par.add_run(parte), tamanho, negrito=negrito_base or None, italico=italico_base or None)


def formato(par, alinhamento=WD_ALIGN_PARAGRAPH.JUSTIFY, recuo_1a=1.5, esquerda=0.0,
            entrelinhas=1.5, antes=0, depois=12, junto_prox=False, inteiro=False):
    pf = par.paragraph_format
    pf.alignment = alinhamento
    pf.first_line_indent = Cm(recuo_1a) if recuo_1a else Cm(0)
    pf.left_indent = Cm(esquerda) if esquerda else Cm(0)
    pf.line_spacing = entrelinhas
    pf.space_before = Pt(antes)
    pf.space_after = Pt(depois)
    pf.keep_with_next = junto_prox
    pf.keep_together = inteiro
    pf.widow_control = True


def nivel_estrutura(par, nivel):
    ppr = par._element.get_or_add_pPr()
    el = OxmlElement("w:outlineLvl")
    el.set(qn("w:val"), str(nivel))
    ppr.append(el)


def campo_pagina(par):
    run = par.add_run()
    fonte_run(run, 10)
    for tipo, texto in (("begin", None), (None, "PAGE"), ("separate", None), (None, "1"), ("end", None)):
        if tipo:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), tipo)
        elif texto == "PAGE":
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = " PAGE "
        else:
            el = OxmlElement("w:t")
            el.text = texto
        run._element.append(el)


def bordas_tabela(tabela):
    tblpr = tabela._element.tblPr
    bordas = OxmlElement("w:tblBorders")
    for lado in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement("w:" + lado)
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "4")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "808080")
        bordas.append(b)
    depois_de = [qn("w:" + x) for x in ("shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription")]
    for filho in tblpr:
        if filho.tag in depois_de:
            filho.addprevious(bordas)
            break
    else:
        tblpr.append(bordas)


def sombrear(celula, cor="F2F2F2"):
    tcpr = celula._element.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), cor)
    tcpr.append(shd)


def idioma_pt(doc):
    d = doc.styles.element.find(qn("w:docDefaults"))
    alvo = d.find(qn("w:rPrDefault") + "/" + qn("w:rPr")) if d is not None else None
    if alvo is None:
        return
    lang = alvo.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        alvo.append(lang)
    lang.set(qn("w:val"), "pt-BR")
    lang.set(qn("w:eastAsia"), "pt-BR")


# --------------------------------------------------------------------------- documento
def preparar(timbre, orgao, numerar, margem=2.0):
    if timbre:
        doc = docx.Document(timbre)
        corpo = doc.element.body
        for filho in list(corpo):
            if filho.tag != qn("w:sectPr"):
                corpo.remove(filho)
        s = doc.sections[0]
    else:
        doc = docx.Document()
        s = doc.sections[0]
        s.page_width, s.page_height = Cm(21.0), Cm(29.7)
        s.left_margin = s.right_margin = Cm(3.15)
        s.top_margin, s.bottom_margin = Cm(3.0), Cm(2.5)
        s.header_distance, s.footer_distance = Cm(1.25), Cm(1.0)
        p = s.header.paragraphs[0]
        formato(p, WD_ALIGN_PARAGRAPH.CENTER, 0, entrelinhas=1.0, depois=0)
        fonte_run(p.add_run("Ministério Público do Estado do Ceará"), 10, negrito=True)
        if orgao:
            p2 = s.header.add_paragraph()
            formato(p2, WD_ALIGN_PARAGRAPH.CENTER, 0, entrelinhas=1.0, depois=12)
            fonte_run(p2.add_run(orgao), 10, negrito=True)
    for sec in doc.sections:  # margens laterais do gabinete
        sec.left_margin = sec.right_margin = Cm(margem)
    if numerar:
        rod = s.footer.add_paragraph()
        formato(rod, WD_ALIGN_PARAGRAPH.RIGHT, 0, entrelinhas=1.0, depois=0)
        campo_pagina(rod)
    normal = doc.styles["Normal"]
    normal.font.name = FONTE
    normal.font.size = Pt(12)
    rpr = normal.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for att in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(att), FONTE)
    idioma_pt(doc)
    zoom = doc.settings.element.find(qn("w:zoom"))
    if zoom is not None and zoom.get(qn("w:percent")) is None:
        zoom.set(qn("w:percent"), "100")
    return doc


def novo_par(doc):
    return doc.add_paragraph()


def nova_folha(doc):
    """Próximo expediente em seção nova: começa em folha nova e as notas recomeçam do 1,
    porque cada expediente vai a um destinatário diferente."""
    doc.add_section(WD_SECTION.NEW_PAGE)
    USADAS_DOC.clear()


def notas_por_secao(doc):
    """Numeração das notas reiniciada em cada seção (cada expediente)."""
    cfg = doc.settings.element
    fpr = cfg.find(qn("w:footnotePr"))
    if fpr is not None and fpr.find(qn("w:numRestart")) is None:
        nr = OxmlElement("w:numRestart")
        nr.set(qn("w:val"), "eachSect")
        fpr.insert(0, nr)
    for s in doc.sections:
        sp = s._sectPr
        if sp.find(qn("w:footnotePr")) is None:
            f = OxmlElement("w:footnotePr")
            nr = OxmlElement("w:numRestart")
            nr.set(qn("w:val"), "eachSect")
            f.append(nr)
            refs = [c for c in sp if c.tag in (qn("w:headerReference"), qn("w:footerReference"))]
            if refs:
                refs[-1].addnext(f)
            else:
                sp.insert(0, f)


def ler_cadastro():
    """Lê a tabela de references/destinatarios.md: {chave: {coluna: valor}}."""
    import os
    caminho = CADASTRO[0] or os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "references",
                                          "destinatarios.md")
    try:
        linhas = open(caminho, encoding="utf-8").read().split("\n")
    except OSError:
        print("Aviso: cadastro de destinatários não encontrado em %s" % caminho, file=sys.stderr)
        return {}
    cab, dados = None, {}
    for l in linhas:
        if not l.strip().startswith("|") or re.match(r"^\|\s*:?-{2,}", l.strip()):
            continue
        cel = [c.strip() for c in l.strip().strip("|").split("|")]
        if cab is None:
            if cel and cel[0].lower() == "chave":
                cab = [c.lower() for c in cel]
            continue
        if len(cel) >= len(cab) and cel[0]:
            dados[cel[0].strip("`").lower()] = dict(zip(cab, cel))
    return dados


def destinatario_do_cadastro(chave):
    """Linhas do endereçamento a partir do cadastro; chave desconhecida vira pendência no texto."""
    d = ler_cadastro().get(chave.lower())
    if not d:
        print("Aviso: destinatário @%s não está no cadastro; ficou marcado no texto." % chave, file=sys.stderr)
        return ["<<destinatário @%s: cadastrar em references/destinatarios.md>>" % chave]
    linhas = [d.get("tratamento", ""), "**%s**" % d.get("cargo", "").upper()]
    for col in ("endereço", "cep e cidade"):
        if d.get(col) and d.get(col) != "-":
            linhas.append(d[col])
    return [l for l in linhas if l and l != "****"]


def notas_para_lista(texto):
    """Versão acessível: tira as chamadas de nota do corpo e põe, no fim de cada documento (depois
    da assinatura, como anexo), a lista ONDE ESTÁ NA LEI com o texto e o link de cada norma."""
    saida = []
    for seg in re.split(r"(?m)^(?=::nova-folha)", texto):
        chamadas = []

        def tira(m):
            if m.group(1) not in chamadas:
                chamadas.append(m.group(1))
            return ""
        seg = RX_CHAMADA_SIMPLES.sub(tira, seg)
        if chamadas:
            lista = ["", "## ONDE ESTÁ NA LEI", ""]
            for k in chamadas:
                if k in NOTAS:
                    lista += [NOTAS[k], ""]
                    LISTADAS.append(k)
            seg = seg.rstrip("\n") + "\n" + "\n".join(lista) + "\n"  # depois da assinatura, como anexo
        saida.append(seg)
    return "".join(saida)


def acessibilizar(doc, titulo):
    """Ajustes de leitura para baixa visão e leitor de tela, aplicados ao documento pronto."""
    corpo = doc.element.body
    for p in corpo.iter(qn("w:p")):
        ppr = p.find(qn("w:pPr"))
        if ppr is None:
            continue
        jc = ppr.find(qn("w:jc"))
        if jc is not None and jc.get(qn("w:val")) in ("both", "distribute"):
            jc.set(qn("w:val"), "left")
        ind = ppr.find(qn("w:ind"))
        if ind is not None:
            if ind.get(qn("w:firstLine")) is not None:
                ind.set(qn("w:firstLine"), "0")
            esq = ind.get(qn("w:left"))
            if esq and int(esq) > 600:  # recuo de 4 cm vira 1 cm, para caber a fonte maior
                ind.set(qn("w:left"), "567")
        sp = ppr.find(qn("w:spacing"))
        if sp is not None and p.getparent().tag != qn("w:tc"):
            linha = sp.get(qn("w:line"))
            if linha and int(linha) < 360:
                sp.set(qn("w:line"), "360")
                sp.set(qn("w:lineRule"), "auto")
    for tag in ("w:sz", "w:szCs"):
        for el in corpo.iter(qn(tag)):
            el.set(qn("w:val"), str(max(int(el.get(qn("w:val"))) + 8, 28)))
    doc.styles["Normal"].font.size = Pt(16)
    for rel in doc.part.rels.values():  # texto alternativo nas imagens do timbre
        if rel.reltype in (RT.HEADER, RT.FOOTER) and not rel.is_external:
            for d in rel.target_part.element.iter(qn("wp:docPr")):
                if not d.get("descr"):
                    d.set("descr", "Timbre do Ministério Público do Estado do Ceará")
    doc.core_properties.title = titulo
    doc.core_properties.language = "pt-BR"


def blocos(linhas):
    """Agrupa as linhas em blocos lógicos."""
    i, n = 0, len(linhas)
    while i < n:
        l = linhas[i].rstrip()
        if not l.strip() or l.lstrip().startswith("%%"):  # %% é a ficha do modelo, fora do documento
            i += 1
            continue
        if l.startswith("::assinatura") or l.startswith("::destinatario"):
            tipo = "assinatura" if l.startswith("::assinatura") else "destinatario"
            grupo = []
            m = re.search(r"@([\w-]+)", l) if tipo == "destinatario" else None
            if m:
                grupo = destinatario_do_cadastro(m.group(1))
            i += 1
            # o bloco vai até a linha em branco ou até o próximo comando ou título
            while i < n and linhas[i].strip() and not re.match(r"^\s*(::|#)", linhas[i]):
                grupo.append(linhas[i].strip())
                i += 1
            yield (tipo, grupo)
            continue
        if l.startswith("::"):
            cmd, _, resto = l[2:].partition(" ")
            yield (cmd.strip().lower(), resto.strip())
            i += 1
            continue
        if l.startswith("#"):
            nivel = len(l) - len(l.lstrip("#"))
            yield ("titulo%d" % min(nivel, 3), l.lstrip("#").strip())
            i += 1
            continue
        if l.lstrip().startswith(">"):
            grupo = []
            while i < n and linhas[i].lstrip().startswith(">"):
                grupo.append(re.sub(r"^\s*>\s?", "", linhas[i].rstrip()))
                i += 1
            yield ("bloco", [g for g in grupo if g.strip()])
            continue
        if l.lstrip().startswith("|"):
            grupo = []
            while i < n and linhas[i].lstrip().startswith("|"):
                grupo.append(linhas[i].strip())
                i += 1
            yield ("tabela", grupo)
            continue
        if re.match(r"^\s*[-•]\s+", l):
            yield ("item", re.sub(r"^\s*[-•]\s+", "", l))
            i += 1
            continue
        grupo = []
        while i < n and linhas[i].strip() and not re.match(r"^(#|::|%%|\s*>|\s*\||\s*[-•]\s)", linhas[i]):
            if grupo and re.match(r"^\s*(\d+(\.\d+)*[.)]|[a-z]\))\s", linhas[i]):
                break  # item numerado ou com letra começa novo parágrafo
            grupo.append(linhas[i].strip())
            i += 1
        yield ("par", " ".join(grupo))


def fecho(doc, linhas):
    """Local e data recuados 3 cm; nome e cargo em negrito; assinatura digital em itálico.

    Só o último parágrafo do texto acompanha o fecho, para a assinatura nunca
    ficar sozinha na folha sem empurrar mais texto para a página seguinte."""
    for anterior in doc.paragraphs[-1:]:
        anterior.paragraph_format.keep_with_next = True
    pos_data = None
    for k, linha in enumerate(linhas):
        if RX_DATA.search(linha):
            pos_data = k
            break
    for k, linha in enumerate(linhas):
        ultimo = k == len(linhas) - 1
        p = novo_par(doc)
        if k == pos_data:
            formato(p, WD_ALIGN_PARAGRAPH.LEFT, 0, esquerda=3.0, entrelinhas=1.5, antes=12, depois=24,
                    junto_prox=not ultimo, inteiro=True)
            inline(p, linha, 12)
            continue
        formato(p, WD_ALIGN_PARAGRAPH.CENTER, 0, entrelinhas=1.0, depois=0, junto_prox=not ultimo, inteiro=True)
        depois_data = k - (pos_data if pos_data is not None else -1) - 1
        if linha.lower().startswith("assinado"):
            inline(p, linha, 12, italico_base=True)
        elif depois_data in (0, 1):  # nome e cargo
            inline(p, linha, 12, negrito_base=True)
        else:
            inline(p, linha, 12)


def montar(doc, texto):
    simples = False  # depois de ::ementa
    for tipo, conteudo in blocos(texto.split("\n")):
        if tipo == "titulo1":
            p = novo_par(doc)
            formato(p, WD_ALIGN_PARAGRAPH.CENTER, 0, entrelinhas=1.5, antes=12, depois=12, junto_prox=True)
            inline(p, conteudo, 12, negrito_base=True)
        elif tipo == "titulo2":
            p = novo_par(doc)
            formato(p, WD_ALIGN_PARAGRAPH.LEFT, 0, entrelinhas=1.5, antes=12, depois=12, junto_prox=True)
            inline(p, conteudo.upper(), 12, negrito_base=True)
            nivel_estrutura(p, 0)
        elif tipo == "titulo3":
            p = novo_par(doc)
            formato(p, WD_ALIGN_PARAGRAPH.LEFT, 0, entrelinhas=1.5, antes=6, depois=12, junto_prox=True)
            inline(p, conteudo.upper(), 12)
            nivel_estrutura(p, 1)
        elif tipo == "bloco":
            # o link de conferência vai em linha própria, alinhado à esquerda,
            # para não esticar a linha justificada da referência
            partes = []
            for linha in conteudo:
                m = re.match(r"^(.*?)\s*(\[https?://[^\]\s]+\])\s*$", linha)
                if m and m.group(1).strip():
                    partes += [(m.group(1), WD_ALIGN_PARAGRAPH.JUSTIFY), (m.group(2), WD_ALIGN_PARAGRAPH.LEFT)]
                else:
                    partes.append((linha, WD_ALIGN_PARAGRAPH.LEFT if linha.startswith("[http") else WD_ALIGN_PARAGRAPH.JUSTIFY))
            for k, (linha, alinhamento) in enumerate(partes):
                p = novo_par(doc)
                # citação de lei ou de jurisprudência segue o fluxo normal da página:
                # nem o bloco nem a frase de ponte são mantidos juntos, para não
                # empurrar texto para a folha seguinte e deixar espaço em branco
                formato(p, alinhamento, 0, esquerda=4.0, entrelinhas=1.0,
                        antes=0, depois=12 if k == len(partes) - 1 else 0)
                inline(p, linha, 10)
        elif tipo == "tabela":
            linhas = [l for l in conteudo if not re.match(r"^\|\s*:?-{2,}", l)]
            celulas = [[c.strip() for c in l.strip("|").split("|")] for l in linhas]
            if not celulas:
                continue
            ncol = max(len(c) for c in celulas)
            tab = doc.add_table(rows=len(celulas), cols=ncol)
            tab.alignment = WD_TABLE_ALIGNMENT.CENTER
            bordas_tabela(tab)
            for r, linha in enumerate(celulas):
                for c in range(ncol):
                    cel = tab.cell(r, c)
                    p = cel.paragraphs[0]
                    formato(p, WD_ALIGN_PARAGRAPH.LEFT, 0, entrelinhas=1.0, antes=2, depois=2)
                    inline(p, linha[c] if c < len(linha) else "", 10, negrito_base=(r == 0))
                    if r == 0:
                        sombrear(cel)
            p = novo_par(doc)
            formato(p, WD_ALIGN_PARAGRAPH.LEFT, 0, entrelinhas=1.0, depois=0)
        elif tipo == "item":
            p = novo_par(doc)
            formato(p, WD_ALIGN_PARAGRAPH.JUSTIFY, 0, esquerda=1.25, entrelinhas=1.0 if (simples or EXPEDIENTE[0]) else 1.5, depois=6)
            p.paragraph_format.first_line_indent = Cm(-0.5)
            inline(p, "•  " + conteudo, 12)
        elif tipo == "assinatura":
            fecho(doc, conteudo)
        elif tipo == "destinatario":
            for k, linha in enumerate(conteudo):
                p = novo_par(doc)
                formato(p, WD_ALIGN_PARAGRAPH.LEFT, 0, entrelinhas=1.0, antes=12 if k == 0 else 0,
                        depois=12 if k == len(conteudo) - 1 else 0)
                inline(p, linha, 12)
        elif tipo == "assunto":
            p = novo_par(doc)
            formato(p, WD_ALIGN_PARAGRAPH.JUSTIFY, 0, entrelinhas=1.0, antes=0, depois=12)
            inline(p, "**Assunto:** " + conteudo, 12)
        elif tipo == "instrucao":
            p = novo_par(doc)
            formato(p, WD_ALIGN_PARAGRAPH.JUSTIFY, 0, entrelinhas=1.0, antes=0, depois=12)
            inline(p, "*Instrução ao gabinete (apagar antes de expedir): " + conteudo.strip("*") + "*", 12)
        elif tipo == "nova-folha":
            nova_folha(doc)
        elif tipo == "enderecamento":
            p = novo_par(doc)
            formato(p, WD_ALIGN_PARAGRAPH.JUSTIFY, 0, entrelinhas=1.0, depois=144)
            inline(p, conteudo, 12, negrito_base=True)
        elif tipo == "recuo":
            p = novo_par(doc)
            formato(p, WD_ALIGN_PARAGRAPH.JUSTIFY, 0, esquerda=4.0, entrelinhas=1.5, depois=18)
            inline(p, conteudo, 12)
        elif tipo in ("esquerda", "direita", "centro"):
            al = {"esquerda": WD_ALIGN_PARAGRAPH.LEFT, "direita": WD_ALIGN_PARAGRAPH.RIGHT,
                  "centro": WD_ALIGN_PARAGRAPH.CENTER}[tipo]
            p = novo_par(doc)
            formato(p, al, 0, entrelinhas=1.0 if (simples or EXPEDIENTE[0]) else 1.5,
                    depois=0 if tipo == "esquerda" else 12)
            inline(p, conteudo, 12)
        elif tipo == "ementa":
            p = novo_par(doc)
            formato(p, WD_ALIGN_PARAGRAPH.CENTER, 0, entrelinhas=1.0, antes=24, depois=12, junto_prox=True)
            inline(p, "EMENTA DA PETIÇÃO", 12, negrito_base=True)
            simples = True
        elif tipo == "quebra":
            print("Aviso: ::quebra ignorado; o padrão da Promotoria não usa quebra de página.", file=sys.stderr)
        elif tipo == "par":
            p = novo_par(doc)
            if simples:
                formato(p, WD_ALIGN_PARAGRAPH.JUSTIFY, 0, entrelinhas=1.0, depois=6)
            elif EXPEDIENTE[0]:
                formato(p, WD_ALIGN_PARAGRAPH.JUSTIFY, 1.5, entrelinhas=1.0, depois=12)
            else:
                formato(p, WD_ALIGN_PARAGRAPH.JUSTIFY, 1.5, entrelinhas=1.5, depois=12)
            inline(p, conteudo, 12)
        else:
            print("Aviso: comando desconhecido ::%s (linha ignorada)" % tipo, file=sys.stderr)


def main():
    global FONTE
    ap = argparse.ArgumentParser(description="Gera o Word de um documento do MP.")
    ap.add_argument("entrada")
    ap.add_argument("saida")
    ap.add_argument("--timbre", default="")
    ap.add_argument("--orgao", default="")
    ap.add_argument("--fonte", default="Times New Roman")
    ap.add_argument("--numerar", action="store_true", help="número de página no rodapé")
    ap.add_argument("--margem", type=float, default=2.0, help="margens esquerda e direita, em cm")
    ap.add_argument("--expediente", action="store_true", help="ofício ou notificação: corpo em espaçamento simples")
    ap.add_argument("--acessivel", action="store_true",
                    help="versão acessível para a pessoa: fonte ampliada, texto à esquerda, normas listadas no fim")
    ap.add_argument("--cadastro", default="", help="cadastro de destinatários (padrão: references/destinatarios.md)")
    ap.add_argument("--data", default="", help="data do fecho (AAAA-MM-DD), por exemplo a do protocolo; sem ela, vale a data do sistema")
    a = ap.parse_args()
    FONTE = "Arial" if (a.acessivel and a.fonte == "Times New Roman") else a.fonte
    CADASTRO[0] = a.cadastro or None
    texto = open(a.entrada, encoding="utf-8").read()
    # o fecho leva a data do sistema (ou a informada em --data) no lugar de <<Data ao finalizar>>
    import datetime
    dia = datetime.date.fromisoformat(a.data) if a.data else datetime.date.today()
    texto = re.sub(r"<<\s*Data ao finalizar\s*>>", data_extenso(dia), texto)
    if re.search("[—–]", texto):
        print("Aviso: o texto tem travessão; trocar por vírgula, parênteses ou nova frase.", file=sys.stderr)
    EXPEDIENTE[0] = a.expediente or bool(re.search(r"^::(?:destinatario|nova-folha)", texto, re.M))
    texto = extrair_notas(texto)
    if a.acessivel:
        texto = notas_para_lista(texto)
    doc = preparar(a.timbre, a.orgao, a.numerar, a.margem)
    montar(doc, texto)
    if a.acessivel:
        m = re.search(r"(?m)^#\s+(.+)$", texto)
        acessibilizar(doc, m.group(1).strip() if m else a.saida.rsplit("/", 1)[-1].rsplit(".", 1)[0])
    if len(doc.sections) > 1 and NOTAS_USADAS:
        notas_por_secao(doc)
    sobra = [k for k in NOTAS if k not in NOTAS_USADAS and k not in LISTADAS]
    if sobra:
        print("Aviso: notas definidas e não chamadas no texto: %s" % ", ".join(sobra), file=sys.stderr)
    doc.save(a.saida)
    extra = " (%d notas de rodapé)" % len(NOTAS_USADAS) if NOTAS_USADAS else ""
    if LISTADAS:
        extra += " (versão acessível: %d normas em ONDE ESTÁ NA LEI)" % len(LISTADAS)
    print("Word gerado: %s%s" % (a.saida, extra))


if __name__ == "__main__":
    main()
