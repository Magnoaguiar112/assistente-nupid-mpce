#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Verificador de vícios de escrita para documentos do MP em português.
Uso: python3 verificar_vicios.py minuta.docx [--publicacao] [--simples]   (também lê .txt e .md)
Níveis: ERRO (corrigir sempre), PENDÊNCIA (marcador de dado faltante, listar na
nota de entrega), AVISO (corrigir se confirmar) e INFO.

--publicacao  checagem de dados pessoais e sensíveis em documento que vai ao Diário Oficial
              ou a terceiros (CPF, CID, nome de criança, dado de saúde, endereço, telefone).
              Liga sozinha nos documentos cujo título começa com AVISO, EDITAL, PORTARIA,
              RECOMENDAÇÃO ou EXTRATO (em cada expediente do arquivo, separadamente).
--simples     linguagem simples (Lei 15.263/2025, art. 5º): frases longas, siglas sem o nome
              completo antes, juridiquês, voz passiva. Liga sozinha na versão acessível
              (documento com a lista ONDE ESTÁ NA LEI).
Só biblioteca padrão (funciona no Python 3.8 ou mais recente). As funções ler(), classificar()
e verificar_itens() também são usadas por revisar_minuta.py."""
import re, sys, zipfile, statistics
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
CONECTORES = ("ademais", "outrossim", "além disso", "contudo", "todavia", "assim", "dessa forma",
              "desse modo", "portanto", "com efeito", "nesse sentido", "por conseguinte",
              "também", "ainda", "porém", "no entanto", "por outro lado", "da mesma forma")

RX_DEF_NOTA = re.compile(r"^\[\^([^\]\s]+)\]:\s*(.+)$")
RX_CHAMADA = re.compile(r"\[\^([^\]\s]+)\]")

# Nota de rodapé que traz julgado, súmula ou tese: a jurisprudência fica no texto, nunca no rodapé.
RX_JURIS_NOTA = re.compile(r"^\s*(?:\[\^\w+\]:\s*)?(?:STF|STJ|TJ[A-Z]{2}|TRF|TST|Súmula|Sumula|Tema\s|Jurisprudência em Teses|(?:AgRg|AgInt|EDcl)?\s*(?:no|na)?\s*(?:HC|RHC|REsp|AREsp|RE|ARE|ADI|ADPF|MS|RMS)\s+n?\.?\s*\d)"
                           r"|relator[a]? Ministr|Rel\. Min\.")


def ler(caminho):
    """Devolve lista de (tipo, texto), tipo em corpo | bloco | titulo | ementa | nota.
    As chamadas de nota ficam no texto como [^chave] (no Word, como [^número])."""
    itens, ementa = [], False
    notas = []
    if caminho.lower().endswith(".docx"):
        with zipfile.ZipFile(caminho) as z:
            raiz = ET.fromstring(z.read("word/document.xml"))
            if "word/footnotes.xml" in z.namelist():
                for fn in ET.fromstring(z.read("word/footnotes.xml")).iter(W + "footnote"):
                    if int(fn.get(W + "id") or 0) > 0:
                        texto = " ".join("".join(t.text or "" for t in p.iter(W + "t")).strip()
                                         for p in fn.iter(W + "p")).strip()
                        notas.append(("nota", "[^%s]: %s" % (fn.get(W + "id"), texto)))
        brutos = []
        for p in raiz.iter(W + "p"):
            texto = "".join(t.text or "" for t in p.iter(W + "t")).strip()
            texto += "".join(" [^%s]" % r.get(W + "id") for r in p.iter(W + "footnoteReference"))
            quebra = p.find("./%spPr/%ssectPr" % (W, W)) is not None  # fim de seção: outro expediente
            if texto.strip():
                ind = p.find("./%spPr/%sind" % (W, W))
                esq = 0
                if ind is not None:
                    esq = int(ind.get(W + "left") or ind.get(W + "start") or 0)
                brutos.append((texto.strip(), esq))
            if quebra:
                brutos.append(("\x00", -1))
    else:
        brutos = []
        for linha in open(caminho, encoding="utf-8").read().split("\n"):
            if linha.lstrip().startswith("%%"):
                continue  # ficha do modelo do gabinete
            if RX_DEF_NOTA.match(linha.strip()):
                notas.append(("nota", linha.strip()))
            elif linha.strip().startswith("::ementa"):
                brutos.append(("EMENTA DA PETIÇÃO", 0))
            elif linha.strip().startswith("::nova-folha"):
                brutos.append(("\x00", -1))  # separa um expediente do outro
            elif linha.strip():
                brutos.append((linha.lstrip("> ").strip(), 2268 if linha.startswith(">") else 0))
    for texto, esq in brutos:
        if esq == -1:
            itens.append(("separador", ""))
            ementa = False
            continue
        if re.match(r"^EMENTA DA PETI", texto):
            ementa = True
        itens.append((classificar(texto, esq, ementa), texto))
    return itens + notas

def classificar(texto, esq=0, ementa=False):
    """Tipo do parágrafo: ementa, bloco (citação recuada), titulo ou corpo."""
    palavras = len(RX_CHAMADA.sub("", texto).split())
    if ementa:
        return "ementa"
    if esq >= 1000:
        return "bloco"
    if palavras < 8 or re.match(r"^[A-ZÀ-Ú][A-ZÀ-Ú \/Nº]{3,}:", texto):
        return "titulo"
    if (texto.isupper() and palavras < 40) or (re.match(r"^\d+(\.\d+)*\s", texto) and palavras < 30
                                               and not texto.endswith(".")):
        return "titulo"
    return "corpo"

def frases(texto):
    texto = RX_CHAMADA.sub("", texto)  # chamada de nota não é palavra
    texto = re.sub(r"^\s*(?:\d+(?:\.\d+)*[.)]|[a-z]\))\s+", "", texto)  # numeração de item não é frase
    t = re.sub(r"\b(art|arts|inc|nº|n|p|pp|fl|fls|min|rel|dr|dra|sr|cf|ex|v|j|dje|ed|al|ss|rec)\.",
               lambda m: m.group(1) + "\x01", texto, flags=re.I)
    partes = re.split(r"(?<=[.!?])\s+(?=[A-ZÁÉÍÓÚÂÊÔÃÕÇ“\"(\[])", t)
    return [p.replace("\x01", ".").strip() for p in partes if p.strip()]

def n_pal(s):
    return len(re.findall(r"\w+", RX_CHAMADA.sub("", s)))

PENDENCIAS = re.compile(r"\[(?:NÃO CONSTA|NAO CONSTA|CONFERIR(?: nota [^\]\s]{1,40})?|VERIFICAR VIGÊNCIA|VERIFICAR VIGENCIA|ID \?, p\. \?|fls?\. \?|transcrever [^\]]{0,80})\]"
                        r"|<<(?!\s*Data ao finalizar)[^<>]{1,80}>>"
                        r"|Instrução ao gabinete \(apagar antes de expedir\)", re.I)
FORMULAS = re.compile(r"^(?:Cumpra-se|Publique-se|Registre-se|Intime-se|Intimem-se|Autue-se|Arquive-se|Notifique-se|Oficie-se|"
                      r"Expeça-se o necessário|Expeçam-se os expedientes necessários|Dê-se ciência[^.]{0,40}|Determino|"
                      r"É o relatório|Passo a opinar|Passo a decidir|Ante o exposto|Nestes termos|Pede deferimento|"
                      r"Retornem os autos conclusos[^.]{0,40}|Conclusos|Junte-se|Certifique-se|O referido é verdade|Nada (?:mais|a mais) a constar|"
                      r"Atenciosamente|Respeitosamente)[.:,]?$", re.I)

# (rótulo, regex, nível, orientação)
PADROES = [
    ("travessão", "[" + chr(0x2014) + chr(0x2013) + "]", "ERRO", "usar vírgula, parênteses ou nova frase"),
    ("hífen como travessão", r"\s-\s", "AVISO", "idem"),
    ("resíduo técnico", r"turn\d+(?:search|view|news)\d+|oaicite|contentReference|utm_source=|[" + chr(0x202f) + chr(0x200b) + chr(0xfeff) + "]", "ERRO", "apagar"),
    ("resíduo de chat", r"\b(?:espero ter ajudado|ótima pergunta|se quiser, posso|quer que eu|como (?:um )?modelo de linguagem|até a data do meu)\b", "ERRO", "apagar"),
    ("colchete esquecido", r"\[(?!https?://)(?!\^)(?!(?:NÃO CONSTA|NAO CONSTA|CONFERIR|VERIFICAR VIG|ID \?|fls?\. \?|transcrever ))[^\]]{0,120}\]", "ERRO", "preencher ou remover"),
    ("emoji", "[" + chr(0x1F300) + "-" + chr(0x1FAFF) + chr(0x2600) + "-" + chr(0x27BF) + "]", "ERRO", "remover"),
    ("não é X, é Y", r"\bn[ãa]o (?:é|são|foi|foram|se trata d[eao]s?)\b[^.;:?!]{0,90}?[,;]\s*(?:mas|e sim|é|são|foi|foram)\b", "AVISO", "afirmar direto o que é"),
    ("mais do que X, é Y", r"\bmais do que\b[^.;]{0,60},\s*(?:é|são)\b", "AVISO", "afirmar direto"),
    ("muleta de abertura", r"\b(?:cumpre|importa|vale|convém|é importante|é preciso)\s+(?:destacar|ressaltar|salientar|frisar|notar|registrar|lembrar|sublinhar)\b|\bressalte-se|\bsalienta-se|\bdestaque-se|\bdiga-se de passagem|\bé cediço\b|\bnesse diapasão\b|\bem última análise\b|\bo cerne da quest[ãa]o\b|\bno fundo\b|\bem suma\b|\bconclui-se que\b|\bna prática\b", "AVISO", "cortar e entrar direto no ponto"),
    ("meta-discurso", r"\bcomo (?:será|veremos|se verá) (?:demonstrado|visto|exposto)|\bpassa-se a (?:analisar|examinar)|\bpassamos a (?:analisar|examinar)|\bcumpre agora examinar|\bpercebe-se que|\bnota-se que", "AVISO", "entrar direto na análise"),
    ("gerúndio de arremate", r",\s*(?:evidenciando|revelando|demonstrando|refletindo|ressaltando|reforçando|sublinhando|reafirmando|consolidando|ratificando|destacando)\b", "AVISO", "fazer outra frase com sujeito e verbo"),
    ("importância inflada", r"\bmomento (?:decisivo|crucial)|\bmovimento mais amplo|\bpapel (?:fundamental|crucial|central|essencial)|\bde suma importância|\bimportância (?:crucial|fundamental)", "AVISO", "mostrar o fato, não a importância"),
    ("vocabulário de IA", r"\b(?:robust[ao]s?|panorama|cenário|alicerces?|pilar(?:es)?|paradigmas?|nuances?|imperios[ao]s?|desvelar|tapeçaria|jornada|intrincad[ao]s?|multifacetad[ao]s?|abrangente)\b", "AVISO", "trocar por termo técnico e concreto"),
    ("intensificador", r"\b(?:absolutamente|flagrantemente|inequivocamente|indubitavelmente|inquestionavelmente|cristalin[ao]s?|gritantes?|nitidamente|claramente|evidentemente|obviamente|extremamente|profundamente|manifestamente(?!\s+contrári))\b", "AVISO", "tirar o adjetivo e deixar o fato falar"),
    ("hesitação", r"\b(?:possivelmente|talvez|pode-se inferir|poder-se-ia|de certa forma|de alguma forma|de certo modo|aparentemente)\b", "AVISO", "afirmar ou provar"),
    ("autoridade sem fonte", r"\b(?:a doutrina (?:majoritária|dominante)|a jurisprudência (?:pacífica|consolidada|dominante|majoritária)|entendimento (?:pacífico|consolidado|majoritário)|(?:especialistas|estudiosos|juristas) (?:apontam|afirmam|entendem))\b", "AVISO", "citar o julgado ou o autor"),
    ("fuga do é/tem", r"\b(?:serve como|funciona como|atua como|conta com)\b", "AVISO", "usar é, tem, há"),
    ("decalque do inglês", r"\b(?:impactar|impactado|endereçar|alavancar|engajar|performar|evidências?)\b", "AVISO", "usar afetar, tratar, provas"),
    ("lusitanismo", r"\b(?:facto|factos|registo|registos|equipa|actual|contacto|telemóvel|ecrã)\b", "AVISO", "português do Brasil"),
    ("termo superado", r"\bEstatuto do Idoso\b|\bportador(?:a|es|as)? de (?:deficiência|necessidades especiais)\b|\b(?:terceira idade|melhor idade|velhinh[oa]s?)\b", "AVISO", "pessoa idosa, Estatuto da Pessoa Idosa (Lei 14.423/2022), pessoa com deficiência"),
    ("idoso como substantivo", r"\b(?:[Oo]s?|[Dd]os?|[Aa]os?|[Nn]os?|[Pp]el[oa]s?|[Uu]ns?|[Uu]m) idosos?\b", "INFO", "preferir pessoa idosa (Lei 14.423/2022), salvo em nome próprio"),
    ("termo superado na infância", r"\bmenor(?:es)? (?:infrator(?:es)?|carentes?|abandonad[oa]s?)\b|\bpátrio poder\b|\babrigamento\b", "AVISO", "adolescente a quem se atribui ato infracional, criança ou adolescente, poder familiar, acolhimento institucional"),
    ("menor como substantivo", r"\b(?:[Oo]s?|[Aa]s?|[Dd][oa]s?|[Aa]os?|[Àà]s?|[Nn][oa]s?|[Pp]el[oa]s?|[Uu]ma?) menor(?:es)?\b(?!\s+(?:de\b|que\b|do que|prazo|custo|valor|número|parte|grau|dano|impacto|potencial|tempo|risco|distância|quantidade|medida|intervalo|percentual|idade))", "INFO", "criança ou adolescente (Lei 8.069/1990, art. 2º), salvo citação ou expressão legal"),
    ("fundamento genérico", r"\bdispositivos legais que regem a espécie\b|\bnos termos da legislação (?:vigente|pertinente|aplicável)\b|\bconforme a legislação (?:vigente|em vigor|pertinente)\b|\bnormas legais aplicáveis\b", "AVISO", "citar o artigo e a lei"),
    ("tríade possível", r"\b[a-zà-ú]{5,},\s+[a-zà-ú]{5,}\s+e\s+[a-zà-ú]{5,}\b", "INFO", "conferir se a série de três é necessária"),
]

SO_FORA_DE_ASPAS = ("termo superado", "termo superado na infância", "idoso como substantivo", "menor como substantivo")
RX_ASPAS = re.compile(r"[“\"][^”\"]{0,600}[”\"]")
NUM = (r"(?:\d+|um|uma|dois|duas|três|quatro|cinco|seis|sete|oito|nove|dez|onze|doze|quinze|vinte|trinta|"
       r"quarenta e cinco|sessenta|noventa|cento e vinte|cento e oitenta)")
RX_PRAZO = re.compile(r"\b(?:prazo(?: máximo| mínimo)? de|no prazo de|em até|dentro de|no máximo|até|a cada|em)\s+" + NUM +
                      r"\s*(?:\([^)]{1,25}\)\s*)?(?:dias?(?:\s+(?:úteis|corridos))?|horas?|meses|mês|anos?)\b", re.I)
RX_BASE = re.compile(r"\barts?\.|\bLei\b|\bLC\b|\bRes\.|\bResolução\b|\bDecreto\b|\bCPC\b|\bCPP\b|\bECA\b|\bLBI\b|"
                     r"\bEstatuto\b|\bCF\b|\bConstituição\b|\bRegimento\b|\bRecomendação CNMP\b|\bProvimento\b")

def frases_brutas(texto):
    t = re.sub(r"\b(art|arts|inc|nº|n|p|pp|fl|fls|min|rel|dr|dra|sr|cf|ex|v|j|dje|ed|al|ss|rec|res)\.",
               lambda m: m.group(1) + "\x01", texto, flags=re.I)
    partes = re.split(r"(?<=[.!?])\s+(?=[A-ZÁÉÍÓÚÂÊÔÃÕÇ“\"(\[])", t)
    return [p.replace("\x01", ".").strip() for p in partes if p.strip()]

# ---------------------------------------------------------------- publicação e linguagem simples
RX_TITULO_PUBLICAVEL = re.compile(r"^(?:AVISO|EDITAL|PORTARIA|RECOMENDA[ÇC][ÃA]O|EXTRATO)\b")
INSTITUCIONAIS = ("Maria Alice Ferraz", "Afonso Albuquerque Lima", "Desembargador Moreira", "Rua do Rosário",
                  "Padre Pedro de Alencar", "São José, 01", "São José, n. 01")
MARCA_PESSOA = re.compile(r"\b(?:[Aa]|[Oo]) (?:criança|adolescente|noticiante|interessad[oa]|filh[oa]|estudante|"
                          r"alun[oa]|senhora|senhor|paciente|curatelad[oa]|acolhid[oa]|residente)\b")
PUBLICACAO = [
    ("CPF em documento publicável", r"\b\d{3}\.\d{3}\.\d{3}-\d{2}\b", "ERRO",
     "tirar o CPF: o documento vai ao Diário Oficial ou a terceiros (LGPD, art. 6º, III)"),
    ("CID em documento publicável", r"\bCID[-\s]?(?:10|11)?\s*[:\-]?\s*[A-TV-Z]\d{2}(?:\.\d{1,2})?\b|\b[FG]\d{2}\.\d\b", "ERRO",
     "tirar o código da doença (LGPD, art. 11)"),
    ("número de documento pessoal", r"\b(?:RG|NIS|CNS|cartão do SUS|carteira de identidade)\s*(?:n[º°o.]*)?\s*[:\-]?\s*\d[\d.\-]{4,}", "AVISO",
     "tirar o número"),
    ("possível nome de criança ou adolescente", r"\b(?:criança|adolescente|estudante|alun[oa]|filh[oa]|menin[oa]|net[oa]|bebê|recém-nascid[oa])\s*,?\s+(?:de nome\s+)?[A-ZÀ-Ú][a-zà-ú]+(?:\s+(?:d[aeo]s?\s+)?[A-ZÀ-Ú][a-zà-ú]+)+", "AVISO",
     "tirar o nome e o que identifique; em ato infracional, nem as iniciais (Lei 8.069/1990, arts. 17, 18 e 143, parágrafo único; LGPD, art. 14)"),
    ("telefone pessoal", r"\(?\b\d{2}\)?\s?9\s?\d{4}-?\d{4}\b", "AVISO", "tirar o telefone"),
    ("e-mail pessoal", r"[\w.+-]+@(?:gmail|hotmail|yahoo|outlook|bol|uol|icloud)\.\w+", "AVISO", "tirar o e-mail"),
]
RX_ENDERECO = re.compile(r"\b(?:Rua|R\.|Avenida|Av\.|Travessa|Tv\.|Alameda|Rodovia|Conjunto)\s+[^,;\n]{2,60},\s*(?:n[º°o.]*\s*)?\d+")
RX_SAUDE = re.compile(r"\b(?:diagnosticad[oa]s?|diagnóstico|laudo médico|transtorno|síndrome|esquizofreni\w*|autis\w*|"
                      r"TEA|paralisia cerebral|epilepsia|HIV|deficiência intelectual)\b")
NEUTRA = re.compile(r"\b(?:todes|todxs|tod@s|elu|delu|amigues|menines|alunes)\b", re.I)
JURIDIQUES = re.compile(r"\b(?:in casu|data venia|ex vi|ab initio|outrossim|destarte|consoante|precípu[oa]s?|ínsit[oa]|"
                        r"exordial|peça vestibular|quiçá|nesse diapasão|ex officio|de cujus|in limine|sub judice|a quo|"
                        r"ad quem|supracitad[oa]s?|retromencionad[oa]s?|hodiern[oa]s?|porquanto|mormente|doravante|"
                        r"à guisa de|haja vista|faz-se mister|mister se faz|isto posto|sobredit[oa]s?)\b", re.I)
RX_PASSIVA = re.compile(r"\b(?:foi|foram|é|são|será|serão|seja|sejam|tem sido|têm sido)\s+(?:\w+mente\s+)?"
                        r"\w+(?:ado|ada|ados|adas|ido|ida|idos|idas)\b", re.I)
SIGLAS_LIVRES = {"CE", "CEP", "CPF", "RG", "ID", "PDF", "OK", "TV", "S/A", "LTDA", "UF", "DJE", "DJ", "DOE", "DOU"}
RX_SIGLA = re.compile(r"\b[A-ZÀ-Ú]{2,}(?:-[A-ZÀ-Ú]{2,})?\b")
RX_ROMANO = re.compile(r"^[IVXLC]+$")

# o fecho leva a data do sistema (o gerador a escreve no lugar de <<Data ao finalizar>>)
MESES_N = {m: n for n, m in enumerate(("janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto",
                                       "setembro", "outubro", "novembro", "dezembro"), 1)}
RX_FECHO_DATA = re.compile(r"^\s*Fortaleza(?:/CE|\s*\(CE\)|\s*-\s*CE)?,\s*(?:(\d{1,2})º?\s+de\s+([a-zç]+)\s+de\s+(\d{4})"
                           r"|(\d{1,2})/(\d{1,2})/(\d{2,4}))\.?\s*$", re.I)

# a peça que anuncia expediente (ofício, requisição, termo) sai com o Word de expedientes pronto
RX_EXPEDIENTE = re.compile(r"\b(?:oficie-se|requisite-se|notifique-se|comunique-se|encaminhe-se|expeça-se|oficia|oficiará|"
                           r"comunicará|requisitará|encaminhará|expedirá)\b|\bseguem? com os expedientes\b|\btermo anexo\b|"
                           r"\bof[íi]cios? anexos?\b", re.I)

# antecedentes só com dados dos autos: sem campo a preencher nem frase condicional no corpo da peça
RX_ANTECEDENTE_SEM_DADO = re.compile(
    r"<<[^>]*\b(?:antecedentes?|certid[ãa]o|medidas?\s+aplicadas?|registros?\s+anteriores?|passagens?)\b[^>]*>>"
    r"|\b(?:se|caso)\s+a\s+certid[ãa]o\s+(?:confirmar|mostrar|indicar|revelar|apontar|trouxer|vier)\b", re.I)

def enderecos_institucionais():
    """Endereços do cadastro de destinatários, que podem aparecer em documento publicado."""
    import os
    caminho = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "references", "destinatarios.md")
    achados = list(INSTITUCIONAIS)
    try:
        for l in open(caminho, encoding="utf-8"):
            if l.startswith("|"):
                cel = [c.strip() for c in l.strip().strip("|").split("|")]
                if len(cel) > 3 and cel[3] and cel[3] != "-":
                    achados.append(cel[3].split(",")[0])
    except OSError:
        pass
    return achados

def verificar_itens(itens, publicacao=False, simples=None):
    """Achados como (nível, rótulo, trecho, orientação, índice do item ou None, alvo).
    O alvo é o texto exato a marcar (ou None: o parágrafo inteiro)."""
    lista = False  # depois do título ONDE ESTÁ NA LEI vêm textos de lei citados: não se reescrevem
    for i, (k, t) in enumerate(itens):
        if k == "separador":
            lista = False
        elif re.sub(r"^[#\s]+", "", t).strip().upper() == "ONDE ESTÁ NA LEI":
            lista = True
        elif lista and k == "corpo":
            itens[i] = ("bloco", t)
    corpo_idx = [i for i, (k, t) in enumerate(itens) if k == "corpo" and not FORMULAS.match(t.strip())]
    ach = []

    def add(nivel, rot, trecho, ori, i=None, alvo=None):
        ach.append((nivel, rot, trecho, ori, i, alvo))

    if simples is None:
        simples = any(re.sub(r"^[#\s]+", "", t).strip().upper() == "ONDE ESTÁ NA LEI" for k, t in itens)
    # segmentos (um por expediente) e os que vão a público
    seg_de, seg, publica = {}, 0, {0: publicacao}
    for i, (k, t) in enumerate(itens):
        if k == "separador":
            seg += 1
            publica[seg] = publicacao
            continue
        seg_de[i] = seg
        if k == "titulo" and RX_TITULO_PUBLICAVEL.match(re.sub(r"^[#\s]+", "", t).strip().upper()):
            publica[seg] = True

    for i, (k, t) in enumerate(itens):
        if k in ("ementa", "separador"):
            continue
        for rot, rx, nivel, ori in PADROES:
            if k in ("bloco", "nota") and rot not in ("travessão", "resíduo técnico", "emoji"):
                continue  # citação literal e nota de conferência não se reescrevem
            alvo = RX_ASPAS.sub(" ", t) if rot in SO_FORA_DE_ASPAS else t
            for m in re.finditer(rx, alvo, flags=re.I if rot not in ("colchete esquecido", "emoji", "idoso como substantivo", "menor como substantivo") else 0):
                ini = max(0, m.start() - 35)
                add(nivel, rot, "…" + alvo[ini:m.end() + 35].replace("\n", " ") + "…", ori, i if k != "nota" else None, m.group(0))
        if k in ("corpo", "titulo"):
            for m in NEUTRA.finditer(t):
                add("AVISO", "linguagem neutra", "…" + t[max(0, m.start() - 30):m.end() + 30] + "…",
                    "Lei 15.263/2025, art. 5º, XI: não usar novas formas de flexão de gênero e número", i, m.group(0))
        if k == "titulo" and not t.isupper() and re.search(r"\b(?:De|Da|Do|Das|Dos|Em|Na|No|Para|Por|Com)\b", t):
            add("AVISO", "título em Title Case", t, "só a primeira letra maiúscula, ou caixa alta", i, None)
        if k != "nota" and publica.get(seg_de.get(i, 0)):
            for rot, rx, nivel, ori in PUBLICACAO:
                for m in re.finditer(rx, t):
                    add(nivel, rot + " (publicação)", "…" + t[max(0, m.start() - 30):m.end() + 30] + "…", ori, i, m.group(0))
            for m in RX_ENDERECO.finditer(t):
                if not any(x in m.group(0) for x in enderecos_institucionais()):
                    add("AVISO", "endereço em documento publicável", "…" + m.group(0) + "…",
                        "tirar o endereço residencial (LGPD, art. 6º, III)", i, m.group(0))
            for f in frases_brutas(t):
                m = RX_SAUDE.search(f)
                if m and (MARCA_PESSOA.search(f) or re.search(r"(?<!^)(?<![.:]\s)\b[A-ZÀ-Ú][a-zà-ú]+\s+(?:d[aeo]s?\s+)?[A-ZÀ-Ú][a-zà-ú]+", f)):
                    add("AVISO", "dado de saúde de pessoa identificável (publicação)", "…" + f[:90] + "…",
                        "só se indispensável e sem identificar a pessoa (LGPD, art. 11)", i, m.group(0))

    # data do fecho: a do sistema, no dia em que o documento é gerado
    import datetime
    hoje = datetime.date.today()
    for i, (k, t) in enumerate(itens):
        m = RX_FECHO_DATA.match(t)
        if not m:
            continue
        try:
            if m.group(1):
                d = datetime.date(int(m.group(3)), MESES_N[m.group(2).lower()], int(m.group(1)))
            else:
                ano = int(m.group(6))
                d = datetime.date(ano + 2000 if ano < 100 else ano, int(m.group(5)), int(m.group(4)))
        except (KeyError, ValueError):
            d = None
        if d != hoje:
            add("AVISO", "data do fecho diferente da data do sistema", "…" + t.strip() + "…",
                "usar a data do sistema: o gerador escreve a data do dia no lugar de <<Data ao finalizar>> "
                "(para a data do protocolo, gerar com --data AAAA-MM-DD)", i, m.group(0))

    # expediente anunciado: lembrete único por documento (não vale para o próprio Word de expedientes)
    if not any("OFÍCIO N" in t.upper() for k, t in itens):
        for i, (k, t) in enumerate(itens):
            if k in ("bloco", "nota", "ementa", "separador"):
                continue
            m = RX_EXPEDIENTE.search(t)
            if m:
                add("AVISO", "expediente anunciado na peça", "…" + t[max(0, m.start() - 40):m.end() + 40] + "…",
                    "entregar na mesma resposta o Word de expedientes com esse expediente pronto, com o endereço "
                    "preenchido quando houver fonte, e reenviá-lo a cada nova versão da peça "
                    "(references/oficios-e-expedientes.md)", i, m.group(0))
                break

    # antecedentes sem dados: campo ou condicional sobre antecedentes no corpo (um aviso por parágrafo)
    for i, (k, t) in enumerate(itens):
        if k in ("bloco", "nota", "ementa", "separador"):
            continue
        m = RX_ANTECEDENTE_SEM_DADO.search(t)
        if m:
            add("AVISO", "antecedentes sem dados nos autos", "…" + t[max(0, m.start() - 40):m.end() + 40] + "…",
                "antecedentes só com o que está nos autos (consulta integrada, certidão juntada, fichário, "
                "declarações); sem dado, deixar o tema fora da peça e, se útil, pedir a certidão só nos "
                "requerimentos (references/crianca-e-adolescente.md, seção 11-A)", i, m.group(0))

    # parágrafos e frases do corpo
    todas, abre_conector, abre_igual, anterior = [], 0, 0, ""
    seq_curtas, com_numero = 0, 0
    for i in corpo_idx:
        t = itens[i][1]
        fs = frases(t)
        p = n_pal(t)
        if p > 170:
            add("ERRO", "parágrafo longo (%d palavras)" % p, t[:70] + "…", "dividir em dois ou mais", i)
        elif p > 130:
            add("AVISO", "parágrafo longo (%d palavras)" % p, t[:70] + "…", "dividir quando mudar a ideia", i)
        if p >= 25 and fs and n_pal(fs[-1]) < 8 and not FORMULAS.match(fs[-1].strip()):
            add("AVISO", "possível remate curto", "…" + fs[-1], "terminar com a conclusão e a sua razão, em frase de tamanho normal", i, fs[-1][:60])
        if t.lower().startswith(CONECTORES):
            abre_conector += 1
        primeira = " ".join(t.split()[:2]).lower()
        abre_igual = abre_igual + 1 if (primeira == anterior and not primeira.startswith("considerando")) else 1
        if abre_igual == 3:
            add("AVISO", "três parágrafos abrindo com as mesmas palavras", primeira, "variar a construção", i)
        anterior = primeira
        if re.search(r"\?\s*(?:$|[A-ZÁÉÍÓÚ])", t):
            add("AVISO", "pergunta retórica", t[:70] + "…", "afirmar", i)
        if re.match(r"^[•\*\-]\s", t):
            add("AVISO", "marcador no corpo", t[:60], "escrever em prosa", i)
        if re.search(r"\d", t):
            com_numero += 1
        for m in re.finditer(r"“([^”]{40,})”(?!\s*\(?[^)]{0,60}(?:ID|fl\.|fls\.|p\.))", t):
            add("INFO", "trecho entre aspas sem ID/página", m.group(1)[:60] + "…", "indicar ID e página", i)
        for f in fs:
            todas.append(n_pal(f))
            if n_pal(f) > 70:
                add("AVISO", "frase com mais de 70 palavras", f[:70] + "…", "dividir", i, f[:60])
            elif simples and n_pal(f) > 25:
                add("AVISO", "frase longa para linguagem simples (%d palavras)" % n_pal(f), f[:70] + "…",
                    "frases curtas e em ordem direta (Lei 15.263/2025, art. 5º, I e II)", i, f[:60])
            seq_curtas = seq_curtas + 1 if (n_pal(f) < 7 and not FORMULAS.match(f.strip())) else 0
            if seq_curtas == 2 and not simples:
                add("AVISO", "frases curtas em série", f[:60], "juntar com conector que tenha função", i, f[:60])
        if len(re.findall(r"\b(?:próprio|própria|próprios|próprias)\b", t, flags=re.I)) >= 2:
            add("AVISO", "'próprio' repetido no parágrafo", t[:60] + "…", "usar só quando houver contraste real", i)
        if len(re.findall(r"\b(?:isso|tal)\b", t, flags=re.I)) >= 3:
            add("AVISO", "'isso/tal' sem referente claro", t[:60] + "…", "nomear o que se retoma", i)
        if simples:
            for m in JURIDIQUES.finditer(t):
                add("AVISO", "juridiquês em linguagem simples", "…" + t[max(0, m.start() - 30):m.end() + 30] + "…",
                    "palavra comum ou explicação no texto (Lei 15.263/2025, art. 5º, IV e V)", i, m.group(0))
            for m in RX_PASSIVA.finditer(t):
                add("INFO", "voz passiva", "…" + t[max(0, m.start() - 20):m.end() + 20] + "…",
                    "preferir a voz ativa (Lei 15.263/2025, art. 5º, XII)", i, m.group(0))
    if simples:  # siglas: o nome completo vem antes, na primeira vez (art. 5º, VIII)
        vistas = set()
        for i in corpo_idx:
            t = RX_ASPAS.sub(" ", itens[i][1])
            for m in RX_SIGLA.finditer(t):
                s = m.group(0)
                if s in vistas or s in SIGLAS_LIVRES or RX_ROMANO.match(s) or len(s) > 8:
                    continue
                vistas.add(s)
                if not re.search(r"\(\s*" + re.escape(s) + r"\s*\)", t[max(0, m.start() - 2):m.end() + 2]):
                    add("AVISO", "sigla sem o nome completo antes", s,
                        "escrever o nome por extenso e a sigla entre parênteses na primeira vez (Lei 15.263/2025, art. 5º, VIII)", i, s)

    # prazo sem artigo e lei na mesma frase (regra do gabinete)
    for i, (k, t) in enumerate(itens):
        if k not in ("corpo", "titulo"):
            continue
        for f in frases_brutas(RX_ASPAS.sub(" ", t)):
            for m in RX_PRAZO.finditer(f):
                if not RX_BASE.search(f):
                    add("AVISO", "prazo sem artigo e lei", "…" + f[max(0, m.start() - 40):m.end() + 40] + "…",
                        "pôr a base logo depois do prazo: (Lei n/aaaa, art. x) ou (Res. .../aaaa, art. x); ver references/prazos.md",
                        i, m.group(0))
                    break

    # dispositivos repetidos
    vistos = {}
    for k, t in itens:
        m = re.match(r"^(Art\.\s*\d+[ºo°]?)", t)
        if k == "bloco" and m:
            vistos[m.group(1)] = vistos.get(m.group(1), 0) + 1
    for art, n in vistos.items():
        if n > 1:
            add("ERRO", "dispositivo transcrito %d vezes" % n, art, "transcrever só na primeira citação")

    # notas de rodapé de conferência (dispositivo citado sem transcrição)
    definidas = {}
    for k, t in itens:
        if k == "nota":
            m = RX_DEF_NOTA.match(t)
            if m:
                definidas[m.group(1)] = m.group(2)
    segmentos = [[]]  # cada expediente conta à parte: a nota volta a valer na primeira menção de cada um
    for k, t in itens:
        if k == "separador":
            segmentos.append([])
        elif k != "nota":
            segmentos[-1].extend(RX_CHAMADA.findall(t))
    chamadas = [c for s in segmentos for c in s]
    for c in sorted(set(chamadas)):
        if c not in definidas:
            add("ERRO", "chamada de nota sem definição", "[^%s]" % c, "escrever a nota com o texto conferido e o link")
        elif any(s.count(c) > 1 for s in segmentos):
            add("AVISO", "nota chamada mais de uma vez", "[^%s]" % c, "nota só na primeira menção")
    for c, texto in definidas.items():
        if c not in chamadas:
            add("AVISO", "nota definida e não chamada", "[^%s]" % c, "chamar no texto ou apagar")
        if not re.search(r"https?://", texto):
            add("AVISO", "nota sem link para conferência", texto[:70] + "…", "pôr o link da fonte oficial")
        if "**" in texto and "grifei" not in texto.lower():
            add("AVISO", "negrito na nota sem (grifei)", texto[:70] + "…", "pôr (grifei) depois do trecho destacado")
        if RX_JURIS_NOTA.search(texto):
            add("ERRO", "jurisprudência em nota de rodapé", texto[:70] + "…",
                "levar para o texto: citação indireta, bloco literal, referência e link (escrita-humanizada.md, seção 5.3); "
                "a nota de rodapé é só para dispositivo de lei")
        elif not re.search(r"[\"“]", texto):
            add("INFO", "nota sem o texto do dispositivo", texto[:70] + "…",
                "transcrever o trecho citado, salvo menção à lei inteira")
    transcritos = set()
    for k, t in itens:
        m = re.match(r"^Art\.\s*([\d.]+)", t)
        if k == "bloco" and m:
            transcritos.add(m.group(1).rstrip("."))
    vistos_art = set()  # dispositivo já mencionado antes (a nota só cabe na primeira menção)
    for i, (k, t) in enumerate(itens):
        if k == "separador":
            vistos_art.clear()  # cada expediente tem a sua primeira menção
            continue
        if k != "corpo":
            continue
        tem_nota = bool(RX_CHAMADA.search(t))
        for m in re.finditer(r"\barts?\.\s*([\d.]+)", t, flags=re.I):
            num = m.group(1).rstrip(".")
            if not num or num in transcritos or num in vistos_art:
                continue
            vistos_art.add(num)
            if not tem_nota:
                ini = max(0, m.start() - 30)
                add("INFO", "dispositivo sem nota de conferência", "…" + t[ini:m.end() + 40] + "…",
                    "primeira menção sem transcrição: pôr nota com o texto conferido e o link", i, m.group(0))

    for i, (k, t) in enumerate(itens):
        for m in PENDENCIAS.finditer(t):
            ini = max(0, m.start() - 35)
            add("PENDÊNCIA", m.group(0), "…" + t[ini:m.end() + 35].replace("\n", " ") + "…",
                "dado a preencher pelo membro; listar na nota de entrega", i if k != "nota" else None, m.group(0))
    estat = {"frases": todas, "corpo": len(corpo_idx), "conector": abre_conector, "numero": com_numero}
    return ach, estat

def main(argv):
    caminho = [a for a in argv if not a.startswith("--")][0]
    itens = ler(caminho)
    ach, estat = verificar_itens(itens, publicacao="--publicacao" in argv,
                                 simples=True if "--simples" in argv else None)
    ordem = {"ERRO": 0, "PENDÊNCIA": 1, "AVISO": 2, "INFO": 3}
    ach.sort(key=lambda a: ordem[a[0]])
    cont = {"ERRO": 0, "PENDÊNCIA": 0, "AVISO": 0, "INFO": 0}
    for a in ach:
        cont[a[0]] += 1
        print("[%s] %s: %s  ->  %s" % (a[0], a[1], a[2], a[3]))
    print("\nRESUMO: %d erros, %d pendências, %d avisos, %d informações" % (cont["ERRO"], cont["PENDÊNCIA"], cont["AVISO"], cont["INFO"]))
    todas = estat["frases"]
    if len(todas) > 3:
        media, dp = statistics.mean(todas), statistics.pstdev(todas)
        print("FRASES DO CORPO: %d | média %.1f palavras | desvio %.1f | curtas (<8) %.0f%% | longas (>40) %.0f%% | máxima %d"
              % (len(todas), media, dp, 100.0 * sum(1 for x in todas if x < 8) / len(todas),
                 100.0 * sum(1 for x in todas if x > 40) / len(todas), max(todas)))
        print("PARÁGRAFOS DO CORPO: %d | abrindo com conector: %.0f%% | com número, data ou ID: %.0f%%"
              % (estat["corpo"], 100.0 * estat["conector"] / max(1, estat["corpo"]), 100.0 * estat["numero"] / max(1, estat["corpo"])))
    sys.exit(1 if cont["ERRO"] else 0)

if __name__ == "__main__":
    main(sys.argv[1:])
