#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Lê autos (PDF, imagens, DOCX, TXT) página por página, com OCR onde não há texto.

Uso:
    python3 ler_autos.py ARQUIVO [ARQUIVO ...] [--saida PASTA] [--dpi 300]
                         [--paginas 1-20,35] [--forcar-ocr] [--sem-ocr]
                         [--instalar-ocr] [--workers 4] [--lang por]

Para cada arquivo, grava em PASTA/<nome do arquivo>/:
    texto.md          texto integral, com um cabeçalho por página:
                      === p. 12 do PDF | PJe ID 123456789, pág. 3 | fl. 45 | fonte: OCR ===
    indice.md         resumo: páginas lidas por texto, por OCR e sem leitura;
                      documentos do PJe (ID, páginas do PDF, título provável);
                      páginas que precisam de leitura visual.
    paginas.json      os mesmos dados por página, para consulta programática.
    paginas_para_ler/ imagens PNG das páginas que nem o OCR conseguiu ler
                      (abrir cada uma e ler visualmente).

O que o script reconhece:
    carimbo do PJe ("Num. 123456789 - Pág. 3") -> ID e página do documento no PJe;
    folha em linha própria ("fls. 45", "fl. 45", "Folha 45") -> folha dos autos;
    "Página 3 de 10" -> paginação interna do documento.

Dependências: poppler (pdftotext, pdftoppm, pdfinfo) e tesseract com o idioma
"por". Sem o tesseract, as páginas sem texto vão para paginas_para_ler/.
Com --instalar-ocr, o script tenta instalar o que falta (apt-get no Linux,
Homebrew no macOS) e baixar o idioma português do repositório oficial do
tesseract; use só com a autorização de quem é dono da máquina.
Só usa a biblioteca padrão do Python (3.8 ou mais recente).
"""
import argparse
import concurrent.futures as cf
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.request
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

MIN_CHARS_CORPO = 60          # abaixo disso, a página é tratada como sem texto
PDF_EXT = {".pdf"}
IMG_EXT = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".gif"}
TXT_EXT = {".txt", ".md", ".csv"}
DOCX_EXT = {".docx"}
OUTROS_PANDOC = {".odt", ".rtf", ".doc", ".html", ".htm"}
MIDIA_EXT = {".mp3", ".mp4", ".m4a", ".wav", ".ogg", ".opus", ".mov", ".avi", ".mkv", ".webm"}

RX_PJE = re.compile(r"Num\.\s*(\d{5,12})\s*-\s*P[áa]g\.\s*(\d{1,4})", re.I)
RX_FOLHA = re.compile(r"^\s*(?:fls?\.?|folha)\s*(\d{1,5})\s*$", re.I | re.M)
RX_PAGINA_DE = re.compile(r"P[áa]gina\s+(\d{1,4})\s+de\s+(\d{1,4})", re.I)
RX_CARIMBO = re.compile(
    r"(Assinado eletronicamente por|Num\.\s*\d{5,12}\s*-\s*P[áa]g\.|https?://\S*pje|"
    r"N[úu]mero do documento:|Este documento [ée] c[óo]pia do original|"
    r"para conferir o original|Documento assinado digitalmente|c[óo]digo verificador|"
    r"^\s*(?:fls?\.?|folha)\s*\d{1,5}\s*$)", re.I | re.M)


def tem(cmd):
    return shutil.which(cmd) is not None


def rodar(args, timeout=600, entrada=None):
    return subprocess.run(args, capture_output=True, timeout=timeout, input=entrada)


# --------------------------------------------------------------------------- OCR
class OCR:
    def __init__(self, lang="por", instalar=False):
        self.lang = lang
        self.tessdata = None
        self.ok = False
        self.aviso = ""
        if not tem("tesseract") and instalar:
            self._instalar_tesseract()
        if not tem("tesseract"):
            self.aviso = ("tesseract não encontrado: as páginas sem texto foram convertidas em imagem "
                          "(paginas_para_ler/) para leitura visual")
            return
        langs = self._idiomas()
        if lang not in langs and instalar:
            self._baixar_idioma(lang)
            langs = self._idiomas()
        if lang in langs:
            self.ok = True
        elif "eng" in langs:
            self.lang = "eng"
            self.ok = True
            self.aviso = ("idioma '%s' do tesseract não encontrado; OCR feito em inglês, "
                          "conferir acentos e cedilhas" % lang)
        else:
            self.aviso = "tesseract sem idiomas utilizáveis; páginas sem texto vão para leitura visual"

    def _idiomas(self):
        args = ["tesseract", "--list-langs"]
        if self.tessdata:
            args[1:1] = ["--tessdata-dir", self.tessdata]
        try:
            r = rodar(args, timeout=60)
            saida = (r.stdout + r.stderr).decode("utf-8", "ignore").split()
            return set(x.strip() for x in saida if re.fullmatch(r"[a-z_]{3,10}", x.strip()))
        except Exception:
            return set()

    def _instalar_tesseract(self):
        try:
            if sys.platform.startswith("linux") and tem("apt-get") and os.geteuid() == 0:
                rodar(["apt-get", "update", "-qq"], timeout=600)
                rodar(["apt-get", "install", "-y", "-qq", "tesseract-ocr", "tesseract-ocr-por"], timeout=1200)
            elif sys.platform == "darwin" and tem("brew"):
                rodar(["brew", "install", "tesseract", "tesseract-lang"], timeout=3600)
        except Exception as e:  # sem rede ou sem permissão
            print("Aviso: não foi possível instalar o tesseract (%s)" % e, file=sys.stderr)

    def _baixar_idioma(self, lang):
        destino = Path.home() / ".cache" / "ler_autos" / "tessdata"
        destino.mkdir(parents=True, exist_ok=True)
        url = "https://github.com/tesseract-ocr/tessdata_fast/raw/main/%s.traineddata" % lang
        alvo = destino / ("%s.traineddata" % lang)
        try:
            if not alvo.exists():
                urllib.request.urlretrieve(url, str(alvo))
            self.tessdata = str(destino)
        except Exception as e:
            print("Aviso: não foi possível baixar o idioma %s (%s)" % (lang, e), file=sys.stderr)

    def imagem(self, caminho_img):
        args = ["tesseract", str(caminho_img), "stdout", "-l", self.lang, "--psm", "3"]
        if self.tessdata:
            args[1:1] = ["--tessdata-dir", self.tessdata]
        r = rodar(args, timeout=600)
        return r.stdout.decode("utf-8", "ignore")


# --------------------------------------------------------------------------- PDF
def paginas_pdf(caminho):
    if tem("pdfinfo"):
        r = rodar(["pdfinfo", str(caminho)], timeout=120)
        m = re.search(r"Pages:\s+(\d+)", r.stdout.decode("utf-8", "ignore"))
        if m:
            return int(m.group(1))
    try:
        import pypdf  # opcional
        return len(pypdf.PdfReader(str(caminho)).pages)
    except Exception:
        return 0


def texto_pdf(caminho, total):
    """Lista com o texto de cada página (camada de texto, sem OCR)."""
    if tem("pdftotext"):
        r = rodar(["pdftotext", "-layout", "-enc", "UTF-8", str(caminho), "-"], timeout=1800)
        partes = r.stdout.decode("utf-8", "ignore").split("\f")
        partes = partes[:total] + [""] * max(0, total - len(partes))
        return partes
    try:
        import pypdf
        leitor = pypdf.PdfReader(str(caminho))
        return [(p.extract_text() or "") for p in leitor.pages]
    except Exception:
        return [""] * total


def renderizar(caminho, pagina, dpi, pasta):
    base = Path(pasta) / ("p%05d" % pagina)
    r = rodar(["pdftoppm", "-r", str(dpi), "-f", str(pagina), "-l", str(pagina), "-png",
               "-singlefile", str(caminho), str(base)], timeout=600)
    png = base.with_suffix(".png")
    return png if png.exists() else None


def corpo_sem_carimbo(texto):
    return RX_CARIMBO.sub(" ", texto or "")


def precisa_ocr(texto):
    corpo = corpo_sem_carimbo(texto)
    util = re.sub(r"\s+", "", corpo)
    if len(util) < MIN_CHARS_CORPO:
        return True
    lixo = sum(1 for c in util if not (c.isalnum() or c in ".,;:()/-ºª§%$\"'“”‘’!?[]"))
    if "(cid:" in corpo or lixo / max(1, len(util)) > 0.35:
        return True
    return False


def metadados(texto):
    dados = {}
    m = list(RX_PJE.finditer(texto or ""))
    if m:
        dados["pje_id"], dados["pje_pag"] = m[-1].group(1), int(m[-1].group(2))
    f = RX_FOLHA.findall(texto or "")
    if f:
        dados["folha"] = int(f[0])
    p = RX_PAGINA_DE.search(texto or "")
    if p:
        dados["pagina_de"] = "%s de %s" % (p.group(1), p.group(2))
    return dados


def titulo_provavel(texto):
    for linha in (texto or "").splitlines():
        l = linha.strip()
        if len(l) < 4 or RX_CARIMBO.search(l) or re.fullmatch(r"[\d\W_]+", l):
            continue
        if re.match(r"(?i)(poder judici|tribunal de justi|minist[ée]rio p[úu]blico|estado do cear)", l):
            continue
        return re.sub(r"\s{2,}", " ", l)[:110]
    return ""


def intervalo(txt, total):
    if not txt:
        return list(range(1, total + 1))
    pags = set()
    for parte in txt.split(","):
        parte = parte.strip()
        if "-" in parte:
            a, b = parte.split("-", 1)
            pags.update(range(int(a), int(b) + 1))
        elif parte:
            pags.add(int(parte))
    return sorted(p for p in pags if 1 <= p <= total)


def ler_pdf(caminho, args, ocr, pasta_saida):
    total = paginas_pdf(caminho)
    if total == 0:
        return [], "não foi possível abrir o PDF (protegido, corrompido ou vazio)"
    textos = texto_pdf(caminho, total)
    alvo = intervalo(args.paginas, total)
    paginas = []
    for n in alvo:
        t = textos[n - 1] if n - 1 < len(textos) else ""
        paginas.append({"pdf_pagina": n, "texto": t, "fonte": "texto",
                        "precisa_ocr": args.forcar_ocr or precisa_ocr(t)})
    pendentes = [p for p in paginas if p["precisa_ocr"]]
    aviso = ""
    if pendentes and not args.sem_ocr and tem("pdftoppm"):
        tmp = tempfile.mkdtemp(prefix="ocr_")

        dpi_render = args.dpi if ocr.ok else 150

        def trabalho(pag):
            png = renderizar(caminho, pag["pdf_pagina"], dpi_render, tmp)
            if png is None:
                return pag, None, ""
            texto = ocr.imagem(png) if ocr.ok else ""
            return pag, png, texto

        feitos = 0
        with cf.ThreadPoolExecutor(max_workers=max(1, args.workers)) as ex:
            for pag, png, texto in ex.map(trabalho, pendentes):
                feitos += 1
                if feitos % 20 == 0:
                    print("  OCR: %d de %d páginas" % (feitos, len(pendentes)), file=sys.stderr)
                norm = re.sub(r"\s+", " ", texto or "")
                carimbo = "\n".join(l.strip() for l in (pag["texto"] or "").splitlines()
                                    if RX_CARIMBO.search(l) and re.sub(r"\s+", " ", l.strip()) not in norm)
                if ocr.ok and len(re.sub(r"\s+", "", corpo_sem_carimbo(texto))) >= 25:
                    pag["texto"] = texto + ("\n" + carimbo if carimbo else "")
                    pag["fonte"] = "OCR"
                else:
                    pag["fonte"] = "sem leitura"
                    if png is not None:
                        destino = Path(pasta_saida) / "paginas_para_ler"
                        destino.mkdir(parents=True, exist_ok=True)
                        final = destino / ("pagina_%04d.png" % pag["pdf_pagina"])
                        if dpi_render > 150:  # imagem menor para leitura visual
                            png2 = renderizar(caminho, pag["pdf_pagina"], 150, tmp)
                            shutil.copy(str(png2 or png), str(final))
                        else:
                            shutil.copy(str(png), str(final))
                        pag["imagem"] = str(final)
        shutil.rmtree(tmp, ignore_errors=True)
    elif pendentes and args.sem_ocr:
        for p in pendentes:
            p["fonte"] = "sem leitura (OCR desligado)"
    elif pendentes:
        aviso = "pdftoppm não encontrado: páginas sem texto não puderam ser processadas"
        for p in pendentes:
            p["fonte"] = "sem leitura"
    for p in paginas:
        p.update(metadados(p["texto"]))
    return paginas, aviso


# --------------------------------------------------------------------------- outros formatos
def ler_docx(caminho):
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with zipfile.ZipFile(str(caminho)) as z:
        raiz = ET.fromstring(z.read("word/document.xml"))
    linhas = []
    for p in raiz.iter(W + "p"):
        linhas.append("".join(t.text or "" for t in p.iter(W + "t")))
    return "\n".join(linhas)


def ler_arquivo(caminho, args, ocr, pasta_saida):
    ext = caminho.suffix.lower()
    if ext in PDF_EXT:
        return ler_pdf(caminho, args, ocr, pasta_saida)
    if ext in IMG_EXT:
        if not ocr.ok:
            destino = Path(pasta_saida) / "paginas_para_ler"
            destino.mkdir(parents=True, exist_ok=True)
            shutil.copy(str(caminho), str(destino / caminho.name))
            return [{"pdf_pagina": 1, "texto": "", "fonte": "sem leitura", "imagem": str(destino / caminho.name)}], ocr.aviso
        t = ocr.imagem(caminho)
        pag = {"pdf_pagina": 1, "texto": t, "fonte": "OCR"}
        pag.update(metadados(t))
        return [pag], ""
    if ext in DOCX_EXT:
        t = ler_docx(caminho)
        return [{"pdf_pagina": 1, "texto": t, "fonte": "texto"}], ""
    if ext in TXT_EXT:
        t = caminho.read_text(encoding="utf-8", errors="ignore")
        return [{"pdf_pagina": 1, "texto": t, "fonte": "texto"}], ""
    if ext in OUTROS_PANDOC and tem("pandoc"):
        r = rodar(["pandoc", str(caminho), "-t", "plain", "--wrap=none"], timeout=600)
        return [{"pdf_pagina": 1, "texto": r.stdout.decode("utf-8", "ignore"), "fonte": "texto"}], ""
    if ext in MIDIA_EXT:
        return [], "arquivo de áudio ou vídeo: o script não transcreve; pedir a transcrição ou a ata ao membro"
    return [], "formato não suportado (%s)" % ext


# --------------------------------------------------------------------------- saída
def cabecalho(p, multipagina):
    partes = ["p. %d do PDF" % p["pdf_pagina"]] if multipagina else ["documento"]
    if p.get("pje_id"):
        partes.append("PJe ID %s, pág. %s" % (p["pje_id"], p.get("pje_pag", "?")))
    if p.get("folha"):
        partes.append("fl. %d" % p["folha"])
    if p.get("pagina_de"):
        partes.append("página %s" % p["pagina_de"])
    partes.append("fonte: %s" % p["fonte"])
    return "=== " + " | ".join(partes) + " ==="


def gravar(caminho, paginas, aviso, pasta):
    pasta.mkdir(parents=True, exist_ok=True)
    multi = caminho.suffix.lower() in PDF_EXT
    with open(pasta / "texto.md", "w", encoding="utf-8") as f:
        f.write("# %s\n\n" % caminho.name)
        for p in paginas:
            f.write(cabecalho(p, multi) + "\n")
            f.write((p["texto"] or "").strip() + "\n\n")
    # documentos do PJe
    docs, atual = [], None
    for p in paginas:
        pid = p.get("pje_id")
        if pid and (atual is None or atual["id"] != pid):
            atual = {"id": pid, "inicio": p["pdf_pagina"], "fim": p["pdf_pagina"],
                     "titulo": titulo_provavel(corpo_sem_carimbo(p["texto"]))}
            docs.append(atual)
        elif pid and atual:
            atual["fim"] = p["pdf_pagina"]
    cont = {}
    for p in paginas:
        cont[p["fonte"]] = cont.get(p["fonte"], 0) + 1
    sem = [p for p in paginas if p["fonte"].startswith("sem leitura")]
    folhas = [p["folha"] for p in paginas if p.get("folha")]
    with open(pasta / "indice.md", "w", encoding="utf-8") as f:
        f.write("# Índice de leitura: %s\n\n" % caminho.name)
        f.write("Páginas processadas: %d (%s)\n\n" % (len(paginas), ", ".join("%s: %d" % kv for kv in sorted(cont.items()))))
        if aviso:
            f.write("Aviso: %s\n\n" % aviso)
        if folhas:
            faixa = ("fl. %d" % folhas[0]) if min(folhas) == max(folhas) else ("da fl. %d à fl. %d" % (min(folhas), max(folhas)))
            f.write("Folhas identificadas: %s (conferir as páginas sem folha legível).\n\n" % faixa)
        if docs:
            f.write("## Documentos do PJe\n\n| ID | Páginas do PDF | Título provável |\n|---|---|---|\n")
            for d in docs:
                f.write("| %s | %s | %s |\n" % (d["id"], d["inicio"] if d["inicio"] == d["fim"] else "%d a %d" % (d["inicio"], d["fim"]), d["titulo"].replace("|", "/")))
            f.write("\n")
        if sem:
            f.write("## Páginas sem leitura (abrir as imagens e ler visualmente)\n\n")
            for p in sem:
                f.write("- p. %d do PDF%s\n" % (p["pdf_pagina"], (": " + p["imagem"]) if p.get("imagem") else ""))
            f.write("\nNão presumir o conteúdo dessas páginas. Se continuarem ilegíveis, marcar [CONFERIR] e avisar o membro.\n")
    with open(pasta / "paginas.json", "w", encoding="utf-8") as f:
        json.dump([dict({k: v for k, v in p.items() if k != "texto"}, caracteres=len(p["texto"] or ""))
                   for p in paginas], f, ensure_ascii=False, indent=1)
    return cont, docs, sem


def main():
    ap = argparse.ArgumentParser(description="Lê autos com OCR e identifica ID/página do PJe e folhas.")
    ap.add_argument("arquivos", nargs="+")
    ap.add_argument("--saida", default="autos_lidos")
    ap.add_argument("--dpi", type=int, default=300)
    ap.add_argument("--paginas", default="")
    ap.add_argument("--forcar-ocr", action="store_true")
    ap.add_argument("--sem-ocr", action="store_true")
    ap.add_argument("--instalar-ocr", action="store_true")
    ap.add_argument("--workers", type=int, default=min(4, os.cpu_count() or 1))
    ap.add_argument("--lang", default="por")
    args = ap.parse_args()

    ocr = OCR(args.lang, instalar=args.instalar_ocr)
    if ocr.aviso:
        print("Aviso: " + ocr.aviso, file=sys.stderr)
    entradas = []
    for a in args.arquivos:
        c = Path(a)
        if c.is_dir():
            entradas += sorted(x for x in c.rglob("*") if x.is_file())
        elif c.exists():
            entradas.append(c)
        else:
            print("Não encontrado: %s" % a, file=sys.stderr)
    if not entradas:
        sys.exit(2)
    saida = Path(args.saida)
    usados = set()
    for c in entradas:
        nome = re.sub(r"[^\w.-]+", "_", c.stem)[:60] or "arquivo"
        while nome in usados:
            nome += "_"
        usados.add(nome)
        pasta = saida / nome
        print("Lendo %s ..." % c.name, file=sys.stderr)
        paginas, aviso = ler_arquivo(c, args, ocr, pasta)
        if not paginas:
            print("- %s: %s" % (c.name, aviso))
            continue
        aviso = "; ".join(x for x in (aviso, ocr.aviso if any(p["fonte"] != "texto" for p in paginas) else "") if x)
        cont, docs, sem = gravar(c, paginas, aviso, pasta)
        print("- %s: %d páginas (%s); %d documentos do PJe; %d sem leitura -> %s"
              % (c.name, len(paginas), ", ".join("%s %d" % kv for kv in sorted(cont.items())), len(docs), len(sem), pasta))


if __name__ == "__main__":
    main()
