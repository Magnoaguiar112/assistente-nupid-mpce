#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Calcula o vencimento de um prazo com o calendário de Fortaleza, do Ceará, do TJCE e do MPCE.

Uso:
    python3 calcular_prazo.py --inicio 04/12/2026 --dias 10 [--corridos]
                              [--ambito extrajudicial|judicial] [--quem proprio|terceiro]
                              [--suspensao-ic] [--sem-suspensao-cpc] [--calendario assets/calendario.json] [--json]

--inicio      dia do recebimento, da ciência, da publicação ou da intimação (o dia do começo,
              que não se conta)
--dias        número de dias do prazo; dias úteis, salvo --corridos
--ambito      extrajudicial (padrão): requisição, notificação, remessa ao Conselho Superior,
              prazo do procedimento; judicial: prazo processual (pula também os dias sem
              expediente forense do TJCE e suspende a contagem de 20/12 a 20/01, CPC, art. 220)
--quem        proprio (padrão): prazo do próprio MP; dia de ponto facultativo ainda não
              confirmado conta como útil, para o vencimento nunca passar da data segura;
              terceiro: prazo do destinatário (resposta a ofício); o mesmo dia é pulado, para
              não reiterar antes da hora
--suspensao-ic  suspende a contagem de 20/12 a 20/01 (Res. CNMP 23/2007, art. 9º, § 2º; há
              exceções no próprio parágrafo: conferir antes de usar)

Regras de contagem: exclui o dia do começo e inclui o do vencimento; o começo e o vencimento que
caírem em dia de expediente reduzido passam para o dia útil seguinte; o vencimento em dia sem
expediente passa para o primeiro dia útil seguinte (CPC, arts. 219, 220 e 224; no procedimento
extrajudicial, de forma supletiva, CPC, art. 15). Os prazos do ECA correm em dias corridos (Lei
8.069/1990, art. 152, § 2º): usar --corridos.

O calendário (assets/calendario.json) traz os feriados fixos e móveis e os atos de cada ano. Ano
sem atos carregados gera aviso: conferir as portarias do TJCE e da PGJ e atualizar o arquivo.
Só biblioteca padrão.
"""
import argparse
import datetime as dt
import json
import os
import sys

DIAS_SEMANA = ["seg", "ter", "qua", "qui", "sex", "sáb", "dom"]


def pascoa(ano):
    """Domingo de Páscoa (algoritmo gregoriano anônimo)."""
    a, b, c = ano % 19, ano // 100, ano % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l_ = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l_) // 451
    mes = (h + l_ - 7 * m + 114) // 31
    dia = (h + l_ - 7 * m + 114) % 31 + 1
    return dt.date(ano, mes, dia)


def ler_data(s):
    s = s.strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d/%m/%y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    raise SystemExit("Data inválida: %s (use dd/mm/aaaa)" % s)


def fmt(d):
    return "%s %s" % (DIAS_SEMANA[d.weekday()], d.strftime("%d/%m/%Y"))


def intervalo(item):
    if "data" in item:
        return [dt.date.fromisoformat(item["data"])]
    a, b = dt.date.fromisoformat(item["de"]), dt.date.fromisoformat(item["ate"])
    return [a + dt.timedelta(n) for n in range((b - a).days + 1)]


class Calendario:
    def __init__(self, caminho, ambito, quem):
        self.c = json.load(open(caminho, encoding="utf-8"))
        self.ambito, self.quem = ambito, quem
        self.dias = {}      # data -> (classe, nome, fonte)
        self.anos_vistos = set()
        self.avisados = set()
        self.avisos = []

    def _carregar(self, ano, avisar=True):
        atos = self.c.get("anos", {}).get(str(ano))
        if atos is None and avisar and ano not in self.avisados:
            self.avisados.add(ano)
            self.avisos.append("Calendário de %d sem os atos do TJCE e da PGJ: pontos facultativos podem faltar; "
                               "conferir e atualizar assets/calendario.json." % ano)
        if ano in self.anos_vistos:
            return
        self.anos_vistos.add(ano)
        atos = atos or {}
        confirmados = set(atos.get("confirmados", []))
        mpce = {d for it in atos.get("mpce", []) for d in intervalo(it)}
        for f in self.c.get("fixos", []):
            d = dt.date(ano, int(f["dia"][:2]), int(f["dia"][3:]))
            if f["tipo"] == "feriado" or (f["tipo"] == "judicial" and self.ambito == "judicial"):
                self.dias.setdefault(d, ("feriado" if f["tipo"] == "feriado" else "sem expediente forense",
                                         f["nome"], f["fonte"]))
        p = pascoa(ano)
        for m in self.c.get("moveis", []):
            d = p + dt.timedelta(m["pascoa"])
            if m["tipo"] == "feriado":
                self.dias.setdefault(d, ("feriado", m["nome"], m["fonte"]))
            elif m["tipo"] == "reduzido":
                self.dias.setdefault(d, ("expediente reduzido", m["nome"], m["fonte"]))
            elif m["tipo"] == "ponto":
                certo = (self.ambito == "judicial" and d.isoformat() in confirmados) or d in mpce
                self.dias.setdefault(d, ("ponto facultativo" if certo else "ponto facultativo provável",
                                         m["nome"], atos.get("fonte", m["fonte"]) if certo else m["fonte"]))
        for it in atos.get("feriado", []):
            for d in intervalo(it):
                self.dias[d] = ("feriado", it["nome"], it["fonte"])
        if self.ambito == "judicial":
            for it in atos.get("judicial", []):
                for d in intervalo(it):
                    self.dias.setdefault(d, ("sem expediente forense", it["nome"], it["fonte"]))
        else:
            for it in atos.get("mpce", []):
                for d in intervalo(it):
                    self.dias.setdefault(d, ("sem expediente no MPCE", it["nome"], it["fonte"]))

    def info(self, d):
        self._carregar(d.year - 1, avisar=False)  # atos que atravessam o ano (recesso de dezembro a janeiro)
        self._carregar(d.year)
        if d.weekday() >= 5:
            return ("fim de semana", "", "")
        return self.dias.get(d)

    def util(self, d):
        i = self.info(d)
        if i is None or i[0] == "expediente reduzido":
            return True
        if i[0] == "ponto facultativo provável":
            return self.quem == "proprio"
        return False

    def reduzido(self, d):
        i = self.info(d)
        return i is not None and i[0] == "expediente reduzido"


def suspenso(d, ativo):
    return ativo and ((d.month == 12 and d.day >= 20) or (d.month == 1 and d.day <= 20))


def calcular(inicio, dias, corridos=False, ambito="extrajudicial", quem="proprio", suspensao_ic=False,
             suspensao_cpc=True, caminho=None):
    caminho = caminho or os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "assets", "calendario.json")
    cal = Calendario(caminho, ambito, quem)
    susp = (ambito == "judicial" and suspensao_cpc) or suspensao_ic
    pulados, d, contados = [], inicio, 0
    while contados < dias:
        d += dt.timedelta(1)
        if suspenso(d, susp):
            if (d.month, d.day) in ((12, 20), (1, 20)):
                pulados.append((d, "suspensão da contagem de 20/12 a 20/01",
                                "CPC, art. 220" if ambito == "judicial" else "Res. CNMP 23/2007, art. 9º, § 2º"))
            continue
        if corridos:
            contados += 1
            continue
        if not cal.util(d):
            classe, nome, fonte = cal.info(d)
            pulados.append((d, classe if classe == "fim de semana" else "%s: %s" % (classe, nome), fonte))
            continue
        if contados == 0 and cal.reduzido(d):
            pulados.append((d, "começo protraído: %s" % cal.info(d)[1], "CPC, art. 224, § 1º"))
            continue
        contados += 1
    venc = d
    while suspenso(venc, susp) or not cal.util(venc) or cal.reduzido(venc):
        i = cal.info(venc)
        motivo = ("suspensão de 20/12 a 20/01" if suspenso(venc, susp) else
                  ("%s: %s" % (i[0], i[1]) if i and i[0] != "fim de semana" else "fim de semana"))
        pulados.append((venc, "vencimento protraído (%s)" % motivo, "CPC, art. 224, § 1º"))
        venc += dt.timedelta(1)
    provaveis = sorted({x for x, i in cal.dias.items() if i[0] == "ponto facultativo provável" and inicio < x <= venc})
    return {"inicio": inicio, "vencimento": venc, "dias": dias, "corridos": corridos, "ambito": ambito,
            "quem": quem, "pulados": pulados, "provaveis": [(x, cal.dias[x][1]) for x in provaveis],
            "avisos": cal.avisos, "suspensao": susp}


def main():
    ap = argparse.ArgumentParser(description="Vencimento de prazo com o calendário de Fortaleza, do TJCE e do MPCE.")
    ap.add_argument("--inicio", required=True)
    ap.add_argument("--dias", type=int, required=True)
    ap.add_argument("--corridos", action="store_true")
    ap.add_argument("--ambito", choices=["extrajudicial", "judicial"], default="extrajudicial")
    ap.add_argument("--quem", choices=["proprio", "terceiro"], default="proprio")
    ap.add_argument("--suspensao-ic", action="store_true")
    ap.add_argument("--sem-suspensao-cpc", action="store_true")
    ap.add_argument("--calendario", default=None)
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args()
    r = calcular(ler_data(a.inicio), a.dias, a.corridos, a.ambito, a.quem, a.suspensao_ic,
                 not a.sem_suspensao_cpc, a.calendario)
    if a.json:
        print(json.dumps({"inicio": r["inicio"].isoformat(), "vencimento": r["vencimento"].isoformat(),
                          "pulados": [(x.isoformat(), m) for x, m, _ in r["pulados"]],
                          "provaveis": [(x.isoformat(), m) for x, m in r["provaveis"]], "avisos": r["avisos"]},
                         ensure_ascii=False))
        return
    tipo = "dias corridos" if r["corridos"] else "dias úteis"
    print("Início (dia do começo, não contado): %s" % fmt(r["inicio"]))
    print("Prazo: %d %s, âmbito %s, prazo %s" % (r["dias"], tipo, r["ambito"],
                                                 "do próprio MP" if r["quem"] == "proprio" else "de terceiro"))
    print("VENCIMENTO: %s" % fmt(r["vencimento"]))
    if r["pulados"]:
        print("Dias que não contaram ou deslocaram a data:")
        vistos = set()
        for x, m, f in r["pulados"]:
            if (x, m) in vistos:
                continue
            vistos.add((x, m))
            print("  %s  %s%s" % (fmt(x), m, " (%s)" % f if f else ""))
    for x, m in r["provaveis"]:
        print("Atenção: %s (%s) é ponto facultativo provável, ainda sem ato confirmado; %s." % (
            fmt(x), m, "contei como dia útil, porque o prazo é do MP" if r["quem"] == "proprio"
            else "não contei, porque o prazo é do destinatário"))
    for av in r["avisos"]:
        print("Aviso: " + av)
    base = ("CPC, arts. 219, 220 e 224" if r["ambito"] == "judicial"
            else "exclusão do dia do começo e inclusão do vencimento, CPC, art. 224, de forma supletiva (CPC, art. 15)")
    print("Base da contagem: %s." % base)


if __name__ == "__main__":
    main()
