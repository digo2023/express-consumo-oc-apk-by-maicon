# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import re
import unicodedata
from dataclasses import dataclass, asdict
from datetime import datetime
from collections import defaultdict
from typing import Dict, Iterable, List, Optional, Tuple

import pandas as pd
import pdfplumber
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, Image

DIAS_PT = {
    0: "segunda-feira", 1: "terça-feira", 2: "quarta-feira", 3: "quinta-feira",
    4: "sexta-feira", 5: "sábado", 6: "domingo",
}

UNIDADES = {"KG", "LT", "UN", "PC", "CX"}

class ErroAnalitico(Exception):
    pass

@dataclass
class ItemAnalitico:
    data: str
    turno: str
    servico: str
    codigo: str
    item: str
    un: str
    qtd: float
    categoria: str


def sem_acento(txt: object) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", str(txt or "")) if unicodedata.category(c) != "Mn")


def br_float(valor: object) -> float:
    s = str(valor or "").strip().replace(" ", "")
    if not s:
        return 0.0
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def fmt_qtd(valor: float) -> str:
    return f"{float(valor):,.3f}".replace(",", "X").replace(".", ",").replace("X", ".")


def parse_periodo(texto: str) -> Tuple[datetime, datetime]:
    m = re.search(r"(\d{2}/\d{2}/\d{4})\s*(?:a|até|-)\s*(\d{2}/\d{2}/\d{4})", texto or "", re.I)
    if not m:
        raise ErroAnalitico("Período inválido. Use o formato: 07/05/2026 a 13/05/2026")
    ini = datetime.strptime(m.group(1), "%d/%m/%Y")
    fim = datetime.strptime(m.group(2), "%d/%m/%Y")
    if fim < ini:
        raise ErroAnalitico("A data final não pode ser menor que a data inicial.")
    return ini, fim


def data_para_str(d: datetime) -> str:
    return d.strftime("%d/%m/%Y")


def data_no_periodo(data: str, ini: datetime, fim: datetime) -> bool:
    try:
        d = datetime.strptime(data, "%d/%m/%Y")
        return ini <= d <= fim
    except Exception:
        return False


def nome_dia(data: str) -> str:
    try:
        return DIAS_PT[datetime.strptime(data, "%d/%m/%Y").weekday()]
    except Exception:
        return ""


def normalizar_turno_servico(texto: object) -> Tuple[str, str]:
    s = sem_acento(texto).upper()
    if "CEIA" in s:
        return "C", "Ceia"
    if "JANT" in s:
        return "B", "Janta"
    if "ALMOC" in s or "ALMOCO" in s:
        return "A", "Almoço"
    return "", ""


def label_turnos(turnos: Iterable[str]) -> str:
    ts = set(turnos)
    if ts == {"A", "B", "C"}:
        return "Todos os turnos: A Almoço, B Janta e C Ceia"
    mapa = {"A": "A Almoço", "B": "B Janta", "C": "C Ceia"}
    return ", ".join(mapa[t] for t in ["A", "B", "C"] if t in ts) or "Turno não informado"


def categoria_item(nome: object, codigo: str = "") -> str:
    s = sem_acento(nome).upper()
    cod = str(codigo or "")
    # Temperos gourmet são condimentos, não proteína, mesmo contendo BOVINOS/SUINOS no nome.
    if "TEMPERO GOURMET" in s:
        return "NÃO PERECÍVEIS"
    termos_horti_prioritarios = [
        "AGRIAO", "AGRIÃO", "COUVE", "MORANGA", "BATATA INGLESA", "BATATA DOCE",
        "ALFACE", "TOMATE", "CEBOLA", "CENOURA", "BETERRABA", "ABOBRINHA", "CHUCHU",
        "REPOLHO", "RABANETE", "MAMAO", "MAMÃO", "MELAO", "MELÃO", "MACA", "MAÇA",
        "BANANA", "LARANJA", "LIMAO", "LIMÃO", "ABACAXI", "PIMENTAO", "PIMENTÃO",
        "TEMPERO VERDE", "ALHO", "HORTIFRUTI", "MELANCIA", "PEPINO", "VAGEM"
    ]
    if any(t in s for t in termos_horti_prioritarios):
        return "HORTIFRUTI"
    termos_proteina = [
        "CARNE", "FRANGO", "BOVINA", "BOVINO", "SUINA", "SUINO", "LINGUICA", "CALABRESA",
        "HAMBURGUER", "SASSAMI", "PEIXE", "PESCADA", "OVO", "QUEIJO", "MUSSARELA", "BACON", "PANCETA",
        "ALCATRA", "BISTECA", "FIGADO", "SALSICHA", "FEIJOADA", "COXINHA DA ASA", "FRALDINHA", "KIBE",
    ]
    if cod.startswith("1.01.") or cod.startswith("1.11.") or cod.startswith("1.02.03."):
        return "PROTEÍNAS"
    if any(t in s for t in termos_proteina):
        return "PROTEÍNAS"

    return "NÃO PERECÍVEIS"


def extrair_texto_pdf(caminho_pdf: str) -> str:
    if not caminho_pdf or not os.path.exists(caminho_pdf):
        raise ErroAnalitico(f"PDF não encontrado: {caminho_pdf}")
    partes: List[str] = []
    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            for page in pdf.pages:
                partes.append(page.extract_text(x_tolerance=1, y_tolerance=3) or "")
    except Exception as exc:
        raise ErroAnalitico(f"Não consegui ler o PDF: {os.path.basename(caminho_pdf)}. Erro: {exc}") from exc
    texto = "\n".join(partes).strip()
    if not texto:
        raise ErroAnalitico("O PDF não retornou texto legível. Verifique se não é imagem escaneada.")
    return texto


def _limpar_nome_item(nome: str) -> str:
    nome = re.sub(r"\s+", " ", nome or "").strip()
    nome = re.sub(r"\b(Previsto|Prevista|Per Capita|PerCapita|Qtde|Qtd|Quantidade|Refeicoes|Refeições)\b.*$", "", nome, flags=re.I).strip()
    nome = nome.replace("  ", " ").strip(" -;,.")
    return nome.upper()


# Padrão correto da Requisição Analítica Teknisa:
# código + produto + QUANTIDADE PREVISTA + per capita + UN + refeições/estimativa.
# O erro anterior pegava a quantidade final de refeições (ex.: 9.000,000) em vez da quantidade prevista (ex.: 45,00000).
RX_ANALITICO_QTD_ANTES_UN = re.compile(
    r"^(?P<codigo>\d+(?:\.\d+)+)\s+"
    r"(?P<nome>.+?)\s+"
    r"(?P<qtd>\d{1,3}(?:\.\d{3})*,\d{2,5}|\d+,\d{2,5})\s+"
    r"(?:\d{1,3}(?:\.\d{3})*,\d{1,5}|\d+,\d{1,5}|\d+(?:\.\d+)?\s*)?\s*"
    r"(?P<un>KG|LT|UN|PC|CX)\b",
    flags=re.I,
)

# Padrão alternativo: código + produto + UN + quantidade. Usado apenas quando não existe quantidade prevista antes da unidade.
RX_UN_ANTES_QTD = re.compile(
    r"^(?P<codigo>\d+(?:\.\d+)+)\s+"
    r"(?P<nome>.+?)\s+"
    r"(?P<un>KG|LT|UN|PC|CX)\s+"
    r"(?P<qtd>\d{1,3}(?:\.\d{3})*,\d{1,5}|\d+,\d{1,5}|\d+)(?:\s|$)",
    flags=re.I,
)


def _parse_linha_item(linha: str) -> Optional[Tuple[str, str, str, float]]:
    linha = re.sub(r"\s+", " ", linha or "").strip()
    if not linha:
        return None

    m = RX_ANALITICO_QTD_ANTES_UN.match(linha)
    if m:
        codigo = m.group("codigo").strip()
        nome = _limpar_nome_item(m.group("nome"))
        un = m.group("un").upper().strip()
        qtd = br_float(m.group("qtd"))
        return codigo, nome, un, qtd

    m = RX_UN_ANTES_QTD.match(linha)
    if m:
        codigo = m.group("codigo").strip()
        nome = _limpar_nome_item(m.group("nome"))
        un = m.group("un").upper().strip()
        qtd = br_float(m.group("qtd"))
        return codigo, nome, un, qtd

    return None


def extrair_itens_pdf(caminho_pdf: str, periodo: str, turnos: Iterable[str]) -> Tuple[List[ItemAnalitico], Dict[str, object]]:
    ini, fim = parse_periodo(periodo)
    turnos_set = set(turnos)
    texto = extrair_texto_pdf(caminho_pdf)

    data_atual = ""
    turno_atual = ""
    servico_atual = ""
    itens: List[ItemAnalitico] = []

    for raw in texto.splitlines():
        linha = re.sub(r"\s+", " ", raw).strip()
        if not linha:
            continue

        s_sem = sem_acento(linha).upper()

        # Atualiza data do serviço. Evita trocar a data atual pela data de emissão/cabeçalho quando possível.
        md = re.search(r"(?:DATA\s*)?(\d{2}/\d{2}/\d{4})", s_sem, re.I)
        if md and ("DATA" in s_sem or "SERVICO" in s_sem or "SERVIÇO" in linha.upper() or not data_atual):
            data_candidata = md.group(1)
            if data_no_periodo(data_candidata, ini, fim):
                data_atual = data_candidata

        turno, servico = normalizar_turno_servico(linha)
        if turno:
            turno_atual, servico_atual = turno, servico

        parsed = _parse_linha_item(linha)
        if not parsed:
            continue

        codigo, nome, un, qtd = parsed
        md_linha = re.search(r"(\d{2}/\d{2}/\d{4})", linha)
        data_item = data_atual
        if md_linha and data_no_periodo(md_linha.group(1), ini, fim):
            data_item = md_linha.group(1)

        turno_linha, servico_linha = normalizar_turno_servico(linha)
        turno_item = turno_linha or turno_atual
        servico_item = servico_linha or servico_atual

        if not data_item or not data_no_periodo(data_item, ini, fim):
            continue
        if turno_item not in turnos_set:
            continue
        if not nome or qtd <= 0 or un not in UNIDADES:
            continue

        # Segurança: evita aceitar como nome um produto poluído com coluna numérica do analítico.
        nome = re.sub(r"\s+\d{1,3}(?:\.\d{3})*,\d{2,5}\s+0,?$", "", nome).strip()

        itens.append(ItemAnalitico(
            data=data_item,
            turno=turno_item,
            servico=servico_item,
            codigo=codigo,
            item=nome,
            un=un,
            qtd=round(qtd, 3),
            categoria=categoria_item(nome, codigo),
        ))

    if not itens:
        raise ErroAnalitico(
            "Nenhum item foi extraído do analítico para o período/turno informado. "
            "Confira se o PDF é a Requisição Analítica original e se as datas estão corretas."
        )

    # Bloqueios contra relatório operacionalmente perigoso.
    nomes_sujos = [i.item for i in itens if re.search(r"\d+,\d{4,}\s+0", i.item)]
    if nomes_sujos:
        raise ErroAnalitico(
            "A extração detectou colunas numéricas dentro do nome dos produtos. "
            "Isso indica que o PDF não está no layout esperado ou está com texto quebrado. "
            "Não gerei o relatório para evitar conferência incorreta."
        )

    datas = sorted({i.data for i in itens}, key=lambda x: datetime.strptime(x, "%d/%m/%Y"))
    if len(datas) < 2 and (fim - ini).days >= 2:
        raise ErroAnalitico(
            f"Apenas {len(datas)} data(s) foram encontradas dentro do período informado ({data_para_str(ini)} a {data_para_str(fim)}). "
            "Confira se o período digitado é exatamente o mesmo do analítico."
        )

    meta = {
        "arquivo_base": os.path.basename(caminho_pdf),
        "periodo": f"{data_para_str(ini)} a {data_para_str(fim)}",
        "turnos": label_turnos(turnos_set),
        "datas": datas,
        "registros": len(itens),
        "registros_proteinas": sum(1 for i in itens if i.categoria == "PROTEÍNAS"),
        "proteinas_unicas": len({i.item for i in itens if i.categoria == "PROTEÍNAS"}),
    }
    return itens, meta


def consolidar_total(itens: Iterable[ItemAnalitico]) -> List[Dict[str, object]]:
    acc: Dict[Tuple[str, str, str], float] = defaultdict(float)
    codigos: Dict[Tuple[str, str, str], set] = defaultdict(set)
    for it in itens:
        chave = (it.categoria, it.item, it.un)
        acc[chave] += it.qtd
        if it.codigo:
            codigos[chave].add(it.codigo)
    rows = [
        {"CATEGORIA": cat, "CODIGOS": "; ".join(sorted(codigos[(cat, item, un)])), "ITEM": item, "UN": un, "TOTAL": round(qtd, 3)}
        for (cat, item, un), qtd in acc.items()
    ]
    ordem = {"PROTEÍNAS": 0, "NÃO PERECÍVEIS": 1, "HORTIFRUTI": 2}
    return sorted(rows, key=lambda r: (ordem.get(str(r["CATEGORIA"]), 9), str(r["ITEM"]), str(r["UN"])))

def consolidar_por_dia(itens: Iterable[ItemAnalitico]) -> List[Dict[str, object]]:
    acc: Dict[Tuple[str, str, str, str, str], float] = defaultdict(float)
    for it in itens:
        acc[(it.categoria, it.item, it.un, it.data, it.turno)] += it.qtd
    rows = [
        {"CATEGORIA": cat, "ITEM": item, "UN": un, "DATA": data, "DIA": nome_dia(data), "TURNO": turno, "QTDE": round(qtd, 3)}
        for (cat, item, un, data, turno), qtd in acc.items()
    ]
    return sorted(rows, key=lambda r: (datetime.strptime(str(r["DATA"]), "%d/%m/%Y"), str(r["TURNO"]), str(r["CATEGORIA"]), str(r["ITEM"])))


def _p(text: object, style: ParagraphStyle) -> Paragraph:
    return Paragraph(str(text).replace("&", "&amp;"), style)


def _footer(canvas, doc, titulo: str):
    canvas.saveState()
    canvas.setFont("Helvetica", 8)
    canvas.drawString(1.3 * cm, 0.8 * cm, titulo[:120])
    canvas.drawRightString(landscape(A4)[0] - 1.3 * cm, 0.8 * cm, f"{datetime.now().strftime('%d/%m/%Y')} - By Maicon | Página {doc.page}")
    canvas.restoreState()


def gerar_relatorio_consumo(itens: List[ItemAnalitico], meta: Dict[str, object], pasta_saida: str, logo_path: Optional[str] = None) -> Dict[str, str]:
    os.makedirs(pasta_saida, exist_ok=True)
    pdf_path = os.path.join(pasta_saida, "relatorio_consumo_semanal.pdf")
    xlsx_path = os.path.join(pasta_saida, "relatorio_consumo_semanal.xlsx")

    total = consolidar_total(itens)
    por_dia = consolidar_por_dia(itens)

    df_total = pd.DataFrame(total)
    df_dia = pd.DataFrame(por_dia)
    df_base = pd.DataFrame([asdict(i) for i in itens])
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        df_total.to_excel(writer, index=False, sheet_name="Consolidado")
        df_dia.to_excel(writer, index=False, sheet_name="Por dia turno")
        df_base.to_excel(writer, index=False, sheet_name="Base extraida")

    styles = getSampleStyleSheet()
    title = ParagraphStyle("title", parent=styles["Title"], fontName="Helvetica-Bold", fontSize=17, alignment=TA_CENTER, leading=21)
    subtitle = ParagraphStyle("subtitle", parent=styles["Normal"], fontSize=10, alignment=TA_CENTER, leading=13)
    normal = ParagraphStyle("normal", parent=styles["Normal"], fontSize=8, leading=10)
    h2 = ParagraphStyle("h2", parent=styles["Heading2"], fontName="Helvetica-Bold", fontSize=13, leading=16, spaceBefore=8)

    doc = SimpleDocTemplate(pdf_path, pagesize=landscape(A4), leftMargin=1.0 * cm, rightMargin=1.0 * cm, topMargin=1.0 * cm, bottomMargin=1.25 * cm)
    elems = []
    if logo_path and os.path.exists(logo_path):
        try:
            elems.append(Image(logo_path, width=2.2 * cm, height=2.2 * cm))
        except Exception:
            pass
    elems += [
        _p(f"RELATÓRIO DE CONSUMO SEMANAL - {str(meta['periodo']).upper()}", title),
        _p(f"Quantidade total necessária por produto, considerando: {meta['turnos']}.", subtitle),
        Spacer(1, 0.2 * cm),
    ]

    meta_table = [
        ["Arquivo base", meta.get("arquivo_base", "")],
        ["Período conferido", meta.get("periodo", "")],
        ["Turnos conferidos", meta.get("turnos", "")],
        ["Datas conferidas", ", ".join(meta.get("datas", []))],
        ["Registros no período/turnos", str(meta.get("registros", 0))],
        ["Registros de proteínas", str(meta.get("registros_proteinas", 0))],
        ["Proteínas únicas", str(meta.get("proteinas_unicas", 0))],
        ["Critério", "Soma a QUANTIDADE PREVISTA do analítico por data, turno, item e unidade."],
    ]
    t = Table(meta_table, colWidths=[5.5 * cm, 20.5 * cm])
    t.setStyle(TableStyle([
        ("GRID", (0,0), (-1,-1), 0.25, colors.grey),
        ("BACKGROUND", (0,0), (0,-1), colors.HexColor("#D9EAF7")),
        ("FONTNAME", (0,0), (0,-1), "Helvetica-Bold"),
        ("FONTSIZE", (0,0), (-1,-1), 8),
        ("VALIGN", (0,0), (-1,-1), "TOP"),
    ]))
    elems += [t, Spacer(1, 0.35 * cm)]

    prot = [r for r in total if r["CATEGORIA"] == "PROTEÍNAS"]
    elems.append(_p("1. RESUMO TOTAL DAS PROTEÍNAS", h2))
    data = [["PROTEÍNA", "UN", f"TOTAL {str(meta['periodo']).upper()}"]] + [[r["ITEM"], r["UN"], fmt_qtd(float(r["TOTAL"]))] for r in prot]
    table = Table(data, colWidths=[18 * cm, 2 * cm, 5.5 * cm], repeatRows=1)
    table.setStyle(TableStyle([
        ("GRID", (0,0), (-1,-1), 0.25, colors.black),
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#990000")),
        ("TEXTCOLOR", (0,0), (-1,0), colors.white),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("FONTSIZE", (0,0), (-1,-1), 8),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
    ]))
    elems += [table, PageBreak()]

    elems.append(_p("2. DIAS DE USO DAS PROTEÍNAS - ITEM POR ITEM", h2))
    for item in sorted({r["ITEM"] for r in prot}):
        rows_item = [r for r in por_dia if r["CATEGORIA"] == "PROTEÍNAS" and r["ITEM"] == item]
        total_item = sum(float(r["QTDE"]) for r in rows_item)
        un = rows_item[0]["UN"] if rows_item else ""
        elems.append(_p(f"<b>{item}</b> - Total: <b>{fmt_qtd(total_item)} {un}</b>", normal))
        dtab = [["DATA", "DIA DA SEMANA", "TURNO", "QTDE", "UN"]] + [[r["DATA"], r["DIA"], r["TURNO"], fmt_qtd(float(r["QTDE"])), r["UN"]] for r in rows_item]
        tb = Table(dtab, colWidths=[3.2 * cm, 5.0 * cm, 2.0 * cm, 3.0 * cm, 2.0 * cm], repeatRows=1)
        tb.setStyle(TableStyle([
            ("GRID", (0,0), (-1,-1), 0.25, colors.grey),
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#F4CCCC")),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
            ("FONTSIZE", (0,0), (-1,-1), 7.5),
        ]))
        elems += [tb, Spacer(1, 0.18 * cm)]
    elems.append(PageBreak())

    elems.append(_p("3. LISTA COMPLETA CONSOLIDADA POR CATEGORIA", h2))
    for cat in ["PROTEÍNAS", "NÃO PERECÍVEIS", "HORTIFRUTI"]:
        rows = [r for r in total if r["CATEGORIA"] == cat]
        if not rows:
            continue
        elems.append(_p(f"<b>{cat}</b> - Total de itens: {len(rows)}", h2))
        dtab = [["ITEM", "UN", "TOTAL"]] + [[r["ITEM"], r["UN"], fmt_qtd(float(r["TOTAL"]))] for r in rows]
        tb = Table(dtab, colWidths=[19.5 * cm, 2.0 * cm, 4.0 * cm], repeatRows=1)
        tb.setStyle(TableStyle([
            ("GRID", (0,0), (-1,-1), 0.25, colors.black),
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#1F4E79")),
            ("TEXTCOLOR", (0,0), (-1,0), colors.white),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
            ("FONTSIZE", (0,0), (-1,-1), 7.2),
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ]))
        elems += [tb, Spacer(1, 0.25 * cm)]

    elems.append(_p("Observação: o relatório soma a quantidade prevista do analítico por data, turno e item. Os dias da semana foram calculados pela data do serviço.", normal))
    rodape = f"Consumo semanal - {meta['periodo']} - {meta['turnos']}"
    doc.build(elems, onFirstPage=lambda c, d: _footer(c, d, rodape), onLaterPages=lambda c, d: _footer(c, d, rodape))

    return {"pdf": pdf_path, "xlsx": xlsx_path, "itens": len(total), "registros": len(itens)}


def executar_geracao_consumo(analitico_pdf: str, periodo: str, turnos: Iterable[str], pasta_saida: str, logo_path: Optional[str] = None) -> Dict[str, object]:
    itens, meta = extrair_itens_pdf(analitico_pdf, periodo, turnos)
    arquivos = gerar_relatorio_consumo(itens, meta, pasta_saida, logo_path=logo_path)
    return {**arquivos, "meta": meta, "itens_extraidos": len(itens), "itens_consolidados": arquivos["itens"]}
