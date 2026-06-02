# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import re
import unicodedata
from dataclasses import dataclass, asdict
from datetime import datetime
from difflib import SequenceMatcher
from typing import Dict, Iterable, List, Optional, Tuple
from collections import defaultdict

import pandas as pd
import pdfplumber
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image

UNIDADES = {"KG", "LT", "UN", "PC", "CX"}
TOLERANCIA = 0.001
SCORE_MINIMO_SEGURO = 0.78

TOKENS_GENERICOS = {
    "CARNE", "BOVINA", "BOVINO", "SUINA", "SUINO", "FRANGO", "DE", "DA", "DO", "DAS", "DOS",
    "FATIADO", "CONGELADO", "SECA", "SECO", "BRANCO", "BRANCA", "MEDIA", "MEDIO", "KG", "UN", "LT", "PC", "CX",
    "X", "COM", "PARA", "EM", "AO", "A", "O", "ALIMENTICIA", "MISTURA", "PO", "PLASTICO", "DESCARTAVEL",
    "MASSA", "SUCO", "BRASSUCO", "MOLHO", "TEMPERO", "G", "T3", "BJ",
}
SINONIMOS = {
    "DIAFRAG": "DIAFRAGMA", "TORTILHO": "TORTILHONE", "CANJIQUINHA": "CANJICA", "COXAO": "COXAO",
    "MUSARELA": "MUSSARELA", "CALABREZA": "CALABRESA", "PESCADA ES": "PESCADA",
}

class ErroConferenciaOC(Exception):
    pass

@dataclass
class ItemNecessario:
    item: str
    un: str
    necessario: float
    categoria: str = ""
    codigos: str = ""

@dataclass
class ItemOC:
    codigo: str
    produto_original: str
    produto_base: str
    un_original: str
    quantidade_original: float
    un_convertida: str
    quantidade_convertida: float
    entrega: str
    utilizacao: str
    observacao_conversao: str = ""

@dataclass
class LinhaConferencia:
    produto: str
    unidade: str
    necessario: float
    comprado: float
    diferenca: float
    data_utilizacao: str
    observacao: str
    produto_oc: str = ""
    score: float = 0.0
    status: str = ""
    entrega: str = ""
    categoria: str = ""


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


def compactar_porcionamento(s: str) -> str:
    return re.sub(r"\b(\d+[,.]?\d*)\s*G\b", lambda m: m.group(1).replace(",", ".") + "G", s)


def aplicar_sinonimos(s: str) -> str:
    for origem, destino in SINONIMOS.items():
        s = re.sub(rf"\b{re.escape(origem)}\b", destino, s)
    return s


def limpar_texto_produto(txt: object, remover_embalagem: bool = True) -> str:
    s = sem_acento(txt).upper()
    s = compactar_porcionamento(s)
    if remover_embalagem:
        s = re.sub(r"\b\d+[,.]?\d*\s*KG\s*X\s*(CX|PC)\b", " ", s)
        s = re.sub(r"\b\d+\s*UN\s*X\s*\d+\s*BJ\s*X\s*CX\b", " ", s)
        s = re.sub(r"\b\d+\s*UN\s*X\s*CX\b", " ", s)
    s = re.sub(r"[^A-Z0-9 ]", " ", s)
    s = aplicar_sinonimos(s)
    return re.sub(r"\s+", " ", s).strip()


def normalizar_nome(txt: object) -> str:
    return limpar_texto_produto(txt, remover_embalagem=True)


def tokens_relevantes(txt: object) -> List[str]:
    return [t for t in normalizar_nome(txt).split() if t not in TOKENS_GENERICOS and len(t) > 1]


def porcionamentos(txt: object) -> List[str]:
    return re.findall(r"\b\d+(?:\.\d+)?G\b", normalizar_nome(txt))


def extrair_texto_pdf(caminho_pdf: str) -> str:
    if not caminho_pdf or not os.path.exists(caminho_pdf):
        raise ErroConferenciaOC(f"PDF não encontrado: {caminho_pdf}")
    partes: List[str] = []
    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            for page in pdf.pages:
                partes.append(page.extract_text(x_tolerance=1, y_tolerance=3) or "")
    except Exception as exc:
        raise ErroConferenciaOC(f"Não consegui ler o PDF: {os.path.basename(caminho_pdf)}. Erro: {exc}") from exc
    texto = "\n".join(partes).strip()
    if not texto:
        raise ErroConferenciaOC("O PDF não retornou texto legível.")
    return texto


def extrair_periodo_relatorio(texto: str) -> str:
    m = re.search(r"Per[ií]odo conferido\s+(\d{2}/\d{2}/\d{4}\s+a\s+\d{2}/\d{2}/\d{4})", texto, flags=re.I)
    if m:
        return m.group(1)
    m = re.search(r"RELAT[ÓO]RIO.*?(\d{2}/\d{2}/\d{4})\s+A\s+(\d{2}/\d{2}/\d{4})", texto, flags=re.I | re.S)
    return f"{m.group(1)} a {m.group(2)}" if m else "Período não identificado"


def extrair_periodo_oc(texto: str) -> str:
    m = re.search(r"Per[ií]odo de Entrega\s+(\d{2}/\d{2}/\d{4}\s+a\s+\d{2}/\d{2}/\d{4})", texto, flags=re.I)
    return m.group(1) if m else "Período da OC não identificado"


def extrair_itens_necessarios(relatorio_consumo: str) -> Tuple[List[ItemNecessario], str]:
    """Extrai itens necessários do Excel gerado pelo próprio sistema ou do PDF de consumo.

    Preferência operacional: Excel, pois mantém nomes completos e códigos originais do analítico.
    O PDF é mantido como fallback para conferência manual/externa.
    """
    if not relatorio_consumo or not os.path.exists(relatorio_consumo):
        raise ErroConferenciaOC(f"Relatório de consumo não encontrado: {relatorio_consumo}")

    if relatorio_consumo.lower().endswith((".xlsx", ".xls")):
        try:
            df = pd.read_excel(relatorio_consumo, sheet_name="Consolidado")
        except Exception as exc:
            raise ErroConferenciaOC(f"Não consegui ler a planilha de consumo: {exc}") from exc
        colunas = {str(c).upper().strip(): c for c in df.columns}
        obrig = ["ITEM", "UN", "TOTAL"]
        if not all(c in colunas for c in obrig):
            raise ErroConferenciaOC("A planilha de consumo não possui as colunas ITEM, UN e TOTAL.")
        itens: List[ItemNecessario] = []
        for _, row in df.iterrows():
            item = str(row[colunas["ITEM"]]).strip().upper()
            un = str(row[colunas["UN"]]).strip().upper()
            total = float(row[colunas["TOTAL"]]) if str(row[colunas["TOTAL"]]).strip() not in {"", "nan", "None"} else 0.0
            cat = str(row[colunas.get("CATEGORIA", "")]).strip().upper() if "CATEGORIA" in colunas else ""
            codigos = str(row[colunas.get("CODIGOS", "")]).strip() if "CODIGOS" in colunas else ""
            if item and un in UNIDADES and total > 0:
                itens.append(ItemNecessario(item, un, round(total, 3), cat, codigos))
        if not itens:
            raise ErroConferenciaOC("Nenhum item necessário foi extraído da planilha de consumo.")
        return itens, "Período conforme relatório de consumo semanal"

    texto = extrair_texto_pdf(relatorio_consumo)
    periodo = extrair_periodo_relatorio(texto)
    marcador = "3. LISTA COMPLETA CONSOLIDADA POR CATEGORIA"
    if marcador not in texto:
        raise ErroConferenciaOC("O relatório de consumo precisa ter a seção '3. LISTA COMPLETA CONSOLIDADA POR CATEGORIA'.")
    bloco = texto.split(marcador, 1)[1]
    itens: List[ItemNecessario] = []
    categoria = ""
    for linha in bloco.splitlines():
        linha = re.sub(r"\s+", " ", linha).strip()
        if not linha:
            continue
        cat = re.match(r"^(PROTE[IÍ]NAS|N[ÃA]O PEREC[IÍ]VEIS|HORTIFRUTI)\b", linha, flags=re.I)
        if cat:
            categoria = sem_acento(cat.group(1)).upper().replace("NAO", "NÃO")
            continue
        if re.match(r"^(ITEM\s+UN\s+TOTAL|OBSERVA|CONSUMO|P[ÁA]GINA|RELAT[ÓO]RIO)", linha, flags=re.I):
            continue
        m = re.match(r"^(.+)\s+(KG|LT|UN|PC|CX)\s+([\d\.]+,\d{1,3}|\d+,\d{1,3}|\d+)$", linha, flags=re.I)
        if not m or not categoria:
            continue
        nome, un, qtd = m.groups()
        nome = re.sub(r"\s+", " ", nome.strip().upper())
        # Segurança contra PDF antigo/errado que colocou colunas numéricas dentro do nome.
        if re.search(r"\d+,\d{4,}\s+0", nome):
            raise ErroConferenciaOC("O relatório de consumo está com nomes poluídos por colunas numéricas. Gere novamente o consumo na versão V4.")
        itens.append(ItemNecessario(nome, un.upper(), br_float(qtd), categoria, ""))
    if not itens:
        raise ErroConferenciaOC("Nenhum item necessário foi extraído do relatório de consumo.")
    acc: Dict[Tuple[str, str, str], float] = defaultdict(float)
    for it in itens:
        acc[(it.item, it.un, it.categoria)] += it.necessario
    return [ItemNecessario(k[0], k[1], round(v, 3), k[2], "") for k, v in acc.items()], periodo

def converter_pacote(produto: str, un: str, qtd: float) -> Tuple[str, float, str]:
    p = sem_acento(produto).upper()
    un = un.upper()
    m = re.search(r"(\d+[,.]?\d*)\s*KG\s*X\s*(CX|PC)", p)
    if un in {"CX", "PC"} and m:
        fator = br_float(m.group(1))
        return "KG", round(qtd * fator, 3), f"Convertido de {fmt_qtd(qtd)} {un} x {fmt_qtd(fator)} KG."
    m = re.search(r"(\d+)\s*UN\s*X\s*(\d+)\s*BJ\s*X\s*CX", p)
    if un == "CX" and m:
        fator = int(m.group(1)) * int(m.group(2))
        return "UN", round(qtd * fator, 3), f"Convertido de {fmt_qtd(qtd)} CX x {fator} UN."
    return un, round(qtd, 3), "Sem conversão."


def extrair_itens_oc(oc_pdf: str) -> Tuple[List[ItemOC], str]:
    texto = extrair_texto_pdf(oc_pdf)
    periodo = extrair_periodo_oc(texto)
    itens: List[ItemOC] = []
    rx = re.compile(r"^(?P<codigo>\d+(?:\.\d+)+)\s+(?P<nome>.+?)\s+(?P<un>KG|LT|UN|PC|CX)\s+(?P<qtd>[\d\.]+,\d{1,3}|\d+,\d{1,3}|\d+)\s+(?P<entrega>\d{2}/\d{2}/\d{4})\s+(?P<util>\d{2}/\d{2}/\d{4})", re.I)
    for raw in texto.splitlines():
        linha = re.sub(r"\s+", " ", raw).strip()
        m = rx.match(linha)
        if not m:
            continue
        codigo = m.group("codigo")
        nome = re.sub(r"\s+", " ", m.group("nome").strip().upper())
        un_orig = m.group("un").upper()
        qtd_orig = br_float(m.group("qtd"))
        un_conv, qtd_conv, obs = converter_pacote(nome, un_orig, qtd_orig)
        itens.append(ItemOC(codigo, nome, normalizar_nome(nome), un_orig, qtd_orig, un_conv, qtd_conv, m.group("entrega"), m.group("util"), obs))
    if not itens:
        raise ErroConferenciaOC("Nenhum item foi extraído da Ordem de Compra. Confira se o PDF está no modelo da matriz.")
    return itens, periodo


def score_match(nome_nec: str, nome_oc: str) -> float:
    a = normalizar_nome(nome_nec)
    b = normalizar_nome(nome_oc)
    if a == b:
        return 1.0
    pa = set(porcionamentos(a))
    pb = set(porcionamentos(b))
    # Se ambos têm gramatura, só bloqueia quando não há nenhuma gramatura em comum.
    # Ex.: 90G x 56G bloqueia; 90G x 90G-100G permite.
    if pa and pb and not (pa & pb):
        return 0.0
    ta = set(tokens_relevantes(a))
    tb = set(tokens_relevantes(b))
    j = len(ta & tb) / max(len(ta | tb), 1)
    seq = SequenceMatcher(None, a, b).ratio()
    # Exige pelo menos um token relevante em comum para evitar COXÃO DURO x FÍGADO, 90G x 56G etc.
    if ta and tb and not (ta & tb):
        return 0.0
    return round((j * 0.62) + (seq * 0.38), 4)


def encontrar_oc_para_item(nec: ItemNecessario, itens_oc: List[ItemOC]) -> List[Tuple[ItemOC, float]]:
    candidatos = []
    codigos_nec = {c.strip() for c in re.split(r"[;,]", nec.codigos or "") if c.strip()}
    for oc in itens_oc:
        if oc.un_convertida != nec.un:
            continue
        # Match por código é o mais seguro quando o analítico e a OC usam o mesmo cadastro.
        if codigos_nec and oc.codigo in codigos_nec:
            candidatos.append((oc, 1.0))
            continue
        sc = score_match(nec.item, oc.produto_base)
        if sc >= SCORE_MINIMO_SEGURO:
            candidatos.append((oc, sc))
    candidatos.sort(key=lambda x: x[1], reverse=True)
    return candidatos


def realizar_conferencia(itens_nec: List[ItemNecessario], itens_oc: List[ItemOC]) -> Tuple[List[LinhaConferencia], List[LinhaConferencia]]:
    faltantes: List[LinhaConferencia] = []
    sobras: List[LinhaConferencia] = []
    oc_usados = set()

    for nec in itens_nec:
        candidatos = encontrar_oc_para_item(nec, itens_oc)
        qtd_comprada = sum(c[0].quantidade_convertida for c in candidatos)
        produto_oc = "; ".join(sorted({c[0].produto_original for c in candidatos}))
        data_util = "; ".join(sorted({c[0].utilizacao for c in candidatos}))
        entrega = "; ".join(sorted({c[0].entrega for c in candidatos}))
        score = max([c[1] for c in candidatos], default=0.0)
        for oc, _ in candidatos:
            oc_usados.add(id(oc))
        diff = round(qtd_comprada - nec.necessario, 3)
        if diff < -TOLERANCIA:
            faltantes.append(LinhaConferencia(nec.item, nec.un, nec.necessario, qtd_comprada, abs(diff), data_util, "FALTA NA OC / QUANTIDADE INSUFICIENTE", produto_oc, score, "FALTANTE", entrega, nec.categoria))
        elif diff > TOLERANCIA:
            sobras.append(LinhaConferencia(nec.item, nec.un, nec.necessario, qtd_comprada, diff, data_util, "COMPRA ACIMA DO NECESSÁRIO", produto_oc, score, "SOBRA", entrega, nec.categoria))

    for oc in itens_oc:
        if id(oc) not in oc_usados:
            sobras.append(LinhaConferencia(oc.produto_base, oc.un_convertida, 0.0, oc.quantidade_convertida, oc.quantidade_convertida, oc.utilizacao, "ITEM NA OC NÃO LOCALIZADO COM SEGURANÇA NO CONSUMO NECESSÁRIO", oc.produto_original, 0.0, "NÃO PREVISTO", oc.entrega, ""))
    return faltantes, sobras


def _p(text: object, style: ParagraphStyle) -> Paragraph:
    return Paragraph(str(text).replace("&", "&amp;"), style)


def _footer(canvas, doc, titulo: str):
    canvas.saveState()
    canvas.setFont("Helvetica", 8)
    canvas.drawString(1.2 * cm, 0.8 * cm, titulo[:120])
    canvas.drawRightString(landscape(A4)[0] - 1.2 * cm, 0.8 * cm, f"{datetime.now().strftime('%d/%m/%Y')} - By Maicon | Página {doc.page}")
    canvas.restoreState()


def gerar_pdf_conferencia(linhas: List[LinhaConferencia], caminho: str, titulo: str, periodo_consumo: str, periodo_oc: str, tipo: str, logo_path: Optional[str] = None):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    styles = getSampleStyleSheet()
    title = ParagraphStyle("title", parent=styles["Title"], fontName="Helvetica-Bold", fontSize=16, alignment=TA_CENTER)
    normal = ParagraphStyle("normal", parent=styles["Normal"], fontSize=7.0, leading=8.2)
    doc = SimpleDocTemplate(caminho, pagesize=landscape(A4), leftMargin=0.7 * cm, rightMargin=0.7 * cm, topMargin=0.8 * cm, bottomMargin=1.2 * cm)
    elems = []
    if logo_path and os.path.exists(logo_path):
        try:
            elems.append(Image(logo_path, width=2.0 * cm, height=2.0 * cm))
        except Exception:
            pass
    elems += [
        _p(titulo, title),
        _p(f"Consumo necessário: {periodo_consumo} | Ordem de Compra: {periodo_oc} | Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}", normal),
        Spacer(1, 0.25 * cm),
    ]
    data = [["Nº", "PRODUTO", "UN", "NECESSÁRIO", "COMPRADO", "DIFERENÇA", "UTILIZAÇÃO", "OBSERVAÇÃO"]]
    for i, l in enumerate(linhas, 1):
        data.append([i, l.produto, l.unidade, fmt_qtd(l.necessario), fmt_qtd(l.comprado), fmt_qtd(l.diferenca), l.data_utilizacao or "-", l.observacao])
    if len(data) == 1:
        data.append(["-", "NENHUM ITEM ENCONTRADO", "-", "-", "-", "-", "-", "SEM DIVERGÊNCIAS"])
    tb = Table(data, colWidths=[1.0*cm, 8.2*cm, 1.2*cm, 2.5*cm, 2.5*cm, 2.5*cm, 3.0*cm, 6.3*cm], repeatRows=1)
    header_color = colors.HexColor("#B71C1C") if tipo == "faltantes" else colors.HexColor("#1F4E79")
    tb.setStyle(TableStyle([
        ("GRID", (0,0), (-1,-1), 0.25, colors.black),
        ("BACKGROUND", (0,0), (-1,0), header_color),
        ("TEXTCOLOR", (0,0), (-1,0), colors.white),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("FONTSIZE", (0,0), (-1,-1), 6.2),
        ("VALIGN", (0,0), (-1,-1), "TOP"),
    ]))
    elems.append(tb)
    rodape = f"{datetime.now().strftime('%d/%m/%Y')} - By Maicon"
    doc.build(elems, onFirstPage=lambda c, d: _footer(c, d, rodape), onLaterPages=lambda c, d: _footer(c, d, rodape))


def gerar_excel(faltantes: List[LinhaConferencia], sobras: List[LinhaConferencia], caminho: str):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
        pd.DataFrame([asdict(x) for x in faltantes]).to_excel(writer, index=False, sheet_name="Faltantes")
        pd.DataFrame([asdict(x) for x in sobras]).to_excel(writer, index=False, sheet_name="Sobras")
        resumo = pd.DataFrame([{"indicador": "itens_faltantes", "valor": len(faltantes)}, {"indicador": "itens_sobras", "valor": len(sobras)}])
        resumo.to_excel(writer, index=False, sheet_name="Resumo")


def executar_conferencia_oc(relatorio_consumo_pdf: str, ordem_compra_pdf: str, pasta_saida: str, logo_path: Optional[str] = None) -> Dict[str, object]:
    os.makedirs(pasta_saida, exist_ok=True)
    itens_nec, periodo_consumo = extrair_itens_necessarios(relatorio_consumo_pdf)
    itens_oc, periodo_oc = extrair_itens_oc(ordem_compra_pdf)
    faltantes, sobras = realizar_conferencia(itens_nec, itens_oc)
    pdf_falt = os.path.join(pasta_saida, "relatorio_itens_faltantes.pdf")
    pdf_sobra = os.path.join(pasta_saida, "relatorio_itens_sobras.pdf")
    xlsx = os.path.join(pasta_saida, "conferencia_oc.xlsx")
    gerar_pdf_conferencia(faltantes, pdf_falt, "RELATÓRIO DE ITENS FALTANTES", periodo_consumo, periodo_oc, "faltantes", logo_path)
    gerar_pdf_conferencia(sobras, pdf_sobra, "RELATÓRIO DE ITENS COM SOBRA / EXCEDENTE", periodo_consumo, periodo_oc, "sobras", logo_path)
    gerar_excel(faltantes, sobras, xlsx)
    return {
        "pdf_faltantes": pdf_falt,
        "pdf_sobras": pdf_sobra,
        "xlsx": xlsx,
        "faltantes": len(faltantes),
        "sobras": len(sobras),
        "itens_necessarios": len(itens_nec),
        "itens_oc": len(itens_oc),
        "total_linhas": len(faltantes) + len(sobras),
    }
