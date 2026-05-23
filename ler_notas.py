from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import List
import re
import xml.etree.ElementTree as ET

try:
    import pdfplumber
except ModuleNotFoundError:
    pdfplumber = None


NAMESPACE = {"nfe": "http://www.portalfiscal.inf.br/nfe"}


@dataclass
class Produto:
    nome: str
    ncm: str
    v_prod: Decimal
    vlBaseII: Decimal
    vlICMS: Decimal
    vlIPI: Decimal


@dataclass
class NotaFiscalPDF:
    arquivo: str
    numero_nf: str
    produtos: List[Produto]


@dataclass
class NotaFiscalXML:
    arquivo: str
    numero_nf: str
    produtos: List[Produto]


def agrupar_v_prod_por_ncm(produtos: List[Produto]) -> dict[str, Decimal]:
    agrupado: dict[str, Decimal] = {}
    for produto in produtos:
        ncm = produto.ncm.strip()
        agrupado[ncm] = agrupado.get(ncm, Decimal("0")) + produto.v_prod
    return agrupado


def agrupar_vl_base_ii_por_ncm(produtos: List[Produto]) -> dict[str, Decimal]:
    agrupado: dict[str, Decimal] = {}
    for produto in produtos:
        ncm = produto.ncm.strip()
        agrupado[ncm] = agrupado.get(ncm, Decimal("0")) + produto.vlBaseII
    return agrupado


def agrupar_vl_icms_por_ncm(produtos: List[Produto]) -> dict[str, Decimal]:
    agrupado: dict[str, Decimal] = {}
    for produto in produtos:
        ncm = produto.ncm.strip()
        agrupado[ncm] = agrupado.get(ncm, Decimal("0")) + produto.vlICMS
    return agrupado


def agrupar_vl_ipi_por_ncm(produtos: List[Produto]) -> dict[str, Decimal]:
    agrupado: dict[str, Decimal] = {}
    for produto in produtos:
        ncm = produto.ncm.strip()
        agrupado[ncm] = agrupado.get(ncm, Decimal("0")) + produto.vlIPI
    return agrupado


def agrupar_nomes_por_ncm(produtos: List[Produto]) -> dict[str, str]:
    nomes_por_ncm: dict[str, list[str]] = {}
    for produto in produtos:
        ncm = produto.ncm.strip()
        nome = produto.nome.strip()
        if not ncm:
            continue
        if ncm not in nomes_por_ncm:
            nomes_por_ncm[ncm] = []
        if nome and nome not in nomes_por_ncm[ncm]:
            nomes_por_ncm[ncm].append(nome)

    return {ncm: " | ".join(nomes) for ncm, nomes in nomes_por_ncm.items()}


def calcular_percentual_diferenca(valor_xml: Decimal, valor_pdf: Decimal) -> Decimal:
    if valor_xml == Decimal("0"):
        return Decimal("0")

    return ((valor_xml - valor_pdf) / valor_xml) * Decimal("100")


def parse_decimal_brl(value: str | None) -> Decimal:
    if not value:
        return Decimal("0")

    normalized = value.strip().replace(".", "").replace(",", ".")
    try:
        return Decimal(normalized)
    except InvalidOperation:
        return Decimal("0")


def parse_decimal_xml(value: str | None) -> Decimal:
    if not value:
        return Decimal("0")

    normalized = value.strip().replace(",", ".")
    try:
        return Decimal(normalized)
    except InvalidOperation:
        return Decimal("0")


def ler_nota_fiscal_xml(xml_path: Path) -> NotaFiscalXML:
    tree = ET.parse(xml_path)
    root = tree.getroot()

    numero_nf = (
        root.findtext(".//nfe:ide/nfe:nNF", default="", namespaces=NAMESPACE) or ""
    ).strip()

    produtos: List[Produto] = []
    for det in root.findall(".//nfe:det", NAMESPACE):
        prod = det.find("nfe:prod", NAMESPACE)
        if prod is None:
            continue
        nome = (prod.findtext("nfe:xProd", default="", namespaces=NAMESPACE) or "").strip()
        ncm = (prod.findtext("nfe:NCM", default="", namespaces=NAMESPACE) or "").strip()
        v_prod_texto = prod.findtext("nfe:vProd", default="0", namespaces=NAMESPACE)
        v_prod = parse_decimal_xml(v_prod_texto)
        v_icms = Decimal("0")
        imposto = det.find("nfe:imposto", NAMESPACE)
        if imposto is not None:
            for icms_cst in ["ICMS00", "ICMS10", "ICMS20", "ICMS30", "ICMS40", "ICMS41",
                             "ICMS50", "ICMS51", "ICMS60", "ICMS70", "ICMS90"]:
                v_icms_texto = imposto.findtext(
                    f"nfe:ICMS/nfe:{icms_cst}/nfe:vICMS", namespaces=NAMESPACE
                )
                if v_icms_texto:
                    v_icms = parse_decimal_xml(v_icms_texto)
                    break
        v_ipi = Decimal("0")
        if imposto is not None:
            v_ipi_texto = imposto.findtext(
                "nfe:IPI/nfe:IPITrib/nfe:vIPI", namespaces=NAMESPACE
            )
            if v_ipi_texto:
                v_ipi = parse_decimal_xml(v_ipi_texto)
        produtos.append(Produto(nome=nome, ncm=ncm, v_prod=v_prod, vlBaseII=Decimal("0"), vlICMS=v_icms, vlIPI=v_ipi))

    return NotaFiscalXML(arquivo=xml_path.name, numero_nf=numero_nf, produtos=produtos)


def ler_nota_fiscal_pdf(pdf_path: Path) -> NotaFiscalPDF:
    if pdfplumber is None:
        raise RuntimeError(
            "A biblioteca 'pdfplumber' nao esta instalada. "
            "Instale com: .venv/bin/python -m pip install pdfplumber"
        )

    # Captura NCM, Valor Total, Base II e Valor IPI; o Valor ICMS vem de outra coluna no fim da linha.
    # Estrutura da linha: NCM UNIT QTD VL_UNIT VL_PROD II_ALQ II_vBC II_vII IPI_pIPI IPI_vBC IPI_vIPI ...
    padrao_item = re.compile(
        r"(\d{4}\.\d{2}\.\d{2})\s+[A-Z]{1,4}\s+[\d.,]+\s+[\d.,]+\s+([\d.,]+)\s+[\d.,]+\s+([\d.,]+)\s+[\d.,]+\s+[\d.,]+\s+[\d.,]+\s+([\d.,]+)"
    )
    # No layout deste DANFE, a coluna "Valor ICMS" aparece como:
    # "... <codigo_numerico> <algum_valor> <valor_icms> 0,00 ..."
    # O codigo pode variar (ex.: 4, 17), por isso aceitamos 1 a 2 digitos.
    padrao_valor_icms = re.compile(r"\s\d{1,2}\s+[\d.,]+\s+([\d.,]+)\s+0,00\b")
    padrao_numero_nf = re.compile(r"Nota Fiscal\s*n[°ºo]?\s*(\d+)", re.IGNORECASE)

    valores_por_ncm: dict[str, tuple[Decimal, Decimal, Decimal]] = {}
    numero_nf = ""

    with pdfplumber.open(pdf_path) as pdf:
        if pdf.pages:
            cabecalho = pdf.pages[0].extract_text() or ""
            match_nf = padrao_numero_nf.search(cabecalho)
            if match_nf:
                numero_nf = match_nf.group(1).strip()

        for page in pdf.pages:
            texto = page.extract_text() or ""
            for linha in texto.splitlines():
                item_match = padrao_item.search(linha)
                if not item_match:
                    continue

                ncm_bruto, valor_total_bruto, base_ii_bruto, ipi_bruto = item_match.groups()
                icms_match = padrao_valor_icms.search(linha)
                icms_bruto = icms_match.group(1) if icms_match else "0"

                ncm = ncm_bruto.replace(".", "")
                valor_total = parse_decimal_brl(valor_total_bruto)
                base_ii = parse_decimal_brl(base_ii_bruto)
                icms = parse_decimal_brl(icms_bruto)
                ipi = parse_decimal_brl(ipi_bruto)
                valor_total_atual, base_ii_atual, icms_atual, ipi_atual = valores_por_ncm.get(ncm, (Decimal("0"), Decimal("0"), Decimal("0"), Decimal("0")))
                valores_por_ncm[ncm] = (valor_total_atual + valor_total, base_ii_atual + base_ii, icms_atual + icms, ipi_atual + ipi)

    produtos = [
        Produto(nome="", ncm=ncm, v_prod=valor_total, vlBaseII=base_ii, vlICMS=icms, vlIPI=ipi)
        for ncm, (valor_total, base_ii, icms, ipi) in sorted(valores_por_ncm.items(), key=lambda item: item[0])
    ]

    return NotaFiscalPDF(arquivo=pdf_path.name, numero_nf=numero_nf, produtos=produtos)


def main() -> None:
    pasta_xml = Path(__file__).parent / "xml"
    pasta_pdf = Path(__file__).parent / "pdf"
    arquivos_xml = sorted(pasta_xml.glob("*.xml"))
    arquivos_pdf = sorted(pasta_pdf.glob("*.pdf"))

    if not arquivos_xml and not arquivos_pdf:
        print("Nenhum XML em xml/ e nenhum PDF em pdf/.")
        return

    notas_xml: List[NotaFiscalXML] = [ler_nota_fiscal_xml(arquivo) for arquivo in arquivos_xml]
    notas_pdf: List[NotaFiscalPDF] = [ler_nota_fiscal_pdf(arquivo) for arquivo in arquivos_pdf]

    xml_por_nf: dict[str, tuple[str, Decimal, dict[str, Decimal], dict[str, str], dict[str, Decimal], Decimal, dict[str, Decimal], Decimal]] = {}
    for nota in notas_xml:
        itens_xml = agrupar_v_prod_por_ncm(nota.produtos)
        nomes_xml = agrupar_nomes_por_ncm(nota.produtos)
        icms_xml_d = agrupar_vl_icms_por_ncm(nota.produtos)
        ipi_xml_d = agrupar_vl_ipi_por_ncm(nota.produtos)
        total_xml = sum(itens_xml.values(), start=Decimal("0"))
        total_icms_xml_nota = sum(icms_xml_d.values(), start=Decimal("0"))
        total_ipi_xml_nota = sum(ipi_xml_d.values(), start=Decimal("0"))
        xml_por_nf[nota.numero_nf] = (nota.arquivo, total_xml, itens_xml, nomes_xml, icms_xml_d, total_icms_xml_nota, ipi_xml_d, total_ipi_xml_nota)

    pdf_por_nf: dict[str, tuple[str, Decimal, dict[str, Decimal], dict[str, Decimal], Decimal, dict[str, Decimal], Decimal]] = {}
    for nota in notas_pdf:
        itens_pdf = agrupar_vl_base_ii_por_ncm(nota.produtos)
        icms_pdf_d = agrupar_vl_icms_por_ncm(nota.produtos)
        ipi_pdf_d = agrupar_vl_ipi_por_ncm(nota.produtos)
        total_pdf = sum(itens_pdf.values(), start=Decimal("0"))
        total_icms_pdf_nota = sum(icms_pdf_d.values(), start=Decimal("0"))
        total_ipi_pdf_nota = sum(ipi_pdf_d.values(), start=Decimal("0"))
        pdf_por_nf[nota.numero_nf] = (nota.arquivo, total_pdf, itens_pdf, icms_pdf_d, total_icms_pdf_nota, ipi_pdf_d, total_ipi_pdf_nota)

    print("\n=== Comparação Detalhada por NF, NCM e Produto ===")
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.lib import colors
        from reportlab.platypus import Table, TableStyle, SimpleDocTemplate, Paragraph, Spacer
        from reportlab.lib.styles import getSampleStyleSheet
        reportlab_ok = True
    except ImportError:
        reportlab_ok = False

    pdf_report_path = Path("comparativo_xml_pdf.pdf")
    pdf_elements = []
    styles = None
    if reportlab_ok:
        styles = getSampleStyleSheet()
        pdf_elements.append(Paragraph("<b>Comparação Detalhada XML x PDF</b>", styles["Title"]))
        pdf_elements.append(Spacer(1, 8))

    nfs = sorted(set(xml_por_nf.keys()) | set(pdf_por_nf.keys()), key=lambda n: int(n) if n.isdigit() else n)
    resumo_por_nf: List[tuple[str, int, int]] = []

    for nf in nfs:
        xml_info = xml_por_nf.get(nf)
        pdf_info = pdf_por_nf.get(nf)

        arquivo_xml = xml_info[0] if xml_info else "-"
        total_xml = xml_info[1] if xml_info else Decimal("0")
        itens_xml = xml_info[2] if xml_info else {}
        nomes_xml = xml_info[3] if xml_info else {}
        icms_xml = xml_info[4] if xml_info else {}
        total_icms_xml = xml_info[5] if xml_info else Decimal("0")
        ipi_xml = xml_info[6] if xml_info else {}
        total_ipi_xml = xml_info[7] if xml_info else Decimal("0")
        arquivo_pdf = pdf_info[0] if pdf_info else "-"
        total_pdf = pdf_info[1] if pdf_info else Decimal("0")
        itens_pdf = pdf_info[2] if pdf_info else {}
        icms_pdf = pdf_info[3] if pdf_info else {}
        total_icms_pdf = pdf_info[4] if pdf_info else Decimal("0")
        ipi_pdf = pdf_info[5] if pdf_info else {}
        total_ipi_pdf = pdf_info[6] if pdf_info else Decimal("0")

        nf_exibicao = nf or "(sem NF)"
        print(
            f"\nNF {nf_exibicao} | XML: {arquivo_xml} = {total_xml:.2f} (ICMS: {total_icms_xml:.2f}, IPI: {total_ipi_xml:.2f}) | "
            f"PDF: {arquivo_pdf} = {total_pdf:.2f} (ICMS: {total_icms_pdf:.2f}, IPI: {total_ipi_pdf:.2f})"
        )
        if reportlab_ok:
            pdf_elements.append(Paragraph(
                f"<b>NF {nf_exibicao}</b> | XML: {arquivo_xml} = {total_xml:.2f} (ICMS: {total_icms_xml:.2f}, IPI: {total_ipi_xml:.2f}) | "
                f"PDF: {arquivo_pdf} = {total_pdf:.2f} (ICMS: {total_icms_pdf:.2f}, IPI: {total_ipi_pdf:.2f})",
                styles["Heading3"]
            ))

        ncm_uniao_totais = sorted(set(itens_xml.keys()) | set(itens_pdf.keys()) | set(icms_xml.keys()) | set(icms_pdf.keys()) | set(ipi_xml.keys()) | set(ipi_pdf.keys()))
        tudo_igual_por_ncm = all(
            itens_xml.get(ncm, Decimal("0")) == itens_pdf.get(ncm, Decimal("0"))
            and icms_xml.get(ncm, Decimal("0")) == icms_pdf.get(ncm, Decimal("0"))
            and ipi_xml.get(ncm, Decimal("0")) == ipi_pdf.get(ncm, Decimal("0"))
            for ncm in ncm_uniao_totais
        )

        tabela_diferencas = [["NCM", "XML v_prod", "PDF vlBaseII", "Dif v_prod", "XML vICMS", "PDF vICMS", "Dif ICMS", "XML vIPI", "PDF vIPI", "Dif IPI"]]
        linhas_com_diferenca = set()  # Rastreia índices de linhas com diferenças para highlighting
        divergencias = 0
        faltantes_pdf = 0
        for ncm in ncm_uniao_totais:
            total_ncm_xml = itens_xml.get(ncm, Decimal("0"))
            total_ncm_pdf = itens_pdf.get(ncm, Decimal("0"))
            dif_ncm = total_ncm_xml - total_ncm_pdf
            icms_ncm_xml = icms_xml.get(ncm, Decimal("0"))
            icms_ncm_pdf = icms_pdf.get(ncm, Decimal("0"))
            dif_icms = icms_ncm_xml - icms_ncm_pdf
            ipi_ncm_xml = ipi_xml.get(ncm, Decimal("0"))
            ipi_ncm_pdf = ipi_pdf.get(ncm, Decimal("0"))
            dif_ipi = ipi_ncm_xml - ipi_ncm_pdf
            if dif_ncm != 0 or dif_icms != 0 or dif_ipi != 0:
                tabela_diferencas.append([
                    ncm,
                    f"{total_ncm_xml:.2f}",
                    f"{total_ncm_pdf:.2f}",
                    f"{dif_ncm:.2f}",
                    f"{icms_ncm_xml:.2f}",
                    f"{icms_ncm_pdf:.2f}",
                    f"{dif_icms:.2f}",
                    f"{ipi_ncm_xml:.2f}",
                    f"{ipi_ncm_pdf:.2f}",
                    f"{dif_ipi:.2f}",
                ])
                linhas_com_diferenca.add(len(tabela_diferencas) - 1)  # Marca índice da linha adicionada
                divergencias += 1

        # Impressão no console
        if divergencias == 0:
            print("  Sem diferença por NCM nesta NF.")
        else:
            for row in tabela_diferencas[1:]:
                print(
                    f"  NCM {row[0]} | XML(v_prod)={row[1]} | PDF(vlBaseII)={row[2]} | Dif={row[3]} | "
                    f"XML(vICMS)={row[4]} | PDF(vICMS)={row[5]} | Dif ICMS={row[6]} | "
                    f"XML(vIPI)={row[7]} | PDF(vIPI)={row[8]} | Dif IPI={row[9]}"
                )

        if reportlab_ok:
            if tudo_igual_por_ncm:
                tabela_resumo = [["NF", "NCM", "XML v_prod", "PDF vlBaseII", "Dif", "XML vICMS", "PDF vICMS", "Dif ICMS", "XML vIPI", "PDF vIPI", "Dif IPI"]]
                linhas_com_diferenca_resumo = set()
                for idx, ncm in enumerate(ncm_uniao_totais, start=1):
                    total_ncm_xml = itens_xml.get(ncm, Decimal("0"))
                    total_ncm_pdf = itens_pdf.get(ncm, Decimal("0"))
                    dif_ncm = total_ncm_xml - total_ncm_pdf
                    icms_ncm_xml = icms_xml.get(ncm, Decimal("0"))
                    icms_ncm_pdf = icms_pdf.get(ncm, Decimal("0"))
                    dif_icms = icms_ncm_xml - icms_ncm_pdf
                    ipi_ncm_xml = ipi_xml.get(ncm, Decimal("0"))
                    ipi_ncm_pdf = ipi_pdf.get(ncm, Decimal("0"))
                    dif_ipi = ipi_ncm_xml - ipi_ncm_pdf
                    tabela_resumo.append([
                        nf_exibicao,
                        ncm,
                        f"{total_ncm_xml:.2f}",
                        f"{total_ncm_pdf:.2f}",
                        f"{dif_ncm:.2f}",
                        f"{icms_ncm_xml:.2f}",
                        f"{icms_ncm_pdf:.2f}",
                        f"{dif_icms:.2f}",
                        f"{ipi_ncm_xml:.2f}",
                        f"{ipi_ncm_pdf:.2f}",
                        f"{dif_ipi:.2f}",
                    ])
                    # Marcar para highlighting se há diferença
                    if dif_ncm != 0 or dif_icms != 0 or dif_ipi != 0:
                        linhas_com_diferenca_resumo.add(idx)
                t = Table(tabela_resumo, repeatRows=1)
                
                # Construir estilos dinamicamente para tabela_resumo
                style_commands = [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                    ("ALIGN", (2, 1), (-1, -1), "RIGHT"),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 8),
                ]
                for linha_idx in linhas_com_diferenca_resumo:
                    style_commands.append(("BACKGROUND", (0, linha_idx), (-1, linha_idx), colors.yellow))
                t.setStyle(TableStyle(style_commands))
            else:
                t = Table(tabela_diferencas, repeatRows=1)

                # Construir estilos dinamicamente para destacar linhas com diferenças
                style_commands = [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                    ("ALIGN", (2, 1), (-1, -1), "RIGHT"),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 8),
                ]
                
                # Adicionar highlighting amarelo para linhas com diferenças
                for linha_idx in linhas_com_diferenca:
                    style_commands.append(("BACKGROUND", (0, linha_idx), (-1, linha_idx), colors.yellow))

                t.setStyle(TableStyle(style_commands))
            pdf_elements.append(t)
            pdf_elements.append(Spacer(1, 8))

        resumo_por_nf.append((nf_exibicao, divergencias, faltantes_pdf))

    print("\n=== Resumo por NF ===")
    for nf_exibicao, qtd_divergencias, qtd_faltantes in resumo_por_nf:
        print(
            f"NF {nf_exibicao} | NCMs divergentes: {qtd_divergencias} | "
            f"NCMs faltantes no PDF: {qtd_faltantes}"
        )

    # Gerar PDF se possível
    if reportlab_ok and pdf_elements:
        doc = SimpleDocTemplate(str(pdf_report_path), pagesize=A4, rightMargin=20, leftMargin=20, topMargin=20, bottomMargin=20)
        doc.build(pdf_elements)
        print(f"\nPDF de comparação gerado em: {pdf_report_path.resolve()}")
    elif not reportlab_ok:
        print("\n[AVISO] Para gerar o PDF de saída, instale a biblioteca reportlab: pip install reportlab")


if __name__ == "__main__":
    main()
